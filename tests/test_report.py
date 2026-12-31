"""build_report 的測試（不需要 GUI）。執行：python -m unittest discover -s tests"""
import os
import tempfile
import unittest
from unittest import mock

from PIL import Image
from docx import Document

from _common import TEMPLATE
import yscv_report_generator as g


def unique_cells(doc):
    for t in doc.tables:
        for r in t.rows:
            seen = {}
            for c in r.cells:
                seen[id(c._tc)] = c
            yield from seen.values()


class BuildReportTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        d = cls.tmp.name
        cls.p1 = os.path.join(d, 'a.jpg')
        Image.new('RGB', (400, 200), 'red').save(cls.p1)
        cls.p2 = os.path.join(d, 'b.jpg')
        im = Image.new('RGB', (400, 200), 'blue')
        ex = im.getexif()
        ex[0x0112] = 6
        im.save(cls.p2, exif=ex)
        cls.p3 = os.path.join(d, 'c.png')
        Image.new('RGBA', (100, 100), 'green').save(cls.p3)
        cls.p4 = os.path.join(d, 'bad.jpg')
        with open(cls.p4, 'wb') as f:
            f.write(b'not an image')

        data = {k: f'內容_{k}\n● 第二行_{k}' for k in g.FIELD_NAMES}
        data.update(year='115', month='10', day='12', personnel='王小明', start_year='115',
                    start_month='10', start_day='10', end_year='115', end_month='10', end_day='11',
                    location='排雲山莊')
        photos = {c: [] for c in g.PHOTO_CATEGORIES}
        photos['道路、步道狀況及維護情形'] = [cls.p1, cls.p2, cls.p3]
        photos['其他'] = [cls.p4]
        caps = {'道路、步道狀況及維護情形': {cls.p1: '自訂說明A'}}
        out = os.path.join(d, 'out.docx')
        cls.warnings = g.build_report(TEMPLATE, data, photos, caps, out)
        cls.doc = Document(out)
        cls.text = '\n'.join(c.text for c in unique_cells(cls.doc))

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_each_field_filled_exactly_once(self):
        for key in g.FIELD_NAMES:
            with self.subTest(key=key):
                self.assertEqual(self.text.count(f'內容_{key}'), 1)

    def test_dates(self):
        self.assertIn('115年10月12日', self.text)
        self.assertIn('115年10月10日至115年10月11日', self.text)

    def test_no_double_bullet(self):
        self.assertNotIn('● ●', self.text)

    def test_captions(self):
        self.assertIn('自訂說明A', self.text)
        self.assertNotIn('[照片說明]', self.text)  # 預設說明字樣現在是空白

    def test_images_and_exif(self):
        self.assertEqual(len(self.doc.inline_shapes), 3)
        # 3 張照片中只有 EXIF 旋轉過的 b.jpg 是直式；照片依使用者排的順序（a、b、c），所以是第 2 張
        portrait = [s for s in self.doc.inline_shapes if s.height > s.width]
        self.assertEqual(len(portrait), 1)
        self.assertIs(portrait[0]._inline, self.doc.inline_shapes[1]._inline)

    def test_bad_image_warns_not_crashes(self):
        self.assertTrue(any('bad.jpg' in w for w in self.warnings))

    def test_single_photo_heading(self):
        n = sum('九、服勤照片' in p.text for p in self.doc.paragraphs) + self.text.count('九、服勤照片')
        self.assertEqual(n, 1)

    def test_missing_field_warns(self):
        with tempfile.TemporaryDirectory() as d:
            tpl = os.path.join(d, 't.docx')
            doc = Document(TEMPLATE)
            for c in unique_cells(doc):
                for p in c.paragraphs:
                    for r in p.runs:
                        r.text = r.text.replace('六、登山遊客反應意見：', '')
            doc.save(tpl)
            data = {k: '' for k in g.FIELD_NAMES}
            data.update(year='1', month='1', day='1', start_year='1', start_month='1', start_day='1',
                        end_year='1', end_month='1', end_day='1', personnel='', location='', feedback='x')
            warns = g.build_report(tpl, data, {}, {}, os.path.join(d, 'o.docx'))
            self.assertTrue(any('六、登山遊客反應意見' in w for w in warns))


class PrepareImageTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def make(self, name, size, exif_orientation=None, mode='RGB'):
        path = os.path.join(self.tmp.name, name)
        im = Image.effect_noise(size, 80).convert(mode)  # 雜訊圖：不易壓縮，能反映檔案大小差異
        if exif_orientation:
            ex = im.getexif()
            ex[0x0112] = exif_orientation
            im.save(path, exif=ex)
        else:
            im.save(path)
        return path

    def test_small_image_returned_untouched(self):
        p = self.make('s.jpg', (800, 600))
        src, size = g.prepare_image(p)
        self.assertEqual(src, p)
        self.assertEqual(size, (800, 600))

    def test_large_image_downscaled_keeps_aspect(self):
        p = self.make('l.jpg', (4000, 3000))
        out, size = g.prepare_image(p)
        self.assertEqual(size, (g.MAX_IMAGE_WIDTH_PX, round(3000 * g.MAX_IMAGE_WIDTH_PX / 4000)))
        with Image.open(out) as im:
            self.assertEqual(im.width, g.MAX_IMAGE_WIDTH_PX)
            self.assertEqual(im.height, round(3000 * g.MAX_IMAGE_WIDTH_PX / 4000))
        out.seek(0, 2)
        self.assertLess(out.tell(), os.path.getsize(p))

    def test_large_rotated_image_is_rotated_then_scaled(self):
        p = self.make('r.jpg', (4000, 3000), exif_orientation=6)  # 轉正後 3000x4000（直式）
        with Image.open(g.prepare_image(p)[0]) as im:
            self.assertEqual(im.width, g.MAX_IMAGE_WIDTH_PX)
            self.assertGreater(im.height, im.width)

    def test_large_png_with_alpha_stays_png(self):
        p = os.path.join(self.tmp.name, 'a.png')
        Image.new('RGBA', (3000, 1000), (0, 255, 0, 128)).save(p)
        with Image.open(g.prepare_image(p)[0]) as im:
            self.assertEqual(im.format, 'PNG')
            self.assertEqual(im.width, g.MAX_IMAGE_WIDTH_PX)

    def test_docx_size_much_smaller_for_large_photos(self):
        p = self.make('big.jpg', (4000, 3000))
        data = {k: '' for k in g.FIELD_NAMES}
        data.update(year='1', month='1', day='1', start_year='1', start_month='1', start_day='1',
                    end_year='1', end_month='1', end_day='1', personnel='', location='')
        photos = {c: [] for c in g.PHOTO_CATEGORIES}
        photos['其他'] = [p, p]
        out = os.path.join(self.tmp.name, 'o.docx')
        g.build_report(TEMPLATE, data, photos, {}, out)
        self.assertLess(os.path.getsize(out), os.path.getsize(p))


def make_item(w, h, caption='c', fit=3.4, max_h=4.7):
    item = g.PhotoItem(path='x', caption=caption, px_w=w, px_h=h)
    g.size_photo(item, fit, max_h)
    return item


def plan(categories, page_h=10.4, start_y=0.0, **kwargs):
    return g.plan_pages(categories, page_h, start_y, TABLE_W, 4.7, **kwargs)


def captions_of(pages):
    return [[p.caption for p in row.items] for page in pages for row in page]


page_height = g.page_height


TABLE_W = 7.2     # 每格一半是 3.6，扣掉邊距剛好 3.4


class LayoutTest(unittest.TestCase):
    PAGE_H = 10.4

    def test_landscape_fits_cell_width(self):
        item = make_item(4000, 3000)
        self.assertAlmostEqual(item.img_w, 3.4)
        self.assertAlmostEqual(item.img_h, 3.4 * 0.75)

    def test_portrait_fits_width_but_is_capped_by_height(self):
        normal = make_item(3000, 4000)  # 3:4 -> 高 4.53 < 4.7
        self.assertAlmostEqual(normal.img_w, 3.4)
        tall = make_item(1000, 3000)  # 1:3 -> 以高度上限縮小
        self.assertAlmostEqual(tall.img_h, 4.7)
        self.assertAlmostEqual(tall.img_w, 4.7 / 3)

    def test_rows_follow_the_users_order_and_never_mix_orientations(self):
        spec = [(4, 3), (3, 4), (4, 3), (4, 3), (3, 4), (3, 4), (3, 4), (4, 3)]  # 橫 直 橫 橫 直 直 直 橫
        rows = captions_of(plan({'a': [make_item(w, h, caption=str(i)) for i, (w, h) in enumerate(spec)]}))
        self.assertEqual([c for r in rows for c in r], [str(i) for i in range(8)])       # 順序完全沒變
        self.assertEqual(rows, [['0'], ['1'], ['2', '3'], ['4', '5', '6'], ['7']])       # 三張直式並排，不留落單的一張

    def test_many_shapes_keep_order_orientation_categories_and_page_height(self):
        import random
        rnd = random.Random(7)
        for _ in range(60):
            cats = {name: [make_item(*rnd.choice([(4, 3), (3, 4), (2, 1), (1, 3), (9, 16)]),
                                     caption=f'{name}{i}' + 'c' * rnd.randint(0, 80))
                           for i in range(rnd.randint(0, 7))] for name in 'abcde'}
            page_h, start_y = rnd.choice([9.0, 10.4, 12.0]), rnd.choice([0, 0.45])
            pages = plan(cats, page_h, start_y)
            self.assertEqual([c for r in captions_of(pages) for c in r],
                             [p.caption for items in cats.values() for p in items])      # 順序與分類都沒被打散
            for n, page in enumerate(pages):
                self.assertLessEqual(page_height(page) + (0 if n else start_y), page_h + 1e-6)
                for row in page:
                    self.assertEqual(len({p.landscape for p in row.items}), 1)           # 同一列同方向
                    self.assertLessEqual(len(row.items), 2 if row.items[0].landscape else 3)
                    for p in row.items:
                        self.assertAlmostEqual(p.img_w / p.img_h, p.px_w / p.px_h)       # 比例不變
                        self.assertLessEqual(p.img_w, row.fit_width + 1e-6)              # 不超出儲存格

    def test_portraits_per_row_follow_the_choice(self):
        def sizes(count, per_row):
            pages = plan({'a': [make_item(3, 4) for _ in range(count)]}, portrait_per_row=per_row)
            return sorted((len(r.items) for page in pages for r in page), reverse=True)
        self.assertEqual([sizes(n, 3) for n in (1, 2, 3, 4, 5, 6)], [[1], [2], [3], [2, 2], [3, 2], [3, 3]])   # 不留落單的一張
        self.assertEqual([sizes(n, 2) for n in (1, 2, 3, 4, 5)], [[1], [2], [2, 1], [2, 2], [2, 2, 1]])

    def test_photos_continue_right_after_the_text(self):
        items = [make_item(4, 3) for _ in range(6)]
        pages = plan({'a': items}, start_y=0.45, text_y=1.0)
        self.assertTrue(pages[0])                                    # 文字只占 1 吋：照片接在同一頁
        self.assertLessEqual(page_height(pages[0]) + 1.45, self.PAGE_H + 1e-6)
        pages = plan({'a': items}, start_y=0.45, text_y=9.5)
        self.assertEqual(pages[0], [])                               # 剩不到一列照片的高度：從新的一頁開始
        self.assertEqual(sum(len(r.items) for page in pages for r in page), 6)

    def test_row_that_almost_fits_is_pulled_onto_the_page(self):
        # 橫 2 列＋直 1 列：照原本大小會超過一頁，差一點放不下的那列以前會整列推到下一頁
        items = [make_item(4, 3) for _ in range(4)] + [make_item(3, 4) for _ in range(2)]
        self.assertGreater(sum(r.preferred + r.text_h for r in plan({'a': items})[0]) + g.HEADER_H, self.PAGE_H)
        self.assertEqual(len(plan({'a': items})), 1)

    def test_pages_before_the_last_are_filled(self):
        spec = [(3, 4)] * 5 + [(4, 3)] * 4 + [(9, 16)] * 3 + [(16, 9)] * 3 + [(3, 4)] * 6
        pages = plan({'a': [make_item(w, h) for w, h in spec]})
        self.assertGreater(len(pages), 2)
        for page in pages[:-1]:
            self.assertLess(self.PAGE_H - page_height(page), 0.5)

    def test_photos_are_not_shrunk_when_there_is_no_need(self):
        items = [make_item(4, 3) for _ in range(4)]                  # 只有一頁、放得下：維持填滿儲存格寬度
        plan({'a': items})
        self.assertTrue(all(abs(p.img_w - 3.4) < 1e-9 for p in items))

    def test_oversized_caption_still_gets_a_page(self):
        pages = plan({'a': [make_item(4, 3, caption='長' * 2000), make_item(3, 4)]})
        self.assertEqual(sum(len(r.items) for page in pages for r in page), 2)
        self.assertEqual(plan({'a': []}), [])

    def test_large_report_is_planned_quickly(self):
        import time
        shapes = [(16, 9)] * 80 + [(3, 4)] * 80 + [(4, 1)] * 40
        started = time.perf_counter()
        plan({'a': [make_item(w, h) for w, h in shapes]})
        self.assertLess(time.perf_counter() - started, 5)

    def test_small_pixel_photos_are_zoomed_in_to_fill_the_cell(self):
        small = make_item(40, 30)            # 像素很少的照片也要放大到填滿儲存格寬度
        self.assertAlmostEqual(small.img_w, 3.4)
        tall_small = make_item(10, 40)       # 又細又高：放大到高度上限
        self.assertAlmostEqual(tall_small.img_h, 4.7)

    def test_caption_height_grows_with_text(self):
        self.assertLess(g.caption_height('短', 20), g.caption_height('長' * 45, 20))


class MoveItemTest(unittest.TestCase):
    def test_move_down_up_and_same(self):
        seq = ['a', 'b', 'c', 'd']
        g.move_item(seq, 0, 2)
        self.assertEqual(seq, ['b', 'c', 'a', 'd'])
        g.move_item(seq, 3, 0)
        self.assertEqual(seq, ['d', 'b', 'c', 'a'])
        g.move_item(seq, 1, 1)
        self.assertEqual(seq, ['d', 'b', 'c', 'a'])


class ReportPhotoOrderTest(unittest.TestCase):
    def test_photos_appear_in_the_report_in_the_users_order_with_mixed_orientations(self):
        with tempfile.TemporaryDirectory() as d:
            shapes_spec = [(200, 400), (400, 200), (200, 400), (400, 200), (300, 300)]  # 直、橫、直、橫、正方
            paths = []
            for i, size in enumerate(shapes_spec):
                path = os.path.join(d, f'{i}.png')
                Image.new('RGB', size, 'red').save(path)
                paths.append(path)
            data = {k: '' for k in g.FIELD_NAMES}
            data.update(year='115', month='10', day='12', personnel='王', start_year='115', start_month='10',
                        start_day='10', end_year='115', end_month='10', end_day='11', location='甲')
            files = {c: [] for c in g.PHOTO_CATEGORIES}
            files[g.PHOTO_CATEGORIES[0]] = paths
            out = os.path.join(d, 'o.docx')
            g.build_report(TEMPLATE, data, files, {}, out)
            shapes = Document(out).inline_shapes
            self.assertEqual(len(shapes), 5)
            orientation = ['直' if s.height > s.width else '橫' for s in shapes]
            self.assertEqual(orientation, ['直', '橫', '直', '橫', '橫'])  # 跟使用者排的順序一樣，沒有把橫式或直式集中
            # 每張各自成列（相鄰兩張方向都不同或各自落單）：第 4、5 張（橫、正方＝橫式）才會並排
            tables = Document(out).tables
            photo_rows = [r for tb in tables[1:] for r in tb.rows[1:]]
            counts = [len(r._tr.xpath('.//w:drawing')) for r in photo_rows]
            self.assertEqual([n for n in counts if n], [1, 1, 1, 2])  # 說明列沒有圖片，略過


class OrderKeptTest(unittest.TestCase):
    def test_user_order_is_kept(self):
        items = [make_item(4, 3, caption=f'L{i}') for i in range(4)]
        self.assertEqual(captions_of(plan({'a': items}, 30)), [['L0', 'L1'], ['L2', 'L3']])
        items.reverse()  # 使用者把順序調換 -> 版面跟著變
        self.assertEqual(captions_of(plan({'a': items}, 30)), [['L3', 'L2'], ['L1', 'L0']])


class ParallelPhotoTest(unittest.TestCase):
    def test_order_failures_and_fast_decoding(self):
        with tempfile.TemporaryDirectory() as d:
            paths = []
            for i in range(12):
                path = os.path.join(d, f'{i}.jpg')
                Image.new('RGB', (4000, 3000) if i % 2 else (3000, 4000), (i * 20, 0, 0)).save(path)
                paths.append(path)
            with open(paths[5], 'wb') as f:
                f.write(b'broken')
            warnings = []
            items = g._load_photos({'a': paths}, {'a': {paths[3]: '說明'}}, 3.4, 4.7, warnings)['a']
            self.assertEqual([p.path for p in items], paths)                     # 同時處理，順序不變
            self.assertEqual([i for i, p in enumerate(items) if p.failed], [5])
            self.assertEqual((len(warnings), items[3].caption), (1, '說明'))
            for i, item in enumerate(items):
                if i != 5:
                    self.assertEqual((item.px_w, item.px_h), (1200, 900) if i % 2 else (1200, 1600))
                    self.assertLess(abs(Image.open(item.source).getpixel((5, 5))[0] - i * 20), 4)   # 沒有拿錯照片


class PhotoSectionPositionTest(unittest.TestCase):
    """「九、服勤照片」接在文字後面，不留大片空白。"""

    def heading_breaks(self, measure, count=2):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, 'a.png')
            Image.new('RGB', (400, 300), 'red').save(path)
            data = dict.fromkeys(g.FIELD_NAMES, '')
            data.update(dict.fromkeys(('year', 'month', 'day', 'start_year', 'start_month', 'start_day', 'end_year',
                                       'end_month', 'end_day', 'personnel', 'location'), '1'))
            files = {c: [] for c in g.PHOTO_CATEGORIES}
            files['其他'] = [path] * count
            out = os.path.join(d, 'o.docx')
            g.build_report(TEMPLATE, data, files, {}, out, measure=measure)
            heading = next(p for p in Document(out).paragraphs if '九、服勤照片' in p.text)
            fmt = heading.paragraph_format
            self.gap = (fmt.space_before.pt if fmt.space_before else 0) / 72
            return bool(fmt.page_break_before)

    def test_break_only_when_the_photos_do_not_fit(self):
        self.assertFalse(self.heading_breaks(lambda doc: lambda: 3.0))       # 文字在 3 吋處結束：同一頁接著放
        self.assertTrue(self.heading_breaks(lambda doc: lambda: 10.5))       # 已經到頁尾
        self.assertTrue(self.heading_breaks(lambda doc: lambda: None))       # 量不到（沒有 Word）
        self.assertTrue(self.heading_breaks(None))

    def test_heading_is_the_last_paragraph_when_measured(self):
        seen = []
        self.heading_breaks(lambda doc: seen.append(doc.paragraphs[-1].text) or (lambda: 3.0))
        self.assertEqual(seen, ['九、服勤照片'])

    def test_blank_line_between_text_and_heading(self):
        self.heading_breaks(lambda doc: lambda: 3.0)
        self.assertAlmostEqual(self.gap, g.MAX_TEXT_GAP, places=2)   # 照片下面還很空：最多空兩行
        self.heading_breaks(lambda doc: lambda: 3.0, count=20)
        self.assertGreaterEqual(self.gap, g.TEXT_GAP - 0.01)         # 照片排滿也至少空一行
        self.assertLessEqual(self.gap, g.MAX_TEXT_GAP + 0.01)
        self.heading_breaks(lambda doc: lambda: 0.5)
        self.assertEqual(self.gap, 0)                                # 標題本來就在頁首：不用空行

    def test_word_failures_are_reported_without_hanging(self):
        script = g._WORD_SCRIPT.replace('Word.Application', 'Word.ApplicationNotInstalled')
        with mock.patch.object(g, '_WORD_SCRIPT', script), g.WordSession() as word:
            self.assertIsNone(word.measure(Document())())
            with self.assertRaisesRegex(RuntimeError, '找不到 Microsoft Word'):    # 量位置已經失敗過，轉 PDF 仍要說得出原因
                g.export_pdf('a.docx', 'a.pdf', word)

    def test_word_that_never_answers_times_out(self):
        with mock.patch.object(g, '_WORD_SCRIPT', 'Start-Sleep 60'), g.WordSession() as word:
            self.assertIsNone(word.measure(Document(), timeout=1)())
            word._process.wait(10)                                   # 逾時的背景程序有被結束


class DocumentStructureTest(BuildReportTest):
    """沿用 BuildReportTest 產生的文件，檢查模板結構被正確整理。"""

    def test_heading_page_break_and_photos_follow_heading(self):
        body = list(self.doc.element.body)
        heading = next(e for e in body if e.tag.endswith('}p') and '九、服勤照片' in ''.join(t.text or '' for t in e.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')))
        idx = body.index(heading)
        self.assertTrue(heading.find('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pageBreakBefore') is not None)
        self.assertTrue(body[idx + 1].tag.endswith('}tbl'))  # 照片表格緊接在標題後
        self.assertTrue(body[idx - 1].tag.endswith('}tbl'))  # 標題前的空白填充段落已清掉

    def test_no_long_trailing_empty_paragraphs(self):
        body = [e for e in self.doc.element.body if not e.tag.endswith('}sectPr')]
        trailing = 0
        for e in reversed(body):
            if e.tag.endswith('}p') and not any((t.text or '').strip() for t in e.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')):
                trailing += 1
            else:
                break
        self.assertLessEqual(trailing, 1)

    def test_rows_do_not_split_across_pages(self):
        w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        photo_table = self.doc.tables[-1]
        self.assertTrue(all(r._tr.find(f'.//{w}cantSplit') is not None for r in photo_table.rows))
        self.assertIsNotNone(photo_table.rows[0]._tr.find(f'.//{w}tblHeader'))


class ContentLinesTest(unittest.TestCase):
    def test_lines_are_kept_as_typed(self):
        # 項目符號/編號由使用者在編輯區自己加，填表時不再自動補符號
        self.assertEqual(g.content_lines(''), [''])
        self.assertEqual(g.content_lines(' a \n\n● b\n1. c'), ['a', '', '● b', '1. c'])


class ListToolsTest(unittest.TestCase):
    def test_toggle_bullets_add_and_remove(self):
        lines = ['a', '', 'b']
        added = g.toggle_bullets(lines)
        self.assertEqual(added, ['● a', '', '● b'])
        self.assertEqual(g.toggle_bullets(added), ['a', '', 'b'])

    def test_toggle_bullets_mixed_selection_adds_to_all(self):
        self.assertEqual(g.toggle_bullets(['● a', 'b']), ['● a', '● b'])

    def test_toggle_numbers_sequence_skips_blank_lines(self):
        numbered = g.toggle_numbers(['a', '', 'b', 'c'])
        self.assertEqual(numbered, ['1. a', '', '2. b', '3. c'])
        self.assertEqual(g.toggle_numbers(numbered), ['a', '', 'b', 'c'])

    def test_default_bullet_is_solid_circle_and_dot_is_gone_from_menu(self):
        self.assertEqual(g.BULLET_CHOICES[0], ('●', '實心圓形'))
        self.assertEqual([name for _, name in g.BULLET_CHOICES], ['實心圓形', '實心菱形', '實心方塊'])
        self.assertNotIn('•', g.BULLET_SYMBOLS)
        self.assertEqual(g.toggle_bullets(['a']), ['● a'])

    def test_legacy_small_dot_is_still_recognised(self):
        self.assertTrue(g.LIST_MARKER_RE.match('• 舊的項目'))
        self.assertEqual(g.strip_list_marker('• 舊的項目'), '舊的項目')
        self.assertEqual(g.toggle_bullets(['• a', 'b']), ['● a', '● b'])  # 改選實心圓形會把舊的小圓點換掉
        self.assertEqual(g.continue_list('• 舊的項目'), ('continue', '• '))
        ind = g._build_content_paragraph('• 舊的項目').find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr').find(
            '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ind')
        self.assertEqual(ind.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hanging'), '240')

    def test_bullet_with_chosen_symbol(self):
        added = g.toggle_bullets(['a', '', 'b'], '◆')
        self.assertEqual(added, ['◆ a', '', '◆ b'])
        self.assertEqual(g.toggle_bullets(added, '◆'), ['a', '', 'b'])  # 同一個符號再選一次 = 取消

    def test_choosing_another_symbol_replaces_the_old_one(self):
        self.assertEqual(g.toggle_bullets(['◆ a', '● b', '1. c'], '■'), ['■ a', '■ b', '■ c'])

    def test_remove_list_markers(self):
        self.assertEqual(g.remove_list_markers(['◆ a', '', '2. b', '- c', '一般']), ['a', '', 'b', 'c', '一般'])

    def test_every_dropdown_symbol_is_recognised_as_a_marker(self):
        for symbol, _ in g.BULLET_CHOICES:
            line = f'{symbol} 內容'
            with self.subTest(symbol=symbol):
                self.assertTrue(g.LIST_MARKER_RE.match(line))
                self.assertEqual(g.strip_list_marker(line), '內容')
                self.assertEqual(g.continue_list(line), ('continue', f'{symbol} '))
                self.assertEqual(g.continue_list(f'{symbol} '), ('end', ''))

    def test_hyphen_needs_space_to_count_as_marker(self):
        self.assertIsNone(g.LIST_MARKER_RE.match('-3 度'))
        self.assertEqual(g.strip_list_marker('-3 度'), '-3 度')
        self.assertEqual(g.continue_list('-3 度'), (None, ''))
        self.assertTrue(g.LIST_MARKER_RE.match('- 項目'))

    def test_switch_between_bullets_and_numbers(self):
        self.assertEqual(g.toggle_numbers(['● a', '● b']), ['1. a', '2. b'])
        self.assertEqual(g.toggle_bullets(['1. a', '2. b']), ['● a', '● b'])

    def test_continue_list(self):
        self.assertEqual(g.continue_list('● 山屋正常'), ('continue', '● '))
        self.assertEqual(g.continue_list('2. 水塔滿水'), ('continue', '3. '))
        self.assertEqual(g.continue_list('● '), ('end', ''))
        self.assertEqual(g.continue_list('3. '), ('end', ''))
        self.assertEqual(g.continue_list('一般文字'), (None, ''))


class OutputNameTest(unittest.TestCase):
    BASE = dict(start_year='115', start_month='9', start_day='25',
                end_year='115', end_month='9', end_day='28', location='排雲山莊')

    def test_roc_date_range(self):
        d = dict(self.BASE)
        self.assertEqual(g.roc_date_range(d), '1150925-28')
        d.update(end_day='25')
        self.assertEqual(g.roc_date_range(d), '1150925')
        d.update(end_month='10', end_day='2')
        self.assertEqual(g.roc_date_range(d), '1150925-1002')
        d.update(end_year='116', end_month='1', end_day='3')
        self.assertEqual(g.roc_date_range(d), '1150925-1160103')

    def test_default_output_name(self):
        self.assertEqual(g.default_output_name(self.BASE), '1150925-28_排雲山莊協勤回報單')

    def test_invalid_filename_chars_removed_and_empty_location(self):
        d = dict(self.BASE, location='排雲/山:莊?')
        self.assertEqual(g.default_output_name(d), '1150925-28_排雲山莊協勤回報單')
        d = dict(self.BASE, location='')
        self.assertEqual(g.default_output_name(d), '1150925-28_協勤回報單')


class FormattingTest(BuildReportTest):
    """填入內容後，模板原有格式要保留；新增內容依參考回報單格式（標楷體 12pt、固定行高 22pt）。"""

    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

    def _paragraphs(self, startswith):
        for c in unique_cells(self.doc):
            for p in c.paragraphs:
                if p.text.startswith(startswith):
                    return c, p
        self.fail(startswith)

    def test_template_headings_keep_bold_and_14pt(self):
        _, heading = self._paragraphs('三、自然資源狀況')
        self.assertTrue(all(r.font.bold for r in heading.runs))
        self.assertEqual(heading.runs[0].font.size.pt, 14)

    def test_fill_date_is_centered_and_service_date_is_left_aligned_in_word(self):
        _, p = self._paragraphs('115年10月12日')
        jc = p._p.pPr.find(self.W + 'jc')
        self.assertIsNotNone(jc)
        self.assertEqual(jc.get(self.W + 'val'), 'center')  # 填表日期置中
        _, p = self._paragraphs('115年10月10日至115年10月11日')
        jc = p._p.pPr.find(self.W + 'jc')
        self.assertIsNotNone(jc)
        self.assertEqual(jc.get(self.W + 'val'), 'left')    # 協勤日期靠左

    def test_question_placeholder_is_removed(self):
        self.assertNotIn('因為', self.text)
        self.assertNotIn('1.相關疑問', self.text)
        self.assertIn('八、相關疑問與解答', self.text)
        self.assertEqual(self.text.count('內容_questions'), 1)

    def test_question_placeholder_is_removed_even_when_questions_are_empty(self):
        d = tempfile.mkdtemp()
        data = {k: '' for k in g.FIELD_NAMES}
        data.update(year='115', month='10', day='12', personnel='王', start_year='115', start_month='10',
                    start_day='10', end_year='115', end_month='10', end_day='11', location='排雲山莊')
        out = os.path.join(d, 'empty.docx')
        g.build_report(TEMPLATE, data, {c: [] for c in g.PHOTO_CATEGORIES}, {}, out)
        text = chr(10).join(c.text for c in unique_cells(Document(out)))
        self.assertNotIn('因為', text)
        self.assertNotIn('1.相關疑問', text)
        self.assertIn('八、相關疑問與解答', text)

    def test_is_question_placeholder_matches_both_ellipsis_styles(self):
        self.assertTrue(g.is_question_placeholder('1.相關疑問？答：因為……。'))
        self.assertTrue(g.is_question_placeholder('1.相關疑問？答：因為......。'))
        self.assertFalse(g.is_question_placeholder('1.雲海什麼時候最漂亮？答：清晨。'))
        self.assertFalse(g.is_question_placeholder('八、相關疑問與解答：'))

    def test_personnel_and_location_are_not_changed_to_center(self):
        _, p = self._paragraphs('王小明')
        jc = p._p.pPr.find(self.W + 'jc') if p._p.pPr is not None else None
        self.assertTrue(jc is None or jc.get(self.W + 'val') != 'center')

    def test_title_and_date_alignment_kept(self):
        _, title = self._paragraphs('玉山國家公園高山保育志工協勤回報單')
        self.assertTrue(title.runs[0].font.bold)
        _, date = self._paragraphs('115年10月12日')
        self.assertIsNotNone(date._p.pPr.find(self.W + 'jc'))  # 右對齊沒有被洗掉

    def test_header_values_use_kai_and_keep_template_size(self):
        _, name = self._paragraphs('王小明')
        run = name.runs[0]
        rfonts = run._r.rPr.rFonts
        for attr in ('ascii', 'hAnsi', 'eastAsia'):
            self.assertEqual(rfonts.get(self.W + attr), '標楷體')
        self.assertEqual(run.font.size.pt, 14)

    def test_content_paragraph_format(self):
        _, p = self._paragraphs('● 第二行_road_status')  # 使用者自己加的項目符號
        run = p.runs[0]
        self.assertEqual(run.font.size.pt, 12)
        self.assertEqual(run._r.rPr.rFonts.get(self.W + 'eastAsia'), '標楷體')
        spacing = p._p.pPr.find(self.W + 'spacing')
        self.assertEqual(spacing.get(self.W + 'line'), '440')
        self.assertEqual(spacing.get(self.W + 'lineRule'), 'exact')
        ind = p._p.pPr.find(self.W + 'ind')
        self.assertEqual(ind.get(self.W + 'hanging'), '240')

    def test_plain_line_has_no_hanging_indent_and_no_auto_bullet(self):
        _, p = self._paragraphs('內容_road_status')  # 使用者沒加符號 -> 不會被自動加上「● 」
        self.assertFalse(p.text.startswith('●'))
        ind = p._p.pPr.find(self.W + 'ind')
        self.assertEqual(ind.get(self.W + 'left'), '480')
        self.assertIsNone(ind.get(self.W + 'hanging'))

    def test_any_dropdown_symbol_gets_hanging_indent_in_report(self):
        for symbol, _ in g.BULLET_CHOICES:
            ind = g._build_content_paragraph(f'{symbol} 內容').find(self.W + 'pPr').find(self.W + 'ind')
            with self.subTest(symbol=symbol):
                self.assertEqual(ind.get(self.W + 'hanging'), '240')

    def test_numbered_line_hanging_indent(self):
        doc_p = g._build_content_paragraph('1. 項目')
        ind = doc_p.find(self.W + 'pPr').find(self.W + 'ind')
        self.assertEqual(ind.get(self.W + 'hanging'), '360')

    def test_content_is_inserted_right_after_label(self):
        _, label = self._paragraphs('1、道路、步道狀況及維護情形：')
        nxt = label._p.getnext()
        self.assertIn('內容_road_status', ''.join(t.text or '' for t in nxt.iter(self.W + 't')))

    def test_cell_is_not_flattened(self):
        # 舊作法用 cell.text 重組整格，標題的粗體會消失；現在標題與內容是不同段落
        cell, _ = self._paragraphs('三、自然資源狀況')
        self.assertGreater(len(cell.paragraphs), 3)


if __name__ == '__main__':
    unittest.main()


class LabelColumnTest(unittest.TestCase):
    def test_label_column_widened_and_table_width_unchanged(self):
        doc = Document(TEMPLATE)
        table = doc.tables[0]
        grid_before = [int(c.get(g.qn('w:w'))) for c in table._tbl.tblGrid.findall(g.qn('w:gridCol'))]
        g.widen_label_column(table)
        grid = [int(c.get(g.qn('w:w'))) for c in table._tbl.tblGrid.findall(g.qn('w:gridCol'))]
        self.assertEqual(grid[0], g.LABEL_COLUMN_TWIPS)
        self.assertEqual(sum(grid), sum(grid_before))
        # 每一列的儲存格寬度加起來仍等於整個表格寬度
        for tr in table._tbl.findall(g.qn('w:tr')):
            total = sum(int(tc.find(g.qn('w:tcPr')).find(g.qn('w:tcW')).get(g.qn('w:w')))
                        for tc in tr.findall(g.qn('w:tc')))
            self.assertEqual(total, sum(grid))
        # 「協勤人員姓名：」14pt 共 7 個全形字，要放得下一行（寬度 = 欄寬 - 左右邊距各 108 twips）
        self.assertGreaterEqual(grid[0] - 216, 7 * 14 * 20)

    def test_is_idempotent(self):
        doc = Document(TEMPLATE)
        g.widen_label_column(doc.tables[0])
        once = [c.get(g.qn('w:w')) for c in doc.tables[0]._tbl.tblGrid.findall(g.qn('w:gridCol'))]
        g.widen_label_column(doc.tables[0])
        twice = [c.get(g.qn('w:w')) for c in doc.tables[0]._tbl.tblGrid.findall(g.qn('w:gridCol'))]
        self.assertEqual(once, twice)
