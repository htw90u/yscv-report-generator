#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
玉山保育志工回報單產生器 - GUI版本
提供圖形化介面供使用者輸入資料並加入照片
"""

import argparse
import base64
import copy
import io
import json
import logging
import math
import os
import queue
import re
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import datetime, timedelta
from tkinter import ttk, filedialog, scrolledtext
from tkinter import messagebox as native_messagebox
from tkinter import font as tkfont

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from PIL import Image, ImageDraw, ImageOps, ImageTk

import yscv_updates

APP_TITLE = '玉山保育志工回報單產生器'
VERSION = '1.2'
ROC_YEAR_OFFSET = 1911  # 民國年 + 1911 = 西元年
FROZEN = bool(getattr(sys, 'frozen', False))     # 打包成 .exe（PyInstaller）執行時是 True
# 唯讀資源（範本、字型、圖示）的位置：打包後在 PyInstaller 的內部資料夾（執行時才解開或唯讀），不能寫入
BASE_DIR = getattr(sys, '_MEIPASS', None) if FROZEN else None
BASE_DIR = BASE_DIR or os.path.dirname(os.path.abspath(__file__))


def user_data_dir():
    """使用者資料（設定、自動存檔、除錯記錄）的資料夾。直接跑 .py 時就是程式資料夾（和以前一樣）；
    打包成 .exe 後改放 %LOCALAPPDATA% 底下的 yscv-report-generator 資料夾（程式資料夾可能唯讀，例如放在 Program Files）。"""
    if not FROZEN:
        return BASE_DIR
    root = os.environ.get('LOCALAPPDATA') or os.path.expanduser('~')
    return os.path.join(root, 'yscv-report-generator')


def default_save_dir():
    """存檔對話框一開始的資料夾：直接跑 .py 時是程式資料夾；打包後是「文件」資料夾（沒有就用家目錄）。"""
    if not FROZEN:
        return BASE_DIR
    documents = os.path.join(os.path.expanduser('~'), 'Documents')
    return documents if os.path.isdir(documents) else os.path.expanduser('~')


DATA_DIR = user_data_dir()


def ensure_parent_dir(path):
    """寫檔前確認所在資料夾存在（第一次執行時 %LOCALAPPDATA% 底下的資料夾還沒建立）。"""
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)

# 固定使用的模板（與程式放在同一個資料夾）
TEMPLATE_PATH = os.path.join(BASE_DIR, '保育巡查回報單.docx')
GUI_FONT_DELTA = 2  # 產生器介面的字體在系統預設上加大的點數
LIST_MENU_EXTRA_PT = 1  # 「項目符號/編號」下拉選單比其他介面文字再大幾點
GUI_FONT_WEIGHT = 'normal'  # 一般介面字型粗細；只有分頁標題與各頁標題用粗體（見 _apply_theme）
# 介面字型：芫荽 Iansui（SIL OFL 授權，字型檔與授權文字放在 fonts/，執行時私下載入、不安裝到系統）
# 只有 Regular 一個字重；介面不使用粗體（模擬的粗體邊緣不好看），強調改用字級與顏色
FONT_DIR = os.path.join(BASE_DIR, 'fonts')
FONT_FILES = ('Iansui-Regular.ttf',)
FONT_LICENSE = 'OFL-Iansui.txt'
FONT_FAMILY = 'Iansui'
FALLBACK_FONT_FAMILY = 'Microsoft JhengHei UI'
# 使用者可以選的介面字型：顯示名稱 -> 字型家族名稱（預設的排最前面）；選擇在入口選單，記在設定檔（鍵 font）
FONT_CHOICES = {'微軟正黑體': FALLBACK_FONT_FAMILY, '芫荽': FONT_FAMILY}
DEFAULT_FONT_NAME = '微軟正黑體'
LOG_FILE = os.path.join(DATA_DIR, 'yscv_report_generator.log')
LOG_FORMAT = '%(asctime)s - %(levelname)s - %(message)s'


def setup_logging(debug=False):
    """平常只把警告與錯誤印在命令列，不產生記錄檔；除錯模式（-d、-D、--debug）才把完整的執行記錄寫進 LOG_FILE。"""
    if debug:
        ensure_parent_dir(LOG_FILE)
        logging.basicConfig(level=logging.DEBUG, format=LOG_FORMAT, force=True,
                            handlers=[logging.FileHandler(LOG_FILE, encoding='utf-8'), logging.StreamHandler()])
        logging.info(f"除錯模式：執行記錄寫入 {LOG_FILE}")
    else:
        logging.basicConfig(level=logging.WARNING, format=LOG_FORMAT, force=True)

KAI = '標楷體'
BODY_FONT_PT = 12   # 內容字級（與參考回報單相同，未特別指定時為 12pt）
LINE_TWIPS = 440    # 固定行高 22pt（參考回報單）

DRAFT_VERSION = 1
DEFAULT_AUTOSAVE_PATH = os.path.join(DATA_DIR, 'yscv_report_generator_autosave.json')
AUTOSAVE_INTERVAL_MS = 30_000  # 每 30 秒檢查一次，有變動才寫檔
# 基本資料欄位（同時是 ReportGeneratorGUI 上的屬性名稱）
REPORT_DATE_FIELDS = ('year', 'month', 'day')  # 「填表日期」：自動帶入第一次填表的日期
ENTRY_FIELDS = ['year', 'month', 'day', 'personnel',
                'start_year', 'start_month', 'start_day',
                'end_year', 'end_month', 'end_day', 'location']

# 外觀主題。每個主題：表單背景、分頁（閒置/目前/滑過）、主要按鈕（產生報告）、危險按鈕（清除）。
# 主要與危險按鈕都是「淺底深字」，文字與底色的對比度都達到 WCAG AA（4.5:1 以上）。
THEMES = {
    '柔和淺色': dict(
        mark_missing='#e8a33d', mark_done='#3f9b6a',          # 分頁上的標記：未填＝橘色小圓點、填完＝綠色勾
        bg='#f6f8fb', border='#b5c0d0', heading_fg='#1e3a8a', field_fg='#111827', text='#0b0f19', muted='#374151',
        tab_idle='#e6ecf4', tab_idle_fg='#475569', tab_hover='#d9e3f1',
        tab_active='#cfe0fb', tab_active_fg='#1e3a8a',
        missing_bg='#fff0d4', missing_fg='#7a4300',
        primary='#cdeedd', primary_fg='#14532d', primary_active='#b4e3c9', primary_border='#6fbf96',
        danger='#fde2e2', danger_fg='#991b1b', danger_active='#fbc9c9', danger_border='#e89a9a'),
    # 色弱友善：避開紅綠搭配，改用藍色（主要）與橘色（危險），取自 Okabe-Ito 色盲友善色盤
    '色弱友善': dict(
        mark_missing='#E69F00', mark_done='#0072B2',          # 色弱友善：橘色圓點、藍色勾（不用綠色，Okabe-Ito 色盤）
        bg='#f7f7f5', border='#a8a29e', heading_fg='#003a5c', field_fg='#0c0a09', text='#0c0a09', muted='#44403c',
        tab_idle='#ececea', tab_idle_fg='#44403c', tab_hover='#e0e0dd',
        tab_active='#cfe6f5', tab_active_fg='#003a5c',
        missing_bg='#fbdcc0', missing_fg='#6b2d00',
        primary='#b8dcf2', primary_fg='#00314d', primary_active='#9fd0ee', primary_border='#0072B2',
        danger='#fbdcc0', danger_fg='#6b2d00', danger_active='#f6c79d', danger_border='#D55E00'),
    '高對比': dict(
        mark_missing=None, mark_done=None,                    # 高對比：不用彩色圖，改用跟著分頁文字黑／白走的 ● ✓ 符號
        bg='#ffffff', border='#000000', heading_fg='#000000', field_fg='#000000', text='#000000', muted='#000000',
        tab_idle='#ffffff', tab_idle_fg='#000000', tab_hover='#e5e5e5',
        tab_active='#000000', tab_active_fg='#ffffff',
        missing_bg='#ffd699', missing_fg='#000000',
        primary='#0b3d91', primary_fg='#ffffff', primary_active='#082a66', primary_border='#000000',
        danger='#b34700', danger_fg='#ffffff', danger_active='#8a3700', danger_border='#000000'),
}
DEFAULT_THEME = '柔和淺色'
DEFAULT_SETTINGS_PATH = os.path.join(DATA_DIR, 'yscv_report_generator_settings.json')
DATE_UNIT_PADX = 4     # 年/月/日 單位字左右的間距（對稱）
DATE_RANGE_PADX = 12   # 「至」左右的間距（對稱）
TAB_PADDING = (18, 8)         # 一般分頁內距（左右, 上下）
TAB_PADDING_ACTIVE = (18, 12)  # 目前分頁：左右一樣、上下多一點，看起來比其他分頁更突出
DIALOG_FONT_EXTRA_PT = 2    # 對話框文字比一般介面字級再大幾點（系統的訊息視窗字太小又不能改，所以自己畫）
DIALOG_TEXT_COLUMNS = 46    # 對話框文字區寬度（字元數）
DIALOG_MAX_LINES = 16       # 對話框文字區最多顯示幾行，超過就出現捲動軸
PREVIEW_SIZE = (360, 300)       # 照片預覽區的最小大小（像素）；實際會隨視窗放大，盡量占滿右側
PREVIEW_SOURCE_MAX = (1800, 1400)  # 預覽用的照片快取大小上限（放大視窗時才不會糊）
MAX_IMAGE_WIDTH_PX = 1200  # 照片在文件中寬 2.8 吋，1200px 約 430dpi，已足夠清晰
JPEG_QUALITY = 85

# 照片版面（單位：吋）。橫式/直式照片都以填滿儲存格寬度為原則，並模擬分頁以盡量排滿整頁
CELL_SIDE_PAD = 0.2     # 儲存格左右內距與餘裕
HEADER_H = 0.32         # 分類標題列
SPACER_H = 0.15         # 分類表格之間的間隔
HEADING_H = 0.45        # 「九、服勤照片」標題
PHOTO_ROW_PAD = 0.04
TEXT_GAP = 0.3          # 「八」的文字和「九、服勤照片」在同一頁時，中間空一行
MAX_TEXT_GAP = 0.6      # 照片下面還有空位時，中間最多空到兩行
CAPTION_LINE_H = 0.2    # 說明文字每行高度（12pt）
CAPTION_PAD = 0.08
PHOTO_WORKERS = 6       # 同時處理幾張照片（太多會占用大量記憶體）
GRID_COLS = 6           # 照片表格的格線數：一列放 1、2、3 張都能整除
MAX_ROW_PHOTO_H = 5.5   # 為了填滿頁面而放大時，照片高度的上限（吋）
MIN_SHRINK = {1: 0.7, 2: 0.7, 3: 0.85}   # 為了少留白，照片最多縮到原本高度的幾倍（依一列幾張；3 張並排已經較小）
PAGE_COST = 3.0         # 排版評分：多一頁、一列只有 1 張、縮小、放大各扣幾分（留白是「吋數的平方」）
LONE_COST = 2.5
PAIR_COST = 1.0         # 直式選 3 張並排時，只排 2 張的列要扣分（張數湊不滿 3，或可以避免大片留白時才用）
PORTRAIT_PER_ROW = (3, 2)   # 直式照片每列幾張：可以選的張數，第一個是預設
SHRINK_COST = 1.5
GROW_COST = 0.3
PAGE_SAFETY = 0.25      # 每頁預留的誤差空間，避免估算偏差造成多出一頁

# 產生 Word 時照片章節的順序（與畫面上放在哪個分頁無關）
PHOTO_CATEGORIES = ['道路、步道狀況及維護情形', '設施狀況及維護情形', '自然資源狀況',
                    '環境清理情形', '遊客宣導與違法情形', '其他']
# 舊版草稿／自動存檔用的分類名稱 -> 現在的名稱（載入時自動轉換，照片不會掉）
LEGACY_PHOTO_CATEGORIES = {'環境清理及遊客宣導情形': '環境清理情形', '遊客違法情形': '遊客宣導與違法情形'}
# 服勤照片分頁裡各分類的小分頁名稱（完整名稱顯示在表格上方）
PHOTO_SHORT_NAMES = {
    '道路、步道狀況及維護情形': '道路/步道', '設施狀況及維護情形': '設施', '自然資源狀況': '自然資源',
    '環境清理情形': '環境清理', '遊客宣導與違法情形': '遊客', '其他': '其他',
}
REPORT_NAMES = {'patrol': '保育巡查回報單', 'tataka': '塔塔加保育宣導回報單', 'ecotoilet': '生態廁所回報單'}
TAB_BASIC = "基本資料"
TAB_PHOTOS = "服勤照片"
TAB_ROAD = "道路/步道"
TAB_FACILITY = "設施"
TAB_NATURE = "自然資源/環境維護/遊客管理"
TAB_FEEDBACK = "遊客意見/心得建議/疑問解答"
# 文字欄位屬於哪個分頁（用於「產生前檢查未填欄位」）
FIELD_TAB = {
    'road_status': TAB_ROAD, 'road_grass': TAB_ROAD, 'road_other': TAB_ROAD,
    'facility_house': TAB_FACILITY, 'facility_sign': TAB_FACILITY, 'facility_bridge': TAB_FACILITY,
    'facility_other': TAB_FACILITY,
    'nature': TAB_NATURE, 'environment': TAB_NATURE, 'violation': TAB_NATURE,
    'feedback': TAB_FEEDBACK, 'reflection': TAB_FEEDBACK, 'questions': TAB_FEEDBACK,
}
MARK_DONE = '✓'      # 已填說明／已填完的記號
MARK_CROPPED = '✂'    # 已裁切的照片，檔名前面的記號
MARK_MISSING = '●'   # 還沒填的記號（實心圓點）（同時搭配淡橘底與文字，不單靠顏色）
PHOTO_TAB_HINT = "（可從檔案總管把照片拖進視窗；點選預覽、拖曳調整順序；在預覽下方輸入說明，按 Enter 跳到下一張；在表格中按 N 跳到下一張未填說明；按 Delete 移除所選照片）"
LOADING_MESSAGE = "正在準備畫面，請稍候…"
FILL_MARGIN_PX = 10     # 填滿分頁時，下方預留的空間
TEXT_MIN_LINES = 2      # 填寫框最少／最多幾行（可用下方的拉桿調整）
TEXT_MAX_LINES = 40
PHOTO_TABLE_ROWS = 10         # 照片表格預設顯示的列數（視窗夠高時會自動撐滿）
PHOTO_TABLE_ROWS_COMPACT = 5  # 螢幕高度不夠時改用的列數
PHOTO_NAME_COL_PX = 240       # 照片表格「檔名」「說明」兩欄的初始寬度（之後會隨表格寬度對半分）
WINDOW_WIDTH = 1340           # 視窗預設寬度（螢幕比較窄時會自動縮小）

# 模板中「標籤後面接內容」的欄位：(標籤文字, 資料 key)
FILL_LABELS = [
    ('1、道路、步道狀況及維護情形：', 'road_status'),
    ('2、道路、步道雜草情形：', 'road_grass'),
    ('3、其他：', 'road_other'),
    ('1、山屋：', 'facility_house'),
    ('2、牌示：', 'facility_sign'),
    ('3、木棧道：', 'facility_bridge'),
    ('4、其他：', 'facility_other'),
    ('數量及周圍環境紀錄等）：', 'nature'),
    ('護宣導等情形）：', 'environment'),
    ('團體與人員）：', 'violation'),
    ('六、登山遊客反應意見：', 'feedback'),
    ('七、協勤心得與建議：', 'reflection'),
]
QUESTION_MARKER = '八、相關疑問與解答：'


def is_question_placeholder(text):
    """範本裡「1.相關疑問？答：因為……。」這行範例文字（省略號可能是 …… 或 ......，所以不比對整句）。"""
    compact = re.sub(r'\s+', '', text)
    return compact.startswith(('1.', '1、', '1．', '１')) and '相關疑問' in compact and '答' in compact

FIELD_NAMES = {
    'road_status': '1、道路、步道狀況及維護情形', 'road_grass': '2、道路、步道雜草情形',
    'road_other': '3、其他（道路步道）', 'facility_house': '1、山屋', 'facility_sign': '2、牌示',
    'facility_bridge': '3、木棧道', 'facility_other': '4、其他（設施）', 'nature': '三、自然資源狀況',
    'environment': '四、環境清理及遊客宣導情形', 'violation': '五、遊客違法情形',
    'feedback': '六、登山遊客反應意見', 'reflection': '七、協勤心得與建議', 'questions': '八、相關疑問與解答',
}


# ---------------------------------------------------------------- 文件處理（不依賴 tkinter）

# 下拉選單提供的項目符號：(符號, 名稱)
BULLET_CHOICES = [('●', '實心圓形'), ('◆', '實心菱形'), ('■', '實心方塊')]
LEGACY_BULLET_SYMBOLS = ['•']  # 舊版的小圓點：仍視為項目符號（按 Enter 會接續同一個符號），但選單不再提供
BULLET_SYMBOLS = [sym for sym, _ in BULLET_CHOICES]
# 其他常見符號（使用者自己貼上的）也當成項目符號處理；連字號類必須後面接空白，避免把「-3度」「—」誤判
_SYMBOL_CHARS = '•·‧◆◇■□●○★☆▲△▼▽※＊*'
_MARKER_PATTERN = rf'(?:[{_SYMBOL_CHARS}]|[-–—](?=\s))'
LIST_MARKER_RE = re.compile(rf'^(?:{_MARKER_PATTERN}|\d+\s*[.、)）]|[一二三四五六七八九十]+、)')
NUMBER_MARKER_RE = re.compile(r'^\d+\s*[.、)）]')
BULLET = BULLET_SYMBOLS[0] + ' '


def content_lines(text):
    """把使用者輸入拆成要寫入文件的行。項目符號與編號由使用者在編輯區自行加入，這裡不再自動補。"""
    return [line.strip() for line in (text or '').split('\n')]


# ---- 編輯區的項目符號 / 編號（純文字處理，方便測試）
_STRIP_MARKER_RE = re.compile(rf'^(?:{_MARKER_PATTERN}\s*|\d+\s*[.、)）]\s*)')


def strip_list_marker(line):
    return _STRIP_MARKER_RE.sub('', line.lstrip(), count=1)


def toggle_bullets(lines, symbol=BULLET_SYMBOLS[0]):
    """全部有內容的行都已是該符號開頭就取消；否則全部換成「符號 + 空白」。空白行不動。"""
    filled = [ln for ln in lines if ln.strip()]
    if filled and all(ln.lstrip().startswith(symbol) for ln in filled):
        return [strip_list_marker(ln) if ln.strip() else ln for ln in lines]
    return [f'{symbol} {strip_list_marker(ln)}' if ln.strip() else ln for ln in lines]


def remove_list_markers(lines):
    return [strip_list_marker(ln) if ln.strip() else ln for ln in lines]


def toggle_numbers(lines):
    """全部有內容的行都已有編號就取消；否則依序加上 1. 2. 3.（空白行不編號）。"""
    filled = [ln for ln in lines if ln.strip()]
    if filled and all(NUMBER_MARKER_RE.match(ln.lstrip()) for ln in filled):
        return [strip_list_marker(ln) if ln.strip() else ln for ln in lines]
    result, n = [], 1
    for ln in lines:
        if ln.strip():
            result.append(f'{n}. {strip_list_marker(ln)}')
            n += 1
        else:
            result.append(ln)
    return result


def continue_list(text_before_cursor):
    """在項目符號/編號的行按 Enter：回傳 ('continue', 下一行前綴)、('end', '')（空項目，結束清單）或 (None, '')。"""
    line = text_before_cursor.lstrip()
    symbol = next((sym for sym in BULLET_SYMBOLS + LEGACY_BULLET_SYMBOLS if line.startswith(sym)), None)
    if symbol and (symbol != '-' or line[1:2].isspace()):
        rest, prefix = line[len(symbol):].strip(), f'{symbol} '
    else:
        m = re.match(r'^(\d+)\s*[.、)）]\s*', line)
        if not m:
            return None, ''
        rest, prefix = line[m.end():].strip(), f'{int(m.group(1)) + 1}. '
    return ('end', '') if not rest else ('continue', prefix)


def set_cell_border(cell):
    """設定儲存格邊框"""
    tcPr = cell._element.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for border_name in ['top', 'left', 'bottom', 'right']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), '000000')
        tcBorders.append(border)
    tcPr.append(tcBorders)


def set_font_kai(run, size=BODY_FONT_PT):
    """標楷體（中英文、數字都用標楷體，與參考回報單一致）。"""
    run.font.name = KAI
    run.font.size = Pt(size)
    run._element.rPr.rFonts.set(qn('w:eastAsia'), KAI)


def _kai_rpr():
    rpr = OxmlElement('w:rPr')
    rfonts = OxmlElement('w:rFonts')
    for attr in ('ascii', 'hAnsi', 'eastAsia'):
        rfonts.set(qn(f'w:{attr}'), KAI)
    rpr.append(rfonts)
    for tag in ('w:sz', 'w:szCs'):
        size = OxmlElement(tag)
        size.set(qn('w:val'), str(BODY_FONT_PT * 2))
        rpr.append(size)
    return rpr


def _build_content_paragraph(text):
    """內容段落：標楷體 12pt、固定行高 22pt（格式依參考回報單）。

    開頭是項目符號或編號的行用懸掛縮排（換行後文字對齊在符號之後），其餘行直接縮排。
    """
    p = OxmlElement('w:p')
    ppr = OxmlElement('w:pPr')
    spacing = OxmlElement('w:spacing')
    spacing.set(qn('w:line'), str(LINE_TWIPS))
    spacing.set(qn('w:lineRule'), 'exact')
    ind = OxmlElement('w:ind')
    if text and NUMBER_MARKER_RE.match(text):
        ind.set(qn('w:left'), '840')
        ind.set(qn('w:hanging'), '360')
    elif text and LIST_MARKER_RE.match(text):
        ind.set(qn('w:left'), '720')
        ind.set(qn('w:hanging'), '240')
    else:
        ind.set(qn('w:left'), '480')
    ppr.append(spacing)
    ppr.append(ind)
    ppr.append(_kai_rpr())
    p.append(ppr)
    if text:
        run = OxmlElement('w:r')
        run.append(_kai_rpr())
        t = OxmlElement('w:t')
        t.text = text
        t.set(qn('xml:space'), 'preserve')
        run.append(t)
        p.append(run)
    return p


def _paragraph_text(element):
    return ''.join(t.text or '' for t in element.iter(qn('w:t')))


def _insert_content_after(paragraph, lines, is_placeholder=None):
    """在 paragraph 後面插入內容段落，並移除其後的空白佔位段落（以及 is_placeholder(文字) 判定為範例文字的段落）。"""
    anchor = paragraph._p
    nxt = anchor.getnext()
    while nxt is not None and nxt.tag == qn('w:p') and (
            _is_empty_paragraph(nxt) or (is_placeholder and is_placeholder(_paragraph_text(nxt)))):
        anchor.getparent().remove(nxt)
        nxt = anchor.getnext()
    for text in lines:
        new = _build_content_paragraph(text)
        anchor.addnext(new)
        anchor = new


def _set_cell_value(cell, text, center=False, left=False):
    """填入基本資料：沿用儲存格原有的段落設定與字型大小（對齊、14pt 等），字型改為標楷體。"""
    paragraphs = cell.paragraphs
    for extra in paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    p = paragraphs[0]
    runs = p.runs
    if runs:
        run = runs[0]
        run.text = text
        for extra in runs[1:]:
            extra._r.getparent().remove(extra._r)
    else:
        run = p.add_run(text)
        ppr = p._p.pPr
        mark = ppr.find(qn('w:rPr')) if ppr is not None else None
        if mark is not None:  # 空儲存格的字型大小記錄在段落標記上
            rpr = run._r.get_or_add_rPr()
            for child in mark:
                rpr.append(copy.deepcopy(child))
    rfonts = run._r.get_or_add_rPr().get_or_add_rFonts()
    for attr in ('ascii', 'hAnsi', 'eastAsia'):
        rfonts.set(qn(f'w:{attr}'), KAI)
    rfonts.attrib.pop(qn('w:hint'), None)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif left:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT


_CLOCKWISE_TRANSPOSE = {90: Image.Transpose.ROTATE_270, 180: Image.Transpose.ROTATE_180, 270: Image.Transpose.ROTATE_90}


def normalize_rotation(degrees):
    """使用者旋轉的角度（順時針）整理成 0、90、180、270。"""
    return int(degrees) % 360 // 90 * 90


def rotate_clockwise(img, degrees):
    """把圖片順時針轉 degrees 度（0/90/180/270）；0 度回傳原圖。"""
    degrees = normalize_rotation(degrees)
    return img.transpose(_CLOCKWISE_TRANSPOSE[degrees]) if degrees else img


CROP_MIN_FRACTION = 0.03   # 裁切範圍的寬、高至少要占原圖的 3%，太小視為沒有裁切


def normalize_crop(crop):
    """裁切範圍 (左, 上, 右, 下)，都是占「轉正後、未旋轉的原圖」的比例（0~1）。
    不合法、太小、或幾乎等於整張圖時回傳 None（＝不裁切）；否則回傳整理好的 4 個 float。"""
    if not crop:
        return None
    try:
        left, top, right, bottom = (min(1.0, max(0.0, float(v))) for v in crop)
    except (TypeError, ValueError):
        return None
    left, right = sorted((left, right))
    top, bottom = sorted((top, bottom))
    if right - left < CROP_MIN_FRACTION or bottom - top < CROP_MIN_FRACTION:
        return None
    if left <= 0.002 and top <= 0.002 and right >= 0.998 and bottom >= 0.998:
        return None
    return (left, top, right, bottom)


def _bounding_rect(points):
    xs, ys = [p[0] for p in points], [p[1] for p in points]
    return (min(xs), min(ys), max(xs), max(ys))


_TO_DISPLAY = {0: lambda x, y: (x, y), 90: lambda x, y: (1 - y, x),
               180: lambda x, y: (1 - x, 1 - y), 270: lambda x, y: (y, 1 - x)}
_FROM_DISPLAY = {0: lambda u, v: (u, v), 90: lambda u, v: (v, 1 - u),
                 180: lambda u, v: (1 - u, 1 - v), 270: lambda u, v: (1 - v, u)}


def crop_to_display(crop, rotation):
    """把「原圖座標」的裁切範圍換成「套用使用者旋轉後畫面」上的範圍（比例）。"""
    left, top, right, bottom = crop
    convert = _TO_DISPLAY[normalize_rotation(rotation)]
    return _bounding_rect([convert(x, y) for x, y in ((left, top), (right, top), (right, bottom), (left, bottom))])


def crop_from_display(rect, rotation):
    """crop_to_display 的反向：把旋轉後畫面上選的範圍換回原圖座標（裁切固定記在原圖座標，之後再旋轉也不會錯位）。"""
    left, top, right, bottom = rect
    convert = _FROM_DISPLAY[normalize_rotation(rotation)]
    return _bounding_rect([convert(u, v) for u, v in ((left, top), (right, top), (right, bottom), (left, bottom))])


def apply_crop(img, crop):
    """依比例裁切 PIL 圖片；crop 為 None 時回傳原圖。"""
    crop = normalize_crop(crop)
    if crop is None:
        return img
    width, height = img.size
    left, top = min(width - 1, round(crop[0] * width)), min(height - 1, round(crop[1] * height))
    right, bottom = max(left + 1, round(crop[2] * width)), max(top + 1, round(crop[3] * height))
    return img.crop((left, top, right, bottom))


def prepare_image(path, rotation=0, crop=None):
    """回傳 (來源, (寬px, 高px))；來源可直接給 add_picture 使用。

    處理順序：EXIF 轉正 → 使用者的裁切 → 使用者旋轉（順時針）；寬度超過 MAX_IMAGE_WIDTH_PX 時縮小，避免 docx 過大。
    不需要處理時來源直接是原檔路徑（不重新壓縮）。回傳的尺寸是處理後的尺寸。
    """
    rotation = normalize_rotation(rotation)
    crop = normalize_crop(crop)
    with Image.open(path) as img:
        if crop is None and img.format == 'JPEG':       # 反正要縮小：解碼時就先縮成 1/2、1/4（長寬都不會低於上限），快很多
            turned = img.getexif().get(0x0112, 1) in (5, 6, 7, 8)
            if (img.height if turned else img.width) > MAX_IMAGE_WIDTH_PX and rotation % 180 == 0:
                img.draft(None, (MAX_IMAGE_WIDTH_PX, MAX_IMAGE_WIDTH_PX))
        needs_rotate = img.getexif().get(0x0112, 1) not in (0, 1) or rotation != 0 or crop is not None
        if needs_rotate:
            img = rotate_clockwise(apply_crop(ImageOps.exif_transpose(img), crop), rotation)
        needs_resize = img.width > MAX_IMAGE_WIDTH_PX
        if not needs_rotate and not needs_resize:
            return path, (img.width, img.height)
        if needs_resize:
            new_height = max(1, round(img.height * MAX_IMAGE_WIDTH_PX / img.width))
            img = img.resize((MAX_IMAGE_WIDTH_PX, new_height), Image.LANCZOS)
        buf = io.BytesIO()
        if img.mode in ('RGBA', 'LA', 'P'):
            img.convert('RGBA').save(buf, 'PNG', optimize=True)
        else:
            img.convert('RGB').save(buf, 'JPEG', quality=JPEG_QUALITY, optimize=True)
        buf.seek(0)
        return buf, (img.width, img.height)


def _all_text(table):
    return '\n'.join(c.text for row in table.rows for c in row.cells)


LABEL_COLUMN_TWIPS = 2300  # 「協勤人員姓名：」等標籤欄的寬度（14pt × 7 字 + 儲存格邊距，原本 2093 會被換成兩行）


def widen_label_column(table, target=LABEL_COLUMN_TWIPS):
    """把基本資料表格第一欄加寬到 target（twips），從第二欄扣掉，整個表格寬度不變。"""
    grid = table._tbl.tblGrid.findall(qn('w:gridCol'))
    if len(grid) < 3:
        return
    widths = [int(c.get(qn('w:w'))) for c in grid]
    delta = target - widths[0]
    if delta <= 0 or widths[1] - delta < 1000:
        return
    change = [delta, -delta] + [0] * (len(grid) - 2)
    for col, c in zip(change, grid):
        c.set(qn('w:w'), str(int(c.get(qn('w:w'))) + col))
    for tr in table._tbl.findall(qn('w:tr')):
        position = 0
        for tc in tr.findall(qn('w:tc')):
            tcPr = tc.find(qn('w:tcPr'))
            span_el = tcPr.find(qn('w:gridSpan')) if tcPr is not None else None
            span = int(span_el.get(qn('w:val'))) if span_el is not None else 1
            tcW = tcPr.find(qn('w:tcW')) if tcPr is not None else None
            shift = sum(change[position:position + span])
            if tcW is not None and shift and tcW.get(qn('w:type')) == 'dxa':
                tcW.set(qn('w:w'), str(int(tcW.get(qn('w:w'))) + shift))
            position += span


def _fill_main_table(main_table, data):
    """把文字資料填進主表格，回傳警告清單。

    以段落為單位插入內容，保留模板原有的標題（粗體/14pt）等格式；
    插入的內容採標楷體 12pt、固定行高 22pt（參考他人填寫的回報單）。
    """
    warnings = []
    widen_label_column(main_table)

    try:
        _set_cell_value(main_table.rows[0].cells[2], f"{data['year']}年{data['month']}月{data['day']}日", center=True)
        _set_cell_value(main_table.rows[1].cells[1], data['personnel'])
        _set_cell_value(main_table.rows[2].cells[1],
                        f"{data['start_year']}年{data['start_month']}月{data['start_day']}日至"
                        f"{data['end_year']}年{data['end_month']}月{data['end_day']}日", left=True)  # 協勤日期靠左對齊
        _set_cell_value(main_table.rows[3].cells[1], data['location'])
    except IndexError:
        raise ValueError("模板格式錯誤：基本資料表格的列/欄數量與預期不符（需至少 4 列、第一列至少 3 欄）")

    filled = set()
    seen = set()
    for row in main_table.rows:
        for cell in row.cells:
            # 合併儲存格會在 row.cells 中重複出現，同一格只處理一次
            if cell._tc in seen:
                continue
            seen.add(cell._tc)

            for marker, key in FILL_LABELS:
                if key in filled:
                    continue
                paragraph = next((p for p in cell.paragraphs if marker in p.text), None)
                if paragraph is None:
                    continue
                lines = content_lines(data.get(key, ''))
                if data.get(key):
                    _insert_content_after(paragraph, lines)
                filled.add(key)

            if 'questions' not in filled:
                head = next((p for p in cell.paragraphs if QUESTION_MARKER in p.text), None)
                if head is not None:
                    # 範例文字「1.相關疑問？答：因為……。」不論有沒有填內容，產生時都要拿掉
                    _insert_content_after(head, content_lines(data['questions']) if data.get('questions') else [],
                                          is_placeholder=is_question_placeholder)
                    filled.add('questions')

    for key, name in FIELD_NAMES.items():
        if data.get(key) and key not in filled:
            warnings.append(f"模板中找不到「{name}」欄位，這部分內容未填入")
    return warnings


@dataclass
class PhotoItem:
    path: str
    caption: str
    source: object = None  # add_picture 可用的來源；None 表示載入失敗
    px_w: int = 1
    px_h: int = 1
    img_w: float = 0.0     # 嵌入文件的尺寸（吋）
    img_h: float = 0.0
    failed: bool = False   # 載入失敗，以文字佔位（大小不伸縮）

    @property
    def landscape(self):
        return self.px_w >= self.px_h


def size_photo(item, fit_width, max_h):
    """照片以寬度填滿儲存格為原則，過高時改以高度上限縮小。"""
    aspect = item.px_h / item.px_w
    if fit_width * aspect <= max_h:
        item.img_w, item.img_h = fit_width, fit_width * aspect
    else:
        item.img_h = max_h
        item.img_w = max_h / aspect


def caption_height(text, line_chars):
    """估算說明文字占的高度（吋）。全形字算 1，半形字算 0.5。"""
    lines = 0
    for part in (text or ' ').split('\n'):
        units = sum(1 if ord(ch) > 255 else 0.5 for ch in part)
        lines += max(1, math.ceil(units / line_chars))
    return lines * CAPTION_LINE_H + CAPTION_PAD


class PhotoRow:
    """一列照片（1～3 張、同方向）。photo_h 是這列照片的高度，可以在 [low, high] 之間伸縮，preferred 是不必遷就頁面時的高度。"""

    def __init__(self, category, items, table_w, max_h):
        self.category = category
        self.items = items
        self.fit_width = table_w / len(items) - CELL_SIDE_PAD
        self.text_h = PHOTO_ROW_PAD + max(caption_height(p.caption, self.fit_width * 72 / BODY_FONT_PT) for p in items)
        half_width = table_w / 2 - CELL_SIDE_PAD    # 落單的橫式照片平常和兩張並排時一樣大，頁面有空位才放大
        self.preferred = max(self._height(p, min(self.fit_width, half_width), max_h) for p in items)
        self.high = max(self.preferred, max(self._height(p, self.fit_width, MAX_ROW_PHOTO_H) for p in items))
        self.low = self.preferred if all(p.failed for p in items) else self.preferred * MIN_SHRINK[len(items)]

    @staticmethod
    def _height(item, width, max_h):
        return item.img_h if item.failed else min(width * item.px_h / item.px_w, max_h)

    def apply(self, photo_h):
        """照片一律放大（或縮小）到剛好碰到這列的高度或儲存格的寬度，比例不變。"""
        for item in self.items:
            if not item.failed:
                item.img_h = self._height(item, self.fit_width, photo_h)
                item.img_w = item.img_h * item.px_w / item.px_h


def _fit_page(rows, room, last):
    """把幾列照片放進高度 room 的空間（已扣掉標題與說明），回傳 (扣分, 各列照片高度)；縮到最小也放不下回傳 None。

    放不下就一起縮小，有空位就一起放大（每列依自己能伸縮的範圍分攤）；最後一頁不必填滿，所以不放大、留白也不扣分。
    """
    preferred = sum(r.preferred for r in rows)
    if preferred > room:
        slack = preferred - sum(r.low for r in rows)
        ratio = (preferred - room) / slack if slack > 0 else math.inf
        if ratio > 1:
            return None
        return SHRINK_COST * ratio ** 2, [r.preferred - ratio * (r.preferred - r.low) for r in rows]
    if last:
        return 0.0, [r.preferred for r in rows]
    slack = sum(r.high for r in rows) - preferred
    ratio = min(1.0, (room - preferred) / slack) if slack > 0 else 0.0
    blank = room - preferred - ratio * slack
    return blank ** 2 + GROW_COST * ratio ** 2, [r.preferred + ratio * (r.high - r.preferred) for r in rows]


def page_height(rows):
    """一頁照片用掉的高度：每段分類的標題列與間隔、說明文字、照片。"""
    used, last = 0.0, None
    for row in rows:
        if row.category != last:
            used += HEADER_H + (SPACER_H if last is not None else 0.0)
            last = row.category
        used += row.text_h + max(p.img_h for p in row.items)
    return used


def plan_pages(categories, page_h, start_y, table_w, max_h, portrait_per_row=PORTRAIT_PER_ROW[0], text_y=None):
    """安排所有照片：決定每列幾張、在哪裡換頁、每列多高，讓整份報告的留白最少。回傳 [[PhotoRow, ...], ...]（每頁一個清單）。

    - 照片順序完全依使用者排的；分類之間依原本順序、不交錯；同一列一定同方向（橫式與直式不並排）。
    - 橫式每列 2 張；直式每列 portrait_per_row 張（3 張時湊不滿的用 2 張補，例如 4 張排成 2＋2）；剩一張才自己一列。
    - 照片高度可以在 PhotoRow 的範圍內伸縮，把頁面填滿；不是逐列「放不下就換頁」，而是比較整份的扣分，選最好的換頁位置。
    - page_h 為內文可用高度，start_y 為照片區開始時已用掉的高度，table_w 為表格寬度，max_h 為直式照片平常的高度上限（吋）。
    - text_y：前面的文字在這一頁用掉的高度。有給就讓照片區（標題高度是 start_y）接在文字後面；剩下的空間放不下、
      或換頁比較好時，回傳的第一頁是空清單，表示照片區要從新的一頁開始。
    """
    photos = [(name, item) for name, items in categories.items() for item in items]
    count = len(photos)

    def key(index):
        return photos[index][0], photos[index][1].landscape

    options = []         # 從第 i 張開始的一列有哪些排法：[PhotoRow, ...]
    for i in range(count):
        run = 1          # 從這張開始，連續同分類、同方向的張數（最多看 3 張）
        while run < 3 and i + run < count and key(i + run) == key(i):
            run += 1
        sizes = [min(run, 2)] + ([3] if run == 3 and portrait_per_row == 3 and not photos[i][1].landscape else [])
        options.append([PhotoRow(photos[i][0], [p for _, p in photos[i:i + n]], table_w, max_h) for n in sizes])

    # best[i]：從第 i 張開始新的一頁，(總扣分, 這頁的列, 各列高度)；best['text']：第一張接在文字後面的那一頁
    best = {count: (0.0, None, None)}

    def row_cost(row):
        if len(row.items) == 1:
            return LONE_COST
        return PAIR_COST if portrait_per_row == 3 and len(row.items) == 2 and not row.items[0].landscape else 0.0

    def try_page(start, index, rows, used, low, penalty):
        """這頁已經有 rows，試著再加一列（從第 index 張開始）。"""
        for row in options[index]:
            header = 0.0
            if not rows or rows[-1].category != row.category:
                header = HEADER_H + (SPACER_H if rows else 0.0)
            new_used, new_low = used + header + row.text_h, low + row.low
            if (rows or start == 'text') and new_used + new_low > page_h:
                continue
            new_rows = rows + [row]
            new_penalty = penalty + row_cost(row)
            end = index + len(row.items)
            fitted = _fit_page(new_rows, page_h - new_used, end == count)
            if fitted is None:                       # 說明太長、一列就超過一頁：只好照最小的尺寸放
                fitted = (0.0, [r.low for r in new_rows])
            cost = PAGE_COST + new_penalty + fitted[0] + best[end][0]
            if start not in best or cost < best[start][0]:
                best[start] = (cost, new_rows, fitted[1])
            if end < count:
                try_page(start, end, new_rows, new_used, new_low, new_penalty)

    for start in range(count - 1, -1, -1):
        try_page(start, start, [], start_y if start == 0 else 0.0, 0.0, 0.0)

    pages, index, key_now = [], 0, 0
    if count and text_y is not None:
        try_page('text', 0, [], text_y + start_y, 0.0, 0.0)
        if 'text' in best and best['text'][0] <= best[0][0] + (page_h - text_y) ** 2:
            key_now = 'text'
        else:
            pages.append([])
    while index < count:
        _, rows, heights = best[key_now]
        for row, photo_h in zip(rows, heights):
            row.apply(photo_h)
        pages.append(rows)
        index += sum(len(r.items) for r in rows)
        key_now = index
    return pages


def _is_empty_paragraph(element):
    if element.tag != qn('w:p'):
        return False
    has_text = any((t.text or '').strip() for t in element.iter(qn('w:t')))
    has_object = any(True for _ in element.iter(qn('w:drawing'))) or any(True for _ in element.iter(qn('w:br')))
    return not has_text and not has_object


def _tighten(paragraph, keep_with_next=False):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.keep_with_next = keep_with_next


def _add_spacer(doc):
    """表格之間的小間隔段落（相鄰表格會被 Word 合併，所以一定要有）。"""
    p = doc.add_paragraph()
    _tighten(p)
    rpr = OxmlElement('w:rPr')
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '12')  # 6pt
    rpr.append(sz)
    p._p.get_or_add_pPr().append(rpr)
    return p


def _mark_row(row, *flags):
    trPr = row._tr.get_or_add_trPr()
    for flag in flags:
        trPr.append(OxmlElement(flag))


def _merge_cells(row, count):
    """把照片表格的一列（GRID_COLS 格）合併成 count 個等寬的儲存格。"""
    cells, span = row.cells, GRID_COLS // count
    return [cells[i * span].merge(cells[(i + 1) * span - 1]) if span > 1 else cells[i] for i in range(count)]


def _load_photos(photo_files, captions, fit_width, max_portrait_h, warnings, rotations=None, crops=None):
    """載入照片並計算尺寸。載入失敗的照片以文字佔位，不中斷整份報告。"""
    def load(job):
        category, path = job
        try:
            return prepare_image(path, (rotations or {}).get(category, {}).get(path, 0),
                                 (crops or {}).get(category, {}).get(path)), None
        except Exception as e:
            return None, e

    jobs = [(category, path) for category, paths in photo_files.items() for path in paths]
    with ThreadPoolExecutor(max_workers=max(1, min(PHOTO_WORKERS, os.cpu_count() or 1))) as pool:
        loaded = list(pool.map(load, jobs))         # 結果的順序和 jobs 相同
    categories = {category: [] for category in photo_files}
    for (category, path), (image, error) in zip(jobs, loaded):
        item = PhotoItem(path=path, caption=captions.get(category, {}).get(path, ''))  # 沒填說明就是空白
        if error is None:
            item.source, (item.px_w, item.px_h) = image
            size_photo(item, fit_width, max_portrait_h)
        else:
            name = os.path.basename(path)
            logging.error(f"無法載入照片 {name}: {error}")
            warnings.append(f"照片「{name}」無法載入：{error}")
            item.failed = True
            item.img_w, item.img_h = fit_width, 0.4
        categories[category].append(item)
    return categories


def _add_photo_section(doc, main_table, photo_files, captions, warnings, rotations=None, crops=None,
                       portrait_per_row=PORTRAIT_PER_ROW[0], measure=None):
    body = doc.element.body

    # 只刪除內容含「照片」的舊照片表格，避免誤刪其他表格
    for table in list(doc.tables)[1:]:
        if '照片' in _all_text(table):
            table._element.getparent().remove(table._element)

    # 頁面尺寸（吋）
    section = doc.sections[-1]
    usable_w = (section.page_width - section.left_margin - section.right_margin) / 914400
    page_h = (section.page_height - section.top_margin - section.bottom_margin) / 914400 - PAGE_SAFETY
    col_w = usable_w / 2
    fit_width = col_w - CELL_SIDE_PAD
    max_portrait_h = (page_h - HEADER_H - 2 * (CAPTION_LINE_H + CAPTION_PAD)) / 2 - PHOTO_ROW_PAD

    # 模板內可能已有「九、服勤照片」標題（內文段落或主表格內），有的話不重複新增
    heading_p = next((p for p in doc.paragraphs if '九、服勤照片' in p.text), None)
    in_table = '九、服勤照片' in _all_text(main_table)
    anchor = None
    start_y = 0.0
    text_y = None
    break_on_first_table = False

    if heading_p is not None:
        # 模板用大量空白段落把標題推到下一頁，清掉標題前後的空白段落，讓照片接在文字後面
        prev = heading_p._p.getprevious()
        while prev is not None and _is_empty_paragraph(prev):
            body.remove(prev)
            prev = heading_p._p.getprevious()
        while True:
            last = [e for e in body if e.tag != qn('w:sectPr')][-1]
            if last is not heading_p._p and _is_empty_paragraph(last):
                body.remove(last)
            else:
                break
        anchor = heading_p._p
        start_y = HEADING_H
        heading_p.paragraph_format.keep_with_next = True
        wait_position = measure(doc) if measure and any(photo_files.values()) else None     # 量的同時先載入照片
    elif in_table:
        break_on_first_table = True
    else:
        heading = doc.add_paragraph('九、服勤照片')
        heading.paragraph_format.page_break_before = True
        heading_run = heading.runs[0]
        heading_run.font.bold = True
        heading_run.font.size = Pt(14)
        set_font_kai(heading_run)
        start_y = HEADING_H

    categories = _load_photos(photo_files, captions, fit_width, max_portrait_h, warnings, rotations, crops)
    if heading_p is not None:
        position = wait_position() if wait_position else None
        text_y = None if position is None else max(0.0, position - section.top_margin / 914400)

    def plan(gap):
        return plan_pages(categories, page_h, start_y + gap, usable_w, max_portrait_h, portrait_per_row, text_y)

    if text_y is None:              # 量不到文字結束的位置（例如沒有 Word）：照片從新的一頁開始
        pages = plan(0.0)
        if heading_p is not None:
            heading_p.paragraph_format.page_break_before = True
    else:
        # 標題已經在頁首（文字剛好排滿前一頁）就不用空行；空一行放不下照片時，不空行再試一次
        gaps = (TEXT_GAP, 0.0) if text_y > 0.05 else (0.0,)
        for gap in gaps:
            pages = plan(gap)
            if not pages or pages[0]:
                break
        if pages and not pages[0]:  # 文字那一頁剩下的空間放不下照片
            pages = plan_pages(categories, page_h, start_y, usable_w, max_portrait_h, portrait_per_row)
            heading_p.paragraph_format.page_break_before = True
        elif pages and gap:         # 照片下面還有空位，就把中間再空多一點
            blank = page_h - text_y - start_y - gap - page_height(pages[0])
            heading_p.paragraph_format.space_before = Pt(72 * min(MAX_TEXT_GAP, gap + max(0.0, blank)))

    # 每頁裡連續同分類的列合成一張表格；換頁位置已經算好，直接指定「段落前換頁」，不靠 Word 自己斷
    segments = []        # [(分類, 列, 是否從新的一頁開始)]
    for page_index, rows in enumerate(pages):
        for i, row in enumerate(rows):
            if i and segments[-1][0] == row.category:
                segments[-1][1].append(row)
            else:
                segments.append((row.category, [row], i == 0 and (page_index > 0 or break_on_first_table)))

    before = set(body)
    for category, rows, new_page in segments:
        table = doc.add_table(rows=1, cols=GRID_COLS)
        table.autofit = False
        for column in table.columns:
            column.width = Inches(usable_w / GRID_COLS)
        header_row = table.rows[0]
        _mark_row(header_row, 'w:cantSplit', 'w:tblHeader')
        header_cell = _merge_cells(header_row, 1)[0]
        header_cell.text = category
        set_cell_border(header_cell)
        for paragraph in header_cell.paragraphs:
            _tighten(paragraph, keep_with_next=True)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if new_page:
                paragraph.paragraph_format.page_break_before = True
            for run in paragraph.runs:
                set_font_kai(run)
                run.font.bold = True

        for row in rows:
            photo_row = table.add_row()
            caption_row = table.add_row()
            _mark_row(photo_row, 'w:cantSplit')
            _mark_row(caption_row, 'w:cantSplit')
            photo_cells = _merge_cells(photo_row, len(row.items))
            caption_cells = _merge_cells(caption_row, len(row.items))

            for item, photo_cell, caption_cell in zip(row.items, photo_cells, caption_cells):
                set_cell_border(photo_cell)
                photo_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER  # 同一列比例不同的照片，矮的放中間
                set_cell_border(caption_cell)
                paragraph = photo_cell.paragraphs[0]
                _tighten(paragraph, keep_with_next=True)  # 照片與說明不分頁
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if item.source is not None:
                    paragraph.add_run().add_picture(item.source, width=Inches(item.img_w),
                                                    height=Inches(item.img_h))
                    logging.info(f"✓ SUCCESS: 插入照片 {os.path.basename(item.path)}")
                else:
                    set_font_kai(paragraph.add_run(f"[照片無法載入：{os.path.basename(item.path)}]"))

                caption_cell.text = item.caption
                for p in caption_cell.paragraphs:
                    _tighten(p)
                    for r in p.runs:
                        set_font_kai(r)

        _add_spacer(doc)
        logging.info(f"✓ SUCCESS: 處理完成 {category}")

    if anchor is not None:
        # 新增的表格/間隔段落原本接在文件最後，搬到標題後面（舊照片表格原本的位置）
        created = [e for e in body if e not in before and e.tag != qn('w:sectPr')]
        for element in reversed(created):
            anchor.addnext(element)


def open_file(path):
    """用系統預設程式開啟檔案；失敗只記錄，不影響主程式。"""
    try:
        if hasattr(os, 'startfile'):
            os.startfile(path)
        elif sys.platform == 'darwin':
            subprocess.Popen(['open', path])
        else:
            subprocess.Popen(['xdg-open', path])
    except OSError as e:
        logging.error(f"無法自動開啟 {path}: {e}")


def _git(args, directory=None):
    """執行 git 指令，回傳輸出文字；不是 git 倉庫、沒有安裝 git、或指令失敗時回傳空字串。

    資料夾裡沒有 .git（例如下載的壓縮檔）就完全不執行 git：Windows 啟動程式時會先在目前資料夾找同名的
    git.exe，從別人給的資料夾啟動時可能執行到被植入的程式。"""
    directory = directory or BASE_DIR
    if not os.path.exists(os.path.join(directory, '.git')):
        return ''
    try:
        flags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
        out = subprocess.run(['git', *args], cwd=directory, capture_output=True, text=True, timeout=3,
                             creationflags=flags)
    except (OSError, subprocess.SubprocessError):
        return ''
    return out.stdout.strip() if out.returncode == 0 else ''


def git_revision(directory=None):
    """程式所在 git 倉庫目前的簡短 commit 編號；不是 git 倉庫、或沒有安裝 git 時回傳空字串。"""
    return _git(['rev-parse', '--short', 'HEAD'], directory)


def git_describe(directory=None):
    """回傳 (最近的 tag, 這個 tag 之後的 commit 數, 簡短 commit 編號)；倉庫裡還沒有 tag 或不是 git 倉庫回傳 None。"""
    match = re.match(r'^(.+)-(\d+)-g([0-9a-f]+)$', _git(['describe', '--tags', '--long', '--abbrev=7'], directory))
    return (match.group(1), int(match.group(2)), match.group(3)) if match else None


VERSION_COLOR = '#8a8f98'    # 版本標籤：灰色小字，放在視窗右下角
VERSION_FONT_PT = 9


def version_label(directory=None):
    """顯示在視窗標題的版本：「<tag>.<tag 之後第幾個 commit>-<sha>」。

    剛好在 tag 上就是「v0.5-b8a61a0」；tag 之後又有 12 個 commit 是「v0.5.12-b8a61a0」。
    倉庫裡沒有 tag 就用程式裡的 VERSION；不是 git 倉庫（例如單獨複製出去的檔案）就只有「v0.5」。
    打包成 .exe 時沒有 git：build_exe.py 會在打包當下產生 yscv_build_info.py，把這個標籤烙進去，直接用它。
    """
    if directory is None:
        try:
            from yscv_build_info import LABEL
            if isinstance(LABEL, str) and LABEL.strip():
                return clean_line(LABEL, 60)
        except ImportError:
            pass
    described = git_describe(directory)
    if described:
        tag, count, sha = described
        return f"{tag}{f'.{count}' if count else ''}-{sha}"
    revision = git_revision(directory)
    return f'v{VERSION}-{revision}' if revision else f'v{VERSION}'


def current_date():
    """今天的日期（獨立成函式，方便測試時替換）。"""
    return datetime.now()


def roc_date_parts(day=None):
    """回傳 (民國年, 月, 日) 的字串，例如 2026-10-14 -> ('115', '10', '14')。"""
    day = day or current_date()
    return str(day.year - ROC_YEAR_OFFSET), str(day.month), str(day.day)


_INVALID_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


NAME_SEPARATORS = re.compile(r'[、,，;；/／|｜\r\n]+')   # 一定是分隔的符號：頓號、逗號、分號、斜線、換行
HAN = re.compile('[' + chr(0x3400) + '-' + chr(0x4dbf) + chr(0x4e00) + '-' + chr(0x9fff) + chr(0xf900) + '-' + chr(0xfaff) + ']')


def split_names(text):
    """把「王小明 李小華、陳大文,林小美」這類輸入拆成一人一筆（連續的分隔符號視為一個）。

    頓號、逗號、分號、斜線、換行一定是分隔。空白（含全形空白）只用來分隔中文姓名：
    含漢字的詞各自是一個姓名；沒有漢字的詞（英文、韓文、日文假名等外文）連在一起時，中間的空白不拆，
    視為同一個姓名，例如「王小明 John Smith 李小華」是三位。多位外文姓名請用逗號或頓號隔開。
    """
    names = []
    for part in NAME_SEPARATORS.split(text or ''):
        foreign = []        # 連續的外文詞，合成一個姓名
        for token in part.split():
            if HAN.search(token):
                if foreign:
                    names.append(' '.join(foreign))
                    foreign = []
                names.append(token)
            else:
                foreign.append(token)
        if foreign:
            names.append(' '.join(foreign))
    return names


NAME_LABEL_MAX_CHARS = 120   # 草稿檔名裡姓名的總長度上限（Windows 檔名與路徑有長度限制）


def name_label(text):
    """草稿檔名裡的人員姓名：全部的人用 _ 連起來（例如「王小明 李小華」→「王小明_李小華」）。沒有姓名回傳空字串。
    人很多時總長度超過 NAME_LABEL_MAX_CHARS 就只留放得下的前幾位（不會切到姓名中間）。"""
    names = [_INVALID_FILENAME_CHARS.sub('', name) for name in split_names(text)]
    kept, length = [], 0
    for name in (n for n in names if n):
        length += len(name) + (1 if kept else 0)
        if kept and length > NAME_LABEL_MAX_CHARS:
            break
        kept.append(name)
    return '_'.join(kept)


def roc_date_range(data):
    """協勤日期轉成檔名用的字串，例如 1150925-28（同月）、1150930-1002（跨月）。"""
    y1, m1, d1 = int(data['start_year']), int(data['start_month']), int(data['start_day'])
    y2, m2, d2 = int(data['end_year']), int(data['end_month']), int(data['end_day'])
    start = f'{y1}{m1:02d}{d1:02d}'
    if (y1, m1, d1) == (y2, m2, d2):
        return start
    if (y1, m1) == (y2, m2):
        return f'{start}-{d2:02d}'
    if y1 == y2:
        return f'{start}-{m2:02d}{d2:02d}'
    return f'{start}-{y2}{m2:02d}{d2:02d}'


def default_output_name(data):
    """<協勤日期>_<協勤地點>協勤回報單（不含副檔名），日期放最前面方便依日期排序；報告檔名不放人員姓名。"""
    location = _INVALID_FILENAME_CHARS.sub('', data.get('location', '')).strip()
    parts = [roc_date_range(data), f"{location}協勤回報單"]
    return '_'.join(part for part in parts if part)


def default_draft_name(data, now):
    """草稿檔名（不含副檔名）：<協勤日期>_<協勤地點>協勤回報單草稿_<全部人員姓名，以 _ 分隔>_<儲存時間>。欄位還沒填就略過那一段。"""
    try:
        date_part = roc_date_range(data)
    except (KeyError, ValueError):
        date_part = ''
    location = _INVALID_FILENAME_CHARS.sub('', data.get('location', '')).strip()
    name = f"{location}協勤回報單草稿" if location else "巡查回報單草稿"
    parts = [date_part, name, name_label(data.get('personnel', '')), now.strftime('%m%d_%H%M')]
    return '_'.join(part for part in parts if part)


# 開一次 Word，依序處理從標準輸入收到的工作，每行一件：「measure 檔案」或「pdf 檔案 PDF檔」（路徑是 UTF-8 的 base64）。
# 每件工作回一行結果；輸入結束（主程式關閉）就離開並關閉 Word。
_WORD_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$word = $null
function Decode($text) { [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($text)) }
function Reply($text) { [Console]::Out.WriteLine($text); [Console]::Out.Flush() }
function Fail($err) { Reply ('ERROR ' + [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes([string]$err))) }
try {
    try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $word.AutomationSecurity = 3   # 強制停用巨集（只開啟自己產生的檔案，不需要任何巨集）
    } catch { Fail $_; exit 1 }
    while (($line = [Console]::In.ReadLine()) -ne $null) {
        $part = $line.Split(' ')
        $doc = $null
        try {
            $doc = $word.Documents.Open((Decode $part[1]), $false, $true)
            if ($part[0] -eq 'measure') {
                # 最後一段（照片標題）開頭的位置，從頁面上緣算起（點）；6 = wdVerticalPositionRelativeToPage
                $doc.Repaginate()
                $range = $doc.Paragraphs.Last.Range
                $range.Collapse(1)
                $result = ([double]$range.Information(6)).ToString([Globalization.CultureInfo]::InvariantCulture)
            } else {
                $doc.ExportAsFixedFormat((Decode $part[2]), 17)
                $result = 'done'
            }
            $doc.Close($false)
            $doc = $null
            Reply ('OK ' + $result)
        } catch {
            Fail $_
            if ($doc -ne $null) { try { $doc.Close($false) } catch {} }
        }
    }
} finally {
    # 只在沒有其他文件開著時才關閉 Word，避免影響使用者正在用的 Word
    if ($word -ne $null -and $word.Documents.Count -eq 0) { $word.Quit() }
}
"""


def _powershell_path():
    """PowerShell 用系統資料夾裡的完整路徑啟動，不讓目前資料夾裡同名的 powershell.exe 被執行到。"""
    path = os.path.join(os.environ.get('SystemRoot', r'C:\Windows'), 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe')
    return path if os.path.exists(path) else 'powershell'


class WordSession:
    """在背景開著的 Word：建立時就開始啟動（不用等），量位置與轉 PDF 共用同一個，省下重複啟動的時間。

    啟動失敗（例如沒有安裝 Word）不會在建立時報錯，而是在使用時丟出 RuntimeError。用完要 close()。
    """

    def __init__(self):
        self._process = None
        self._replies = queue.Queue()
        self._failure = "Word 轉換 PDF 失敗"      # 最近一次失敗的原因：程序結束後，之後的工作也回報這個
        if sys.platform != 'win32':
            return
        encoded = base64.b64encode(_WORD_SCRIPT.encode('utf-16-le')).decode('ascii')
        try:
            self._process = subprocess.Popen(
                [_powershell_path(), '-NoProfile', '-NonInteractive', '-EncodedCommand', encoded],
                stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        except OSError as e:
            logging.error(f"無法啟動 PowerShell: {e}")
            return
        threading.Thread(target=self._read_replies, args=(self._process.stdout,), daemon=True).start()

    def _read_replies(self, stream):
        with stream:
            for line in stream:
                if line.startswith((b'OK ', b'ERROR ')):
                    self._replies.put(line.decode('ascii', errors='replace').strip())
        self._replies.put(None)       # 程序結束了

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()

    def send(self, action, *paths):
        """交出一件工作（不等結果）。"""
        if sys.platform != 'win32':
            raise RuntimeError("目前只支援在 Windows 上用 Word 轉換 PDF")
        if self._process is None:
            raise RuntimeError("無法執行 Word 轉換")
        line = ' '.join([action, *(base64.b64encode(os.path.abspath(p).encode('utf-8')).decode('ascii') for p in paths)])
        try:
            self._process.stdin.write(line.encode('ascii') + b'\n')
            self._process.stdin.flush()
        except (OSError, ValueError):
            pass                      # Word 沒啟動成功、程序已經結束：原因在 receive() 取得

    def receive(self, timeout):
        """等最早交出的那件工作完成，回傳結果文字；失敗丟 RuntimeError。"""
        try:
            reply = self._replies.get(timeout=timeout)
        except queue.Empty:
            self.kill()               # 之後的回覆會對不上工作，這個 Word 不能再用
            raise RuntimeError(f"Word 超過 {timeout} 秒沒有回應")
        if reply is None:
            self._replies.put(None)
            raise RuntimeError(self._failure)
        status, _, detail = reply.partition(' ')
        if status == 'ERROR':
            self._failure = _describe_pdf_failure(base64.b64decode(detail))
            raise RuntimeError(self._failure)
        return detail

    def measure(self, doc, timeout=60):
        """開始量 doc 最後一段從頁面上緣算起的位置，回傳「等結果的函式」：結果是吋，量不到是 None。"""
        folder = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        try:
            path = os.path.join(folder.name, 'measure.docx')
            doc.save(path)
            self.send('measure', path)
        except (OSError, RuntimeError) as e:
            folder.cleanup()
            logging.error(f"無法用 Word 量文字結束的位置，照片從新的一頁開始: {e}")
            return lambda: None

        def wait():
            try:
                return float(self.receive(timeout)) / 72
            except (RuntimeError, ValueError) as e:
                logging.error(f"無法用 Word 量文字結束的位置，照片從新的一頁開始: {e}")
                return None
            finally:
                folder.cleanup()
        return wait

    def close(self):
        """告訴背景程序沒有工作了；它會自己關閉 Word 並結束，不用等。"""
        if self._process is not None:
            try:
                self._process.stdin.close()
            except OSError:
                pass

    def kill(self):
        if self._process is not None:
            self._process.kill()


def export_pdf(docx_path, pdf_path, word=None, timeout=180):
    """用 Word 把 docx 轉成 PDF（需要 Windows 與已安裝的 Word）。失敗時丟出 RuntimeError。word 是已經開著的 WordSession。"""
    session = word or WordSession()
    try:
        session.send('pdf', docx_path, pdf_path)
        session.receive(timeout)
    finally:
        if word is None:              # 自己開的才關
            session.close()
    if not os.path.exists(pdf_path):
        raise RuntimeError(_describe_pdf_failure(b''))


def _describe_pdf_failure(raw):
    """把 PowerShell 的錯誤輸出整理成使用者看得懂的一句話（沒有 Word 是最常見的原因）。"""
    text = raw.decode('utf-8', errors='replace') if isinstance(raw, (bytes, bytearray)) else str(raw)
    if re.search(r'80040154|class not registered|Retrieving the COM class factory|Word\.Application', text, re.I):
        return "這台電腦找不到 Microsoft Word，無法轉成 PDF（Word 檔已正常產生，可以自己用其他軟體另存 PDF）"
    cleaned = re.sub(r'#< CLIXML.*', '', text, flags=re.S).strip()  # 去掉 PowerShell 的 XML 進度訊息
    detail = f"：{cleaned[:160]}" if cleaned else ""
    return f"Word 轉換 PDF 失敗{detail}"


_XML_ILLEGAL_CHARS = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]')


def xml_safe(text):
    """拿掉 Word（XML）不能存的控制字元（例如從 PDF 或網頁貼上帶進來的空字元、垂直定位字元）；
    不處理的話 python-docx 會直接報錯，產生不出報告。"""
    return _XML_ILLEGAL_CHARS.sub('', text) if isinstance(text, str) else text


def xml_safe_inputs(data, captions):
    """回傳 (資料, 圖說) 的副本，所有文字都先拿掉 XML 不接受的字元。"""
    return ({k: xml_safe(v) for k, v in data.items()},
            {cat: {path: xml_safe(text) for path, text in items.items()} for cat, items in (captions or {}).items()})


def build_report(template_path, data, photo_files, captions, output_path, rotations=None, crops=None,
                 portrait_per_row=PORTRAIT_PER_ROW[0], measure=None):
    """產生報告並存檔，回傳警告訊息清單。measure 用來量最後一段的位置（WordSession.measure），沒給就讓照片從新的一頁開始。"""
    data, captions = xml_safe_inputs(data, captions)
    doc = Document(template_path)
    if len(doc.tables) < 1:
        raise ValueError("模板格式錯誤：找不到表格")
    main_table = doc.tables[0]

    warnings = _fill_main_table(main_table, data)
    _add_photo_section(doc, main_table, photo_files, captions, warnings, rotations, crops, portrait_per_row, measure)
    doc.save(output_path)
    return warnings


BEVEL_LIGHT = '#ffffff'   # 按鈕左上亮邊
BEVEL_DARK_RATIO = 0.25   # 按鈕右下暗邊 = 底色混入 25% 黑色


def mix_color(color, other, ratio):
    """把 color 往 other 混合 ratio（0~1），回傳 #rrggbb。"""
    a = [int(color[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(other[i:i + 2], 16) for i in (1, 3, 5)]
    return '#' + ''.join(f'{round(x + (y - x) * ratio):02x}' for x, y in zip(a, b))


def tab_geometry(notebook, index, probe_y=16):
    """回傳分頁 index 在 notebook 內的 (左, 右, 上, 下)（像素）；還沒顯示出來則回傳 None。

    ttk.Notebook 沒有提供分頁的 bbox（tkinter 的 bbox 是 grid 的，永遠回傳 0），所以用 index('@x,y') 掃描量出來。
    """
    def hit(x, y):
        try:
            return notebook.index(f'@{x},{y}') == index
        except tk.TclError:
            return False

    xs = [x for x in range(notebook.winfo_width()) if hit(x, probe_y)]
    if not xs:
        return None
    left, right = xs[0], xs[-1] + 1
    center = (left + right) // 2
    ys = [y for y in range(90) if hit(center, y)]
    return left, right, ys[0], ys[-1] + 1


def move_item(seq, src, dst):
    """把 seq[src] 移到 dst 的位置（原地修改），其餘順序不變。"""
    seq.insert(dst, seq.pop(src))


# ---------------------------------------------------------------- GUI

class AppDialogs:
    """取代系統的訊息視窗：使用程式的字型、較大的字級與目前的外觀主題。

    介面與 tkinter.messagebox 相同（showinfo / showerror / askyesno / askyesnocancel），
    可以直接當 messagebox 用。還沒綁定到程式視窗時（attach），退回系統的訊息視窗。
    """

    ICONS = {
        'info': ('ℹ', '#1d4ed8'), 'question': ('？', '#1d4ed8'),
        'warning': ('⚠', '#c2410c'), 'error': ('✖', '#b91c1c'),
    }

    def __init__(self):
        self.app = None

    def attach(self, app):
        self.app = app

    # ---- 與 tkinter.messagebox 相同的介面
    def showinfo(self, title, message, **kwargs):
        if self.app is None:
            return native_messagebox.showinfo(title, message, **kwargs)
        self._show(title, message, 'info', [('確定', 'ok', None)], default='ok', cancel='ok')
        return 'ok'

    def showerror(self, title, message, **kwargs):
        if self.app is None:
            return native_messagebox.showerror(title, message, **kwargs)
        self._show(title, message, 'error', [('確定', 'ok', None)], default='ok', cancel='ok')
        return 'ok'

    def askyesno(self, title, message, icon='question', default='yes', **kwargs):
        if self.app is None:
            return native_messagebox.askyesno(title, message, icon=icon, default=default, **kwargs)
        buttons = [('是(Y)', True, 'y'), ('否(N)', False, 'n')]
        return bool(self._show(title, message, icon, buttons, default=(default != 'no'), cancel=False))

    def askyesnocancel(self, title, message, icon='question', default='yes', **kwargs):
        if self.app is None:
            return native_messagebox.askyesnocancel(title, message, icon=icon, default=default, **kwargs)
        buttons = [('是(Y)', True, 'y'), ('否(N)', False, 'n'), ('取消(C)', None, 'c')]
        default_value = {'yes': True, 'no': False, 'cancel': None}.get(default, True)
        return self._show(title, message, icon, buttons, default=default_value, cancel=None)

    # ---- 實際畫出對話框
    def _show(self, title, message, icon, buttons, default, cancel):
        app = self.app
        root, palette, family = app.root, app.palette, app.font_family
        size = 9 + GUI_FONT_DELTA + DIALOG_FONT_EXTRA_PT
        result = {'value': cancel}
        dialog = tk.Toplevel(root)
        self.last_dialog = dialog
        dialog.title(title)
        dialog.configure(background=palette['bg'])
        dialog.transient(root)
        dialog.resizable(False, False)

        def finish(value=None):
            result['value'] = value
            dialog.destroy()

        frame = ttk.Frame(dialog, padding=(24, 20, 24, 16))
        frame.pack(fill=tk.BOTH, expand=True)
        glyph, color = self.ICONS.get(icon, self.ICONS['question'])
        tk.Label(frame, text=glyph, font=(family, 30), foreground=color, background=palette['bg']).grid(
            row=0, column=0, sticky=tk.N, padx=(0, 18))
        text = tk.Text(frame, width=DIALOG_TEXT_COLUMNS, height=3, wrap='word', font=(family, size),
                       background=palette['bg'], foreground=palette['text'], relief='flat', borderwidth=0,
                       highlightthickness=0, padx=0, pady=0, cursor='arrow')
        text.insert('1.0', message)
        text.configure(state='disabled')
        text.grid(row=0, column=1, sticky=(tk.N, tk.W, tk.E))
        scrollbar = ttk.Scrollbar(frame, orient='vertical', command=text.yview)
        text.configure(yscrollcommand=scrollbar.set)
        dialog.update_idletasks()
        lines = text.count('1.0', 'end', 'displaylines') or (1,)
        text.configure(height=max(2, min(DIALOG_MAX_LINES, lines[0])))
        if lines[0] > DIALOG_MAX_LINES:
            scrollbar.grid(row=0, column=2, sticky=(tk.N, tk.S))
        self.last_text = text

        bar = ttk.Frame(frame)
        bar.grid(row=1, column=0, columnspan=3, pady=(18, 0))
        widgets = {}
        for label, value, key in buttons:
            is_default = value == default
            button = ttk.Button(bar, text=label, command=lambda v=value: finish(v),
                                style='DialogDefault.TButton' if is_default else 'Dialog.TButton')
            button.pack(side=tk.LEFT, padx=8)
            widgets[value] = button
            if key:
                for k in (key, key.upper()):
                    dialog.bind(f'<KeyPress-{k}>', lambda e, v=value: finish(v))
        self.last_buttons = widgets
        dialog.bind('<Return>', lambda e: finish(default))
        dialog.bind('<Escape>', lambda e: finish(cancel))
        dialog.protocol('WM_DELETE_WINDOW', lambda: finish(cancel))

        dialog.update_idletasks()
        x = root.winfo_rootx() + max(0, (root.winfo_width() - dialog.winfo_width()) // 2)
        y = root.winfo_rooty() + max(0, (root.winfo_height() - dialog.winfo_height()) // 3)
        dialog.geometry(f'+{x}+{y}')
        dialog.lift()
        dialog.grab_set()
        dialog.focus_force()
        widgets[default].focus_set()
        dialog.wait_window()
        return result['value']


messagebox = AppDialogs()  # 全程式共用；ReportGeneratorGUI 啟動時會 attach


class PhotoTable(ttk.Treeview):
    """照片表格：兩欄「檔名｜說明」。沒填說明的列用淡橘底（tag 'missing'）。

    列的 iid 就是它在清單中的位置（'0'、'1'…），方便和 photo_files 的順序對應。
    """

    def __init__(self, master, rows):
        super().__init__(master, columns=('name', 'caption'), show='headings', height=rows,
                         selectmode='extended', style='Photo.Treeview')
        self.heading('name', text='檔名')
        self.heading('caption', text='說明')
        self.column('name', width=PHOTO_NAME_COL_PX, minwidth=140, stretch=False, anchor='w')
        self.column('caption', width=PHOTO_NAME_COL_PX, minwidth=140, stretch=False, anchor='w')
        self.bind('<Configure>', lambda e: self._split_columns(e.width), add='+')

    def _split_columns(self, total_width):
        """表格寬度改變時，「檔名」與「說明」兩欄各占一半。"""
        each = max(140, (int(total_width) - 2) // 2)
        for column in ('name', 'caption'):
            if int(self.column(column, 'width')) != each:
                self.column(column, width=each)

    def set_rows(self, rows):
        """rows: [(檔名欄文字, 說明欄文字, 是否未填說明), ...]"""
        self.delete(*self.get_children())
        for i, (name, caption, missing) in enumerate(rows):
            self.insert('', tk.END, iid=str(i), values=(name, caption), tags=('missing' if missing else 'done',))

    def restyle(self, palette):
        self.tag_configure('missing', background=palette['missing_bg'], foreground=palette['missing_fg'])
        self.tag_configure('done', background='#ffffff', foreground=palette['text'])

    def count(self):
        return len(self.get_children())

    def selected_indexes(self):
        return tuple(sorted(int(i) for i in self.selection()))

    def set_selection(self, indexes):
        self.selection_set([str(i) for i in indexes if 0 <= i < self.count()])

    def clear_selection(self):
        self.selection_set(())

    def row_at(self, y):
        """座標 y 所在的列；在表格下方空白處則回傳最後一列。"""
        iid = self.identify_row(y)
        return int(iid) if iid else self.count() - 1

    def show_index(self, index):
        self.see(str(index))

    def row_text(self, index):
        return self.item(str(index), 'values')[0]


class PhotoPreview(ttk.Frame):
    """照片預覽區：只顯示縮圖（已依 EXIF 轉正，再套用使用者旋轉的角度），空間全部留給圖片。框會隨視窗放大，圖片跟著縮放到剛好放得下。"""

    PLACEHOLDER = "點選左邊表格中的照片\n即可預覽"

    def __init__(self, master, font_family):
        super().__init__(master, padding=2, relief=tk.GROOVE)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        self.box = tk.Frame(self, width=PREVIEW_SIZE[0], height=PREVIEW_SIZE[1])  # 最小大小；其餘空間會撐滿
        self.box.pack_propagate(False)
        self.box.grid(row=0, column=0, sticky=(tk.N, tk.S, tk.W, tk.E))
        self.picture = tk.Label(self.box, text=self.PLACEHOLDER, fg='gray', justify=tk.CENTER)
        self.picture.pack(fill=tk.BOTH, expand=True)
        self.image = None      # 要保留參照，否則 PhotoImage 會被回收而不顯示
        self.current = None    # (分類, 路徑)
        self._source = None    # 已轉正的原圖（縮小到快取上限），框改變大小時用它重新縮放
        self._rendered_size = None
        self.box.bind('<Configure>', lambda e: self._render())

    def box_size(self):
        """目前可用來放圖的大小（像素）。"""
        return max(60, self.box.winfo_width() - 4), max(60, self.box.winfo_height() - 4)

    def clear(self, message=None):
        self.image = None
        self.current = None
        self._source = None
        self._rendered_size = None
        self.picture.config(image='', text=message or self.PLACEHOLDER)

    def _render(self, force=False):
        if self._source is None:
            return
        size = self.box_size()
        if not force and size == self._rendered_size:
            return
        thumb = self._source.copy()
        thumb.thumbnail(size, Image.LANCZOS)
        self.image = ImageTk.PhotoImage(thumb)
        self._rendered_size = size
        self.picture.config(image=self.image, text='')

    def show(self, category, path, rotation=0, crop=None):
        crop = normalize_crop(crop)
        try:
            with Image.open(path) as img:
                if crop is None:  # 有裁切時要用完整解析度，裁出來的小範圍才不會糊
                    img.draft('RGB', (PREVIEW_SOURCE_MAX[0] * 2, PREVIEW_SOURCE_MAX[1] * 2))  # JPEG 先縮小再解碼，大圖也很快
                source = apply_crop(ImageOps.exif_transpose(img), crop)
                source.thumbnail(PREVIEW_SOURCE_MAX, Image.LANCZOS)
                source = rotate_clockwise(source.copy(), rotation)
        except Exception as e:
            self.clear(f"無法預覽\n{os.path.basename(path)}\n{e}")
            return
        self._source = source
        self.current = (category, path)
        self._render(force=True)


class CropDialog(tk.Toplevel):
    """裁切照片的對話框：拖曳選取要保留的範圍（框的邊或角可以調整、框內可以移動）。

    result：False＝取消；None＝整張（不裁切）；(左, 上, 右, 下)＝裁切範圍（原圖座標的比例）。
    顯示的是套用旋轉後的樣子，選好之後才換算回原圖座標，所以之後再旋轉也不會錯位。
    """

    MAX_CANVAS = (920, 600)
    PAD = 14
    GRAB = 9           # 距離邊或角幾像素內算點到
    MIN_PX = 14        # 框的最小邊長（像素）

    def __init__(self, parent, path, rotation, crop, palette, font_family):
        super().__init__(parent, background=palette['bg'])
        self.withdraw()
        self.title("裁切照片")
        self.transient(parent)
        self.result = False
        self._parent = parent
        self.rotation = normalize_rotation(rotation)
        with Image.open(path) as img:
            base = ImageOps.exif_transpose(img)
            self.full_size = base.size
            base.thumbnail((1800, 1400), Image.LANCZOS)
            base = rotate_clockwise(base.copy(), self.rotation)
        if self.rotation in (90, 270):
            self.full_size = (self.full_size[1], self.full_size[0])
        scale = min(self.MAX_CANVAS[0] / base.width, self.MAX_CANVAS[1] / base.height)
        self.view_w, self.view_h = max(40, round(base.width * scale)), max(40, round(base.height * scale))
        self._photo = ImageTk.PhotoImage(base.resize((self.view_w, self.view_h), Image.LANCZOS))

        pad = self.PAD
        self.canvas = tk.Canvas(self, width=self.view_w + 2 * pad, height=self.view_h + 2 * pad,
                                background='#2b2b2b', highlightthickness=0, cursor='crosshair')
        self.canvas.grid(row=0, column=0, columnspan=4, padx=10, pady=(10, 6))
        self.canvas.create_image(pad, pad, image=self._photo, anchor='nw')
        self._dims = [self.canvas.create_rectangle(0, 0, 0, 0, fill='black', stipple='gray50', outline='')
                      for _ in range(4)]
        self._outline_dark = self.canvas.create_rectangle(0, 0, 0, 0, outline='#000000', width=3)
        self._outline = self.canvas.create_rectangle(0, 0, 0, 0, outline='#ffffff', width=1)
        self._handles = [self.canvas.create_rectangle(0, 0, 0, 0, fill='#ffffff', outline='#000000') for _ in range(8)]

        self.info = ttk.Label(self, text='', style='Hint.TLabel')
        self.info.grid(row=1, column=0, sticky='w', padx=12)
        ttk.Label(self, text="拖曳選取要保留的範圍；拖曳框的邊或角可以調整，拖曳框內可以移動",
                  style='Hint.TLabel').grid(row=2, column=0, sticky='w', padx=12, pady=(0, 8))
        self.whole_btn = ttk.Button(self, text="選取整張（不裁切）", command=self.select_whole)
        self.whole_btn.grid(row=1, column=1, rowspan=2, padx=4, pady=(0, 10))
        self.ok_btn = ttk.Button(self, text="確定", command=self.ok)
        self.ok_btn.grid(row=1, column=2, rowspan=2, padx=4, pady=(0, 10))
        self.cancel_btn = ttk.Button(self, text="取消", command=self.cancel)
        self.cancel_btn.grid(row=1, column=3, rowspan=2, padx=(4, 12), pady=(0, 10))
        self.columnconfigure(0, weight=1)

        self.canvas.bind('<ButtonPress-1>', self._press)
        self.canvas.bind('<B1-Motion>', self._drag)
        self.canvas.bind('<ButtonRelease-1>', self._release)
        self.canvas.bind('<Motion>', self._hover)
        self.bind('<Return>', lambda e: self.ok())
        self.bind('<Escape>', lambda e: self.cancel())
        self.protocol('WM_DELETE_WINDOW', self.cancel)

        saved = normalize_crop(crop)
        self.set_selection(*(crop_to_display(saved, self.rotation) if saved else (0.0, 0.0, 1.0, 1.0)))
        self._mode = None

    # ---- 範圍（以占畫面的比例表示）
    def selection(self):
        left, top, right, bottom = self._rect
        pad = self.PAD
        return ((left - pad) / self.view_w, (top - pad) / self.view_h,
                (right - pad) / self.view_w, (bottom - pad) / self.view_h)

    def set_selection(self, left, top, right, bottom):
        pad = self.PAD
        left, right = sorted((min(1.0, max(0.0, left)), min(1.0, max(0.0, right))))
        top, bottom = sorted((min(1.0, max(0.0, top)), min(1.0, max(0.0, bottom))))
        self._rect = [pad + left * self.view_w, pad + top * self.view_h, pad + right * self.view_w, pad + bottom * self.view_h]
        self._draw()

    def select_whole(self):
        self.set_selection(0.0, 0.0, 1.0, 1.0)

    def kept_size(self):
        """目前選取範圍在原圖上的像素大小。"""
        left, top, right, bottom = self.selection()
        return round((right - left) * self.full_size[0]), round((bottom - top) * self.full_size[1])

    def _draw(self):
        pad, canvas = self.PAD, self.canvas
        left, top, right, bottom = self._rect
        x0, y0, x1, y1 = pad, pad, pad + self.view_w, pad + self.view_h
        for item, box in zip(self._dims, ((x0, y0, x1, top), (x0, bottom, x1, y1), (x0, top, left, bottom), (right, top, x1, bottom))):
            canvas.coords(item, *box)
        canvas.coords(self._outline_dark, left, top, right, bottom)
        canvas.coords(self._outline, left, top, right, bottom)
        mx, my = (left + right) / 2, (top + bottom) / 2
        for item, (hx, hy) in zip(self._handles, ((left, top), (mx, top), (right, top), (right, my),
                                                 (right, bottom), (mx, bottom), (left, bottom), (left, my))):
            canvas.coords(item, hx - 4, hy - 4, hx + 4, hy + 4)
        width, height = self.kept_size()
        self.info.config(text=f"保留範圍：{width} × {height} 像素")

    # ---- 滑鼠
    def _hit(self, x, y):
        left, top, right, bottom = self._rect
        g = self.GRAB
        sides = set()
        if abs(x - left) <= g and top - g <= y <= bottom + g:
            sides.add('l')
        elif abs(x - right) <= g and top - g <= y <= bottom + g:
            sides.add('r')
        if abs(y - top) <= g and left - g <= x <= right + g:
            sides.add('t')
        elif abs(y - bottom) <= g and left - g <= x <= right + g:
            sides.add('b')
        if sides:
            return 'resize', sides
        if left < x < right and top < y < bottom:
            return 'move', set()
        return 'new', set()

    _CURSORS = {frozenset('l'): 'sb_h_double_arrow', frozenset('r'): 'sb_h_double_arrow',
                frozenset('t'): 'sb_v_double_arrow', frozenset('b'): 'sb_v_double_arrow',
                frozenset('lt'): 'size_nw_se', frozenset('rb'): 'size_nw_se',
                frozenset('rt'): 'size_ne_sw', frozenset('lb'): 'size_ne_sw'}

    def _hover(self, event):
        mode, sides = self._hit(event.x, event.y)
        cursor = 'fleur' if mode == 'move' else self._CURSORS.get(frozenset(sides), 'crosshair') if sides else 'crosshair'
        self.canvas.configure(cursor=cursor)

    def _clamp(self, x, y):
        pad = self.PAD
        return min(pad + self.view_w, max(pad, x)), min(pad + self.view_h, max(pad, y))

    def _press(self, event):
        self._mode, self._sides = self._hit(event.x, event.y)
        self._start = self._clamp(event.x, event.y)
        self._before = list(self._rect)

    def _drag(self, event):
        if not self._mode:
            return
        x, y = self._clamp(event.x, event.y)
        left, top, right, bottom = self._before
        if self._mode == 'new':
            self._rect = [min(self._start[0], x), min(self._start[1], y), max(self._start[0], x), max(self._start[1], y)]
        elif self._mode == 'move':
            dx = min(max(x - self._start[0], self.PAD - left), self.PAD + self.view_w - right)
            dy = min(max(y - self._start[1], self.PAD - top), self.PAD + self.view_h - bottom)
            self._rect = [left + dx, top + dy, right + dx, bottom + dy]
        else:
            new = [left, top, right, bottom]
            if 'l' in self._sides:
                new[0] = x
            if 'r' in self._sides:
                new[2] = x
            if 't' in self._sides:
                new[1] = y
            if 'b' in self._sides:
                new[3] = y
            self._rect = [min(new[0], new[2]), min(new[1], new[3]), max(new[0], new[2]), max(new[1], new[3])]
        self._draw()

    def _release(self, event):
        if not self._mode:
            return
        left, top, right, bottom = self._rect
        if right - left < self.MIN_PX or bottom - top < self.MIN_PX:  # 只是點一下或框太小：還原成拖曳前的範圍
            self._rect = list(self._before)
            self._draw()
        self._mode = None

    # ---- 結束
    def ok(self):
        crop = normalize_crop(crop_from_display(self.selection(), self.rotation))
        self.result = crop  # None＝整張
        self.destroy()

    def cancel(self):
        self.result = False
        self.destroy()

    def run(self):
        """顯示對話框（置中於主視窗、強制回應）並回傳 result。"""
        self.update_idletasks()
        parent = self._parent
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - self.winfo_reqwidth()) // 2)
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - self.winfo_reqheight()) // 2)
        self.geometry(f"+{x}+{y}")
        self.deiconify()
        self.grab_set()
        self.focus_force()
        self.wait_window(self)
        return self.result


def load_private_fonts():
    """Windows：只在本程式執行期間載入 fonts/ 裡的字型（不安裝、不需要系統管理員權限）。回傳是否有載入成功。"""
    if sys.platform != 'win32':
        return False
    import ctypes
    loaded = False
    for name in FONT_FILES:
        path = os.path.join(FONT_DIR, name)
        if os.path.exists(path):
            # FR_PRIVATE = 0x10：字型只對本程序有效
            loaded |= ctypes.windll.gdi32.AddFontResourceExW(path, 0x10, 0) > 0
    return loaded


def load_settings(settings_path):
    """讀取設定檔（外觀主題、更新檢查的狀態等）；沒有檔案或內容壞掉就回傳空字典。"""
    try:
        with open(settings_path, encoding='utf-8') as f:
            data = json.load(f)
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def load_portrait_per_row(settings_path):
    """報告裡直式照片每列幾張（上次的選擇）；沒有設定或設定檔被亂改就用預設。"""
    value = load_settings(settings_path).get('portrait_per_row')
    return value if type(value) is int and value in PORTRAIT_PER_ROW else PORTRAIT_PER_ROW[0]


def save_settings(settings_path, **changes):
    """把 changes 合併進設定檔（不會蓋掉其他設定）。回傳是否寫入成功。"""
    data = load_settings(settings_path)
    data.update(changes)
    try:
        tmp_path = settings_path + '.tmp'
        ensure_parent_dir(tmp_path)
        with open(tmp_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False)
        os.replace(tmp_path, settings_path)       # 原子替換，寫到一半當機不會留下壞掉的設定檔
    except OSError as e:
        logging.error(f"無法儲存設定: {e}")
        return False
    return True


def load_theme_name(settings_path):
    """讀取記住的外觀主題名稱；沒有設定或名稱無效就用預設主題。"""
    name = load_settings(settings_path).get('theme')
    return name if name in THEMES else DEFAULT_THEME


def load_font_name(settings_path):
    """讀取記住的介面字型選擇（顯示名稱）；沒有設定或名稱無效就用預設字型。"""
    name = load_settings(settings_path).get('font')
    return name if isinstance(name, str) and name in FONT_CHOICES else DEFAULT_FONT_NAME     # 設定檔可能被亂改成清單等


TAB_MARK_PX = 14        # 分頁上標記圖的大小（96 dpi 時的像素）


def make_mark_image(state, color, pixels):
    """分頁標記圖：missing＝橘色（依主題）小圓點、done＝打勾。用 4 倍大小畫再縮小，邊緣才平滑。"""
    scale = 4
    size = pixels * scale
    image = Image.new('RGBA', (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    if state == 'missing':
        radius = size * 0.26
        draw.ellipse((size / 2 - radius, size / 2 - radius, size / 2 + radius, size / 2 + radius), fill=color)
    else:
        width = int(size * 0.15)
        draw.line((size * .18, size * .55, size * .42, size * .78), fill=color, width=width)
        draw.line((size * .42, size * .78, size * .82, size * .25), fill=color, width=width)
    return image.resize((pixels, pixels), Image.Resampling.LANCZOS)


def pick_font_family(root, choice=None):
    """依選擇（FONT_CHOICES 的顯示名稱，沒給就用預設）挑字型家族；選的字型找不到就依序退回另一個字型、Arial。"""
    load_private_fonts()
    families = set(tkfont.families(root))
    default = FONT_CHOICES[DEFAULT_FONT_NAME]
    wanted = FONT_CHOICES.get(choice, default) if isinstance(choice, str) else default
    for family in (wanted, default, *FONT_CHOICES.values()):
        if family in families:
            return family
    return 'Arial'


def scale_gui_fonts(root, delta, family=None, weight=None):
    """把 Tk 的預設字型（按鈕、輸入框、文字區、分頁等）加大 delta 點，並可一併換字型。"""
    for name in ('TkDefaultFont', 'TkTextFont', 'TkFixedFont', 'TkMenuFont', 'TkHeadingFont',
                 'TkCaptionFont', 'TkSmallCaptionFont', 'TkIconFont', 'TkTooltipFont'):
        try:
            font = tkfont.nametofont(name, root=root)
        except tk.TclError:
            continue
        base = root.__dict__.setdefault('_yscv_font_base', {})        # 第一次看到的原始字級；之後重複呼叫不會一直加大
        size = base.setdefault(name, font.cget('size'))
        font.configure(size=size + delta if size > 0 else size - delta)  # 負值代表像素
        if family:
            font.configure(family=family)
        if weight:
            font.configure(weight=weight)

def is_unsafe_draft_path(path):
    r"""草稿（可能來自別人）裡不能信任的照片路徑：不是文字、含空字元、不是完整路徑，或是網路路徑
    （\\主機\分享：Windows 會向那台主機連線並送出登入雜湊）與裝置路徑（\\?\、\\.\）。"""
    if not isinstance(path, str) or not path or '\0' in path or not os.path.isabs(path):
        return True
    return path.replace('/', '\\').startswith('\\\\')


def widget_set(widget, value):
    """設定欄位內容：輸入框、唯讀下拉選單、核取方塊與自訂欄位（有 set_value 的）都適用。"""
    if hasattr(widget, 'set_value'):
        widget.set_value(value)
    elif isinstance(widget, ttk.Combobox):
        widget.set(value)
    else:
        widget.delete(0, tk.END)
        widget.insert(0, value)


class CheckField(ttk.Checkbutton):
    """核取方塊，介面和輸入框一樣有 get()：打勾是 '1'，沒打勾是 ''（草稿與未填檢查可以共用）。"""

    def __init__(self, master, text, **kwargs):
        self.var = tk.BooleanVar(master=master)
        super().__init__(master, text=text, variable=self.var, **kwargs)

    def get(self):
        return '1' if self.var.get() else ''

    def set_value(self, value):
        self.var.set(str(value) in ('1', 'True', 'true'))

    def on_change(self, callback):
        self.configure(command=callback)


class ReportGeneratorGUI:
    """保育巡查回報單的畫面。其他回報單（塔塔加、生態廁所）繼承這個類別，只覆寫下面的類別屬性與
    build_tabs / collect_data / blank_fields / make_report 等方法，照片、草稿、自動存檔等功能共用。"""

    REPORT_ID = 'patrol'              # 草稿裡記錄是哪一種回報單，避免載入到別種回報單
    REPORT_NAME = '保育巡查回報單'
    DEFAULT_TEMPLATE_PATH = TEMPLATE_PATH
    DEFAULT_AUTOSAVE_PATH = DEFAULT_AUTOSAVE_PATH
    PHOTO_CATEGORIES = PHOTO_CATEGORIES
    PHOTO_SHORT_NAMES = PHOTO_SHORT_NAMES
    LEGACY_PHOTO_CATEGORIES = LEGACY_PHOTO_CATEGORIES
    PHOTOS_TAB = TAB_PHOTOS
    PHOTO_HEADING = "九、服勤照片"
    PHOTO_PANEL_MIN_WIDTH = 0         # 照片表格區的最小寬度（只有一個分類時，小分頁列太窄，要另外撐寬）
    CAPTION_LABELS = ('說明：',)       # 每張照片要填幾個欄位（多個欄位的內容以換行串在一起存成說明）
    ENTRY_FIELDS = ENTRY_FIELDS
    REPORT_DATE_FIELDS = REPORT_DATE_FIELDS
    CHOOSE_PORTRAIT_PER_ROW = True          # 照片分頁有「直式照片每列幾張」的選項（其他回報單的照片版面是範本固定的）
    DEFAULT_FIELDS = {}               # 欄位預設值 {欄位名稱: 文字}：欄位是空的就自動帶入，之後可以自由修改
    FIELD_TAB = FIELD_TAB
    FIELD_NAMES = FIELD_NAMES
    TAB_ORDER = [TAB_BASIC, TAB_ROAD, TAB_FACILITY, TAB_NATURE, TAB_FEEDBACK, TAB_PHOTOS]

    def __init__(self, root, autosave_path=None, restore_on_start=True,
                 autosave_interval_ms=AUTOSAVE_INTERVAL_MS, template_path=None,
                 settings_path=DEFAULT_SETTINGS_PATH):
        self.root = root
        self.settings_path = settings_path
        self.font_name = load_font_name(settings_path)
        self.font_family = pick_font_family(root, self.font_name)
        scale_gui_fonts(root, GUI_FONT_DELTA, self.font_family, GUI_FONT_WEIGHT)
        self.theme_name = self._load_theme_setting()
        self.palette = THEMES[self.theme_name]
        self.portrait_per_row = load_portrait_per_row(self.settings_path)
        self._word = None              # 產生報告期間開著的 Word（WordSession）
        self._tab_leading = {}         # 分頁標題 -> 標籤前面本來就有的圖示（PIL 圖，例如生態廁所的廁所圖示）
        self._tab_states = {}
        self._photo_tab_states = {}
        self._build_mark_images()
        self._setup_style()
        self._style_dialog_default_button()
        self.autosave_path = autosave_path or self.DEFAULT_AUTOSAVE_PATH
        self.autosave_interval_ms = autosave_interval_ms
        self.root.title(self.window_title())
        set_window_icon(self.root)
        width = min(WINDOW_WIDTH, max(900, self.root.winfo_screenwidth() - 40))
        self.root.geometry(f"{width}x820")

        self.template_path = template_path or self.DEFAULT_TEMPLATE_PATH
        self.photo_files = {c: [] for c in self.PHOTO_CATEGORIES}  # 依 Word 順序
        self.photo_captions = {c: {} for c in self.photo_files}  # category -> {path: caption}
        self._size_cache = {}  # (路徑, 修改時間) -> (寬, 高)，表格顯示橫／直用
        self.photo_crops = {c: {} for c in self.photo_files}  # category -> {path: (左, 上, 右, 下) 占原圖的比例}（不改原檔）
        self.photo_rotations = {c: {} for c in self.photo_files}  # category -> {path: 順時針角度 90/180/270}（不改原檔）
        self._last_dir = default_save_dir()  # 存檔對話框預設資料夾
        self.listboxes = {}
        self._scroll_tabs = {}  # 分頁標題 -> (canvas, 內容框)
        self._tab_frames = {}   # 分頁標題 -> 分頁的框架（分頁名稱後面會加 ●，不能靠名稱找）
        self._tab_refits = {}   # 分頁標題 -> 重新量測內容高度、調整捲動範圍的函式
        self.category_labels = {}  # 照片分類 -> 表格上方的標題（帶張數與未填數量）
        self.previews = {}   # category -> PhotoPreview（所有分類共用同一個預覽區）
        self.jump_buttons = {}   # category -> 「跳到下一張未填說明」按鈕
        self._caption_target = None  # 說明輸入框目前對應的 (分類, 路徑)
        self._drag = None    # 拖曳排序中：[分類, 目前索引]
        self._drag_marker = None  # 拖到別的分頁時，表格上顯示「會插在這裡」的橫線
        self.text_fields = {}
        self.text_grips = {}

        self._ui_queue = queue.Queue()
        self.create_widgets()
        self._fill_report_date()
        self._drain_ui_queue()

        # 草稿狀態：與「上次儲存」或「空白」比較，判斷是否有未存內容
        self._saved_signature = self._signature()
        self._blank_signature = self._signature(with_report_date=False)
        self._last_autosave_signature = None
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        messagebox.attach(self)
        self._bind_shortcuts()
        self._enable_file_drop()
        self.root.after(self.autosave_interval_ms, self._autosave_tick)
        if restore_on_start:
            self.root.after(300, self.offer_restore)
        self._fit_window_height()
        if not os.path.exists(self.template_path):
            self.root.after(200, lambda: messagebox.showerror("錯誤", self._missing_template_message()))

    def window_title(self):
        return f'{APP_TITLE}－{self.REPORT_NAME}'

    # 啟動時只需要量「最高的那一頁」（其他頁一定比它矮；測試會檢查這件事）：保育巡查是「設施」，其他兩種是照片頁。
    # 沒設定、或設定的分頁不存在就量全部。
    MEASURE_TABS = (TAB_FACILITY,)
    # 啟動時把這些分頁的填寫框平均加高到填滿分頁，下面不要留一大片空白（最高的那一頁已經滿了，不用處理）
    FILL_TEXT_TABS = (TAB_ROAD, TAB_NATURE, TAB_FEEDBACK)

    def _tabs_extra_height(self, all_tabs=False):
        """要檢查的分頁（預設只有最高的那一頁，all_tabs=True 是全部）中，內容比可視區域高出最多的像素數（0 表示都放得下）。"""
        current = self.notebook.select()
        extra = 0
        titles = [t for t in self.MEASURE_TABS if t in self._scroll_tabs] if not all_tabs else []
        for title, (canvas, inner, _) in self._scroll_tabs.items():
            if titles and title not in titles:
                continue
            self.notebook.select(self._tab_by_title(title))
            self.root.update()
            extra = max(extra, inner.winfo_reqheight() - canvas.winfo_height())
        self.notebook.select(current)
        return max(0, extra)

    def _grow_window(self, extra):
        """把視窗加高 extra 像素（最多到螢幕允許的高度），回傳還差多少。"""
        root = self.root
        available = max(0, root.winfo_screenheight() - 90 - root.winfo_height())
        grow = min(extra + 6, available)
        if grow > 0:
            height = root.winfo_height() + grow
            top = max(0, min(root.winfo_y(), root.winfo_screenheight() - height - 90))
            root.geometry(f"{root.winfo_width()}x{height}+{root.winfo_x()}+{top}")
            root.update()
        return max(0, extra - grow)

    def _fit_window_height(self):
        """讓每個分頁預設都不需要捲動：先把視窗加高；螢幕不夠高時，依序縮小照片清單（3 列）、文字區（最少 3 列）。

        量測時會切換分頁；為了不讓使用者看到畫面閃動，量測期間蓋一層「正在準備畫面」的遮罩（含來回移動的進度條），
        視窗本身保持可見、不透明，狀態列也同步說明。
        """
        status = getattr(self, 'status_label', None)
        if status is not None:
            status.config(text=LOADING_MESSAGE)
        cover = self._show_loading_cover()
        original = self.notebook.select()
        try:
            self._measure_and_fit()
            self._fill_text_tabs()
        finally:
            try:
                self.notebook.select(original)
            except tk.TclError:
                pass
            self._hide_loading_cover(cover)
            if status is not None:
                status.config(text="準備就緒")

    def _show_loading_cover(self):
        """在整個視窗上蓋一層載入中的畫面：一行說明加來回移動的進度條。"""
        p = self.palette
        cover = tk.Frame(self.root, background=p['bg'])
        cover.place(x=0, y=0, relwidth=1, relheight=1)
        middle = tk.Frame(cover, background=p['bg'])
        middle.place(relx=0.5, rely=0.45, anchor=tk.CENTER)
        tk.Label(middle, text=LOADING_MESSAGE, font=(self.font_family, 14 + GUI_FONT_DELTA, 'bold'),
                 foreground=p['heading_fg'], background=p['bg']).pack(pady=(0, 14))
        bar = ttk.Progressbar(middle, mode='indeterminate', length=280)
        bar.pack()
        bar.start(12)
        cover.lift()
        self.loading_cover = cover
        self.root.update()
        return cover

    def _hide_loading_cover(self, cover):
        try:
            cover.destroy()
        except tk.TclError:
            pass
        self.loading_cover = None

    def _fill_text_tabs(self):
        """FILL_TEXT_TABS 裡的分頁：把填寫框平均加高，讓內容剛好填滿分頁（下面不要留一大片空白，也不用捲動）。"""
        for title in self.FILL_TEXT_TABS:
            if title not in self._scroll_tabs:
                continue
            canvas, inner, _ = self._scroll_tabs[title]
            fields = [w for key, w in self.text_fields.items() if self.FIELD_TAB.get(key) == title]
            if not fields:
                continue
            self.notebook.select(self._tab_by_title(title))
            self.root.update()
            line = tkfont.Font(root=self.root, font=fields[0].cget('font')).metrics('linespace')
            add = (canvas.winfo_height() - inner.winfo_reqheight() - FILL_MARGIN_PX) // (line * len(fields))
            if add <= 0:
                continue
            for widget in fields:
                widget.configure(height=min(TEXT_MAX_LINES, int(widget.cget('height')) + add))
            self.root.update()
            while inner.winfo_reqheight() > canvas.winfo_height() and any(int(w.cget('height')) > TEXT_MIN_LINES for w in fields):
                for widget in fields:                    # 保險：加高後超出可視範圍就一行一行減回來
                    widget.configure(height=max(TEXT_MIN_LINES, int(widget.cget('height')) - 1))
                self.root.update()
        self._refit_scroll_tabs()

    def _measure_and_fit(self):
        self.root.update()
        extra = self._tabs_extra_height()
        if extra > 0:
            self._grow_window(extra)
            extra = self._tabs_extra_height()
        if extra > 0:  # 螢幕高度不夠：縮小每個照片清單的列數，省下空間
            for listbox in self.listboxes.values():
                listbox.configure(height=PHOTO_TABLE_ROWS_COMPACT)
            self._refit_scroll_tabs()
            self.root.update()
            extra = self._tabs_extra_height()
            if extra > 0:
                self._grow_window(extra)
                extra = self._tabs_extra_height()
        if extra > 0:  # 還是放不下：文字輸入區各少 2 列（最少 3 列）
            for text in self.text_fields.values():
                text.configure(height=max(3, int(text.cget('height')) - 2))
            self.root.update()
            extra = self._tabs_extra_height()
            if extra > 0:
                self._grow_window(extra)

    def _bind_shortcuts(self):
        """快捷鍵：Ctrl+S 儲存草稿、Ctrl+L 載入草稿、Ctrl+G 產生報告、Ctrl+E 離開（大小寫都可以）。"""
        actions = {'s': self.save_draft, 'l': self.load_draft, 'g': self._shortcut_generate, 'e': self.on_close}
        for key, action in actions.items():
            for k in (key, key.upper()):
                self.root.bind_all(f'<Control-{k}>', lambda e, f=action: self._run_shortcut(f))

    def _run_shortcut(self, action):
        action()
        return 'break'  # 不要再交給文字框等元件處理

    def _shortcut_generate(self):
        if str(self.generate_btn['state']) == 'disabled':  # 正在產生報告時，忽略重複觸發
            return
        self.generate_report()

    def _tab_by_title(self, title):
        """用分頁的原始名稱找到分頁（分頁上顯示的文字可能多了「●」標記）。"""
        if title in self._tab_frames:
            return str(self._tab_frames[title])
        for tab in self.notebook.tabs():
            if self.notebook.tab(tab, 'text') == title:
                return tab
        raise KeyError(title)

    def _missing_template_message(self):
        return f"找不到模板檔案：\n{self.template_path}\n\n請確認它和程式放在同一個資料夾。"

    def _load_theme_setting(self):
        return load_theme_name(self.settings_path)

    def _save_theme_setting(self):
        save_settings(self.settings_path, theme=self.theme_name)

    def _setup_style(self):
        """依目前主題設定外觀：分頁是一個個分開的標籤（目前分頁較突出），按鈕採淺底深字。"""
        p = self.palette
        style = ttk.Style(self.root)
        style.theme_use('clam')
        self.root.configure(background=p['bg'])
        style.configure('.', background=p['bg'], foreground=p['text'])
        style.configure('TEntry', foreground=p['text'], fieldbackground='#ffffff')
        style.configure('TCombobox', foreground=p['text'], fieldbackground='#ffffff')
        style.configure('TMenubutton', foreground=p['text'])
        style.configure('TButton', foreground=p['text'])
        style.configure('Hint.TLabel', foreground=p['muted'])
        # 填寫框下方的調整高度拉桿：沒有邊框的細條，中間一小段淡色橫線；滑鼠移上去才加深
        style.configure('Grip.TLabel', background=p['bg'], foreground=p['border'], relief='flat',
                        borderwidth=0, padding=(0, 0), font=(self.font_family, 10 + GUI_FONT_DELTA))
        style.map('Grip.TLabel', foreground=[('active', p['muted'])])
        style.configure('Sub.TNotebook', background=p['bg'], bordercolor=p['border'], lightcolor=p['border'],
                        darkcolor=p['border'], borderwidth=1, tabmargins=(2, 4, 2, 0))
        style.configure('Sub.TNotebook.Tab', padding=(16, 6), font=(self.font_family, 10 + GUI_FONT_DELTA),  # 小分頁含 ✓，不用粗體
                        background=p['tab_idle'], foreground=p['tab_idle_fg'],
                        bordercolor=p['border'], lightcolor=p['border'], darkcolor=p['border'])
        style.map('Sub.TNotebook.Tab', background=[('selected', '#ffffff'), ('active', p['tab_hover'])],
                  foreground=[('selected', p['heading_fg'])], padding=[('selected', (16, 9))])
        style.configure('Photo.Treeview', rowheight=34, font=(self.font_family, 9 + GUI_FONT_DELTA),
                        foreground=p['text'], fieldbackground='#ffffff', background='#ffffff')
        style.configure('Photo.Treeview.Heading', font=(self.font_family, 9 + GUI_FONT_DELTA),
                        background=p['tab_idle'], foreground=p['field_fg'])
        style.configure('List.TMenubutton', foreground=p['text'], font=(self.font_family, self._list_menu_pt()))
        style.configure('TNotebook', background=p['bg'], bordercolor=p['border'], lightcolor=p['border'],
                        darkcolor=p['border'], borderwidth=2, tabmargins=(4, 4, 4, 0), tabposition='nw')
        style.configure('TNotebook.Tab', padding=TAB_PADDING, font=(self.font_family, 10 + GUI_FONT_DELTA, 'bold'), background=p['tab_idle'], foreground=p['tab_idle_fg'],
                        bordercolor=p['border'], lightcolor=p['border'], darkcolor=p['border'], borderwidth=2)
        style.map('TNotebook.Tab',
                  background=[('selected', p['tab_active']), ('active', p['tab_hover'])],
                  foreground=[('selected', p['tab_active_fg'])],
                  padding=[('selected', TAB_PADDING_ACTIVE)],
                  expand=[('selected', (0, 0, 0, 0))])
        style.configure('Heading.TLabel', font=(self.font_family, 12 + GUI_FONT_DELTA, 'bold'), foreground=p['heading_fg'])
        style.configure('Field.TLabel', font=(self.font_family, 10 + GUI_FONT_DELTA), foreground=p['field_fg'])
        dialog_font = (self.font_family, 9 + GUI_FONT_DELTA + DIALOG_FONT_EXTRA_PT)
        style.configure('Dialog.TButton', font=dialog_font, padding=(18, 6))
        for name, key in (('Primary.TButton', 'primary'), ('Danger.TButton', 'danger')):
            fill, fg = p[key], p[f'{key}_fg']
            style.configure(name, background=fill, foreground=fg, bordercolor=p[f'{key}_border'],
                            lightcolor=BEVEL_LIGHT, darkcolor=mix_color(fill, '#000000', BEVEL_DARK_RATIO))
            style.map(name, background=[('disabled', '#e5e7eb'), ('active', p[f'{key}_active']),
                                        ('pressed', p[f'{key}_active'])],
                      foreground=[('disabled', '#9ca3af'), ('active', fg), ('pressed', fg)])

    def _style_dialog_default_button(self):
        """對話框裡預設的按鈕（按 Enter 會按到的）用主要按鈕的顏色，一眼看得出來。"""
        p = self.palette
        style = ttk.Style(self.root)
        dialog_font = (self.font_family, 9 + GUI_FONT_DELTA + DIALOG_FONT_EXTRA_PT)
        style.configure('DialogDefault.TButton', font=dialog_font, padding=(18, 6), background=p['primary'],
                        foreground=p['primary_fg'], bordercolor=p['primary_border'], lightcolor=BEVEL_LIGHT,
                        darkcolor=mix_color(p['primary'], '#000000', BEVEL_DARK_RATIO))
        style.map('DialogDefault.TButton', background=[('active', p['primary_active'])],
                  foreground=[('active', p['primary_fg'])])

    def apply_theme(self, name):
        """切換外觀主題並記住選擇。"""
        if name not in THEMES:
            return
        self.theme_name = name
        self.palette = THEMES[name]
        self._build_mark_images()
        self._setup_style()
        self._style_dialog_default_button()
        self._recolor(self.root)
        for category in self.listboxes:
            self._render_list(category)
        self._refit_scroll_tabs()
        self._save_theme_setting()
        if hasattr(self, 'theme_var'):
            self.theme_var.set(name)
        self.status_label.config(text=f"已套用外觀：{name}")

    def _center_theme_dropdown(self):
        """外觀下拉選單：選項文字置中（展開的清單也置中；Tk 8.6 的清單支援 -justify）。"""
        popdown = self.root.tk.eval(f'ttk::combobox::PopdownWindow {self.theme_box}')
        self.root.tk.call(f'{popdown}.f.l', 'configure', '-justify', 'center')

    def _recolor(self, widget):
        """ttk 元件會自動跟著樣式變色；原生 tk 的容器（Canvas/Frame/Label）要手動換底色。"""
        for child in widget.winfo_children():
            kind = child.winfo_class()
            if kind in ('Canvas', 'Frame'):
                child.configure(background=self.palette['bg'])
            elif kind == 'Label':
                child.configure(background=self.palette['bg'], foreground=self.palette['muted'])
            elif kind in ('Text', 'Listbox'):
                child.configure(foreground=self.palette['text'])
            self._recolor(child)

    def create_widgets(self):
        main_frame = ttk.Frame(self.root, padding=(10, 2, 10, 10))
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)

        row = 0
        notebook = ttk.Notebook(main_frame)
        notebook.grid(row=row, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 2))
        main_frame.rowconfigure(row, weight=1)

        self.notebook = notebook
        self.build_tabs(notebook)
        notebook.bind('<<NotebookTabChanged>>', lambda e: self._refit_scroll_tabs())

        row += 1
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=row, column=0, columnspan=3, pady=(6, 6))

        ttk.Button(button_frame, text="載入草稿(L)", command=self.load_draft).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="儲存草稿(S)", command=self.save_draft).pack(side=tk.LEFT, padx=5)
        self.generate_btn = ttk.Button(button_frame, text="產生報告(G)", command=self.generate_report,
                                       style='Primary.TButton')
        self.generate_btn.pack(side=tk.LEFT, padx=5)
        self.clear_btn = ttk.Button(button_frame, text="清除所有資料", command=self.clear_all, style='Danger.TButton')
        self.clear_btn.pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="離開(E)", command=self.on_close).pack(side=tk.LEFT, padx=5)

        row += 1
        self.status_label = ttk.Label(main_frame, text="準備就緒", relief=tk.SUNKEN)
        self.status_label.grid(row=row, column=0, columnspan=2, sticky=(tk.W, tk.E))
        # 產生報告時，狀態列右側顯示來回移動的進度條（平常不顯示）
        self.busy_bar = ttk.Progressbar(self.status_label, mode='indeterminate', length=160)
        theme_frame = ttk.Frame(main_frame)
        theme_frame.grid(row=row, column=2, sticky=tk.E, padx=(10, 0))
        ttk.Label(theme_frame, text="外觀：").pack(side=tk.LEFT)
        self.theme_var = tk.StringVar(master=self.root, value=self.theme_name)
        theme_box = ttk.Combobox(theme_frame, textvariable=self.theme_var, values=list(THEMES),
                                 state='readonly', width=9, justify=tk.CENTER)
        theme_box.pack(side=tk.LEFT)
        theme_box.bind('<<ComboboxSelected>>', lambda e: self.apply_theme(self.theme_var.get()))
        self.theme_box = theme_box
        self.version_label_widget = ttk.Label(theme_frame, text=version_label(), foreground=VERSION_COLOR,
                                              font=(self.font_family, VERSION_FONT_PT))
        self.version_label_widget.pack(side=tk.LEFT, padx=(12, 0))      # 版本放在右下角，灰色小字
        self._center_theme_dropdown()
        self._recolor(self.root)
        for name in self.ENTRY_FIELDS:
            self._watch(getattr(self, name))
        for widget in self.text_fields.values():
            self._watch(widget)
        self._update_marks()

    def build_tabs(self, notebook):
        """建立所有分頁（子類別覆寫這個方法，換成自己的欄位）。"""
        self.create_basic_info_tab(notebook)
        self.create_text_tab(notebook, TAB_ROAD, [
            ("一、道路、步道狀況及維護情形（如有坍方、雜草等地點及維護處理等）", None),
            ("1、道路、步道狀況及維護情形：", "road_status"),
            ("2、道路、步道雜草情形：", "road_grass"),
            ("3、其他：", "road_other"),
        ], height=5)
        self.create_text_tab(notebook, TAB_FACILITY, [
            ("二、設施狀況及維護情形（如山屋、牌誌、木棧道等設施損壞紀錄地點、種類數量及維護處理情形等）", None),
            ("1、山屋：", "facility_house"),
            ("2、牌示：", "facility_sign"),
            ("3、木棧道：", "facility_bridge"),
            ("4、其他：", "facility_other"),
        ], height=5)
        self.create_text_tab(notebook, TAB_NATURE, [
            ("三、自然資源狀況（如特殊植物、動物、人文、地質地形、水文等資源之地點、數量及周圍環境紀錄等）：", "nature"),
            ("四、環境清理及遊客宣導情形（如垃圾清理及帶下山、遊客登山安全、環境保護宣導等情形）：", "environment"),
            ("五、遊客違法情形（如非法入園、亂丟垃圾、走捷徑等登山違法情形紀錄登山團體與人員）：", "violation"),
        ], height=6)
        self.create_text_tab(notebook, TAB_FEEDBACK, [
            ("六、登山遊客反應意見：", "feedback"),
            ("七、協勤心得與建議：", "reflection"),
            ("八、相關疑問與解答：（將服勤期間相關疑問，以及透過職員或其他志工尋得之答案記錄下來）", "questions"),
        ], height=6)
        self.create_photo_tab(notebook, TAB_PHOTOS)

    # ---- 共用：可捲動分頁
    @staticmethod
    def _update_scrollbar(canvas, scrollbar, lo, hi):
        """內容放得下就把捲動軸藏起來，放不下才顯示。"""
        scrollbar.set(lo, hi)
        fits = float(lo) <= 0.0 and float(hi) >= 1.0
        if fits and scrollbar.winfo_manager():
            scrollbar.pack_forget()
        elif not fits and not scrollbar.winfo_manager():
            scrollbar.pack(side="right", fill="y", before=canvas)

    def make_scrollable_tab(self, notebook, title):
        frame = ttk.Frame(notebook, padding="10")
        notebook.add(frame, text=title)

        canvas = tk.Canvas(frame, highlightthickness=0, background=self.palette['bg'])
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)

        window = canvas.create_window((0, 0), window=inner, anchor="nw")
        self._scroll_tabs[title] = (canvas, inner, scrollbar)
        self._tab_frames[title] = frame
        def refit(_event=None):
            canvas.itemconfigure(window, width=max(1, canvas.winfo_width()),
                                 height=max(canvas.winfo_height(), inner.winfo_reqheight()))
            canvas.configure(scrollregion=canvas.bbox("all"))

        inner.bind("<Configure>", refit)
        canvas.bind("<Configure>", refit)
        self._tab_refits[title] = refit
        canvas.configure(yscrollcommand=lambda lo, hi: self._update_scrollbar(canvas, scrollbar, lo, hi))

        def on_wheel(event):
            # 文字框/清單自己有捲動，不要連帶捲動分頁
            if isinstance(event.widget, (tk.Text, tk.Listbox)):
                return
            # 只處理滑鼠位於本分頁內的事件（用 bind_all，避免 Enter/Leave 在子元件間誤觸發）
            w = event.widget
            while w is not None and w is not frame:
                w = getattr(w, 'master', None)
            if w is frame and frame.winfo_ismapped():
                canvas.yview_scroll(int(-event.delta / 120), "units")

        canvas.bind_all("<MouseWheel>", on_wheel, add="+")

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        inner.columnconfigure(0, weight=1)
        return inner

    def create_basic_info_tab(self, notebook):
        frame = ttk.Frame(notebook, padding="10")
        notebook.add(frame, text=TAB_BASIC)
        self._tab_frames[TAB_BASIC] = frame
        frame.columnconfigure(1, weight=1)

        def date_entries(parent, prefix):
            """年/月/日輸入框；每個單位字前後的間距相同（左右各 4 像素），起迄兩組看起來一樣寬。"""
            for key, unit, width in (('year', '年', 8), ('month', '月', 5), ('day', '日', 5)):
                entry = ttk.Entry(parent, width=width, justify=tk.CENTER)
                entry.pack(side=tk.LEFT)
                ttk.Label(parent, text=unit).pack(side=tk.LEFT, padx=DATE_UNIT_PADX)
                setattr(self, f'{prefix}{key}', entry)

        row = 0
        ttk.Label(frame, text="1. 填表日期:", style='Field.TLabel').grid(row=row, column=0, sticky=tk.W, pady=5)
        date_frame = ttk.Frame(frame)
        date_frame.grid(row=row, column=1, sticky=tk.W, padx=5)
        date_entries(date_frame, '')

        row += 1
        ttk.Label(frame, text="2. 協勤人員姓名:", style='Field.TLabel').grid(row=row, column=0, sticky=tk.W, pady=5)
        self.personnel = ttk.Entry(frame, width=50)
        self.personnel.grid(row=row, column=1, sticky=(tk.W, tk.E), padx=5)

        row += 1
        ttk.Label(frame, text="3. 協勤日期:", style='Field.TLabel').grid(row=row, column=0, sticky=tk.W, pady=5)
        date_range_frame = ttk.Frame(frame)
        date_range_frame.grid(row=row, column=1, sticky=tk.W, padx=5)
        date_entries(date_range_frame, 'start_')
        ttk.Label(date_range_frame, text="至").pack(side=tk.LEFT, padx=DATE_RANGE_PADX)
        date_entries(date_range_frame, 'end_')

        row += 1
        ttk.Label(frame, text="4. 協勤地點:", style='Field.TLabel').grid(row=row, column=0, sticky=tk.W, pady=5)
        self.location = ttk.Entry(frame, width=50)
        self.location.grid(row=row, column=1, sticky=(tk.W, tk.E), padx=5)

    def create_text_tab(self, notebook, title, fields, height):
        inner = self.make_scrollable_tab(notebook, title)
        row_idx = 0
        for label, key in fields:
            if key is None:
                heading = ttk.Label(inner, text=label, style='Heading.TLabel')
                heading.grid(row=row_idx, column=0, sticky=tk.W, pady=(15, 5))
                inner.bind('<Configure>', lambda e, lbl=heading: lbl.configure(wraplength=max(300, e.width - 30)), add='+')
                row_idx += 1
                continue
            header = ttk.Frame(inner)
            header.grid(row=row_idx, column=0, sticky=(tk.W, tk.E), pady=(10, 2))
            header.columnconfigure(0, weight=1)
            # 「三、…」「四、…」這類大項標題用標題樣式（藍色粗體）；「1、…」這類小項維持欄位標籤樣式
            is_section = re.match(r'[一二三四五六七八九十]+、', label) is not None
            title_label = ttk.Label(header, text=label, style='Heading.TLabel' if is_section else 'Field.TLabel')
            title_label.grid(row=0, column=0, sticky=tk.W)
            text_widget = scrolledtext.ScrolledText(inner, height=height, width=70, undo=True)
            menu_button = self._make_list_menu(header, text_widget)
            menu_button.grid(row=0, column=1, padx=2)
            # 標題先給它整行的寬度（扣掉右邊的下拉按鈕）；放得下就一行，視窗太窄才自動換行
            header.bind('<Configure>', lambda e, lbl=title_label, btn=menu_button: lbl.configure(
                wraplength=max(240, e.width - btn.winfo_reqwidth() - 24)))
            text_widget.grid(row=row_idx + 1, column=0, sticky=(tk.W, tk.E), padx=5)
            text_widget.bind('<Return>', lambda e, w=text_widget: self._on_return(w))
            self.text_fields[key] = text_widget
            grip = ttk.Label(inner, text="━━━", style='Grip.TLabel', anchor=tk.CENTER, cursor='sb_v_double_arrow')
            grip.grid(row=row_idx + 2, column=0, sticky=(tk.W, tk.E), padx=5)
            self._bind_resize_grip(grip, text_widget)
            self.text_grips[key] = grip
            row_idx += 3

    def _bind_resize_grip(self, grip, text_widget):
        """文字框下方的拉桿：按住上下拖曳可以調整這個填寫框的高度（行數）。"""
        state = {}

        def start(event):
            state['y'] = event.y_root
            state['lines'] = int(text_widget.cget('height'))

        def drag(event):
            line_px = max(1, tkfont.Font(root=self.root, font=text_widget.cget('font')).metrics('linespace'))
            lines = state['lines'] + round((event.y_root - state['y']) / line_px)
            self.set_text_height(text_widget, lines)

        grip.bind('<Enter>', lambda e: grip.state(['active']))  # 滑鼠移上去線條加深
        grip.bind('<Leave>', lambda e: grip.state(['!active']))
        grip.bind('<Button-1>', start)
        grip.bind('<B1-Motion>', drag)

    def set_text_height(self, text_widget, lines):
        """設定填寫框的高度（行數，限制在 TEXT_MIN_LINES～TEXT_MAX_LINES），並重新計算分頁的捲動範圍。"""
        lines = max(TEXT_MIN_LINES, min(TEXT_MAX_LINES, int(lines)))
        if lines != int(text_widget.cget('height')):
            text_widget.configure(height=lines)
            self.root.update_idletasks()
            self._refit_scroll_tabs()
        return lines

    def _list_menu_pt(self):
        """下拉選單的字級 = 一般介面字級 + LIST_MENU_EXTRA_PT。"""
        base = abs(tkfont.nametofont('TkDefaultFont', root=self.root).cget('size'))
        return base + LIST_MENU_EXTRA_PT

    def _make_list_menu(self, parent, widget):
        """「項目符號/編號 ▾」下拉選單：選一種就套用到選取的行（再選同一種則取消）。"""
        button = ttk.Menubutton(parent, text="項目符號/編號", width=14, style='List.TMenubutton')
        menu = tk.Menu(button, tearoff=0, font=(self.font_family, self._list_menu_pt()))
        for symbol, name in BULLET_CHOICES:
            menu.add_command(label=f"{symbol}  {name}",
                             command=lambda w=widget, sym=symbol: self.apply_list(
                                 w, lambda lines: toggle_bullets(lines, sym)))
        menu.add_separator()
        menu.add_command(label="1. 2. 3.  編號", command=lambda w=widget: self.apply_list(w, toggle_numbers))
        menu.add_separator()
        menu.add_command(label="取消項目符號/編號", command=lambda w=widget: self.apply_list(w, remove_list_markers))
        button['menu'] = menu
        button.menu = menu
        return button

    def apply_list(self, widget, toggler):
        """對選取的行（沒有選取就是游標所在行）加上/取消項目符號或編號。"""
        try:
            first = int(widget.index(tk.SEL_FIRST).split('.')[0])
            last_index = widget.index(tk.SEL_LAST)
            last = int(last_index.split('.')[0])
            if last_index.endswith('.0') and last > first:
                last -= 1  # 選取範圍結尾剛好在下一行開頭，不算那一行
        except tk.TclError:
            first = last = int(widget.index(tk.INSERT).split('.')[0])
        old = widget.get(f'{first}.0', f'{last}.end')
        new = '\n'.join(toggler(old.split('\n')))
        widget.delete(f'{first}.0', f'{last}.end')
        widget.insert(f'{first}.0', new)
        end_line = first + new.count('\n')
        widget.tag_remove(tk.SEL, '1.0', tk.END)
        widget.tag_add(tk.SEL, f'{first}.0', f'{end_line}.end')
        widget.mark_set(tk.INSERT, f'{end_line}.end')
        widget.focus_set()
        self._refresh_tab_marks()

    def _on_return(self, widget):
        """在項目符號/編號的行按 Enter：自動接上下一個符號；空項目再按 Enter 則結束清單。"""
        line_start = widget.index('insert linestart')
        action, prefix = continue_list(widget.get(line_start, 'insert'))
        if action is None:
            return None
        if action == 'end':
            widget.delete(line_start, 'insert')
        else:
            widget.insert('insert', '\n' + prefix)
        return 'break'

    def _on_portrait_per_row(self, _event=None):
        self.portrait_per_row = PORTRAIT_PER_ROW[self.portrait_box.current()]
        self.portrait_box.selection_clear()
        save_settings(self.settings_path, portrait_per_row=self.portrait_per_row)

    def create_photo_tab(self, notebook, title):
        """服勤照片：六個分類用小分頁切換；左邊是兩欄表格（檔名｜說明），右邊是預覽與說明輸入框。"""
        inner = self.make_scrollable_tab(notebook, title)
        inner.columnconfigure(0, weight=0)  # 左邊寬度由小分頁列決定
        inner.columnconfigure(1, weight=1)  # 右邊預覽吃掉剩下的寬度
        inner.rowconfigure(1, weight=1)
        ttk.Label(inner, text=self.PHOTO_HEADING, style='Heading.TLabel').grid(
            row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 6))
        ttk.Label(inner, text=PHOTO_TAB_HINT, style='Hint.TLabel').grid(
            row=0, column=0, columnspan=2, sticky=tk.E)

        sub = ttk.Notebook(inner, style='Sub.TNotebook')
        sub.grid(row=1, column=0, sticky=(tk.N, tk.S))
        self.photo_notebook = sub
        self.photo_pages = {}
        for category in self.PHOTO_CATEGORIES:
            page = ttk.Frame(sub, padding=8)
            sub.add(page, text=self.PHOTO_SHORT_NAMES[category])
            page.columnconfigure(0, weight=1)
            page.rowconfigure(1, weight=1)
            header = ttk.Label(page, text=category, style='Field.TLabel')
            header.grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 6))

            table = PhotoTable(page, PHOTO_TABLE_ROWS)
            table.grid(row=1, column=0, sticky=(tk.N, tk.S, tk.W, tk.E))
            scrollbar = ttk.Scrollbar(page, orient="vertical", command=table.yview)
            scrollbar.grid(row=1, column=1, sticky=(tk.N, tk.S))
            table.configure(yscrollcommand=scrollbar.set)
            table.bind("<Double-Button-1>", lambda e, c=category, t=table: self._focus_caption(c, t))
            table.bind("<<TreeviewSelect>>", lambda e, c=category, t=table: self._on_photo_select(c, t))
            table.bind("<Button-1>", lambda e, c=category, t=table: self._drag_start(c, t, e))
            table.bind("<B1-Motion>", lambda e, c=category, t=table: self._drag_motion(c, t, e))
            table.bind("<ButtonRelease-1>", lambda e, c=category, t=table: self._drag_end(c, t, e))
            for key in ("n", "N"):  # 在表格中按 N：跳到下一張未填說明（Ctrl+N 不處理）
                table.bind(f"<KeyPress-{key}>", lambda e, c=category: self._on_n_key(e, c))
            table.bind("<Delete>", lambda e, c=category, t=table: self._on_delete_key(c, t))  # Delete：移除所選照片

            bar = ttk.Frame(page)
            bar.grid(row=2, column=0, columnspan=2, sticky=tk.W, pady=8)
            ttk.Button(bar, text="加入照片",
                       command=lambda c=category, t=table: self.select_photos(c, t)).pack(side=tk.LEFT, padx=(0, 6))
            ttk.Button(bar, text="移除所選照片",
                       command=lambda c=category, t=table: self.remove_photos(c, t)).pack(side=tk.LEFT, padx=(0, 6))
            ttk.Button(bar, text="移除全部照片",
                       command=lambda c=category, t=table: self.clear_photos(c, t)).pack(side=tk.LEFT, padx=(0, 6))
            jump = ttk.Button(bar, text="", command=lambda c=category: self._jump_next_missing(c))
            jump.pack(side=tk.LEFT, padx=(14, 0))

            self.listboxes[category] = table
            self.category_labels[category] = header
            self.jump_buttons[category] = jump
            self.photo_pages[category] = page
        sub.bind('<<NotebookTabChanged>>', lambda e: self._on_photo_subtab_changed())
        sub.bind('<Map>', lambda e: self.root.after_idle(self._align_photo_notebook))

        right = ttk.Frame(inner)
        right.grid(row=1, column=1, sticky=(tk.N, tk.S, tk.W, tk.E), padx=(18, 0), pady=(0, 0))
        right.columnconfigure(0, weight=1)
        right.rowconfigure(0, weight=1)
        self.photo_right_panel = right
        preview = PhotoPreview(right, self.font_family)
        preview.grid(row=0, column=0, sticky=(tk.N, tk.S, tk.W, tk.E))
        caption_bar = ttk.Frame(right)
        caption_bar.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=(6, 2))
        caption_bar.columnconfigure(0, weight=1)
        multi = len(self.CAPTION_LABELS) > 1
        ttk.Label(caption_bar, text="照片資料：" if multi else self.CAPTION_LABELS[0], style='Field.TLabel').grid(
            row=0, column=0, sticky=tk.W)
        self.crop_btn = ttk.Button(caption_bar, text="✂ 裁切", state='disabled', command=self.crop_current_photo)
        self.crop_btn.grid(row=0, column=1, padx=(0, 6))
        self.rotate_left_btn = ttk.Button(caption_bar, text="↺ 向左轉 90°", state='disabled',
                                          command=lambda: self.rotate_current_photo(-90))
        self.rotate_left_btn.grid(row=0, column=2)
        self.rotate_right_btn = ttk.Button(caption_bar, text="向右轉 90° ↻", state='disabled',
                                           command=lambda: self.rotate_current_photo(90))
        self.rotate_right_btn.grid(row=0, column=3, padx=(6, 0))
        fields = ttk.Frame(right)
        fields.grid(row=2, column=0, sticky=(tk.W, tk.E))
        fields.columnconfigure(1 if multi else 0, weight=1)
        self.caption_vars, self.caption_entries = [], []
        for i, label in enumerate(self.CAPTION_LABELS):
            var = tk.StringVar(master=self.root)
            entry = ttk.Entry(fields, textvariable=var, state='disabled')
            if multi:
                ttk.Label(fields, text=label, style='Field.TLabel').grid(row=i, column=0, sticky=tk.W, padx=(0, 6))
                entry.grid(row=i, column=1, sticky=(tk.W, tk.E), pady=1)
            else:
                entry.grid(row=0, column=0, sticky=(tk.W, tk.E))
            entry.bind('<Return>', lambda e, index=i: self._caption_return(e, index))
            entry.bind('<FocusOut>', lambda e: self._commit_caption())
            self.caption_vars.append(var)
            self.caption_entries.append(entry)
        self.caption_var, self.caption_entry = self.caption_vars[0], self.caption_entries[0]
        bottom = ttk.Frame(right)
        bottom.grid(row=3, column=0, sticky=(tk.W, tk.E), pady=(2, 0))
        ttk.Label(bottom, text="Enter：儲存並跳到下一張", style='Hint.TLabel').pack(side=tk.LEFT)
        if self.CHOOSE_PORTRAIT_PER_ROW:
            self.portrait_box = ttk.Combobox(bottom, values=[f'{n} 張' for n in PORTRAIT_PER_ROW], state='readonly',
                                             width=5, justify=tk.CENTER)
            self.portrait_box.set(f'{self.portrait_per_row} 張')
            self.portrait_box.pack(side=tk.RIGHT)
            self.portrait_box.bind('<<ComboboxSelected>>', self._on_portrait_per_row)
            ttk.Label(bottom, text="報告裡直式照片每列：", style='Field.TLabel').pack(side=tk.RIGHT, padx=(0, 4))
        self.photo_preview = preview
        for category in self.PHOTO_CATEGORIES:
            self.previews[category] = preview

    # ---- 事件處理
    def _photo_orientation(self, category, filepath):
        """照片現在的方向（含 EXIF 與使用者旋轉）：'橫'、'直'；讀不到檔案回傳 '？'。尺寸有快取，不會每次重畫都開檔。"""
        try:
            key = (filepath, os.path.getmtime(filepath))
        except OSError:
            return '？'
        size = self._size_cache.get(key)
        if size is None:
            try:
                with Image.open(filepath) as img:
                    width, height = img.size
                    if img.getexif().get(0x0112, 1) in (5, 6, 7, 8):  # EXIF 旋轉後寬高互換
                        width, height = height, width
            except Exception:
                return '？'
            size = self._size_cache[key] = (width, height)
        width, height = size
        crop = self.photo_crops[category].get(filepath)
        if crop:  # 裁切後的比例才是報告裡實際的方向
            width, height = width * (crop[2] - crop[0]), height * (crop[3] - crop[1])
        if self.photo_rotations[category].get(filepath, 0) in (90, 270):
            width, height = height, width
        return '橫' if width >= height else '直'

    def _photo_label(self, category, filepath):
        """表格「檔名」欄的文字：「記號 (橫) 檔名」；已填說明記號是 ✓，沒填是 ●；已裁切的在 (橫)/(直) 後面加 ✂。"""
        mark = MARK_DONE if self.photo_captions[category].get(filepath) else MARK_MISSING
        cropped = f" {MARK_CROPPED}" if self.photo_crops[category].get(filepath) else ""
        return f"{mark} ({self._photo_orientation(category, filepath)}){cropped} {os.path.basename(filepath)}"

    def missing_caption_count(self, category):
        return sum(1 for p in self.photo_files[category] if not self.photo_captions[category].get(p))

    def _render_list(self, category):
        """依目前的照片與說明重畫某個分類的表格（記號、淡橘底），並更新各處的標記。保留選取與捲動位置。"""
        table = self.listboxes[category]
        selection = table.selected_indexes()
        top = table.yview()[0]
        rows = []
        for path in self.photo_files[category]:
            caption = self.photo_captions[category].get(path, '')
            rows.append((self._photo_label(category, path), caption.replace('\n', '／') or "（未填說明）", not caption))
        table.set_rows(rows)
        table.restyle(self.palette)
        table.set_selection(selection)
        table.yview_moveto(top)
        self._update_marks()

    def _category_needs_attention(self, category):
        return not self.photo_files[category] or self.missing_caption_count(category) > 0

    def _align_photo_notebook(self):
        """讓左邊的表格區（小分頁框）的右邊界，切齊最後一個小分頁的右側。"""
        sub = getattr(self, 'photo_notebook', None)
        if sub is None or not sub.winfo_ismapped():
            return
        self.root.update_idletasks()
        geometry = tab_geometry(sub, len(sub.tabs()) - 1)
        if not geometry:
            return
        target = max(geometry[1] + 1, self.PHOTO_PANEL_MIN_WIDTH)
        for _ in range(3):  # 框的需求寬度含邊框內距，逐步逼近目標
            actual = sub.winfo_reqwidth()
            if abs(actual - target) <= 1:
                break
            sub.configure(width=max(300, int(float(sub.cget('width') or 0)) + target - actual))
            self.root.update_idletasks()

    def _refit_scroll_tabs(self):
        """內容大小改變（例如表格列數、標題換行）後，重新量測每個分頁，必要時顯示/隱藏捲動軸。"""
        self.root.update_idletasks()  # 先讓 Tk 算出各元件最新的需求大小，再量測
        self._align_photo_notebook()
        for refit in self._tab_refits.values():
            refit()

    def _update_marks(self):
        """分類標題帶張數、小分頁與「服勤照片」分頁標橘色小圓點或勾、跳到下一張的按鈕帶剩餘數量。"""
        for category, label in self.category_labels.items():
            total = len(self.photo_files[category])
            missing = self.missing_caption_count(category)
            if not total:
                label.config(text=f"{category}（尚未加入照片）")
            elif missing:
                label.config(text=f"{category}（{total} 張，{missing} 張未填說明）")
            else:
                label.config(text=f"{category}（{total} 張，全部已填 {MARK_DONE}）")
            button = self.jump_buttons[category]
            if missing:
                button.config(text=f"跳到下一張未填說明（{missing}）(N)", state=tk.NORMAL)
            else:
                button.config(text=f"全部都已填寫 {MARK_DONE}" if total else "尚無照片", state=tk.DISABLED)
            state = 'missing' if self._category_needs_attention(category) else 'done'
            self._photo_tab_states[category] = state
            self.photo_notebook.tab(self.photo_pages[category],
                                    **self._tab_mark_options(self.PHOTO_SHORT_NAMES[category], state))
        self._refresh_tab_marks()
        self._refit_scroll_tabs()

    def _tabs_with_blanks(self):
        """哪些分頁還有沒填的欄位（含沒有加入照片的分類、沒填說明的照片）。"""
        blank = set()
        if any(not getattr(self, name).get().strip() for name in self.ENTRY_FIELDS):
            blank.add(TAB_BASIC)
        for key, widget in self.text_fields.items():
            if not widget.get('1.0', tk.END).strip():
                blank.add(self.FIELD_TAB[key])
        if any(self._category_needs_attention(c) for c in self.PHOTO_CATEGORIES):
            blank.add(self.PHOTOS_TAB)
        return blank

    def _build_mark_images(self):
        """依目前主題準備分頁上的標記圖；高對比主題沒有指定顏色，就不用圖（改用跟著文字顏色走的 ● ✓ 符號）。"""
        palette = self.palette
        self._mark_pil, self._mark_images, self._mark_photo_cache = {}, {}, {}
        if not palette.get('mark_missing'):
            return
        pixels = round(self.root.winfo_fpixels('1i') / 96 * TAB_MARK_PX)
        for state, key in (('missing', 'mark_missing'), ('done', 'mark_done')):
            self._mark_pil[state] = make_mark_image(state, palette[key], pixels)
            self._mark_images[state] = ImageTk.PhotoImage(self._mark_pil[state], master=self.root)

    def _tab_mark_options(self, title, state, leading=None):
        """分頁（含照片的小分頁）要設定的文字與圖片：state 是 'missing'（還有沒填）或 'done'（填完了）。
        有彩色標記圖的主題：文字右邊放橘色小圓點或勾；標籤前面本來就有圖示（leading，PIL 圖）時，
        因為分頁只能放一張圖，就把圖示與標記併成一張放在文字左邊。高對比主題改用 ● ✓ 文字符號。"""
        if self._mark_images:
            if leading is None:
                return {'text': title, 'image': self._mark_images[state], 'compound': tk.RIGHT}
            key = (id(leading), state)
            if key not in self._mark_photo_cache:
                mark, gap = self._mark_pil[state], max(2, round(leading.width * 0.15))
                combined = Image.new('RGBA', (leading.width + gap + mark.width, max(leading.height, mark.height)), (0, 0, 0, 0))
                combined.alpha_composite(leading.convert('RGBA'), (0, (combined.height - leading.height) // 2))
                combined.alpha_composite(mark, (leading.width + gap, (combined.height - mark.height) // 2))
                self._mark_photo_cache[key] = ImageTk.PhotoImage(combined, master=self.root)
            return {'text': title, 'image': self._mark_photo_cache[key], 'compound': tk.LEFT}
        symbol = MARK_DONE if state == 'done' else MARK_MISSING
        options = {'text': f"{title} {symbol}", 'image': '', 'compound': tk.LEFT}
        if leading is not None:
            key = (id(leading), None)
            if key not in self._mark_photo_cache:
                self._mark_photo_cache[key] = ImageTk.PhotoImage(leading, master=self.root)
            options['image'] = self._mark_photo_cache[key]
        return options

    def tab_mark_state(self, title):
        """分頁目前的標記：'missing'（還有欄位沒填）或 'done'（填完了）。"""
        return self._tab_states.get(title)

    def photo_tab_mark_state(self, category):
        return self._photo_tab_states.get(category)

    def _refresh_tab_marks(self):
        """有沒填的欄位的分頁標橘色小圓點，填完的分頁打勾（顏色依主題；高對比用 ● ✓ 符號）。"""
        if not hasattr(self, 'notebook'):
            return
        blank = self._tabs_with_blanks()
        for title, frame in self._tab_frames.items():
            state = 'missing' if title in blank else 'done'
            self._tab_states[title] = state
            self.notebook.tab(frame, **self._tab_mark_options(title, state, self._tab_leading.get(title)))

    def _watch(self, widget):
        """欄位內容一改變就更新分頁上的 ●。"""
        if hasattr(widget, 'on_change'):
            widget.on_change(self._refresh_tab_marks)
            return
        sequences = ['<KeyRelease>', '<FocusOut>', '<<Paste>>', '<<Cut>>']
        if isinstance(widget, ttk.Combobox):
            sequences.append('<<ComboboxSelected>>')
        for sequence in sequences:
            widget.bind(sequence, lambda e: self._refresh_tab_marks(), add='+')

    def _enable_file_drop(self):
        """讓視窗接受從檔案總管拖進來的檔案（只有 Windows；失敗就維持用按鈕加入）。"""
        def on_drop(paths, x, y):
            # 這個函式是在 Windows 的視窗訊息處理中被呼叫：不能在這裡碰 tkinter（會讓程式直接當掉），
            # 只把工作放進佇列，交給主迴圈每 100 毫秒檢查一次的 _drain_ui_queue 去處理。
            self._post(lambda: self.handle_dropped_files(paths, x, y))
        self._file_drop = enable_file_drop(self.root, on_drop)

    # ---- 預覽、說明輸入
    def _current_photo_category(self):
        return self.PHOTO_CATEGORIES[self.photo_notebook.index(self.photo_notebook.select())]

    def _on_photo_subtab_changed(self):
        category = self._current_photo_category()
        table = self.listboxes[category]
        if table.selected_indexes():
            self._on_photo_select(category, table)
        else:
            self._commit_caption()
            self._reset_caption_panel()

    def _reset_caption_panel(self):
        self._caption_target = None
        for var, entry in zip(self.caption_vars, self.caption_entries):
            var.set('')
            entry.config(state='disabled')
        self.rotate_left_btn.config(state='disabled')
        self.rotate_right_btn.config(state='disabled')
        self.crop_btn.config(state='disabled')
        self.photo_preview.clear()

    def _on_photo_select(self, category, table):
        self._commit_caption()
        selected = table.selected_indexes()
        if not selected:
            return
        path = self.photo_files[category][selected[0]]
        self.photo_preview.show(category, path, self.photo_rotations[category].get(path, 0),
                                self.photo_crops[category].get(path))
        self.crop_btn.config(state='normal')
        self.rotate_left_btn.config(state='normal')
        self.rotate_right_btn.config(state='normal')
        self._caption_target = (category, path)
        parts = self.photo_captions[category].get(path, '').split('\n')
        for i, (var, entry) in enumerate(zip(self.caption_vars, self.caption_entries)):
            entry.config(state='normal')
            var.set(parts[i] if i < len(parts) else '')

    def rotate_current_photo(self, delta):
        """把預覽中的這張照片轉 delta 度（正的順時針、負的逆時針）；只記錄角度，不改原檔，報告也會照這個角度放。"""
        target = self.photo_preview.current
        if not target:
            return
        category, path = target
        angle = normalize_rotation(self.photo_rotations[category].get(path, 0) + delta)
        if angle:
            self.photo_rotations[category][path] = angle
        else:
            self.photo_rotations[category].pop(path, None)
        self.photo_preview.show(category, path, angle, self.photo_crops[category].get(path))
        self._render_list(category)  # 表格上的 (橫)/(直) 跟著變
        self.status_label.config(text=f"已旋轉照片（目前 {angle}°）")

    def crop_current_photo(self):
        """開啟裁切對話框，裁切預覽中的這張照片；只記錄範圍，不改原檔，報告也會照這個範圍放。"""
        target = self.photo_preview.current
        if not target:
            return
        category, path = target
        rotation = self.photo_rotations[category].get(path, 0)
        try:
            dialog = CropDialog(self.root, path, rotation, self.photo_crops[category].get(path),
                                self.palette, self.font_family)
        except Exception as e:
            messagebox.showerror("無法裁切", f"這張照片無法開啟：{e}")
            return
        result = dialog.run()
        if result is False:  # 取消
            return
        if result:
            self.photo_crops[category][path] = result
            self.status_label.config(text="已裁切照片（原檔不會被改動；再按一次「裁切」可以調整或還原）")
        else:
            self.photo_crops[category].pop(path, None)
            self.status_label.config(text="已還原成整張照片")
        self.photo_preview.show(category, path, rotation, result or None)
        self._render_list(category)

    def _commit_caption(self):
        """把說明輸入框目前的文字存到對應的照片（沒有變動就什麼都不做）。"""
        if not self._caption_target:
            return
        category, path = self._caption_target
        if path not in self.photo_files[category]:
            self._caption_target = None
            return
        parts = [var.get().strip() for var in self.caption_vars]
        text = '\n'.join(parts) if any(parts) else ''
        if text != self.photo_captions[category].get(path, ''):
            if text:
                self.photo_captions[category][path] = text
            else:
                self.photo_captions[category].pop(path, None)
            self._render_list(category)

    def _caption_return(self, event=None, index=None):
        """說明輸入框按 Enter：儲存，並跳到同一分類的下一張（有多個欄位時，先跳到下一個欄位）。"""
        if index is not None and index + 1 < len(self.caption_entries):
            self.caption_entries[index + 1].focus_set()
            self.caption_entries[index + 1].select_range(0, tk.END)
            return 'break'
        self._commit_caption()
        if self._caption_target:
            category, path = self._caption_target
            index = self.photo_files[category].index(path)
            if index + 1 < len(self.photo_files[category]):
                self._select_photo(category, index + 1)
        return 'break'

    def _select_photo(self, category, index, focus_caption=True):
        table = self.listboxes[category]
        table.set_selection([index])
        table.show_index(index)
        self._on_photo_select(category, table)
        if focus_caption:
            self.caption_entry.focus_set()
            self.caption_entry.select_range(0, tk.END)

    def _focus_caption(self, category, table):
        """雙擊檔名：直接到預覽下方的說明輸入框輸入。"""
        selected = table.selected_indexes()
        if selected:
            self._select_photo(category, selected[0])

    def _jump_next_missing(self, category):
        """選到這個分類下一張還沒填說明的照片（從目前選取的下一張開始找，找不到就從頭）。"""
        files = self.photo_files[category]
        table = self.listboxes[category]
        selected = table.selected_indexes()
        start = selected[0] + 1 if selected else 0
        for i in list(range(start, len(files))) + list(range(0, start)):
            if not self.photo_captions[category].get(files[i]):
                self._select_photo(category, i)
                return True
        self.status_label.config(text="這個分類的照片都已填寫說明")
        return False

    def _on_n_key(self, event, category):
        """在照片表格中按 N（不含 Ctrl）：跳到這個分類下一張還沒填說明的照片。在說明輸入框裡打 n 不受影響。"""
        if event.state & 0x4:  # Ctrl 有按住：不處理
            return None
        self._jump_next_missing(category)
        return 'break'

    def _on_delete_key(self, category, table):
        """在照片表格中按 Delete：移除所選照片，並選取原位置的下一張（方便連續刪除）。"""
        selected = table.selected_indexes()
        if not selected:
            return 'break'
        self.remove_photos(category, table)
        remaining = table.count()
        if remaining:
            table.set_selection([min(selected[0], remaining - 1)])
            self._on_photo_select(category, table)
        return 'break'

    def _refresh_previews(self):
        """照片被移除/清除後，若預覽的照片已不在清單中就清掉預覽與說明輸入框。"""
        current = self.photo_preview.current
        if current and current[1] not in self.photo_files[current[0]]:
            self._reset_caption_panel()

    # ---- 預覽與拖曳排序


    def _move_photo(self, category, table, src, dst):
        move_item(self.photo_files[category], src, dst)
        self._render_list(category)
        table.set_selection([dst])

    def _drag_start(self, category, table, event):
        """按下滑鼠：記錄要拖曳的列（按在表格空白處不算）。不攔截事件，讓一般的選取照常運作。"""
        self._drag = None
        if table.count() == 0:
            return None
        iid = table.identify_row(event.y)
        if iid:
            self._drag = [category, int(iid)]
        return None

    def _drag_motion(self, category, table, event):
        """拖曳照片：在原本的表格內就是調整順序；拖出表格後，滑鼠移到別的小分頁會自動切過去，
        移到那個分頁的表格上會顯示橫線，表示放開滑鼠時照片會插在哪裡。"""
        if not self._drag or self._drag[0] != category:
            return None
        x, y = event.x_root, event.y_root
        sub = self.photo_notebook
        # 滑鼠在小分頁的標籤列上：切到那個分頁
        try:
            hit = sub.index(f'@{x - sub.winfo_rootx()},{y - sub.winfo_rooty()}')
        except tk.TclError:
            hit = None
        if hit is not None:
            if self.PHOTO_CATEGORIES[hit] != self._current_photo_category():
                sub.select(self.photo_pages[self.PHOTO_CATEGORIES[hit]])
                self.root.update_idletasks()
            self._hide_drop_marker()
            return 'break'
        shown = self._current_photo_category()
        shown_table = self.listboxes[shown]
        if shown == category:
            self._hide_drop_marker()
            target = max(0, min(table.row_at(event.y), table.count() - 1))
            if target != self._drag[1]:
                self._move_photo(category, table, self._drag[1], target)
                self._drag[1] = target
                table.show_index(target)
        elif self._pointer_in_table(shown_table, x, y):
            self._show_drop_marker(shown_table, self._drop_insert_index(shown, x, y))
        else:
            self._hide_drop_marker()
        return 'break'  # 拖曳時不要讓表格把它當成「擴大選取」

    @staticmethod
    def _pointer_in_table(table, x, y):
        if not table.winfo_ismapped():
            return False
        return (table.winfo_rootx() <= x < table.winfo_rootx() + table.winfo_width()
                and table.winfo_rooty() <= y < table.winfo_rooty() + table.winfo_height())

    def _show_drop_marker(self, table, index):
        """在表格上畫一條橫線，標示照片放開後會插在第 index 張的位置（None＝接在最後面）。"""
        count = table.count()
        position = count if index is None else max(0, min(index, count))
        if count == 0:
            y = 2
        elif position < count:
            box = table.bbox(str(position))
            y = box[1] if box else None
        else:
            box = table.bbox(str(count - 1))
            y = box[1] + box[3] if box else None
        if y is None:
            self._hide_drop_marker()
            return
        if self._drag_marker is None:
            self._drag_marker = tk.Frame(self.root, background=self.palette['primary'], height=3)
        self._drag_marker.place(in_=table, x=0, y=max(0, y - 1), relwidth=1, height=3)
        self._drag_marker.lift()

    def _hide_drop_marker(self):
        if self._drag_marker is not None:
            self._drag_marker.place_forget()

    def _drag_end(self, category=None, table=None, event=None):
        """放開滑鼠。如果照片被拖到別的小分頁，就在放開的位置插入（放在標籤列上＝接在最後面）。"""
        drag, self._drag = self._drag, None
        self._hide_drop_marker()
        if not drag or event is None or category is None:
            return None
        shown = self._current_photo_category()
        if shown == category:
            return None
        x, y = event.x_root, event.y_root
        sub = self.photo_notebook
        over_tab = False
        try:
            sub.index(f'@{x - sub.winfo_rootx()},{y - sub.winfo_rooty()}')
            over_tab = True
        except tk.TclError:
            pass
        shown_table = self.listboxes[shown]
        if over_tab:
            index = None
        elif self._pointer_in_table(shown_table, x, y):
            index = self._drop_insert_index(shown, x, y)
        else:  # 放在別的地方：取消，回到原本的分頁
            sub.select(self.photo_pages[category])
            return None
        if drag[1] < len(self.photo_files[category]):
            self.transfer_photo(category, self.photo_files[category][drag[1]], shown, index)
        return None

    def transfer_photo(self, src, path, dst, index=None):
        """把照片（連同說明、旋轉、裁切）從 src 分類移到 dst 分類的 index 位置（None＝最後面）。回傳是否有移動。"""
        if src == dst or path not in self.photo_files[src]:
            return False
        self._commit_caption()
        if path in self.photo_files[dst]:
            self.status_label.config(text=f"「{self.PHOTO_SHORT_NAMES[dst]}」已經有這張照片了，沒有移動")
            self.photo_notebook.select(self.photo_pages[src])
            return False
        self.photo_files[src].remove(path)
        for store in (self.photo_captions, self.photo_rotations, self.photo_crops):
            if path in store[src]:
                store[dst][path] = store[src].pop(path)
        files = self.photo_files[dst]
        position = len(files) if index is None else max(0, min(index, len(files)))
        files.insert(position, path)
        self._render_list(src)
        self._render_list(dst)
        table = self.listboxes[dst]
        self.photo_notebook.select(self.photo_pages[dst])
        table.set_selection([position])
        table.show_index(position)
        self._on_photo_select(dst, table)
        self.status_label.config(text=f"已把照片移到「{self.PHOTO_SHORT_NAMES[dst]}」（第 {position + 1} 張）")
        logging.info(f"照片 {os.path.basename(path)} 從 {src} 移到 {dst}（第 {position + 1} 張）")
        return True

    def select_photos(self, category, table):
        filepaths = filedialog.askopenfilenames(
            title=f"加入照片 - {category}",
            filetypes=[
                ("圖片檔案", "*.jpg *.jpeg *.png *.gif *.bmp"),
                ("所有檔案", "*.*")
            ]
        )
        if not filepaths:
            return
        self._add_photo_files(category, filepaths)

    def _add_photo_files(self, category, filepaths, index=None):
        """把照片加到某一類（已經加過的略過），回傳實際新增的張數。index 有給就安插在那個位置，沒給就接在最後面。"""
        new = []
        for filepath in filepaths:
            if filepath not in self.photo_files[category] and filepath not in new:
                new.append(filepath)
        files = self.photo_files[category]
        position = len(files) if index is None else max(0, min(index, len(files)))
        files[position:position] = new
        self._render_list(category)
        where = "" if index is None else f"（從第 {position + 1} 張開始）"
        self.status_label.config(text=f"已新增 {len(new)} 張照片到 {category}{where}")
        logging.info(f"新增 {len(new)} 張照片到 {category}{where}")
        self._last_added = (category, position, len(new))
        return len(new)

    def _drop_insert_index(self, category, screen_x, screen_y):
        """滑鼠放開的位置在表格內時，回傳要安插的位置：放在某列上半部＝插在那列前面，下半部＝插在後面；
        放在表頭＝最前面；放在表格下方空白處或表格外＝None（接在最後面）。"""
        table = self.listboxes[category]
        if screen_x is None or not table.winfo_ismapped():
            return None
        x, y = screen_x - table.winfo_rootx(), screen_y - table.winfo_rooty()
        if not (0 <= x < table.winfo_width() and 0 <= y < table.winfo_height()):
            return None
        if table.identify_region(x, y) == 'heading':
            return 0
        iid = table.identify_row(y)
        if not iid:
            return None
        top, height = table.bbox(iid)[1], table.bbox(iid)[3]
        return int(iid) + (1 if y > top + height / 2 else 0)

    def handle_dropped_files(self, paths, screen_x=None, screen_y=None):
        """從檔案總管拖進視窗的檔案／資料夾：圖片加到「服勤照片」；放在哪個小分頁上就加到哪一類，否則加到目前的那一類。"""
        images, ignored = collect_dropped_images(paths)
        if not images:
            self.status_label.config(text="拖進來的檔案裡沒有圖片（支援 jpg、jpeg、png、gif、bmp）")
            return 0
        category = self._current_photo_category()
        over_tab = False
        if screen_x is not None:
            nb = self.photo_notebook
            if nb.winfo_ismapped():
                try:
                    hit = nb.index(f'@{screen_x - nb.winfo_rootx()},{screen_y - nb.winfo_rooty()}')
                    category = self.PHOTO_CATEGORIES[hit]
                    over_tab = True
                except tk.TclError:
                    pass
        self.notebook.select(self._tab_by_title(self.PHOTOS_TAB))
        self.photo_notebook.select(self.photo_pages[category])
        self.root.update_idletasks()
        index = self._drop_insert_index(category, screen_x, screen_y) if not over_tab else None
        added = self._add_photo_files(category, images, index)
        if added:  # 選取剛加入的照片，讓使用者看到它們插在哪裡
            _, first, count = self._last_added
            table = self.listboxes[category]
            table.set_selection(range(first, first + count))
            table.show_index(first)
        notes = []
        if len(images) - added:
            notes.append(f"{len(images) - added} 張已加入過")
        if ignored:
            notes.append(f"略過 {ignored} 個非圖片檔")
        if notes:
            self.status_label.config(text=f"已新增 {added} 張照片到 {category}（{'、'.join(notes)}）")
        return added

    def remove_photos(self, category, table):
        selected = table.selected_indexes()
        if not selected:
            return
        for idx in reversed(selected):
            filepath = self.photo_files[category].pop(idx)
            self.photo_captions[category].pop(filepath, None)
            self.photo_rotations[category].pop(filepath, None)
            self.photo_crops[category].pop(filepath, None)
        self._render_list(category)
        self._refresh_previews()
        self.status_label.config(text=f"已移除 {len(selected)} 張照片")

    def clear_photos(self, category, table):
        self.photo_files[category].clear()
        self.photo_captions[category].clear()
        self.photo_rotations[category].clear()
        self.photo_crops[category].clear()
        self._render_list(category)
        self._refresh_previews()
        self.status_label.config(text=f"已清除 {category} 的所有照片")

    def _clear_widgets(self):
        for name in self.ENTRY_FIELDS:
            widget_set(getattr(self, name), '')
        for text_widget in self.text_fields.values():
            text_widget.delete('1.0', tk.END)
        for category in self.listboxes:
            self.photo_files[category].clear()
            self.photo_captions[category].clear()
            self.photo_rotations[category].clear()
            self.photo_crops[category].clear()
            self._render_list(category)
        self._reset_caption_panel()
        self._refresh_tab_marks()

    def clear_all(self):
        if self.is_dirty():
            message = ("⚠ 目前有尚未儲存的內容！\n\n"
                       "清除會移除所有欄位、照片與說明，無法復原。\n建議先按「儲存草稿」。\n\n確定要清除嗎？")
        else:
            message = ("清除會移除所有欄位、照片與說明（填表日期會重設為今天），無法復原。\n\n確定要清除嗎？")
        # 預設選「否」，不小心按到 Enter 也不會清掉資料
        if not messagebox.askyesno("清除全部內容", message, icon='warning', default='no'):
            return
        self._clear_widgets()
        self._fill_report_date()
        self.status_label.config(text="已清除所有資料")

    # ---- 草稿存檔
    def build_draft(self):
        """把目前畫面上的內容（原始輸入，不含 bullet 處理）整理成可存成 JSON 的 dict。"""
        self._commit_caption()  # 說明輸入框裡還沒按 Enter 的文字也要算進去
        return {
            'version': DRAFT_VERSION,
            'report': self.REPORT_ID,
            'saved_at': datetime.now().isoformat(timespec='seconds'),
            'fields': {name: getattr(self, name).get() for name in self.ENTRY_FIELDS},
            'texts': {key: w.get('1.0', tk.END).rstrip('\n') for key, w in self.text_fields.items()},
            'photos': {c: list(p) for c, p in self.photo_files.items()},
            'captions': {c: dict(v) for c, v in self.photo_captions.items()},
            'rotations': {c: dict(v) for c, v in self.photo_rotations.items()},
            'crops': {c: {p: list(box) for p, box in v.items()} for c, v in self.photo_crops.items()},
        }

    def check_draft(self, draft):
        """草稿格式、版本、種類不對就丟出 ValueError（舊草稿沒有種類欄位，視為保育巡查回報單）。"""
        if not isinstance(draft, dict) or draft.get('version') != DRAFT_VERSION:
            raise ValueError("不是有效的草稿檔，或草稿版本不相容")
        report = draft.get('report', 'patrol')
        if report != self.REPORT_ID:
            raise ValueError(f"這不是「{self.REPORT_NAME}」的草稿（草稿種類：{REPORT_NAMES.get(report, report)}）")
        self._read_draft(draft)     # 內容格式也先檢查；有問題在動到畫面之前就擋下來

    @staticmethod
    def _read_draft(draft):
        """把草稿整理成固定的資料結構並檢查格式（不會動到畫面）；格式不對丟 ValueError。"""
        def section(key, nested=False):
            value = draft.get(key, {})
            if not isinstance(value, dict):
                raise ValueError(f"草稿的「{key}」格式不正確")
            if nested:
                return {name: (item if isinstance(item, dict) else {}) for name, item in value.items()}
            return value

        photos = section('photos')
        if not all(isinstance(paths, list) for paths in photos.values()):
            raise ValueError("草稿的「photos」格式不正確")
        return {'fields': section('fields'), 'texts': section('texts'), 'photos': photos,
                'captions': section('captions', True), 'rotations': section('rotations', True),
                'crops': section('crops', True)}

    def apply_draft(self, draft):
        """把草稿內容還原到畫面，回傳警告訊息清單（例如找不到的照片）。
        草稿可能來自別人：格式先全部檢查過才動畫面（壞檔案不會清掉目前填的內容）；
        照片只接受本機的完整路徑，網路路徑（UNC）一律不載入。"""
        self.check_draft(draft)
        data = self._read_draft(draft)
        warnings = []
        self._clear_widgets()

        for name in self.ENTRY_FIELDS:
            widget_set(getattr(self, name), str(data['fields'].get(name, '')))
        self._fill_report_date()  # 草稿裡有日期就沿用（第一次填表的日期）；沒有才補上今天
        for key, widget in self.text_fields.items():
            widget.insert('1.0', str(data['texts'].get(key, '')))

        for saved_category, paths in data['photos'].items():
            category = self.LEGACY_PHOTO_CATEGORIES.get(saved_category, saved_category)
            if category not in self.photo_files:
                continue
            captions = data['captions'].get(saved_category, {})
            rotations = data['rotations'].get(saved_category, {})
            crops = data['crops'].get(saved_category, {})
            for path in paths:
                if is_unsafe_draft_path(path):
                    warnings.append(f"為了安全，已略過草稿裡的網路路徑或不正確的路徑，請重新加入照片：{str(path)[:80]}")
                    continue
                try:
                    exists = os.path.exists(path)
                except (OSError, ValueError):
                    exists = False
                if not exists:
                    warnings.append(f"找不到照片，已略過：{path}")
                    continue
                self.photo_files[category].append(path)
                if captions.get(path):
                    self.photo_captions[category][path] = str(captions[path])
                try:
                    angle = normalize_rotation(rotations.get(path, 0))
                except (TypeError, ValueError):
                    angle = 0
                if angle:
                    self.photo_rotations[category][path] = angle
                crop = normalize_crop(crops.get(path))
                if crop:
                    self.photo_crops[category][path] = crop
            self._render_list(category)
        self._refresh_tab_marks()
        return warnings

    def save_draft(self):
        path = filedialog.asksaveasfilename(
            title="儲存草稿",
            defaultextension=".json",
            initialdir=self._last_dir,
            initialfile=self.draft_name({n: getattr(self, n).get().strip() for n in self.ENTRY_FIELDS},
                                        datetime.now()) + ".json",
            filetypes=[("草稿檔", "*.json")]
        )
        if not path:
            return False
        try:
            with open(path, 'w', encoding='utf-8') as f:
                json.dump(self.build_draft(), f, ensure_ascii=False, indent=2)
        except OSError as e:
            messagebox.showerror("錯誤", f"草稿儲存失敗：{e}")
            return False
        self._saved_signature = self._signature()
        self._remove_autosave()
        logging.info(f"儲存草稿: {path}")
        self.status_label.config(text=f"已儲存草稿: {os.path.basename(path)}")
        return True

    def load_draft(self):
        path = filedialog.askopenfilename(title="載入草稿", filetypes=[("草稿檔", "*.json")])
        if not path:
            return
        try:
            with open(path, encoding='utf-8') as f:
                draft = json.load(f)
            self.check_draft(draft)
        except (OSError, ValueError) as e:  # JSONDecodeError 是 ValueError 的子類別
            messagebox.showerror("錯誤", f"無法載入草稿：{e}")
            return
        if not messagebox.askyesno("確認", "載入草稿會覆蓋目前畫面上的內容，確定嗎？"):
            return
        warnings = self.apply_draft(draft)
        self._saved_signature = self._signature()
        logging.info(f"載入草稿: {path}")
        self.status_label.config(text=f"已載入草稿: {os.path.basename(path)}")
        if warnings:
            messagebox.showinfo("草稿已載入", "⚠ 注意：\n" + "\n".join(f"- {w}" for w in warnings))

    # ---- 未存內容偵測、自動存檔、關閉提示
    def _fill_report_date(self):
        """「填表日期」自動帶入第一次填表的日期（今天，民國格式），空白的欄位帶入預設值（DEFAULT_FIELDS）。
        已經有內容（例如載入草稿）就不動。"""
        for name, value in self.DEFAULT_FIELDS.items():
            if not getattr(self, name).get().strip():
                widget_set(getattr(self, name), value)
        if not any(getattr(self, name).get().strip() for name in self.REPORT_DATE_FIELDS):
            for name, value in zip(self.REPORT_DATE_FIELDS, roc_date_parts() * 2):   # 塔塔加有起、迄兩組
                widget_set(getattr(self, name), value)
        self._refresh_tab_marks()

    def _signature(self, with_report_date=True):
        """目前內容的指紋（不含存檔時間），用來判斷內容是否改變。

        with_report_date=False 時不含自動帶入的「填表日期」，用來判斷畫面是不是空白。
        """
        draft = self.build_draft()
        draft.pop('saved_at')
        if not with_report_date:
            for name in self.REPORT_DATE_FIELDS:
                draft['fields'].pop(name, None)
            for name, value in self.DEFAULT_FIELDS.items():   # 還是預設值的欄位不算「已經填寫」
                if draft['fields'].get(name) == value:
                    draft['fields'].pop(name, None)
        return json.dumps(draft, ensure_ascii=False, sort_keys=True)

    def is_dirty(self):
        return self._signature() != self._saved_signature

    def autosave_now(self):
        """有未存且非空白的內容時，寫入自動存檔。回傳是否有寫入。"""
        signature = self._signature()
        if (signature == self._saved_signature or self._signature(with_report_date=False) == self._blank_signature
                or signature == self._last_autosave_signature):
            return False
        tmp_path = self.autosave_path + '.tmp'
        try:
            ensure_parent_dir(tmp_path)
            with open(tmp_path, 'w', encoding='utf-8') as f:
                json.dump(self.build_draft(), f, ensure_ascii=False, indent=2)
            os.replace(tmp_path, self.autosave_path)  # 原子替換，避免寫到一半當機留下壞檔
        except OSError as e:
            logging.error(f"自動存檔失敗: {e}")
            return False
        self._last_autosave_signature = signature
        self.status_label.config(text=f"已自動存檔 {datetime.now().strftime('%H:%M:%S')}")
        return True

    def _autosave_tick(self):
        try:
            self.autosave_now()
        finally:
            self.root.after(self.autosave_interval_ms, self._autosave_tick)

    def _remove_autosave(self):
        self._last_autosave_signature = None
        try:
            os.remove(self.autosave_path)
        except FileNotFoundError:
            pass
        except OSError as e:
            logging.error(f"無法刪除自動存檔: {e}")

    def offer_restore(self):
        """啟動時若有上次異常結束留下的自動存檔，詢問是否還原。"""
        if not os.path.exists(self.autosave_path):
            return
        try:
            with open(self.autosave_path, encoding='utf-8') as f:
                draft = json.load(f)
            self.check_draft(draft)
            saved_at = str(draft.get('saved_at', '未知時間')).replace('T', ' ')
        except (OSError, ValueError) as e:
            logging.error(f"自動存檔無法讀取，已刪除: {e}")
            self._remove_autosave()
            return
        if messagebox.askyesno("還原上次的內容", f"發現上次未儲存的自動存檔（{saved_at}），要還原嗎？\n\n選「否」會刪除這份自動存檔。"):
            warnings = self.apply_draft(draft)
            self.status_label.config(text=f"已還原自動存檔（{saved_at}）")
            logging.info(f"還原自動存檔: {saved_at}")
            if warnings:
                messagebox.showinfo("自動存檔已還原", "⚠ 注意：\n" + "\n".join(f"- {w}" for w in warnings))
        else:
            self._remove_autosave()

    def on_close(self):
        if self.is_dirty():
            answer = messagebox.askyesnocancel(
                "尚未儲存", "有尚未儲存的內容，要先儲存草稿再離開嗎？\n\n"
                           "是：儲存草稿後離開\n否：不儲存直接離開（下次開啟時可從自動存檔還原）\n取消：回到程式")
            if answer is None:
                return
            if answer is False:
                # 不存草稿離開：保留自動存檔（先補存最新內容；畫面已是空白就不留舊內容）
                if self._signature(with_report_date=False) == self._blank_signature:
                    self._remove_autosave()
                else:
                    self.autosave_now()
                self.root.destroy()
                return
            if not self.save_draft():
                return  # 取消存檔或存檔失敗，留在程式裡
        self._remove_autosave()
        self.root.destroy()

    def collect_data(self):
        """在主執行緒讀取所有欄位。驗證失敗時回傳 (None, 錯誤訊息)。"""
        self._commit_caption()
        data = {
            'year': self.year.get().strip(),
            'month': self.month.get().strip(),
            'day': self.day.get().strip(),
            'personnel': self.personnel.get().strip(),
            'start_year': self.start_year.get().strip(),
            'start_month': self.start_month.get().strip(),
            'start_day': self.start_day.get().strip(),
            'end_year': self.end_year.get().strip(),
            'end_month': self.end_month.get().strip(),
            'end_day': self.end_day.get().strip(),
            'location': self.location.get().strip(),
        }

        dates = {}
        for label, prefix in [("填表日期", ''), ("協勤日期（起）", 'start_'), ("協勤日期（迄）", 'end_')]:
            try:
                dates[prefix] = datetime(int(data[prefix + 'year']), int(data[prefix + 'month']),
                                         int(data[prefix + 'day']))
            except ValueError:
                return None, f"「{label}」不是有效的日期，請檢查"
        if dates['start_'] > dates['end_']:
            return None, "協勤日期的起日不可晚於迄日"

        for key, widget in self.text_fields.items():
            data[key] = widget.get('1.0', tk.END).strip()
        return data, None

    def find_missing_captions(self):
        """還沒填說明的照片數量，依 Word 的章節順序：{分類: 張數}（沒有的不列出）。"""
        return {c: self.missing_caption_count(c) for c in self.PHOTO_CATEGORIES if self.missing_caption_count(c)}

    def _show_first_problem(self, blanks, missing_captions):
        """選「否」之後：回到第一個有問題的分頁；若在服勤照片，直接選到第一個有問題的分類（和第一張沒填說明的照片）。"""
        order = self.TAB_ORDER
        candidates = list(blanks) + ([self.PHOTOS_TAB] if missing_captions else [])
        target = min(candidates, key=order.index)
        self.notebook.select(self._tab_by_title(target))
        if target != self.PHOTOS_TAB:
            return
        for category in self.PHOTO_CATEGORIES:
            if self._category_needs_attention(category):
                self.photo_notebook.select(self.photo_pages[category])
                files = self.photo_files[category]
                for i, path in enumerate(files):
                    if not self.photo_captions[category].get(path):
                        self._select_photo(category, i, focus_caption=False)
                        break
                return

    def find_blank_fields(self, data):
        """檢查各分頁有哪些欄位還是空白，回傳 {分頁名稱: [欄位名稱, ...]}（依分頁順序，沒有空白的分頁不列出）。"""
        blanks = {}

        def add(tab, label):
            blanks.setdefault(tab, []).append(label)

        if not data['personnel']:
            add(TAB_BASIC, "協勤人員姓名")
        if not data['location']:
            add(TAB_BASIC, "協勤地點")
        for tab in (TAB_ROAD, TAB_FACILITY, TAB_NATURE, TAB_FEEDBACK):
            for key, name in self.FIELD_NAMES.items():
                if self.FIELD_TAB.get(key) == tab and not data.get(key):
                    add(tab, name)
        for category in self.PHOTO_CATEGORIES:
            if not self.photo_files[category]:
                add(TAB_PHOTOS, f"{category}（尚未加入照片）")
        return {tab: blanks[tab] for tab in self.TAB_ORDER if tab in blanks}

    @staticmethod
    def blank_fields_message(blanks, missing_captions=None):
        lines = []
        if blanks:
            lines += ["以下欄位尚未填寫：", ""]
            for tab, labels in blanks.items():
                lines.append(f"【{tab}】")
                lines.extend(f"    • {label}" for label in labels)
        if missing_captions:
            if lines:
                lines.append("")
            total = sum(missing_captions.values())
            lines.append(f"{'另外有' if blanks else '有'} {total} 張照片沒有填寫說明：")
            lines.extend(f"    • {category}：{count} 張" for category, count in missing_captions.items())
        lines += ["", "仍要產生報告嗎？"]
        return "\n".join(lines)

    def generate_report(self):
        if not os.path.exists(self.template_path):
            messagebox.showerror("錯誤", self._missing_template_message())
            return

        data, error = self.collect_data()
        if error:
            messagebox.showerror("錯誤", error)
            return

        photo_files = {c: list(p) for c, p in self.photo_files.items()}
        captions = {c: dict(v) for c, v in self.photo_captions.items()}
        rotations = {c: dict(v) for c, v in self.photo_rotations.items()}
        crops = {c: dict(v) for c, v in self.photo_crops.items()}
        missing = [p for photos in photo_files.values() for p in photos if not os.path.exists(p)]
        if missing:
            messagebox.showerror("錯誤", "以下照片檔案不存在：\n" + "\n".join(missing[:10]))
            return

        self._word = WordSession()      # Word 啟動要好幾秒：先在背景開，使用者選存檔位置時就在準備了
        blanks = self.find_blank_fields(data)
        missing_captions = self.find_missing_captions()
        if blanks or missing_captions:
            # 預設「是」：按 Enter 就繼續產生；選「否」會回到第一個有問題的分頁
            if not messagebox.askyesno("有欄位尚未填寫", self.blank_fields_message(blanks, missing_captions),
                                       icon='warning', default='yes'):
                self._release_word()
                self._show_first_problem(blanks, missing_captions)
                self.status_label.config(text="已取消產生報告，請補齊未填欄位或照片說明")
                return

        output_path = filedialog.asksaveasfilename(
            title="儲存報告（同時會產生同名的 PDF）",
            defaultextension=".docx",
            initialdir=self._last_dir,
            initialfile=self.output_name(data) + ".docx",
            filetypes=[("Word文件", "*.docx")]
        )
        if not output_path:
            self._release_word()
            return
        if os.path.exists(output_path) and os.path.samefile(output_path, self.template_path):
            self._release_word()
            messagebox.showerror("錯誤", "輸出檔案不能和模板是同一個檔案，否則會覆蓋模板。\n請換一個檔名。")
            return
        self._last_dir = os.path.dirname(output_path)

        self.generate_btn.config(state=tk.DISABLED)
        self._start_busy(BUSY_MESSAGE)
        threading.Thread(target=self._generate_report_worker,
                         args=(data, photo_files, captions, output_path, rotations, crops),
                         daemon=True).start()

    def _release_word(self):
        word, self._word = self._word, None
        if word is not None:
            word.close()

    # ---- 各回報單不同的部分（子類別覆寫）
    def output_name(self, data):
        return default_output_name(data)

    def draft_name(self, fields, now):
        return default_draft_name(fields, now)

    def make_report(self, data, photo_files, captions, output_path, rotations=None, crops=None):
        return build_report(self.template_path, data, photo_files, captions, output_path, rotations, crops,
                            self.portrait_per_row, self._word.measure if self._word else None)

    def _start_busy(self, message):
        """狀態列顯示「message 已 N 秒」並出現來回移動的進度條，游標變成等待中。"""
        self._busy_message = message
        self._busy_started = time.monotonic()
        self.busy_bar.place(relx=1.0, rely=0.5, anchor='e', x=-6)
        self.busy_bar.start(15)
        self.root.config(cursor='watch')
        self._busy_tick()

    def _busy_tick(self):
        if not getattr(self, '_busy_message', None):
            return
        seconds = int(time.monotonic() - self._busy_started)
        self.status_label.config(text=f"{self._busy_message} 已 {seconds} 秒")
        self._busy_after = self.root.after(500, self._busy_tick)

    def _stop_busy(self):
        self._busy_message = None
        after_id = getattr(self, '_busy_after', None)
        if after_id:
            self.root.after_cancel(after_id)
        self.busy_bar.stop()
        self.busy_bar.place_forget()
        self.root.config(cursor='')

    def _post(self, func):
        """背景執行緒把 GUI 更新交給主執行緒執行（tkinter 不是 thread-safe）。"""
        self._ui_queue.put(func)

    def _drain_ui_queue(self):
        try:
            while True:
                self._ui_queue.get_nowait()()
        except queue.Empty:
            pass
        self.root.after(100, self._drain_ui_queue)

    def _generate_report_worker(self, data, photo_files, captions, output_path, rotations=None, crops=None):
        try:
            warnings = self.make_report(data, photo_files, captions, output_path, rotations, crops)
            logging.info(f"✓ SUCCESS: 文檔已產生 {output_path}")

            pdf_path = os.path.splitext(output_path)[0] + '.pdf'
            try:
                export_pdf(output_path, pdf_path, self._word)
                logging.info(f"✓ SUCCESS: PDF 已產生 {pdf_path}")
            except RuntimeError as e:
                logging.error(f"PDF 轉換失敗: {e}")
                warnings.append(f"PDF 未產生：{e}")
                pdf_path = None

            # 產生後自動開啟檔案；本工具維持開啟，方便修改後再次產生
            self._post(self._stop_busy)
            self._post(lambda: open_file(output_path))
            files = f"Word: {output_path}" + (f"\nPDF: {pdf_path}" if pdf_path else "")
            if warnings:
                message = f"報告已產生！\n\n{files}\n\n⚠ 注意：\n" + "\n".join(f"- {w}" for w in warnings)
                logging.warning("警告: " + "; ".join(warnings))
                self._post(lambda: messagebox.showinfo("成功（有警告）", message))
            self._post(lambda: self.status_label.config(text=f"✓ SUCCESS: 已產生 {output_path}"))
        except Exception as e:
            error_msg = f"✗ FAIL: {e}"
            logging.error(error_msg, exc_info=True)
            self._post(self._stop_busy)
            self._post(lambda: messagebox.showerror("錯誤", error_msg))
            self._post(lambda: self.status_label.config(text=error_msg))
        finally:
            self._release_word()
            self._post(self._stop_busy)
            self._post(lambda: self.generate_btn.config(state=tk.NORMAL))


BUSY_MESSAGE = "正在產生報告與 PDF（照片多時需要十幾秒，請稍候）…"
IMAGE_EXTENSIONS = ('.jpg', '.jpeg', '.png', '.gif', '.bmp')


def natural_name_key(path):
    """依檔名排序用的鍵：不分大小寫，數字照大小比（IMG_2 排在 IMG_10 前面）。"""
    parts = re.split(r'(\d+)', os.path.basename(path).lower())
    return [(0, int(part), '') if part.isdigit() else (1, 0, part) for part in parts], path.lower()


def collect_dropped_images(paths):
    """從拖進來的檔案／資料夾挑出圖片（資料夾只看第一層），整批依檔名排序。回傳 (圖片清單, 略過的非圖片數)。

    只排序「這一批新拖進來的」，加入後接在原本照片的後面，不會動到已經排好的順序。
    """
    images, ignored = [], 0
    for path in paths:
        if os.path.isdir(path):
            try:
                names = os.listdir(path)
            except OSError:
                continue
            for name in names:
                full = os.path.join(path, name)
                if os.path.isfile(full) and name.lower().endswith(IMAGE_EXTENSIONS):
                    images.append(full)
        elif path.lower().endswith(IMAGE_EXTENSIONS):
            images.append(path)
        else:
            ignored += 1
    images.sort(key=natural_name_key)
    return images, ignored


def enable_file_drop(root, callback):
    """用 Windows 的 WM_DROPFILES 接收從檔案總管拖進視窗的檔案（不需要額外套件）。

    callback(paths, screen_x, screen_y)。成功回傳要保留參考的物件，不支援或失敗回傳 None。
    """
    if sys.platform != 'win32':
        return None
    import ctypes
    from ctypes import wintypes
    try:
        user32, shell32 = ctypes.windll.user32, ctypes.windll.shell32
        WM_DROPFILES, GWL_WNDPROC = 0x0233, -4
        LRESULT = ctypes.c_ssize_t
        WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)
        user32.GetParent.restype = wintypes.HWND
        user32.GetParent.argtypes = [wintypes.HWND]
        user32.SetWindowLongPtrW.restype = ctypes.c_void_p
        user32.SetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
        user32.ClientToScreen.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.POINT)]
        user32.CallWindowProcW.restype = LRESULT
        user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        shell32.DragQueryFileW.restype = wintypes.UINT
        shell32.DragQueryFileW.argtypes = [wintypes.HANDLE, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
        shell32.DragQueryPoint.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.POINT)]
        shell32.DragFinish.argtypes = [wintypes.HANDLE]
        shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
        root.update_idletasks()
        hwnd = user32.GetParent(root.winfo_id()) or root.winfo_id()
        old_proc = None

        def window_proc(h, msg, wparam, lparam):
            if msg == WM_DROPFILES:
                try:
                    drop = wintypes.HANDLE(wparam)
                    count = shell32.DragQueryFileW(drop, 0xFFFFFFFF, None, 0)
                    paths = []
                    for i in range(count):
                        buf = ctypes.create_unicode_buffer(shell32.DragQueryFileW(drop, i, None, 0) + 1)
                        shell32.DragQueryFileW(drop, i, buf, len(buf))
                        paths.append(buf.value)
                    point = wintypes.POINT()
                    shell32.DragQueryPoint(drop, ctypes.byref(point))
                    client = wintypes.POINT(point.x, point.y)
                    user32.ClientToScreen(h, ctypes.byref(client))
                    shell32.DragFinish(drop)
                    callback(paths, client.x, client.y)
                except Exception:
                    logging.exception("處理拖進來的檔案失敗")
                return 0
            return user32.CallWindowProcW(old_proc, h, msg, wparam, lparam)

        proc = WNDPROC(window_proc)
        old_proc = user32.SetWindowLongPtrW(hwnd, GWL_WNDPROC, ctypes.cast(proc, ctypes.c_void_p))
        if not old_proc:
            return None
        shell32.DragAcceptFiles(hwnd, True)
        return (proc, old_proc)
    except (AttributeError, OSError, tk.TclError, ctypes.ArgumentError):
        logging.exception("無法啟用拖曳加入照片")
        return None


def enable_dpi_awareness():
    """讓 Windows 不要把視窗當成點陣圖放大（縮放比例 125%/150% 時文字會糊掉）。"""
    if sys.platform != 'win32':
        return False
    import ctypes
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # 1 = 系統層級 DPI 感知
        return True
    except (AttributeError, OSError):
        try:
            return bool(ctypes.windll.user32.SetProcessDPIAware())
        except (AttributeError, OSError):
            return False


# 啟動選單裡的回報單：(代號, 名稱, 說明)
REPORT_CHOICES = [
    ('patrol', '保育巡查回報單', '高山保育志工協勤回報單：道路、設施、自然資源、遊客意見與服勤照片'),
    ('tataka', '塔塔加保育宣導回報單', '塔塔加遊客中心的保育宣導服勤：服務項目、偶發事件與相片記錄'),
    ('ecotoilet', '生態廁所回報單', '玉山主峰線生態廁所（孟祿亭、白木林）的監測及維護紀錄'),
]


EMOJI_FONT = os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'Fonts', 'seguiemj.ttf')   # 彩色表情符號字型
# 啟動選單各回報單的圖示（Unicode 表情符號）：健行靴、大聲公、廁所標誌
REPORT_ICONS = {'patrol': '\U0001F97E', 'tataka': '\U0001F4E2', 'ecotoilet': '\U0001F6BB'}


def emoji_image(char, size_px):
    """把表情符號畫成彩色圖片（Windows 的 Segoe UI Emoji）；沒有這個字型或畫不出來就回傳 None。"""
    try:
        from PIL import ImageDraw, ImageFont
        font = ImageFont.truetype(EMOJI_FONT, 109, layout_engine=ImageFont.Layout.BASIC)
        # 畫布要比字大很多、字畫在中間：有些圖示的上緣會超出文字起點，畫布太貼會被切掉
        sheet = Image.new('RGBA', (400, 400), (0, 0, 0, 0))
        ImageDraw.Draw(sheet).text((100, 100), char, font=font, embedded_color=True)
        box = sheet.getbbox()
        if not box:
            return None
        sheet = sheet.crop(box)
        scale = size_px / max(sheet.size)
        return sheet.resize((max(1, round(sheet.width * scale)), max(1, round(sheet.height * scale))),
                            Image.Resampling.LANCZOS)
    except Exception as e:
        logging.warning(f"無法繪製圖示 {char!r}: {e}")
        return None


WINDOW_ICON_SIZES = (16, 20, 24, 32, 48, 64)   # 標題列、工作列、Alt+Tab 會依需要挑最接近的大小
_icon_cache = {}


ICON_DIR = os.path.join(BASE_DIR, 'icons')


def report_icon(size_px):
    """視窗圖示：表單（夾板）加一座雪山（偏左上、蓋住夾板的右下角）。用 icons/ 裡的開源 Noto Emoji 圖片畫，
    不依賴系統字型；圖片不見或壞掉時回傳 None（維持預設圖示）。"""
    if 'base' not in _icon_cache:
        try:
            with Image.open(os.path.join(ICON_DIR, 'emoji_u1f4cb.png')) as form,                     Image.open(os.path.join(ICON_DIR, 'emoji_u1f3d4.png')) as mountain:
                canvas = Image.new('RGBA', (512, 512), (0, 0, 0, 0))
                canvas.alpha_composite(form.convert('RGBA').resize((440, 440), Image.Resampling.LANCZOS), (0, 0))
                canvas.alpha_composite(mountain.convert('RGBA').resize((300, 300), Image.Resampling.LANCZOS), (150, 150))
        except (OSError, ValueError):
            return None             # 失敗不快取，下次還會再試
        _icon_cache['base'] = canvas
    return _icon_cache['base'].resize((size_px, size_px), Image.Resampling.LANCZOS)


def save_app_icon(path, sizes=(16, 24, 32, 48, 64, 128, 256)):
    """把視窗圖示存成 .ico（打包 .exe 時使用），內含多種尺寸。"""
    base = report_icon(256)
    if base is None:
        raise OSError("找不到 icons/ 裡的圖片")
    base.save(path, sizes=[(n, n) for n in sizes])


def set_window_icon(root):
    """把視窗圖示（標題列與工作列）換成「表單＋山」；之後開的對話框也沿用。失敗就維持 Tk 預設圖示。"""
    scale = max(1.0, root.winfo_fpixels('1i') / 96)
    photos = []
    for size in WINDOW_ICON_SIZES:
        icon = report_icon(round(size * scale))
        if icon is not None:
            photos.append(ImageTk.PhotoImage(icon, master=root))
    root._window_icons = photos      # 要保留參照，圖片才不會被回收
    if photos:
        try:
            root.iconphoto(True, *photos)
        except tk.TclError as e:
            logging.warning(f"無法設定視窗圖示: {e}")
    return bool(photos)


class LauncherCard(tk.Frame):
    """啟動選單的一張卡片：左邊大數字，右邊上面是粗體的回報單名稱、下面是較小較淡的說明。
    整張卡片都可以按（也可以用 Tab 選取後按 Enter／空白鍵）；滑鼠移上去會變色。"""

    def __init__(self, master, number, name, description, command, palette, family, icon=None):
        super().__init__(master, background='#ffffff', highlightthickness=2, highlightbackground=palette['border'],
                         highlightcolor=palette['heading_fg'], cursor='hand2', takefocus=True)
        self.command = command
        self.hover_color = palette['tab_hover']
        self.parts = []
        specs = [(str(number), (family, 22 + GUI_FONT_DELTA, 'bold'), palette['heading_fg'], dict(width=2)),
                 (name, (family, 13 + GUI_FONT_DELTA, 'bold'), palette['heading_fg'], dict(anchor='w')),
                 (description, (family, 10 + GUI_FONT_DELTA), palette['muted'], dict(anchor='w', justify='left'))]
        for text, font, color, options in specs:
            self.parts.append(tk.Label(self, text=text, font=font, foreground=color, background='#ffffff', **options))
        number_label, name_label, description_label = self.parts
        number_label.grid(row=0, column=0, rowspan=2, padx=(16, 4), pady=10)
        self.icon_label = None
        if icon is not None:            # 圖示放在數字和文字之間（找不到字型時略過）
            self.icon_image = ImageTk.PhotoImage(icon, master=self)
            self.icon_label = tk.Label(self, image=self.icon_image, background='#ffffff')
            self.icon_label.grid(row=0, column=1, rowspan=2, padx=(4, 14), pady=8)
        name_label.grid(row=0, column=2, sticky=tk.W, pady=(12, 0))
        description_label.grid(row=1, column=2, sticky=tk.W, pady=(2, 12))
        self.columnconfigure(1, weight=0)
        self.columnconfigure(2, weight=1)
        for widget in (self, *self.parts, *([self.icon_label] if self.icon_label else [])):
            widget.bind('<Button-1>', lambda e: self.invoke())
            widget.bind('<Enter>', lambda e: self._paint(self.hover_color))
            widget.bind('<Leave>', self._leave)
        self.bind('<Return>', lambda e: self.invoke())
        self.bind('<space>', lambda e: self.invoke())

    def _paint(self, color):
        self.configure(background=color)
        for label in (*self.parts, *([self.icon_label] if self.icon_label else [])):
            label.configure(background=color)

    def _leave(self, event):
        under = self.winfo_containing(event.x_root, event.y_root)
        while under is not None:        # 只是從卡片移到卡片裡的文字上，不算離開
            if under is self:
                return
            under = getattr(under, 'master', None)
        self._paint('#ffffff')

    def invoke(self):
        self.command()


FEEDBACK_SUBJECT_TAG = '回報單產生器'   # 意見信主旨開頭的名稱：[回報單產生器 v0.5.17-12b4590] 標題
FEEDBACK_TIMEOUT = 15        # 秒；Apps Script 第一次呼叫可能要幾秒
FEEDBACK_TITLE_MAX = 100     # 標題最多幾個字
FEEDBACK_CONTENT_MAX = 5000  # 內容最多幾個字
FEEDBACK_EMAIL_MAX = 254     # Email 最長的合法長度
FEEDBACK_BODY_MAX = 6000     # 送出前的最後防線（含自動附加的版本等文字）
FEEDBACK_COOLDOWN = 30       # 秒：成功寄出一封後，要隔多久才能再寄（擋手滑連按與簡單的洗版）
_feedback_last_sent = [0.0]  # 上次成功寄出的時間（time.monotonic）

# 要拿掉的字元：控制字元（保留換行與 Tab）、行分隔符號、雙向文字覆寫字元（可以偽裝文字的順序）
_UNSAFE_CHARS = ''.join(chr(c) for c in (*range(0, 9), 11, 12, *range(14, 32), 127, 0x2028, 0x2029,
                                         *range(0x202a, 0x202f), *range(0x2066, 0x206a)))
_UNSAFE_RE = re.compile('[' + re.escape(_UNSAFE_CHARS) + ']')
EMAIL_PATTERN = re.compile(r'[A-Za-z0-9._%+\-]{1,64}@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)+')


def clean_line(text, limit=None):
    """單行文字（標題、主旨、Email）：拿掉控制字元，換行、Tab、連續空白都變成一個空白，避免夾帶郵件標頭。"""
    text = re.sub(r'\s+', ' ', _UNSAFE_RE.sub('', str(text or ''))).strip()
    return text[:limit] if limit else text


def clean_body(text):
    """多行文字（內文）：換行統一成 \n，拿掉控制字元。"""
    return _UNSAFE_RE.sub('', str(text or '').replace('\r\n', '\n').replace('\r', '\n')).strip()


def valid_email(text):
    """聯絡 Email 的格式：只接受一般的 ASCII 信箱（沒有空白、逗號、分號、角括號、換行或控制字元）。"""
    return bool(text) and len(text) <= FEEDBACK_EMAIL_MAX and EMAIL_PATTERN.fullmatch(text) is not None


def feedback_cooldown_remaining():
    """離下次可以寄意見還要等幾秒（0＝現在就可以寄）。"""
    if not _feedback_last_sent[0]:
        return 0.0
    return max(0.0, FEEDBACK_COOLDOWN - (time.monotonic() - _feedback_last_sent[0]))


def _feedback_config(name):
    """讀 git 忽略的設定檔 yscv_feedback_endpoint.py 裡的設定；沒有這個檔案或設定回傳空字串。"""
    try:
        import yscv_feedback_endpoint
    except ImportError:
        return ''
    return str(getattr(yscv_feedback_endpoint, name, '') or '').strip()


def feedback_endpoint_url():
    """意見反應的 Google Apps Script 端點網址（設定檔範本見 yscv_feedback_endpoint.example.py）。
    一定要是 https:// 開頭（file://、ftp://、http:// 都不接受）；沒有設定回傳空字串。收件信箱只存在 Google 端。"""
    url = _feedback_config('URL')
    if url and not url.lower().startswith('https://'):
        logging.warning("意見反應端點網址必須以 https:// 開頭，已忽略")
        return ''
    return url


def feedback_endpoint_token():
    """端點的共用密鑰（選用，設定檔裡的 TOKEN）；沒有設定就不附。"""
    return _feedback_config('TOKEN')


def feedback_message(title, content, version, email=''):
    """意見反應信件的 (主旨, 內文)：主旨是「[回報單產生器 版本] 標題」；內文有聯絡 Email（沒填寫「未填」），最後附上版本。
    標題與 Email 會先整理成單行、拿掉控制字元，避免在主旨或回信地址夾帶換行與郵件標頭。"""
    title = clean_line(title, FEEDBACK_TITLE_MAX) or '意見反應'
    version = clean_line(version, 40)
    subject = f"[{FEEDBACK_SUBJECT_TAG} {version}] {title}"
    body = (f"{clean_body(content)}\n\n聯絡 Email：{clean_line(email, FEEDBACK_EMAIL_MAX) or '（未填）'}\n"
            f"----\n{APP_TITLE}　{version}")
    return subject, body


def send_feedback(subject, body, url=None, timeout=FEEDBACK_TIMEOUT, reply_to=''):
    """把意見 POST（JSON）到 Apps Script 端點，由 Google 端用部署者的帳號寄信（郵件帳號密碼不進程式，
    也不管使用者有沒有郵件程式）。送出前再整理一次內容、限制長度（不信任呼叫端）。回傳 (成功與否, 失敗原因)。"""
    import urllib.error
    import urllib.request
    url = feedback_endpoint_url() if url is None else url
    if not url:
        return False, "這個版本沒有設定意見反應的寄送功能"
    reply_to = clean_line(reply_to, FEEDBACK_EMAIL_MAX)
    fields = {'subject': clean_line(subject, 200), 'body': clean_body(body)[:FEEDBACK_BODY_MAX], 'app': APP_TITLE,
              'reply_to': reply_to if valid_email(reply_to) else ''}
    token = feedback_endpoint_token()
    if token:
        fields['token'] = token
    request = urllib.request.Request(url, data=json.dumps(fields).encode('utf-8'),
                                     headers={'Content-Type': 'application/json'})
    try:
        # Apps Script 會 302 轉址到 googleusercontent 取回結果，urllib 會自動跟隨
        with yscv_updates.urlopen_safe(request, timeout) as response:
            result = json.loads(response.read().decode('utf-8', errors='replace'))
    except urllib.error.HTTPError as e:
        e.close()
        return False, f"伺服器回應錯誤（{e.code}）"
    except (urllib.error.URLError, OSError) as e:
        return False, f"無法連線到伺服器（{getattr(e, 'reason', e)}）"
    except ValueError:
        return False, "伺服器的回應格式不正確"
    if isinstance(result, dict) and result.get('ok'):
        return True, ''
    return False, (result.get('error') if isinstance(result, dict) else '') or "伺服器回報寄送失敗"


class PlaceholderEntry(ttk.Entry):
    """沒有內容時顯示灰色淡字提示的輸入框。提示只是顯示用：get() 在顯示提示時回傳空字串（欄位沒有預設值）；
    點進去提示就消失，離開時還是空的就再顯示。"""

    PLACEHOLDER_COLOR = '#9ca3af'

    def __init__(self, master, placeholder, normal_color='#000000', **kwargs):
        super().__init__(master, **kwargs)
        self.placeholder = placeholder
        self.normal_color = normal_color
        self.showing = False
        self.bind('<FocusIn>', lambda e: self._hide())
        self.bind('<FocusOut>', lambda e: self._show())
        self._show()

    def _show(self):
        if not self.showing and not super().get():
            self.showing = True
            super().insert(0, self.placeholder)
            self.configure(foreground=self.PLACEHOLDER_COLOR)

    def _hide(self):
        if self.showing:
            self.showing = False
            super().delete(0, tk.END)
            self.configure(foreground=self.normal_color)

    def get(self):
        return '' if self.showing else super().get()

    def insert(self, index, string):
        if not string:
            return
        self._hide()
        super().insert(index, string)

    def delete(self, first, last=None):
        self._hide()
        super().delete(first, last)
        if self.focus_get() is not self:
            self._show()


class FeedbackDialog(tk.Toplevel):
    """意見反應：填標題、內容與選填的聯絡 Email，按「寄出」就在背景送出（版本由程式自動加進信裡，不特別告訴使用者）。
    不顯示收件人，也不依賴使用者的郵件程式。"""

    def __init__(self, parent, palette, family, version):
        super().__init__(parent)
        self.version = version
        self.sending = False
        self._results = queue.Queue()
        self.title("意見反應")
        self.configure(background=palette['bg'])
        self.transient(parent)
        frame = ttk.Frame(self, padding=(22, 18, 22, 14))
        frame.pack(fill=tk.BOTH, expand=True)
        frame.columnconfigure(1, weight=1)
        ttk.Label(frame, text="標題:", style='Field.TLabel').grid(row=0, column=0, sticky=tk.W, pady=4, padx=(0, 10))
        self.title_entry = ttk.Entry(frame, width=52)
        self.title_entry.grid(row=0, column=1, sticky=(tk.W, tk.E))
        ttk.Label(frame, text="內容:", style='Field.TLabel').grid(row=1, column=0, sticky=(tk.W, tk.N), pady=4,
                                                                  padx=(0, 10))
        self.content_text = tk.Text(frame, width=52, height=10, wrap='word', font=(family, 10 + GUI_FONT_DELTA),
                                    undo=True, foreground=palette['text'], relief='solid', borderwidth=1,
                                    highlightthickness=0, padx=6, pady=4)
        self.content_text.grid(row=1, column=1, sticky=(tk.W, tk.E, tk.N, tk.S), pady=4)
        ttk.Label(frame, text="聯絡 Email:", style='Field.TLabel').grid(row=2, column=0, sticky=tk.W, pady=4,
                                                                        padx=(0, 10))
        self.email_entry = PlaceholderEntry(frame, "(選填)", normal_color=palette['text'], width=52)
        self.email_entry.grid(row=2, column=1, sticky=(tk.W, tk.E))
        bar = ttk.Frame(frame)
        bar.grid(row=3, column=0, columnspan=2, pady=(14, 0))
        self.send_button = ttk.Button(bar, text="寄出(Ctrl+Enter)", style='DialogDefault.TButton', command=self.send)
        self.send_button.pack(side=tk.LEFT, padx=8)
        self.cancel_button = ttk.Button(bar, text="取消", style='Dialog.TButton', command=self.cancel)
        self.cancel_button.pack(side=tk.LEFT, padx=8)
        self.bind('<Control-Return>', lambda e: self.send())
        self.bind('<Escape>', lambda e: self.cancel())
        self.protocol('WM_DELETE_WINDOW', self.cancel)
        self.title_entry.focus_set()
        self.update_idletasks()
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - self.winfo_width()) // 2)
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - self.winfo_height()) // 4)
        self.geometry(f'+{x}+{y}')

    def run(self):
        self.grab_set()
        self.focus_force()
        self.wait_window()

    def cancel(self):
        if not self.sending:        # 寄送中不能取消，免得信已經寄出卻以為取消了
            self.destroy()

    def send(self):
        """檢查後在背景送出（畫面不會卡住）；結果由 _poll 處理。回傳是否開始送出。"""
        if self.sending:
            return False
        content = self.content_text.get('1.0', tk.END).strip()
        if not content:
            messagebox.showerror("意見反應", "請先填寫內容")
            self.content_text.focus_set()
            return False
        title_length = len(clean_line(self.title_entry.get()))
        if title_length > FEEDBACK_TITLE_MAX:
            messagebox.showerror("意見反應", f"標題太長了（{title_length} 字，最多 {FEEDBACK_TITLE_MAX} 字），請縮短。")
            self.title_entry.focus_set()
            return False
        if len(content) > FEEDBACK_CONTENT_MAX:
            messagebox.showerror("意見反應", f"內容太長了（{len(content)} 字，最多 {FEEDBACK_CONTENT_MAX} 字），請縮短後再寄。")
            self.content_text.focus_set()
            return False
        email = self.email_entry.get().strip()
        if email and not valid_email(email):
            messagebox.showerror("意見反應", "聯絡 Email 的格式看起來不正確，請檢查。\n（不需要回覆的話可以留空）")
            self.email_entry.focus_set()
            return False
        wait = feedback_cooldown_remaining()
        if wait > 0:
            messagebox.showerror("意見反應", f"剛剛才寄出一封，請等 {math.ceil(wait)} 秒後再寄。")
            return False
        subject, body = feedback_message(self.title_entry.get(), content, self.version, email)
        self.sending = True
        self.send_button.config(state=tk.DISABLED, text="寄送中…")
        self.cancel_button.config(state=tk.DISABLED)
        threading.Thread(target=lambda: self._results.put(send_feedback(subject, body, reply_to=email)),
                         daemon=True).start()
        self.after(100, self._poll)
        return True

    def _poll(self):
        try:
            ok, error = self._results.get_nowait()
        except queue.Empty:
            self.after(100, self._poll)
            return
        self.sending = False
        self.send_button.config(state=tk.NORMAL, text="寄出(Ctrl+Enter)")
        self.cancel_button.config(state=tk.NORMAL)
        if ok:
            _feedback_last_sent[0] = time.monotonic()
            logging.info("意見反應已寄出")
            messagebox.showinfo("意見反應", "已寄出，謝謝你的意見！")
            self.destroy()
        else:
            logging.warning(f"意見反應寄出失敗: {error}")
            messagebox.showerror("寄送失敗", f"{error}\n\n請檢查網路連線後再試一次。你填的內容還在，可以直接重新寄出。")


def open_url(url):
    """用預設瀏覽器開啟網址（獨立成函式，方便測試時替換）。"""
    import webbrowser
    return webbrowser.open(url)


class UpdateNotesDialog(tk.Toplevel):
    """新版的更新內容（純文字），可以直接前往下載頁面。"""

    def __init__(self, parent, palette, family, release, on_download):
        super().__init__(parent)
        self.title(f"更新內容　{release.tag}")
        self.configure(background=palette['bg'])
        self.transient(parent)
        frame = ttk.Frame(self, padding=(22, 18, 22, 14))
        frame.pack(fill=tk.BOTH, expand=True)
        frame.columnconfigure(0, weight=1)
        heading = f"{release.name or release.tag}　（{release.published}）" if release.published else release.name
        ttk.Label(frame, text=heading, style='Heading.TLabel').grid(row=0, column=0, sticky=tk.W, pady=(0, 8))
        self.text = tk.Text(frame, width=64, height=14, wrap='word', font=(family, 10 + GUI_FONT_DELTA),
                            foreground=palette['text'], relief='solid', borderwidth=1, highlightthickness=0,
                            padx=8, pady=6)
        self.text.tag_configure('bold', font=(family, 10 + GUI_FONT_DELTA, 'bold'))
        self.text.tag_configure('heading', font=(family, 11 + GUI_FONT_DELTA, 'bold'), foreground=palette['heading_fg'],
                                spacing1=8, spacing3=2)
        lines = yscv_updates.render_notes(release.notes) if release.notes else [[("（這一版沒有附更新說明）", '')]]
        for index, segments in enumerate(lines):          # 標題與粗體轉成樣式，其餘維持純文字
            for text, style in segments:
                self.text.insert(tk.END, text, (style,) if style else ())
            if index < len(lines) - 1:
                self.text.insert(tk.END, chr(10))
        self.text.configure(state='disabled')
        self.text.grid(row=1, column=0, sticky=(tk.W, tk.E))
        bar = ttk.Frame(frame)
        bar.grid(row=2, column=0, pady=(14, 0))
        self.download_button = ttk.Button(bar, text="前往下載", style='DialogDefault.TButton',
                                          command=lambda: (on_download(), self.destroy()))
        self.download_button.pack(side=tk.LEFT, padx=8)
        self.close_button = ttk.Button(bar, text="關閉", style='Dialog.TButton', command=self.destroy)
        self.close_button.pack(side=tk.LEFT, padx=8)
        self.bind('<Escape>', lambda e: self.destroy())
        self.update_idletasks()
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - self.winfo_width()) // 2)
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - self.winfo_height()) // 4)
        self.geometry(f'+{x}+{y}')


class ReportLauncher:
    """啟動後先出現的選單：選擇要填寫哪一種回報單（按按鈕，或按數字鍵 1、2、3）。

    設了 update_repo（'owner/repo'）就會有更新檢查：啟動時（最多每週一次、可關閉）與按「檢查更新」時，
    向 GitHub 查詢有沒有新版；有新版只顯示提示，要不要更新由使用者決定，程式不會自己下載任何東西。
    """

    def __init__(self, root, settings_path=DEFAULT_SETTINGS_PATH, update_repo='', auto_update_check=False,
                 update_api_base=yscv_updates.API_BASE):
        self.root = root
        self.choice = None
        self.settings_path = settings_path
        self.update_repo = update_repo if yscv_updates.is_valid_repo(update_repo) else ''
        self.update_api_base = update_api_base
        self.update_release = None
        self._update_queue = queue.Queue()
        self._update_checking = False
        self.font_name = load_font_name(settings_path)
        self._placed = False                  # 第一次要置中；之後（換字型重畫）維持視窗目前的位置
        self._strip_left = None               # 「啟動時檢查更新」勾選框和按鈕對齊所需的左邊空間（排版後才量得到）
        self._build()
        if self.update_repo and auto_update_check:
            self.root.after(300, self._auto_check_updates)

    def _build(self):
        """依目前的字型、外觀主題建立（或重建）選單畫面。換字型時會整個重畫一次。"""
        root, settings_path = self.root, self.settings_path
        family = pick_font_family(root, self.font_name)
        scale_gui_fonts(root, GUI_FONT_DELTA, family, GUI_FONT_WEIGHT)
        palette = THEMES[load_theme_name(settings_path)]
        style = ttk.Style(root)
        style.theme_use('clam')
        root.configure(background=palette['bg'])
        style.configure('.', background=palette['bg'], foreground=palette['text'])
        style.configure('Heading.TLabel', font=(family, 14 + GUI_FONT_DELTA, 'bold'), foreground=palette['heading_fg'])
        style.configure('Hint.TLabel', foreground=palette['muted'])
        style.configure('Field.TLabel', font=(family, 10 + GUI_FONT_DELTA), foreground=palette['field_fg'])
        dialog_font = (family, 9 + GUI_FONT_DELTA + DIALOG_FONT_EXTRA_PT)     # 意見反應與訊息視窗用的按鈕樣式
        style.configure('Dialog.TButton', font=dialog_font, padding=(18, 6))
        style.configure('DialogDefault.TButton', font=dialog_font, padding=(18, 6), background=palette['primary'],
                        foreground=palette['primary_fg'], bordercolor=palette['primary_border'], lightcolor=BEVEL_LIGHT,
                        darkcolor=mix_color(palette['primary'], '#000000', BEVEL_DARK_RATIO))
        style.map('DialogDefault.TButton', background=[('active', palette['primary_active'])],
                  foreground=[('active', palette['primary_fg'])])
        self.palette, self.font_family = palette, family     # 讓 messagebox（程式自己畫的訊息視窗）可以綁定到選單
        root.title(APP_TITLE)
        set_window_icon(root)
        frame = ttk.Frame(root, padding=(28, 22))
        self.frame = frame
        frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        root.columnconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        ttk.Label(frame, text="請選擇要填寫的回報單", style='Heading.TLabel').grid(row=0, column=0)
        self.hint_label = ttk.Label(frame, text="點選或按數字鍵 1～3選擇；按 Esc 離開", style='Hint.TLabel')
        self.hint_label.grid(row=1, column=0, pady=(2, 12))
        self.buttons = {}
        for number, (report_id, name, description) in enumerate(REPORT_CHOICES, start=1):
            pixels = round(root.winfo_fpixels('1i') / 96 * 44)     # 圖示大小隨螢幕縮放比例調整
            button = LauncherCard(frame, number, name, description, lambda r=report_id: self.pick(r), palette, family,
                                  icon=emoji_image(REPORT_ICONS.get(report_id, ''), pixels))
            button.grid(row=number + 1, column=0, sticky=(tk.W, tk.E), pady=7)
            self.buttons[report_id] = button
            root.bind(str(number), lambda e, r=report_id: self.pick(r))
        self._build_update_banner(frame, len(REPORT_CHOICES) + 2)
        footer = ttk.Frame(frame)
        footer.grid(row=len(REPORT_CHOICES) + 3, column=0, sticky=(tk.W, tk.E), pady=(12, 0))
        footer.columnconfigure(1, weight=1)          # 中間留白：字型選單在左邊，兩個按鈕在右邊
        font_frame = ttk.Frame(footer)
        font_frame.grid(row=0, column=0, sticky=tk.W)
        ttk.Label(font_frame, text="字型：").pack(side=tk.LEFT)
        self.font_var = tk.StringVar(master=root, value=self.font_name)
        self.font_box = ttk.Combobox(font_frame, textvariable=self.font_var, values=list(FONT_CHOICES), state='readonly',
                                     width=9, justify=tk.CENTER)
        self.font_box.pack(side=tk.LEFT)
        self.font_box.bind('<<ComboboxSelected>>', lambda e: self.choose_font(self.font_var.get()))
        self.auto_check_var = tk.BooleanVar(master=root, value=bool(load_settings(settings_path).get('update_auto', True)))
        self.auto_check_button = self.check_button = None
        if self.update_repo:
            self.check_button = ttk.Button(footer, text="檢查更新", command=lambda: self.check_updates(manual=True))
            self.check_button.grid(row=0, column=2, sticky=tk.E, padx=(0, 8))
        self.feedback_button = ttk.Button(footer, text="意見反應", command=self.open_feedback)
        self.feedback_button.grid(row=0, column=3, sticky=tk.E)      # 右下角
        strip = ttk.Frame(frame)                                    # 最下面一排：右下角是「啟動時檢查更新」與灰色的版本
        strip.grid(row=len(REPORT_CHOICES) + 4, column=0, sticky=(tk.W, tk.E), pady=(10, 0))
        strip.columnconfigure(2, weight=1)
        if self.update_repo:
            self.auto_check_button = ttk.Checkbutton(strip, text="啟動時檢查更新", variable=self.auto_check_var,
                                                     command=self._save_auto_check)
            self.auto_check_button.grid(row=0, column=1, sticky=tk.W)    # 左邊緣對齊上面的「檢查更新」按鈕（見下方）
        self.version_label_widget = ttk.Label(strip, text=version_label(), foreground=VERSION_COLOR,
                                              font=(family, VERSION_FONT_PT))
        self.version_label_widget.grid(row=0, column=2, sticky=tk.E, padx=(12, 0))   # 灰色小字，維持在最右下角
        self._center_font_dropdown()
        messagebox.attach(self)
        root.bind('<Escape>', lambda e: root.destroy())
        root.update_idletasks()
        self.width = max(740, frame.winfo_reqwidth())
        height = frame.winfo_reqheight()
        if self._placed:                                  # 換字型重畫：視窗位置不動，只改大小
            x, y = root.winfo_x(), root.winfo_y()
        else:
            x = max(0, (root.winfo_screenwidth() - self.width) // 2)
            y = max(0, (root.winfo_screenheight() - height) // 3)
            self._placed = True
        root.geometry(f"{self.width}x{height}+{x}+{y}")
        self._strip = strip
        if self.auto_check_button is not None:
            if self._strip_left is None:
                self.auto_check_button.grid_remove()          # 第一次還量不到對齊的位置：先藏起來，對齊後再顯示，不會閃一下
            else:
                strip.columnconfigure(0, minsize=self._strip_left)   # 換字型重畫：沿用上次的位置，一開始就在對的地方
        for widget in (footer, self.check_button):                  # 按鈕實際排好版（或視窗改變大小）之後，把勾選框對齊按鈕
            if widget is not None:
                widget.bind('<Configure>', self._align_strip, add='+')
        root.after(80, self._apply_strip_alignment)                  # 重畫（換字型）時不一定會再收到排版事件，主動排一次
        self.buttons[REPORT_CHOICES[0][0]].focus_set()   # Enter 直接進入第一個

    # ---- 字型（選了立刻重畫選單；之後開的回報單畫面也用同一個設定）
    def choose_font(self, name):
        if name not in FONT_CHOICES or name == self.font_name:
            self.font_var.set(self.font_name)
            return
        self.font_name = name
        save_settings(self.settings_path, font=name)
        self.frame.destroy()
        self._build()
        if self.update_release is not None:                    # 已經查到新版：橫幅重畫後要再顯示
            self._show_update(self.update_release)

    def _align_strip(self, event=None):
        """把「啟動時檢查更新」勾選框向右移，讓它的左邊緣和上面「檢查更新」按鈕切齊；版本仍在它右邊，不受影響。"""
        if self.auto_check_button is None or self.check_button is None:
            return
        self.root.after_idle(self._apply_strip_alignment)      # 按鈕的新位置要等這一輪排版做完才準

    def _apply_strip_alignment(self):
        if self.auto_check_button is None or self.check_button is None:    # 檢查更新已關閉，沒有這兩個元件
            return
        try:
            left = max(0, self.check_button.winfo_rootx() - self._strip.winfo_rootx())
        except tk.TclError:                                    # 視窗已經關了
            return
        if left != self._strip_left:
            self._strip_left = left
            self._strip.columnconfigure(0, minsize=left)
        self.auto_check_button.grid()                          # 位置對好了，顯示勾選框

    def _center_font_dropdown(self):
        popdown = self.root.tk.eval(f'ttk::combobox::PopdownWindow {self.font_box}')
        self.root.tk.call(f'{popdown}.f.l', 'configure', '-justify', 'center')

    # ---- 意見反應
    def open_feedback(self):
        """開啟意見反應視窗（標題、內容；寄出時自動加上版本）。"""
        dialog = FeedbackDialog(self.root, self.palette, self.font_family, version_label())
        self.last_feedback_dialog = dialog
        dialog.run()
        return dialog

    # ---- 更新檢查
    def _build_update_banner(self, frame, row):
        p = self.palette
        self.update_banner = tk.Frame(frame, background=p['tab_active'], highlightthickness=1,
                                      highlightbackground=p['border'])
        self.update_label = tk.Label(self.update_banner, text='', font=(self.font_family, 10 + GUI_FONT_DELTA, 'bold'),
                                     foreground=p['tab_active_fg'], background=p['tab_active'])
        self.update_label.pack(side=tk.LEFT, padx=12, pady=8)
        self.skip_button = ttk.Button(self.update_banner, text="略過這個版本", command=self.skip_update)
        self.skip_button.pack(side=tk.RIGHT, padx=(0, 8), pady=6)
        self.download_button = ttk.Button(self.update_banner, text="前往下載", command=self.open_release_page)
        self.download_button.pack(side=tk.RIGHT, padx=(0, 8), pady=6)
        self.notes_button = ttk.Button(self.update_banner, text="查看更新內容", command=self.show_update_notes)
        self.notes_button.pack(side=tk.RIGHT, padx=(0, 8), pady=6)
        self.update_banner.grid(row=row, column=0, sticky=(tk.W, tk.E), pady=(6, 0))
        self.update_banner.grid_remove()

    def _save_auto_check(self):
        save_settings(self.settings_path, update_auto=bool(self.auto_check_var.get()))

    def _auto_check_updates(self):
        """啟動時：關閉自動檢查就不連網；距離上次檢查不到一週也不連網（改用上次記下來的結果提醒）。"""
        settings = load_settings(self.settings_path)
        if not settings.get('update_auto', True):
            return
        if yscv_updates.should_check(settings.get('update_last_check')):
            self.check_updates(manual=False)
        else:
            self._restore_cached_update(settings)

    def _restore_cached_update(self, settings):
        """上次檢查發現的新版（還沒更新、也沒略過）：這次不再連網，直接用記下來的資訊顯示提示。"""
        tag = str(settings.get('update_latest_tag') or '')
        version = yscv_updates.parse_version(tag)
        current = yscv_updates.parse_version(VERSION)
        if version is None or current is None or version <= current or tag == settings.get('update_skipped'):
            return
        self._show_update(yscv_updates.ReleaseInfo(
            tag=tag, version=version, name=str(settings.get('update_latest_name') or tag),
            notes=yscv_updates.clean_notes(settings.get('update_latest_notes')),
            url=yscv_updates.release_page_url(self.update_repo, tag),
            published=str(settings.get('update_latest_published') or '')[:10]))

    def check_updates(self, manual=False):
        """在背景向 GitHub 查詢有沒有新版（畫面不會卡住）。manual＝使用者按了「檢查更新」，每種結果都會回報。"""
        if not self.update_repo or self._update_checking:
            return False
        self._update_checking = True
        if manual and self.check_button is not None:
            self.check_button.config(state=tk.DISABLED, text="檢查中…")
        skipped = '' if manual else str(load_settings(self.settings_path).get('update_skipped') or '')
        args = (self.update_repo, VERSION, skipped, self.update_api_base, yscv_updates.TIMEOUT,
                f"yscv-report-generator/{VERSION}")
        threading.Thread(target=lambda: self._update_queue.put((manual, yscv_updates.check_for_update(*args))),
                         daemon=True).start()
        self.root.after(100, self._poll_update)
        return True

    def _poll_update(self):
        try:
            manual, result = self._update_queue.get_nowait()
        except queue.Empty:
            try:
                self.root.after(100, self._poll_update)
            except tk.TclError:         # 選單已經關掉了
                pass
            return
        self._update_checking = False
        if self.check_button is not None:
            self.check_button.config(state=tk.NORMAL, text="檢查更新")
        self._handle_update_result(manual, result)

    def _handle_update_result(self, manual, result):
        if result.status != 'error':
            save_settings(self.settings_path, update_last_check=datetime.now().isoformat(timespec='seconds'))
        if result.status in ('available', 'skipped') and result.release is not None:
            release = result.release
            save_settings(self.settings_path, update_latest_tag=release.tag, update_latest_name=release.name,
                          update_latest_notes=release.notes, update_latest_published=release.published)
        if result.status == 'available':
            self._show_update(result.release)
            if manual:
                self.show_update_notes()
        elif manual and result.status == 'up_to_date':
            messagebox.showinfo("檢查更新", f"目前已是最新版（{version_label()}）。")
        elif manual and result.status == 'no_release':
            messagebox.showinfo("檢查更新", f"{result.message}。\n\n目前無法判斷有沒有新版。")
        elif manual and result.status == 'error':
            messagebox.showerror("檢查更新", f"無法檢查更新：{result.message}\n\n可以稍後再試，其他功能不受影響。")
        elif result.status == 'error':
            logging.info(f"自動檢查更新失敗（已略過）：{result.message}")

    def _show_update(self, release):
        self.update_release = release
        self.update_label.config(text=f"有新版 {release.tag}（目前 v{VERSION}）")
        self.update_banner.grid()
        self.root.update_idletasks()
        self.root.geometry(f"{self.width}x{self.frame.winfo_reqheight()}")

    def hide_update(self):
        self.update_release = None
        self.update_banner.grid_remove()
        self.root.update_idletasks()
        self.root.geometry(f"{self.width}x{self.frame.winfo_reqheight()}")

    def show_update_notes(self):
        if self.update_release is None:
            return None
        dialog = UpdateNotesDialog(self.root, self.palette, self.font_family, self.update_release,
                                   self.open_release_page)
        self.last_notes_dialog = dialog
        return dialog

    def open_release_page(self):
        """用瀏覽器開啟新版的發行頁面，由使用者自己在那裡決定要不要下載。程式本身不下載任何東西。"""
        release = self.update_release
        if release is None:
            return False
        if not yscv_updates.is_trusted_release_url(release.url, self.update_repo):
            messagebox.showerror("前往下載", "發行頁面的網址不正確，已取消開啟。")
            return False
        if not open_url(release.url):
            messagebox.showerror("前往下載", f"無法開啟瀏覽器。請自己前往：\n{release.url}")
            return False
        return True

    def skip_update(self):
        """略過這個版本：之後不再提醒這一版，出了更新的版本才會再提醒。"""
        if self.update_release is not None:
            save_settings(self.settings_path, update_skipped=self.update_release.tag)
        self.hide_update()

    def pick(self, report_id):
        self.choice = report_id
        self.root.destroy()


def choose_report(update_check=True):
    """顯示啟動選單，回傳選到的回報單代號；直接關閉視窗回傳 None。update_check＝啟動時是否自動檢查更新。"""
    root = tk.Tk()
    launcher = ReportLauncher(root, update_repo=yscv_updates.UPDATE_REPO, auto_update_check=update_check)
    root.mainloop()
    messagebox.attach(None)         # 選單關了，之後由各回報單視窗重新綁定
    return launcher.choice


def create_app(report_id, root, **kwargs):
    """依代號建立該種回報單的畫面。"""
    if report_id == 'patrol':
        return ReportGeneratorGUI(root, **kwargs)
    import yscv_reports  # 其他回報單放在另一個檔案，用到才載入
    apps = {'tataka': yscv_reports.TatakaReportGUI, 'ecotoilet': yscv_reports.EcoToiletReportGUI}
    return apps[report_id](root, **kwargs)


def parse_args(argv=None):
    """命令列參數：可選的回報單代號（跳過選單），以及除錯模式 -d／-D／--debug。"""
    parser = argparse.ArgumentParser(prog='yscv_report_generator.py', description=APP_TITLE)
    parser.add_argument('report', nargs='?', choices=[choice[0] for choice in REPORT_CHOICES],
                        help="直接開啟指定的回報單，不顯示選單（patrol＝保育巡查、tataka＝塔塔加、ecotoilet＝生態廁所）")
    parser.add_argument('-d', '-D', '--debug', action='store_true', dest='debug',
                        help="除錯模式：把完整的執行記錄寫到 yscv_report_generator.log（平常不產生記錄檔）")
    parser.add_argument('--no-update-check', action='store_true', dest='no_update_check',
                        help="啟動時不自動檢查更新（也可以設定環境變數 YSCV_NO_UPDATE_CHECK=1）")
    return parser.parse_args(argv)


def main(argv=None):
    """啟動。可以在命令列直接指定回報單（patrol、tataka、ecotoilet）跳過選單，沒指定就先顯示選單；
    加上 -d／-D／--debug 才會產生記錄檔。"""
    args = parse_args(sys.argv[1:] if argv is None else argv)
    setup_logging(args.debug)
    enable_dpi_awareness()
    update_check = not (args.no_update_check or os.environ.get('YSCV_NO_UPDATE_CHECK'))
    report_id = args.report or choose_report(update_check)
    if report_id is None:
        return
    root = tk.Tk()
    create_app(report_id, root)

    logging.info("=" * 60)
    logging.info(f"{APP_TITLE} 啟動（{report_id}）")
    logging.info(f"執行命令: {sys.executable} {' '.join(sys.argv)}")
    logging.info("=" * 60)

    root.mainloop()


if __name__ == '__main__':
    # 當成主程式執行時，讓 yscv_reports 載入到的是同一份模組，而不是再載入第二份
    sys.modules.setdefault('yscv_report_generator', sys.modules[__name__])
    main()
