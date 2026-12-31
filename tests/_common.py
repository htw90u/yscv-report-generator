import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
TEMPLATE = os.path.join(ROOT, '保育巡查回報單.docx')
TATAKA_TEMPLATE = os.path.join(ROOT, '塔塔加保育宣導回報單.docx')
ECO_TEMPLATE = os.path.join(ROOT, '生態廁所回報單.docx')


class FakeWord:
    """代替 WordSession：測試不真的開 Word，量不到位置就讓照片從新的一頁開始。"""
    opened = closed = 0

    def __init__(self):
        FakeWord.opened += 1

    def measure(self, doc):
        return lambda: None

    def close(self):
        FakeWord.closed += 1
