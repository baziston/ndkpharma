# -*- coding: utf-8 -*-
"""
فارماکوپه شرکت نفت — جستجوی دارو (نسخه دسکتاپ ویندوز)

جستجو بر اساس نام دارو یا کد در سه لیست فارماکوپه:
  - فارماکوپه اصلی
  - فارماکوپه جانبازان
  - فارماکوپه مامایی و پزشکیاری

اجرا:
    python pharmacopoeia.py

پیش‌نیاز:
    Python 3.9+ و PySide6  (pip install -r requirements.txt)
"""

import html
import io
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication, QButtonGroup, QFrame, QHBoxLayout, QLabel, QLineEdit,
    QMainWindow, QMessageBox, QPushButton, QScrollArea, QTabBar,
    QVBoxLayout, QWidget,
)

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
DATA_FILE = os.path.join('data', 'pharmacopoeia.dat')
PAGE_SIZE = 60

FA_DIGITS = '۰۱۲۳۴۵۶۷۸۹'
AR_DIGITS = '٠١٢٣٤٥٦٧٨٩'


# ------------------------------------------------------------------ utilities

def resource_path(rel):
    """مسیر فایل داده؛ هم در حالت اسکریپت و هم در exe ساخته‌شده با PyInstaller."""
    base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)


def clean(v):
    if v is None:
        return ''
    s = str(v).replace('_x000D_', ' ').replace('\r', ' ')
    return re.sub(r'\s+', ' ', s).strip()


def norm_digits(s):
    out = []
    for ch in str(s):
        i = FA_DIGITS.find(ch)
        if i >= 0:
            out.append(str(i))
            continue
        j = AR_DIGITS.find(ch)
        if j >= 0:
            out.append(str(j))
            continue
        out.append(ch)
    return ''.join(out)


def fa_num(n):
    return ''.join(FA_DIGITS[int(ch)] if '0' <= ch <= '9' else ch for ch in str(n))


def norm_text(s):
    return clean(s).lower().replace('ي', 'ی').replace('ك', 'ک')


# ---------------------------------------------------------------- xlsx reader

def col_index(letters):
    n = 0
    for ch in letters:
        if 'A' <= ch <= 'Z':
            n = n * 26 + (ord(ch) - 64)
        else:
            break
    return n - 1


def parse_shared(data):
    root = ET.fromstring(data)
    out = []
    for si in root:
        if si.tag != NS + 'si':
            continue
        parts = []
        for child in si:
            if child.tag == NS + 't':
                parts.append(child.text or '')
            elif child.tag == NS + 'r':
                for t in child.iter(NS + 't'):
                    parts.append(t.text or '')
        out.append(''.join(parts))
    return out


def parse_sheet(data, shared):
    root = ET.fromstring(data)
    rows = {}
    max_r = 0
    for row in root.iter(NS + 'row'):
        r_attr = row.get('r')
        if not r_attr:
            continue
        rnum = int(r_attr)
        if rnum > max_r:
            max_r = rnum
        cells = {}
        for c in row:
            if c.tag != NS + 'c':
                continue
            m = re.match(r'([A-Z]+)', c.get('r') or '')
            if not m:
                continue
            ci = col_index(m.group(1))
            ctype = c.get('t')
            val = ''
            if ctype == 's':
                v = c.find(NS + 'v')
                if v is not None and v.text:
                    idx = int(v.text)
                    if 0 <= idx < len(shared):
                        val = shared[idx]
            elif ctype == 'inlineStr':
                is_el = c.find(NS + 'is')
                if is_el is not None:
                    val = ''.join(t.text or '' for t in is_el.iter(NS + 't'))
            else:
                v = c.find(NS + 'v')
                if v is not None and v.text is not None:
                    val = v.text
            cells[ci] = clean(val)
        rows[rnum] = cells
    aoa = []
    for r in range(1, max_r + 1):
        cells = rows.get(r)
        if not cells:
            aoa.append([])
            continue
        size = max(cells) + 1
        aoa.append([cells.get(i, '') for i in range(size)])
    return aoa


def read_xlsx_bytes(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        sheet_name = 'xl/worksheets/sheet1.xml'
        if sheet_name not in names:
            cands = sorted(n for n in names if n.startswith('xl/worksheets/') and n.endswith('.xml'))
            if not cands:
                raise ValueError('شیت اکسل پیدا نشد')
            sheet_name = cands[0]
        shared = parse_shared(z.read('xl/sharedStrings.xml')) if 'xl/sharedStrings.xml' in names else []
        return parse_sheet(z.read(sheet_name), shared)


def zip_name(info):
    name = info.filename
    if info.flag_bits & 0x800:
        return name
    try:
        return name.encode('cp437').decode('utf-8')
    except (UnicodeEncodeError, UnicodeDecodeError):
        return name


# ------------------------------------------------------------------ data model

class Drug:
    __slots__ = (
        'code', 'cond', 'level', 'spec', 'gen', 'inn', 'brand', 'ref', 'section',
        'name_l', 'brand_l', 'code_l', 'gen_l',
    )

    def __init__(self):
        self.code = self.cond = self.level = self.spec = self.gen = ''
        self.inn = self.brand = self.ref = self.section = ''
        self.name_l = self.brand_l = self.code_l = self.gen_l = ''


def make_drug(r, cols):
    def get(key):
        i = cols.get(key)
        return clean(r[i]) if i is not None and i < len(r) else ''

    d = Drug()
    d.code = get('code')
    d.cond = get('cond')
    d.level = get('level')
    d.spec = get('spec')
    d.gen = get('gen')
    d.inn = get('inn')
    d.brand = get('brand')
    d.ref = get('ref')
    if not d.inn:
        return None
    d.name_l = norm_text(d.inn)
    d.brand_l = norm_text(d.brand)
    d.code_l = norm_digits(d.code)
    d.gen_l = norm_digits(d.gen)
    return d


def load_lists(path):
    with zipfile.ZipFile(path) as z:
        sheets = {}
        for info in z.infolist():
            name = zip_name(info)
            if not name.lower().endswith('.xlsx') or '~$' in name or 'تغییرات' in name:
                continue
            sheets[name] = read_xlsx_bytes(z.read(info))

    main_name = next(n for n in sheets if n.endswith('فارماکوپه نهایی 01-1405.xlsx'))
    vet_name = next(n for n in sheets if 'جانبازان' in n)
    mom_name = next(n for n in sheets if 'مامایی' in n)

    main_drugs = []
    for r in sheets[main_name][2:]:
        d = make_drug(r, {'code': 0, 'cond': 1, 'level': 2, 'spec': 3, 'gen': 4, 'inn': 5, 'ref': 6})
        if d:
            main_drugs.append(d)

    vet_rows = sheets[vet_name]
    vet_notes = [clean(r[0]) for r in vet_rows[1:4] if r and 'تبصره' in clean(r[0])]
    vet_drugs = []
    for r in vet_rows[5:]:
        d = make_drug(r, {'cond': 0, 'level': 1, 'spec': 2, 'code': 3, 'gen': 3, 'inn': 4, 'brand': 5, 'ref': 6})
        if d:
            vet_drugs.append(d)

    # فایل مامایی دو بخش دارد: لیست مامایی و لیست مراکز پزشکیاری (با جابه‌جایی ستون‌ها)
    mom_drugs = []
    section = 'مامایی'
    for r in sheets[mom_name][2:]:
        text = ' '.join(clean(x) for x in r)
        if not text:
            continue
        if 'فهرست اقلام دارویی مراکز پزشکیاری' in text:
            section = 'مراکز پزشکیاری'
            continue
        if 'کد سیستم جامع نفت' in text:
            continue
        if section == 'مامایی':
            cols = {'code': 0, 'cond': 1, 'level': 3, 'spec': 4, 'gen': 5, 'inn': 6, 'ref': 7}
        else:
            cols = {'code': 1, 'cond': 2, 'level': 3, 'spec': 4, 'gen': 5, 'inn': 6, 'ref': 7}
        d = make_drug(r, cols)
        if d:
            d.section = section
            mom_drugs.append(d)

    return {
        'main': {'title': 'فارماکوپه اصلی', 'notes': [], 'drugs': main_drugs},
        'vets': {'title': 'جانبازان', 'notes': vet_notes, 'drugs': vet_drugs},
        'moms': {'title': 'مامایی و پزشکیاری', 'notes': [], 'drugs': mom_drugs},
    }


# ---------------------------------------------------------------------- search

def search(drugs, mode, query):
    q = clean(query)
    if not q:
        return []
    if mode == 'code':
        code = re.sub(r'\D', '', norm_digits(q))
        if not code:
            return []
        exact, starts, part = [], [], []
        for d in drugs:
            fields = [f for f in (d.code_l, d.gen_l) if f]
            if not fields:
                continue
            if any(f == code for f in fields):
                exact.append(d)
            elif any(f.startswith(code) for f in fields):
                starts.append(d)
            elif any(code in f for f in fields):
                part.append(d)
        return exact + starts + part
    tokens = norm_text(q).split()
    if not tokens:
        return []
    starts, part = [], []
    for d in drugs:
        hay = d.name_l + ' ' + d.brand_l
        if not all(t in hay for t in tokens):
            continue
        if all(d.name_l.startswith(t) or (' ' + t) in d.name_l or d.brand_l.startswith(t) for t in tokens):
            starts.append(d)
        else:
            part.append(d)
    return starts + part


# ------------------------------------------------------------------------ UI

class Card(QFrame):
    def __init__(self, d, is_vets):
        super().__init__()
        self.setObjectName('card')
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(5)

        name = QLabel(d.inn)
        name.setObjectName('drugName')
        name.setWordWrap(True)
        name.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        name.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        name.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        lay.addWidget(name)

        if d.brand:
            brand = QLabel(d.brand)
            brand.setObjectName('drugBrand')
            brand.setWordWrap(True)
            brand.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
            brand.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            brand.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            lay.addWidget(brand)

        chip_row = QHBoxLayout()
        chip_row.setContentsMargins(0, 2, 0, 2)
        chip_row.setSpacing(6)
        has_chip = False
        if d.level:
            chip = QLabel(d.level)
            chip.setObjectName('chipLevel')
            chip_row.addWidget(chip)
            has_chip = True
        if d.section:
            chip = QLabel(d.section)
            chip.setObjectName('chip')
            chip_row.addWidget(chip)
            has_chip = True
        if has_chip:
            chip_row.addStretch(1)
            lay.addLayout(chip_row)

        if d.cond:
            cond = QLabel('شرط لازم: ' + d.cond)
            cond.setObjectName('condLine')
            cond.setWordWrap(True)
            cond.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            lay.addWidget(cond)

        if d.spec:
            spec = QLabel('تخصص: ' + d.spec)
            spec.setObjectName('specLine')
            spec.setWordWrap(True)
            spec.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            lay.addWidget(spec)

        parts = []
        if d.code:
            label = 'کد' if is_vets else 'کد سیستم جامع نفت'
            parts.append(label + ': <b>' + html.escape(d.code) + '</b>')
        if not is_vets and d.gen:
            parts.append('کد ژنریک: <b>' + html.escape(d.gen) + '</b>')
        if d.ref:
            parts.append('ردیف: <b>' + html.escape(d.ref) + '</b>')
        if parts:
            meta = QLabel('&nbsp;&nbsp;•&nbsp;&nbsp;'.join(parts))
            meta.setObjectName('metaRow')
            meta.setTextFormat(Qt.TextFormat.RichText)
            meta.setWordWrap(True)
            lay.addWidget(meta)


STYLE = """
QWidget { font-family: "Segoe UI", "Tahoma", "Arial"; }
#central { background: #f4f6f8; }
#header { background: #ffffff; border-bottom: 1px solid #e3e8ed; }
#appTitle { font-size: 15pt; font-weight: 700; color: #16202a; }
#appSub { font-size: 9pt; color: #6b7785; }
QTabBar::tab { background: #ffffff; border: 1px solid #e3e8ed; border-radius: 13px;
    padding: 6px 12px; margin: 2px 3px; color: #6b7785; font-size: 9pt; }
QTabBar::tab:selected { background: #0f766e; border-color: #0f766e; color: #ffffff; font-weight: 600; }
#controls { background: #ffffff; border: 1px solid #e3e8ed; border-radius: 14px; }
#modeBar { background: #eef2f5; border-radius: 10px; }
#modeBtn { border: none; background: transparent; color: #6b7785; padding: 7px 0;
    border-radius: 8px; font-size: 9.5pt; }
#modeBtn:checked { background: #ffffff; color: #0f766e; font-weight: 700; }
#modeBtn:hover { color: #0f766e; }
#search { background: #f4f6f8; border: 1px solid #e3e8ed; border-radius: 10px;
    padding: 9px 12px; font-size: 11pt; color: #16202a; }
#search:focus { border: 1px solid #0f766e; }
#notes { background: #fff7e6; border-radius: 10px; }
#notes QLabel { color: #925d09; font-size: 8.5pt; }
#metaLabel { color: #6b7785; font-size: 9pt; }
#scroll { background: transparent; border: none; }
#results { background: transparent; }
#card { background: #ffffff; border: 1px solid #e3e8ed; border-radius: 12px; }
#drugName { font-size: 10pt; font-weight: 600; color: #16202a; }
#drugBrand { font-size: 8.5pt; color: #6b7785; }
#chipLevel { background: #e6f4f2; color: #0f766e; border-radius: 6px;
    padding: 2px 8px; font-size: 8.5pt; font-weight: 700; }
#chip { background: #eef2f5; color: #42525f; border-radius: 6px;
    padding: 2px 8px; font-size: 8.5pt; }
#condLine { background: #fff7e6; color: #925d09; border-radius: 8px;
    padding: 5px 8px; font-size: 9pt; }
#specLine { color: #6b7785; font-size: 9pt; }
#metaRow { color: #6b7785; font-size: 8.5pt; border-top: 1px dashed #e3e8ed; padding-top: 6px; }
#empty { color: #6b7785; font-size: 9.5pt; padding: 24px; }
#moreBtn { background: #ffffff; border: 1px solid #e3e8ed; border-radius: 10px;
    color: #0f766e; font-weight: 600; padding: 9px; font-size: 10pt; }
#moreBtn:hover { background: #f0fdfa; }
#footer { color: #6b7785; font-size: 8pt; }
QScrollBar:vertical { width: 8px; background: transparent; margin: 2px; }
QScrollBar::handle:vertical { background: #cfd6dd; border-radius: 4px; min-height: 30px; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background: transparent; }
"""


class MainWindow(QMainWindow):
    def __init__(self, lists):
        super().__init__()
        self.lists = lists
        self.tab_ids = ['main', 'vets', 'moms']
        self.mode = 'name'
        self.shown = PAGE_SIZE

        self.setWindowTitle('فارماکوپه شرکت نفت — جستجوی دارو')
        self.resize(600, 860)
        self.setMinimumSize(380, 520)

        central = QWidget()
        central.setObjectName('central')
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        header = QFrame()
        header.setObjectName('header')
        hl = QVBoxLayout(header)
        hl.setContentsMargins(18, 18, 18, 14)
        hl.setSpacing(2)
        title = QLabel('فارماکوپه شرکت نفت')
        title.setObjectName('appTitle')
        sub = QLabel('جستجوی دارو بر اساس نام یا کد و نمایش شرایط تجویز')
        sub.setObjectName('appSub')
        hl.addWidget(title)
        hl.addWidget(sub)
        root.addWidget(header)

        body = QWidget()
        bl = QVBoxLayout(body)
        bl.setContentsMargins(12, 10, 12, 12)
        bl.setSpacing(8)
        root.addWidget(body, 1)

        self.tabs = QTabBar()
        self.tabs.setObjectName('listTabs')
        self.tabs.setExpanding(True)
        self.tabs.setDrawBase(False)
        for tid in self.tab_ids:
            lst = self.lists[tid]
            self.tabs.addTab('%s (%s)' % (lst['title'], fa_num(len(lst['drugs']))))
        self.tabs.currentChanged.connect(self._switch_tab)
        bl.addWidget(self.tabs)

        box = QFrame()
        box.setObjectName('controls')
        cl = QVBoxLayout(box)
        cl.setContentsMargins(10, 10, 10, 10)
        cl.setSpacing(8)

        mode_row = QFrame()
        mode_row.setObjectName('modeBar')
        ml = QHBoxLayout(mode_row)
        ml.setContentsMargins(3, 3, 3, 3)
        ml.setSpacing(3)
        self.btn_name = QPushButton('نام دارو')
        self.btn_code = QPushButton('کد دارو')
        for b in (self.btn_name, self.btn_code):
            b.setObjectName('modeBtn')
            b.setCheckable(True)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            ml.addWidget(b, 1)
        self.mode_group = QButtonGroup(self)
        self.mode_group.setExclusive(True)
        self.mode_group.addButton(self.btn_name)
        self.mode_group.addButton(self.btn_code)
        self.btn_name.setChecked(True)
        self.btn_name.clicked.connect(lambda *_: self._set_mode('name'))
        self.btn_code.clicked.connect(lambda *_: self._set_mode('code'))
        cl.addWidget(mode_row)

        self.search = QLineEdit()
        self.search.setObjectName('search')
        self.search.setClearButtonEnabled(True)
        self.search.textChanged.connect(self._on_text)
        cl.addWidget(self.search)
        bl.addWidget(box)

        self.notes = QFrame()
        self.notes.setObjectName('notes')
        nl = QVBoxLayout(self.notes)
        nl.setContentsMargins(12, 10, 12, 10)
        self.notes_label = QLabel()
        self.notes_label.setWordWrap(True)
        self.notes_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        nl.addWidget(self.notes_label)
        self.notes.hide()
        bl.addWidget(self.notes)

        self.meta = QLabel()
        self.meta.setObjectName('metaLabel')
        bl.addWidget(self.meta)

        self.scroll = QScrollArea()
        self.scroll.setObjectName('scroll')
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.results_widget = QWidget()
        self.results_widget.setObjectName('results')
        self.results_layout = QVBoxLayout(self.results_widget)
        self.results_layout.setContentsMargins(0, 0, 0, 0)
        self.results_layout.setSpacing(10)
        self.scroll.setWidget(self.results_widget)
        bl.addWidget(self.scroll, 1)

        self.more = QPushButton('نمایش نتایج بیشتر')
        self.more.setObjectName('moreBtn')
        self.more.setCursor(Qt.CursorShape.PointingHandCursor)
        self.more.clicked.connect(self._load_more)
        self.more.hide()
        bl.addWidget(self.more)

        footer = QLabel('داده‌ها: فارماکوپه شرکت نفت — فرمولاری ۱۴۰۵/۰۱')
        footer.setObjectName('footer')
        footer.setAlignment(Qt.AlignmentFlag.AlignCenter)
        bl.addWidget(footer)

        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(130)
        self._timer.timeout.connect(self._apply_query)

        self._switch_tab(0)

    # ---- events

    def _current_id(self):
        return self.tab_ids[max(0, self.tabs.currentIndex())]

    def _on_text(self, _text):
        self._timer.start()

    def _apply_query(self):
        self.shown = PAGE_SIZE
        self._render()

    def _set_mode(self, mode):
        self.mode = mode
        self.shown = PAGE_SIZE
        self._update_placeholder()
        self._render()
        self.search.setFocus()

    def _load_more(self):
        self.shown += PAGE_SIZE
        self._render(scroll_top=False)

    def _switch_tab(self, index):
        self.shown = PAGE_SIZE
        lst = self.lists[self.tab_ids[index]]
        notes = lst.get('notes') or []
        if notes:
            self.notes_label.setText('\n'.join(notes))
            self.notes.show()
        else:
            self.notes.hide()
        self._update_placeholder()
        self._render()

    def _update_placeholder(self):
        is_vets = self._current_id() == 'vets'
        if self.mode == 'code':
            text = 'کد دارو را وارد کنید (مثلاً 7392)' if is_vets else 'کد سیستم جامع نفت یا ژنریک (مثلاً 9185011422)'
        else:
            text = 'نام دارو یا نام تجاری (مثلاً ACUAISS)' if is_vets else 'نام دارو به انگلیسی (مثلاً ACETAMINOPHEN)'
        self.search.setPlaceholderText(text)

    def _clear_results(self):
        while self.results_layout.count():
            item = self.results_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.setParent(None)
                w.deleteLater()

    def _render(self, scroll_top=True):
        tab = self._current_id()
        lst = self.lists[tab]
        query = self.search.text()
        results = search(lst['drugs'], self.mode, query)

        self._clear_results()
        if results:
            for d in results[:self.shown]:
                self.results_layout.addWidget(Card(d, tab == 'vets'))
        else:
            empty = QLabel('دارویی با این مشخصات در این لیست یافت نشد.' if clean(query)
                           else 'نام یا کد دارو را وارد کنید تا شرایط آن نمایش داده شود.')
            empty.setObjectName('empty')
            empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
            empty.setWordWrap(True)
            self.results_layout.addWidget(empty)
        self.results_layout.addStretch(1)

        q = clean(query)
        if q:
            self.meta.setText('%s نتیجه برای «%s» در %s' % (fa_num(len(results)), q, lst['title']))
        else:
            self.meta.setText('%s دارو در %s' % (fa_num(len(lst['drugs'])), lst['title']))
        self.more.setVisible(len(results) > self.shown)
        if scroll_top:
            self.scroll.verticalScrollBar().setValue(0)


def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    app.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
    app.setFont(QFont('Segoe UI', 10))
    app.setStyleSheet(STYLE)

    path = resource_path(DATA_FILE)
    try:
        lists = load_lists(path)
    except Exception as exc:  # noqa: BLE001
        QMessageBox.critical(None, 'خطا', 'بارگذاری داده‌های فارماکوپه ممکن نشد:\n' + str(exc))
        return 1

    win = MainWindow(lists)
    win.show()
    win.search.setFocus()
    return app.exec()


if __name__ == '__main__':
    sys.exit(main())
