import importlib.util
import io
import os
from pathlib import Path
import sys
import tempfile
import unicodedata
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import openpyxl
from PyQt5.QtCore import QEvent, Qt
from PyQt5.QtGui import QFont, QIcon, QPixmap
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QBoxLayout,
    QFileDialog,
    QFrame,
    QGraphicsDropShadowEffect,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)
from PyQt5.QtGui import QColor

if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
    RESOURCE_DIR = Path(sys._MEIPASS)
else:
    BASE_DIR = Path(__file__).resolve().parent
    RESOURCE_DIR = BASE_DIR

APP_STYLE = """
QWidget {
    font-family: "Tahoma";
    color: #4A352F;
    font-size: 12px;
}
QMainWindow, QWidget#centralWidget {
    background: #FDF3EF;
}
QFrame#softCard {
    background: #FFF8F5;
    border: 1px solid #FFFFFF;
    border-radius: 24px;
}
QLabel#titleLabel {
    color: #4A352F;
    font-size: 23px;
    font-weight: 700;
}
QLabel#sectionTitle {
    color: #4A352F;
    font-size: 16px;
    font-weight: 700;
}
QLabel#subtitleLabel, QLabel#hintLabel {
    color: #8C6D62;
    font-size: 11px;
}
QLabel#fileValue {
    color: #8C6D62;
    font-size: 12px;
    background: #FDF3EF;
    border: 1px solid #F4DED5;
    border-radius: 13px;
    padding: 10px 14px;
}
QLabel#stepBadge {
    background: #FCE0D4;
    color: #D97450;
    border-radius: 12px;
    padding: 5px 10px;
    font-size: 11px;
    font-weight: 700;
}
QLabel#logoLabel {
    background: #FFF8F5;
    border: 1px solid #FFFFFF;
    border-radius: 22px;
}
QPushButton {
    background: #FCE8DE;
    color: #6F5046;
    border: 1px solid #E8C4B5;
    border-bottom: 3px solid #D5A08B;
    border-radius: 16px;
    padding: 12px 20px;
    font-weight: 600;
}
QPushButton:hover {
    background: #F6D4C5;
    color: #B95C3D;
    border-color: #E8B39E;
    border-bottom-color: #C98D73;
}
QPushButton:pressed {
    background: #F6C7B4;
    color: #A95034;
    border-bottom-width: 1px;
    padding-top: 14px;
}
QPushButton#primaryButton {
    background: #F28B66;
    color: #FFFFFF;
    border: 1px solid #E87A54;
    border-bottom: 4px solid #B95C3D;
    border-radius: 18px;
    padding: 14px 28px;
    font-size: 13px;
    font-weight: 700;
}
QPushButton#primaryButton:hover {
    background: #E87A54;
    border-bottom-color: #A95034;
}
QPushButton#primaryButton:pressed {
    background: #D96E4A;
    border-bottom-width: 1px;
    padding-top: 17px;
}
QPushButton#quietButton {
    background: #FDF3EF;
    border-color: #F1DCD3;
}
QPushButton#selectAllGroupsButton, QPushButton#selectAllBrandsButton,
QPushButton#clearGroupsButton, QPushButton#clearBrandsButton {
    border-radius: 12px;
    padding: 8px 10px;
    font-size: 10px;
}
QPushButton#clearGroupsButton, QPushButton#clearBrandsButton {
    background: #FDF3EF;
    color: #C86D4D;
    border-color: #F1DCD3;
}
QLineEdit {
    background: #FDF3EF;
    color: #4A352F;
    border: 1px solid #F0D9CF;
    border-radius: 14px;
    padding: 9px 12px;
    font-size: 11px;
}
QLineEdit:focus {
    border-color: #F28B66;
    background: #FFF8F5;
}
QTextEdit, QListWidget {
    background: #FDF3EF;
    color: #4A352F;
    border: 1px solid #F0D9CF;
    border-radius: 18px;
    padding: 12px;
    selection-background-color: #F7C7B2;
    selection-color: #4A352F;
}
QTextEdit {
    font-size: 14px;
    line-height: 150%;
}
QListWidget {
    font-size: 12px;
    outline: none;
}
QListWidget::item {
    min-height: 34px;
    padding: 4px;
    border-radius: 10px;
}
QListWidget::item:hover {
    background: #FCE9E0;
}
QListWidget::item:selected {
    background: #FCE0D4;
    color: #4A352F;
}
QListWidget::indicator {
    width: 19px;
    height: 19px;
    border: 1px solid #DAB8AA;
    border-radius: 6px;
    background: #FFF8F5;
    margin-left: 8px;
}
QListWidget::indicator:checked {
    background: #F28B66;
    border-color: #F28B66;
    image: url("__CHECK_ICON__");
}
QListWidget::indicator:indeterminate {
    background: #F7C7B2;
    border-color: #E99B7E;
}
QScrollBar:vertical {
    background: #F5E4DC;
    width: 14px;
    margin: 3px;
    border-radius: 6px;
}
QScrollBar::handle:vertical {
    background: #E9C7B8;
    border-radius: 5px;
    min-height: 34px;
}
QScrollBar::handle:vertical:hover {
    background: #F28B66;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0;
}
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {
    background: transparent;
}
QTabWidget::pane {
    border: none;
    background: transparent;
}
QTabBar::tab {
    background: #FFF8F5;
    color: #8C6D62;
    border: 1px solid #FFFFFF;
    border-bottom: 3px solid #E8C4B5;
    border-radius: 14px;
    padding: 11px 24px;
    margin: 4px;
    min-width: 170px;
    font-weight: 600;
}
QTabBar::tab:selected {
    background: #F28B66;
    color: #FFFFFF;
    border-color: #F28B66;
}
QPushButton#themeToggleButton {
    border-radius: 14px;
    padding: 11px 24px;
    margin: 4px;
    min-width: 80px;
    font-weight: 600;
}
QMessageBox {
    background: #FDF3EF;
}
"""
APP_STYLE = APP_STYLE.replace("__CHECK_ICON__", (RESOURCE_DIR / "MGP-check.svg").as_posix())

DARK_STYLE = APP_STYLE
for light_color, dark_color in {
    "border: 1px solid #FFFFFF": "border: 1px solid #5A4542",
    "#FDF3EF": "#2B2426",
    "#FFF8F5": "#382D2E",
    "#4A352F": "#F4E7DF",
    "#8C6D62": "#C5A99E",
    "#FCE0D4": "#5A3A32",
    "#D97450": "#F39A78",
    "#F4DED5": "#5A4542",
    "#FCE8DE": "#4A3433",
    "#F8D6C7": "#6A463D",
    "#F6D4C5": "#5A3A32",
    "#F6C7B4": "#5A3A32",
    "#E8C4B5": "#6A463D",
    "#D5A08B": "#8A5A48",
    "#E8B39E": "#8A5A48",
    "#C98D73": "#B9785E",
    "#A95034": "#F2A184",
    "#B95C3D": "#F2A184",
    "#6F5046": "#E8D4CA",
    "#F1DCD3": "#5A4542",
    "#C86D4D": "#F39A78",
    "#F0D9CF": "#5A4542",
    "#F7C7B2": "#7A4B3B",
    "#FCE9E0": "#4A3433",
    "#DAB8AA": "#8A675C",
    "#E9C7B8": "#8A675C",
    "#F5E4DC": "#453638",
}.items():
    DARK_STYLE = DARK_STYLE.replace(light_color, dark_color)


def manager_style(dark=False):
    background = "#2B2426" if dark else "#FDF3EF"
    surface = "#382D2E" if dark else "#FFF8F5"
    inset = "#2B2426" if dark else "#FDF3EF"
    text = "#F4E7DF" if dark else "#4A352F"
    muted = "#C5A99E" if dark else "#8C6D62"
    border = "#5A4542" if dark else "#F0D9CF"
    alternate = "#413234" if dark else "#FCE9E0"
    return f"""
QMainWindow, QDialog {{ background: {background}; color: {text}; }}
QWidget {{ color: {text}; }}
QFrame, QFrame#buttonPanel {{ background: {surface}; border: 1px solid {border}; border-radius: 18px; }}
QLabel {{ background: transparent; color: {text}; }}
QLabel#titleLabel {{ font-size: 20px; font-weight: 700; color: {text}; padding: 5px; }}
QLabel#statusLabel {{ font-size: 11px; color: {muted}; padding: 5px; }}
QTableWidget {{
    background: {inset}; alternate-background-color: {alternate};
    color: {text}; gridline-color: {border};
    border: 1px solid {border}; border-radius: 16px;
    selection-background-color: #F28B66; selection-color: #FFFFFF;
}}
QTableWidget::item {{ padding: 4px 8px; }}
QHeaderView::section {{
    background: {surface}; color: {text};
    padding: 8px; border: 1px solid {border}; font-weight: 700;
}}
QComboBox, QSpinBox {{
    background: {inset}; color: {text}; border: 1px solid {border};
    border-radius: 12px; padding: 8px;
}}
"""


def mapping_dialog_style(dark=False):
    background = "#2B2426" if dark else "#FDF3EF"
    surface = "#382D2E" if dark else "#FFF8F5"
    inset = "#2B2426" if dark else "#FFFFFF"
    text = "#F4E7DF" if dark else "#4A352F"
    muted = "#C5A99E" if dark else "#8C6D62"
    border = "#76534A" if dark else "#E4BBA9"
    style = f"""
QFrame#mappingFrame {{
    background: {surface}; border: 1px solid {border}; border-radius: 16px; padding: 12px;
}}
QLabel#dialogTitle {{ color: {text}; font-size: 19px; font-weight: 700; padding: 8px; }}
QLabel#dialogSubtitle {{ color: {muted}; font-size: 11px; padding: 3px; }}
QLabel#mappingHeader {{ color: {text}; font-size: 12px; font-weight: 700; padding: 7px; }}
QLabel#mappingLabel {{ color: {text}; font-size: 12px; padding: 5px; }}
QLabel#requiredMappingLabel, QLabel#requiredNote {{ color: #D96E4A; font-weight: 700; padding: 5px; }}
QLabel#autoMappingStatus {{ color: #2E9B70; font-weight: 700; padding: 5px; }}
QLabel#pendingMappingStatus {{ color: #D98A36; font-weight: 700; padding: 5px; }}
QComboBox {{
    background: {inset}; color: {text}; border: 1px solid {border};
    border-bottom: 3px solid #D5A08B; border-radius: 11px;
    padding: 8px 12px; min-height: 23px;
}}
QComboBox:hover {{ border-color: #F28B66; background: {surface}; }}
QComboBox::drop-down {{
    subcontrol-origin: padding; subcontrol-position: left center;
    width: 38px; background: {surface}; border: none;
    border-left: 1px solid {border};
    border-top-left-radius: 10px; border-bottom-left-radius: 10px;
}}
QComboBox::down-arrow {{ image: url("__DROP_DOWN_ICON__"); width: 16px; height: 16px; }}
QComboBox QAbstractItemView {{
    background: {surface}; color: {text}; border: 1px solid {border};
    selection-background-color: #F28B66; selection-color: #FFFFFF; padding: 6px;
}}
QTableWidget#previewTable {{ background: {inset}; border-radius: 12px; }}
QDialog QPushButton {{ min-width: 105px; }}
"""
    return style.replace("__DROP_DOWN_ICON__", (RESOURCE_DIR / "MGP-drop-down.svg").as_posix())


GROUP_ORDER = [
    "موتوری",
    "نیرو محرکه و گیر بکس",
    "برقی و الکترومکانیکی",
    "تریم داخلی",
    "تزئینی و بدنه",
    "جلوبندی",
]


def normalize_key(value):
    text = unicodedata.normalize("NFKC", str(value or ""))
    text = text.replace("ي", "ی").replace("ك", "ک").replace("\u200c", "")
    return "".join(text.split()).casefold()


GROUP_LABELS = {normalize_key(label): label for label in GROUP_ORDER}


def read_group_brands(path):
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        header_row = None
        for row_index, (value,) in enumerate(
            sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 20), min_col=6, max_col=6, values_only=True),
            start=1,
        ):
            if normalize_key(value) == normalize_key("گروه کالایی"):
                header_row = row_index
                break
        if header_row is None:
            raise ValueError("ستون F و سرستون «گروه کالایی» در فایل انتخاب‌شده پیدا نشد.")

        group_brands = {}
        row_count = 0
        for (value,) in sheet.iter_rows(min_row=header_row + 1, min_col=6, max_col=6, values_only=True):
            if value is None or not str(value).strip():
                continue
            brand, separator, group = str(value).strip().rpartition("-")
            if not separator:
                brand, group = "بدون برند", str(value).strip()
            brand = brand.strip() or "بدون برند"
            group = group.strip()
            group = GROUP_LABELS.get(normalize_key(group), group)
            group_brands.setdefault(group, set()).add(brand)
            row_count += 1
        return group_brands, row_count
    finally:
        workbook.close()


def _parse_xml(data):
    for _, (prefix, uri) in ET.iterparse(io.BytesIO(data), events=("start-ns",)):
        if prefix != "xml":
            ET.register_namespace(prefix, uri)
    return ET.fromstring(data)


def _set_inline_string(cell, value):
    for child in list(cell):
        cell.remove(child)
    cell.set("t", "inlineStr")
    inline_string = ET.SubElement(cell, "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}is")
    text = ET.SubElement(inline_string, "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")
    text.text = str(value)


def _filtered_products(path, keywords, selected_groups, selected_brands):
    keyword_keys = [normalize_key(value) for value in keywords if normalize_key(value)]
    group_keys = {normalize_key(value) for value in selected_groups}
    brand_keys = {normalize_key(value) for value in selected_brands}
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        header_row = None
        column_indices = {}
        required_headers = ["کد دستی", "نام کالا", "گروه کالایی", "قیمت(ریال)"]
        for row_index, row in enumerate(
            sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 20), values_only=True),
            start=1,
        ):
            headers = {normalize_key(value): index for index, value in enumerate(row) if value is not None}
            if all(normalize_key(header) in headers for header in required_headers):
                header_row = row_index
                column_indices = {header: headers[normalize_key(header)] for header in required_headers}
                break
        if header_row is None:
            raise ValueError("ستون‌های کد دستی، نام کالا، گروه کالایی و قیمت در فایل پیدا نشدند.")

        products = []
        max_column = max(column_indices.values()) + 1
        for row in sheet.iter_rows(min_row=header_row + 1, max_col=max_column, values_only=True):
            code = row[column_indices["کد دستی"]]
            name = row[column_indices["نام کالا"]]
            price = row[column_indices["قیمت(ریال)"]]
            raw_group = row[column_indices["گروه کالایی"]]
            if code is None and name is None:
                continue

            name = str(name or "").strip()
            if isinstance(code, float) and code.is_integer():
                code = str(int(code))
            else:
                code = str(code or "").strip()
            raw_group = str(raw_group or "").strip()
            brand, separator, group = raw_group.rpartition("-")
            if not separator:
                brand, group = "بدون برند", raw_group
            brand = brand.strip() or "بدون برند"
            group = GROUP_LABELS.get(normalize_key(group.strip()), group.strip())

            if keyword_keys and not any(keyword in normalize_key(name) for keyword in keyword_keys):
                continue
            if group_keys and normalize_key(group) not in group_keys:
                continue
            if brand_keys and normalize_key(brand) not in brand_keys:
                continue
            try:
                numeric_price = int(float(price or 0))
            except (TypeError, ValueError):
                numeric_price = 0
            products.append((code, name, numeric_price))
        return products
    finally:
        workbook.close()


def create_price_list(input_path, output_path, keywords, selected_groups, selected_brands):
    products = _filtered_products(input_path, keywords, selected_groups, selected_brands)
    if not products:
        raise ValueError("هیچ کالایی با فیلترهای انتخاب‌شده پیدا نشد.")

    template_path = RESOURCE_DIR / "MGP-PriceList-Mobile.xlsx"
    if not template_path.exists():
        raise FileNotFoundError("قالب لیست قیمت داخل برنامه پیدا نشد.")
    output_path = Path(output_path)
    file_descriptor, temporary_name = tempfile.mkstemp(
        prefix=f".{output_path.stem}-",
        suffix=".xlsx",
        dir=output_path.parent,
    )
    os.close(file_descriptor)
    temporary_path = Path(temporary_name)
    namespace = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    try:
        with ZipFile(template_path, "r") as template:
            worksheet = _parse_xml(template.read("xl/worksheets/sheet1.xml"))
            sheet_data = worksheet.find(f"{namespace}sheetData")
            rows = list(sheet_data)
            template_row = next(row for row in rows if row.get("r") == "6")
            row_attributes = dict(template_row.attrib)
            base_row_height = float(row_attributes.get("ht", 27.95))
            cell_styles = {
                column: template_row.find(f"{namespace}c[@r='{column}6']").get("s")
                for column in "ABCD"
            }
            original_last_row = max(int(row.get("r")) for row in rows)
            for row in rows:
                if int(row.get("r")) >= 6:
                    sheet_data.remove(row)

            for index, (code, name, price) in enumerate(products, start=1):
                excel_row = index + 5
                attributes = dict(row_attributes)
                attributes["r"] = str(excel_row)
                estimated_lines = max(1, (len(name) + 68) // 68)
                if estimated_lines > 1:
                    attributes["ht"] = str(max(base_row_height, 45 + (estimated_lines - 2) * 19.5))
                    attributes["customHeight"] = "1"
                row = ET.Element(f"{namespace}row", attributes)
                values = [index, code, name, price]
                for column, value in zip("ABCD", values):
                    cell = ET.SubElement(
                        row,
                        f"{namespace}c",
                        {"r": f"{column}{excel_row}", "s": cell_styles[column]},
                    )
                    if column in "BC":
                        _set_inline_string(cell, value)
                    else:
                        number = ET.SubElement(cell, f"{namespace}v")
                        number.text = str(value)
                sheet_data.append(row)

            last_row = len(products) + 5
            worksheet.set("xmlns:xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2")
            worksheet.set("xmlns:xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3")
            worksheet.find(f"{namespace}dimension").set("ref", f"A1:D{last_row}")
            subtitle_cell = worksheet.find(f"{namespace}sheetData/{namespace}row[@r='3']/{namespace}c[@r='A3']")
            _set_inline_string(subtitle_cell, f"لیست قیمت  |  تعداد کالا: {len(products):,}")
            merge_cells = worksheet.find(f"{namespace}mergeCells")
            contact_merge = f"A{original_last_row}:D{original_last_row}"
            for merge_cell in list(merge_cells):
                if merge_cell.get("ref") == contact_merge:
                    merge_cells.remove(merge_cell)
            merge_cells.set("count", str(len(merge_cells)))

            workbook = _parse_xml(template.read("xl/workbook.xml"))
            for defined_name in workbook.findall(f"{namespace}definedNames/{namespace}definedName"):
                if defined_name.get("name") == "_xlnm.Print_Area":
                    defined_name.text = f"'لیست قیمت'!$A$1:$D${last_row}"

            table = _parse_xml(template.read("xl/tables/table1.xml"))
            table_reference = f"A5:D{last_row}"
            table.set("ref", table_reference)
            auto_filter = table.find(f"{namespace}autoFilter")
            if auto_filter is not None:
                auto_filter.set("ref", table_reference)
            sort_state = table.find(f"{namespace}sortState")
            if sort_state is not None:
                sort_state.set("ref", f"A6:D{last_row}")
                for sort_condition in sort_state.findall(f"{namespace}sortCondition"):
                    sort_condition.set("ref", f"C5:C{last_row}")

            replacements = {
                "xl/worksheets/sheet1.xml": ET.tostring(worksheet, encoding="utf-8", xml_declaration=True),
                "xl/workbook.xml": ET.tostring(workbook, encoding="utf-8", xml_declaration=True),
                "xl/tables/table1.xml": ET.tostring(table, encoding="utf-8", xml_declaration=True),
            }
            with ZipFile(temporary_path, "w") as output:
                for item in template.infolist():
                    output.writestr(item, replacements.get(item.filename, template.read(item.filename)))
        os.replace(temporary_path, output_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()
    return len(products)


class SoftCard(QFrame):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("softCard")
        shadow = QGraphicsDropShadowEffect(self)
        shadow.setBlurRadius(30)
        shadow.setOffset(0, 8)
        shadow.setColor(QColor(177, 119, 98, 48))
        self.setGraphicsEffect(shadow)


class FilterListWidget(QListWidget):
    def wheelEvent(self, event):
        scrollbar = self.verticalScrollBar()
        if scrollbar.maximum() > 0:
            steps = int(event.angleDelta().y() / 120)
            scrollbar.setValue(scrollbar.value() - steps * scrollbar.singleStep() * 3)
            event.accept()
            return
        super().wheelEvent(event)


def load_inventory_manager():
    path = RESOURCE_DIR / "inventory_app-ok.py"
    spec = importlib.util.spec_from_file_location("inventory_app_ok", path)
    if spec is None or spec.loader is None:
        raise RuntimeError("فایل inventory_app-ok.py قابل بارگذاری نیست.")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class InventoryPreviewWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self._updating_checks = False
        self.input_path = None
        self.group_brands = {}
        self.checked_brands = set()
        self.dark_mode = False
        self.setWindowTitle("مدیریت موجودی و ساخت لیست قیمت MGP")
        self.setMinimumSize(720, 480)
        available = QApplication.primaryScreen().availableGeometry()
        self.resize(
            min(1320, max(720, available.width() - 40)),
            min(900, max(480, available.height() - 40)),
        )
        self.move(available.center() - self.rect().center())
        icon_path = RESOURCE_DIR / "MGP-App-Icon.png"
        if icon_path.exists():
            self.setWindowIcon(QIcon(str(icon_path)))

        self.tabs = QTabWidget()
        self.tabs.setObjectName("mainTabs")
        self.setCentralWidget(self.tabs)
        filter_page = QWidget()
        filter_page.setObjectName("centralWidget")
        root = QVBoxLayout(filter_page)
        root.setContentsMargins(28, 18, 28, 24)
        root.setSpacing(18)

        root.addWidget(self._build_header())
        root.addWidget(self._build_file_card())

        body = QHBoxLayout()
        body.setDirection(QBoxLayout.LeftToRight)
        body.setSpacing(18)
        body.addWidget(self._build_keyword_card(), 4)
        body.addWidget(self._build_group_card(), 6)
        root.addLayout(body, 1)
        root.addWidget(self._build_action_card())

        filter_scroll = QScrollArea()
        filter_scroll.setObjectName("filterScrollArea")
        filter_scroll.setWidgetResizable(True)
        filter_scroll.setFrameShape(QFrame.NoFrame)
        filter_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        filter_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        filter_scroll.setMinimumSize(0, 0)
        filter_scroll.viewport().setAutoFillBackground(False)
        filter_scroll.setWidget(filter_page)
        self.filter_scroll = filter_scroll
        self.tabs.addTab(filter_scroll, "ساخت لیست قیمت")

        self.manager_module = load_inventory_manager()
        self.manager_module.BUTTON_STYLE = ""
        self.manager_module.MAIN_STYLE = manager_style(False)
        self.manager_module.DIALOG_STYLE = manager_style(False)
        self.manager_tab = self.manager_module.MainWindow()
        self.manager_tab.setMinimumSize(0, 0)
        self.manager_tab.table.setStyleSheet("")
        for panel in self.manager_tab.findChildren(QFrame, "buttonPanel"):
            panel.setStyleSheet("")
        for label in self.manager_tab.findChildren(QLabel):
            if label.text() == "جستجو:":
                label.setStyleSheet("")
        self.tabs.addTab(self.manager_tab, "مدیریت موجودی")

        self.theme_toggle = QPushButton("تم تیره")
        self.theme_toggle.setObjectName("themeToggleButton")
        self.theme_toggle.setCheckable(True)
        self.theme_toggle.setCursor(Qt.PointingHandCursor)
        self.theme_toggle.clicked.connect(self._toggle_theme)
        self.tabs.setCornerWidget(self.theme_toggle, Qt.TopLeftCorner)
        self._update_summary()
        QApplication.instance().installEventFilter(self)

    def _build_header(self):
        card = SoftCard()
        card.setFixedHeight(108)
        layout = QHBoxLayout(card)
        layout.setDirection(QBoxLayout.LeftToRight)
        layout.setContentsMargins(24, 16, 24, 16)
        layout.setSpacing(18)

        text_box = QVBoxLayout()
        text_box.setSpacing(4)
        title = QLabel("سازنده لیست قیمت MGP")
        title.setObjectName("titleLabel")
        subtitle = QLabel("فایل موجودی را انتخاب کنید، کالاها را فیلتر کنید و خروجی حرفه‌ای بسازید")
        subtitle.setObjectName("subtitleLabel")
        text_box.addWidget(title)
        text_box.addWidget(subtitle)
        layout.addLayout(text_box)
        layout.addStretch(1)

        preview_badge = QLabel("فیلتر و خروجی")
        preview_badge.setObjectName("stepBadge")
        preview_badge.setAlignment(Qt.AlignCenter)
        layout.addWidget(preview_badge)

        logo = QLabel()
        logo.setObjectName("logoLabel")
        logo.setFixedSize(72, 72)
        logo.setAlignment(Qt.AlignCenter)
        logo_path = RESOURCE_DIR / "MGP.png"
        if logo_path.exists():
            logo.setPixmap(QPixmap(str(logo_path)).scaled(56, 56, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        else:
            logo.setText("MGP")
        layout.addWidget(logo)
        return card

    def _build_file_card(self):
        card = SoftCard()
        layout = QVBoxLayout(card)
        layout.setContentsMargins(22, 18, 22, 20)
        layout.setSpacing(12)

        title_row = QHBoxLayout()
        title_row.setDirection(QBoxLayout.LeftToRight)
        badge = QLabel("مرحله ۱")
        badge.setObjectName("stepBadge")
        title = QLabel("فایل موجودی")
        title.setObjectName("sectionTitle")
        title_row.addWidget(badge)
        title_row.addWidget(title)
        title_row.addStretch(1)
        layout.addLayout(title_row)

        file_row = QHBoxLayout()
        file_row.setDirection(QBoxLayout.LeftToRight)
        file_row.setSpacing(12)
        self.file_value = QLabel("فایلی انتخاب نشده است")
        self.file_value.setObjectName("fileValue")
        self.file_value.setMinimumHeight(46)
        self.file_value.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        browse = QPushButton("انتخاب فایل موجودی")
        browse.setObjectName("browseButton")
        browse.setMinimumHeight(46)
        browse.setCursor(Qt.PointingHandCursor)
        browse.clicked.connect(self._choose_file)
        file_row.addWidget(self.file_value, 1)
        file_row.addWidget(browse)
        layout.addLayout(file_row)

        name_row = QHBoxLayout()
        name_row.setDirection(QBoxLayout.LeftToRight)
        name_row.setSpacing(12)
        name_label = QLabel("نام فایل خروجی")
        name_label.setObjectName("hintLabel")
        self.output_name_input = QLineEdit()
        self.output_name_input.setObjectName("outputNameInput")
        self.output_name_input.setText("MGP-PriceList")
        self.output_name_input.setPlaceholderText("نام دلخواه فایل اکسل...")
        self.output_name_input.setClearButtonEnabled(True)
        name_row.addWidget(name_label)
        name_row.addWidget(self.output_name_input, 1)
        layout.addLayout(name_row)
        return card

    def _build_keyword_card(self):
        card = SoftCard()
        layout = QVBoxLayout(card)
        layout.setContentsMargins(22, 20, 22, 20)
        layout.setSpacing(12)

        title_row = QHBoxLayout()
        title_row.setDirection(QBoxLayout.LeftToRight)
        badge = QLabel("فیلتر ۱")
        badge.setObjectName("stepBadge")
        title = QLabel("عبارت‌های شرح کالا")
        title.setObjectName("sectionTitle")
        title_row.addWidget(badge)
        title_row.addWidget(title)
        title_row.addStretch(1)
        layout.addLayout(title_row)

        hint = QLabel("هر عبارت را در یک خط بنویسید؛ کالای دارای هر یک از عبارت‌ها انتخاب می‌شود.")
        hint.setObjectName("hintLabel")
        hint.setWordWrap(True)
        layout.addWidget(hint)

        self.keyword_input = QTextEdit()
        self.keyword_input.setObjectName("keywordInput")
        self.keyword_input.setMinimumHeight(120)
        self.keyword_input.setPlainText("")
        self.keyword_input.setPlaceholderText("مثلاً: پراید، تیبا، ساینا")
        self.keyword_input.textChanged.connect(self._update_summary)
        layout.addWidget(self.keyword_input, 1)

        example = QLabel("نمونه: برای قطعات لوله‌ای می‌توانید «شیلنگ» و «نوار» را در دو خط بنویسید.")
        example.setObjectName("hintLabel")
        example.setWordWrap(True)
        layout.addWidget(example)
        return card

    def _build_group_card(self):
        card = SoftCard()
        layout = QVBoxLayout(card)
        layout.setContentsMargins(22, 20, 22, 20)
        layout.setSpacing(12)

        title_row = QHBoxLayout()
        title_row.setDirection(QBoxLayout.LeftToRight)
        badge = QLabel("فیلتر ۲")
        badge.setObjectName("stepBadge")
        title = QLabel("گروه کالایی و برند")
        title.setObjectName("sectionTitle")
        title_row.addWidget(badge)
        title_row.addWidget(title)
        title_row.addStretch(1)
        layout.addLayout(title_row)

        hint = QLabel("تیک گروه یعنی همه برندهای آن؛ برای محدودکردن بیشتر، برند را در ستون دیگر انتخاب کنید.")
        hint.setObjectName("hintLabel")
        hint.setWordWrap(True)
        layout.addWidget(hint)

        columns = QHBoxLayout()
        columns.setDirection(QBoxLayout.LeftToRight)
        columns.setSpacing(12)

        group_column = QVBoxLayout()
        group_header = QHBoxLayout()
        group_header.setDirection(QBoxLayout.LeftToRight)
        group_title = QLabel("گروه اصلی")
        group_title.setObjectName("sectionTitle")
        select_groups = QPushButton("همه")
        select_groups.setObjectName("selectAllGroupsButton")
        select_groups.setCursor(Qt.PointingHandCursor)
        select_groups.clicked.connect(self._select_all_groups)
        clear_groups = QPushButton("پاک کردن")
        clear_groups.setObjectName("clearGroupsButton")
        clear_groups.setCursor(Qt.PointingHandCursor)
        clear_groups.clicked.connect(self._clear_group_filter)
        group_header.addWidget(group_title)
        group_header.addStretch(1)
        group_header.addWidget(clear_groups)
        group_header.addWidget(select_groups)
        group_column.addLayout(group_header)
        self.group_search = QLineEdit()
        self.group_search.setObjectName("groupSearch")
        self.group_search.setPlaceholderText("جست‌وجوی گروه...")
        self.group_search.setClearButtonEnabled(True)
        self.group_search.textChanged.connect(self._filter_group_items)
        group_column.addWidget(self.group_search)
        self.group_list = FilterListWidget()
        self.group_list.setObjectName("groupList")
        self.group_list.setMinimumHeight(160)
        self.group_list.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.group_list.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOn)
        self.group_list.verticalScrollBar().setSingleStep(32)
        self.group_list.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.group_list.itemChanged.connect(self._handle_group_change)
        group_column.addWidget(self.group_list, 1)
        columns.addLayout(group_column, 1)

        brand_column = QVBoxLayout()
        brand_header = QHBoxLayout()
        brand_header.setDirection(QBoxLayout.LeftToRight)
        brand_title = QLabel("برند")
        brand_title.setObjectName("sectionTitle")
        select_brands = QPushButton("همه")
        select_brands.setObjectName("selectAllBrandsButton")
        select_brands.setCursor(Qt.PointingHandCursor)
        select_brands.clicked.connect(self._select_all_brands)
        clear_brands = QPushButton("پاک کردن")
        clear_brands.setObjectName("clearBrandsButton")
        clear_brands.setCursor(Qt.PointingHandCursor)
        clear_brands.clicked.connect(self._clear_brand_filter)
        brand_header.addWidget(brand_title)
        brand_header.addStretch(1)
        brand_header.addWidget(clear_brands)
        brand_header.addWidget(select_brands)
        brand_column.addLayout(brand_header)
        self.brand_search = QLineEdit()
        self.brand_search.setObjectName("brandSearch")
        self.brand_search.setPlaceholderText("جست‌وجوی برند...")
        self.brand_search.setClearButtonEnabled(True)
        self.brand_search.textChanged.connect(self._filter_brand_items)
        brand_column.addWidget(self.brand_search)
        self.brand_list = FilterListWidget()
        self.brand_list.setObjectName("brandList")
        self.brand_list.setMinimumHeight(160)
        self.brand_list.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.brand_list.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOn)
        self.brand_list.verticalScrollBar().setSingleStep(32)
        self.brand_list.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.brand_list.itemChanged.connect(self._handle_brand_change)
        brand_column.addWidget(self.brand_list, 1)
        columns.addLayout(brand_column, 1)

        layout.addLayout(columns, 1)
        self._show_filter_placeholder()
        return card

    def _build_action_card(self):
        card = SoftCard()
        layout = QHBoxLayout(card)
        layout.setDirection(QBoxLayout.LeftToRight)
        layout.setContentsMargins(22, 16, 22, 16)
        layout.setSpacing(12)

        self.summary_label = QLabel()
        self.summary_label.setObjectName("sectionTitle")
        layout.addWidget(self.summary_label)
        layout.addStretch(1)

        clear = QPushButton("پاک‌کردن فیلترها")
        clear.setObjectName("clearButton")
        clear.setCursor(Qt.PointingHandCursor)
        clear.clicked.connect(self._clear_filters)
        layout.addWidget(clear)

        generate = QPushButton("ساخت فایل اکسل")
        generate.setObjectName("primaryButton")
        generate.setCursor(Qt.PointingHandCursor)
        generate.clicked.connect(self._generate_price_list)
        shadow = QGraphicsDropShadowEffect(generate)
        shadow.setBlurRadius(22)
        shadow.setOffset(0, 6)
        shadow.setColor(QColor(232, 122, 84, 85))
        generate.setGraphicsEffect(shadow)
        layout.addWidget(generate)
        return card

    def eventFilter(self, watched, event):
        if (
            event.type() == QEvent.Show
            and hasattr(self, "manager_module")
            and isinstance(watched, self.manager_module.ColumnMappingDialog)
        ):
            self._style_mapping_dialog(watched)
        return super().eventFilter(watched, event)

    def _style_mapping_dialog(self, dialog):
        dialog.setMinimumSize(980, 700)
        dialog.resize(1020, 740)
        dialog.setWindowIcon(self.windowIcon())
        dialog.setStyleSheet(manager_style(self.dark_mode) + mapping_dialog_style(self.dark_mode))
        dialog.layout().setSpacing(12)
        dialog.layout().setContentsMargins(24, 18, 24, 20)

        for frame in dialog.findChildren(QFrame):
            if frame.metaObject().className() == "QFrame":
                frame.setObjectName("mappingFrame")
                frame.setStyleSheet("")
        for label in dialog.findChildren(QLabel):
            text = label.text()
            previous_style = label.styleSheet()
            if text.startswith("فایل:"):
                label.setObjectName("dialogSubtitle")
            elif text in {"فیلد", "ستون انتخاب شده", "وضعیت"}:
                label.setObjectName("mappingHeader")
            elif text == "خودکار":
                label.setObjectName("autoMappingStatus")
            elif text == "انتخاب کنید":
                label.setObjectName("pendingMappingStatus")
            elif text.startswith("*"):
                label.setObjectName("requiredNote")
            elif "#c0392b" in previous_style:
                label.setObjectName("requiredMappingLabel")
            label.setStyleSheet("")
        for combo in dialog.combos.values():
            combo.setMinimumHeight(43)
            combo.view().setMinimumWidth(300)
        grid = dialog.findChild(QGridLayout)
        if grid is not None:
            grid.setHorizontalSpacing(16)
            grid.setVerticalSpacing(10)
            grid.setColumnMinimumWidth(0, 145)
            grid.setColumnMinimumWidth(1, 370)
            grid.setColumnMinimumWidth(2, 100)
            grid.setColumnStretch(1, 1)
        dialog.preview_table.setAlternatingRowColors(True)
        dialog.preview_table.setMaximumHeight(235)
        dialog.preview_table.verticalHeader().setDefaultSectionSize(28)
        for button in dialog.findChildren(QPushButton):
            button.setStyleSheet("")
            if button.text() == "تایید":
                button.setObjectName("primaryButton")
            elif button.text() == "انصراف":
                button.setObjectName("quietButton")

    def _toggle_theme(self, checked):
        self.dark_mode = bool(checked)
        QApplication.instance().setStyleSheet(DARK_STYLE if self.dark_mode else APP_STYLE)
        themed_manager_style = manager_style(self.dark_mode)
        self.manager_module.MAIN_STYLE = themed_manager_style
        self.manager_module.DIALOG_STYLE = themed_manager_style
        self.manager_tab.setStyleSheet(themed_manager_style)
        for dialog in self.manager_tab.findChildren(self.manager_module.ColumnMappingDialog):
            self._style_mapping_dialog(dialog)
        self.theme_toggle.setText("تم روشن" if self.dark_mode else "تم تیره")

    def _choose_file(self):
        filename, _ = QFileDialog.getOpenFileName(
            self,
            "انتخاب فایل موجودی",
            str(BASE_DIR),
            "فایل‌های اکسل (*.xlsx *.xlsm)",
        )
        if filename:
            self._load_inventory_file(Path(filename))

    def _load_inventory_file(self, path):
        try:
            group_brands, row_count = read_group_brands(path)
        except Exception as error:
            QMessageBox.critical(self, "خطا در خواندن فایل", str(error))
            return False

        self.input_path = path
        self.group_brands = group_brands
        self.checked_brands.clear()
        self.group_search.clear()
        self.brand_search.clear()
        self.file_value.setText(f"{path.name}  ·  {row_count:,} ردیف")
        self.file_value.setToolTip(str(path))

        ordered_groups = sorted(
            group_brands,
            key=lambda group: (
                GROUP_ORDER.index(group) if group in GROUP_ORDER else len(GROUP_ORDER),
                normalize_key(group),
            ),
        )
        self._updating_checks = True
        self.group_list.clear()
        for group in ordered_groups:
            item = QListWidgetItem(group)
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Unchecked)
            self.group_list.addItem(item)
        self._updating_checks = False
        self._refresh_brands()
        return True

    def _show_filter_placeholder(self):
        for widget in (self.group_list, self.brand_list):
            widget.clear()
            item = QListWidgetItem("پس از انتخاب فایل ساخته می‌شود")
            item.setFlags(Qt.NoItemFlags)
            widget.addItem(item)

    def _selected_groups(self):
        return [
            self.group_list.item(index).text()
            for index in range(self.group_list.count())
            if self.group_list.item(index).checkState() == Qt.Checked
        ]

    def _refresh_brands(self):
        selected_groups = self._selected_groups()
        if selected_groups:
            available_brands = set()
            for group in selected_groups:
                available_brands.update(self.group_brands.get(group, set()))
        else:
            available_brands = set().union(*self.group_brands.values()) if self.group_brands else set()
        self.checked_brands.intersection_update(available_brands)

        self._updating_checks = True
        self.brand_list.clear()
        for brand in sorted(available_brands, key=normalize_key):
            item = QListWidgetItem(brand)
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Checked if brand in self.checked_brands else Qt.Unchecked)
            self.brand_list.addItem(item)
        self._updating_checks = False
        self._filter_brand_items()
        self._update_summary()

    def _filter_group_items(self):
        query = normalize_key(self.group_search.text())
        for index in range(self.group_list.count()):
            item = self.group_list.item(index)
            item.setHidden(bool(query) and query not in normalize_key(item.text()))

    def _filter_brand_items(self):
        query = normalize_key(self.brand_search.text())
        for index in range(self.brand_list.count()):
            item = self.brand_list.item(index)
            item.setHidden(bool(query) and query not in normalize_key(item.text()))

    def _handle_group_change(self, item):
        if not self._updating_checks:
            self._refresh_brands()

    def _handle_brand_change(self, item):
        if self._updating_checks:
            return
        if item.checkState() == Qt.Checked:
            self.checked_brands.add(item.text())
        else:
            self.checked_brands.discard(item.text())
        self._update_summary()

    def _select_all_groups(self):
        self._updating_checks = True
        for index in range(self.group_list.count()):
            item = self.group_list.item(index)
            if not item.isHidden() and item.flags() & Qt.ItemIsUserCheckable:
                item.setCheckState(Qt.Checked)
        self._updating_checks = False
        self._refresh_brands()

    def _select_all_brands(self):
        self._updating_checks = True
        for index in range(self.brand_list.count()):
            item = self.brand_list.item(index)
            if not item.isHidden() and item.flags() & Qt.ItemIsUserCheckable:
                item.setCheckState(Qt.Checked)
                self.checked_brands.add(item.text())
        self._updating_checks = False
        self._update_summary()

    def _clear_group_filter(self):
        self.group_search.clear()
        self._updating_checks = True
        for index in range(self.group_list.count()):
            self.group_list.item(index).setCheckState(Qt.Unchecked)
        self._updating_checks = False
        self._refresh_brands()

    def _clear_brand_filter(self):
        self.brand_search.clear()
        self.checked_brands.clear()
        self._updating_checks = True
        for index in range(self.brand_list.count()):
            self.brand_list.item(index).setCheckState(Qt.Unchecked)
        self._updating_checks = False
        self._update_summary()

    def _clear_filters(self):
        self.keyword_input.clear()
        self.group_search.clear()
        self.brand_search.clear()
        self.checked_brands.clear()
        self._updating_checks = True
        for index in range(self.group_list.count()):
            self.group_list.item(index).setCheckState(Qt.Unchecked)
        self._updating_checks = False
        self._refresh_brands()

    def _update_summary(self):
        keywords = [line.strip() for line in self.keyword_input.toPlainText().splitlines() if line.strip()]
        self.summary_label.setText(
            f"{len(keywords)} عبارت  ·  {len(self._selected_groups())} گروه  ·  {len(self.checked_brands)} برند"
        )

    def _generate_price_list(self):
        if self.input_path is None:
            QMessageBox.warning(self, "فایل موجودی", "ابتدا فایل موجودی را انتخاب کنید.")
            return
        output_name = self.output_name_input.text().strip()
        if output_name.lower().endswith(".xlsx"):
            output_name = output_name[:-5].strip()
        if not output_name:
            QMessageBox.warning(self, "نام فایل", "نام فایل خروجی را وارد کنید.")
            return
        if any(character in output_name for character in '<>:"/\\|?*'):
            QMessageBox.warning(self, "نام فایل", "نام فایل شامل نویسه‌های غیرمجاز ویندوز است.")
            return

        filename, _ = QFileDialog.getSaveFileName(
            self,
            "ذخیره لیست قیمت",
            str(BASE_DIR / f"{output_name}.xlsx"),
            "فایل اکسل (*.xlsx)",
        )
        if not filename:
            return
        keywords = [line.strip() for line in self.keyword_input.toPlainText().splitlines() if line.strip()]
        try:
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                count = create_price_list(
                    self.input_path,
                    Path(filename),
                    keywords,
                    self._selected_groups(),
                    self.checked_brands,
                )
            finally:
                QApplication.restoreOverrideCursor()
        except Exception as error:
            QMessageBox.critical(self, "خطا در ساخت لیست قیمت", str(error))
            return
        QMessageBox.information(
            self,
            "لیست قیمت ساخته شد",
            f"تعداد کالاها: {count:,}\n\nفایل ذخیره شد:\n{filename}",
        )


def main():
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    app.setLayoutDirection(Qt.RightToLeft)
    app.setFont(QFont("Tahoma", 10))
    app.setStyleSheet(APP_STYLE)
    icon_path = RESOURCE_DIR / "MGP-App-Icon.png"
    if icon_path.exists():
        app.setWindowIcon(QIcon(str(icon_path)))
    window = InventoryPreviewWindow()
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
