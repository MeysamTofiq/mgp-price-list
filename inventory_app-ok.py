# -*- coding: utf-8 -*-
"""
مدیریت موجودی پویا
تشخیص خودکار ستون‌ها از روی نام هدرها
"""

import sys
import os
import shutil
from datetime import datetime
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QTableWidget, QTableWidgetItem, QHeaderView,
    QFileDialog, QDialog, QComboBox, QGridLayout, QMessageBox,
    QLineEdit, QFrame, QAbstractItemView, QSpinBox, QInputDialog
)
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QFont, QColor
import openpyxl


# ============================================================
# نقشه ستون‌ها - تشخیص خودکار
# ============================================================

COLUMN_MAP = {
    "code": ["کد"],
    "manual_code": ["کد دستی"],
    "name": ["نام کالا"],
    "group": ["گروه کالا", "گروه کالایی"],
    "price": ["خرده", "قیمت", "قیمت خرید"],
    "inventory": ["موجودی جز", "موجودی"],
    "total_inventory": ["موجودی کل"],
    "unit": ["واحد", "واحد شمارش"],
    "qty_per_carton": ["تعداد در کارتن"],
    "row_num": ["ردیف"],
}


def find_header_row(all_rows):
    """پیدا کردن ردیف هدر (ردیفی که حداقل 3 تا از نام‌های شناخته شده رو داره)"""
    known_names = set()
    for names in COLUMN_MAP.values():
        known_names.update(names)

    for i, row in enumerate(all_rows):
        non_empty = [str(c).strip() for c in row if c is not None and str(c).strip()]
        matches = sum(1 for c in non_empty if c in known_names)
        if matches >= 3:
            return i
    return 0


def auto_map_columns(headers):
        """تشخیص خودکار ستون‌ها از روی نام هدرها"""
        mapping = {}
        header_lower = [str(h).strip() if h else "" for h in headers]

        for field_key, possible_names in COLUMN_MAP.items():
            for i, h in enumerate(header_lower):
                if h in possible_names:
                    mapping[field_key] = i
                    break
        return mapping


# ============================================================
# استایل‌ها
# ============================================================

MAIN_STYLE = """
QMainWindow { background-color: #f0f2f5; }
QLabel#titleLabel {
    font-size: 20px; font-weight: bold; color: #1a1a2e; padding: 5px;
}
QLabel#statusLabel {
    font-size: 12px; color: #555; padding: 5px;
}
QTableWidget {
    background-color: white; gridline-color: #ddd;
    border: 1px solid #ccc; border-radius: 5px;
    font-size: 11px; selection-background-color: #cce5ff;
}
QTableWidget::item { padding: 4px 8px; }
QHeaderView::section {
    background-color: #2c3e50; color: white;
    padding: 8px; border: none; font-weight: bold; font-size: 11px;
}
QLineEdit {
    padding: 8px 12px; border: 2px solid #ddd; border-radius: 8px;
    font-size: 13px; background: white;
}
QLineEdit:focus { border: 2px solid #3498db; }
QLineEdit#searchBox { min-width: 250px; }
QFrame#buttonPanel {
    background-color: white; border-radius: 10px; padding: 10px;
}
"""

BUTTON_STYLE = """
QPushButton {{
    background-color: {color}; color: white; border: none;
    border-radius: 15px; padding: 12px 18px;
    font-size: 12px; font-weight: bold; min-height: 20px;
}}
QPushButton:hover {{ background-color: {hover}; }}
QPushButton:pressed {{ background-color: {pressed}; }}
QPushButton:disabled {{ background-color: #bdc3c7; color: #7f8c8d; }}
"""

DIALOG_STYLE = """
QDialog { background-color: #f5f6fa; }
QLabel#dialogTitle {
    font-size: 16px; font-weight: bold; color: #2c3e50;
}
QLabel#mappingLabel {
    font-size: 12px; font-weight: bold; color: #34495e; padding: 3px;
}
QTableWidget#previewTable {
    background-color: white; gridline-color: #ddd;
    border: 1px solid #ccc; border-radius: 5px; font-size: 10px;
}
QTableWidget#previewTable::item { padding: 3px 6px; }
"""


def make_button(text, color, hover, pressed, on_click=None, enabled=True):
    btn = QPushButton(text)
    btn.setStyleSheet(BUTTON_STYLE.format(color=color, hover=hover, pressed=pressed))
    btn.setCursor(Qt.PointingHandCursor)
    btn.setMinimumHeight(45)
    if on_click:
        btn.clicked.connect(on_click)
    btn.setEnabled(enabled)
    return btn


# ============================================================
# دیالوگ تایید ستون‌ها (تشخیص خودکار)
# ============================================================

class ColumnMappingDialog(QDialog):
    FIELDS = [
        ("code", "کد کالا", True),
        ("manual_code", "کد دستی", False),
        ("name", "نام کالا", True),
        ("group", "گروه کالایی", False),
        ("price", "قیمت (خرده)", False),
        ("inventory", "موجودی جز", False),
    ]

    def __init__(self, file_path, parent=None, title="انتخاب ستون‌ها"):
        super().__init__(parent)
        self.file_path = file_path
        self.headers = []
        self.mappings = {}
        self.result_data = None
        self.wb_data = None
        self.all_rows = []

        self.setWindowTitle(title)
        self.setMinimumSize(900, 650)
        self.setStyleSheet(DIALOG_STYLE)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)

        self._load_excel()
        if not self.headers:
            QMessageBox.critical(self, "خطا", "ستونی در فایل پیدا نشد!")
            self.reject()
            return
        self._build_ui()

    def _load_excel(self):
        try:
            self.wb_data = openpyxl.load_workbook(self.file_path, read_only=True, data_only=True)
            ws = self.wb_data.active
            self.all_rows = list(ws.iter_rows(values_only=True))
            if not self.all_rows:
                return

            header_idx = find_header_row(self.all_rows)
            self.headers = [str(c).strip() if c is not None else f"ستون_{i+1}"
                           for i, c in enumerate(self.all_rows[header_idx])]
            self.header_idx = header_idx
            self.start_idx = header_idx + 1

        except Exception as e:
            QMessageBox.critical(self, "خطا", f"خطا در خواندن فایل:\n{e}")
            self.wb_data = None

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(10)
        layout.setContentsMargins(20, 15, 20, 15)

        title = QLabel("ستون‌ها رو تایید کنید (خودکار تشخیص داده شد)")
        title.setObjectName("dialogTitle")
        title.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)

        fname = os.path.basename(self.file_path)
        flbl = QLabel(f"فایل: {fname}")
        flbl.setStyleSheet("color: #7f8c8d; font-size: 11px;")
        flbl.setAlignment(Qt.AlignCenter)
        layout.addWidget(flbl)

        # تشخیص خودکار
        auto_mapped = auto_map_columns(self.headers)

        # گرید مپ کردن
        map_frame = QFrame()
        map_frame.setStyleSheet("QFrame { background: white; border-radius: 8px; padding: 10px; }")
        map_layout = QGridLayout(map_frame)
        map_layout.setSpacing(8)

        # هدر جدول
        map_layout.addWidget(QLabel("فیلد"), 0, 0)
        map_layout.addWidget(QLabel("ستون انتخاب شده"), 0, 1)
        map_layout.addWidget(QLabel("وضعیت"), 0, 2)

        self.combos = {}
        for i, (field_key, field_label, required) in enumerate(self.FIELDS):
            lbl = QLabel(field_label + (" *" if required else ""))
            lbl.setObjectName("mappingLabel")
            if required:
                lbl.setStyleSheet("font-weight: bold; color: #c0392b; padding: 3px;")

            combo = QComboBox()
            combo.addItem("-- رد نشان --")
            combo.addItems(self.headers)

            # انتخاب خودکار
            if field_key in auto_mapped:
                auto_idx = auto_mapped[field_key] + 1  # +1 for "-- Skip --"
                combo.setCurrentIndex(auto_idx)

            self.combos[field_key] = combo

            # وضعیت
            status = QLabel()
            if field_key in auto_mapped:
                status.setText("خودکار")
                status.setStyleSheet("color: #27ae60; font-weight: bold; font-size: 11px;")
            else:
                status.setText("انتخاب کنید")
                status.setStyleSheet("color: #e67e22; font-size: 11px;")

            map_layout.addWidget(lbl, i + 1, 0)
            map_layout.addWidget(combo, i + 1, 1)
            map_layout.addWidget(status, i + 1, 2)

        # نکته
        note = QLabel("* فیلدهای ستاره‌دار اجباری هستند")
        note.setStyleSheet("color: #e74c3c; font-size: 10px;")
        map_layout.addWidget(note, len(self.FIELDS) + 1, 0, 1, 3)

        layout.addWidget(map_frame)

        # جدول پیش‌نمایش
        preview_label = QLabel("پیش‌نمایش داده‌ها:")
        preview_label.setObjectName("mappingLabel")
        layout.addWidget(preview_label)

        self.preview_table = QTableWidget()
        self.preview_table.setObjectName("previewTable")
        self.preview_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.preview_table.setSelectionBehavior(QAbstractItemView.SelectColumns)

        preview_data = []
        for row in self.all_rows[self.start_idx:self.start_idx + 15]:
            vals = [str(c)[:40] if c is not None else "" for c in row]
            preview_data.append(vals)

        self.preview_table.setColumnCount(len(self.headers))
        self.preview_table.setRowCount(len(preview_data))
        self.preview_table.setHorizontalHeaderLabels(self.headers)

        for r in range(len(preview_data)):
            for c in range(len(self.headers)):
                val = preview_data[r][c] if c < len(preview_data[r]) else ""
                item = QTableWidgetItem(val)
                item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.preview_table.setItem(r, c, item)

        self.preview_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.preview_table.setMaximumHeight(220)
        layout.addWidget(self.preview_table)

        # دکمه‌ها
        btn_layout = QHBoxLayout()
        btn_layout.addStretch()
        cancel_btn = make_button("انصراف", "#e74c3c", "#c0392b", "#a93226", self.reject)
        btn_layout.addWidget(cancel_btn)
        ok_btn = make_button("تایید", "#27ae60", "#229954", "#1e8449", self._on_confirm)
        btn_layout.addWidget(ok_btn)
        layout.addLayout(btn_layout)

    def _on_confirm(self):
        self.mappings = {}
        for field_key, combo in self.combos.items():
            idx = combo.currentIndex()
            if idx > 0:
                self.mappings[field_key] = idx - 1

        if "code" not in self.mappings and "manual_code" not in self.mappings:
            QMessageBox.warning(self, "هشدار", "حداقل یکی از فیلدهای کد کالا یا کد دستی رو مشخص کنید!")
            return
        if "name" not in self.mappings:
            QMessageBox.warning(self, "هشدار", "ستون نام کالا رو مشخص کنید!")
            return

        try:
            self.result_data = []
            for row in self.all_rows[self.start_idx:]:
                item = {}
                for field_key, col_idx in self.mappings.items():
                    val = row[col_idx] if col_idx < len(row) else None
                    item[field_key] = str(val).strip() if val is not None else ""

                # کد اصلی: اولویت با کد، بعد کد دستی
                code = item.get("code", "")
                manual = item.get("manual_code", "")
                main_code = code if code else manual
                if not main_code or main_code == "0":
                    continue

                item["main_code"] = main_code
                self.result_data.append(item)

            self.wb_data.close()
            self.accept()

        except Exception as e:
            QMessageBox.critical(self, "خطا", f"خطا در خواندن داده‌ها:\n{e}")


# ============================================================
# پنجره اصلی
# ============================================================

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("مدیریت موجودی پویا")
        self.setMinimumSize(1300, 700)
        self.setStyleSheet(MAIN_STYLE)

        self.ref_data = []
        self.warehouse_data = []
        self.warehouse_names = []
        self.current_filter = ""
        self.last_save_path = ""

        self._build_ui()

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)
        main_layout.setSpacing(8)
        main_layout.setContentsMargins(15, 8, 15, 8)

        title = QLabel("مدیریت موجودی پویا")
        title.setObjectName("titleLabel")
        title.setAlignment(Qt.AlignCenter)
        main_layout.addWidget(title)

        # پنل دکمه‌ها
        btn_panel = QFrame()
        btn_panel.setObjectName("buttonPanel")
        btn_panel.setStyleSheet("QFrame#buttonPanel { background: white; border-radius: 10px; }")
        btn_layout = QHBoxLayout(btn_panel)
        btn_layout.setSpacing(6)

        btn_load = make_button("بارگذاری فایل مرجع", "#2980b9", "#2471a3", "#1f618d", self.load_reference)
        btn_addwh = make_button("اضافه کردن انبار", "#27ae60", "#229954", "#1e8449", self.add_warehouse)
        btn_export = make_button("خروجی اکسل", "#16a085", "#138d75", "#0e6655", self.export_excel)
        btn_search_name = make_button("جستجوی نام", "#e67e22", "#d35400", "#ba4a00", self.search_name)
        btn_search_code = make_button("جستجوی کد", "#8e44ad", "#7d3c98", "#6c3483", self.search_code)
        btn_search_group = make_button("جستجوی گروه", "#2c3e50", "#1a252f", "#0d1117", self.search_group)
        btn_clear = make_button("پاک کردن فیلتر", "#c0392b", "#a93226", "#922b21", self.clear_filter)

        btn_layout.addWidget(btn_load)
        btn_layout.addWidget(btn_addwh)
        btn_layout.addWidget(btn_export)
        btn_layout.addWidget(QLabel("|"))
        btn_layout.addWidget(btn_search_name)
        btn_layout.addWidget(btn_search_code)
        btn_layout.addWidget(btn_search_group)
        btn_layout.addWidget(btn_clear)
        main_layout.addWidget(btn_panel)

        # باکس جستجو
        search_layout = QHBoxLayout()
        lbl = QLabel("جستجو:")
        lbl.setStyleSheet("font-weight: bold; font-size: 13px; color: #2c3e50;")
        self.search_input = QLineEdit()
        self.search_input.setObjectName("searchBox")
        self.search_input.setPlaceholderText("تایپ کنید تا فیلتر شود... (نام، کد، گروه)")
        self.search_input.textChanged.connect(self._live_filter)
        search_layout.addWidget(lbl)
        search_layout.addWidget(self.search_input)
        search_layout.addStretch()
        main_layout.addLayout(search_layout)

        # جدول
        self.table = QTableWidget()
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.setStyleSheet("""
            QTableWidget { alternate-background-color: #f8f9fa; }
            QTableWidget::item:selected { background-color: #cce5ff; color: black; }
        """)
        main_layout.addWidget(self.table)

        self.status_label = QLabel("آماده. روی «بارگذاری فایل مرجع» کلیک کنید.")
        self.status_label.setObjectName("statusLabel")
        main_layout.addWidget(self.status_label)

    def closeEvent(self, event):
        """هنگام بستن برنامه"""
        try:
            # بستن همه workbookهای باز
            for wb in list(Application.workbooks):
                try:
                    wb.Close(SaveChanges=False)
                except:
                    pass
        except:
            pass
        event.accept()

    # --------------------------------------------------------
    # بارگذاری فایل مرجع
    # --------------------------------------------------------

    def load_reference(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "انتخاب فایل مرجع", "",
            "فایل اکسل (*.xlsx *.xlsm *.xls);;همه فایل‌ها (*)"
        )
        if not path:
            return

        dlg = ColumnMappingDialog(path, self, "ستون‌های فایل مرجع")
        if dlg.exec_() != QDialog.Accepted:
            return
        if not dlg.result_data:
            QMessageBox.warning(self, "هشدار", "داده‌ای در فایل پیدا نشد!")
            return

        self.ref_data = dlg.result_data
        self.warehouse_data = []
        self.warehouse_names = []

        self._refresh_table_fast()
        self.status_label.setText(
            f"فایل مرجع: {len(self.ref_data)} کالا | فایل: {os.path.basename(path)}"
        )

    # --------------------------------------------------------
    # اضافه کردن انبار
    # --------------------------------------------------------

    def add_warehouse(self):
        if not self.ref_data:
            QMessageBox.warning(self, "هشدار", "اول فایل مرجع رو بارگذاری کنید!")
            return

        paths, _ = QFileDialog.getOpenFileNames(
            self, "انتخاب فایل انبارها (حداکثر 5)", "",
            "فایل اکسل (*.xlsx *.xlsm *.xls);;همه فایل‌ها (*)"
        )
        if not paths:
            return

        if len(paths) > 5:
            paths = paths[:5]
            QMessageBox.information(self, "اطلاعات", "حداکثر 5 انبار. فقط 5 تای اول انتخاب شد.")

        for path in paths:
            fname = os.path.basename(path)
            if fname in self.warehouse_names:
                QMessageBox.information(self, "اطلاعات", f"«{fname}» قبلا اضافه شده.")
                continue

            dlg = ColumnMappingDialog(path, self, f"ستون‌های: {fname}")
            if dlg.exec_() != QDialog.Accepted:
                continue
            if not dlg.result_data:
                QMessageBox.warning(self, "هشدار", f"داده‌ای در «{fname}» پیدا نشد!")
                continue

            # ساخت دیکشنری
            wh_lookup = {}
            for item in dlg.result_data:
                code = item.get("main_code", "")
                inv_str = item.get("inventory", "0")
                try:
                    inv_val = float(inv_str) if inv_str else 0
                except (ValueError, TypeError):
                    inv_val = 0
                wh_lookup[code] = inv_val

            self.warehouse_data.append(wh_lookup)
            self.warehouse_names.append(fname)

        self._refresh_table_fast()
        self.status_label.setText(
            f"مرجع: {len(self.ref_data)} کالا | انبارها: {len(self.warehouse_names)}"
        )

    # --------------------------------------------------------
    # خروجی اکسل
    # --------------------------------------------------------

    def export_excel(self):
        if not self.ref_data:
            QMessageBox.warning(self, "هشدار", "داده‌ای برای خروجی وجود ندارد!")
            return

        default_name = f"موجودی_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        path, _ = QFileDialog.getSaveFileName(
            self, "ذخیره خروجی اکسل", default_name,
            "فایل اکسل (*.xlsx)"
        )
        if not path:
            return

        try:
            # بک آپ از فایل قبلی
            if os.path.exists(path):
                backup = path.replace(".xlsx", f"_بکآپ_{datetime.now().strftime('%H%M%S')}.xlsx")
                shutil.copy2(path, backup)

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "موجودی پویا"

            # --- سبک‌ها ---
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers

            # فونت عنوان
            title_font = Font(name="B Titr", size=18, bold=True)
            # فونت هدر
            header_font = Font(name="B Titr", size=14, bold=True)
            # فونت داده
            data_font = Font(name="B Titr", size=10)
            # فونت ردیف
            row_font = Font(name="B Titr", size=9)

            # رنگ هدر (سبز تیره مشابه style.xlsx)
            header_fill = PatternFill(start_color="FF004C22", end_color="FF004C22", fill_type="solid")

            # هم‌ترازی
            center_align = Alignment(horizontal="center", vertical="center")
            right_align = Alignment(horizontal="right", vertical="center")

            # حاشیه
            thin_border = Border(
                left=Side(style="thin"),
                right=Side(style="thin"),
                top=Side(style="thin"),
                bottom=Side(style="thin")
            )

            # فرمت اعداد
            num_format = '_-* #,##0_-;\\-* #,##0_-;_-* "-"??_-;_-@_-'

            # --- ردیف 1: خالی ---
            ws.row_dimensions[1].height = 2.25

            # --- ردیف 2: عنوان ---
            ws.row_dimensions[2].height = 36
            ws.cell(row=2, column=1, value="موجودی").font = title_font
            ws.merge_cells("A2:C2")

            # تاریخ امروز
            today = datetime.now().strftime("%Y/%m/%d")
            ws.cell(row=2, column=5, value=today).font = Font(name="B Titr", size=11, bold=True)

            # --- ردیف 3: خالی ---
            ws.row_dimensions[3].height = 1.5

            # --- ردیف 4: هدرها ---
            ws.row_dimensions[4].height = 24
            headers = ["ردیف", "جمع موجودی", "کد کالا", "کد دستی", "نام کالا",
                       "گروه کالایی", "قیمت(ریال)", "موجودی مرجع"]
            for wh_name in self.warehouse_names:
                headers.append(wh_name)

            for col, h in enumerate(headers, 1):
                cell = ws.cell(row=4, column=col, value=h)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = center_align
                cell.border = thin_border

            # --- ردیف 5 به بعد: داده‌ها ---
            row_num = 5
            row_counter = 0
            for i, item in enumerate(self.ref_data):
                main_code = item.get("main_code", "")
                code = item.get("code", "")
                manual_code = item.get("manual_code", "")
                name = item.get("name", "")
                group = item.get("group", "")
                price_str = item.get("price", "0")
                inv_str = item.get("inventory", "0")

                if self.current_filter:
                    searchable = f"{code} {manual_code} {name} {group}".lower()
                    if self.current_filter not in searchable:
                        continue

                row_counter += 1
                try:
                    price = float(price_str) if price_str else 0
                except (ValueError, TypeError):
                    price = 0
                try:
                    ref_inv = float(inv_str) if inv_str else 0
                except (ValueError, TypeError):
                    ref_inv = 0

                wh_invs = [wh.get(main_code, 0) for wh in self.warehouse_data]
                total = ref_inv + sum(wh_invs)

                # ردیف
                c = ws.cell(row=row_num, column=1, value=row_counter)
                c.font = row_font
                c.alignment = center_align
                c.border = thin_border
                c.number_format = "0"

                # جمع موجودی
                c = ws.cell(row=row_num, column=2, value=int(total))
                c.font = data_font
                c.alignment = center_align
                c.border = thin_border
                c.number_format = num_format

                # کد کالا
                c = ws.cell(row=row_num, column=3, value=code)
                c.font = data_font
                c.alignment = center_align
                c.border = thin_border

                # کد دستی
                c = ws.cell(row=row_num, column=4, value=manual_code)
                c.font = data_font
                c.alignment = center_align
                c.border = thin_border

                # نام کالا
                c = ws.cell(row=row_num, column=5, value=name)
                c.font = data_font
                c.alignment = right_align
                c.border = thin_border

                # گروه کالایی
                c = ws.cell(row=row_num, column=6, value=group)
                c.font = data_font
                c.alignment = right_align
                c.border = thin_border

                # قیمت
                c = ws.cell(row=row_num, column=7, value=int(price))
                c.font = data_font
                c.alignment = center_align
                c.border = thin_border
                c.number_format = num_format

                # موجودی مرجع
                c = ws.cell(row=row_num, column=8, value=int(ref_inv))
                c.font = data_font
                c.alignment = center_align
                c.border = thin_border
                c.number_format = num_format

                # ستون‌های انبار
                for j, inv in enumerate(wh_invs):
                    c = ws.cell(row=row_num, column=9 + j, value=int(inv))
                    c.font = data_font
                    c.alignment = center_align
                    c.border = thin_border
                    c.number_format = num_format

                ws.row_dimensions[row_num].height = 20.25
                row_num += 1

            # --- عرض ستون‌ها ---
            from openpyxl.utils import get_column_letter
            widths = {"A": 7.75, "B": 14, "C": 12, "D": 12, "E": 50, "F": 25, "G": 16, "H": 14}
            for letter, w in widths.items():
                ws.column_dimensions[letter].width = w
            for j in range(len(self.warehouse_names)):
                letter = get_column_letter(9 + j)
                ws.column_dimensions[letter].width = 14

            # فریز پن روی ردیف 4
            ws.freeze_panes = "A5"

            wb.save(path)
            QMessageBox.information(self, "موفق",
                f"فایل ذخیره شد:\n{path}\n\nتعداد ردیف‌ها: {row_counter}")
            self.last_save_path = path

        except Exception as e:
            QMessageBox.critical(self, "خطا", f"خطا در ذخیره فایل:\n{e}")

    # --------------------------------------------------------
    # جستجو
    # --------------------------------------------------------

    def search_name(self):
        self._do_search("نام کالا")

    def search_code(self):
        self._do_search("کد کالا")

    def search_group(self):
        self._do_search("گروه کالایی")

    def _do_search(self, label):
        if not self.ref_data:
            QMessageBox.warning(self, "هشدار", "داده‌ای وجود ندارد!")
            return
        text, ok = QInputDialog.getText(self, f"جستجوی {label}", f"{label} مورد نظر:")
        if ok and text.strip():
            self.search_input.setText(text.strip())

    def _live_filter(self, text):
        if not self.ref_data:
            return
        self.current_filter = text.strip().lower()
        self._refresh_table_fast(filter_text=self.current_filter)

    def clear_filter(self):
        self.search_input.clear()
        self.current_filter = ""
        self._refresh_table_fast()

    # --------------------------------------------------------
    # جدول
    # --------------------------------------------------------

    def _refresh_table(self, filter_text=""):
        headers = ["ردیف", "جمع موجودی", "کد", "کد دستی", "نام کالا",
                   "گروه کالایی", "قیمت", "موجودی مرجع"]
        for wh_name in self.warehouse_names:
            headers.append(wh_name)

        self.table.setColumnCount(len(headers))
        self.table.setHorizontalHeaderLabels(headers)

        rows = []
        for i, item in enumerate(self.ref_data):
            main_code = item.get("main_code", "")
            code = item.get("code", "")
            manual_code = item.get("manual_code", "")
            name = item.get("name", "")
            group = item.get("group", "")
            price_str = item.get("price", "0")
            inv_str = item.get("inventory", "0")

            if filter_text:
                searchable = f"{code} {manual_code} {name} {group}".lower()
                if filter_text not in searchable:
                    continue

            try:
                price = float(price_str) if price_str else 0
            except (ValueError, TypeError):
                price = 0
            try:
                ref_inv = float(inv_str) if inv_str else 0
            except (ValueError, TypeError):
                ref_inv = 0

            wh_invs = [wh.get(main_code, 0) for wh in self.warehouse_data]
            total = ref_inv + sum(wh_invs)
            rows.append((i + 1, total, code, manual_code, name, group, price, ref_inv, wh_invs))

        self.table.setRowCount(len(rows))

        for row_idx, (row_num, total, code, manual, name, group, price, ref_inv, wh_invs) in enumerate(rows):
            self.table.setItem(row_idx, 0, self._num_item(row_num))
            self.table.setItem(row_idx, 1, self._num_item(total, bold=True, bg="#e8f4fd"))
            self.table.setItem(row_idx, 2, self._text_item(code))
            self.table.setItem(row_idx, 3, self._text_item(manual))
            self.table.setItem(row_idx, 4, self._text_item(name))
            self.table.setItem(row_idx, 5, self._text_item(group))
            self.table.setItem(row_idx, 6, self._num_item(price))
            self.table.setItem(row_idx, 7, self._num_item(ref_inv))
            for j, inv in enumerate(wh_invs):
                self.table.setItem(row_idx, 8 + j, self._num_item(inv))

        header = self.table.horizontalHeader()
        for c in range(min(8, self.table.columnCount())):
            if c == 4:
                header.setSectionResizeMode(c, QHeaderView.Stretch)
            else:
                header.setSectionResizeMode(c, QHeaderView.ResizeToContents)
        for c in range(8, self.table.columnCount()):
            header.setSectionResizeMode(c, QHeaderView.ResizeToContents)

        self.table.verticalHeader().setDefaultSectionSize(28)

        if filter_text:
            self.status_label.setText(f"نتیجه جستجو: {len(rows)} از {len(self.ref_data)} کالا")
        else:
            self.status_label.setText(f"تعداد کالاها: {len(rows)} | انبارها: {len(self.warehouse_names)}")

    @staticmethod
    def _num_item(val, bold=False, bg=None):
        try:
            v = float(val)
        except (ValueError, TypeError):
            v = 0
        text = f"{v:,.0f}" if v == int(v) else f"{v:,.2f}"
        item = QTableWidgetItem(text)
        item.setTextAlignment(Qt.AlignCenter)
        if bold:
            font = item.font()
            font.setBold(True)
            item.setFont(font)
        if bg:
            item.setBackground(QColor(bg))
        return item

    @staticmethod
    def _text_item(val):
        return QTableWidgetItem(str(val) if val else "")

    def _refresh_table_fast(self, filter_text=""):
        """نسخه بهینه - فقط سطرها رو فیلتر می‌کنه بدون ساخت مجدد"""
        self.table.setUpdatesEnabled(False)
        self.table.setSortingEnabled(False)

        # پاک کردن جدول
        self.table.setRowCount(0)

        headers = ["ردیف", "جمع موجودی", "کد", "کد دستی", "نام کالا",
                   "گروه کالایی", "قیمت", "موجودی مرجع"]
        for wh_name in self.warehouse_names:
            headers.append(wh_name)
        self.table.setColumnCount(len(headers))
        self.table.setHorizontalHeaderLabels(headers)

        row_idx = 0
        for i, item in enumerate(self.ref_data):
            main_code = item.get("main_code", "")
            code = item.get("code", "")
            manual_code = item.get("manual_code", "")
            name = item.get("name", "")
            group = item.get("group", "")
            price_str = item.get("price", "0")
            inv_str = item.get("inventory", "0")

            if filter_text:
                searchable = f"{code} {manual_code} {name} {group}".lower()
                if filter_text not in searchable:
                    continue

            try:
                price = float(price_str) if price_str else 0
            except (ValueError, TypeError):
                price = 0
            try:
                ref_inv = float(inv_str) if inv_str else 0
            except (ValueError, TypeError):
                ref_inv = 0

            wh_invs = [wh.get(main_code, 0) for wh in self.warehouse_data]
            total = ref_inv + sum(wh_invs)

            self.table.insertRow(row_idx)
            self.table.setItem(row_idx, 0, self._num_item(i + 1))
            self.table.setItem(row_idx, 1, self._num_item(total, bold=True, bg="#e8f4fd"))
            self.table.setItem(row_idx, 2, self._text_item(code))
            self.table.setItem(row_idx, 3, self._text_item(manual_code))
            self.table.setItem(row_idx, 4, self._text_item(name))
            self.table.setItem(row_idx, 5, self._text_item(group))
            self.table.setItem(row_idx, 6, self._num_item(price))
            self.table.setItem(row_idx, 7, self._num_item(ref_inv))
            for j, inv in enumerate(wh_invs):
                self.table.setItem(row_idx, 8 + j, self._num_item(inv))
            row_idx += 1

        self.table.setUpdatesEnabled(True)
        self.table.verticalHeader().setDefaultSectionSize(28)

        if filter_text:
            self.status_label.setText(f"نتیجه جستجو: {row_idx} از {len(self.ref_data)} کالا")
        else:
            self.status_label.setText(f"تعداد کالاها: {row_idx} | انبارها: {len(self.warehouse_names)}")


# ============================================================
# اجرا
# ============================================================

if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setFont(QFont("Segoe UI", 10))
    app.setLayoutDirection(Qt.RightToLeft)

    # حل مشکل بستن
    import ctypes
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('inventory.manager')
    except:
        pass

    window = MainWindow()
    window.show()
    sys.exit(app.exec_())
