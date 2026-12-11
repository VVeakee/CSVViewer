# -*- coding: utf-8 -*-
"""
CSV Viewer - 轻量 CSV 表格查看器
功能：打开 CSV（自动识别编码）、全文搜索过滤、拖拽移动列、
     双击列头排序（带 ▲▼ 箭头）、单击列头选中整列、勾选多列一键复制
只依赖 PySide6，几万行数据流畅滚动（虚拟表格模型）

安装依赖:  python -m pip install PySide6
运行:      python csv_viewer.py
"""
import csv
import os
import sys
from PySide6.QtCore import (
    Qt, QAbstractTableModel, QModelIndex, QItemSelection, QItemSelectionModel)
from PySide6.QtGui import (
    QGuiApplication, QIcon, QShortcut, QKeySequence, QPalette)


def resource_path(name):
    """开发环境和 PyInstaller 打包后都能正确找到资源文件"""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QTableView, QVBoxLayout, QHBoxLayout,
    QWidget, QLineEdit, QPushButton, QFileDialog, QLabel, QHeaderView,
    QMessageBox, QComboBox, QCheckBox, QScrollArea, QMenu,
)


def read_csv(path, encoding=None):
    """读取 CSV，返回 (headers, rows)。encoding 为 None 时自动识别编码。"""
    encodings = [encoding] if encoding else \
        ["utf-8-sig", "utf-8", "gbk", "gb18030", "big5", "latin1"]
    last_err = None
    for enc in encodings:
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                data = [row for row in csv.reader(f)]
            if not data:
                return [], []
            headers = data[0]
            width = len(headers)
            # 补齐/截断到表头宽度，防止行列数不一致导致显示错位
            rows = [row[:width] + [""] * max(0, width - len(row)) for row in data[1:]]
            return headers, rows
        except (UnicodeDecodeError, UnicodeError) as e:
            last_err = e
    raise last_err


def read_xlsx(path):
    """读取 xlsx 的第一个工作表，返回 (headers, rows)。
    只读到内存，绝不修改原 xlsx 文件。
    导入时裁掉最下方的整行空白和最右侧的整列空白。"""
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]          # 第一个工作表
    data = []
    for row in ws.iter_rows(values_only=True):
        data.append(["" if v is None else str(v) for v in row])
    wb.close()
    if not data:
        return [], []

    # 裁掉最下方整行空白
    while data and not any(cell.strip() for cell in data[-1]):
        data.pop()
    if not data:
        return [], []

    # 裁掉最右侧整列空白（列名和所有数据行都为空才算空列）
    width = max(len(r) for r in data)
    data = [r + [""] * (width - len(r)) for r in data]  # 先补齐
    last_col = -1
    for c in range(width - 1, -1, -1):
        if any(r[c].strip() for r in data):
            last_col = c
            break
    data = [r[:last_col + 1] for r in data]

    headers = data[0]
    rows = data[1:]
    return headers, rows


def _sort_key(cell):
    """数字按数值排，文本按字符串排，混合列也能稳定排序"""
    try:
        return (0, float(cell), "")
    except (ValueError, TypeError):
        return (1, 0.0, cell.lower())


class EditableHeaderView(QHeaderView):
    """支持就地编辑列名的表头（不弹窗，像编辑单元格一样）"""

    def __init__(self, parent=None):
        super().__init__(Qt.Horizontal, parent)

    def open_editor(self, col):
        """在列头位置直接放一个输入框编辑列名"""
        model = self.model()
        if model is None or col >= model.columnCount():
            return
        from PySide6.QtWidgets import QLineEdit
        editor = QLineEdit(self)
        # 取原始列名（不含排序箭头 ↗/↘）
        raw = getattr(model, "headers", None)
        editor.setText(raw[col] if raw else
                       str(model.headerData(col, Qt.Horizontal)))
        editor.setGeometry(self.sectionViewportPosition(col), 0,
                           self.sectionSize(col), self.height())
        editor.selectAll()
        editor.show()
        editor.setFocus()

        def finish():
            model.setHeaderData(col, Qt.Horizontal, editor.text())
            editor.deleteLater()

        editor.editingFinished.connect(finish)


class CsvTableModel(QAbstractTableModel):
    """虚拟表格模型：只渲染可见区域，十万行也不卡"""

    def __init__(self):
        super().__init__()
        self.headers = []
        self._data = []            # 完整数据：list[list[str]]，排序直接作用于它
        self._orig = []            # 原始顺序的行引用，用于"无排序"时恢复
        self._view = []            # 过滤后显示的行（是 _data 中行的引用，编辑直接生效）
        self._search_text = ""
        self.sort_col = -1         # 当前排序列，-1 = 无排序
        self.sort_order = Qt.AscendingOrder

    # ---- Qt 接口 ----
    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._view)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.headers)

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        if role in (Qt.DisplayRole, Qt.EditRole):
            try:
                return self._view[index.row()][index.column()]
            except IndexError:
                return ""
        return None

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role == Qt.DisplayRole:
            if orientation == Qt.Horizontal:
                name = self.headers[section] if section < len(self.headers) else ""
                if section == self.sort_col:
                    name += " ↗" if self.sort_order == Qt.AscendingOrder else " ↘"
                return name
            return str(section + 1)  # 行号（1 起）
        return None

    def setData(self, index, value, role=Qt.EditRole):
        if role == Qt.EditRole and index.isValid():
            self._view[index.row()][index.column()] = value
            self.dataChanged.emit(index, index)
            return True
        return False

    def flags(self, index):
        return super().flags(index) | Qt.ItemIsEditable

    def setHeaderData(self, section, orientation, value, role=Qt.EditRole):
        """重命名列名"""
        if orientation == Qt.Horizontal and 0 <= section < len(self.headers):
            name = str(value).strip()
            if name:
                self.headers[section] = name
                self.headerDataChanged.emit(orientation, section, section)
                return True
        return False

    # ---- 业务方法 ----
    def load(self, headers, rows):
        self.beginResetModel()
        self.headers = headers
        self._data = rows
        self._orig = list(rows)    # 记住原始顺序
        self.sort_col = -1
        self._apply_filter()
        self.endResetModel()

    def search(self, text):
        """全文搜索：任意列包含关键字即保留（不区分大小写）"""
        self.beginResetModel()
        self._search_text = text.lower()
        self._apply_filter()
        self.endResetModel()

    def _apply_filter(self):
        if not self._search_text:
            self._view = list(self._data)
        else:
            t = self._search_text
            self._view = [r for r in self._data
                          if any(t in cell.lower() for cell in r)]

    def cycle_sort(self, column):
        """单击列头循环：无 -> 升序 ↗ -> 降序 ↘ -> 无（恢复原始顺序）"""
        if self.sort_col == column:
            if self.sort_order == Qt.AscendingOrder:
                self.sort_order = Qt.DescendingOrder
            else:
                self.sort_col = -1  # 取消排序
        else:
            self.sort_col = column
            self.sort_order = Qt.AscendingOrder

        self.layoutAboutToBeChanged.emit()
        if self.sort_col == -1:
            # 恢复原始顺序（保持当前搜索结果）
            self._data[:] = self._orig
        else:
            # 直接对完整数据排序，保存时顺序才会生效
            self._data.sort(key=lambda r: _sort_key(r[self.sort_col]),
                            reverse=(self.sort_order == Qt.DescendingOrder))
        self._apply_filter()
        self.layoutChanged.emit()
        self.headerDataChanged.emit(Qt.Horizontal, 0, max(0, len(self.headers) - 1))

    @property
    def full_rows(self):
        return self._data

    def insert_row(self, view_row=-1):
        """在指定视图行下方插入空行；-1 表示加到末尾"""
        row = [""] * len(self.headers)
        # 定位到底层数据的插入位置
        if 0 <= view_row < len(self._view):
            anchor = self._view[view_row]
            di = next((i for i, r in enumerate(self._data) if r is anchor),
                      len(self._data) - 1) + 1
        else:
            di = len(self._data)
        self._data.insert(di, row)
        self._orig.append(row)
        if not self._search_text:
            vi = min(view_row + 1, len(self._view)) if view_row >= 0 \
                else len(self._view)
            self.beginInsertRows(QModelIndex(), vi, vi)
            self._view.insert(vi, row)
            self.endInsertRows()
        else:
            self._apply_filter()

    def insert_column(self, col=-1):
        """在指定列右侧插入空列；-1 表示加到末尾"""
        pos = col + 1 if 0 <= col < len(self.headers) else len(self.headers)
        self.beginInsertColumns(QModelIndex(), pos, pos)
        self.headers.insert(pos, f"列{pos + 1}")
        for r in self._data:
            r.insert(pos, "")
        self.endInsertColumns()

    def paste(self, text, start_row, start_col):
        """把剪贴板文本（Tab 分隔，来自 Excel 复制）粘贴到指定起始位置。
        行列不够时自动扩展。"""
        lines = [l.split("\t") for l in
                 text.replace("\r\n", "\n").replace("\r", "\n")
                 .rstrip("\n").split("\n")]
        if not lines or not lines[0]:
            return
        need_cols = start_col + max(len(l) for l in lines)

        self.beginResetModel()
        # 列不够：自动补新列
        while len(self.headers) < need_cols:
            self.headers.append(f"列{len(self.headers) + 1}")
        # 已有行补齐到新的列数
        for r in self._data:
            if len(r) < len(self.headers):
                r += [""] * (len(self.headers) - len(r))
        # 逐行写入
        for i, line in enumerate(lines):
            vr = start_row + i
            if vr < len(self._view):
                row = self._view[vr]
            else:
                # 行不够：追加新行
                row = [""] * len(self.headers)
                self._data.append(row)
                self._orig.append(row)
                if not self._search_text:
                    self._view.append(row)
            for j, val in enumerate(line):
                c = start_col + j
                if c < len(self.headers):
                    row[c] = val
        if self._search_text:
            self._apply_filter()
        self.endResetModel()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("CSV Viewer")
        self.resize(1000, 650)

        self.model = CsvTableModel()
        # 列名修改后，顶部勾选栏同步
        self.model.headerDataChanged.connect(
            lambda *args: self._rebuild_col_checkboxes())

        # 表格（表头用可编辑表头：双击就地改列名）
        self.table = QTableView()
        self.table.setModel(self.model)
        self.table.setSortingEnabled(False)  # 排序自己处理
        self.table.setHorizontalHeader(EditableHeaderView())
        header = self.table.horizontalHeader()
        header.setSectionsClickable(True)                # 自定义表头默认不可点击，必须打开
        header.setSectionsMovable(True)                  # 拖拽移动列
        header.setSectionResizeMode(QHeaderView.Interactive)
        header.setStretchLastSection(True)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QTableView.SelectItems)
        self.table.setSelectionMode(QTableView.ExtendedSelection)
        # 表格失去焦点时选中色也用蓝色（默认会变灰）
        pal = self.table.palette()
        pal.setColor(QPalette.Inactive, QPalette.Highlight,
                     pal.color(QPalette.Active, QPalette.Highlight))
        pal.setColor(QPalette.Inactive, QPalette.HighlightedText,
                     pal.color(QPalette.Active, QPalette.HighlightedText))
        self.table.setPalette(pal)

        # 单击列头循环排序：无 -> 升序 ↗ -> 降序 ↘ -> 无
        header.sectionClicked.connect(self.on_sort)
        # 右键列头：就地编辑列名（不弹窗）
        header.setContextMenuPolicy(Qt.CustomContextMenu)
        header.customContextMenuRequested.connect(self.on_header_menu)

        # 搜索框
        self.search_box = QLineEdit()
        self.search_box.setPlaceholderText("输入关键字搜索（任意列，实时过滤）…")
        self.search_box.textChanged.connect(self.on_search)

        # 编码选择
        self.encoding_box = QComboBox()
        self.encoding_box.addItems(["自动识别", "utf-8", "gbk", "gb18030", "big5", "latin1"])

        open_btn = QPushButton("打开 CSV")
        open_btn.clicked.connect(self.open_file)
        new_btn = QPushButton("新建空白表格")
        new_btn.clicked.connect(self.new_blank)
        self.save_btn = QPushButton("保存")
        self.save_btn.clicked.connect(self.save_file)
        self.save_btn.setEnabled(False)
        copy_btn = QPushButton("复制选中列")
        copy_btn.clicked.connect(self.copy_selected_columns)

        # 列勾选状态（按逻辑列记录，拖动列后重建时恢复）
        self._checked_cols = {}
        # 拖动列顺序后，勾选栏同步新顺序
        header.sectionMoved.connect(lambda *args: self._rebuild_col_checkboxes())

        # 列勾选框区域（横向滚动，每列一个勾选项）
        self.col_check_area = QScrollArea()
        self.col_check_area.setWidgetResizable(True)
        self.col_check_area.setFixedHeight(44)
        self.col_check_area.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.col_check_area.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.col_check_widget = QWidget()
        self.col_check_layout = QHBoxLayout(self.col_check_widget)
        self.col_check_layout.setContentsMargins(4, 2, 4, 2)
        self.col_check_layout.addWidget(QLabel("打开文件后，在这里勾选要复制的列"))
        self.col_check_layout.addStretch()
        self.col_check_area.setWidget(self.col_check_widget)

        # 防科学计数法选项：复制时把数字包成 ="..." 文本，防止 Excel 精度丢失
        self.excel_safe_cb = QCheckBox("防科学计数法")
        self.excel_safe_cb.setChecked(True)
        self.excel_safe_cb.setToolTip(
            '勾选后，复制数字时自动包成 ="123" 的形式，\n'
            "粘贴到 Excel 不会被转成 7.4E+18 丢失精度")

        # 复制时是否带表头
        self.with_header_cb = QCheckBox("含表头")
        self.with_header_cb.setChecked(True)
        self.with_header_cb.setToolTip("勾选后，复制内容的第一行是列名")

        self.status = QLabel("未打开文件")

        top = QHBoxLayout()
        top.addWidget(open_btn)
        top.addWidget(new_btn)
        top.addWidget(self.encoding_box)
        top.addWidget(QLabel("搜索:"))
        top.addWidget(self.search_box, 1)
        top.addWidget(copy_btn)
        top.addWidget(self.excel_safe_cb)
        top.addWidget(self.with_header_cb)
        top.addWidget(self.save_btn)

        layout = QVBoxLayout()
        layout.addLayout(top)
        layout.addWidget(self.col_check_area)
        layout.addWidget(self.table, 1)
        layout.addWidget(self.status)

        w = QWidget()
        w.setLayout(layout)
        self.setCentralWidget(w)

        # 支持拖拽文件到窗口打开
        self.setAcceptDrops(True)

        # 快捷键：Ctrl+V 粘贴，Ctrl+C 复制选中区域，Delete 清空选中内容
        QShortcut(QKeySequence.Paste, self.table, activated=self.paste_from_clipboard)
        QShortcut(QKeySequence.Copy, self.table, activated=self.copy_selection)
        QShortcut(QKeySequence.Delete, self.table, activated=self.clear_selection)
        QShortcut(QKeySequence.Backspace, self.table, activated=self.clear_selection)

        # 表格右键菜单：加一行 / 加一列 / 全选
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self.on_table_menu)

        # 启动：双击文件打开（命令行带路径）则加载该文件，否则显示空白临时表格
        from PySide6.QtCore import QTimer
        if len(sys.argv) > 1 and os.path.isfile(sys.argv[1]):
            QTimer.singleShot(0, lambda: self.load_path(sys.argv[1]))
        else:
            QTimer.singleShot(0, self.new_blank)

    # ---- 列勾选与复制 ----
    def _rebuild_col_checkboxes(self):
        """根据当前表头重建勾选框，顺序跟随表格中列的视觉顺序"""
        while self.col_check_layout.count():
            item = self.col_check_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        if not self.model.headers:
            self.col_check_layout.addWidget(QLabel("打开文件后，在这里勾选要复制的列"))
            self.col_check_layout.addStretch()
            return
        header = self.table.horizontalHeader()
        self.col_check_layout.addWidget(QLabel("复制列:"))
        # 按视觉顺序遍历（列被拖动后勾选框顺序同步变化）
        for visual in range(self.model.columnCount()):
            col = header.logicalIndex(visual)  # 视觉位置 -> 逻辑列
            cb = QCheckBox(self.model.headers[col])
            cb.setChecked(self._checked_cols.get(col, False))
            cb.toggled.connect(lambda checked, c=col: self._set_column_selected(c, checked))
            self.col_check_layout.addWidget(cb)
        self.col_check_layout.addStretch()

    def _set_column_selected(self, col, on):
        """勾选/取消勾选 -> 选中/取消选中整列（不影响其他已选内容）"""
        self._checked_cols[col] = on
        if self.model.rowCount() == 0:
            return
        selection = QItemSelection(
            self.model.index(0, col),
            self.model.index(self.model.rowCount() - 1, col))
        flag = QItemSelectionModel.Select if on else QItemSelectionModel.Deselect
        self.table.selectionModel().select(selection, flag | QItemSelectionModel.Columns)
        if on:
            self.table.scrollTo(self.model.index(0, col))
            self.table.setFocus()  # 焦点回到表格，选中高亮显示为蓝色

    # ---- 剪贴板 ----
    def paste_from_clipboard(self):
        """Ctrl+V：把剪贴板内容（Excel/WPS 复制的表格）粘贴到当前单元格起"""
        text = QGuiApplication.clipboard().text()
        if not text.strip():
            return
        idx = self.table.currentIndex()
        r = idx.row() if idx.isValid() else 0
        c = idx.column() if idx.isValid() else 0
        before_rows, before_cols = self.model.rowCount(), self.model.columnCount()
        self.model.paste(text, r, c)
        self._rebuild_col_checkboxes()  # 列可能增加了，重建勾选栏
        added_r = max(0, self.model.rowCount() - before_rows)
        added_c = max(0, self.model.columnCount() - before_cols)
        if added_c:
            self._distribute_column_widths()  # 新增列后重新均匀分配列宽
        msg = "已粘贴"
        if added_r or added_c:
            msg += f"（自动扩展 {added_r} 行 {added_c} 列）"
        self.status.setText(msg)

    def _distribute_column_widths(self):
        """按可视区域宽度均匀平分所有列"""
        n = self.model.columnCount()
        if n == 0:
            return
        width = max(80, self.table.viewport().width() // n)
        for c in range(n):
            self.table.setColumnWidth(c, width)

    # ---- 表格右键菜单 ----
    def on_table_menu(self, pos):
        """右键表格：加一行（当前行下方）/ 加一列（当前列右侧）/ 全选"""
        idx = self.table.indexAt(pos)
        menu = QMenu(self)
        act_row = menu.addAction("加一行")
        act_col = menu.addAction("加一列")
        menu.addSeparator()
        act_all = menu.addAction("全选")
        chosen = menu.exec(self.table.viewport().mapToGlobal(pos))
        if chosen == act_row:
            self.model.insert_row(idx.row() if idx.isValid() else -1)
        elif chosen == act_col:
            self.model.insert_column(idx.column() if idx.isValid() else -1)
            self._rebuild_col_checkboxes()
        elif chosen == act_all:
            self.table.selectAll()

    def _fmt_cell(self, cell):
        """防科学计数法：超过 11 位的纯数字包成 ="..."，粘到 Excel 不丢精度"""
        if self.excel_safe_cb.isChecked() and len(cell) > 11:
            try:
                float(cell)
                return f'="{cell}"'
            except ValueError:
                pass
        return cell

    def clear_selection(self):
        """Delete/Backspace：清空选中单元格的内容（不删除行列）"""
        sel = self.table.selectionModel()
        indexes = sel.selectedIndexes() if sel else []
        if not indexes:
            return
        for idx in indexes:
            self.model._view[idx.row()][idx.column()] = ""
        rows = [i.row() for i in indexes]
        cols = [i.column() for i in indexes]
        self.model.dataChanged.emit(
            self.model.index(min(rows), min(cols)),
            self.model.index(max(rows), max(cols)))
        self.status.setText(f"已清空 {len(indexes)} 个单元格")

    def copy_selection(self):
        """Ctrl+C：复制当前选中的单元格区域（Tab 分隔，应用防科学计数法）"""
        sel = self.table.selectionModel()
        indexes = sel.selectedIndexes() if sel else []
        if not indexes:
            return
        rows = sorted({i.row() for i in indexes})
        cols = sorted({i.column() for i in indexes})
        picked = {(i.row(), i.column()) for i in indexes}
        lines = []
        for r in rows:
            lines.append("\t".join(
                self._fmt_cell(self.model._view[r][c]) if (r, c) in picked else ""
                for c in cols))
        QGuiApplication.clipboard().setText("\n".join(lines))
        self.status.setText(f"已复制 {len(rows)} 行 × {len(cols)} 列")

    def copy_selected_columns(self):
        """把勾选的列复制到剪贴板（Tab 分隔，含表头，可直接粘贴到 Excel）"""
        sel = self.table.selectionModel()
        if not sel:
            return
        cols = sorted({idx.column() for idx in sel.selectedIndexes()})
        if not cols:
            QMessageBox.information(self, "提示", "请先勾选或选中要复制的列")
            return
        lines = []
        if self.with_header_cb.isChecked():
            lines.append("\t".join(self.model.headers[c] for c in cols))
        for r in range(self.model.rowCount()):
            lines.append("\t".join(self._fmt_cell(self.model._view[r][c]) for c in cols))
        QGuiApplication.clipboard().setText("\n".join(lines))
        self.status.setText(
            f"已复制 {len(cols)} 列 × {self.model.rowCount()} 行到剪贴板")

    # ---- 文件与交互 ----
    def open_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "打开表格文件", "",
            "支持的文件 (*.csv *.txt *.tsv *.xlsx);;CSV 文件 (*.csv *.txt *.tsv);;Excel 文件 (*.xlsx);;所有文件 (*)")
        if path:
            self.load_path(path)

    def new_blank(self):
        """新建 15 行 5 列空白表格，列宽均匀，双击单元格即可编辑"""
        n_rows, n_cols = 15, 5
        headers = [f"列{i + 1}" for i in range(n_cols)]
        rows = [[""] * n_cols for _ in range(n_rows)]
        self.model.load(headers, rows)
        self._distribute_column_widths()   # 列宽均匀
        self.current_path = None     # 尚未保存过
        self._suggest_name = None
        self.save_btn.setEnabled(True)
        self.search_box.clear()
        self._checked_cols.clear()
        self._rebuild_col_checkboxes()
        self.status.setText(f"新建空白表格（{n_rows} 行 × {n_cols} 列），双击单元格开始编辑")

    def load_path(self, path):
        """打开指定路径的文件（按钮和拖拽共用）。
        xlsx 只导入第一个工作表为临时表格，不会影响原文件。"""
        is_xlsx = path.lower().endswith(".xlsx")
        try:
            if is_xlsx:
                headers, rows = read_xlsx(path)
            else:
                enc = None if self.encoding_box.currentText() == "自动识别" \
                    else self.encoding_box.currentText()
                headers, rows = read_csv(path, enc)
        except Exception as e:
            QMessageBox.critical(self, "打开失败", f"无法读取文件:\n{e}")
            return
        self.model.load(headers, rows)
        self.table.resizeColumnsToContents()
        # xlsx 导入后是临时表格：current_path 置空，保存默认存为同名 .csv，绝不写回 xlsx
        self.current_path = None if is_xlsx else path
        self._suggest_name = (os.path.splitext(path)[0] + ".csv") if is_xlsx else None
        self.save_btn.setEnabled(True)
        self.search_box.clear()
        self._checked_cols.clear()
        self._rebuild_col_checkboxes()
        note = "（来自 xlsx 第一个工作表，不影响原文件）" if is_xlsx else ""
        self.status.setText(f"{path}  |  {len(rows)} 行 × {len(headers)} 列 {note}")

    # ---- 拖拽打开 ----
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.isLocalFile() and url.toLocalFile().lower().endswith(
                        (".csv", ".txt", ".tsv", ".xlsx")):
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dropEvent(self, event):
        for url in event.mimeData().urls():
            if url.isLocalFile():
                path = url.toLocalFile()
                if path.lower().endswith((".csv", ".txt", ".tsv", ".xlsx")):
                    self.load_path(path)
                    event.acceptProposedAction()
                    return

    def on_search(self, text):
        self.model.search(text.strip())
        n, total = self.model.rowCount(), len(self.model.full_rows)
        if text.strip():
            self.status.setText(f"匹配 {n} / {total} 行")
        else:
            name = self.current_path or "未命名表格"
            self.status.setText(
                f"{name}  |  {total} 行 × {len(self.model.headers)} 列")

    def on_sort(self, col):
        """单击列头：无 -> 升序 ↗ -> 降序 ↘ -> 无 循环"""
        self.model.cycle_sort(col)

    def on_header_menu(self, pos):
        """右键列头：就地编辑列名（像编辑单元格一样，不弹窗）"""
        header = self.table.horizontalHeader()
        col = header.logicalIndexAt(pos)
        if 0 <= col < len(self.model.headers):
            header.open_editor(col)

    def save_file(self):
        if not self.model.headers:
            return
        default = self.current_path or getattr(self, "_suggest_name", None) \
            or "未命名.csv"
        path, _ = QFileDialog.getSaveFileName(
            self, "保存为", default, "CSV 文件 (*.csv)")
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(self.model.headers)
                writer.writerows(self.model.full_rows)
            self.status.setText(f"已保存: {path}")
        except Exception as e:
            QMessageBox.critical(self, "保存失败", str(e))

    @staticmethod
    def _is_default_header(name):
        """是否是自动生成的默认列名（列1、列2…）"""
        return name.startswith("列") and name[1:].isdigit()


if __name__ == "__main__":
    app = QApplication(sys.argv)
    icon = QIcon(resource_path("app.ico"))
    if not icon.isNull():
        app.setWindowIcon(icon)
    win = MainWindow()
    win.setWindowIcon(icon)
    win.show()
    sys.exit(app.exec())
