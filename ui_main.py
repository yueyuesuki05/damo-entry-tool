# @Version  : 1.0
# @Author   : 小野
# @File     : ui_main.py 主界面 + 交互逻辑
# @Time     : 2026/9/30 13:19

import os
import re
import math
import datetime
from collections import defaultdict

from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QLineEdit, QPushButton, QComboBox, QMessageBox, QListWidget,
    QListWidgetItem, QDialog, QInputDialog, QSlider, QFileDialog,
    QCheckBox, QLayout, QPlainTextEdit, QCompleter, QFormLayout, QDialogButtonBox
)
from PySide6.QtCore import Qt, QSettings, QTimer, QEvent, Signal, QElapsedTimer, QRect, QSize, QPoint
from PySide6.QtGui import QIntValidator  # 用于限制输入框只能输数字

from wps_connector import WPSConnector
from entry_logic import EntryManager
from price_loader import PriceTable

def _split_list(text):
    """把用空格/逗号/顿号分隔的字符串转成列表（完美兼容任意数量的连续空格）"""
    if not text: return []
    text = str(text).strip().replace("，", ",").replace("、", ",")
    # 核心修复：把所有的连续空白字符（无论几个空格/Tab）全部压缩成一个空格
    text = re.sub(r'\s+', ' ', text)
    return [x.strip() for x in re.split(r'[\s,]+', text) if x.strip()]

def _eval_math_expr(text):
    """解析并计算表达式，完美支持加减乘除及多余空格"""
    if not text: return None
    s = str(text).strip().replace("，", "+").replace(",", "+").replace("、", "+")
    # 将多余的空格全部去掉，因为表达式内部的空格是不需要的
    s = re.sub(r'\s+', '', s)
    if not re.fullmatch(r'[\d.+\-*/()]+', s): return None
    try:
        return float(eval(s))
    except Exception:
        return None

def _split_total_by_people(total, n):
    """把总数按人数分配：四舍五入取整，并把舍入差额用 ±1 摊平，保证合计不变。

    例：100 / 3 → [34, 33, 33]
        101 / 3 → [33, 34, 34]
        10 / 4  → [2, 2, 3, 3]（2.5 四舍五入是 3，但为了合计=10，前两人各减 1）
    """
    try:
        total = float(total)
        n = int(n)
    except (ValueError, TypeError):
        return []
    if n <= 0:
        return []
    per = int(math.floor(total / n + 0.5))
    vals = [per] * n

    diff = total - per * n
    i = 0
    while diff >= 0.5 and i < n:
        vals[i] += 1
        diff -= 1
        i += 1
    i = 0
    while diff <= -0.5 and i < n:
        vals[i] -= 1
        diff += 1
        i += 1
    return vals


def _format_num(v):
    try:
        if float(v).is_integer():
            return "%d" % int(v)
        return "%g" % v
    except (ValueError, TypeError):
        return str(v)


class ShiftSelectListWidget(QListWidget):
    """自定义列表控件：支持 Shift 键连选，且保留直接点击多选的功能"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._last_clicked_row = -1

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            index = self.indexAt(event.pos())
            if index.isValid():
                current_row = index.row()
                # ★ 核心：如果按下了 Shift 键，并且之前点击过某一行
                if (event.modifiers() & Qt.ShiftModifier) and self._last_clicked_row != -1:
                    min_row = min(self._last_clicked_row, current_row)
                    max_row = max(self._last_clicked_row, current_row)

                    # 将范围内的全部设为选中
                    for i in range(min_row, max_row + 1):
                        item = self.item(i)
                        if item:
                            item.setSelected(True)
                    return  # 拦截事件，防止默认事件把选中状态弄乱

                # 更新上一次点击的基准行
                self._last_clicked_row = current_row

        super().mousePressEvent(event)

    def _split_list(text):
        """把用空格/逗号/顿号分隔的字符串转成列表"""
        if not text: return []
        text = str(text).strip().replace("，", ",").replace("、", ",")
        return [x.strip() for x in re.split(r'[\s,]+', text) if x.strip()]

class FlowLayout(QLayout):
    def __init__(self, parent=None, margin=0, h_spacing=6, v_spacing=6):
        super().__init__(parent)
        self._items = []
        self._h_spacing = h_spacing
        self._v_spacing = v_spacing
        self.setContentsMargins(margin, margin, margin, margin)

    def addItem(self, item):
        self._items.append(item)

    def count(self):
        return len(self._items)

    def itemAt(self, index):
        if 0 <= index < len(self._items):
            return self._items[index]
        return None

    def takeAt(self, index):
        if 0 <= index < len(self._items):
            return self._items.pop(index)
        return None

    def expandingDirections(self):
        return Qt.Orientations(Qt.Orientation(0))

    def hasHeightForWidth(self):
        return True

    def heightForWidth(self, width):
        return self._do_layout(QRect(0, 0, width, 0), test_only=True)

    def setGeometry(self, rect):
        super().setGeometry(rect)
        self._do_layout(rect, test_only=False)

    def sizeHint(self):
        return self.minimumSize()

    def minimumSize(self):
        size = QSize()
        for item in self._items:
            size = size.expandedTo(item.minimumSize())
        m = self.contentsMargins()
        size += QSize(m.left() + m.right(), m.top() + m.bottom())
        return size

    def _do_layout(self, rect, test_only):
        m = self.contentsMargins()
        effective = rect.adjusted(m.left(), m.top(), -m.right(), -m.bottom())
        x = effective.x()
        y = effective.y()
        line_height = 0

        for item in self._items:
            widget = item.widget()
            if widget is None:
                continue
            space_x = self._h_spacing
            space_y = self._v_spacing
            hint = widget.sizeHint()
            next_x = x + hint.width() + space_x
            if next_x - space_x > effective.right() and line_height > 0:
                x = effective.x()
                y = y + line_height + space_y
                next_x = x + hint.width() + space_x
                line_height = 0
            if not test_only:
                item.setGeometry(QRect(QPoint(x, y), hint))
            x = next_x
            line_height = max(line_height, hint.height())

        return y + line_height - rect.y() + m.bottom()


class SingleStepComboBox(QComboBox):
    wheelSignal = Signal(int)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._debounce = QElapsedTimer()
        self._debounce.start()

    def wheelEvent(self, event):
        if self._debounce.elapsed() < 200:
            event.accept()
            return
        self._debounce.restart()
        delta = event.angleDelta().y()
        if delta > 0:
            self.wheelSignal.emit(-1)
        elif delta < 0:
            self.wheelSignal.emit(1)
        event.accept()


class MultiDialog(QDialog):
    def __init__(self, sheet_names, settings, entry_manager, default_day="", parent=None):
        super().__init__(parent)
        self.setWindowTitle("多人合作")
        self.resize(340, 580)
        self.settings = settings
        self.manager = entry_manager
        self.parent_window = parent
        self.batch_count = 0
        self.batch_record_count = 0

        self.setWindowFlags(self.windowFlags() | Qt.WindowStaysOnTopHint)
        layout = QVBoxLayout(self)

        layout.addWidget(QLabel("选择合作人员（可多选）："))
        self.list_widget = ShiftSelectListWidget()
        self.list_widget.setSelectionMode(QListWidget.MultiSelection)
        for name in sheet_names:
            self.list_widget.addItem(QListWidgetItem(name))
        layout.addWidget(self.list_widget)

        self.lbl_selected = QLabel("已选 0 人")
        self.lbl_selected.setStyleSheet("color: #0078D7; font-weight: bold;")
        layout.addWidget(self.lbl_selected)
        self.list_widget.itemSelectionChanged.connect(self._update_selected_count)

        self._restore_last_selection()
        self._update_selected_count()

        layout.addWidget(QLabel("日期（几号）："))
        self.txt_day = QLineEdit()
        self.txt_day.setValidator(QIntValidator(1, 31, self))  # 限制只能输入 1-31
        if default_day:
            self.txt_day.setText(default_day)
        else:
            self.txt_day.setText(self.settings.value("multi_last_day", "", type=str))
        layout.addWidget(self.txt_day)

        layout.addWidget(QLabel("型号："))
        self.txt_model = QLineEdit()
        last_model = self.settings.value("multi_last_model", "", type=str)
        if last_model:
            self.txt_model.setPlaceholderText(f"上次填过：{last_model}（空着不算填）")
        layout.addWidget(self.txt_model)

        layout.addWidget(QLabel("总数："))
        self.txt_total = QLineEdit()
        self.txt_total.returnPressed.connect(self.do_multi_entry)
        layout.addWidget(self.txt_total)

        self.lbl_status = QLabel("")
        self.lbl_status.setWordWrap(True)
        layout.addWidget(self.lbl_status)

        row_op = QHBoxLayout()
        row_op.addWidget(QLabel("透明度："))
        self.slider_opacity = QSlider(Qt.Horizontal)
        self.slider_opacity.setMinimum(30)
        self.slider_opacity.setMaximum(100)
        try:
            opacity = int(self.settings.value("opacity", 100, type=int))
        except Exception:
            opacity = 100
        if opacity < 30: opacity = 30
        if opacity > 100: opacity = 100
        self.slider_opacity.setValue(opacity)
        self.slider_opacity.valueChanged.connect(self.on_opacity_changed)
        row_op.addWidget(self.slider_opacity)
        self.lbl_opacity = QLabel(f"{opacity}%")
        self.lbl_opacity.setFixedWidth(45)
        row_op.addWidget(self.lbl_opacity)
        layout.addLayout(row_op)

        btn_row1 = QHBoxLayout()
        self.btn_entry = QPushButton("录入")
        self.btn_entry.clicked.connect(self.do_multi_entry)
        btn_row1.addWidget(self.btn_entry)

        btn_clear = QPushButton("清除选择")
        btn_clear.clicked.connect(self.clear_selection)
        btn_row1.addWidget(btn_clear)

        btn_close = QPushButton("关闭")
        btn_close.clicked.connect(self.close)
        btn_row1.addWidget(btn_close)
        layout.addLayout(btn_row1)

        btn_row2 = QHBoxLayout()
        self.btn_undo = QPushButton("撤回上一批")
        self.btn_undo.clicked.connect(self.do_multi_undo)
        self.btn_undo.setEnabled(False)
        btn_row2.addWidget(self.btn_undo)

        self.btn_redo = QPushButton("回退上一批")
        self.btn_redo.clicked.connect(self.do_multi_redo)
        self.btn_redo.setEnabled(False)
        btn_row2.addWidget(self.btn_redo)
        layout.addLayout(btn_row2)

        self.setWindowOpacity(opacity / 100.0)
        self.list_widget.installEventFilter(self)
        self.txt_day.installEventFilter(self)
        self.txt_model.installEventFilter(self)
        self.txt_total.installEventFilter(self)

        self.txt_model.textChanged.connect(lambda: self.lbl_status.clear())
        self.txt_total.textChanged.connect(lambda: self.lbl_status.clear())

    def _show_msg(self, icon, title, text, buttons=QMessageBox.Ok, default=QMessageBox.Ok):
        msg = QMessageBox(self)
        msg.setIcon(icon)
        msg.setWindowTitle(title)
        msg.setText(text)
        msg.setStandardButtons(buttons)
        msg.setDefaultButton(default)
        if self.windowFlags() & Qt.WindowStaysOnTopHint:
            msg.setWindowFlags(msg.windowFlags() | Qt.WindowStaysOnTopHint)
        return msg.exec()

    def on_opacity_changed(self, value):
        self.setWindowOpacity(value / 100.0)
        self.lbl_opacity.setText(f"{value}%")
        self.settings.setValue("opacity", value)
        if self.parent_window is not None:
            try:
                self.parent_window.setWindowOpacity(value / 100.0)
                self.parent_window.slider_opacity.blockSignals(True)
                self.parent_window.slider_opacity.setValue(value)
                self.parent_window.slider_opacity.blockSignals(False)
                self.parent_window.lbl_opacity.setText(f"{value}%")
            except Exception:
                pass

    def eventFilter(self, obj, event):
        if event.type() == QEvent.KeyPress:
            key = event.key()
            if obj is self.list_widget:
                if key == Qt.Key_Down:
                    cur = self.list_widget.currentRow()
                    if cur >= self.list_widget.count() - 1:
                        self.txt_day.setFocus()
                        return True
            elif obj is self.txt_day:
                if key == Qt.Key_Up:
                    self.list_widget.setFocus()
                    return True
                if key == Qt.Key_Down:
                    self.txt_model.setFocus()
                    return True
            elif obj is self.txt_model:
                if key == Qt.Key_Up:
                    self.txt_day.setFocus()
                    return True
                if key == Qt.Key_Down:
                    self.txt_total.setFocus()
                    return True
            elif obj is self.txt_total:
                if key == Qt.Key_Up:
                    self.txt_model.setFocus()
                    return True
        return super().eventFilter(obj, event)

    def _update_selected_count(self):
        try:
            n = len(self.list_widget.selectedItems())
            self.lbl_selected.setText(f"已选 {n} 人" if n else "已选 0 人（请在上方列表里多选人员）")
        except Exception:
            pass

    def _restore_last_selection(self):
        raw = self.settings.value("multi_last_persons", "", type=str)
        if not raw: return
        last_persons = [x for x in raw.split(",") if x.strip()]
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            if item.text() in last_persons:
                item.setSelected(True)

    def _save_last_selection(self, selected):
        self.settings.setValue("multi_last_persons", ",".join(selected))

    def clear_selection(self):
        self.list_widget.clearSelection()
        self.list_widget.setCurrentRow(-1)
        self._update_selected_count()

    def do_multi_entry(self):
        selected = [i.text() for i in self.list_widget.selectedItems()]
        day = self.txt_day.text().strip()
        models_str = self.txt_model.text().strip()
        total_str = self.txt_total.text().strip()

        missing = []
        if not selected: missing.append("合作人员")
        if not day: missing.append("日期")
        if not models_str: missing.append("型号")
        if not total_str: missing.append("总数")

        if missing:
            self.lbl_status.setText("未填写完整：" + "、".join(missing))
            return

        models = _split_list(models_str)
        totals = _split_list(total_str)

        if not models:
            self.lbl_status.setText("型号不能为空。")
            return

        # 如果总数只有 1 个，且型号有多个，说明用户可能输入的是一整批共用的数量总和，自动平分？或者不支持？
        # 这里我们遵循严格的一一对应原则，否则就报错
        if len(models) != len(totals):
            self.lbl_status.setText(
                f"型号数量({len(models)})与总数数量({len(totals)})不一致。\n"
                f"请用逗号或空格分隔一一对应。\n"
                f"若数量本身是算式（如 720+540），请确保算式内部不加多余空格，或使用逗号分隔多个算式。"
            )
            return

        # 验证每个总数表达式是否合法
        total_nums = []
        for t_expr in totals:
            val = _eval_math_expr(t_expr)
            if val is None:
                self.lbl_status.setText(f"总数表达式不合法：{t_expr}")
                return
            total_nums.append(val)

        self.btn_entry.setEnabled(False)
        self.txt_model.setEnabled(False)
        self.txt_total.setEnabled(False)
        self.btn_undo.setEnabled(False)
        self.btn_redo.setEnabled(False)

        self.lbl_status.setText("正在处理，请稍候...")
        QApplication.processEvents()

        n = len(selected)
        results = []
        actual_success_count = 0
        stack_before = len(self.manager.undo_stack)

        # 按人数分配：四舍五入取整，差额用 ±1 摊平，保证总数不变
        shares = {}
        for m, t_val in zip(models, total_nums):
            shares[m] = _split_total_by_people(t_val, n)

        try:
            for i, name in enumerate(selected):
                self.lbl_status.setText(f"正在录入 {name} ({i + 1}/{n})...")
                QApplication.processEvents()

                try:
                    self.manager.conn.activate_sheet(name)
                    QApplication.processEvents()
                except Exception:
                    pass

                person_ok = True
                for m, t_val in zip(models, total_nums):
                    per_person_qty = shares[m][i]
                    qty_text = ("%d" % per_person_qty) if float(per_person_qty).is_integer() else ("%g" % per_person_qty)
                    ok, msg = self.manager.entry(name, day, m, qty_text)
                    if not ok:
                        person_ok = False
                        results.append(f"{name} - 型号 {m} 失败：{msg}")
                        break

                if person_ok:
                    actual_success_count += 1

            if actual_success_count > 0:
                self.manager.conn.save_active()
                if self.parent_window:
                    try:
                        self.parent_window._no_autosave = False
                        self.parent_window._unsaved_clean_wbs = []
                    except Exception:
                        pass
                    try:
                        self.parent_window._last_sheet = selected[-1] if selected else ""
                        self.parent_window.refresh_sheets()
                    except Exception:
                        pass

            if not results:
                msg_all = f"成功为 {actual_success_count} 人录入了 {len(models)} 个型号。"
            else:
                msg_all = "\n".join(results)

            if n > 1 and actual_success_count > 0:
                alloc = []
                for m in models:
                    vals = shares.get(m, [])
                    alloc.append(f"{m}：" + "/".join(
                        ("%d" % v) if float(v).is_integer() else ("%g" % v) for v in vals))
                msg_all += "\n\n【四舍五入分配】\n" + "\n".join(alloc)
        except Exception as e:
            msg_all = f"录入发生异常：{e}"

        self.btn_entry.setEnabled(True)
        self.txt_model.setEnabled(True)
        self.txt_total.setEnabled(True)

        self.lbl_status.setText(msg_all)
        self.batch_count = actual_success_count
        self.batch_record_count = max(0, len(self.manager.undo_stack) - stack_before)

        if self.batch_record_count > 0:
            self.btn_undo.setEnabled(True)
            self.settings.setValue("multi_last_day", day)
            self.settings.setValue("multi_last_model", models_str)
            self._save_last_selection(selected)
            self.txt_model.setPlaceholderText(f"上次填过：{models_str}（空着不算填）")
            self.txt_model.clear()
            self.txt_total.clear()
            self.txt_model.setFocus()
            QTimer.singleShot(50, self._refocus)

    def do_multi_undo(self):
        if not self.manager.undo_stack:
            self.lbl_status.setText("没有可撤回的数据了。")
            self.btn_undo.setEnabled(False)
            return
        if self.batch_record_count <= 0:
            self.lbl_status.setText("没有可撤回的本批数据了。")
            self.btn_undo.setEnabled(False)
            return

        # 从 undo_stack 中提取最近 batch_record_count 条记录，生成撤回明细
        records = self.manager.undo_stack[-self.batch_record_count:]
        info_lines = []
        for rec in reversed(records):  # 倒序，显示最后录的在最上面
            sheet = rec.get("sheet_name", "未知人员")
            row = rec.get("row", "?")
            col = rec.get("col", 0)
            model_name = "未知型号"

            # 尝试反查型号列名
            if not rec.get("inserted"):
                try:
                    wb = self.manager.conn.get_active_workbook()
                    if wb:
                        sh = wb.Sheets(sheet)
                        val = sh.Cells(2, col).Value
                        if val: model_name = str(val).strip()
                except:
                    pass
            else:
                model_name = rec.get("extra", {}).get("display_name", "未知型号")
                model_name = f"{model_name} (新插入列)"

            info_lines.append(f"· 人员 [{sheet}] 型号 {model_name} 第 {row} 行")

        msg_detail = "\n".join(info_lines)

        reply = self._show_msg(
            QMessageBox.Question,
            "批量撤回",
            f"确定要撤回刚刚录入的这 {self.batch_record_count} 条记录（{self.batch_count} 人）吗？\n\n【撤回明细】\n{msg_detail}\n\n（连续执行 {self.batch_record_count} 次撤回）",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.Yes
        )
        if reply != QMessageBox.Yes: return

        success = 0
        results = []
        for _ in range(self.batch_record_count):
            if not self.manager.undo_stack:
                break

            # 提取当次撤回的信息用于底部状态提示
            item = self.manager.undo_stack[-1]
            sheet_name = item["sheet_name"]
            row = item["row"]
            col = item["col"]
            model_name = "未知型号"
            if not item["inserted"]:
                try:
                    wb = self.manager.conn.get_active_workbook()
                    if wb:
                        sh = wb.Sheets(sheet_name)
                        val = sh.Cells(2, col).Value
                        if val: model_name = str(val).strip()
                except:
                    pass

            ok, _ = self.manager.undo()
            if ok:
                success += 1
                results.append(f"[{sheet_name}] {model_name} 第{row}行")
            else:
                break

        if success > 0:
            msg = f"已成功撤回 {success} 人的数据：\n" + "\n".join(results)
            self.lbl_status.setText(msg)
            self.btn_redo.setEnabled(True)
        else:
            self.lbl_status.setText("撤回失败。")

        # ★ 核心修复：只要栈里还有数据，就允许继续点撤回
        self.btn_undo.setEnabled(len(self.manager.undo_stack) > 0)

    def do_multi_redo(self):
        if self.batch_record_count <= 0: return
        success = 0
        for _ in range(self.batch_record_count):
            ok, _ = self.manager.redo()
            if ok:
                success += 1
            else:
                break

        if success > 0:
            self.lbl_status.setText(f"已成功回退 {success} 人的数据。")
            self.btn_redo.setEnabled(False)
            self.btn_undo.setEnabled(True)
        else:
            self.lbl_status.setText("回退失败。")

    def _refocus(self):
        try:
            self.activateWindow()
            self.raise_()
            self.txt_model.setFocus()
        except Exception:
            pass

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape: return
        super().keyPressEvent(event)


class MultiBatchDialog(QDialog):
    def __init__(self, sheet_names, settings, parent=None):
        super().__init__(parent)
        self.setWindowTitle("批量录入 - 选择人员")
        self.resize(320, 540)
        self.settings = settings
        self.setWindowFlags(self.windowFlags() | Qt.WindowStaysOnTopHint)
        layout = QVBoxLayout(self)

        layout.addWidget(QLabel("选择人员（按 sheet 顺序，可多选）："))
        self.list_widget = ShiftSelectListWidget()
        self.list_widget.setSelectionMode(QListWidget.MultiSelection)
        for name in sheet_names:
            self.list_widget.addItem(QListWidgetItem(name))
        layout.addWidget(self.list_widget)

        raw = self.settings.value("batch_last_persons", "", type=str)
        if raw:
            last = [x for x in raw.split(",") if x.strip()]
            for i in range(self.list_widget.count()):
                item = self.list_widget.item(i)
                if item.text() in last:
                    item.setSelected(True)

        self.lbl_info = QLabel("已选 0 人")
        layout.addWidget(self.lbl_info)
        self.list_widget.itemSelectionChanged.connect(self._update_count)
        self._update_count()

        btn_row = QHBoxLayout()
        btn_ok = QPushButton("开始批量录入")
        btn_ok.clicked.connect(self.accept)
        btn_row.addWidget(btn_ok)
        btn_clear = QPushButton("清除选择")
        btn_clear.clicked.connect(self.clear_selection)
        btn_row.addWidget(btn_clear)
        btn_cancel = QPushButton("取消")
        btn_cancel.clicked.connect(self.reject)
        btn_row.addWidget(btn_cancel)
        layout.addLayout(btn_row)

    def _update_count(self):
        n = len(self.list_widget.selectedItems())
        total = self.list_widget.count()
        self.lbl_info.setText(f"已选 {n} 人 / 共 {total} 人")

    def clear_selection(self):
        self.list_widget.clearSelection()
        self.list_widget.setCurrentRow(-1)
        self._update_count()

    def get_selected(self):
        return [i.text() for i in self.list_widget.selectedItems()]

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            self.reject()
            return
        super().keyPressEvent(event)


class CleanEmptyDialog(QDialog):
    def __init__(self, preview_text, total, sheet_count, empty_sheet_count=0, empty_total=0, parent=None):
        super().__init__(parent)
        self.setWindowTitle("清理空列")
        self.resize(640, 680)
        self.setWindowFlags(self.windowFlags() | Qt.WindowStaysOnTopHint)
        layout = QVBoxLayout(self)

        if total == 0 and empty_total > 0:
            head = (f"有数据的表里没有空列；\n"
                    f"但发现 {empty_sheet_count} 张“整月没有数据”的表（共 {empty_total} 列）\n"
                    "按规则默认不删；如果确实要清空它们，请勾选下面的选项。\n")
        else:
            head = (f"共发现 {total} 个空列，分布在 {sheet_count} 个 sheet：\n"
                    "（只删“第3~33行完全没有数据”的列；“时间/样品”列不删）\n")
        info = QLabel(head + "删完不会自动保存；如果删错了，关闭文件时选“不保存”即可还原。")
        info.setWordWrap(True)
        layout.addWidget(info)

        self.txt = QPlainTextEdit()
        self.txt.setReadOnly(True)
        self.txt.setPlainText(preview_text)
        layout.addWidget(self.txt, 1)

        self.chk_include_empty = QCheckBox(
            f"同时清理“整月无数据”的表：{empty_total} 列 / {empty_sheet_count} 张表\n"
            "⚠ 勾选后这些表会被删到只剩日期列，请确认后再勾")
        self.chk_include_empty.setEnabled(empty_total > 0)
        self.chk_include_empty.setChecked(False)
        layout.addWidget(self.chk_include_empty)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        btn_ok = QPushButton("确认删除")
        btn_ok.clicked.connect(self.accept)
        btn_row.addWidget(btn_ok)
        btn_cancel = QPushButton("取消")
        btn_cancel.clicked.connect(self.reject)
        btn_row.addWidget(btn_cancel)
        layout.addLayout(btn_row)

    def include_empty(self):
        return self.chk_include_empty.isEnabled() and self.chk_include_empty.isChecked()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            self.reject()
            return
        super().keyPressEvent(event)

class QueryDateDialog(QDialog):
    def __init__(self, conn, parent=None):
        super().__init__(parent)
        self.setWindowTitle("查询某天记录")
        self.resize(700, 760)
        self.conn = conn
        self.setWindowFlags(self.windowFlags() | Qt.WindowStaysOnTopHint)
        layout = QVBoxLayout(self)

        row_wb = QHBoxLayout()
        row_wb.addWidget(QLabel("工作簿："))
        self.cbo_wb = QComboBox()
        self.cbo_wb.setMinimumWidth(320)
        self.cbo_wb.currentIndexChanged.connect(self._on_wb_changed)
        row_wb.addWidget(self.cbo_wb, 1)
        btn_refresh_wb = QPushButton("刷新工作簿")
        btn_refresh_wb.clicked.connect(self._load_workbooks)
        row_wb.addWidget(btn_refresh_wb)
        layout.addLayout(row_wb)

        row = QHBoxLayout()
        row.addWidget(QLabel("日期（几号）："))
        self.txt_day = QLineEdit()
        self.txt_day.setFixedWidth(80)
        self.txt_day.setValidator(QIntValidator(1, 31, self))  # 限制只能输入 1-31
        self.txt_day.returnPressed.connect(self.do_query)
        row.addWidget(self.txt_day)
        btn_query = QPushButton("查询")
        btn_query.clicked.connect(self.do_query)
        row.addWidget(btn_query)
        btn_all = QPushButton("全选")
        btn_all.clicked.connect(lambda: self._set_all(True))
        row.addWidget(btn_all)
        btn_none = QPushButton("全不选")
        btn_none.clicked.connect(lambda: self._set_all(False))
        row.addWidget(btn_none)
        row.addStretch(1)
        layout.addLayout(row)

        row_manual = QHBoxLayout()
        row_manual.addWidget(QLabel("或直接输入人员："))
        self.txt_persons_manual = QLineEdit()
        self.txt_persons_manual.setPlaceholderText(
            "留空则用下方勾选；填写则只看这里的人名（逗号/顿号/分号分隔，如：张三,李四）")
        self.txt_persons_manual.returnPressed.connect(self.do_query)
        self.txt_persons_manual.textChanged.connect(self._on_manual_changed)
        row_manual.addWidget(self.txt_persons_manual, 1)
        btn_clear_manual = QPushButton("清空")
        btn_clear_manual.clicked.connect(self.txt_persons_manual.clear)
        row_manual.addWidget(btn_clear_manual)
        layout.addLayout(row_manual)

        layout.addWidget(QLabel("要查询的 sheet（可多选，输入框非空时忽略这里的勾选）："))
        self.list_sheets = QListWidget()
        self.list_sheets.setSelectionMode(QListWidget.MultiSelection)
        self.list_sheets.setMaximumHeight(150)
        layout.addWidget(self.list_sheets)

        self.lbl_sheets_count = QLabel("已选 0 个表")
        self.lbl_sheets_count.setStyleSheet("color: #0078D7;")
        layout.addWidget(self.lbl_sheets_count)
        self.list_sheets.itemSelectionChanged.connect(self._update_sheet_count)

        self.txt_result = QPlainTextEdit()
        self.txt_result.setReadOnly(True)
        layout.addWidget(self.txt_result, 1)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        btn_close = QPushButton("关闭")
        btn_close.clicked.connect(self.close)
        btn_row.addWidget(btn_close)
        layout.addLayout(btn_row)

        self._load_workbooks()
        self.txt_day.setFocus()

    def _load_workbooks(self):
        self.cbo_wb.blockSignals(True)
        self.cbo_wb.clear()
        self.cbo_wb.blockSignals(False)

        if self.conn.app is None:
            try:
                self.conn.connect()
            except Exception:
                pass
        if self.conn.app is None:
            self._load_sheets()
            return

        try:
            active_name = ""
            try:
                awb = self.conn.app.ActiveWorkbook
                if awb is not None: active_name = awb.Name
            except Exception:
                pass

            idx_active = -1
            i = 0
            for wb in self.conn.app.Workbooks:
                try:
                    nm = wb.Name
                except Exception:
                    continue
                self.cbo_wb.addItem(nm)
                if nm == active_name: idx_active = i
                i += 1
            if idx_active >= 0: self.cbo_wb.setCurrentIndex(idx_active)
        except Exception as e:
            print("加载工作簿列表失败:", e)
        self._load_sheets()

    def _on_wb_changed(self, _index):
        self._load_sheets()

    def _get_selected_wb(self):
        name = self.cbo_wb.currentText().strip()
        if not name or self.conn.app is None: return None
        try:
            return self.conn.app.Workbooks(name)
        except Exception:
            return None

    def _load_sheets(self):
        self.list_sheets.clear()
        wb = self._get_selected_wb()
        if wb is None: return
        try:
            for sh in wb.Sheets:
                try:
                    n = sh.Name
                except Exception:
                    continue
                if n == "合计": continue
                item = QListWidgetItem(n)
                self.list_sheets.addItem(item)
                item.setSelected(True)
            self._update_sheet_count()
        except Exception as e:
            print("加载 sheet 列表失败:", e)

    def _update_sheet_count(self):
        try:
            n = len(self.list_sheets.selectedItems())
            total = self.list_sheets.count()
            self.lbl_sheets_count.setText(f"已选 {n} 个表（共 {total} 个）")
        except Exception:
            pass

    def _set_all(self, flag):
        for i in range(self.list_sheets.count()):
            self.list_sheets.item(i).setSelected(flag)
        self._update_sheet_count()

    def _on_manual_changed(self, text):
        has_manual = bool(text.strip())
        self.list_sheets.setEnabled(not has_manual)
        if has_manual:
            self.list_sheets.setStyleSheet("color: gray;")
        else:
            self.list_sheets.setStyleSheet("")

    def _parse_manual_persons(self, raw):
        for sep in ["，", "、", ";", "；", "\n", "\r", "\t", "|"]: raw = raw.replace(sep, ",")
        return [p.strip() for p in raw.split(",") if p.strip()]

    def do_query(self):
        day_str = self.txt_day.text().strip()
        try:
            day = int(day_str)
            if day < 1 or day > 31: raise ValueError
        except ValueError:
            self.txt_result.setPlainText("请输入 1-31 的日期。")
            return

        wb = self._get_selected_wb()
        if wb is None:
            self.txt_result.setPlainText("请选择一个工作簿。")
            return

        raw_manual = self.txt_persons_manual.text().strip()
        if raw_manual:
            selected = self._parse_manual_persons(raw_manual)
        else:
            selected = [i.text() for i in self.list_sheets.selectedItems()]

        if not selected:
            self.txt_result.setPlainText("请至少指定一个人（输入框或勾选列表）。")
            return

        seen = set()
        ordered = []
        for n in selected:
            if n not in seen:
                seen.add(n)
                ordered.append(n)
        selected = ordered
        row = day + 2

        try:
            wb_name = wb.Name
        except Exception:
            wb_name = "?"

        lines = [f"工作簿：{wb_name}", f"日期：{day} 号（第 {row} 行）", "=" * 40]
        missing_sheets = []
        try:
            all_names = set()
            for sh in wb.Sheets:
                try:
                    all_names.add(sh.Name)
                except Exception:
                    continue
            for n in selected:
                if n not in all_names: missing_sheets.append(n)
        except Exception:
            pass

        total_overall = 0
        any_data = False
        try:
            try:
                self.conn.app.ScreenUpdating = False
            except Exception:
                pass

            for sheet_name in selected:
                QApplication.processEvents()  # 防止卡死
                try:
                    sh = wb.Sheets(sheet_name)
                except Exception:
                    continue
                try:
                    last_col = self.conn.scan_last_model_col(sh)
                except Exception:
                    continue
                if last_col < 2: continue

                try:
                    rng_h = sh.Range(sh.Cells(2, 2), sh.Cells(2, last_col))
                    rng_v = sh.Range(sh.Cells(row, 2), sh.Cells(row, last_col))
                    headers = rng_h.Value
                    values = rng_v.Value
                    if not isinstance(headers, tuple): headers = (headers,)
                    if not isinstance(values, tuple): values = (values,)
                    if headers and isinstance(headers[0], tuple): headers = headers[0]
                    if values and isinstance(values[0], tuple): values = values[0]
                except Exception as e:
                    print(f"读 {sheet_name} 失败: {e}")
                    continue

                items = []
                sheet_total = 0
                for h, v in zip(headers, values):
                    if h is None: continue
                    hs = str(h).strip()
                    if not hs: continue
                    try:
                        v_num = float(v) if v is not None else 0
                    except (ValueError, TypeError):
                        v_num = 0
                    if v_num == 0: continue
                    items.append((hs, v_num))
                    sheet_total += v_num

                if items:
                    any_data = True
                    lines.append("")
                    lines.append(f"【{sheet_name}】")
                    for name, val in items:
                        val_str = str(int(val)) if val == int(val) else f"{val:g}"
                        lines.append(f"    {name}：{val_str}")
                    if len(items) > 1:
                        ts = str(int(sheet_total)) if sheet_total == int(sheet_total) else f"{sheet_total:g}"
                        lines.append(f"    小计：{ts}")
                    total_overall += sheet_total
        finally:
            try:
                self.conn.app.ScreenUpdating = True
            except Exception:
                pass

        if missing_sheets:
            lines.append("")
            lines.append("未找到以下 sheet：")
            for n in missing_sheets: lines.append(f"    · {n}")

        if not any_data:
            lines.append("")
            lines.append(f"{day} 号没有任何记录。")
        else:
            lines.append("")
            lines.append("=" * 40)
            ts = str(int(total_overall)) if total_overall == int(total_overall) else f"{total_overall:g}"
            lines.append(f"总计：{ts}")

        self.txt_result.setPlainText("\n".join(lines))

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            self.close()
            return
        super().keyPressEvent(event)


class GlobalQueryDialog(QDialog):
    def __init__(self, conn, parent=None):
        super().__init__(parent)
        self.setWindowTitle("综合数据查询")
        self.resize(700, 650)
        self.conn = conn
        self.person_map = {}
        self.setWindowFlags(self.windowFlags() | Qt.WindowStaysOnTopHint)
        layout = QVBoxLayout(self)

        row1 = QHBoxLayout()
        row1.addWidget(QLabel("人员姓名："))
        self.cbo_person = QComboBox()
        self.cbo_person.setEditable(True)
        self.cbo_person.setMinimumWidth(250)
        completer = self.cbo_person.completer()
        if completer:
            completer.setFilterMode(Qt.MatchContains)
            completer.setCompletionMode(QCompleter.PopupCompletion)
            completer.setCaseSensitivity(Qt.CaseInsensitive)
        self.cbo_person.currentTextChanged.connect(self._on_person_changed)
        row1.addWidget(self.cbo_person)

        row1.addWidget(QLabel("日期："))
        self.txt_day = QLineEdit()
        self.txt_day.setPlaceholderText("留空=查所有日期")
        self.txt_day.setValidator(QIntValidator(1, 31, self))  # 限制只能输入 1-31
        row1.addWidget(self.txt_day)
        layout.addLayout(row1)

        layout.addWidget(QLabel("选择需要查询的工作簿（当前WPS已打开）："))
        self.list_wbs = QListWidget()
        self.list_wbs.setSelectionMode(QListWidget.MultiSelection)
        self.list_wbs.setMaximumHeight(120)
        layout.addWidget(self.list_wbs)

        self.lbl_wbs_count = QLabel("已选 0 个工作簿")
        self.lbl_wbs_count.setStyleSheet("color: #0078D7;")
        layout.addWidget(self.lbl_wbs_count)
        self.list_wbs.itemSelectionChanged.connect(self._update_wb_count)

        self._load_workbooks_and_persons()

        btn_row = QHBoxLayout()
        btn_all = QPushButton("全选")
        btn_all.clicked.connect(lambda: self._set_all_wbs(True))
        btn_row.addWidget(btn_all)
        btn_none = QPushButton("全不选")
        btn_none.clicked.connect(lambda: self._set_all_wbs(False))
        btn_row.addWidget(btn_none)
        btn_query = QPushButton("开始查询")
        btn_query.clicked.connect(self.do_query)
        btn_query.setStyleSheet("background-color: #0078D7; color: white; font-weight: bold;")
        btn_row.addWidget(btn_query)
        layout.addLayout(btn_row)

        self.txt_result = QPlainTextEdit()
        self.txt_result.setReadOnly(True)
        layout.addWidget(self.txt_result, 1)

        btn_close = QPushButton("关闭")
        btn_close.clicked.connect(self.close)
        layout.addWidget(btn_close)

    def _update_wb_count(self):
        try:
            n = len(self.list_wbs.selectedItems())
            total = self.list_wbs.count()
            self.lbl_wbs_count.setText(f"已选 {n} 个工作簿（共 {total} 个）")
        except Exception:
            pass

    def _sheet_looks_like_person(self, sh):
        """打磨/水磨这类表：A2=日期，表名就是人员名。
        排除“26年十一月”“汇总”这种明显不是人名的表。"""
        try:
            name = str(sh.Name).strip()
            if not name:
                return False
            for bad in ("年", "月", "汇总", "合计", "总计", "统计", "报表", "明细", "Sheet"):
                if bad in name:
                    return False
            if re.fullmatch(r"\d+", name):
                return False
            if str(sh.Cells(2, 1).Value).strip() != "日期":
                return False
            return True
        except Exception:
            return False

    def _on_person_changed(self, text):
        person = re.sub(r'\(.*\)$', '', text).strip()
        if not person:
            self.list_wbs.clear()
            self._update_wb_count()
            return
        if person in self.person_map:
            wbs = self.person_map[person]
            self.list_wbs.clear()
            for wb in sorted(set(wbs)):
                item = QListWidgetItem(wb)
                self.list_wbs.addItem(item)
                item.setSelected(True)
            self._update_wb_count()

    def _read_range(self, rng):
        vals = rng.Value
        if vals is None: return ()
        if not isinstance(vals, tuple): return ((vals,),)
        if not isinstance(vals[0], tuple): return (vals,)
        return vals

    def _load_workbooks_and_persons(self):
        self.list_wbs.clear()
        self.cbo_person.clear()
        self.person_map.clear()
        if self.conn.app is None:
            try:
                self.conn.connect()
            except Exception:
                pass
        if self.conn.app is None: return

        try:
            for wb in self.conn.app.Workbooks:
                QApplication.processEvents()  # 防卡顿
                wb_name = wb.Name
                for sh in wb.Sheets:
                    sh_name = sh.Name
                    if sh_name == "合计": continue
                    if self._sheet_looks_like_person(sh):
                        self.person_map.setdefault(sh_name, []).append(wb_name)
                    else:
                        used = sh.UsedRange
                        max_r = min(used.Row + used.Rows.Count - 1, 50)
                        max_c = min(used.Column + used.Columns.Count - 1, 20)
                        if max_r < 1 or max_c < 1: continue
                        r_limit = min(5, max_r)
                        header_data = self._read_range(sh.Range(sh.Cells(1, 1), sh.Cells(r_limit, max_c)))
                        col_person = -1
                        for r_idx, row in enumerate(header_data):
                            for c_idx, v in enumerate(row):
                                if v and "姓名" in str(v):
                                    col_person = c_idx + 1
                                    break
                            if col_person > 0: break
                        if col_person > 0:
                            col_vals = self._read_range(sh.Range(sh.Cells(1, col_person), sh.Cells(max_r, col_person)))
                            for row_vals in col_vals:
                                v = row_vals[0] if row_vals else None
                                if v and str(v).strip() and str(v).strip() != "姓名":
                                    name = str(v).strip()
                                    if wb_name not in self.person_map.get(name, []):
                                        self.person_map.setdefault(name, []).append(wb_name)

            for name, wbs in sorted(self.person_map.items()):
                wb_str = ",".join(sorted(set(wbs)))
                self.cbo_person.addItem(f"{name}({wb_str})")
            if self.cbo_person.count() > 0:
                self.cbo_person.setCurrentIndex(0)
        except Exception as e:
            print("加载工作簿失败:", e)

    def _set_all_wbs(self, flag):
        for i in range(self.list_wbs.count()):
            self.list_wbs.item(i).setSelected(flag)
        self._update_wb_count()

    def do_query(self):
        raw_person = self.cbo_person.currentText().strip()
        person = re.sub(r'\(.*\)$', '', raw_person).strip()
        date_str = self.txt_day.text().strip()

        if not person:
            QMessageBox.warning(self, "提示", "请输入或选择人员姓名")
            return
        selected_wbs = [i.text() for i in self.list_wbs.selectedItems()]
        if not selected_wbs:
            QMessageBox.warning(self, "提示", "请至少选择一个工作簿")
            return

        self.txt_result.clear()
        self.txt_result.appendPlainText(f"正在查询：{person} ... 请稍候\n")
        QApplication.processEvents()

        results = defaultdict(lambda: defaultdict(lambda: defaultdict(float)))
        total_grand = 0
        model_grand = defaultdict(float)

        try:
            try:
                self.conn.app.ScreenUpdating = False
                self.conn.app.Calculation = -4135
            except Exception:
                pass

            for wb_name in selected_wbs:
                QApplication.processEvents()  # 防卡顿
                try:
                    wb = self.conn.app.Workbooks(wb_name)
                except Exception:
                    continue
                for sh in wb.Sheets:
                    try:
                        sh_name = sh.Name
                    except Exception:
                        continue
                    if sh_name == person:
                        self._parse_paidan_sheet(sh, wb_name, date_str, results)
                    elif "退打磨" in wb_name:
                        self._parse_tuimoda_sheet(sh, wb_name, date_str, results)
                    else:
                        self._parse_generic_sheet(sh, wb_name, person, date_str, results)
        finally:
            try:
                self.conn.app.ScreenUpdating = True
                self.conn.app.Calculation = -4105
            except Exception:
                pass

        report_lines = []
        for wb_name, types_data in results.items():
            report_lines.append(f"【{wb_name}】")
            wb_total = 0
            for type_name, models_data in types_data.items():
                if not models_data: continue
                report_lines.append(f"  -- {type_name} --")
                type_total = 0
                for model, qty in sorted(models_data.items()):
                    if qty > 0:
                        report_lines.append(f"      {model} : {int(qty) if qty.is_integer() else qty}")
                        type_total += qty
                        model_grand[model] += qty
                if type_total > 0:
                    report_lines.append(f"      小计：{int(type_total) if type_total.is_integer() else type_total}")
                    wb_total += type_total
            if wb_total > 0:
                report_lines.append(f"  >> {wb_name} 总计：{int(wb_total) if wb_total.is_integer() else wb_total}\n")
                total_grand += wb_total
            else:
                report_lines.append("  (无符合条件的数据)\n")

        if not results or total_grand == 0:
            self.txt_result.appendPlainText(f"未找到 {person} 的符合条件的记录。")
        else:
            report_lines.append("=" * 30)
            report_lines.append("【全部型号汇总】")
            for model, qty in sorted(model_grand.items()):
                report_lines.append(f"    {model} : {int(qty) if qty.is_integer() else qty}")
            report_lines.append("=" * 30)
            report_lines.append(f"总计数量：{int(total_grand) if total_grand.is_integer() else total_grand}")
            self.txt_result.setPlainText("\n".join(report_lines))

    def _parse_paidan_sheet(self, sh, wb_name, date_str, results):
        try:
            used = sh.UsedRange
            last_col = min(used.Column + used.Columns.Count - 1, 200)
            if last_col < 2: return
            if date_str:
                try:
                    day = int(date_str)
                except:
                    return
                r = day + 2
                if not (3 <= r <= 33): return
                rng_h = self._read_range(sh.Range(sh.Cells(2, 2), sh.Cells(2, last_col)))[0]
                rng_v = self._read_range(sh.Range(sh.Cells(34, 2), sh.Cells(34, last_col)))[0]
                rng_day = self._read_range(sh.Range(sh.Cells(r, 2), sh.Cells(r, last_col)))[0]
                for h, v, d in zip(rng_h, rng_v, rng_day):
                    if h is None:
                        continue
                    if d is None or str(d).strip() == "":
                        continue
                    # ★ 按天查询就用“当天格子里的数”，不能拿第34行的月合计
                    q = 0.0
                    try:
                        q = float(d)
                    except (ValueError, TypeError):
                        # 当天格子里是文字（如“√”），退回用合计值
                        try:
                            q = float(v) if v is not None else 0.0
                        except (ValueError, TypeError):
                            q = 0.0
                    if q > 0:
                        results[wb_name]["排单表(按天)"][str(h).strip()] += q
            else:
                rng_h = self._read_range(sh.Range(sh.Cells(2, 2), sh.Cells(2, last_col)))[0]
                rng_v = self._read_range(sh.Range(sh.Cells(34, 2), sh.Cells(34, last_col)))[0]
                for h, v in zip(rng_h, rng_v):
                    if h is not None and v is not None:
                        try:
                            q = float(v)
                            if q > 0: results[wb_name]["排单表(全周期)"][str(h).strip()] += q
                        except:
                            pass
        except Exception:
            pass

    def _parse_tuimoda_sheet(self, sh, wb_name, date_str, results):
        try:
            used = sh.UsedRange
            max_r = used.Row + used.Rows.Count - 1
            if max_r < 3: return
            rng = self._read_range(sh.Range(sh.Cells(3, 1), sh.Cells(max_r, 4)))
            current_day = None
            for row in rng:
                if not row or len(row) < 4: continue
                a_val = row[0]
                if a_val is not None and str(a_val).strip() != "": current_day = str(a_val).strip()
                if date_str and current_day != date_str: continue
                model = row[2]
                qty = row[3]
                if model and qty:
                    try:
                        q = float(qty)
                        results[wb_name]["退打磨"][str(model).strip()] += q
                    except:
                        pass
        except Exception:
            pass

    def _parse_generic_sheet(self, sh, wb_name, person, date_str, results):
        try:
            used = sh.UsedRange
            max_r = used.Row + used.Rows.Count - 1
            max_c = used.Column + used.Columns.Count - 1
            if max_r < 2 or max_c < 2: return
            r_limit = min(10, max_r)
            c_limit = min(30, max_c)
            header_data = self._read_range(sh.Range(sh.Cells(1, 1), sh.Cells(r_limit, c_limit)))
            col_person, col_model, col_qty, col_date, header_row = -1, -1, -1, -1, -1
            for r_idx, row in enumerate(header_data):
                for c_idx, v in enumerate(row):
                    if v is None: continue
                    s = str(v).strip()
                    if "姓名" in s or "人员" in s:
                        col_person = c_idx + 1;
                        header_row = r_idx + 1
                    elif "型号" in s or "产品" in s:
                        col_model = c_idx + 1;
                        header_row = r_idx + 1
                    elif "数量" in s or "产量" in s:
                        col_qty = c_idx + 1;
                        header_row = r_idx + 1
                    elif "日期" in s or "时间" in s:
                        col_date = c_idx + 1;
                        header_row = r_idx + 1
            if col_model > 0 and col_qty > 0 and header_row > 0 and col_person > 0:
                if header_row + 1 <= max_r:
                    rng = self._read_range(sh.Range(sh.Cells(header_row + 1, 1), sh.Cells(max_r, max_c)))
                    for row in rng:
                        if not row or len(row) < max(col_person, col_model, col_qty): continue
                        p_val = row[col_person - 1]
                        if p_val is None or str(p_val).strip() != person: continue
                        if date_str and col_date > 0:
                            d_val = row[col_date - 1]
                            if d_val is None or str(d_val).strip() != date_str: continue
                        model = row[col_model - 1]
                        qty = row[col_qty - 1]
                        if model and qty:
                            try:
                                q = float(qty)
                                results[wb_name][f"{sh.Name}"][str(model).strip()] += q
                            except:
                                pass
        except Exception:
            pass


class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("打磨录入工具")
        self.resize(880, 380)

        self.settings = QSettings("config.ini", QSettings.IniFormat)
        self.conn = None
        self.price_table = None
        self.manager = None
        self._scanned_workbooks = set()
        self._verified_workbooks = set()
        self._missing_prices = []
        self._last_workbook = ""
        self._last_sheet = ""
        self._restoring = False
        self._no_autosave = False
        self._unsaved_clean_wbs = []
        self.batch_mode = False
        self.batch_persons = []
        self.batch_index = 0
        self.batch_model = ""
        self.batch_history = []

        try:
            on_top = int(self.settings.value("window_on_top", 1, type=int))
        except Exception:
            on_top = 1
        if on_top: self.setWindowFlags(self.windowFlags() | Qt.WindowStaysOnTopHint)

        self.build_ui()
        self.chk_top.setChecked(bool(on_top))

        try:
            opacity = int(self.settings.value("opacity", 100, type=int))
        except Exception:
            opacity = 100
        if opacity < 30: opacity = 30
        if opacity > 100: opacity = 100
        self.slider_opacity.setValue(opacity)
        self._apply_opacity(opacity)

        self.log.setText("正在初始化...")
        self.timer = QTimer()
        self.timer.timeout.connect(self.monitor_wps)
        QTimer.singleShot(0, self._deferred_init)

    def _show_msg(self, icon, title, text, buttons=QMessageBox.Ok, default=QMessageBox.Ok):
        msg = QMessageBox(self)
        msg.setIcon(icon)
        msg.setWindowTitle(title)
        msg.setText(text)
        msg.setStandardButtons(buttons)
        msg.setDefaultButton(default)
        if self.windowFlags() & Qt.WindowStaysOnTopHint:
            msg.setWindowFlags(msg.windowFlags() | Qt.WindowStaysOnTopHint)
        return msg.exec()

    def _deferred_init(self):
        self.conn = WPSConnector()

        self.price_table = PriceTable()
        price_path = self.settings.value("price_file", "", type=str)
        if price_path:
            self.price_table.set_path(price_path)
            self.price_table.load()
        self.manager = EntryManager(self.conn, price_table=self.price_table)

        if self.price_table.loaded:
            self.log.setText(f"单价表已加载（{len(self.price_table.data)} 个型号）")
        else:
            self.log.setText("提示：点击'单价表'按钮选择单价表文件")

        # 启动时只尝试连接一次，连不上就算了，不弹报错，依靠后台定时器去连
        self.conn.connect()
        self.refresh_sheets()
        self.timer.start(1500)

    def do_open_files(self):
        base_dir = r"C:\Users\Administrator\Desktop\打磨抛光水磨产量表"
        now = datetime.datetime.now()
        year_str = str(now.year)
        month_str = str(now.month)

        year_dir = os.path.join(base_dir, year_str)
        target_dir = os.path.join(year_dir, f"{month_str}月份")

        try:
            os.makedirs(base_dir, exist_ok=True)
            if not os.path.exists(year_dir):
                os.makedirs(year_dir, exist_ok=True)
                for m in range(1, 13):
                    os.makedirs(os.path.join(year_dir, f"{m}月份"), exist_ok=True)
            if not os.path.exists(target_dir):
                os.makedirs(target_dir, exist_ok=True)
        except Exception:
            if os.path.exists(base_dir):
                target_dir = base_dir
            else:
                target_dir = ""

        paths, _ = QFileDialog.getOpenFileNames(
            self, "选择要打开的表格（可多选）", target_dir, "Excel 文件 (*.xlsx *.xls);;所有文件 (*.*)"
        )
        if not paths:
            return

        # 绝不用 COM 去干预 WPS 窗口，只用系统原生方式打开
        for path in paths:
            try:
                os.startfile(path)
            except Exception:
                pass

        self.log.setText("已通过系统打开所选文件，等待办公软件加载...")
        QApplication.processEvents()

        import time
        # 循环等待最多 10 秒，直到成功抓取到活动工作簿
        for _ in range(20):
            time.sleep(0.5)
            QApplication.processEvents()
            if self.conn.connect():
                wb = self.conn.get_active_workbook()
                if wb is not None:
                    break
        self.refresh_sheets()

    def _day_minus(self):
        """日期减1天"""
        self._adjust_day(-1)

    def _day_plus(self):
        """日期加1天"""
        self._adjust_day(1)

    def _adjust_day(self, delta):
        """处理纯数字日期的加减边界逻辑（1-31）"""
        import datetime
        import calendar

        day_str = self.txt_day.text().strip()

        # 如果为空，默认使用系统当前的日期
        if not day_str:
            now = datetime.datetime.now()
            month = now.month
            day = now.day
        else:
            try:
                day = int(day_str)
                month = datetime.datetime.now().month
            except ValueError:
                return

        # 获取该月的最大天数（自动处理 30天/31天/2月）
        year = datetime.datetime.now().year
        try:
            max_days = calendar.monthrange(year, month)[1]
        except Exception:
            max_days = 31

        new_day = day + delta
        # 限制上下边界，不跨月
        if new_day < 1:
            new_day = 1
        elif new_day > max_days:
            new_day = max_days

        if new_day != day:
            self.txt_day.setText(str(new_day))
            self.txt_day.setFocus()
            self.txt_day.selectAll()

    def build_ui(self):
        layout = QVBoxLayout(self)
        self.lbl_status = QLabel("当前工作簿：-    当前人员：-")
        layout.addWidget(self.lbl_status)

        row1 = QHBoxLayout()
        row1.addWidget(QLabel("人员："))
        self.cbo_sheet = SingleStepComboBox()
        self.cbo_sheet.setEditable(True)
        self.cbo_sheet.setInsertPolicy(QComboBox.NoInsert)
        self.cbo_sheet.activated.connect(self.on_sheet_activated)
        self.cbo_sheet.wheelSignal.connect(self.on_wheel_navigate)
        row1.addWidget(self.cbo_sheet)
        btn_refresh = QPushButton("刷新")
        btn_refresh.clicked.connect(self.refresh_sheets)
        row1.addWidget(btn_refresh)

        # 批量打开表格按钮
        btn_open_files = QPushButton("📂 批量打开表格")
        btn_open_files.clicked.connect(self.do_open_files)
        btn_open_files.setStyleSheet("color: #0078D7; font-weight: bold;")
        row1.addWidget(btn_open_files)

        layout.addLayout(row1)

        # ★ 新增：将昨天、明天按钮放在日期行的上一行
        date_btn_layout = QHBoxLayout()
        date_btn_layout.addWidget(QLabel("日期快调："))

        self.btn_yesterday = QPushButton("昨天")
        self.btn_yesterday.setFixedWidth(60)
        self.btn_yesterday.setFocusPolicy(Qt.NoFocus)
        self.btn_yesterday.clicked.connect(self._day_minus)
        date_btn_layout.addWidget(self.btn_yesterday)

        self.btn_tomorrow = QPushButton("明天")
        self.btn_tomorrow.setFixedWidth(60)
        self.btn_tomorrow.setFocusPolicy(Qt.NoFocus)
        self.btn_tomorrow.clicked.connect(self._day_plus)
        date_btn_layout.addWidget(self.btn_tomorrow)

        date_btn_layout.addStretch()
        layout.addLayout(date_btn_layout)

        # 原有的日期输入行
        row2 = QHBoxLayout()
        row2.addWidget(QLabel("日期（几号）："))
        self.txt_day = QLineEdit()
        self.txt_day.setValidator(QIntValidator(1, 31, self))  # 限制只能输入 1-31
        self.txt_day.setText(self.settings.value("last_day", "", type=str))
        self.txt_day.returnPressed.connect(lambda: self.txt_model.setFocus())
        self.txt_day.installEventFilter(self)
        row2.addWidget(self.txt_day)
        layout.addLayout(row2)

        row3 = QHBoxLayout()
        row3.addWidget(QLabel("型号："))
        self.txt_model = QLineEdit()
        last_model = self.settings.value("last_model", "", type=str)
        if last_model: self.txt_model.setPlaceholderText(f"上次填过：{last_model}（空着不算填）")
        self.txt_model.returnPressed.connect(lambda: self.txt_qty.setFocus())
        self.txt_model.installEventFilter(self)
        row3.addWidget(self.txt_model)
        layout.addLayout(row3)

        row4 = QHBoxLayout()
        row4.addWidget(QLabel("数量表达式："))
        self.txt_qty = QLineEdit()
        self.txt_qty.returnPressed.connect(self.do_entry)
        self.txt_qty.installEventFilter(self)
        row4.addWidget(self.txt_qty)
        layout.addLayout(row4)

        btn_layout = FlowLayout(h_spacing=6, v_spacing=6)
        btn_entry = QPushButton("录入")
        btn_entry.clicked.connect(self.do_entry)
        btn_layout.addWidget(btn_entry)
        btn_undo = QPushButton("撤回")
        btn_undo.clicked.connect(self.do_undo)
        btn_layout.addWidget(btn_undo)
        btn_redo = QPushButton("回退")
        btn_redo.clicked.connect(self.do_redo)
        btn_layout.addWidget(btn_redo)
        btn_clear_day = QPushButton("清空某日数据")
        btn_clear_day.clicked.connect(self.do_clear_day)
        btn_layout.addWidget(btn_clear_day)
        btn_replace_model = QPushButton("修改表头型号")
        btn_replace_model.clicked.connect(self.do_replace_model)
        btn_layout.addWidget(btn_replace_model)
        btn_multi = QPushButton("多人合作")
        btn_multi.clicked.connect(self.do_multi)
        btn_layout.addWidget(btn_multi)
        self.btn_batch = QPushButton("批量录入")
        self.btn_batch.clicked.connect(self.do_batch_start)
        btn_layout.addWidget(self.btn_batch)
        btn_add = QPushButton("新增人员")
        btn_add.clicked.connect(self.do_add_person)
        btn_layout.addWidget(btn_add)
        btn_clean_sheets = QPushButton("清理离职表")
        btn_clean_sheets.clicked.connect(self.do_clean_empty_sheets)
        btn_layout.addWidget(btn_clean_sheets)
        btn_price = QPushButton("单价表")
        btn_price.clicked.connect(self.do_select_price_file)
        btn_layout.addWidget(btn_price)
        btn_reload = QPushButton("重载单价表")
        btn_reload.clicked.connect(self.do_reload_price_file)
        btn_layout.addWidget(btn_reload)
        btn_missing = QPushButton("检查缺失单价")
        btn_missing.clicked.connect(self.do_check_missing_prices)
        btn_layout.addWidget(btn_missing)
        btn_clean = QPushButton("清理空列")
        btn_clean.clicked.connect(self.do_clean_empty)
        btn_layout.addWidget(btn_clean)
        btn_verify = QPushButton("检查修正公式")
        btn_verify.clicked.connect(self.do_verify_formulas)
        btn_layout.addWidget(btn_verify)
        btn_margin = QPushButton("检查排版(边距/横打)")
        btn_margin.clicked.connect(self.do_check_margins)
        btn_layout.addWidget(btn_margin)
        btn_summary = QPushButton("修帽子合计统计")
        btn_summary.clicked.connect(self.do_make_summary)
        btn_layout.addWidget(btn_summary)
        btn_query = QPushButton("查询某天记录")
        btn_query.clicked.connect(self.do_query_date)
        btn_layout.addWidget(btn_query)
        btn_global_query = QPushButton("🔍 跨表综合查询")
        btn_global_query.setStyleSheet("background-color: #4CAF50; color: white; font-weight: bold;")
        btn_global_query.clicked.connect(self.do_global_query)
        btn_layout.addWidget(btn_global_query)

        btn_container = QWidget()
        btn_container.setLayout(btn_layout)
        layout.addWidget(btn_container)

        row6 = QHBoxLayout()
        row6.addWidget(QLabel("窗口透明度："))
        self.slider_opacity = QSlider(Qt.Horizontal)
        self.slider_opacity.setMinimum(30)
        self.slider_opacity.setMaximum(100)
        self.slider_opacity.setValue(100)
        self.slider_opacity.setTickPosition(QSlider.TicksBelow)
        self.slider_opacity.setTickInterval(10)
        self.slider_opacity.valueChanged.connect(self.on_opacity_changed)
        row6.addWidget(self.slider_opacity)
        self.lbl_opacity = QLabel("100%")
        self.lbl_opacity.setFixedWidth(50)
        row6.addWidget(self.lbl_opacity)
        self.chk_top = QCheckBox("窗口置顶")
        self.chk_top.setChecked(True)
        self.chk_top.stateChanged.connect(self.on_top_changed)
        row6.addWidget(self.chk_top)
        layout.addLayout(row6)

        self.log = QLabel("")
        self.log.setWordWrap(True)
        layout.addWidget(self.log)

    def on_top_changed(self, state):
        if state:
            self.setWindowFlags(self.windowFlags() | Qt.WindowStaysOnTopHint)
        else:
            self.setWindowFlags(self.windowFlags() & ~Qt.WindowStaysOnTopHint)
        self.show()
        self.settings.setValue("window_on_top", 1 if state else 0)

    def _all_workbooks(self):
        """列出当前 WPS 实例里的所有工作簿。

        先取 app.Workbooks；再补一遍 app.Windows 的父工作簿。
        有些情况下（多窗口/部分文档）Workbooks 里会少，用 Windows 兜底。
        """
        result = []
        seen = set()
        try:
            for wb in self.conn.app.Workbooks:
                try:
                    nm = str(wb.Name)
                except Exception:
                    continue
                if nm not in seen:
                    seen.add(nm)
                    result.append(wb)
        except Exception:
            pass
        try:
            for win in self.conn.app.Windows:
                try:
                    wb = win.Parent
                    nm = str(wb.Name)
                except Exception:
                    continue
                if nm not in seen:
                    seen.add(nm)
                    result.append(wb)
        except Exception:
            pass
        return result

    def do_batch_start(self):
        if self.batch_mode:
            reply = self._show_msg(QMessageBox.Question, "退出批量录入",
                                   f"当前进度：{self.batch_index + 1}/{len(self.batch_persons)}\n已录入的会保留，未录入的跳过。\n\n是否退出批量录入？",
                                   QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if reply == QMessageBox.Yes: self._cancel_batch()
            return

        wb_name = self.conn.get_workbook_name()
        if "干磨" not in wb_name:
            self._show_msg(QMessageBox.Warning, "提示", f"批量录入仅用于干磨表，当前工作簿：{wb_name}")
            return

        names = self.conn.get_sheet_names()
        if not names:
            self._show_msg(QMessageBox.Warning, "提示", "当前工作簿没有可用的 sheet。")
            return

        dlg = MultiBatchDialog(names, self.settings, self)
        if dlg.exec() != QDialog.Accepted: return

        selected = dlg.get_selected()
        if not selected:
            self._show_msg(QMessageBox.Warning, "提示", "至少选择一个人。")
            return

        self.settings.setValue("batch_last_persons", ",".join(selected))
        self.batch_persons = selected
        self.batch_index = 0
        self.batch_model = ""
        self.batch_history = []
        self.batch_mode = True
        self.btn_batch.setText("退出批量")

        first = self.batch_persons[0]
        try:
            self.conn.activate_sheet(first)
        except Exception as e:
            print("切换 sheet 失败:", e)
        self._last_sheet = first
        self.refresh_sheets()

        self.txt_qty.clear()
        self.txt_model.setFocus()
        self.txt_model.setPlaceholderText("请输入型号（回车后到数量框）")

        total = len(self.batch_persons)
        self.log.setText(
            f"批量录入已开始：{first}（1/{total}）\n"
            "① 一个型号一个数量：型号 123，数量 22\n"
            "② 一次录多个型号：型号 123 321，数量 22 33（空格/逗号分隔，必须一一对应）\n"
            "录入后自动跳到下一位。录错可点“撤回”回退上一批。\n"
            "想退出：点“退出批量”按钮 或 按 ESC。")

    def do_batch_entry(self):
        """批量录入：当前人 → 录入（支持一次多个型号）→ 自动跳到下一位。"""
        if not self.batch_mode:
            return

        total_persons = len(self.batch_persons)
        if total_persons == 0:
            self._cancel_batch()
            return
        if self.batch_index >= total_persons:
            self.log.setText("本轮批量录入已全部完成，请点击“退出批量”结束。")
            return

        person = self.batch_persons[self.batch_index]

        models_str = self.txt_model.text().strip()
        if models_str:
            self.batch_model = models_str
        if not self.batch_model:
            self.log.setText("请先输入型号")
            self.txt_model.setFocus()
            return

        qty_str = self.txt_qty.text().strip()
        if not qty_str:
            self.log.setText(
                f"请输入数量（当前：{person}，{self.batch_index + 1}/{total_persons}）\n"
                f"型号：{self.batch_model}"
            )
            self.txt_qty.setFocus()
            return

        day = self.txt_day.text().strip()
        if not day:
            self.log.setText("请先填写日期")
            self.txt_day.setFocus()
            return

        models = _split_list(self.batch_model)
        qty_exprs = _split_list(qty_str)
        if not models:
            self.log.setText("型号不能为空")
            return
        if not qty_exprs:
            self.log.setText("数量不能为空")
            return

        # 型号个数必须与数量个数一一对应
        if len(models) != len(qty_exprs):
            self._show_msg(
                QMessageBox.Warning,
                "数量不匹配",
                f"当前人员 [{person}]：您输入了 {len(models)} 个型号，却输入了 {len(qty_exprs)} 个数量。\n"
                f"请确保型号与数量一一对应（例：型号 [123 321]，数量 [22 33]）。\n"
                f"本次不执行录入，请修改后重试。"
            )
            return

        qty_vals = []
        for q in qty_exprs:
            v = _eval_math_expr(q)
            if v is None:
                self._show_msg(QMessageBox.Warning, "数量不合法", f"数量表达式不合法：{q}")
                return
            qty_vals.append(v)

        self.setEnabled(False)
        QApplication.processEvents()

        ok_models = []
        fail_msgs = []
        stack_before = len(self.manager.undo_stack)

        try:
            for m, q in zip(models, qty_vals):
                qty_text = str(int(q)) if float(q).is_integer() else ("%g" % q)
                ok, msg = self.manager.entry(person, day, m, qty_text)
                if ok:
                    ok_models.append(m)
                else:
                    fail_msgs.append(f"[{m} × {qty_text}] {msg}")
            if ok_models:
                self.conn.save_active()
                self._no_autosave = False
                self._unsaved_clean_wbs = []
        finally:
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        if not ok_models:
            self.log.setText("本次录入失败：" + "；".join(fail_msgs))
            self._show_msg(QMessageBox.Warning, "批量录入失败",
                           "\n".join(fail_msgs) or "录入失败，请检查。")
            return

        # 记录这一批，供“撤回上一批”使用
        records = list(self.manager.undo_stack[stack_before:])
        self.batch_history.append({
            "person": person,
            "model": self.batch_model,
            "qty": qty_str,
            "records": records,
        })

        done = self.batch_index + 1
        self.txt_qty.clear()

        if done >= total_persons:
            self.batch_index = total_persons
            self.log.setText(
                f"批量录入完成：{total_persons} 人已全部录入。\n"
                f"本轮已自动保存；如需回退可按“撤回”。\n点“退出批量”结束。"
            )
            self._show_msg(
                QMessageBox.Information, "批量录入完成",
                f"已为全部 {total_persons} 人录入完成。\n"
                f"最后一位：{person}，型号：{self.batch_model}\n\n"
                f"如需回退，点“撤回”可撤销上一批。"
            )
            return

        self.batch_index = done
        nxt = self.batch_persons[self.batch_index]
        try:
            self.conn.activate_sheet(nxt)
        except Exception as e:
            print("切换 sheet 失败:", e)
        self._last_sheet = nxt
        try:
            self.settings.setValue(f"last_sheet_for_{self.conn.get_workbook_name()}", nxt)
        except Exception:
            pass
        self.refresh_sheets()

        self.log.setText(
            f"已完成 {done}/{total_persons} 人。当前：{nxt}（{self.batch_index + 1}/{total_persons}）\n"
            f"型号：{self.batch_model}（要换型号直接改上面的“型号”框）\n"
            f"请输入数量后回车，自动跳到下一位。"
        )
        self.txt_qty.setFocus()

    def do_batch_undo(self):
        if not self.batch_history:
            self._show_msg(QMessageBox.Information, "批量回退", "没有可回退的操作（已经是第一步）")
            return

        item = self.batch_history[-1]  # 先看一眼，确认了再 pop
        person = item["person"]
        recs = item.get("records", [])

        if not recs:
            return

        # ★ 解析刚才那批录入的详细内容
        models_list = _split_list(item.get("model", ""))
        qtys_list = _split_list(item.get("qty", ""))

        models_str = "、".join(models_list)
        qtys_str = "、".join(qtys_list)

        last_model = models_list[-1] if models_list else "未知"
        last_qty = qtys_list[-1] if qtys_list else "未知"

        # 构建详细确认提示
        msg = (
            f"您即将撤回上一步批量录入的数据，请确认：\n\n"
            f"【人员】{person}\n"
            f"【本次录入型号】{models_str}\n"
            f"【对应数量】{qtys_str}\n\n"
            f"⚠️ 注意：本次撤回将**整体撤销**这 {len(recs)} 个型号的操作。\n"
            f"其中最后录入的型号是【{last_model}】，数量是【{last_qty}】。\n\n"
            f"确认要撤回吗？"
        )

        reply = self._show_msg(QMessageBox.Question, "确认批量撤回", msg, QMessageBox.Yes | QMessageBox.No,
                               QMessageBox.No)
        if reply != QMessageBox.Yes:
            return

        self.setEnabled(False)
        QApplication.processEvents()

        undo_success_models = []

        try:
            wb = None
            try:
                wb = self.conn.app.Workbooks(recs[0].get("wb_name", ""))
            except Exception:
                wb = None
            if wb is None:
                wb = self.conn.get_active_workbook()
            if wb is None:
                self._show_msg(QMessageBox.Warning, "批量回退", "未检测到工作簿")
                return

            # 按倒序撤回，防止列号错乱
            for rec in reversed(recs):
                sh = wb.Sheets(rec["sheet_name"])

                # 查一下这个操作对应的型号，方便状态栏提示
                m_name = "未知型号"
                try:
                    val = sh.Cells(2, rec["col"]).Value
                    if val: m_name = str(val).strip()
                except:
                    pass

                if rec["inserted"]:
                    sh.Columns(rec["col"]).Delete()
                else:
                    old = rec.get("old_value")
                    is_empty = (old is None)
                    if not is_empty:
                        try:
                            if abs(float(old)) < 1e-9: is_empty = True
                        except (ValueError, TypeError):
                            is_empty = False
                    if is_empty:
                        sh.Cells(rec["row"], rec["col"]).ClearContents()
                    else:
                        sh.Cells(rec["row"], rec["col"]).Value = old

                undo_success_models.append(m_name)

                try:
                    self.manager._update_total(sh, wb.Name)
                except Exception:
                    pass
                if self.manager.undo_stack and self.manager.undo_stack[-1] is rec:
                    self.manager.undo_stack.pop()

            self.conn.save_active()
        except Exception as e:
            self._show_msg(QMessageBox.Warning, "批量回退", f"恢复失败：{e}")
            return
        finally:
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        # 确认恢复成功后才出栈（失败时保留，方便重试）
        if self.batch_history and self.batch_history[-1] is item:
            self.batch_history.pop()

        # 将界面恢复到被撤回的那个人的状态
        try:
            self.batch_index = self.batch_persons.index(person)
        except ValueError:
            self.batch_index = max(0, self.batch_index - 1)
        try:
            self.conn.activate_sheet(person)
            self._last_sheet = person
            self.refresh_sheets()
        except Exception as e:
            print("切换 sheet 失败:", e)

        self.txt_qty.clear()
        self.txt_qty.setFocus()
        total = len(self.batch_persons)
        idx = self.batch_index + 1

        # ★ 底部状态栏也详细显示撤回了什么
        success_models_str = "、".join(undo_success_models)
        self.log.setText(
            f"已撤销人员【{person}】的上一步批量录入。\n"
            f"成功移除了型号：{success_models_str}\n"
            f"当前进度回退至：{person}（{idx}/{total}），请重新输入型号和数量"
        )

    def _cancel_batch(self):
        self.batch_mode = False
        self.batch_persons = []
        self.batch_index = 0
        self.batch_model = ""
        self.batch_history = []
        self.btn_batch.setText("批量录入")
        self.txt_model.setPlaceholderText("")
        self.txt_qty.clear()
        self.log.setText("已退出批量录入（已录入的保留）")

    def do_select_price_file(self):
        last = self.settings.value("price_file", "", type=str)
        init_dir = os.path.dirname(last) if last else ""
        path, _ = QFileDialog.getOpenFileName(self, "选择单价表文件", init_dir,
                                              "Excel 文件 (*.xlsx *.xls);;所有文件 (*.*)")
        if not path: return
        self.settings.setValue("price_file", path)
        self.price_table.set_path(path)
        ok = self.price_table.load()
        if ok:
            self._scanned_workbooks.clear()
            self.log.setText(f"单价表已加载（{len(self.price_table.data)} 个型号）")
            wb_name = self.conn.get_workbook_name()
            if "干磨" in wb_name: self.try_scan_prices()
        else:
            self.log.setText(f"单价表加载失败：{self.price_table.error}")

    def do_reload_price_file(self):
        path = self.settings.value("price_file", "", type=str)
        if not path:
            self._show_msg(QMessageBox.Warning, "提示", "还没设置单价表路径，请先点'单价表'按钮选择文件。")
            return
        self.price_table.set_path(path)
        ok = self.price_table.load()
        if ok:
            self._scanned_workbooks.clear()
            self.log.setText(f"单价表已重新加载（{len(self.price_table.data)} 个型号）")
            wb_name = self.conn.get_workbook_name()
            if "干磨" in wb_name: self.try_scan_prices()
        else:
            self.log.setText(f"单价表加载失败：{self.price_table.error}")

    def try_scan_prices(self):
        if getattr(self, "_no_autosave", False):
            return
        wb_name = self.conn.get_workbook_name()
        if "干磨" not in wb_name or wb_name in self._scanned_workbooks or not self.price_table.loaded: return
        self._scanned_workbooks.add(wb_name)
        missing = self.manager.scan_and_fill_prices(wb_name)
        self._missing_prices = missing
        if missing:
            preview = "、".join(missing[:5])
            if len(missing) > 5: preview += f" 等 {len(missing)} 个"
            self.log.setText(f"未找到单价：{preview}")
        else:
            self.log.setText("单价已全部检查并填充")

    def do_check_missing_prices(self):
        wb_name = self.conn.get_workbook_name()
        if "干磨" not in wb_name:
            self._show_msg(QMessageBox.Warning, "提示", f"当前工作簿不是干磨表：{wb_name}")
            return
        missing_info, err = self.manager.find_missing_prices(wb_name)
        if err:
            self._show_msg(QMessageBox.Warning, "检查缺失单价", err)
            return
        if not missing_info:
            self._show_msg(QMessageBox.Information, "检查缺失单价", "所有型号都能在单价表中找到单价。")
            self.log.setText("检查缺失单价：无缺失")
            return
        lines = []
        for model, occurrences in missing_info.items():
            if occurrences:
                parts = []
                for person, days in occurrences.items():
                    if days:
                        days_str = ",".join(map(str, days))
                        parts.append(f"{person}({days_str}号)")
                    else:
                        parts.append(f"{person}(仅表头)")
                lines.append(f"· {model}  →  {'；'.join(parts)}")
            else:
                lines.append(f"· {model}  →  未找到是谁填的")
        msg = f"以下 {len(missing_info)} 个型号没有单价：\n\n" + "\n".join(lines)
        if len(msg) > 4000: msg = msg[:4000] + "\n\n……（内容过多，已截断，请补齐单价后重新检查）"
        self._show_msg(QMessageBox.Information, "检查缺失单价", msg)
        self.log.setText(f"缺失单价：共 {len(missing_info)} 个型号")

    def do_verify_formulas(self):
        if self.conn.app is None:
            self._show_msg(QMessageBox.Warning, "提示", "未连接到 WPS，请先打开需要检查的表格。")
            return

        try:
            all_wbs = self._all_workbooks()
        except Exception as e:
            self._show_msg(QMessageBox.Warning, "提示", f"获取已打开工作簿失败：{e}")
            return

        if not all_wbs:
            self._show_msg(QMessageBox.Information, "提示", "当前没有打开任何工作簿，请先打开需要检查的文件。")
            return

        target_wbs = []
        wb_names = []
        skipped_names = []
        # 只处理打磨类产量表，避免改到排单表、生产报表等无关文件
        for wb in all_wbs:
            try:
                name = wb.Name
            except Exception:
                continue
            if self.manager.is_damo_workbook_name(name):
                target_wbs.append(wb)
                wb_names.append(name)
            else:
                skipped_names.append(name)

        if not target_wbs:
            self._show_msg(QMessageBox.Warning, "提示",
                           "没有可检查的打磨类工作簿。\n"
                           f"已跳过：{'、'.join(skipped_names) if skipped_names else '无'}")
            return

        # ★ 优化提示框：将所有的表名都列出来，方便确认
        preview = "\n".join(f" · {n}" for n in wb_names)
        reply = self._show_msg(QMessageBox.Question, "批量检查修正公式",
                               f"即将检查当前打开的全部 {len(target_wbs)} 个工作簿的所有 sheet 公式：\n\n{preview}\n\n是否继续？",
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes)
        if reply != QMessageBox.Yes: return

        total_fixes = []
        self.setEnabled(False)
        QApplication.processEvents()
        try:
            for wb in target_wbs:
                try:
                    # 调用底层逻辑检查并修正
                    fixes = self.manager.verify_workbook(wb)
                    if fixes:
                        for f in fixes: total_fixes.append(f"[{wb.Name}] {f}")
                except Exception as e:
                    print(f"检查工作簿 {wb.Name} 时出错：{e}")
        finally:
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        if total_fixes:
            preview_fixes = "\n".join(total_fixes[:15])
            if len(total_fixes) > 15: preview_fixes += f"\n... 等共 {len(total_fixes)} 处"
            self._show_msg(QMessageBox.Information, "检查修正完成",
                           f"全部检查完成，共修正 {len(total_fixes)} 处公式：\n\n{preview_fixes}")
            self.log.setText(f"已修正 {len(target_wbs)} 个文件的公式，共计 {len(total_fixes)} 处")
        else:
            self._show_msg(QMessageBox.Information, "检查修正完成", "检查完毕，所有公式均符合规范，无需修正。")
            self.log.setText(f"已检查 {len(target_wbs)} 个文件，无修正")
        self.refresh_sheets()

    def do_check_margins(self):
        if self.conn.app is None:
            self._show_msg(QMessageBox.Warning, "提示", "未连接到 WPS，请先打开需要检查的表格。")
            return

        try:
            all_wbs = self._all_workbooks()
        except Exception as e:
            self._show_msg(QMessageBox.Warning, "提示", f"获取已打开工作簿失败：{e}")
            return

        if not all_wbs:
            self._show_msg(QMessageBox.Information, "提示", "当前没有打开任何工作簿，请先打开需要检查的文件。")
            return

        # 只处理打磨类产量表
        target_wbs = []
        wb_names = []
        skipped_names = []
        for wb in all_wbs:
            try:
                name = wb.Name
            except Exception:
                continue
            if self.manager.is_damo_workbook_name(name):
                target_wbs.append(wb)
                wb_names.append(name)
            else:
                skipped_names.append(name)

        if not target_wbs:
            self._show_msg(QMessageBox.Warning, "提示",
                           "没有可检查的打磨类工作簿。\n"
                           f"已跳过：{'、'.join(skipped_names) if skipped_names else '无'}")
            return

        preview = "\n".join(f" · {n}" for n in wb_names)
        reply = self._show_msg(QMessageBox.Question, "批量检查排版",
                               f"即将检查 {len(target_wbs)} 个打磨工作簿的排版：\n\n{preview}\n\n（检查项：左边距 2cm，其余边距 1cm，横向打印）\n\n是否继续？",
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes)
        if reply != QMessageBox.Yes: return

        self.setEnabled(False)
        QApplication.processEvents()

        all_non_compliant = []
        has_error = False
        error_msg = ""

        try:
            # 1. 遍历打磨工作簿，先只检查不修改
            for wb in target_wbs:
                try:
                    wb_name = wb.Name
                    ok, non_compliant, err = self.manager.check_and_fix_margins(wb=wb, fix=False)
                    if not ok:
                        has_error = True
                        error_msg += f"[{wb_name}] {err}\n"
                    else:
                        for sh_name in non_compliant:
                            all_non_compliant.append((wb_name, sh_name))
                except Exception as e:
                    has_error = True
                    error_msg += f"[{wb.Name}] 检查异常：{e}\n"
        finally:
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        if has_error:
            self._show_msg(QMessageBox.Warning, "检查排版", f"检查过程中出现错误：\n{error_msg}")
            return

        if not all_non_compliant:
            self._show_msg(QMessageBox.Information, "检查排版",
                           f"{len(target_wbs)} 个打磨工作簿的所有 sheet 排版均符合要求：\n· 左边距 2cm，其余边距 1cm\n· 横向打印")
            self.log.setText("检查排版：全部符合要求")
            return

        # 2. 整理不符合要求的 sheet 列表
        preview_lines = []
        for wb_name, sh_name in all_non_compliant[:15]:
            preview_lines.append(f" · 【{wb_name}】{sh_name}")
        if len(all_non_compliant) > 15:
            preview_lines.append(f" ... 等共计 {len(all_non_compliant)} 个 sheet")

        preview_str = "\n".join(preview_lines)

        reply = self._show_msg(QMessageBox.Question, "检查排版",
                               f"发现以下 {len(all_non_compliant)} 个 sheet 的排版不符合要求：\n{preview_str}\n\n是否统一修改为（左边距 2cm，右/上/下边距 1cm）且【横向打印】？",
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes)
        if reply != QMessageBox.Yes: return

        # 3. 遍历打磨工作簿，执行修改并保存
        self.setEnabled(False)
        QApplication.processEvents()

        fix_errors = ""

        try:
            for wb in target_wbs:
                try:
                    ok, _, err2 = self.manager.check_and_fix_margins(wb=wb, fix=True)
                    if not ok:
                        fix_errors += f"[{wb.Name}] {err2}\n"
                    else:
                        # 逐个保存工作簿
                        try:
                            self.conn.app.DisplayAlerts = False
                            wb.Save()
                            self.conn.app.DisplayAlerts = True
                        except Exception:
                            pass
                except Exception as e:
                    fix_errors += f"[{wb.Name}] 修改异常：{e}\n"
        finally:
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        if fix_errors:
            self._show_msg(QMessageBox.Warning, "修正排版", f"部分修改失败：\n{fix_errors}")
            self.log.setText("部分排版修正失败")
        else:
            self._show_msg(QMessageBox.Information, "检查排版",
                           f"全部修改完成，共修复 {len(all_non_compliant)} 个 sheet 的排版。")
            self.log.setText(f"排版修正完成，共修复 {len(all_non_compliant)} 个 sheet")

        self.refresh_sheets()

    def on_opacity_changed(self, value):
        self._apply_opacity(value)
        self.lbl_opacity.setText(f"{value}%")
        self.settings.setValue("opacity", value)

    def _apply_opacity(self, value):
        try:
            self.setWindowOpacity(value / 100.0)
        except Exception as e:
            print("设置透明度失败:", e)

    def _refocus(self):
        try:
            self.activateWindow()
            self.raise_()
            self.txt_model.setFocus()
        except Exception:
            pass

    def eventFilter(self, obj, event):
        if event.type() == QEvent.KeyPress:
            key = event.key()
            if self.batch_mode and key == Qt.Key_Z and event.modifiers() == Qt.ControlModifier:
                self.do_undo()
                return True
            if self.batch_mode and key == Qt.Key_Escape:
                reply = self._show_msg(QMessageBox.Question, "退出批量录入",
                                       f"当前进度：{self.batch_index + 1}/{len(self.batch_persons)}\n已录入的会保留，未录入的跳过。\n\n是否退出批量录入？",
                                       QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
                if reply == QMessageBox.Yes: self._cancel_batch()
                return True
            if obj is self.txt_day:
                if key == Qt.Key_Down:
                    self.txt_model.setFocus()
                    return True
            elif obj is self.txt_model:
                if key == Qt.Key_Up:
                    self.txt_day.setFocus()
                    return True
                if key == Qt.Key_Down:
                    self.txt_qty.setFocus()
                    return True
            elif obj is self.txt_qty:
                if key == Qt.Key_Up:
                    self.txt_model.setFocus()
                    return True
        return super().eventFilter(obj, event)

    def monitor_wps(self):
        if self.conn is None or self._restoring or self.batch_mode: return

        if self.conn.app is None:
            # 如果彻底断了，才去重连
            self.conn.connect()
            return

        try:
            # 如果当前没表格，静默等待，绝不切断连接，绝不重开进程！
            if self.conn.app.Workbooks.Count == 0:
                if self._last_workbook != "":
                    self._last_workbook = ""
                    self._last_sheet = ""
                    self.lbl_status.setText("当前工作簿：-    当前人员：-")
                return
        except Exception:
            return

        try:
            wb = self.conn.get_active_workbook()
        except Exception:
            return
        if wb is None:
            return
        try:
            wb_name = wb.Name
            active = self.conn.get_active_sheet_name()
        except Exception:
            return

        if wb_name != self._last_workbook:
            self._last_workbook = wb_name
            last_sheet = self.settings.value(f"last_sheet_for_{wb_name}", "", type=str)
            self._last_sheet = active
            self.refresh_sheets()
            QTimer.singleShot(1500, self.try_scan_prices)
            if last_sheet:
                QTimer.singleShot(500, lambda w=wb_name, s=last_sheet: self._delayed_restore(w, s))
            return

        if active != self._last_sheet:
            self._last_sheet = active
            try:
                self.settings.setValue(f"last_sheet_for_{wb_name}", active)
            except Exception:
                pass
            self.refresh_sheets()

    def _delayed_restore(self, wb_name, sheet_name):
        if self._restoring or self.batch_mode: return
        try:
            current_wb = self.conn.get_workbook_name()
        except Exception:
            return
        if current_wb != wb_name: return
        try:
            all_sheets = self.conn.get_sheet_names()
        except Exception:
            return
        if sheet_name not in all_sheets: return
        try:
            active = self.conn.get_active_sheet_name()
        except Exception:
            return
        first_sheet = all_sheets[0] if all_sheets else ""
        if active != first_sheet and active != sheet_name: return
        if active == sheet_name: return

        self._restoring = True
        try:
            self.conn.activate_sheet(sheet_name)
            self._last_sheet = sheet_name
            try:
                self.settings.setValue(f"last_sheet_for_{wb_name}", sheet_name)
            except Exception:
                pass
        except Exception as e:
            print("延时恢复 sheet 失败:", e)
        finally:
            self._restoring = False
        self.refresh_sheets()

    def refresh_sheets(self):
        if self.conn.app is None:
            self.conn.connect()

        wb = self.conn.get_active_workbook()
        if wb is None:
            self.lbl_status.setText("当前工作簿：-（未打开表格，请点击【批量打开表格】）")
            return

        names = self.conn.get_sheet_names()
        current_items = [self.cbo_sheet.itemText(i) for i in range(self.cbo_sheet.count())]
        if current_items != names:
            self.cbo_sheet.blockSignals(True)
            self.cbo_sheet.clear()
            self.cbo_sheet.addItems(names)
            self.cbo_sheet.blockSignals(False)
        wb_name = self.conn.get_workbook_name()
        active = self.conn.get_active_sheet_name()
        self.lbl_status.setText(f"当前工作簿：{wb_name}    当前人员：{active}")
        if active in names and self.cbo_sheet.currentText() != active:
            self.cbo_sheet.blockSignals(True)
            self.cbo_sheet.setCurrentText(active)
            self.cbo_sheet.blockSignals(False)

    def on_sheet_activated(self, index):
        text = self.cbo_sheet.currentText().strip()
        if not text: return
        all_sheets = [self.cbo_sheet.itemText(i) for i in range(self.cbo_sheet.count())]
        if text in all_sheets: self._switch_to_sheet(text)

    def on_wheel_navigate(self, direction):
        if direction == 0: return
        try:
            active = self.conn.get_active_sheet_name()
        except Exception:
            return
        names = [self.cbo_sheet.itemText(i) for i in range(self.cbo_sheet.count())]
        if not names: return
        if active not in names:
            self.refresh_sheets()
            names = [self.cbo_sheet.itemText(i) for i in range(self.cbo_sheet.count())]
            if active not in names: return
        cur_idx = names.index(active)
        new_idx = cur_idx + direction
        if new_idx < 0 or new_idx >= len(names): return
        self._switch_to_sheet(names[new_idx])

    def _switch_to_sheet(self, name):
        wb_name = self.conn.get_workbook_name()
        if wb_name:
            try:
                self.settings.setValue(f"last_sheet_for_{wb_name}", name)
            except Exception:
                pass
        try:
            self.conn.activate_sheet(name)
        except Exception as e:
            print("切换 sheet 失败:", e)
            return
        self._last_sheet = name
        self.refresh_sheets()
        QTimer.singleShot(50, self._refocus)
        QTimer.singleShot(200, self._refocus)

    def _get_current_sheet(self):
        active = self.conn.get_active_sheet_name()
        if active: return active
        text = self.cbo_sheet.currentText().strip()
        return text if text else None

    def do_entry(self):
        if self.batch_mode:
            self.do_batch_entry()
            return

        sheet = self._get_current_sheet()
        if not sheet:
            self._show_msg(QMessageBox.Warning, "提示", "未检测到 WPS 活动 sheet。")
            return

        models_str = self.txt_model.text().strip()
        qty_str = self.txt_qty.text().strip()

        models = _split_list(models_str)
        qty_exprs = _split_list(qty_str)

        if not models:
            self._show_msg(QMessageBox.Warning, "提示", "请输入型号。")
            return
        if not qty_exprs:
            self._show_msg(QMessageBox.Warning, "提示", "请输入数量。")
            return

        # ★ 极度重要：型号个数必须与数量个数完全一致
        if len(models) != len(qty_exprs):
            self._show_msg(
                QMessageBox.Warning,
                "数量不匹配",
                f"您输入了 {len(models)} 个型号，却输入了 {len(qty_exprs)} 个数量。\n"
                f"请确保型号与数量一一对应（例如：型号 [123, 321]，数量 [22, 33]）。\n"
                f"为防止数据错乱，本次不执行任何录入，请修改后重试。"
            )
            return

        self.setEnabled(False)
        QApplication.processEvents()

        success_count = 0
        fail_msgs = []
        last_msg = ""

        try:
            if self.conn.app:
                self.conn.app.ScreenUpdating = False

            for m, q in zip(models, qty_exprs):
                ok, msg = self.manager.entry(sheet, self.txt_day.text(), m, q)
                if ok:
                    success_count += 1
                    last_msg = msg
                else:
                    fail_msgs.append(f"[{m}: {q}] {msg}")

            if success_count > 0:
                self.conn.save_active()
                self._no_autosave = False
                self._unsaved_clean_wbs = []
        finally:
            if self.conn.app:
                self.conn.app.ScreenUpdating = True
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        if fail_msgs:
            self._show_msg(QMessageBox.Warning, "部分录入失败", "\n".join(fail_msgs))

        if success_count > 0:
            self.log.setText(f"批量录入完成，共成功 {success_count} 个型号。\n最后一条：{last_msg}")

            wb_name = self.conn.get_workbook_name()
            if wb_name and sheet:
                try:
                    self.settings.setValue(f"last_sheet_for_{wb_name}", sheet)
                except Exception:
                    pass
            self.settings.setValue("last_day", self.txt_day.text())
            if models:
                self.settings.setValue("last_model", models[0])
                self.txt_model.setPlaceholderText(f"上次填过：{models[0]}（空着不算填）")

            self.txt_qty.clear()
            self.txt_model.clear()
            self.txt_model.setFocus()
            self.refresh_sheets()
            QTimer.singleShot(50, self._refocus)
        else:
            self._show_msg(QMessageBox.Warning, "录入失败", "所有型号录入均失败。")

    def do_undo(self):
        if self.batch_mode and self.batch_history:
            self.do_batch_undo()
            return
        if not self.manager.undo_stack:
            self._show_msg(QMessageBox.Information, "撤回", "没有可撤回的操作。")
            return

        item = self.manager.undo_stack[-1]
        wb_name = item.get("wb_name", "未知工作簿")
        sheet_name = item["sheet_name"]
        row = item["row"]
        col = item["col"]

        # ★ 核心修复：动态反查型号名
        model_name = "未知型号"
        if not item["inserted"]:
            try:
                wb = self.conn.get_active_workbook()
                if wb:
                    sh = wb.Sheets(sheet_name)
                    val = sh.Cells(2, col).Value
                    if val: model_name = str(val).strip()
            except:
                pass
        else:
            model_name = item.get("extra", {}).get("display_name", "未知型号")
            model_name = f"{model_name} (新插入列)"

        if item["inserted"]:
            action_desc = f"【删除新插入的列】：\n工作簿《{wb_name}》 -> 人员 [{sheet_name}] -> 型号 {model_name}"
        else:
            old_val = item["old_value"] if item["old_value"] is not None else "空"
            new_val = item.get("new_value") if item.get("new_value") is not None else "空"
            action_desc = f"【数据修改】：\n工作簿《{wb_name}》 -> 人员 [{sheet_name}] -> 型号 {model_name} 的第 {row} 行\n将“{new_val}”恢复为“{old_val}”"

        reply = self._show_msg(QMessageBox.Question, "撤回确认", f"即将撤回以下操作，是否继续？\n\n{action_desc}",
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes)
        if reply != QMessageBox.Yes: return

        self.setEnabled(False)
        QApplication.processEvents()
        try:
            ok, msg = self.manager.undo()
        finally:
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        self.log.setText(msg)
        if not ok:
            self._show_msg(QMessageBox.Warning, "撤回失败", msg)
        else:
            self.refresh_sheets()

    def do_redo(self):
        if self.batch_mode:
            self._show_msg(QMessageBox.Warning, "提示", "批量录入模式下暂不支持重做。")
            return
        if not self.manager.redo_stack:
            self._show_msg(QMessageBox.Information, "重做", "没有可重做的操作。")
            return

        item = self.manager.redo_stack[-1]
        wb_name = item.get("wb_name", "未知工作簿")
        sheet_name = item["sheet_name"]
        row = item["row"]
        col = item["col"]

        model_name = "未知型号"
        if not item["inserted"]:
            try:
                wb = self.conn.get_active_workbook()
                if wb:
                    sh = wb.Sheets(sheet_name)
                    val = sh.Cells(2, col).Value
                    if val: model_name = str(val).strip()
            except:
                pass
        else:
            model_name = item.get("extra", {}).get("display_name", "未知型号")
            model_name = f"{model_name} (新插入列)"

        if item["inserted"]:
            action_desc = f"【重新插入列】：\n工作簿《{wb_name}》 -> 人员 [{sheet_name}] -> 型号 {model_name}"
        else:
            new_val = item.get("new_value") if item.get("new_value") is not None else "空"
            action_desc = f"【重新写入】：\n工作簿《{wb_name}》 -> 人员 [{sheet_name}] -> 型号 {model_name} 的第 {row} 行\n将改回“{new_val}”"

        reply = self._show_msg(QMessageBox.Question, "回退确认", f"即将回退以下操作，是否继续？\n\n{action_desc}",
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes)
        if reply != QMessageBox.Yes: return

        self.setEnabled(False)
        QApplication.processEvents()
        try:
            ok, msg = self.manager.redo()
        finally:
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        self.log.setText(msg)
        if not ok:
            self._show_msg(QMessageBox.Warning, "重做失败", msg)
        else:
            self.refresh_sheets()

    def do_multi(self):
        names = self.conn.get_sheet_names()
        current_day = self.txt_day.text().strip()
        dlg = MultiDialog(names, self.settings, self.manager, default_day=current_day, parent=self)
        dlg.exec()
        self.refresh_sheets()

    def do_add_person(self):
        name, ok = QInputDialog.getText(self, "新增人员", "请输入人员姓名：")
        if ok and name.strip():
            ok, msg = self.manager.add_person(name.strip())
            self.log.setText(msg)
            if not ok:
                self._show_msg(QMessageBox.Warning, "新增人员", msg)
            else:
                self.refresh_sheets()

    def do_clean_empty_sheets(self):
        """清理离职表：只删“有型号列、但 3~33 行整月没数据”的表。
        只有日期列的新建人员表不会被删。
        """
        from collections import defaultdict

        if self.conn.app is None:
            self._show_msg(QMessageBox.Warning, "提示", "未连接到 WPS，请先打开需要检查的表格。")
            return

        try:
            all_wbs = self._all_workbooks()
        except Exception as e:
            self._show_msg(QMessageBox.Warning, "提示", f"获取已打开工作簿失败：{e}")
            return

        if not all_wbs:
            self._show_msg(QMessageBox.Information, "提示", "当前没有打开任何工作簿。")
            return

        targets = []
        skipped_names = []
        for wb in all_wbs:
            try:
                nm = str(wb.Name)
            except Exception:
                continue
            if self.manager.is_damo_workbook_name(nm):
                targets.append(wb)
            else:
                skipped_names.append(nm)

        if not targets:
            self._show_msg(
                QMessageBox.Warning, "清理离职表",
                "没有可处理的打磨类工作簿。\n"
                f"已跳过：{'、'.join(skipped_names) if skipped_names else '无'}"
            )
            return

        self.setEnabled(False)
        QApplication.processEvents()

        all_empty = []
        all_headerless = []
        has_error = False
        error_msg = ""

        try:
            for wb in targets:
                try:
                    empty, headerless, err = self.manager.find_empty_sheets(wb=wb)
                    if err:
                        has_error = True
                        error_msg += f"[{wb.Name}] {err}\n"
                    else:
                        for sh_name in empty:
                            all_empty.append((wb, sh_name))
                        for sh_name in headerless:
                            all_headerless.append((wb.Name, sh_name))
                except Exception as e:
                    has_error = True
                    error_msg += f"[{wb.Name}] 检查异常：{e}\n"
        finally:
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        if has_error:
            self._show_msg(QMessageBox.Warning, "清理离职表", f"检查过程中出现错误：\n{error_msg}")
            return

        if not all_empty:
            msg = f"已检查 {len(targets)} 个打磨工作簿，没有可删除的离职表。"
            if all_headerless:
                lines = [f"    · 【{wn}】{sn}" for wn, sn in all_headerless[:20]]
                msg += "\n\n以下表只有日期列（多半是新建人员），已跳过不删：\n" + "\n".join(lines)
            self._show_msg(QMessageBox.Information, "清理离职表", msg)
            self.log.setText("清理离职表：没有可删除的表")
            return

        grouped = defaultdict(list)
        for wb, sh in all_empty:
            grouped[wb.Name].append(sh)

        preview_lines = []
        for wb_name, sh_list in grouped.items():
            preview_lines.append(f"【{wb_name}】共 {len(sh_list)} 个空表：")
            for sh_name in sh_list[:8]:
                preview_lines.append(f"    · {sh_name}")
            if len(sh_list) > 8:
                preview_lines.append("    ... 等")
            preview_lines.append("")

        preview_str = "\n".join(preview_lines)
        msg = (f"发现以下空表（有型号列表头，但 3~33 行整月没有数据）：\n\n{preview_str}\n"
               "是否删除这些 sheet？删除后会立即保存。")
        if all_headerless:
            msg += ("\n\n另外，以下表只有日期列（新建人员/空表），已自动跳过不删：\n"
                    + "\n".join(f"    · 【{wn}】{sn}" for wn, sn in all_headerless[:20]))

        reply = self._show_msg(QMessageBox.Question, "清理离职表", msg,
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if reply != QMessageBox.Yes:
            self.log.setText("已取消清理。")
            return

        self.setEnabled(False)
        QApplication.processEvents()

        fix_errors = ""
        total_deleted = 0

        try:
            for wb in targets:
                sh_list = grouped.get(wb.Name, [])
                if not sh_list:
                    continue
                ok, msg2 = self.manager.delete_sheets(wb=wb, sheet_names=sh_list)
                if ok:
                    total_deleted += len(sh_list)
                    try:
                        self.conn.app.DisplayAlerts = False
                        wb.Save()
                        self.conn.app.DisplayAlerts = True
                    except Exception:
                        pass
                else:
                    fix_errors += f"[{wb.Name}] {msg2}\n"
        finally:
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        if fix_errors:
            self._show_msg(QMessageBox.Warning, "清理离职表", f"部分清理失败：\n{fix_errors}")
            self.log.setText("部分清理离职表失败")
        else:
            extra = f"（另有 {len(all_headerless)} 个只有日期列的表已跳过）" if all_headerless else ""
            self._show_msg(QMessageBox.Information, "清理离职表",
                           f"全部清理完成，共删除了 {total_deleted} 个空表。{extra}")
            self.log.setText(f"清理离职表：已删除 {total_deleted} 个空表")
        self.refresh_sheets()

    def do_clean_empty(self):
        """一键清理所有打开着的打磨类产量表里的空列。

        规则：
          * 只删第 3~33 行完全没有数据（数字/文字）的列；
          * “时间/样品”列永不删除；
          * 整月无数据的表默认跳过，可在确认框里勾选强制清理；
          * 删完不保存，检查后自己 Ctrl+S；删错就关闭不保存。
        """
        import time

        if self.conn.app is None:
            self._show_msg(QMessageBox.Warning, "提示", "未连接到 WPS，请先打开需要检查的表格。")
            return

        try:
            all_wbs = self._all_workbooks()
        except Exception as e:
            self._show_msg(QMessageBox.Warning, "提示", f"获取已打开工作簿失败：{e}")
            return

        if not all_wbs:
            self._show_msg(QMessageBox.Information, "提示", "当前没有打开任何工作簿。")
            return

        # 1) 按文件名 + 表结构挑出打磨类工作簿；跳过的记录原因
        targets = []
        skipped = []
        for wb in all_wbs:
            try:
                nm = str(wb.Name)
            except Exception:
                continue
            if not self.manager.is_damo_workbook_name(nm):
                skipped.append((nm, "文件名不是 干磨/水磨/抛光/喷砂/修帽子/自动打磨"))
                continue

            found = False
            err = ""
            for _ in range(3):
                try:
                    for sh in wb.Sheets:
                        if self.manager.sheet_is_damo_layout(sh):
                            found = True
                            break
                    err = ""
                    break
                except Exception as e:
                    err = str(e)
                    time.sleep(0.2)
            if found:
                targets.append(wb)
            else:
                reason = "没有找到打磨表结构（A2=日期、A3~A33=1~31）"
                if err:
                    reason += f"，读取报错：{err}"
                skipped.append((nm, reason))

        if not targets:
            names_all = []
            for wb in all_wbs:
                try:
                    names_all.append(str(wb.Name))
                except Exception:
                    pass
            self._show_msg(
                QMessageBox.Warning, "清理空列",
                "没有找到可清理的打磨类产量表。\n\n"
                "只处理文件名包含【干磨/水磨/抛光/喷砂/修帽子/自动打磨/打磨】的工作簿，"
                "并且表里要有“A2=日期、A3~A33=1~31”的结构。\n\n"
                f"当前打开的工作簿：{'、'.join(names_all) if names_all else '无'}\n\n"
                "提示：这里只统计当前连接的这一个 WPS 实例；如果还有表没显示，"
                "请确认它们都开在同一个 WPS 窗口里。"
            )
            return

        self.setEnabled(False)
        QApplication.processEvents()

        all_items = []
        all_empty_items = []
        empty_sheets = []
        empty_col_count = {}
        errors = []
        checked_names = []

        try:
            for wb in targets:
                try:
                    wn = str(wb.Name)
                except Exception:
                    wn = "?"
                checked_names.append(wn)
                try:
                    info, err = self.manager.scan_empty_columns(wb=wb)
                except Exception as e:
                    errors.append(f"[{wn}] 检查异常：{e}")
                    continue
                if err:
                    errors.append(f"[{wn}] {err}")
                    continue

                for it in info["items"]:
                    it["wb"] = wb
                    all_items.append(it)
                for it in info["empty_items"]:
                    it["wb"] = wb
                    all_empty_items.append(it)
                for sn in info["empty_sheets"]:
                    empty_sheets.append((wn, sn))
                    empty_col_count[(wn, sn)] = empty_col_count.get((wn, sn), 0) + 1
        finally:
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        if errors:
            self._show_msg(QMessageBox.Warning, "清理空列",
                           "检查过程中出现错误：\n" + "\n".join(errors))
            return

        if not all_items and not all_empty_items:
            lines = [f"已检查 {len(targets)} 个工作簿：{'、'.join(checked_names)}", ""]
            if skipped:
                lines.append("已跳过：")
                for nm, reason in skipped:
                    lines.append(f"    · {nm}：{reason}")
            else:
                lines.append("这些表里没有发现可以清理的空列。")
            self._show_msg(QMessageBox.Information, "清理空列", "\n".join(lines))
            self.log.setText("清理空列：没有可清理的空列")
            return

        # 2) 预览
        grouped = {}
        for it in all_items:
            key = (it["wb"].Name, it["sheet"])
            grouped.setdefault(key, []).append(it["name"])

        lines = [f"将检查 {len(targets)} 个工作簿：{'、'.join(checked_names)}", ""]
        if skipped:
            lines.append("已跳过：")
            for nm, reason in skipped:
                lines.append(f"    · {nm}：{reason}")
            lines.append("")

        for (wb_name, sheet_name), names in grouped.items():
            lines.append(f"【{wb_name} - {sheet_name}】共 {len(names)} 列")
            for n in names:
                lines.append(f"    · {n}")
            lines.append("")

        if empty_sheets:
            lines.append("【整月无数据的表（默认不删，可在下面勾选）】")
            for wn, sn in empty_sheets:
                lines.append(f"    · {wn} - {sn}（{empty_col_count.get((wn, sn), 0)} 列）")
            lines.append("")

        preview = "\n".join(lines)
        sheet_count = len(grouped)

        dlg = CleanEmptyDialog(preview, len(all_items), sheet_count,
                               len(empty_sheets), len(all_empty_items), parent=self)
        dlg.setWindowTitle("批量清理空列")
        if dlg.exec() != QDialog.Accepted:
            self.log.setText("已取消清理。")
            return

        items_to_delete = list(all_items)
        if dlg.include_empty():
            items_to_delete.extend(all_empty_items)

        if not items_to_delete:
            self._show_msg(QMessageBox.Information, "清理空列",
                           "没有勾选任何要删除的列（整月无数据的表默认不删）。")
            return

        self.setEnabled(False)
        QApplication.processEvents()

        fail_msgs = []
        total_deleted = 0
        touched = []
        try:
            for wb in targets:
                wb_items = [it for it in items_to_delete if it["wb"] is wb]
                if not wb_items:
                    continue
                ok, msg2 = self.manager.do_delete_columns_batch(wb=wb, items=wb_items)
                if ok:
                    total_deleted += len(wb_items)
                    touched.append(wb)
                else:
                    fail_msgs.append(f"[{wb.Name}] {msg2}")
        finally:
            try:
                self.conn.app.ScreenUpdating = True
                self.conn.app.DisplayAlerts = True
                self.conn.app.Calculation = -4105
            except Exception:
                pass
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        try:
            self.manager._model_cache.clear()
        except Exception:
            pass

        # ★ 关掉“自动保存类”的后台动作（自动填单价等），保证删完不会偷偷保存
        if touched:
            self._no_autosave = True
            self._unsaved_clean_wbs = list(touched)

        self.refresh_sheets()

        if fail_msgs:
            self._show_msg(QMessageBox.Warning, "清理空列",
                           "部分清理失败：\n" + "\n".join(fail_msgs))
            self.log.setText("部分清理空列失败（未保存）")
            return

        self.log.setText(
            f"清理空列：已删除 {total_deleted} 个空列（未保存）。\n"
            f"检查过：{'、'.join(checked_names)}\n"
            + (f"已跳过：{'、'.join(n for n, _ in skipped)}" if skipped else "")
        )
        more = ""
        if skipped:
            more = "\n已跳过（不是打磨表）：" + "、".join(n for n, _ in skipped)
        self._show_msg(
            QMessageBox.Information,
            "清理空列完成（未保存）",
            f"已删除 {total_deleted} 个空列，涉及 {len(set(k[1] for k in grouped))} 个 sheet、"
            f"{len(touched)} 个工作簿。\n"
            f"检查范围：{'、'.join(checked_names)}{more}\n"
            f"（如果少了某些表，请把它们合到同一个 WPS 窗口里再试）\n\n"
            "★ 本次没有自动保存文件，后台的“自动填单价”也已暂停。\n"
            "请在 WPS 里检查，确认没问题后自己按 Ctrl+S 保存；\n"
            "如果删错了，直接关闭文件并选择“不保存”，数据就还在。"
        )

    def do_make_summary(self):
        wb_name = self.conn.get_workbook_name()
        if "修帽子" not in wb_name:
            self._show_msg(QMessageBox.Warning, "提示", f"当前工作簿不是修帽子表：{wb_name}")
            return
        reply = self._show_msg(QMessageBox.Question, "修帽子合计统计", "将按 sheet 顺序生成合计，是否继续？",
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if reply != QMessageBox.Yes: return

        self.setEnabled(False)
        QApplication.processEvents()
        try:
            ok, msg = self.manager.make_summary()
        finally:
            self.setEnabled(True)
            self.activateWindow()
            QApplication.processEvents()

        self.log.setText(msg)
        if not ok:
            self._show_msg(QMessageBox.Warning, "修帽子合计统计", msg)
        else:
            try:
                self.conn.activate_sheet("合计")
            except Exception as e:
                print("切换到合计 sheet 失败:", e)
            self._show_msg(QMessageBox.Information, "修帽子合计统计", msg)
            self.refresh_sheets()

    def do_query_date(self):
        dlg = QueryDateDialog(self.conn, self)
        dlg.exec()

    def do_global_query(self):
        dlg = GlobalQueryDialog(self.conn, self)
        dlg.exec()

    def do_clear_day(self):
        names = self.conn.get_sheet_names()
        if not names:
            self._show_msg(QMessageBox.Warning, "提示", "当前工作簿没有可用的人员 sheet。")
            return
        dlg = QDialog(self)
        dlg.setWindowTitle("清空某日数据")
        dlg.resize(320, 400)
        layout = QVBoxLayout(dlg)
        layout.addWidget(QLabel("请输入要清空的日期（几号）："))
        txt_day = QLineEdit()
        txt_day.setPlaceholderText("如 27")
        txt_day.setValidator(QIntValidator(1, 31, self))  # 限制只能输入 1-31
        layout.addWidget(txt_day)
        layout.addWidget(QLabel("勾选要清空的人员（可多选）："))
        lst = QListWidget()
        lst.setSelectionMode(QListWidget.MultiSelection)
        for name in names: lst.addItem(QListWidgetItem(name))
        layout.addWidget(lst)
        lbl_count = QLabel("已选 0 人")
        lbl_count.setStyleSheet("color: #0078D7;")
        layout.addWidget(lbl_count)

        def _update_person_count():
            try:
                lbl_count.setText(f"已选 {len(lst.selectedItems())} 人（共 {lst.count()} 人）")
            except Exception:
                pass

        lst.itemSelectionChanged.connect(_update_person_count)
        _update_person_count()
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        layout.addWidget(btns)
        if dlg.exec() == QDialog.Accepted:
            day = txt_day.text().strip()
            selected = [i.text() for i in lst.selectedItems()]
            if not day or not selected:
                self._show_msg(QMessageBox.Warning, "提示", "日期和人员不能为空。")
                return
            reply = self._show_msg(QMessageBox.Question, "确认",
                                   f"确定要清空 {day} 号这 {len(selected)} 人的所有工序数据吗？（不可撤销）",
                                   QMessageBox.Yes | QMessageBox.No)
            if reply != QMessageBox.Yes: return
            self.setEnabled(False)
            QApplication.processEvents()
            try:
                ok, msg = self.manager.clear_day_data(selected, day)
            finally:
                self.setEnabled(True)
                self.activateWindow()
                QApplication.processEvents()
            self._show_msg(QMessageBox.Information, "完成", msg)
            self.refresh_sheets()

    def do_replace_model(self):
        dlg = QDialog(self)
        dlg.setWindowTitle("修改表头型号")
        dlg.resize(300, 180)
        layout = QFormLayout(dlg)
        edit_old = QLineEdit()
        edit_old.setPlaceholderText("如 22.5")
        layout.addRow("旧型号：", edit_old)
        edit_new = QLineEdit()
        edit_new.setPlaceholderText("如 225")
        layout.addRow("新型号：", edit_new)
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        layout.addWidget(btns)
        if dlg.exec() == QDialog.Accepted:
            old_m = edit_old.text().strip()
            new_m = edit_new.text().strip()
            if not old_m or not new_m:
                self._show_msg(QMessageBox.Warning, "提示", "不能为空。")
                return
            reply = self._show_msg(QMessageBox.Question, "确认", f"确定将工作簿中所有的「{old_m}」替换为「{new_m}」吗？",
                                   QMessageBox.Yes | QMessageBox.No)
            if reply != QMessageBox.Yes: return
            self.setEnabled(False)
            QApplication.processEvents()
            try:
                ok, msg = self.manager.replace_model_name(old_m, new_m)
            finally:
                self.setEnabled(True)
                self.activateWindow()
                QApplication.processEvents()
            if ok:
                self._show_msg(QMessageBox.Information, "完成", msg)
                self.refresh_sheets()
            else:
                self._show_msg(QMessageBox.Warning, "失败", msg)

    def closeEvent(self, event):
        if getattr(self, "_no_autosave", False):
            reply = self._show_msg(
                QMessageBox.Question, "退出程序",
                "刚才“清理空列”的修改还没有保存。\n退出前要保存吗？\n\n"
                "选“否”= 不保存，表格会回到清理前的样子。",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if reply == QMessageBox.Yes:
                wbs = list(getattr(self, "_unsaved_clean_wbs", []) or [])
                if not wbs:
                    try:
                        wb = self.conn.get_active_workbook()
                        if wb is not None:
                            wbs = [wb]
                    except Exception:
                        wbs = []
                for wb in wbs:
                    try:
                        wb.Save()
                    except Exception as e:
                        print("保存失败:", e)
                self._no_autosave = False
                self._unsaved_clean_wbs = []
        if self.batch_mode:
            reply = self._show_msg(QMessageBox.Question, "退出程序",
                                   "当前处于批量录入模式，你确定要退出吗？\n已录入的数据会自动保存。",
                                   QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if reply != QMessageBox.Yes:
                event.ignore()
                return

        try:
            self.timer.stop()
        except Exception:
            pass
        if not getattr(self, "_no_autosave", False):
            try:
                self.conn.save_active()
            except Exception:
                pass
        try:
            self.conn.wb = None
        except Exception:
            pass
        event.accept()
        try:
            QApplication.instance().quit()
        except Exception:
            pass


def run():
    import sys
    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    run()