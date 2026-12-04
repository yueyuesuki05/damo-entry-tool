# @Version  : 1.0
# @Author   : 小野
# @File     : entry_logic.py 录入、撤回、批量、汇总
# @Time     : 2026/9/30 13:18

import re
from model_sort import (
    normalize_model, model_sort_key, find_insert_position,
    to_chinese_suffix
)

# 全局常量定义，防止硬编码引起的后续维护困难
ROW_HEADER = 2
ROW_START = 3
ROW_END = 33
ROW_SUM = 34
ROW_PRICE = 35
ROW_AMOUNT = 36
ROW_TOTAL = 37

class EntryManager:
    def __init__(self, connector, price_table=None):
        self.conn = connector
        self.price_table = price_table
        self.undo_stack = []
        self.redo_stack = []
        self._model_cache = {}  # 缓存 {(工作簿, sheet): {model: col_idx}}，防跨工作簿串列

    def _is_ganmo(self, wb_name):
        return "干磨" in wb_name

    def _is_special(self, name):
        return str(name).strip() in ("时间", "样品")

    def _eval_quantity(self, expr):
        expr = str(expr).strip()
        if not expr:
            return None
        # 先处理各种分隔符（空格、中英文逗号、顿号等），把它们变成加号
        expr = expr.replace("，", "+").replace("、", "+").replace(",", "+")
        expr = re.sub(r'\s+', '+', expr)
        # 去除连续加号
        expr = re.sub(r'\++', '+', expr)
        expr = expr.strip('+')

        # 校验是否符合安全字符集
        allowed = set("0123456789.+-*/()")
        if not all(ch in allowed for ch in expr):
            return None
        try:
            return eval(expr, {"__builtins__": {}}, {})
        except Exception:
            return None

    def _record_undo(self, wb_name, sheet_name, row, col, old_value, inserted, new_value=None, extra=None):
        self.undo_stack.append({
            "wb_name": wb_name,
            "sheet_name": sheet_name,
            "row": row,
            "col": col,
            "old_value": old_value,
            "new_value": new_value,
            "inserted": inserted,
            "extra": extra or {},
        })

    def _col_letter(self, col):
        result = ""
        while col > 0:
            col, rem = divmod(col - 1, 26)
            result = chr(65 + rem) + result
        return result

    def _safe_save(self, wb):
        try:
            try:
                self.conn.app.DisplayAlerts = False
            except Exception:
                pass
            try:
                wb.Save()
            except Exception as e:
                print("保存失败:", e)
            try:
                self.conn.app.DisplayAlerts = True
            except Exception:
                pass
        except Exception:
            pass

    # ---------- 单价 ----------
    def _fill_price_for_col(self, sh, col, model_name):
        if self.price_table is None or not self.price_table.loaded:
            return False, ""
        if self._is_special(model_name):
            return True, ""

        price = self.price_table.get_price(model_name)
        if price is None:
            return False, f"{model_name} 未找到单价"

        try:
            old = sh.Cells(ROW_PRICE, col).Value
        except Exception:
            old = None

        if old is not None:
            try:
                if abs(float(old) - price) < 0.0001:
                    return True, ""
            except (ValueError, TypeError):
                pass

        try:
            sh.Cells(ROW_PRICE, col).Value = price
            return True, ""
        except Exception as e:
            print("写单价失败:", e)
            return False, ""

    def scan_and_fill_prices(self, wb_name):
        if self.price_table is None or not self.price_table.loaded:
            return []
        if "干磨" not in wb_name:
            return []

        wb = self.conn.get_active_workbook()
        if wb is None:
            return []

        missing = []
        try:
            for sh in wb.Sheets:
                try:
                    sh_name = sh.Name
                except Exception:
                    continue
                if sh_name == "合计":
                    continue

                try:
                    last_col = self.conn.scan_last_model_col(sh)
                except Exception:
                    continue
                if last_col < 2:
                    continue

                for c in range(2, last_col + 1):
                    try:
                        header = sh.Cells(ROW_HEADER, c).Value
                    except Exception:
                        continue
                    if header is None:
                        continue
                    name = str(header).strip()

                    try:
                        f = float(name)
                        if f == int(f):
                            name = str(int(f))
                    except (ValueError, TypeError):
                        pass

                    if name == "" or self._is_special(name):
                        continue

                    ok, msg = self._fill_price_for_col(sh, c, name)
                    if not ok and msg:
                        missing.append(f"{sh_name}/{name}")
        except Exception as e:
            print("扫描单价失败:", e)

        if missing is not None:
            self._safe_save(wb)

        return missing

    def find_missing_prices(self, wb_name):
        if self.price_table is None or not self.price_table.loaded:
            return {}, "单价表未加载"
        if "干磨" not in wb_name:
            return {}, f"当前工作簿不是干磨表：{wb_name}"

        wb = self.conn.get_active_workbook()
        if wb is None:
            return {}, "未检测到活动工作簿"

        missing_info = {}

        try:
            self.conn.app.ScreenUpdating = False
        except Exception:
            pass
        try:
            self.conn.app.Calculation = -4135
        except Exception:
            pass
        try:
            self.conn.app.EnableEvents = False
        except Exception:
            pass

        try:
            for sh in wb.Sheets:
                try:
                    sh_name = sh.Name
                except Exception:
                    continue
                if sh_name == "合计":
                    continue

                try:
                    last_col = self.conn.scan_last_model_col(sh)
                except Exception:
                    continue
                if last_col < 2:
                    continue

                try:
                    rng = sh.Range(sh.Cells(ROW_HEADER, 2), sh.Cells(ROW_HEADER, last_col))
                    headers = rng.Value
                    if not isinstance(headers, tuple):
                        headers = (headers,)
                    if headers and isinstance(headers[0], tuple):
                        headers = headers[0]
                except Exception:
                    continue

                for i, h in enumerate(headers):
                    if h is None:
                        continue
                    name = str(h).strip()
                    if name == "" or self._is_special(name):
                        continue
                    try:
                        f = float(name)
                        if f == int(f):
                            name = str(int(f))
                    except (ValueError, TypeError):
                        pass

                    price = self.price_table.get_price(name)
                    if price is None:
                        c = 2 + i
                        days_found = []
                        try:
                            col_vals = sh.Range(sh.Cells(ROW_START, c), sh.Cells(ROW_END, c)).Value
                            if col_vals:
                                if not isinstance(col_vals, tuple):
                                    col_vals = ((col_vals,),)
                                for idx, v in enumerate(col_vals):
                                    if v is not None and str(v).strip() != "":
                                        try:
                                            if abs(float(v)) < 0.0001:
                                                continue
                                        except (ValueError, TypeError):
                                            pass
                                        days_found.append(idx + 1)
                        except Exception:
                            pass

                        if name not in missing_info:
                            missing_info[name] = {}
                        if days_found:
                            missing_info[name][sh_name] = days_found
                        else:
                            missing_info[name][sh_name] = []

        except Exception as e:
            return {}, f"扫描失败：{e}"
        finally:
            try:
                self.conn.app.ScreenUpdating = True
                self.conn.app.Calculation = -4105
                self.conn.app.EnableEvents = True
            except Exception:
                pass

        return missing_info, ""

    # ---------- 录入 ----------
    def entry(self, sheet_name, day, model, expr):
        if self.price_table is not None:
            try:
                self.price_table.reload_if_changed()
            except Exception:
                pass

        wb = self.conn.get_active_workbook()
        if wb is None: return False, "未检测到活动工作簿，请先在 WPS 中打开文件。"

        try:
            wb_name = wb.Name
        except Exception:
            return False, "工作簿已失效，请重新打开文件。"

        sh = self.conn.get_sheet(sheet_name)
        if sh is None: return False, f"找不到 sheet：{sheet_name}"

        try:
            day_int = int(day)
        except Exception:
            return False, "日期必须是 1-31 的整数。"
        if not 1 <= day_int <= 31: return False, "日期必须是 1-31 的整数。"
        row = day_int + 2

        qty = self._eval_quantity(expr)
        if qty is None: return False, f"数量表达式不合法：{expr}"

        model_norm = normalize_model(model)

        # === 开启缓存与静默 ===
        cache_key = (wb_name, sheet_name)
        if cache_key not in self._model_cache:
            self._model_cache[cache_key] = {}

        cached_col = self._model_cache[cache_key].get(model_norm, 0)
        if cached_col:
            col = cached_col
        else:
            col = self.conn.find_model_column(sh, model_norm)

        inserted = False
        try:
            self.conn.app.ScreenUpdating = False
        except Exception:
            pass

        try:
            # --- 新建列逻辑 ---
            if col == 0:
                display_name = to_chinese_suffix(model_norm)
                is_time = (display_name == "时间")
                is_sample = (display_name == "样品")

                last_col = self.conn.scan_last_model_col(sh)
                existing = []
                try:
                    rng = sh.Range(sh.Cells(ROW_HEADER, 2), sh.Cells(ROW_HEADER, last_col))
                    vals = rng.Value
                    if isinstance(vals, tuple):
                        row_vals = vals[0]
                    else:
                        row_vals = (vals,)
                    for v in row_vals:
                        if v is not None: existing.append(str(v))
                except Exception:
                    pass

                time_col = last_col if (existing and existing[-1] == "时间") else None
                insert_end = (time_col - 1) if time_col else last_col
                pos = find_insert_position(existing[:insert_end - 1], display_name)
                insert_col = 2 + pos
                if time_col and insert_col > time_col - 1:
                    insert_col = time_col

                ok = self.conn.insert_column(sh, insert_col)
                if not ok: return False, "WPS 拒绝插入新列。"

                self.conn.set_header_text_format(sh, insert_col)
                sh.Cells(ROW_HEADER, insert_col).Value = display_name

                col_letter = self._col_letter(insert_col)
                self.conn.write_formula(sh, ROW_SUM, insert_col, f"=SUM({col_letter}{ROW_START}:{col_letter}{ROW_END})")

                if self._is_ganmo(wb_name) and not is_time and not is_sample:
                    self.conn.write_formula(sh, ROW_AMOUNT, insert_col, f"={col_letter}{ROW_SUM}*{col_letter}{ROW_PRICE}")

                col = insert_col
                inserted = True
                model_norm = display_name

                # 新插入了列，清空当前 sheet 的缓存，下次重新读
                self._model_cache[cache_key].clear()

            # --- 填入数据 ---
            old_value = self.conn.read_cell(sh, row, col)
            old_num = 0
            if old_value is not None:
                try:
                    old_num = float(old_value)
                except (ValueError, TypeError):
                    pass

            current_new_val = old_num + qty
            self.conn.write_cell(sh, row, col, current_new_val)

            # 记录入缓存
            self._model_cache[cache_key][model_norm] = col

            price_msg = ""
            if self._is_ganmo(wb_name):
                ok_price, price_msg = self._fill_price_for_col(sh, col, model_norm)

            # 每次录入后，只更新当前列和总计列，不全局刷
            self._update_total(sh, wb_name)

            extra_info = {"display_name": model_norm} if inserted else {}
            self._record_undo(wb_name, sheet_name, row, col, old_value, inserted, new_value=current_new_val,
                              extra=extra_info)
            self.redo_stack.clear()
        finally:
            try:
                self.conn.app.ScreenUpdating = True
            except Exception:
                pass

        # 只负责写入，不负责 Save（加快速度）
        try:
            sh.Cells(row, col).Select()
        except Exception:
            pass

        result = f"已录入 {model_norm} = {qty}（{day}日）"
        if price_msg: result += f"    [{price_msg}]"
        return True, result

    def _update_total(self, sh, wb_name):
        last_col = self.conn.scan_last_model_col(sh)
        if last_col < 2: return

        # 简化的表头扫描
        headers = ()
        try:
            rng = sh.Range(sh.Cells(ROW_HEADER, 2), sh.Cells(ROW_HEADER, last_col))
            hh = rng.Value
            if not isinstance(hh, tuple): hh = (hh,)
            if hh and isinstance(hh[0], tuple): hh = hh[0]
            headers = hh
        except Exception:
            headers = ()

        skip = ("时间", "样品") if self._is_ganmo(wb_name) else ("时间",)
        effective_last = None
        for i in range(len(headers) - 1, -1, -1):
            h = headers[i]
            if h is None: continue
            hs = str(h).strip()
            if hs == "" or hs in skip: continue
            effective_last = 2 + i
            break

        total_row = ROW_TOTAL if self._is_ganmo(wb_name) else ROW_PRICE
        sum_row = ROW_AMOUNT if self._is_ganmo(wb_name) else ROW_SUM

        # ★ 核心修复：先清除该行所有旧的“总计：”及其公式，防止越插越多
        try:
            for c in range(2, last_col + 3):
                # 清空旧的“总计：”标签
                val = sh.Cells(total_row, c).Value
                if val is not None and "总计" in str(val):
                    sh.Cells(total_row, c).ClearContents()

                # 清空相邻的 SUM 公式
                formula = sh.Cells(total_row, c).Formula
                if formula and isinstance(formula, str) and formula.upper().startswith("=SUM"):
                    sh.Cells(total_row, c).ClearContents()
        except Exception:
            pass

        if effective_last is None: return

        if effective_last <= 2:
            label_col = 2
            formula_col = 3
        else:
            label_col = effective_last - 1
            formula_col = effective_last

        try:
            sh.Cells(total_row, label_col).Value = "总计："
            start = self._col_letter(2)
            end = self._col_letter(effective_last)
            self.conn.write_formula(sh, total_row, formula_col, f"=SUM({start}{sum_row}:{end}{sum_row})")
        except Exception as e:
            print("写总计失败:", e)

    def undo(self):
        if not self.undo_stack:
            return False, "没有可撤回的操作。"

        item = self.undo_stack[-1]
        wb = None
        try:
            wb = self.conn.app.Workbooks(item.get("wb_name", ""))
        except Exception:
            wb = None
        if wb is None:
            wb = self.conn.get_active_workbook()
        if wb is None:
            return False, "撤回失败：找不到原来的工作簿（可能已关闭）。"
        try:
            wb_name = wb.Name
        except Exception:
            wb_name = item.get("wb_name", "")

        try:
            sh = wb.Sheets(item["sheet_name"])
            if item["inserted"]:
                name = item.get("extra", {}).get("display_name", "")
                cur = sh.Cells(ROW_HEADER, item["col"]).Value
                if name and cur is not None and str(cur).strip() != "" and not self._header_equal(cur, name):
                    return False, (f"撤回失败：第 {item['col']} 列的型号已不是 {name}（现在是 {cur}），"
                                   f"为避免删错列已停止。")
                sh.Columns(item["col"]).Delete()
            else:
                old = item.get("old_value")
                if old is None or (isinstance(old, str) and old.strip() == ""):
                    sh.Cells(item["row"], item["col"]).ClearContents()
                else:
                    sh.Cells(item["row"], item["col"]).Value = old

            self._update_total(sh, wb_name)
            self._safe_save(wb)
            try:
                self._model_cache.clear()
            except Exception:
                pass

            self.undo_stack.pop()
            self.redo_stack.append(item)
            return True, f"已撤回上一步操作（{wb_name}）。"
        except Exception as e:
            return False, f"撤回失败：{e}"

    def redo(self):
        if not self.redo_stack:
            return False, "没有可重做的操作。"

        item = self.redo_stack[-1]
        wb = None
        try:
            wb = self.conn.app.Workbooks(item.get("wb_name", ""))
        except Exception:
            wb = None
        if wb is None:
            wb = self.conn.get_active_workbook()
        if wb is None:
            return False, "重做失败：找不到原来的工作簿（可能已关闭）。"
        try:
            wb_name = wb.Name
        except Exception:
            wb_name = item.get("wb_name", "")

        try:
            sh = wb.Sheets(item["sheet_name"])
            if item["inserted"]:
                ok = self.conn.insert_column(sh, item["col"])
                if not ok:
                    return False, "WPS拒绝插入列，重做失败。"

                display_name = item.get("extra", {}).get("display_name", "")
                if display_name:
                    self.conn.set_header_text_format(sh, item["col"])
                    sh.Cells(ROW_HEADER, item["col"]).Value = display_name

                    col_letter = self._col_letter(item["col"])
                    self.conn.write_formula(sh, ROW_SUM, item["col"], f"=SUM({col_letter}{ROW_START}:{col_letter}{ROW_END})")
                    if self._is_ganmo(wb_name) and display_name not in ("时间", "样品"):
                        self.conn.write_formula(sh, ROW_AMOUNT, item["col"], f"={col_letter}{ROW_SUM}*{col_letter}{ROW_PRICE}")

                sh.Cells(item["row"], item["col"]).Value = item["new_value"]
            else:
                sh.Cells(item["row"], item["col"]).Value = item["new_value"]

            self._update_total(sh, wb_name)
            self._safe_save(wb)
            try:
                self._model_cache.clear()
            except Exception:
                pass

            self.redo_stack.pop()
            self.undo_stack.append(item)
            return True, f"已重做录入操作（{wb_name}）。"
        except Exception as e:
            return False, f"重做失败：{e}"

    def clear_day_data(self, sheet_names, day):
        """清空指定人员、指定日期的所有型号数据（第 2 列到最后一列）。"""
        wb = self.conn.get_active_workbook()
        if wb is None:
            return False, "未检测到活动工作簿。"

        try:
            day_int = int(day)
            if day_int < 1 or day_int > 31:
                raise ValueError
        except Exception:
            return False, "日期必须是 1-31 的整数。"

        row = day_int + 2
        cleared_count = 0

        try:
            self.conn.app.ScreenUpdating = False
        except Exception:
            pass

        try:
            for sname in sheet_names:
                try:
                    sh = wb.Sheets(sname)
                except Exception:
                    continue
                if sh is None:
                    continue

                try:
                    last_col = self.conn.scan_last_model_col(sh)
                    if last_col < 2:
                        continue
                    rng = sh.Range(sh.Cells(row, 2), sh.Cells(row, last_col))

                    has_data = False
                    vals = rng.Value
                    if vals:
                        if not isinstance(vals, tuple):
                            vals = ((vals,),)
                        for r_val in vals:
                            if not isinstance(r_val, tuple):
                                r_val = (r_val,)
                            for v in r_val:
                                if v is None:
                                    continue
                                s = str(v).strip()
                                if s == "":
                                    continue
                                try:
                                    if abs(float(s)) < 1e-9:
                                        continue
                                except (ValueError, TypeError):
                                    pass
                                has_data = True
                                break
                            if has_data:
                                break

                    if has_data:
                        rng.ClearContents()
                        self._update_total(sh, wb.Name)
                        cleared_count += 1
                except Exception as e:
                    print(f"清空 {sname} 失败: {e}")

            try:
                self._model_cache.clear()
            except Exception:
                pass

            if cleared_count > 0:
                self._safe_save(wb)
            return True, f"已成功清空 {cleared_count} 个人员 {day} 号的数据。"
        finally:
            try:
                self.conn.app.ScreenUpdating = True
            except Exception:
                pass

    def replace_model_name(self, old_model, new_model):
        """批量替换工作簿中所有 Sheet 第2行的型号名（只做“完全匹配”，防误伤）。"""
        wb = self.conn.get_active_workbook()
        if wb is None:
            return False, "未检测到活动工作簿。"

        old_raw = str(old_model).strip()
        new_raw = str(new_model).strip()
        if not old_raw or not new_raw:
            return False, "型号不能为空。"

        old_norm = normalize_model(old_raw)
        new_norm = normalize_model(new_raw)
        if not old_norm or not new_norm:
            return False, "型号不能为空。"

        replaced_count = 0
        dup_sheets = []

        try:
            self.conn.app.ScreenUpdating = False
        except Exception:
            pass

        try:
            for sh in wb.Sheets:
                sname = "未知表"
                try:
                    sname = sh.Name
                    if sname == "合计":
                        continue

                    last_col = self.conn.scan_last_model_col(sh)
                    if last_col < 2:
                        continue

                    n_cols = last_col - 1
                    headers = self._read_grid(
                        sh.Range(sh.Cells(ROW_HEADER, 2), sh.Cells(ROW_HEADER, last_col)), 1, n_cols)[0]

                    names = []
                    for h in headers:
                        names.append("" if h is None else str(h).strip())

                    targets = []
                    for i, h in enumerate(names):
                        if not h:
                            continue
                        if normalize_model(h) == old_norm:
                            targets.append(i)
                    if not targets:
                        continue

                    # 如果目标型号已经存在（另一列），就不替换，避免出现两列同型号
                    exists = False
                    for j, h in enumerate(names):
                        if not h or j in targets:
                            continue
                        if normalize_model(h) == new_norm:
                            exists = True
                            break
                    if exists:
                        dup_sheets.append(sname)
                        continue

                    for i in targets:
                        col_idx = 2 + i
                        self.conn.set_header_text_format(sh, col_idx)
                        sh.Cells(ROW_HEADER, col_idx).Value = new_raw
                        replaced_count += 1
                except Exception as e:
                    print(f"替换 {sname} 失败: {e}")

            try:
                self._model_cache.clear()
            except Exception:
                pass

            if replaced_count > 0:
                self._safe_save(wb)

            msg = f"共替换了 {replaced_count} 处表头型号。"
            if dup_sheets:
                msg += f"\n以下表里已经有「{new_raw}」，为避免重复已跳过：{'、'.join(dup_sheets)}"
            return True, msg
        finally:
            try:
                self.conn.app.ScreenUpdating = True
            except Exception:
                pass

    def add_person(self, name):
        wb = self.conn.get_active_workbook()
        if wb is None:
            return False, "未检测到活动工作簿。"

        name = str(name).strip()
        if not name:
            return False, "姓名不能为空。"
        if len(name) > 31:
            return False, "姓名太长（Excel 工作表名最多 31 个字符）。"
        for bad in '[]:*?/\\':
            if bad in name:
                return False, f"姓名里不能包含 {bad} 这类字符。"

        try:
            for sh in wb.Sheets:
                if str(sh.Name).strip().upper() == name.upper():
                    return False, f"已存在同名 sheet：{sh.Name}"
        except Exception:
            pass

        pos_desc = ""
        try:
            # 新表插在“你当前所在的那张表”后面；如果当前是“合计”，就插到合计前面
            anchor = None
            try:
                act = self.conn.get_active_sheet()
                if act is not None:
                    try:
                        if str(act.Parent.Name) == str(wb.Name):
                            anchor = act
                    except Exception:
                        anchor = None
            except Exception:
                anchor = None

            summary_sh = None
            try:
                summary_sh = wb.Sheets("合计")
            except Exception:
                summary_sh = None

            if anchor is not None:
                # 和 WPS/Excel 默认一致：插在“你当前所在的那张表”前面
                new_sh = wb.Sheets.Add(Before=anchor)
                pos_desc = f"插在「{anchor.Name}」前面"
            elif summary_sh is not None:
                new_sh = wb.Sheets.Add(Before=summary_sh)
                pos_desc = "插在「合计」前面"
            else:
                new_sh = wb.Sheets.Add(After=wb.Sheets(wb.Sheets.Count))
                pos_desc = "插在最后"
            new_sh.Name = name
        except Exception as e:
            return False, f"新增人员失败：{e}"

        xlCenter = -4108
        xlContinuous = 1
        xlEdgeLeft = 7
        xlEdgeTop = 8
        xlEdgeBottom = 9
        xlEdgeRight = 10
        xlInsideHorizontal = 12
        xlInsideVertical = 11

        a1 = new_sh.Cells(1, 1)
        a1.Value = name
        a1.Font.Name = "宋体"
        a1.Font.Bold = True
        a1.Font.Size = 16
        a1.HorizontalAlignment = xlCenter
        a1.VerticalAlignment = xlCenter

        try:
            new_sh.Rows(1).AutoFit()
        except Exception:
            pass
        try:
            if new_sh.Rows(1).RowHeight < 25:
                new_sh.Rows(1).RowHeight = 25
        except Exception:
            pass

        a2 = new_sh.Cells(ROW_HEADER, 1)
        a2.Value = "日期"
        a2.HorizontalAlignment = xlCenter

        for i in range(1, 32):
            new_sh.Cells(i + 2, 1).Value = i

        rng_days = new_sh.Range(new_sh.Cells(ROW_START, 1), new_sh.Cells(ROW_END, 1))
        rng_days.HorizontalAlignment = xlCenter

        rng_border = new_sh.Range(new_sh.Cells(ROW_HEADER, 1), new_sh.Cells(ROW_END, 1))
        try:
            for edge in [xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight,
                         xlInsideHorizontal, xlInsideVertical]:
                rng_border.Borders(edge).LineStyle = xlContinuous
        except Exception as e:
            print("设置边框失败:", e)

        try:
            self._model_cache.clear()
        except Exception:
            pass

        self._safe_save(wb)
        return True, f"已新增人员：{name}（{pos_desc}）"

    # ---------- 清理空列（安全版：只按 3~33 行真实数据判断） ----------
    PROTECTED_HEADERS = ("时间", "样品")

    # 只处理这些“打磨类产量表”，并且排除其它部门的表
    DAMO_NAME_KEYS = ("干磨", "水磨", "抛光", "喷砂", "修帽子", "自动打磨", "打磨")
    DAMO_NAME_EXCLUDES = ("底漆", "退打磨", "水贴", "排单", "小组", "考勤", "成本", "报表")

    def is_damo_workbook_name(self, name):
        s = str(name or "")
        return any(k in s for k in self.DAMO_NAME_KEYS) and not any(x in s for x in self.DAMO_NAME_EXCLUDES)

    def _read_grid(self, rng, n_rows, n_cols):
        """把 COM 的 Range.Value 统一成二维列表（行 × 列），兼容单行/单列。"""
        vals = rng.Value
        if n_rows == 1 and n_cols == 1:
            return [[vals]]
        if n_rows == 1:
            if not isinstance(vals, tuple):
                return [[vals]]
            if vals and isinstance(vals[0], tuple):
                return [list(vals[0])]
            return [list(vals)]
        if n_cols == 1:
            if not isinstance(vals, tuple):
                return [[vals]]
            out = []
            for v in vals:
                out.append(list(v) if isinstance(v, tuple) else [v])
            return out
        if not isinstance(vals, tuple):
            return [[vals]]
        out = []
        for row in vals:
            out.append(list(row) if isinstance(row, tuple) else [row])
        return out

    def _header_equal(self, a, b):
        """表头比较：忽略空格/大小写，数字按数值比较（"635" 与 635 视为相同）。"""
        if a is None or b is None:
            return False
        sa = str(a).strip()
        sb = str(b).strip()
        if sa == sb or sa.upper() == sb.upper():
            return True
        try:
            return abs(float(sa) - float(sb)) < 1e-9
        except (ValueError, TypeError):
            return False

    def sheet_is_damo_layout(self, sh):
        """判断一个 sheet 是不是“打磨类”表：
        A2 单元格是“日期”，并且 A3~A33 是 1~31 的日号。
        读取失败时重试两次（WPS 忙的时候 COM 会临时拒绝读取）。
        """
        for _ in range(3):
            try:
                a2 = sh.Cells(2, 1).Value
                a2_ok = re.sub(r"\s+", "", str(a2)) == "日期"
                grid = self._read_grid(sh.Range(sh.Cells(3, 1), sh.Cells(33, 1)), 31, 1)
                nums = 0
                for row in grid:
                    for v in row:
                        try:
                            n = int(float(v))
                        except (ValueError, TypeError):
                            continue
                        if 1 <= n <= 31:
                            nums += 1
                if nums < 25:
                    return False
                if a2_ok:
                    return True
                # A2 是空白/合并单元格时的兜底：有日号 + 有型号表头也认
                try:
                    return self.conn.scan_last_model_col(sh) >= 2
                except Exception:
                    return False
            except Exception as e:
                print("读取表结构失败，重试:", e)
                try:
                    self.conn.app.ScreenUpdating = True
                except Exception:
                    pass
        return False

    def scan_empty_columns(self, wb=None):
        """扫描一本工作簿，把“空列”分成两类：
          items        —— 该表有其他数据，这些列 3~33 行完全没数据（正常要清理）
          empty_items  —— 这张表整月一条数据都没有，这些列虽然空，但默认不动
          empty_sheets —— 整月没有数据的表名
        返回 (info, err)，info = {"items", "empty_items", "empty_sheets", "sheets"}
        """
        info = {"items": [], "empty_items": [], "empty_sheets": [], "sheets": 0}
        if wb is None:
            wb = self.conn.get_active_workbook()
        if wb is None:
            return info, "未获取到活动工作簿"

        try:
            self.conn.app.CalculateFull()
        except Exception:
            pass

        try:
            self.conn.app.ScreenUpdating = False
            self.conn.app.EnableEvents = False
            self.conn.app.DisplayAlerts = False
        except Exception:
            pass

        try:
            for sh in wb.Sheets:
                try:
                    sheet_name = sh.Name
                except Exception:
                    continue
                if sheet_name == "合计":
                    continue
                if not self.sheet_is_damo_layout(sh):
                    continue

                try:
                    last_col = self.conn.scan_last_model_col(sh)
                except Exception:
                    continue
                if last_col < 2:
                    continue

                n_cols = last_col - 1
                try:
                    headers = self._read_grid(
                        sh.Range(sh.Cells(2, 2), sh.Cells(2, last_col)), 1, n_cols)[0]
                    data_rows = self._read_grid(
                        sh.Range(sh.Cells(3, 2), sh.Cells(33, last_col)), 31, n_cols)
                except Exception as e:
                    print(f"读 {sheet_name} 失败:", e)
                    continue

                info["sheets"] += 1
                has_data = [False] * n_cols
                for row in data_rows:
                    for i, v in enumerate(row):
                        if i >= n_cols:
                            break
                        if v is None:
                            continue
                        if isinstance(v, str):
                            if v.strip() != "":
                                has_data[i] = True
                            continue
                        try:
                            f = float(v)
                        except (ValueError, TypeError):
                            has_data[i] = True
                            continue
                        if abs(f) > 1e-9:
                            has_data[i] = True

                candidates = []
                for i, h in enumerate(headers):
                    if h is None:
                        continue
                    name = str(h).strip()
                    if name == "":
                        continue
                    if name in self.PROTECTED_HEADERS:
                        continue
                    if has_data[i]:
                        continue
                    candidates.append({
                        "sheet": sheet_name,
                        "col": 2 + i,
                        "name": name,
                    })

                if any(has_data):
                    info["items"].extend(candidates)
                else:
                    info["empty_sheets"].append(sheet_name)
                    info["empty_items"].extend(candidates)
        except Exception as e:
            return info, f"扫描失败：{e}"
        finally:
            try:
                self.conn.app.ScreenUpdating = True
            except Exception:
                pass
            try:
                self.conn.app.EnableEvents = True
            except Exception:
                pass
            try:
                self.conn.app.DisplayAlerts = True
            except Exception:
                pass
            try:
                self.conn.app.Calculation = -4105
            except Exception:
                pass

        return info, ""

    def clean_empty_columns_all(self, wb=None):
        """兼容旧接口：只返回“有数据的表里的空列”。"""
        info, err = self.scan_empty_columns(wb)
        return info["items"], err

    def do_delete_columns_batch(self, wb=None, items=None):
        """按 items 删除列。

        ★ 本方法不负责保存文件：删完就停，留给用户在 WPS 里检查；
          确认无误后用户自己按 Ctrl+S；如果删错了，关闭文件不保存即可恢复。
        """
        if wb is None:
            wb = self.conn.get_active_workbook()
        if wb is None:
            return False, "未获取到活动工作簿"

        items = [it for it in (items or []) if int(it.get("col", 0)) > 1]
        if not items:
            return False, "没有要删除的列"

        grouped = {}
        for it in items:
            grouped.setdefault(it["sheet"], []).append((int(it["col"]), str(it.get("name", ""))))

        deleted_total = 0
        skipped = []

        try:
            self.conn.app.ScreenUpdating = False
            self.conn.app.DisplayAlerts = False
        except Exception:
            pass

        try:
            for sheet_name, cols in grouped.items():
                try:
                    sh = wb.Sheets(sheet_name)
                except Exception:
                    skipped.append(sheet_name)
                    continue
                if not self.sheet_is_damo_layout(sh):
                    skipped.append(sheet_name)
                    continue
                for c, name in sorted(set(cols), key=lambda x: x[0], reverse=True):
                    try:
                        cur = sh.Cells(2, c).Value
                    except Exception:
                        cur = None
                    if name and not self._header_equal(cur, name):
                        print(f"跳过 {sheet_name} 第 {c} 列：表头已变成 {cur!r}（原 {name!r}）")
                        continue
                    try:
                        sh.Columns(c).Delete()
                        deleted_total += 1
                    except Exception as e:
                        print(f"删除 {sheet_name} 第 {c} 列失败:", e)

                try:
                    self._update_total(sh, wb.Name)
                except Exception:
                    pass

            # 列位置全变了，必须清缓存，否则下次录入会写进错列
            try:
                self._model_cache.clear()
            except Exception:
                pass
        except Exception as e:
            return False, f"删除过程中出错：{e}"
        finally:
            try:
                self.conn.app.ScreenUpdating = True
                self.conn.app.DisplayAlerts = True
                self.conn.app.Calculation = -4105
            except Exception:
                pass

        msg = f"已删除 {deleted_total} 列（涉及 {len(grouped)} 个 sheet）。"
        msg += "\n本次操作没有保存文件，请检查后自己按 Ctrl+S。"
        if skipped:
            msg += f"\n跳过（不是打磨表结构）：{'、'.join(skipped)}"
        return True, msg

    def clean_empty_columns(self, sheet_name):
        wb = self.conn.get_active_workbook()
        if wb is None:
            return [], "未检测到活动工作簿。"

        sh = self.conn.get_sheet(sheet_name)
        if sh is None:
            return [], f"找不到 sheet：{sheet_name}"

        try:
            sh.Calculate()
        except Exception:
            pass

        try:
            last_col = self.conn.scan_last_model_col(sh)
        except Exception:
            return [], "读取列范围失败"

        if last_col < 2:
            return [], ""

        to_delete = []
        for c in range(2, last_col + 1):
            try:
                header = sh.Cells(ROW_HEADER, c).Value
            except Exception:
                continue
            if header is None:
                continue
            name = str(header).strip()
            if name == "":
                continue

            try:
                val = sh.Cells(ROW_SUM, c).Value
            except Exception:
                continue

            is_zero = False
            if val is None:
                is_zero = True
            else:
                try:
                    if abs(float(val)) < 0.0001:
                        is_zero = True
                except (ValueError, TypeError):
                    continue

            if is_zero:
                to_delete.append({"col": c, "name": name})

        return to_delete, ""

    def do_delete_columns(self, sheet_name, columns):
        wb = self.conn.get_active_workbook()
        if wb is None:
            return False, "未检测到活动工作簿。"

        sh = self.conn.get_sheet(sheet_name)
        if sh is None:
            return False, f"找不到 sheet：{sheet_name}"

        wb_name = wb.Name
        cols = sorted([c["col"] for c in columns], reverse=True)

        try:
            for c in cols:
                sh.Columns(c).Delete()
        except Exception as e:
            return False, f"删除列失败：{e}"

        self._update_total(sh, wb_name)
        self._safe_save(wb)
        return True, f"已删除 {len(cols)} 列。"

    # ---------- 修帽子合计统计 ----------
    def _read_total_value(self, sh, wb_name):
        if "干磨" in wb_name:
            total_row = ROW_TOTAL
        else:
            total_row = ROW_PRICE
        try:
            last_col = self.conn.scan_last_model_col(sh)
        except Exception:
            return 0
        for c in range(last_col + 2, 1, -1):
            try:
                v = sh.Cells(total_row, c).Value
            except Exception:
                continue
            if v is not None and "总计" in str(v):
                try:
                    vv = sh.Cells(total_row, c + 1).Value
                    return float(vv) if vv is not None else 0
                except Exception:
                    return 0
        return 0

    def _get_per_page_cols(self, sh, default=16):
        try:
            count = sh.VPageBreaks.Count
            if count > 0:
                loc = sh.VPageBreaks(1).Location.Column
                if loc > 1:
                    return loc - 1
        except Exception:
            pass
        return default

    def _build_segments(self, models, time_item, total_val, per_page=16):
        slots_per_seg = per_page - 1

        remaining = list(models)
        segments = []
        total_placed = False
        time_placed = (time_item is None)

        while remaining or not total_placed:
            seg = []
            while remaining and len(seg) < slots_per_seg:
                seg.append(remaining.pop(0))

            if not remaining:
                if not total_placed and len(seg) < slots_per_seg:
                    seg.append(("合计", total_val))
                    total_placed = True
                if not time_placed and len(seg) < slots_per_seg:
                    seg.append(time_item)
                    time_placed = True

            segments.append(seg)

            if not remaining and total_placed and time_placed:
                break

        if not total_placed or not time_placed:
            seg = []
            if not total_placed:
                seg.append(("合计", total_val))
                total_placed = True
            if not time_placed and len(seg) < slots_per_seg:
                seg.append(time_item)
                time_placed = True
            segments.append(seg)

        segments = [s for s in segments if s]
        return segments

    def make_summary(self, summary_sheet_name="合计"):
        wb = self.conn.get_active_workbook()
        if wb is None:
            return False, "未检测到活动工作簿。"

        wb_name = wb.Name
        if "修帽子" not in wb_name:
            return False, f"当前工作簿不是修帽子表：{wb_name}"

        try:
            summary_sh = wb.Sheets(summary_sheet_name)
        except Exception:
            return False, f"找不到 sheet：{summary_sheet_name}"

        try:
            self.conn.app.ScreenUpdating = False
        except Exception:
            pass
        try:
            self.conn.app.Calculation = -4135
        except Exception:
            pass
        try:
            self.conn.app.EnableEvents = False
        except Exception:
            pass
        try:
            self.conn.app.DisplayAlerts = False
        except Exception:
            pass

        try:
            per_page = self._get_per_page_cols(summary_sh, 16)

            names = []
            sheet_map = {}
            for sh in wb.Sheets:
                try:
                    sname = sh.Name
                except Exception:
                    continue
                sheet_map[sname] = sh
                if sname == summary_sheet_name or sname == "合计":
                    continue
                names.append(sname)

            if not names:
                return False, "没有找到任何人名（除合计外没有其他 sheet）。"

            people_data = []
            for name in names:
                src_sh = sheet_map.get(name)
                if src_sh is None:
                    continue

                try:
                    last_col = self.conn.scan_last_model_col(src_sh)
                except Exception:
                    last_col = 1

                models = []
                time_item = None

                if last_col >= 2:
                    try:
                        rng_h = src_sh.Range(src_sh.Cells(ROW_HEADER, 2),
                                             src_sh.Cells(ROW_HEADER, last_col))
                        rng_v = src_sh.Range(src_sh.Cells(ROW_SUM, 2),
                                             src_sh.Cells(ROW_SUM, last_col))
                        headers = rng_h.Value
                        values = rng_v.Value
                        if not isinstance(headers, tuple):
                            headers = (headers,)
                        if not isinstance(values, tuple):
                            values = (values,)
                        if headers and isinstance(headers[0], tuple):
                            headers = headers[0]
                        if values and isinstance(values[0], tuple):
                            values = values[0]

                        for h, v in zip(headers, values):
                            if h is None:
                                continue
                            h_str = str(h).strip()
                            if not h_str:
                                continue
                            try:
                                v_num = float(v) if v is not None else 0
                            except (ValueError, TypeError):
                                v_num = 0

                            if h_str == "时间":
                                time_item = ("时间", v_num)
                            else:
                                models.append((h_str, v_num))
                    except Exception as e:
                        print(f"读 {name} 失败:", e)

                total_val = self._read_total_value(src_sh, wb_name)
                people_data.append((name, models, time_item, total_val))

            try:
                used = summary_sh.UsedRange
                last_row = used.Row + used.Rows.Count - 1
                last_col = used.Column + used.Columns.Count - 1
                if last_row < 300:
                    last_row = 300
                if last_col < 100:
                    last_col = 100
                rng = summary_sh.Range(summary_sh.Cells(2, 1),
                                       summary_sh.Cells(last_row, last_col))
                rng.ClearContents()
                rng.Borders.LineStyle = -4142
            except Exception as e:
                print("清空失败:", e)

            cur_row = 2
            for name, models, time_item, total_val in people_data:
                segments = self._build_segments(models, time_item, total_val, per_page)

                try:
                    summary_sh.Cells(cur_row, 1).Value = name
                except Exception:
                    pass

                for seg_i, seg in enumerate(segments):
                    r_model = cur_row + 2 * seg_i
                    r_num = r_model + 1

                    if not seg:
                        continue

                    names_col = [x[0] for x in seg]
                    vals_col = [x[1] for x in seg]
                    n_cols = len(seg)

                    try:
                        summary_sh.Range(
                            summary_sh.Cells(r_model, 2),
                            summary_sh.Cells(r_model, n_cols + 1)
                        ).Value = tuple(names_col)
                    except Exception as e:
                        print(f"写 {name} 型号失败:", e)

                    try:
                        summary_sh.Range(
                            summary_sh.Cells(r_num, 2),
                            summary_sh.Cells(r_num, n_cols + 1)
                        ).Value = tuple(vals_col)
                    except Exception as e:
                        print(f"写 {name} 数量失败:", e)

                    try:
                        rng_border = summary_sh.Range(
                            summary_sh.Cells(r_model, 2),
                            summary_sh.Cells(r_num, n_cols + 1)
                        )
                        for edge in [7, 8, 9, 10, 11, 12]:
                            rng_border.Borders(edge).LineStyle = 1
                        rng_border.HorizontalAlignment = -4108
                        rng_border.VerticalAlignment = -4108
                    except Exception as e:
                        print(f"加边框 {name} 失败:", e)

                    try:
                        rng_a = summary_sh.Range(
                            summary_sh.Cells(r_model, 1),
                            summary_sh.Cells(r_num, 1)
                        )
                        rng_a.HorizontalAlignment = -4108
                        rng_a.VerticalAlignment = -4108
                    except Exception:
                        pass

                n_rows = 2 * len(segments)
                cur_row = cur_row + n_rows + 1

            self._safe_save(wb)
            return True, f"合计已生成，共填写 {len(people_data)} 人"

        finally:
            try:
                self.conn.app.ScreenUpdating = True
            except Exception:
                pass
            try:
                self.conn.app.Calculation = -4105
            except Exception:
                pass
            try:
                self.conn.app.EnableEvents = True
            except Exception:
                pass
            try:
                self.conn.app.DisplayAlerts = True
            except Exception:
                pass

    # ---------- 检查并修正公式 ----------
    def verify_and_fix_sheet(self, sh, wb_name):
        fixes = []
        try:
            last_col = self.conn.scan_last_model_col(sh)
        except Exception:
            return fixes
        if last_col < 2:
            return fixes

        is_ganmo = self._is_ganmo(wb_name)

        try:
            rng_h = sh.Range(sh.Cells(ROW_HEADER, 2), sh.Cells(ROW_HEADER, last_col))
            headers = rng_h.Value
            if not isinstance(headers, tuple):
                headers = (headers,)
            if headers and isinstance(headers[0], tuple):
                headers = headers[0]
        except Exception:
            return fixes

        try:
            rng_34 = sh.Range(sh.Cells(ROW_SUM, 2), sh.Cells(ROW_SUM, last_col))
            f34 = rng_34.Formula
            if not isinstance(f34, tuple):
                f34 = (f34,)
            if f34 and isinstance(f34[0], tuple):
                f34 = f34[0]
        except Exception:
            f34 = ()

        if is_ganmo:
            try:
                rng_36 = sh.Range(sh.Cells(ROW_AMOUNT, 2), sh.Cells(ROW_AMOUNT, last_col))
                f36 = rng_36.Formula
                if not isinstance(f36, tuple):
                    f36 = (f36,)
                if f36 and isinstance(f36[0], tuple):
                    f36 = f36[0]
            except Exception:
                f36 = ()
        else:
            f36 = ()

        fix_34 = {}
        fix_36 = {}

        for i, h in enumerate(headers):
            col = 2 + i
            col_letter = self._col_letter(col)
            hs = str(h).strip() if h is not None else ""

            if hs == "":
                continue

            exp34 = f"=SUM({col_letter}{ROW_START}:{col_letter}{ROW_END})"
            got34 = f34[i] if i < len(f34) else None
            got34_s = str(got34).strip() if got34 is not None else ""
            if got34_s.upper() != exp34.upper():
                fix_34[col] = exp34

            if is_ganmo:
                if hs in ("时间", "样品"):
                    got36 = f36[i] if i < len(f36) else None
                    got36_s = str(got36).strip() if got36 is not None else ""
                    if got36_s != "":
                        fix_36[col] = ""
                else:
                    exp36 = f"={col_letter}{ROW_SUM}*{col_letter}{ROW_PRICE}"
                    got36 = f36[i] if i < len(f36) else None
                    got36_s = str(got36).strip() if got36 is not None else ""
                    if got36_s.upper() != exp36.upper():
                        fix_36[col] = exp36

        for col, formula in fix_34.items():
            try:
                self.conn.write_formula(sh, ROW_SUM, col, formula)
                fixes.append(f"{sh.Name}!{self._col_letter(col)}{ROW_SUM}")
            except Exception:
                pass

        for col, formula in fix_36.items():
            try:
                if formula == "":
                    sh.Cells(ROW_AMOUNT, col).ClearContents()
                    fixes.append(f"{sh.Name}!{self._col_letter(col)}{ROW_AMOUNT}清空")
                else:
                    self.conn.write_formula(sh, ROW_AMOUNT, col, formula)
                    fixes.append(f"{sh.Name}!{self._col_letter(col)}{ROW_AMOUNT}")
            except Exception:
                pass

        if is_ganmo:
            skip = ("时间", "样品")
        else:
            skip = ("时间",)

        effective_last = None
        for i in range(len(headers) - 1, -1, -1):
            h = headers[i]
            if h is None:
                continue
            hs = str(h).strip()
            if hs == "" or hs in skip:
                continue
            effective_last = 2 + i
            break

        if effective_last is None:
            return fixes

        if is_ganmo:
            total_row = ROW_TOTAL
            sum_row = ROW_AMOUNT
        else:
            total_row = ROW_PRICE
            sum_row = ROW_SUM

        if effective_last == 2:
            label_col = effective_last
            formula_col = effective_last + 1
        else:
            label_col = effective_last - 1
            formula_col = effective_last

        exp_total = f"=SUM(B{sum_row}:{self._col_letter(effective_last)}{sum_row})"

        label_ok = False
        formula_ok = False
        try:
            lv = sh.Cells(total_row, label_col).Value
            if lv is not None and "总计" in str(lv):
                label_ok = True
        except Exception:
            pass

        try:
            ft = sh.Cells(total_row, formula_col).Formula
            if ft is not None:
                ft_s = str(ft).strip()
                if ft_s.upper() == exp_total.upper():
                    formula_ok = True
        except Exception:
            pass

        if not (label_ok and formula_ok):
            try:
                start_letter = self._col_letter(1)
                end_letter = self._col_letter(last_col + 2)
                sh.Range(f"{start_letter}{total_row}:{end_letter}{total_row}").ClearContents()
            except Exception:
                pass
            try:
                sh.Cells(total_row, label_col).Value = "总计："
                self.conn.write_formula(sh, total_row, formula_col, exp_total)
                fixes.append(f"{sh.Name}!总计行")
            except Exception:
                pass

        return fixes

    def verify_workbook(self, wb):
        """检查并修复指定的单个工作簿"""
        if wb is None:
            return []

        wb_name = wb.Name
        all_fixes = []

        try:
            self.conn.app.ScreenUpdating = False
        except Exception:
            pass
        try:
            self.conn.app.Calculation = -4135
        except Exception:
            pass
        try:
            self.conn.app.EnableEvents = False
        except Exception:
            pass

        try:
            for sh in wb.Sheets:
                try:
                    sname = sh.Name
                except Exception:
                    continue
                if sname == "合计":
                    continue
                try:
                    fixes = self.verify_and_fix_sheet(sh, wb_name)
                    all_fixes.extend(fixes)
                except Exception as e:
                    print(f"检查 {sname} 失败:", e)

            if all_fixes:
                self._safe_save(wb)
        finally:
            try:
                self.conn.app.ScreenUpdating = True
            except Exception:
                pass
            try:
                self.conn.app.Calculation = -4105
            except Exception:
                pass
            try:
                self.conn.app.EnableEvents = True
            except Exception:
                pass

        return all_fixes

    def verify_current_workbook(self):
        """（保留原方法以防万一）检查并修复当前激活的工作簿"""
        wb = self.conn.get_active_workbook()
        return self.verify_workbook(wb)

    # ---------- 清理离职表 ----------
    def find_empty_sheets(self, wb=None):
        """找“离职表”。

        返回 (empty, headerless, err)：
          empty      —— 有型号列表头、但 3~33 行整月没数据的表（可以当离职表删）
          headerless —— 只有日期列、连型号列都没有的表（多半是新建人员，绝不自动删）

        旧版把 headerless 也当空表删掉，会把刚“新增人员”建好的表删没。
        """
        if wb is None:
            wb = self.conn.get_active_workbook()
        if wb is None:
            return [], [], "未获取到活动工作簿"

        empty = []
        headerless = []

        try:
            self.conn.app.ScreenUpdating = False
        except Exception:
            pass
        try:
            self.conn.app.Calculation = -4135
        except Exception:
            pass
        try:
            self.conn.app.EnableEvents = False
        except Exception:
            pass

        try:
            for sh in wb.Sheets:
                name = "未知表"
                try:
                    name = sh.Name
                except Exception:
                    continue

                if name == "合计":
                    continue

                # 只处理打磨表结构的表
                if not self.sheet_is_damo_layout(sh):
                    continue

                try:
                    last_col = self.conn.scan_last_model_col(sh)
                except Exception:
                    continue

                if last_col < 2:
                    headerless.append(name)
                    continue

                try:
                    n_cols = last_col - 1
                    vals = self._read_grid(
                        sh.Range(sh.Cells(ROW_START, 2), sh.Cells(ROW_END, last_col)),
                        ROW_END - ROW_START + 1, n_cols)
                except Exception as e:
                    print(f"读 {name} 失败: {e}")
                    continue

                has_data = False
                for row in vals:
                    for v in row:
                        if v is None:
                            continue
                        s = str(v).strip()
                        if s == "":
                            continue
                        try:
                            if abs(float(s)) < 1e-9:
                                continue
                        except (ValueError, TypeError):
                            pass
                        has_data = True
                        break
                    if has_data:
                        break

                if not has_data:
                    empty.append(name)
        except Exception as e:
            return [], [], f"扫描失败: {e}"
        finally:
            try:
                self.conn.app.ScreenUpdating = True
            except Exception:
                pass
            try:
                self.conn.app.Calculation = -4105
            except Exception:
                pass
            try:
                self.conn.app.EnableEvents = True
            except Exception:
                pass

        return empty, headerless, ""

    def delete_sheets(self, wb=None, sheet_names=None):
        if wb is None:
            wb = self.conn.get_active_workbook()
        if wb is None:
            return False, "未获取到活动工作簿"
        if not sheet_names:
            return False, "未提供要删除的 sheet 列表"

        try:
            total = wb.Sheets.Count
        except Exception:
            total = 0
        if total and len(sheet_names) >= total:
            return False, "不能删除全部工作表（至少保留一个）。"

        try:
            self.conn.app.DisplayAlerts = False
        except Exception:
            pass

        deleted = 0
        try:
            for name in sheet_names:
                try:
                    wb.Sheets(name).Delete()
                    deleted += 1
                except Exception as e:
                    print(f"删除 {name} 失败: {e}")

            return True, f"成功删除 {deleted} 个 sheet"
        except Exception as e:
            return False, f"删除失败：{e}"
        finally:
            try:
                self.conn.app.DisplayAlerts = True
            except Exception:
                pass

    # ---------- 检查与修正页边距及打印方向 ----------
    def check_and_fix_margins(self, wb=None, fix=False):
        if wb is None:
            wb = self.conn.get_active_workbook()
        if wb is None:
            return False, [], "未获取到活动工作簿"

        cm_to_pt = 28.3464567
        target_left = 2.0 * cm_to_pt
        target_right = 1.0 * cm_to_pt
        target_top = 1.0 * cm_to_pt
        target_bottom = 1.0 * cm_to_pt

        tolerance = 2.0
        target_orientation = 2

        non_compliant = []

        try:
            self.conn.app.ScreenUpdating = False
        except Exception:
            pass

        try:
            for sh in wb.Sheets:
                sname = "未知表"
                try:
                    sname = sh.Name
                    ps = sh.PageSetup

                    l = ps.LeftMargin
                    r = ps.RightMargin
                    t = ps.TopMargin
                    b = ps.BottomMargin
                    orient = ps.Orientation

                    is_invalid = False
                    if (abs(l - target_left) > tolerance or
                            abs(r - target_right) > tolerance or
                            abs(t - target_top) > tolerance or
                            abs(b - target_bottom) > tolerance):
                        is_invalid = True

                    if orient != target_orientation:
                        is_invalid = True

                    if is_invalid:
                        non_compliant.append(sname)

                        if fix:
                            ps.LeftMargin = target_left
                            ps.RightMargin = target_right
                            ps.TopMargin = target_top
                            ps.BottomMargin = target_bottom
                            ps.Orientation = target_orientation
                except Exception as e:
                    print(f"处理 {sname} 页边距/方向失败: {e}")
                    continue
        finally:
            try:
                self.conn.app.ScreenUpdating = True
            except Exception:
                pass

        if fix and non_compliant:
            self._safe_save(wb)
            return True, non_compliant, f"已统一修正 {len(non_compliant)} 个 sheet 的页边距和打印方向。"

        return True, non_compliant, ""