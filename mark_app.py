#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import re
import sys
from datetime import datetime, date
from tkinter import Tk, filedialog, messagebox

import openpyxl
from openpyxl.cell.cell import MergedCell


# ---------- 打包友好：读取内置资源 ----------
def resource_base_dir():
    return getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))


# ---------- 工具 ----------
def pick_file(title: str, filetypes=(("Excel files", "*.xlsx *.xlsm *.xltx *.xltm"), ("All files", "*.*"))):
    root = Tk()
    root.withdraw()
    root.update()
    path = filedialog.askopenfilename(title=title, filetypes=filetypes)
    root.destroy()
    return path


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float):
        if abs(v - int(v)) < 1e-9:
            return str(int(v))
        return str(v)
    return str(v).strip()


def sanitize_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", str(name)).strip()


def unique_path(dirpath: str, filename: str) -> str:
    base, ext = os.path.splitext(filename)
    cand = os.path.join(dirpath, filename)
    i = 2
    while os.path.exists(cand):
        cand = os.path.join(dirpath, f"{base}-{i}{ext}")
        i += 1
    return cand


def before_bracket_digits(text: str) -> str:
    """括号前内容 -> 仅保留数字"""
    t = fmt(text)
    for br in ("（", "("):
        if br in t:
            t = t.split(br)[0]
            break
    return re.sub(r"[^0-9]", "", t)


def fmt_dim(val) -> str:
    """
    维度/毛重格式：
    - 21 / 21.0 -> '21'
    - 21.50 -> '21.5'
    - 解析不了数字则原样
    """
    if val is None:
        return ""
    raw = str(val).strip()
    if raw == "":
        return ""
    raw_clean = raw.replace(",", "")
    try:
        f = float(raw_clean)
    except Exception:
        return raw
    if abs(f - round(f)) < 1e-9:
        return str(int(round(f)))
    sflt = f"{f}"
    if "e" in sflt or "E" in sflt:
        sflt = f"{f:.10f}"
    sflt = sflt.rstrip("0").rstrip(".")
    return sflt


def normalize_colon_space(text: str) -> str:
    """把 ':' 或 '：' 后面的空格统一成 1 个空格"""
    s0 = "" if text is None else str(text)
    return re.sub(r'([：:])\s*', r'\1 ', s0).strip()


def ensure_template_path(base_dir: str, default_name: str, dialog_title: str):
    p = os.path.join(base_dir, default_name)
    if os.path.exists(p):
        return p
    picked = pick_file(dialog_title)
    if not picked:
        raise FileNotFoundError(f"模板未选择：{default_name}")
    return picked


# ---------- 合并单元格安全写入 ----------
def _writable_cell(ws, addr: str):
    c = ws[addr]
    if isinstance(c, MergedCell):
        for r in ws.merged_cells.ranges:
            if addr in r:
                tl = str(r).split(":")[0]  # top-left
                return ws[tl]
    return c


def set_cell(ws, addr: str, value):
    _writable_cell(ws, addr).value = value


def get_cell(ws, addr: str):
    return _writable_cell(ws, addr).value


def freeze_formulas(ws_target, ws_cached):
    """只保留值，不保留公式（跳过非左上角的合并格）"""
    max_row = ws_target.max_row
    max_col = ws_target.max_column
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            cell = ws_target.cell(r, c)
            if isinstance(cell, MergedCell):
                continue
            v = cell.value
            if isinstance(v, str) and v.startswith("="):
                cell.value = ws_cached.cell(r, c).value


def is_blank_row(ws, r: int) -> bool:
    for c in range(1, ws.max_column + 1):
        v = ws.cell(r, c).value
        if v is not None and str(v).strip() != "":
            return False
    return True


def last_meaningful_row(ws, start_row: int = 2) -> int:
    r = ws.max_row
    while r >= start_row and is_blank_row(ws, r):
        r -= 1
    return r


def row_contains_keywords(ws, r: int, keywords=("汇总", "合计", "总计")) -> bool:
    joined = ""
    for c in range(1, ws.max_column + 1):
        v = ws.cell(r, c).value
        if v is None:
            continue
        s0 = str(v).strip()
        if s0:
            joined += s0
    return any(k in joined for k in keywords)


# ---------- 核心填充逻辑 ----------
def fill_mark(ws, row_data):
    # A9/A10/A11/A13/A14：冒号后统一加 1 个空格
    set_cell(ws, "A9",  normalize_colon_space(f"{fmt(get_cell(ws, 'A9'))}076"))
    set_cell(ws, "A10", normalize_colon_space(f"{fmt(get_cell(ws, 'A10'))}{fmt(row_data['E'])}"))
    set_cell(ws, "A11", normalize_colon_space(f"{fmt(get_cell(ws, 'A11'))}{fmt(row_data['H'])}"))

    # A12 不要求改冒号空格（保持你原逻辑）
    set_cell(ws, "A12", f"{fmt(get_cell(ws, 'A12'))}{fmt(row_data['I'])}")

    l_val = fmt(row_data["L"])
    set_cell(ws, "A13", normalize_colon_space(f"{fmt(get_cell(ws, 'A13'))}{l_val}pcs only"))
    set_cell(ws, "A14", normalize_colon_space(f"{fmt(get_cell(ws, 'A14'))}{l_val}pcs only"))

    # 把 15C 的内容删除，放在 15A 的最后面（用 M）
    m_val = fmt(row_data["M"])
    a15_orig = fmt(get_cell(ws, "A15"))
    if m_val:
        set_cell(ws, "A15", (f"{a15_orig} {m_val}").strip())
    else:
        set_cell(ws, "A15", a15_orig)

    # C15 清空
    set_cell(ws, "C15", "")

    # 毛重/净重：不要保留模板里多余空格 -> 重写成 “标签 数字 KGS”
    gross = fmt_dim(row_data["R"])
    net   = fmt_dim(row_data["Q"])

    def weight_line(label_cell_text: str, number_text: str) -> str:
        base = fmt(label_cell_text)
        m = re.match(r"^\s*(.*?[：:])", base)  # 兼容 ： 和 :
        label = m.group(1).strip() if m else base.strip()
        if not label:
            label = "WT:"
        return f"{label} {number_text} KGS".strip()

    e10_base = get_cell(ws, "E10")
    e11_base = get_cell(ws, "E11")

    set_cell(ws, "E10", weight_line(e10_base, gross) if gross else fmt(e10_base))
    set_cell(ws, "E11", weight_line(e11_base, net) if net else fmt(e11_base))

    # 维度：D:{L}×{W}×{H}CMS
    length_v = fmt_dim(row_data["N"])
    width_v  = fmt_dim(row_data["O"])
    height_v = fmt_dim(row_data["P"])
    set_cell(ws, "E12", f"D:{length_v}×{width_v}×{height_v}CMS")


def main():
    try:
        data_path = pick_file("请选择第一个表格（数据表）")
        if not data_path:
            return

        base_dir = resource_base_dir()
        au_tpl = ensure_template_path(base_dir, "AU唛头范本.xlsx", "找不到 AU唛头范本.xlsx，请选择 AU 模板文件")
        nz_tpl = ensure_template_path(base_dir, "NZ唛头范本.xlsx", "找不到 NZ唛头范本.xlsx，请选择 NZ 模板文件")

        wb_data = openpyxl.load_workbook(data_path, data_only=True)
        ws_data = wb_data.active
        out_dir = os.path.dirname(data_path)

        # 跳过末尾空行 + 跳过最后汇总/合计/总计行
        end_row = last_meaningful_row(ws_data, start_row=2)
        if end_row >= 2 and row_contains_keywords(ws_data, end_row, keywords=("汇总", "合计", "总计")):
            end_row -= 1

        produced = 0

        for r in range(2, end_row + 1):
            sales_contract = fmt(ws_data[f"D{r}"].value)
            if not sales_contract:
                continue

            row_data = {
                "D": ws_data[f"D{r}"].value,
                "E": ws_data[f"E{r}"].value,
                "G": ws_data[f"G{r}"].value,
                "H": ws_data[f"H{r}"].value,
                "I": ws_data[f"I{r}"].value,
                "L": ws_data[f"L{r}"].value,
                "M": ws_data[f"M{r}"].value,

                "N": ws_data[f"N{r}"].value,
                "O": ws_data[f"O{r}"].value,
                "P": ws_data[f"P{r}"].value,

                "Q": ws_data[f"Q{r}"].value,
                "R": ws_data[f"R{r}"].value,
            }

            is_nz = "NZ" in sales_contract.upper()
            tpl_path = nz_tpl if is_nz else au_tpl
            market = "NZ" if is_nz else "AU"

            wb_tpl = openpyxl.load_workbook(tpl_path, data_only=False)
            ws_tpl = wb_tpl.active
            wb_tpl_cached = openpyxl.load_workbook(tpl_path, data_only=True)
            ws_tpl_cached = wb_tpl_cached.active

            fill_mark(ws_tpl, row_data)
            freeze_formulas(ws_tpl, ws_tpl_cached)

            # 文件名（你定的风格）
            e_sales = fmt(row_data["D"])
            key_digits = before_bracket_digits(row_data["H"]) or fmt(row_data["H"])
            cname = fmt(row_data["G"])
            out_name = f"{e_sales} {key_digits}#{cname} 唛头（{market}）.xlsx"
            out_name = sanitize_filename(out_name)
            out_path = unique_path(out_dir, out_name)

            wb_tpl.save(out_path)
            produced += 1

        root = Tk()
        root.withdraw()
        messagebox.showinfo("完成", f"已生成 {produced} 份唛头文件。\n保存位置：\n{out_dir}")
        root.destroy()

    except Exception as e:
        root = Tk()
        root.withdraw()
        messagebox.showerror("出错了", str(e))
        root.destroy()


if __name__ == "__main__":
    main()