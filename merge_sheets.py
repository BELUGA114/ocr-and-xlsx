#!/usr/bin/env python3
"""
将 output/ 中的 xlsx 按月份合并，每人一个 sheet。
输出: output_merged/2025年X月代购明细.xlsx
"""

from __future__ import annotations

import re
from collections import defaultdict
from copy import copy
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.worksheet.worksheet import Worksheet

INPUT_DIR = Path(__file__).parent / "output"
OUTPUT_DIR = Path(__file__).parent / "output_merged"

# 文件名解析: 提取 人名、月份、品类
#   "崔乐厂2025年10月代购明细.xlsx"       -> person=崔乐厂, month=10, type=None
#   "魏振波2025年9月蔬菜代购明细.xlsx"     -> person=魏振波, month=9,  type=蔬菜
#   "2025年10月水果代购明细.xlsx"          -> person=None,   month=10, type=水果
_RE_FILENAME = re.compile(
    r"^(?:(?P<person>.+?))?2025年(?P<month>\d+)月"
    r"(?:(?P<type>水果|蔬菜))?代购明细\.xlsx$"
)


def parse_filename(name: str) -> tuple[str | None, int, str | None] | None:
    """解析文件名，返回 (person, month, type) 或 None。"""
    m = _RE_FILENAME.match(name)
    if not m:
        return None
    person = m.group("person") or None
    month = int(m.group("month"))
    ftype = m.group("type") or None
    return person, month, ftype


def make_sheet_name(person: str | None, ftype: str | None) -> str:
    """生成 sheet 名: '魏振波-蔬菜', '崔乐厂', '水果'"""
    parts = [p for p in [person, ftype] if p]
    return "-".join(parts)


def copy_sheet(src_ws: Worksheet, dst_ws: Worksheet) -> None:
    """将 src_ws 的内容和格式完整复制到 dst_ws。"""
    # 合并单元格
    for mr in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(mr))

    # 列宽
    for col_letter, col_dim in src_ws.column_dimensions.items():
        if col_dim.width:
            dst_ws.column_dimensions[col_letter].width = col_dim.width

    # 行高
    for row_idx, row_dim in src_ws.row_dimensions.items():
        if row_dim.height:
            dst_ws.row_dimensions[row_idx].height = row_dim.height

    # 单元格: 值 + 样式
    for row in src_ws.iter_rows():
        for src_cell in row:
            if isinstance(src_cell, MergedCell):
                continue
            dst_cell = dst_ws.cell(row=src_cell.row, column=src_cell.column)
            dst_cell.value = src_cell.value
            if src_cell.has_style:
                dst_cell.font = copy(src_cell.font)
                dst_cell.border = copy(src_cell.border)
                dst_cell.fill = copy(src_cell.fill)
                dst_cell.number_format = src_cell.number_format
                dst_cell.alignment = copy(src_cell.alignment)


def main():
    if not INPUT_DIR.is_dir():
        print(f"[错误] 输入目录不存在: {INPUT_DIR}")
        return

    files = sorted(INPUT_DIR.glob("*.xlsx"))
    if not files:
        print("[错误] output 目录为空")
        return

    # 按月份分组: {month: [(person, type, filepath), ...]}
    groups: dict[int, list[tuple[str | None, str | None, Path]]] = defaultdict(list)
    skipped: list[str] = []

    for f in files:
        parsed = parse_filename(f.name)
        if parsed is None:
            skipped.append(f.name)
            print(f"[跳过] 无法解析文件名: {f.name}")
            continue
        person, month, ftype = parsed
        groups[month].append((person, ftype, f))

    # 创建输出目录
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    total_sheets = 0
    for month in sorted(groups):
        items = groups[month]
        month_str = f"{month}月"
        out_name = f"2025年{month_str}代购明细.xlsx"
        out_path = OUTPUT_DIR / out_name

        # 按 sheet 名排序
        items.sort(key=lambda x: make_sheet_name(x[0], x[1]))

        print(f"\n[合并] {out_name} ({len(items)} 个工作表)")

        dst_wb = Workbook()
        # 删除默认空 sheet，第一份数据用它的位置
        first = True

        for person, ftype, src_path in items:
            sheet_name = make_sheet_name(person, ftype)
            print(f"  + {sheet_name}  <- {src_path.name}")

            src_wb = load_workbook(src_path)
            src_ws = src_wb.active

            if first:
                dst_ws = dst_wb.active
                dst_ws.title = sheet_name
                first = False
            else:
                dst_ws = dst_wb.create_sheet(title=sheet_name)

            copy_sheet(src_ws, dst_ws)
            src_wb.close()
            total_sheets += 1

        dst_wb.save(out_path)
        print(f"  -> 已保存: {out_path}")

    # 汇总
    print(f"\n{'=' * 60}")
    print(f"  输出: {OUTPUT_DIR.resolve()}")
    print(f"  生成 {len(groups)} 个工作簿, {total_sheets} 个工作表")
    if skipped:
        print(f"  跳过 {len(skipped)} 个无法解析的文件: {skipped}")
    print(f"{'=' * 60}")


if __name__ == "__main__":
    main()
