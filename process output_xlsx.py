#!/usr/bin/env python3
"""
后处理 output/ 中的 xlsx 文件：
  1. "特菜" -> "青菜"
  2. 文件名和标题添加 "2025年"
  3. 日期列只保留 月.日 格式
  4. 其余格式完全不动
"""

from __future__ import annotations

import re
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

OUTPUT_DIR = Path(__file__).parent / "output"

# ---------------------------------------------------------------------------
# 日期列检测 & 转换
# ---------------------------------------------------------------------------

# 日期匹配模式：(month, day) 捕获组
_RE_DATE_PATTERNS = [
    # 2025.9.2, 2025/9/2, 2025-9-2
    re.compile(r"^\d{4}[./-](\d{1,2})[./-](\d{1,2})$"),
    # 9.2, 9/2, 9-2
    re.compile(r"^(\d{1,2})[./-](\d{1,2})$"),
    # 9月2日
    re.compile(r"^(\d{1,2})月(\d{1,2})日$"),
    # 2025年9月2日
    re.compile(r"^\d{4}年(\d{1,2})月(\d{1,2})日$"),
]


def _is_date_like(text: str) -> bool:
    """判断字符串是否像日期（不含年份也可以）。"""
    if not text or not text.strip():
        return False
    text = text.strip()
    return any(p.match(text) for p in _RE_DATE_PATTERNS)


def _extract_month_day(text: str) -> str:
    """从日期字符串提取 '月.日' 格式。不匹配则原样返回。"""
    text = text.strip()
    for p in _RE_DATE_PATTERNS:
        m = p.match(text)
        if m:
            return f"{int(m.group(1))}.{int(m.group(2))}"
    return text


def _find_date_columns(ws) -> list[int]:
    """
    自动检测日期列。策略：
    1. 优先找表头行含"日期"的列
    2. 若无表头或未找到，扫描所有列，选日期值占比 > 50% 的列
    """
    candidate_cols: set[int] = set()

    # 策略1: 表头匹配
    for r in range(1, min(4, ws.max_row + 1)):
        for c in range(1, ws.max_column + 1):
            v = str(ws.cell(row=r, column=c).value or "")
            if "日期" in v:
                candidate_cols.add(c)
        if candidate_cols:
            break

    # 策略2: 内容扫描（补漏 + 验证）
    confirmed: list[int] = []
    cols_to_scan = list(candidate_cols) if candidate_cols else list(range(1, ws.max_column + 1))
    for c in cols_to_scan:
        date_count = 0
        total = 0
        for r in range(1, ws.max_row + 1):
            cell = ws.cell(row=r, column=c)
            if isinstance(cell, MergedCell):
                continue
            v = str(cell.value or "").strip()
            if not v:
                continue
            total += 1
            if _is_date_like(v):
                date_count += 1
        if total >= 3 and date_count / total >= 0.5:
            confirmed.append(c)

    return confirmed


# ---------------------------------------------------------------------------
# 文件处理
# ---------------------------------------------------------------------------

def _add_year_to_title(title: str) -> str:
    """在标题前添加 2025年（如果标题中还没有 2025）。"""
    title = (title or "").strip()
    if not title:
        return title
    if "2025" in title:
        return title  # 已经包含年份
    return f"2025年{title}"


def process_xlsx(filepath: Path) -> bool:
    """
    处理单个 xlsx。原地修改，返回 True 表示有改动。
    """
    wb = load_workbook(filepath)
    ws = wb.active
    assert ws is not None

    changed = False

    # 1. 找到日期列
    date_cols = _find_date_columns(ws)
    if date_cols:
        print(f"  [日期列] {date_cols}")

    # 2. 找到标题（Row 1 merge 的左上角 或 A1）
    title_cell = ws.cell(row=1, column=1)
    old_title = str(title_cell.value or "").strip()
    new_title = _add_year_to_title(old_title)
    if new_title != old_title:
        title_cell.value = new_title
        changed = True
        print(f"  [标题] {old_title} -> {new_title}")

    # 3. 遍历所有格子: 替换文字 + 转换日期
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row,
                            min_col=1, max_col=ws.max_column):
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            val = cell.value
            if val is None:
                continue
            text = str(val)

            # 替换 "特菜" -> "青菜"
            if "特菜" in text:
                cell.value = text.replace("特菜", "青菜")
                changed = True

            # 日期列转换
            if date_cols and cell.column in date_cols and _is_date_like(text):
                new_val = _extract_month_day(text)
                if new_val != text:
                    cell.value = new_val
                    changed = True

    wb.save(filepath)
    return changed


def main():
    output_dir = OUTPUT_DIR
    if not output_dir.is_dir():
        print(f"[错误] output 目录不存在: {output_dir}")
        return

    files = sorted(output_dir.glob("*.xlsx"))
    if not files:
        print("[错误] output 目录为空")
        return

    processed = 0
    skipped = 0

    for f in files:
        print(f"\n[处理] {f.name}")

        # 处理文件内容
        changed = process_xlsx(f)

        # 重命名: 添加 2025年 前缀（文件名中已有 2025 则跳过）
        old_name = f.name
        if "2025" not in old_name:
            new_name = f"2025年{old_name}"
            new_path = f.parent / new_name
            # 避免重名冲突
            n = 1
            while new_path.exists():
                new_path = f.parent / f"2025年{old_name[:-5]} ({n}).xlsx"
                n += 1
            f.rename(new_path)
            print(f"  [重命名] {old_name} -> {new_path.name}")
            changed = True

        if changed:
            processed += 1
        else:
            skipped += 1

    print(f"\n{'=' * 60}")
    print(f"  完成: 处理 {processed} 个, 跳过 {skipped} 个 (无改动)")
    print(f"{'=' * 60}")


if __name__ == "__main__":
    main()
