#!/usr/bin/env python3
"""
中文图片表格 OCR -> XLSX 批量转换工具
使用千问 (Qwen) Vision API 识别复杂表格结构，输出为 xlsx 文件。

特性：
  - 识别复杂多级表头
  - 自动处理合并单元格 (rowspan/colspan)
  - 批量处理目录下所有图片
  - 支持 .png .jpg .jpeg .bmp .webp 格式
  - 输出保留边框、表头加粗、居中对齐，无染色

使用方式：
  1. 在 .env 文件中设置 DASHSCOPE_API_KEY=your_key
     或设置环境变量 DASHSCOPE_API_KEY
  2. 将图片放入 input/ 目录（或通过 --input 指定）
  3. 运行: python ocr_table.py
     输出在 output/ 目录

依赖：openai, openpyxl, Pillow, python-dotenv
"""

from __future__ import annotations

import argparse
import base64
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Any, Optional, cast

from dotenv import load_dotenv  # type: ignore[import-untyped]
from openai import OpenAI
from openpyxl import Workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from PIL import Image


# ---------------------------------------------------------------------------
# 配置
# ---------------------------------------------------------------------------

load_dotenv()

DASHSCOPE_API_KEY = os.getenv("DASHSCOPE_API_KEY")
DASHSCOPE_BASE_URL = "https://dashscope.aliyuncs.com/compatible-mode/v1"

# 可选视觉模型（按推荐顺序）
# 说明：qwen-vl-ocr 会忽略用户 prompt，无法输出结构化 JSON，因此不选。
#       qwen-vl-max / qwen3-vl-plus 可遵循自定义 prompt 输出表格结构。
MODEL_CHOICES = [
    "qwen-vl-max",              # 最强视觉理解，复杂表格首选 (2024/10 快照)
    "qwen3-vl-plus",            # 最新代视觉模型，性价比之选 (2025/12 快照)
    "qwen-vl-plus",             # 轻量视觉模型，简单表格可用
]

DEFAULT_MODEL = "qwen-vl-max"

# 图片分辨率控制参数（DashScope VL 专用）
# min_pixels: 图片最小像素数，低于此值不上采样
# max_pixels: 图片最大像素数，高于此值自动缩放以控制 token 消耗
# 28*28=784 为一个 token，max_pixels 越大识别精度越高但费用越高
IMAGE_MIN_PIXELS = 28 * 28 * 4       #   3,136 (最低)
IMAGE_MAX_PIXELS_DEFAULT = 28 * 28 * 2048  # 1,605,632 (高精度，适合密集表格)

# 支持的图片后缀
IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tiff", ".tif"}

# PDF 转图片配置
POPPLER_PATH = Path(r"E:\Code\poppler-26.02.0\Library\bin")
PDF_DPI = 200  # 渲染 DPI，越高越清晰但文件越大

# API 调用间隔（秒），避免触发限流
API_DELAY = 1.0

# 图片最大边长（像素），超过会本地等比缩放。设为 0 表示仅靠 API 端缩放
MAX_IMAGE_SIZE = 0


# ---------------------------------------------------------------------------
# 图片预处理
# ---------------------------------------------------------------------------

def preprocess_image(image_path: Path) -> tuple[bytes, str]:
    """
    加载图片，若尺寸超限则等比缩放。
    返回 (图片字节, MIME 类型)。
    """
    img = Image.open(image_path).convert("RGB")
    w, h = img.size
    fmt = image_path.suffix.lower()

    # 确定 MIME
    mime_map = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
                ".bmp": "image/bmp", ".webp": "image/webp", ".tiff": "image/tiff",
                ".tif": "image/tiff"}
    mime = mime_map.get(fmt, "image/jpeg")

    if MAX_IMAGE_SIZE > 0 and max(w, h) > MAX_IMAGE_SIZE:
        scale = MAX_IMAGE_SIZE / max(w, h)
        new_size = (int(w * scale), int(h * scale))
        print(f"  [缩放] {w}x{h} -> {new_size[0]}x{new_size[1]}")
        img = img.resize(new_size, Image.LANCZOS)

    # 统一转为 JPEG 发送（兼容性最好，体积小）
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=92)
    return buf.getvalue(), "image/jpeg"


def encode_image_base64(image_bytes: bytes) -> str:
    """将图片字节编码为 base64 字符串。"""
    return base64.b64encode(image_bytes).decode("utf-8")


# ---------------------------------------------------------------------------
# PDF 处理
# ---------------------------------------------------------------------------

def _find_pdftoppm() -> Path:
    """查找 pdftoppm 可执行文件。"""
    name = "pdftoppm.exe" if sys.platform == "win32" else "pdftoppm"
    # 先在 poppler 路径找
    candidate = POPPLER_PATH / name
    if candidate.is_file():
        return candidate
    # 再在 PATH 里找
    which = shutil.which(name)
    if which:
        return Path(which)
    raise FileNotFoundError(
        f"找不到 pdftoppm。请确认 poppler 已安装且路径正确: {POPPLER_PATH}")


def pdf_to_images(pdf_path: Path, dpi: int = PDF_DPI) -> list[Path]:
    """
    将 PDF 每页转为 PNG 图片，返回图片路径列表。
    图片存放在临时目录，调用方负责清理。
    """
    pdftoppm = _find_pdftoppm()
    tmpdir = Path(tempfile.mkdtemp(prefix="ocr_pdf_"))
    prefix = tmpdir / "page"

    result = subprocess.run(
        [str(pdftoppm), "-png", "-r", str(dpi), str(pdf_path), str(prefix)],
        capture_output=True, text=True, timeout=300,
    )
    if result.returncode != 0:
        raise RuntimeError(f"pdftoppm 失败: {result.stderr}")

    pages = sorted(tmpdir.glob("page-*.png"))
    if not pages:
        raise RuntimeError(f"PDF 转换后未生成图片: {pdf_path}")
    print(f"  [PDF] {pdf_path.name}: {len(pages)} 页 -> {len(pages)} 张图片 ({dpi} DPI)")
    return pages


# ---------------------------------------------------------------------------
# 千问 API 调用
# ---------------------------------------------------------------------------

TABLE_EXTRACTION_PROMPT = """分析图片中的表格，输出全部内容。不要遗漏任何一行一列。

输出纯 JSON（不要 markdown 代码块）：
{
  "title": "",
  "cols": 列总数,
  "rows": 数据行总数,
  "header_rows": 表头行数（0=无表头）,
  "cells": [
    [r, c, rs, cs, "text"],
    ...
  ]
}

格式说明：
- cells 中每个元素是 [行, 列, 跨行数, 跨列数, "文字"]
- 行列从 0 开始
- 被合并覆盖的位置不要单独列在 cells 中
- 空白格也必须有条目: [r, c, 1, 1, ""]
- cols 通过数表格的竖线/列边框来确定，包括没有任何文字的空白列
- rows 等于数据区域的总行数，包括空白行
- 数字保留原始格式（逗号、百分号等）
- 多表格只取最主要那个"""



def call_qwen_table_ocr(
    client: OpenAI,
    image_base64: str,
    image_format: str = "image/jpeg",
    model: str = DEFAULT_MODEL,
    max_tokens: int = 16384,
    max_pixels: int = IMAGE_MAX_PIXELS_DEFAULT,
) -> dict[str, Any]:
    """调用千问 VL 识别表格，含重试，返回内部 cell 格式。"""
    last_error: Optional[Exception] = None
    for attempt in range(3):
        try:
            return _call_api_once(client, image_base64, image_format,
                                  model, max_tokens, max_pixels)
        except KeyboardInterrupt:
            raise
        except Exception as e:
            last_error = e
            if attempt < 2:
                wait = (attempt + 1) * 3
                print(f"  [重试] 第 {attempt+1} 次失败，{wait}s 后重试: {e}")
                time.sleep(wait)
    raise last_error  # type: ignore[misc]


def _call_api_once(
    client: OpenAI,
    image_base64: str,
    image_format: str,
    model: str,
    max_tokens: int,
    max_pixels: int,
) -> dict[str, Any]:
    """单次 API 调用 + JSON 解析。"""
    response = client.chat.completions.create(
        model=model,
        messages=[
            {
                "role": "user",
                "content": [
                    {
                        "type": "image_url",
                        "image_url": cast(Any, {
                            "url": f"data:{image_format};base64,{image_base64}",
                            "min_pixels": IMAGE_MIN_PIXELS,
                            "max_pixels": max_pixels,
                        }),
                    },
                    {"type": "text", "text": TABLE_EXTRACTION_PROMPT},
                ],
            }
        ],
        max_tokens=max_tokens,
        temperature=0.1,
    )

    raw_content = response.choices[0].message.content
    if raw_content is None:
        raise RuntimeError("模型返回了空响应内容")
    raw_text = raw_content.strip()
    json_text = _extract_json(raw_text)

    try:
        raw = json.loads(json_text)
    except json.JSONDecodeError as e:
        print(f"  [警告] JSON 解析失败: {e}")
        fixed = _attempt_json_fix(json_text)
        if fixed:
            try:
                raw = json.loads(fixed)
            except json.JSONDecodeError:
                raise RuntimeError(f"无法解析模型返回的 JSON:\n{raw_text[:1000]}") from e
        else:
            raise RuntimeError(f"无法解析模型返回的 JSON:\n{raw_text[:1000]}") from e

    # 如果是紧凑数组格式 [[r,c,rs,cs,text],...]，转换为内部格式
    if "cells" in raw and isinstance(raw["cells"], list) and raw["cells"] and isinstance(raw["cells"][0], list):
        return _parse_cells_array(raw)
    # 兼容旧格式（cells 是 dict 数组）
    if "cells" in raw:
        return raw
    raise RuntimeError(f"模型返回缺少 cells 字段: {list(raw.keys())}")


def _parse_cells_array(raw: dict[str, Any]) -> dict[str, Any]:
    """将 [[r,c,rs,cs,text],...] 格式转换为内部 cell 格式。"""
    raw_cells: list[list[Any]] = raw.get("cells", [])
    cols: int = raw.get("cols", 0)
    rows: int = raw.get("rows", 0)
    title: str = raw.get("title", "") or ""
    header_rows: int = raw.get("header_rows", 0)

    cells: list[dict[str, Any]] = []
    for item in raw_cells:
        if not isinstance(item, list) or len(item) < 5:
            continue
        r, c, rs, cs, text = item[0], item[1], item[2], item[3], item[4]
        cells.append({
            "row": int(r), "col": int(c),
            "rowspan": int(rs), "colspan": int(cs),
            "text": str(text) if text else "",
            "is_header": int(r) < header_rows,
        })

    # 补全：cells 未覆盖到的行列用空白格填充
    covered: set[tuple[int, int]] = set()
    for c in cells:
        for dr in range(c["rowspan"]):
            for dc in range(c["colspan"]):
                covered.add((c["row"] + dr, c["col"] + dc))

    extra = 0
    for r in range(rows):
        for c_idx in range(cols):
            if (r, c_idx) not in covered:
                cells.append({
                    "row": r, "col": c_idx,
                    "rowspan": 1, "colspan": 1,
                    "text": "",
                    "is_header": r < header_rows,
                })
                extra += 1
    if extra > 0:
        print(f"  [补全] cells 缺失 {extra} 个格子，已自动填补")

    return {
        "title": title,
        "column_count": cols,
        "row_count": rows,
        "cells": cells,
    }


def _extract_json(text: str) -> str:
    """从文本中提取 JSON 内容，处理 markdown 代码块等情况。"""
    text = text.strip()

    # 匹配 ```json ... ``` 或 ``` ... ```
    m = re.search(r"```(?:json)?\s*\n?(.*?)\n?```", text, re.DOTALL)
    if m:
        return m.group(1).strip()

    # 如果没有代码块，尝试找到第一个 { 到最后一个 }
    first_brace = text.find("{")
    last_brace = text.rfind("}")
    if first_brace != -1 and last_brace != -1 and last_brace > first_brace:
        return text[first_brace : last_brace + 1]

    return text


def _attempt_json_fix(text: str) -> Optional[str]:
    """尝试修复截断的不完整 JSON。"""
    open_braces = text.count("{") - text.count("}")
    open_brackets = text.count("[") - text.count("]")

    # 如果行末有未闭合的字符串，去掉最后一行
    lines = text.split("\n")
    if lines and '"' in lines[-1] and lines[-1].count('"') % 2 == 1:
        text = "\n".join(lines[:-1])
        open_braces = text.count("{") - text.count("}")
        open_brackets = text.count("[") - text.count("]")

    # 补闭合括号
    text = text.rstrip().rstrip(",")
    text += "]" * open_brackets
    text += "}" * open_braces

    return text if (open_braces > 0 or open_brackets > 0) else None


# ---------------------------------------------------------------------------
# XLSX 构建
# ---------------------------------------------------------------------------

# 样式定义 -- 无染色，仅边框 + 字体 + 对齐
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)

HEADER_FONT = Font(name="微软雅黑", bold=True, size=11)
BODY_FONT = Font(name="微软雅黑", size=10)
TITLE_FONT = Font(name="微软雅黑", bold=True, size=14)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_ALIGN = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT_ALIGN = Alignment(horizontal="right", vertical="center", wrap_text=True)

# 列宽 / 行高 估算参数
BASE_CHAR_WIDTH = 1.35   # 英文字符约 1.35 个单位宽度
CJK_CHAR_WIDTH = 2.15    # CJK 字符约 2.15 个单位宽度
MIN_COL_WIDTH = 4.0
MAX_COL_WIDTH = 45.0
MIN_ROW_HEIGHT = 18.0
MAX_ROW_HEIGHT = 120.0
LINE_HEIGHT = 14.5       # 每行文字约 14.5 pt 高度


def build_xlsx(table_data: dict[str, Any], output_path: Path) -> None:
    """
    根据 OCR 识别结果构建 xlsx 文件。

    关键：以 API 返回的 row_count / column_count 为权威行/列数，
    cells 数据仅负责填充内容和合并，不决定最终行列数。
    """
    wb = Workbook()
    ws = wb.active
    assert ws is not None, "Workbook.active 不应为 None"
    ws.title = "Sheet1"

    cells: list[dict[str, Any]] = table_data.get("cells", [])
    # === 行列数：取 API 字段 和 cells 推断的较大值 ===
    data_row_count: int = table_data.get("row_count", 0)
    data_col_count: int = table_data.get("column_count", 0)
    title: str = table_data.get("title", "") or ""

    if not cells:
        print(f"  [警告] 未识别到单元格数据，生成空文件")
        wb.save(output_path)
        return

    fallback_max_row = max(c["row"] + c.get("rowspan", 1) - 1 for c in cells)
    fallback_max_col = max(c["col"] + c.get("colspan", 1) - 1 for c in cells)
    cells_rows = fallback_max_row + 1
    cells_cols = fallback_max_col + 1

    # 取 API 声明和 cells 推断的较大值，避免模型漏报空白行列
    effective_rows = max(data_row_count, cells_rows) if data_row_count > 0 else cells_rows
    effective_cols = max(data_col_count, cells_cols) if data_col_count > 0 else cells_cols

    print(f"  [构建] xlsx: {effective_rows}行 x {effective_cols}列"
          f" (API {data_row_count}x{data_col_count}"
          f", cells覆盖 {cells_rows}x{cells_cols})")

    # 行列覆盖缺口警告
    if data_row_count > 0 and cells_rows < data_row_count:
        print(f"  [提示] 模型未覆盖尾部 {data_row_count - cells_rows} 行，已补为空白行")
    if data_col_count > 0 and cells_cols < data_col_count:
        print(f"  [提示] 模型未覆盖尾部 {data_col_count - cells_cols} 列，已补为空白列")
    # cells 覆盖超出 API 声明的也要告警（说明 API 字段可能偏小）
    if data_row_count > 0 and cells_rows > data_row_count:
        print(f"  [提示] cells 行数({cells_rows}) > API row_count({data_row_count})，以较大值为准")
    if data_col_count > 0 and cells_cols > data_col_count:
        print(f"  [提示] cells 列数({cells_cols}) > API column_count({data_col_count})，以较大值为准")

    # ----- 标题行 -----
    start_data_row = 1
    if title:
        ws.merge_cells(start_row=1, start_column=1,
                       end_row=1, end_column=effective_cols)
        title_cell = ws.cell(row=1, column=1, value=title)
        title_cell.font = TITLE_FONT
        title_cell.alignment = CENTER_ALIGN
        start_data_row = 2

    # ----- 写入 cells（按行列排序，避免重叠合并冲突） -----
    cells.sort(key=lambda c: (c["row"], c["col"]))

    for c in cells:
        r: int = c["row"]
        col: int = c["col"]
        rs: int = c.get("rowspan", 1)
        cs: int = c.get("colspan", 1)
        text: str = c.get("text", "") or ""
        is_header: bool = c.get("is_header", False)

        excel_row = r + start_data_row
        excel_col = col + 1

        # 忽略越界单元格
        if excel_col > effective_cols or excel_row > (start_data_row + effective_rows - 1):
            continue

        # 跳过已被先前合并覆盖的位置（模型偶尔输出重叠区域）
        if isinstance(ws.cell(row=excel_row, column=excel_col), MergedCell):
            continue

        if rs > 1 or cs > 1:
            end_r = min(excel_row + rs - 1, start_data_row + effective_rows - 1)
            end_c = min(excel_col + cs - 1, effective_cols)
            if end_r >= excel_row and end_c >= excel_col:
                try:
                    ws.merge_cells(start_row=excel_row, start_column=excel_col,
                                   end_row=end_r, end_column=end_c)
                except Exception:
                    pass  # 如果 merge 区域与其他已有 merge 冲突，跳过

        cell = ws.cell(row=excel_row, column=excel_col, value=text)
        cell.border = THIN_BORDER

        if is_header:
            cell.font = HEADER_FONT
            cell.alignment = CENTER_ALIGN
        else:
            cell.font = BODY_FONT
            if _is_numeric(text):
                cell.alignment = RIGHT_ALIGN
            else:
                cell.alignment = LEFT_ALIGN

    # ----- 确保所有格子存在并设默认样式（含空白格），跳过 MergedCell -----
    last_data_row = start_data_row + effective_rows - 1
    blank_filled = 0
    for r_idx in range(start_data_row, last_data_row + 1):
        for c_idx in range(1, effective_cols + 1):
            existing = ws.cell(row=r_idx, column=c_idx)
            if isinstance(existing, MergedCell):
                continue
            if existing.value is None:
                existing.font = BODY_FONT
                existing.alignment = CENTER_ALIGN
                blank_filled += 1
    if blank_filled > 0:
        print(f"  [填充] 补全 {blank_filled} 个空白格")

    # ----- 自适应列宽 + 行高 -----
    _auto_column_width(ws, effective_cols, start_data_row, last_data_row)
    _auto_row_height(ws, effective_cols, start_data_row, last_data_row)

    # ----- 最终：全量逐格强制打框线（存盘前的最后一次遍历） -----
    border_count = 0
    for r in range(1, last_data_row + 1):
        for c in range(1, effective_cols + 1):
            cell = ws.cell(row=r, column=c)
            if isinstance(cell, MergedCell):
                continue
            cell.border = THIN_BORDER
            border_count += 1
    print(f"  [边框] 已为 {border_count} 个单元格设置框线")

    wb.save(output_path)


def _safe_filename(title: str) -> str:
    """将表格标题转为安全的文件名（去除非法字符，截断长度）。"""
    invalid = r'[<>:"/\\|?*\r\n\t]'
    name = re.sub(invalid, "_", title)
    name = re.sub(r"_+", "_", name).strip(" .")
    return name[:120] if name else ""


def _unique_path(output_dir: Path, stem: str) -> Path:
    """返回唯一的输出路径，同名时自动追加 (1), (2) 等后缀。"""
    candidate = output_dir / f"{stem}.xlsx"
    if not candidate.exists():
        return candidate
    n = 1
    while True:
        candidate = output_dir / f"{stem} ({n}).xlsx"
        if not candidate.exists():
            return candidate
        n += 1


def _is_numeric(text: str) -> bool:
    """判断文本是否为数值。"""
    if not text or not text.strip():
        return False
    text = text.strip().replace(",", "").replace("，", "")
    if text.endswith("%") or text.endswith("％"):
        text = text[:-1]
    try:
        float(text)
        return True
    except ValueError:
        return False


def _text_display_width(text: str) -> float:
    """估算文本在 Excel 中的显示宽度（单位：字符列宽）。"""
    width = 0.0
    for ch in text:
        if "一" <= ch <= "鿿" or "　" <= ch <= "〿" or "＀" <= ch <= "￯":
            width += CJK_CHAR_WIDTH
        else:
            width += BASE_CHAR_WIDTH
    return width


def _auto_column_width(ws: Worksheet, col_count: int,
                       start_row: int, end_row: int) -> None:
    """列宽自适应：每列取内容最长单元格的显示宽度。"""
    for col_idx in range(1, col_count + 1):
        max_len = 0.0
        for r in range(start_row, end_row + 1):
            cell = ws.cell(row=r, column=col_idx)
            if isinstance(cell, MergedCell):
                continue
            val = cell.value
            if val is not None and str(val).strip():
                w = _text_display_width(str(val))
                max_len = max(max_len, w)
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = max(MIN_COL_WIDTH,
                                                     min(max_len + 2.0, MAX_COL_WIDTH))


def _auto_row_height(ws: Worksheet, col_count: int,
                     start_row: int, end_row: int) -> None:
    """行高自适应：每行根据列宽估算文字折行后的高度。"""
    for r in range(start_row, end_row + 1):
        max_lines = 1.0
        for col_idx in range(1, col_count + 1):
            cell = ws.cell(row=r, column=col_idx)
            if isinstance(cell, MergedCell):
                continue
            val = cell.value
            if val is None or not str(val).strip():
                continue
            text = str(val)
            col_letter = get_column_letter(col_idx)
            col_w = ws.column_dimensions[col_letter].width or 8.0
            text_w = _text_display_width(text)
            # 扣除 2pt padding 后估算需要的行数
            usable_w = max(col_w - 2.0, 2.0)
            lines = max(1.0, text_w / usable_w)
            max_lines = max(max_lines, lines)
        ws.row_dimensions[r].height = max(MIN_ROW_HEIGHT,
                                          min(max_lines * LINE_HEIGHT + 4.0, MAX_ROW_HEIGHT))


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------

def process_single_image(
    client: OpenAI,
    image_path: Path,
    output_dir: Path,
    model: str,
    dry_run: bool = False,
    max_pixels: int = IMAGE_MAX_PIXELS_DEFAULT,
    max_tokens: int = 16384,
) -> bool:
    """
    处理单张图片: OCR -> 生成 xlsx。
    返回 True 表示成功。
    """
    print(f"\n[处理] {image_path.name}")

    if not image_path.exists():
        print(f"  [错误] 文件不存在: {image_path}")
        return False

    try:
        # 1. 图片预处理
        image_bytes, mime = preprocess_image(image_path)
        image_b64 = encode_image_base64(image_bytes)

        # 2. 调用千问 API
        print(f"  [请求] 发送到 Qwen API ({model})...")
        table_data = call_qwen_table_ocr(client, image_b64, mime, model=model,
                                          max_pixels=max_pixels, max_tokens=max_tokens)

        cell_count = len(table_data.get("cells", []))
        title = table_data.get("title", "")
        rows = table_data.get("row_count", 0)
        cols = table_data.get("column_count", 0)

        print(f"  [完成] 识别: {rows}行 x {cols}列, {cell_count}个单元格")
        if title:
            print(f"  [标题] {title}")

        if dry_run:
            print(f"  [预览] 跳过文件生成")
            _print_preview(table_data)
            return True

        # 3. 生成 xlsx, 优先用表格标题做文件名
        safe_title = _safe_filename(title) if title else ""
        stem = safe_title if safe_title else image_path.stem
        output_path = _unique_path(output_dir, stem)
        output_dir.mkdir(parents=True, exist_ok=True)

        build_xlsx(table_data, output_path)
        print(f"  [保存] {output_path.name}")
        return True

    except KeyboardInterrupt:
        raise
    except Exception as e:
        print(f"  [错误] 处理失败: {e}")
        return False


def _print_preview(data: dict[str, Any], max_rows: int = 5) -> None:
    """打印表格预览（--dry-run 模式）。"""
    cells = data.get("cells", [])
    if not cells:
        print("  (无数据)")
        return

    sorted_cells = sorted(cells, key=lambda c: (c["row"], c["col"]))

    print(f"\n  .{'─' * 60}.")
    for c in sorted_cells[:max_rows * 4]:
        rs = c.get("rowspan", 1)
        cs = c.get("colspan", 1)
        merge = f" [{rs}x{cs}]" if rs > 1 or cs > 1 else ""
        header_tag = " [H]" if c.get("is_header") else ""
        print(f"  | R{c['row']}C{c['col']}{merge}{header_tag}: {c.get('text', '')[:40]}")
    if len(sorted_cells) > max_rows * 4:
        print(f"  | ... (共 {len(sorted_cells)} 个单元格)")
    print(f"  .{'─' * 60}.")


def scan_dir(input_dir: Path) -> tuple[list[Path], list[Path]]:
    """扫描目录，返回 (图片列表, PDF列表)。"""
    images: list[Path] = []
    pdfs: list[Path] = []
    for p in sorted(input_dir.iterdir()):
        if not p.is_file():
            continue
        sfx = p.suffix.lower()
        if sfx in IMAGE_SUFFIXES:
            images.append(p)
        elif sfx == ".pdf":
            pdfs.append(p)
    return images, pdfs


def main():
    parser = argparse.ArgumentParser(
        description="中文图片表格 OCR -> XLSX 批量转换工具 (Qwen API)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python ocr_table.py                           # 处理 input/ 目录下图片和 PDF
  python ocr_table.py -i report.pdf             # PDF 每页生成一个 xlsx
  python ocr_table.py -i my_images/ -o results/ # 指定输入输出目录
  python ocr_table.py --model qwen-vl-plus      # 使用其他模型
  python ocr_table.py --dry-run                 # 仅识别打印预览，不生成文件
        """,
    )
    parser.add_argument(
        "-i", "--input",
        default="input",
        help="输入图片路径或目录 (默认: input/)",
    )
    parser.add_argument(
        "-o", "--output",
        default="output",
        help="输出 xlsx 目录 (默认: output/)",
    )
    parser.add_argument(
        "--model",
        default=DEFAULT_MODEL,
        choices=MODEL_CHOICES,
        help=f"Qwen 模型选择 (默认: {DEFAULT_MODEL})",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="仅 OCR 识别并打印预览，不生成文件",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=API_DELAY,
        help=f"API 调用间隔秒数 (默认: {API_DELAY})",
    )
    parser.add_argument(
        "--max-pixels",
        type=int,
        default=IMAGE_MAX_PIXELS_DEFAULT,
        help=f"API 图片最大像素数 (默认: {IMAGE_MAX_PIXELS_DEFAULT}, 越高越精细)",
    )
    parser.add_argument(
        "--max-tokens",
        type=int,
        default=16384,
        help="API 输出最大 token 数 (默认: 16384, 大表格可调到 32768)",
    )

    args = parser.parse_args()

    max_pixels: int = args.max_pixels
    max_tokens: int = args.max_tokens

    # 检查 API Key
    if not DASHSCOPE_API_KEY:
        print("[错误] 未设置 DASHSCOPE_API_KEY")
        print("       请在 .env 文件中添加: DASHSCOPE_API_KEY=your_key")
        print("       或设置环境变量: $env:DASHSCOPE_API_KEY='your_key'")
        sys.exit(1)

    # 初始化 OpenAI 客户端（指向 DashScope）
    client = OpenAI(
        api_key=DASHSCOPE_API_KEY,
        base_url=DASHSCOPE_BASE_URL,
    )

    input_path = Path(args.input)
    output_dir = Path(args.output)

    # 收集待处理的文件，PDF 展开为每页图片
    pdf_tmpdirs: list[Path] = []  # 记录临时目录，最后统一清理

    if input_path.is_file():
        if input_path.suffix.lower() == ".pdf":
            pages = pdf_to_images(input_path, dpi=PDF_DPI)
            pdf_tmpdirs.append(pages[0].parent)
            images = pages
            print(f"[输入] PDF 单文件: {input_path.name} ({len(images)} 页)")
        else:
            images = [input_path]
            print(f"[输入] 单文件: {input_path.name}")
    elif input_path.is_dir():
        img_files, pdf_files = scan_dir(input_path)
        images = list(img_files)
        for pdf in pdf_files:
            try:
                pages = pdf_to_images(pdf, dpi=PDF_DPI)
                pdf_tmpdirs.append(pages[0].parent)
                images.extend(pages)
            except Exception as e:
                print(f"  [警告] 跳过 PDF '{pdf.name}': {e}")
        print(f"[输入] 扫描目录: {input_path}")
        print(f"      图片 {len(img_files)} 张, PDF {len(pdf_files)} 个 -> 共 {len(images)} 页")
    else:
        print(f"[错误] 输入路径不存在: {input_path}")
        sys.exit(1)

    if not images:
        print("[错误] 没有找到可处理的文件")
        return

    # 统计
    total = len(images)
    success = 0
    fail = 0

    try:
        # 逐张处理
        for i, img_path in enumerate(images, 1):
            print(f"\n{'─' * 60}")
            print(f"  [{i}/{total}]")

            ok = process_single_image(client, img_path, output_dir, args.model,
                                       dry_run=args.dry_run, max_pixels=max_pixels,
                                       max_tokens=max_tokens)
            if ok:
                success += 1
            else:
                fail += 1

            # 间隔以避免限流
            if i < total and not args.dry_run:
                time.sleep(args.delay)
    finally:
        # 无论成功/失败/中断，都清理 PDF 临时目录
        for tmpd in pdf_tmpdirs:
            try:
                shutil.rmtree(tmpd, ignore_errors=True)
            except Exception:
                pass

    # 汇总
    print(f"\n{'=' * 60}")
    print(f"  完成: {total} 张图片")
    print(f"  成功: {success}  失败: {fail}")
    if not args.dry_run and success > 0:
        print(f"  输出: {output_dir.resolve()}")
    print(f"{'=' * 60}")


if __name__ == "__main__":
    main()
