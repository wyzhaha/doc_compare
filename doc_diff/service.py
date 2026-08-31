from __future__ import annotations

import html
import json
import os
import re
import subprocess
from zipfile import BadZipFile
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple


SPACE_RE = re.compile(r"\s+")
PUNCT_RE = re.compile(r"[\s\.,;:!\?\-_/\\|()\[\]{}<>\"'`~，。；：！？、（）【】《》“”‘’]+")


def _norm(value, options: Optional[dict] = None) -> str:
    opts = options or {}
    text = "" if value is None else str(value)
    text = SPACE_RE.sub(" ", text).strip()
    if opts.get("case_insensitive"):
        text = text.lower()
    if opts.get("ignore_punctuation"):
        text = PUNCT_RE.sub("", text)
    elif opts.get("ignore_whitespace", True):
        text = SPACE_RE.sub("", text)
    return text


def _similarity(left: str, right: str) -> float:
    if not left and not right:
        return 1.0
    if not left or not right:
        return 0.0
    return SequenceMatcher(None, left, right, autojunk=False).ratio()


def _inline_diff(left: str, right: str) -> List[dict]:
    matcher = SequenceMatcher(None, left, right, autojunk=False)
    result = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            continue
        result.append({"op": tag, "left": left[i1:i2], "right": right[j1:j2]})
    return result


def _excel_cell_text(cell) -> str:
    if cell.value is None:
        return ""
    return str(cell.value).strip()


def _extract_xlsx_with_excel_com(path: str, options: Optional[dict] = None) -> Tuple[dict, dict]:
    """Read a Windows-controlled workbook through the locally installed Excel app.

    Enterprise document control can encrypt an xlsx on disk so it is no longer a
    ZIP archive. Excel itself can still open the file after the user session has
    been authorized, making it a narrowly-scoped fallback for local Windows use.
    """
    opts = options or {}
    sheet_name = str(opts.get("sheet_name") or "").strip()
    compare_formula = bool(opts.get("compare_excel_formula", True))
    script = r'''
$ErrorActionPreference = 'Stop'
$OutputEncoding = [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new()
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
  $workbook = $excel.Workbooks.Open($env:DOC_DIFF_EXCEL_PATH, 0, $true)
  $sheetName = $env:DOC_DIFF_SHEET_NAME
  if ($sheetName) {
    try { $sheet = $workbook.Worksheets.Item($sheetName) }
    catch { throw "Excel 中不存在指定 sheet: $sheetName" }
  } else { $sheet = $workbook.Worksheets.Item(1) }
  $cells = @()
  $range = $sheet.UsedRange
  for ($row = 1; $row -le $range.Rows.Count; $row++) {
    for ($column = 1; $column -le $range.Columns.Count; $column++) {
      $cell = $range.Cells.Item($row, $column)
      $value = $cell.Value2
      if ($null -eq $value -or [string]$value -eq '') { continue }
      $formula = [string]$cell.Formula
      $text = if ($env:DOC_DIFF_COMPARE_FORMULA -eq '1' -and $formula.StartsWith('=')) { $formula } else { [string]$value }
      $cells += [PSCustomObject]@{
        coordinate = $cell.Address($false, $false)
        row = $cell.Row
        column = $cell.Column
        text = $text
        has_formula = $formula.StartsWith('=')
      }
    }
  }
  $sheets = @($workbook.Worksheets | ForEach-Object { $_.Name })
  [PSCustomObject]@{ sheet = $sheet.Name; sheets = $sheets; cells = $cells } | ConvertTo-Json -Depth 5 -Compress
} finally {
  if ($workbook) { $workbook.Close($false) }
  $excel.Quit()
  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
}
'''
    environment = os.environ.copy()
    environment.update({
        "DOC_DIFF_EXCEL_PATH": os.path.abspath(path),
        "DOC_DIFF_SHEET_NAME": sheet_name,
        "DOC_DIFF_COMPARE_FORMULA": "1" if compare_formula else "0",
    })
    completed = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=environment,
        timeout=180,
        check=False,
    )
    if completed.returncode != 0:
        error = (completed.stderr or completed.stdout or "Excel 自动化读取失败").strip()
        raise RuntimeError(error)

    try:
        payload = json.loads(completed.stdout.strip())
    except json.JSONDecodeError as exc:
        raise RuntimeError("Excel 自动化返回格式无效") from exc

    cells = {}
    for cell in payload.get("cells") or []:
        text = str(cell.get("text") or "").strip()
        if not text:
            continue
        coordinate = str(cell["coordinate"])
        cells[coordinate] = {
            "id": coordinate,
            "location": f"{payload['sheet']}!{coordinate}",
            "text": text,
            "normalized": _norm(text, opts),
            "metadata": {
                "sheet": payload["sheet"],
                "coordinate": coordinate,
                "row": cell["row"],
                "column": cell["column"],
                "has_formula": bool(cell.get("has_formula")),
                "reader": "excel_com",
            },
        }
    return cells, {
        "file_type": "excel",
        "sheet": payload["sheet"],
        "sheets": payload.get("sheets") or [],
        "reader": "excel_com",
    }


def _extract_xlsx(path: str, options: Optional[dict] = None) -> Tuple[dict, dict]:
    from openpyxl import load_workbook

    opts = options or {}
    try:
        workbook = load_workbook(
            path,
            data_only=not bool(opts.get("compare_excel_formula", True)),
            read_only=False,
        )
    except (BadZipFile, PermissionError, OSError) as original_error:
        if os.name != "nt":
            raise
        try:
            return _extract_xlsx_with_excel_com(path, opts)
        except Exception as com_error:
            raise RuntimeError(
                f"无法读取 Excel 文件。openpyxl: {original_error}; Excel 自动化: {com_error}"
            ) from com_error
    sheet_name = str(opts.get("sheet_name") or "").strip()
    if sheet_name:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"Excel 中不存在指定 sheet: {sheet_name}")
        sheet = workbook[sheet_name]
    else:
        sheet = workbook.worksheets[0]

    cells = {}
    for row in sheet.iter_rows():
        for cell in row:
            text = _excel_cell_text(cell)
            if not text:
                continue
            cells[cell.coordinate] = {
                "id": cell.coordinate,
                "location": f"{sheet.title}!{cell.coordinate}",
                "text": text,
                "normalized": _norm(text, opts),
                "metadata": {
                    "sheet": sheet.title,
                    "coordinate": cell.coordinate,
                    "row": cell.row,
                    "column": cell.column,
                    "has_formula": isinstance(cell.value, str) and cell.value.startswith("="),
                },
            }

    return cells, {"file_type": "excel", "sheet": sheet.title, "sheets": workbook.sheetnames}


def _extract_xls(path: str, options: Optional[dict] = None) -> Tuple[dict, dict]:
    import pandas as pd

    opts = options or {}
    sheet_name = opts.get("sheet_name")
    data = pd.read_excel(path, sheet_name=sheet_name if sheet_name else 0, header=None, dtype=object)
    actual_sheet_name = str(sheet_name or 0)
    cells = {}
    for row_index, row in data.iterrows():
        for col_index, value in row.items():
            if pd.isna(value):
                continue
            text = str(value).strip()
            if not text:
                continue
            coord = f"R{int(row_index) + 1}C{int(col_index) + 1}"
            cells[coord] = {
                "id": coord,
                "location": f"{actual_sheet_name}!{coord}",
                "text": text,
                "normalized": _norm(text, opts),
                "metadata": {
                    "sheet": actual_sheet_name,
                    "coordinate": coord,
                    "row": int(row_index) + 1,
                    "column": int(col_index) + 1,
                    "legacy_xls": True,
                },
            }
    return cells, {"file_type": "excel", "sheet": actual_sheet_name, "sheets": [actual_sheet_name]}


def _extract_docx_lines(path: str, options: Optional[dict] = None) -> Tuple[dict, dict]:
    from docx import Document

    opts = options or {}
    doc = Document(path)
    items = {}
    index = 1
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue
        key = f"p{index}"
        items[key] = {
            "id": key,
            "location": f"paragraph {index}",
            "text": text,
            "normalized": _norm(text, opts),
            "metadata": {"paragraph": index},
        }
        index += 1
    return items, {"file_type": "word"}


def _extract_pdf_lines(path: str, options: Optional[dict] = None) -> Tuple[dict, dict]:
    from PyPDF2 import PdfReader

    opts = options or {}
    reader = PdfReader(path)
    items = {}
    index = 1
    for page_index, page in enumerate(reader.pages, start=1):
        text = page.extract_text() or ""
        for line in text.splitlines():
            line = line.strip()
            if not line:
                continue
            key = f"page{page_index}.line{index}"
            items[key] = {
                "id": key,
                "location": f"page {page_index} line {index}",
                "text": line,
                "normalized": _norm(line, opts),
                "metadata": {"page": page_index, "line": index},
            }
            index += 1
    return items, {"file_type": "pdf", "page_count": len(reader.pages)}


def _extract(path: str, options: Optional[dict] = None) -> Tuple[dict, dict]:
    ext = Path(path).suffix.lower()
    if ext in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        return _extract_xlsx(path, options)
    if ext == ".xls":
        return _extract_xls(path, options)
    if ext == ".docx":
        return _extract_docx_lines(path, options)
    if ext == ".pdf":
        return _extract_pdf_lines(path, options)
    raise ValueError(f"暂不支持的文件类型: {ext}")


def _build_diffs(left_items: dict, right_items: dict, options: Optional[dict] = None) -> Tuple[List[dict], dict]:
    opts = options or {}
    include_unchanged = bool(opts.get("include_unchanged", False))
    diffs = []
    summary = {
        "total_left_elements": len(left_items),
        "total_right_elements": len(right_items),
        "unchanged": 0,
        "modified": 0,
        "added": 0,
        "deleted": 0,
        "returned": 0,
    }

    for key in sorted(set(left_items) | set(right_items), key=_sort_key):
        left = left_items.get(key)
        right = right_items.get(key)
        if left and right:
            if left["normalized"] == right["normalized"]:
                diff_type = "unchanged"
            else:
                diff_type = "modified"
        elif left:
            diff_type = "deleted"
        else:
            diff_type = "added"

        summary[diff_type] += 1
        if diff_type == "unchanged" and not include_unchanged:
            continue

        left_text = left["text"] if left else ""
        right_text = right["text"] if right else ""
        item = {
            "type": diff_type,
            "left_location": left["location"] if left else "",
            "right_location": right["location"] if right else "",
            "left_text": left_text,
            "right_text": right_text,
            "left_id": left["id"] if left else "",
            "right_id": right["id"] if right else "",
            "similarity": round(_similarity(left.get("normalized", "") if left else "", right.get("normalized", "") if right else ""), 4),
            "inline_diff": _inline_diff(left_text, right_text) if diff_type == "modified" else [],
            "metadata": {
                "left": left.get("metadata", {}) if left else {},
                "right": right.get("metadata", {}) if right else {},
            },
        }
        diffs.append(item)

    summary["returned"] = len(diffs)
    return diffs, summary


def _sort_key(value: str):
    match = re.match(r"([A-Z]+)(\d+)$", value)
    if match:
        col = 0
        for ch in match.group(1):
            col = col * 26 + ord(ch) - 64
        return (int(match.group(2)), col, value)
    nums = [int(x) for x in re.findall(r"\d+", value)]
    return tuple(nums) + (value,)


def _write_json(payload: dict, output_dir: str, run_id: str) -> str:
    path = os.path.join(output_dir, f"original_diff_{run_id}.json")
    with open(path, "w", encoding="utf-8") as file:
        json.dump(payload, file, ensure_ascii=False, indent=2)
    return path


def _write_xlsx(diffs: List[dict], output_dir: str, run_id: str) -> str:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    path = os.path.join(output_dir, f"original_diff_{run_id}.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "original_diff"
    headers = ["type", "left_location", "right_location", "similarity", "left_text", "right_text", "inline_diff"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill(fill_type="solid", fgColor="F3F4F6")
    for item in diffs:
        ws.append([
            item["type"],
            item["left_location"],
            item["right_location"],
            item["similarity"],
            item["left_text"],
            item["right_text"],
            json.dumps(item["inline_diff"], ensure_ascii=False),
        ])
    for column, width in zip("ABCDEFG", [14, 28, 28, 12, 50, 50, 50]):
        ws.column_dimensions[column].width = width
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)
    return path


def _write_html(payload: dict, output_dir: str, run_id: str) -> str:
    path = os.path.join(output_dir, f"original_diff_{run_id}.html")
    rows = []
    for item in payload["diffs"]:
        rows.append(
            "<tr>"
            f"<td>{html.escape(item['type'])}</td>"
            f"<td>{html.escape(item.get('left_location') or '')}</td>"
            f"<td>{html.escape(item.get('right_location') or '')}</td>"
            f"<td>{html.escape(str(item.get('similarity') or ''))}</td>"
            f"<td><pre>{html.escape(item.get('left_text') or '')}</pre></td>"
            f"<td><pre>{html.escape(item.get('right_text') or '')}</pre></td>"
            "</tr>"
        )
    summary = payload["summary"]
    content = f"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <title>原文比对报告</title>
  <style>
    body{{font-family:Arial,'Microsoft YaHei',sans-serif;margin:24px;color:#111827}}
    .summary{{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:16px}}
    .metric{{border:1px solid #e5e7eb;border-radius:6px;padding:10px 14px;background:#f9fafb}}
    table{{width:100%;border-collapse:collapse;table-layout:fixed}}
    th,td{{border:1px solid #e5e7eb;padding:8px;vertical-align:top}}
    th{{background:#f3f4f6}}
    pre{{white-space:pre-wrap;word-break:break-word;margin:0;font-family:inherit}}
  </style>
</head>
<body>
  <h1>原文比对报告</h1>
  <div class="summary">
    <div class="metric">修改: {summary['modified']}</div>
    <div class="metric">新增: {summary['added']}</div>
    <div class="metric">删除: {summary['deleted']}</div>
    <div class="metric">未变化: {summary['unchanged']}</div>
  </div>
  <table>
    <thead><tr><th>类型</th><th>文档A位置</th><th>文档B位置</th><th>相似度</th><th>文档A原文</th><th>文档B原文</th></tr></thead>
    <tbody>{''.join(rows)}</tbody>
  </table>
</body>
</html>"""
    with open(path, "w", encoding="utf-8") as file:
        file.write(content)
    return path


def compare_original_documents(left_path: str, right_path: str, options: Optional[dict] = None, output_dir: Optional[str] = None) -> dict:
    opts = options or {}
    left_items, left_meta = _extract(left_path, opts)
    right_items, right_meta = _extract(right_path, opts)
    diffs, summary = _build_diffs(left_items, right_items, opts)
    payload = {
        "left": {"path": os.path.abspath(left_path), **left_meta, "element_count": len(left_items)},
        "right": {"path": os.path.abspath(right_path), **right_meta, "element_count": len(right_items)},
        "summary": summary,
        "diffs": diffs,
        "exports": {},
    }

    if output_dir:
        os.makedirs(output_dir, exist_ok=True)
        run_id = datetime.now().strftime("%Y%m%d_%H%M%S")
        payload["exports"] = {
            "xlsx": _write_xlsx(diffs, output_dir, run_id),
            "html": _write_html(payload, output_dir, run_id),
        }
        payload["exports"]["json"] = _write_json(payload, output_dir, run_id)

    return payload
