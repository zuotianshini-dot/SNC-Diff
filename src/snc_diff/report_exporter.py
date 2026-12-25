"""导出 HTML 与 Excel 对比报告。"""

from __future__ import annotations

import base64
import html
from datetime import datetime
from pathlib import Path

from snc_diff.branding import COMPANY_NAME, COMPANY_NAME_EN, PRODUCT_NAME, logo_path
from snc_diff.models import (
    KIND_LABELS_ZH,
    STATUS_ADDED,
    STATUS_DELETED,
    STATUS_IDENTICAL,
    STATUS_LABELS_ZH,
    STATUS_MODIFIED,
    DiffItem,
    DiffResult,
    InlineSpan,
)


STATUS_COLORS = {
    STATUS_IDENTICAL: "#1b7f4e",
    STATUS_MODIFIED: "#9a6b00",
    STATUS_ADDED: "#035FA5",
    STATUS_DELETED: "#c62828",
}

STATUS_BG = {
    STATUS_IDENTICAL: "#e8f5e9",
    STATUS_MODIFIED: "#fff8e1",
    STATUS_ADDED: "#e3f2fd",
    STATUS_DELETED: "#ffebee",
}


def export_html_report(result: DiffResult, output: str | Path) -> Path:
    output_path = Path(output)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(_render_html(result), encoding="utf-8")
    return output_path


def export_excel_report(result: DiffResult, output: str | Path) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

    output_path = Path(output)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    summary = wb.active
    summary.title = "摘要"

    header_font = Font(bold=True, color="FFFFFF", name="Microsoft YaHei")
    header_fill = PatternFill("solid", fgColor="035FA5")
    title_font = Font(bold=True, size=16, name="Microsoft YaHei", color="035FA5")
    label_font = Font(bold=True, name="Microsoft YaHei")
    normal_font = Font(name="Microsoft YaHei")
    thin = Border(
        left=Side(style="thin", color="D0D7DE"),
        right=Side(style="thin", color="D0D7DE"),
        top=Side(style="thin", color="D0D7DE"),
        bottom=Side(style="thin", color="D0D7DE"),
    )

    summary["A1"] = f"{PRODUCT_NAME} 对比报告 · {COMPANY_NAME}"
    summary["A1"].font = title_font
    summary.merge_cells("A1:B1")

    rows = [
        ("生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("文档类型", KIND_LABELS_ZH.get(result.kind, result.kind)),
        ("原文件", result.file_a),
        ("对比文件", result.file_b),
        ("相似度", f"{result.summary.similarity:.1f}%"),
        ("相同", result.summary.identical),
        ("修改", result.summary.modified),
        ("新增", result.summary.added),
        ("删除", result.summary.deleted),
        ("合计条目", result.summary.total),
    ]
    for idx, (label, value) in enumerate(rows, start=3):
        summary.cell(idx, 1, label).font = label_font
        summary.cell(idx, 2, value).font = normal_font
    summary.column_dimensions["A"].width = 16
    summary.column_dimensions["B"].width = 80

    if result.warnings:
        start = 14
        summary.cell(start, 1, "警告").font = label_font
        for i, warning in enumerate(result.warnings, start=1):
            summary.cell(start + i, 1, warning).font = normal_font

    detail = wb.create_sheet("对比明细")
    headers = ["序号", "位置", "状态", "原文件内容", "对比文件内容"]
    if result.kind == "excel":
        headers = ["序号", "工作表", "单元格", "状态", "原文件值", "对比文件值"]
    for col, title in enumerate(headers, start=1):
        cell = detail.cell(1, col, title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    fills = {
        STATUS_IDENTICAL: PatternFill("solid", fgColor="E8F5E9"),
        STATUS_MODIFIED: PatternFill("solid", fgColor="FFF8E1"),
        STATUS_ADDED: PatternFill("solid", fgColor="E3F2FD"),
        STATUS_DELETED: PatternFill("solid", fgColor="FFEBEE"),
    }

    for row_idx, item in enumerate(result.items, start=2):
        if result.kind == "excel":
            values = [
                item.item_id,
                item.extra.get("sheet", ""),
                item.extra.get("cell", ""),
                item.status_zh,
                item.left_text,
                item.right_text,
            ]
        else:
            values = [
                item.item_id,
                item.location,
                item.status_zh,
                item.left_text,
                item.right_text,
            ]
        fill = fills.get(item.status)
        for col, value in enumerate(values, start=1):
            cell = detail.cell(row_idx, col, value)
            cell.font = normal_font
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = thin
            if fill is not None:
                cell.fill = fill

    widths = [8, 28, 12, 50, 50] if result.kind != "excel" else [8, 18, 12, 10, 36, 36]
    for i, width in enumerate(widths, start=1):
        detail.column_dimensions[get_column_letter(i)].width = width
    detail.auto_filter.ref = detail.dimensions
    detail.freeze_panes = "A2"
    detail.row_dimensions[1].height = 22

    identical_sheet = wb.create_sheet("仅相同")
    diff_sheet = wb.create_sheet("仅差异")
    _fill_subset(identical_sheet, [i for i in result.items if i.status == STATUS_IDENTICAL], result.kind, header_font, header_fill, normal_font, fills, thin)
    _fill_subset(diff_sheet, [i for i in result.items if i.status != STATUS_IDENTICAL], result.kind, header_font, header_fill, normal_font, fills, thin)

    wb.save(output_path)
    return output_path


def _fill_subset(ws, items, kind, header_font, header_fill, normal_font, fills, thin) -> None:
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter

    headers = ["序号", "位置", "状态", "原文件内容", "对比文件内容"]
    if kind == "excel":
        headers = ["序号", "工作表", "单元格", "状态", "原文件值", "对比文件值"]
    for col, title in enumerate(headers, start=1):
        cell = ws.cell(1, col, title)
        cell.font = header_font
        cell.fill = header_fill
    for row_idx, item in enumerate(items, start=2):
        if kind == "excel":
            values = [item.item_id, item.extra.get("sheet", ""), item.extra.get("cell", ""), item.status_zh, item.left_text, item.right_text]
        else:
            values = [item.item_id, item.location, item.status_zh, item.left_text, item.right_text]
        fill = fills.get(item.status)
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row_idx, col, value)
            cell.font = normal_font
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = thin
            if fill is not None:
                cell.fill = fill
    widths = [8, 28, 12, 50, 50] if kind != "excel" else [8, 18, 12, 10, 36, 36]
    for i, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"


def _logo_data_uri() -> str:
    path = logo_path()
    if path is None:
        return ""
    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:image/png;base64,{encoded}"


def _render_html(result: DiffResult) -> str:
    summary = result.summary
    rows = "\n".join(_html_item(item, result.kind) for item in result.items)
    warnings = ""
    if result.warnings:
        warnings = "<div class='warnings'><strong>提示：</strong><ul>" + "".join(
            f"<li>{html.escape(w)}</li>" for w in result.warnings
        ) + "</ul></div>"
    logo_uri = _logo_data_uri()
    logo_html = (
        f"<img class='logo' src='{logo_uri}' alt='{html.escape(COMPANY_NAME)}' />"
        if logo_uri
        else ""
    )
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <title>{PRODUCT_NAME} 对比报告 · {COMPANY_NAME}</title>
  <style>
    :root {{
      --bg: #f4f8fc;
      --card: #ffffff;
      --text: #1f2933;
      --muted: #5b6b7c;
      --line: #d5e4f2;
      --brand: #035FA5;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0; font-family: "Microsoft YaHei", "PingFang SC", sans-serif;
      background: var(--bg); color: var(--text);
    }}
    header {{
      background: #ffffff;
      color: #1f2933; padding: 24px 36px;
      border-bottom: 2px solid var(--brand);
      display: flex; align-items: center; gap: 20px;
    }}
    header .logo {{ height: 36px; width: auto; background: transparent; }}
    header h1 {{ margin: 0 0 6px; font-size: 26px; color: #035FA5; }}
    header p {{ margin: 0; color: #5b6b7c; }}
    header .company {{ color: #035FA5; font-weight: 700; margin-bottom: 4px; }}
    main {{ padding: 24px 36px 48px; }}
    .cards {{ display: grid; grid-template-columns: repeat(5, minmax(120px, 1fr)); gap: 12px; }}
    .card {{
      background: var(--card); border-radius: 12px; padding: 16px 18px;
      border: 1px solid var(--line);
    }}
    .card .label {{ color: var(--muted); font-size: 13px; }}
    .card .value {{ font-size: 28px; font-weight: 700; margin-top: 6px; }}
    .meta {{ margin: 18px 0; color: var(--muted); line-height: 1.7; }}
    .warnings {{ background: #fff8e1; border: 1px solid #ffe082; padding: 12px 16px; border-radius: 8px; color: #6d5300; }}
    table {{ width: 100%; border-collapse: collapse; background: #ffffff; border-radius: 12px; overflow: hidden; }}
    th, td {{ border-bottom: 1px solid var(--line); padding: 10px 12px; vertical-align: top; text-align: left; }}
    th {{ background: #eaf3fb; font-size: 13px; color: #035FA5; }}
    .status {{ font-weight: 700; white-space: nowrap; }}
    .identical {{ background: #e5f6ec; }}
    .modified {{ background: #fff4d6; }}
    .added {{ background: #e3f1fb; }}
    .deleted {{ background: #fde8e8; }}
    .tok-identical {{ }}
    .tok-deleted {{ background: #ffcdd2; color: #b71c1c; text-decoration: line-through; }}
    .tok-added {{ background: #c8e6c9; color: #1b5e20; }}
    .tok-modified {{ background: #ffe082; color: #8a5a00; }}
    .pane {{ white-space: pre-wrap; word-break: break-word; }}
    footer {{ color: var(--muted); padding: 0 36px 32px; font-size: 12px; }}
  </style>
</head>
<body>
  <header>
    {logo_html}
    <div>
      <h1>{PRODUCT_NAME} 对比报告</h1>
      <div class="company">{html.escape(COMPANY_NAME)} · {html.escape(COMPANY_NAME_EN)}</div>
      <p>清晰展示哪里一样、哪里不一样</p>
    </div>
  </header>
  <main>
    <div class="cards">
      <div class="card"><div class="label">相似度</div><div class="value" style="color:#035FA5">{summary.similarity:.1f}%</div></div>
      <div class="card"><div class="label">相同</div><div class="value" style="color:#1b7f4e">{summary.identical}</div></div>
      <div class="card"><div class="label">修改</div><div class="value" style="color:#9a6b00">{summary.modified}</div></div>
      <div class="card"><div class="label">新增</div><div class="value" style="color:#035FA5">{summary.added}</div></div>
      <div class="card"><div class="label">删除</div><div class="value" style="color:#c62828">{summary.deleted}</div></div>
    </div>
    <div class="meta">
      文档类型：{html.escape(KIND_LABELS_ZH.get(result.kind, result.kind))}<br/>
      原文件：{html.escape(result.file_a)}<br/>
      对比文件：{html.escape(result.file_b)}<br/>
      生成时间：{datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
    </div>
    {warnings}
    <table>
      <thead>
        <tr>
          <th style="width:64px">序号</th>
          <th style="width:180px">位置</th>
          <th style="width:72px">状态</th>
          <th>原文件</th>
          <th>对比文件</th>
        </tr>
      </thead>
      <tbody>
        {rows}
      </tbody>
    </table>
  </main>
  <footer>由 {PRODUCT_NAME} 生成 · {COMPANY_NAME} · 绿色表示相同或新增，红色表示删除，黄色表示修改</footer>
</body>
</html>
"""


def _html_item(item: DiffItem, kind: str) -> str:
    left = _spans_html(item.left_spans, item.left_text)
    right = _spans_html(item.right_spans, item.right_text)
    location = item.location
    if kind == "excel" and item.extra.get("cell"):
        location = f"{item.extra.get('sheet', '')}!{item.extra.get('cell', '')}"
    color = STATUS_COLORS.get(item.status, "#333")
    return (
        f"<tr class='{item.status}'>"
        f"<td>{item.item_id}</td>"
        f"<td>{html.escape(location)}</td>"
        f"<td class='status' style='color:{color}'>{html.escape(item.status_zh)}</td>"
        f"<td class='pane'>{left}</td>"
        f"<td class='pane'>{right}</td>"
        f"</tr>"
    )


def _spans_html(spans: list[InlineSpan], fallback: str) -> str:
    if not spans:
        return html.escape(fallback or "")
    parts = []
    for span in spans:
        cls = f"tok-{span.status}"
        parts.append(f"<span class='{cls}'>{html.escape(span.text)}</span>")
    return "".join(parts)
