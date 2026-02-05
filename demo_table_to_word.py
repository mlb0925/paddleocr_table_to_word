#!/usr/bin/env python3
"""
示例：将复杂 HTML 表格转换为 Word（docx）。

用法示例：
  python demo_table_to_word.py --html table.html --out output.docx
  python demo_table_to_word.py --json table_result.json --out output.docx
  cat table.html | python demo_table_to_word.py --stdin --out output.docx
"""

import argparse
import json
from pathlib import Path
import sys

# 尝试导入依赖
try:
    from bs4 import BeautifulSoup
except Exception:
    BeautifulSoup = None

try:
    from docx import Document
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
except Exception:
    Document = None

# 样式配置（与 modules/table_ocr.py 保持一致）
FONT_NAME = "微软雅黑"
FONT_SIZE = 11
HEADER_BOLD = True


def extract_html_from_json(json_path: Path) -> str:
    with json_path.open("r", encoding="utf-8") as f:
        data = json.load(f)

    # table_result.json 格式
    if isinstance(data, dict) and "tables" in data:
        tables = data.get("tables") or []
        for t in tables:
            html = t.get("html")
            if html:
                return html

    # table_1.json 格式
    if isinstance(data, dict) and "pred_html" in data:
        return data.get("pred_html") or ""

    if isinstance(data, dict) and data.get("table_res_list"):
        return data["table_res_list"][0].get("pred_html") or ""

    return ""


def append_html_tables_to_word(doc, html: str) -> bool:
    soup = BeautifulSoup(html, "html.parser")
    table_elements = soup.find_all("table")
    if not table_elements:
        table_elements = [soup]

    added_any = False

    for table_idx, table in enumerate(table_elements):
        rows = table.find_all("tr")
        if not rows:
            continue

        grid = {}
        occupied = {}

        max_row = len(rows)
        max_col = 0

        for r_idx, tr in enumerate(rows, 1):
            c_idx = 1
            for cell in tr.find_all(["td", "th"]):
                while (r_idx, c_idx) in occupied:
                    c_idx += 1

                text = cell.get_text(strip=True)
                rowspan = int(cell.get("rowspan", 1))
                colspan = int(cell.get("colspan", 1))

                grid[(r_idx, c_idx)] = {
                    "text": text,
                    "rowspan": rowspan,
                    "colspan": colspan,
                }

                for dr in range(rowspan):
                    for dc in range(colspan):
                        occupied[(r_idx + dr, c_idx + dc)] = True

                c_idx += colspan

            max_col = max(max_col, c_idx - 1)

        if max_col == 0:
            continue

        word_table = doc.add_table(rows=max_row, cols=max_col)
        word_table.style = "Table Grid"

        merge_list = []
        for r in range(1, max_row + 1):
            for c in range(1, max_col + 1):
                if (r, c) not in grid:
                    continue
                info = grid[(r, c)]
                text = info["text"]
                rowspan = info["rowspan"]
                colspan = info["colspan"]

                word_cell = word_table.cell(r - 1, c - 1)
                word_cell.text = text

                for paragraph in word_cell.paragraphs:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in paragraph.runs:
                        run.font.name = FONT_NAME
                        run.font.size = Pt(FONT_SIZE)
                        run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)
                        if r == 1 and HEADER_BOLD:
                            run.font.bold = True

                if rowspan > 1 or colspan > 1:
                    merge_list.append((r, c, r + rowspan - 1, c + colspan - 1))

        for sr, sc, er, ec in merge_list:
            try:
                word_table.cell(sr - 1, sc - 1).merge(word_table.cell(er - 1, ec - 1))
            except Exception:
                pass

        added_any = True

        if table_idx < len(table_elements) - 1:
            doc.add_paragraph()

    return added_any


def html_to_word(html: str, output_path: Path) -> bool:
    doc = Document()
    doc.styles["Normal"].font.name = FONT_NAME
    doc.styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)

    if not append_html_tables_to_word(doc, html):
        return False

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    return True


def main():
    parser = argparse.ArgumentParser(description="HTML 表格转 Word 示例")
    parser.add_argument("--html", help="HTML 文件路径")
    parser.add_argument("--json", help="包含 pred_html 或 tables 的 JSON 文件路径")
    parser.add_argument("--stdin", action="store_true", help="从标准输入读取 HTML")
    parser.add_argument("--out", required=True, help="输出 docx 路径")
    args = parser.parse_args()

    if BeautifulSoup is None or Document is None:
        print("缺少依赖：beautifulsoup4 或 python-docx", file=sys.stderr)
        return 2

    html = ""
    if args.html:
        html = Path(args.html).read_text(encoding="utf-8")
    elif args.json:
        html = extract_html_from_json(Path(args.json))
    elif args.stdin:
        html = sys.stdin.read()

    if not html.strip():
        print("未提供或无法提取 HTML 内容。", file=sys.stderr)
        return 1

    out_path = Path(args.out)
    ok = html_to_word(html, out_path)
    if not ok:
        print("HTML 中未找到表格。", file=sys.stderr)
        return 1

    print(f"Word 已保存：{out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
