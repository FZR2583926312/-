import base64
import json
import re
import subprocess
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

BASE_DIR = Path(__file__).resolve().parent
CASE_DIR = BASE_DIR / "\u5de5\u7a0b\u6848\u4f8b"
DOC_PATH = CASE_DIR / "\u6cb3\u5317\u7701\u961c\u5e73\u53bf\u77f3\u6f15\u6c9f\u6c34\u5e93\u67a2\u7ebd\u5de5\u7a0b\u5730\u8d28\u707e\u5bb3\u5371\u9669\u6027\u8bc4\u4f30\u62a5\u544a.backup.doc"
TEMP_DOCX = BASE_DIR / "case_backup_tables_source.docx"
OUT_JSON = CASE_DIR / "\u77f3\u6f15\u6c9f\u6848\u4f8b\u8868\u683c\u63d0\u53d6\u7ed3\u679c.json"
OUT_MD = CASE_DIR / "\u77f3\u6f15\u6c9f\u6848\u4f8b\u8868\u683c\u63d0\u53d6\u7ed3\u679c.md"


def convert_backup_doc_to_docx():
    script_path = BASE_DIR / "convert_backup_doc_to_docx.vbs"
    completed = subprocess.run(
        ["cscript", "//nologo", str(script_path)],
        cwd=str(BASE_DIR),
        capture_output=True,
        text=True,
    )
    if completed.returncode != 0:
        raise RuntimeError((completed.stderr or completed.stdout).strip())
    if not TEMP_DOCX.exists():
        raise RuntimeError("Temporary DOCX was not created.")
    return completed.stdout.strip()


def clean_text(text):
    return " ".join(str(text or "").split()).strip()


def get_grid_widths(table):
    widths = []
    grid = table._tbl.tblGrid
    if grid is None:
        return widths
    for item in grid.iterchildren():
        width = item.get(qn("w:w"))
        widths.append(width)
    return widths


def extract_from_docx():
    doc = Document(str(TEMP_DOCX))
    tables = []
    current_chapter = ""
    current_section = ""
    current_subsection = ""
    current_table_title = ""
    previous_paragraph = ""
    body = doc.element.body
    table_index = 0

    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            paragraph = next((p for p in doc.paragraphs if p._p is child), None)
            if paragraph is None:
                continue
            text = clean_text(paragraph.text)
            if not text:
                continue
            if re.match(r"^第.+章", text):
                current_chapter = text
            elif re.match(r"^[一二三四五六七八九十]+、", text):
                current_section = text
            elif re.match(r"^（[一二三四五六七八九十]+）", text):
                current_subsection = text
            elif re.match(r"^表\d+(?:[-－]\d+)?", text):
                current_table_title = text
            previous_paragraph = text
            continue

        if child.tag == qn("w:tbl"):
            table = next((t for t in doc.tables if t._tbl is child), None)
            if table is None:
                continue
            table_index += 1
            rows = [[clean_text(cell.text) for cell in row.cells] for row in table.rows]
            tables.append(
                {
                    "table_index": table_index,
                    "chapter": current_chapter,
                    "section": current_section,
                    "subsection": current_subsection,
                    "table_title": current_table_title,
                    "previous_paragraph": previous_paragraph,
                    "next_paragraph": "",
                    "row_count": len(table.rows),
                    "column_count": len(table.columns),
                    "header_fields": rows[0] if rows else [],
                    "style": {
                        "word_style": table.style.name if table.style is not None else "",
                        "alignment": str(table.alignment),
                        "autofit": str(getattr(table, "autofit", "")),
                        "grid_widths": get_grid_widths(table),
                    },
                    "rows": rows,
                }
            )
            current_table_title = ""

    for index, table in enumerate(tables):
        table["next_paragraph"] = tables[index + 1]["previous_paragraph"] if index + 1 < len(tables) else ""

    payload = {
        "source_document": str(DOC_PATH),
        "converted_docx": str(TEMP_DOCX),
        "table_count": len(tables),
        "tables": tables,
    }
    return payload


def write_outputs(payload):
    OUT_JSON.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    lines = [
        "# 石漕沟案例表格提取结果",
        "",
        f"- 源文件: `{payload['source_document']}`",
        f"- 中间文件: `{payload['converted_docx']}`",
        f"- 表格总数: `{payload['table_count']}`",
        "",
    ]
    for table in payload["tables"]:
        lines.extend(
            [
                f"## 表格 {table['table_index']}",
                "",
                f"- 表题: `{table['table_title']}`",
                f"- 章: `{table['chapter']}`",
                f"- 节: `{table['section']}`",
                f"- 小节: `{table['subsection']}`",
                f"- 上文: `{table['previous_paragraph']}`",
                f"- 下文: `{table['next_paragraph']}`",
                f"- 行列: `{table['row_count']} x {table['column_count']}`",
                f"- 表头字段: `{' | '.join(table['header_fields'])}`",
                f"- Word样式: `{table['style']['word_style']}`",
                f"- 对齐: `{table['style']['alignment']}`",
                f"- 网格宽度: `{', '.join(str(item) for item in table['style']['grid_widths'])}`",
                "",
                "```text",
            ]
        )
        for row in table["rows"]:
            lines.append(" | ".join(row))
        lines.extend(["```", ""])
    OUT_MD.write_text("\n".join(lines), encoding="utf-8")


if __name__ == "__main__":
    convert_backup_doc_to_docx()
    payload = extract_from_docx()
    write_outputs(payload)
    print(f"JSON: {OUT_JSON}")
    print(f"MD: {OUT_MD}")
    print(f"TABLES: {payload.get('table_count', 0)}")
