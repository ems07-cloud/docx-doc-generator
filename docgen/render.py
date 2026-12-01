"""Показ готового .docx и отчёта в виде HTML (для просмотра в браузере и снимков экрана).
Страница строится из реального содержимого файла: абзацы, жирный шрифт, выравнивание, таблицы."""
from html import escape

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.table import Table
from docx.text.paragraph import Paragraph

CSS = """body{background:#8a8f98;margin:0;padding:26px 0;font-family:'Times New Roman',serif}
.sheet{background:#fff;width:880px;margin:0 auto;padding:56px 64px;box-shadow:0 4px 18px #0006;
font-size:17px;line-height:1.38;color:#111;box-sizing:border-box}
.sheet p{margin:0 0 11px}.sheet table{border-collapse:collapse;width:100%;margin:10px 0 14px}
.sheet td{border:1px solid #333;padding:4px 8px;font-size:16px}.tab{display:inline-block;width:3em}"""


def _para_html(p: Paragraph) -> str:
    body = ""
    for r in p.runs:
        t = escape(r.text).replace("\t", "<span class=tab></span>")
        body += f"<b>{t}</b>" if r.bold else t
    style = {WD_ALIGN_PARAGRAPH.CENTER: "text-align:center", WD_ALIGN_PARAGRAPH.RIGHT: "text-align:right"}.get(p.alignment, "")
    size = next((r.font.size.pt for r in p.runs if r.font.size), None)
    if size:
        style += f";font-size:{size * 17 / 12:.0f}px"
    return f'<p style="{style}">{body or "&nbsp;"}</p>'


def _table_html(t: Table) -> str:
    rows = ""
    for row in t.rows:
        rows += "<tr>" + "".join(f"<td>{''.join(_para_html(p) for p in c.paragraphs)}</td>" for c in row.cells) + "</tr>"
    return f"<table>{rows}</table>"


def docx_to_html(path) -> str:
    doc = Document(path)
    parts = []
    for child in doc.element.body.iterchildren():
        if child.tag.endswith("}p"):
            parts.append(_para_html(Paragraph(child, doc)))
        elif child.tag.endswith("}tbl"):
            parts.append(_table_html(Table(child, doc)))
    return f"<!doctype html><meta charset=utf-8><style>{CSS}</style><div class=sheet>{''.join(parts)}</div>"
