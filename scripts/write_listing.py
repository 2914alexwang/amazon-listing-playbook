#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""write-listing.py - render the final copy with keywords highlighted.

Three outputs from one `listing-fields.json`:
  1. the `Listing` sheet of the analysis workbook (red bold keywords, plus a
     clean column you can copy-paste into Seller Central);
  2. a standalone HTML file (paste into Word / Google Docs keeps the colour);
  3. a Markdown file (bold keywords, for review in chat or a repo).

Amazon's backend does NOT accept formatting: paste the clean column / the
<pre> block. The red version is for human review, image briefs and A+ layout.

Usage:
  python write-listing.py -Fields listing-fields.json `
      -Workbook "06-竞品分析.xlsx" -Html "07-文案标红.html" -Md "07-文案标红.md"
"""
import argparse
import html
import json
import sys

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

MAX = {"标题": 75, "亮点": 125, "五点": 500, "描述": 2000}
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=10)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
RED = InlineFont(rFont="Consolas", sz=10, b=True, color="FFFF0000")
PLAIN = InlineFont(rFont="Consolas", sz=10, color="FF000000")


def spans(text, terms):
    """Greedy non-overlapping matches: leftmost first, longest at that spot.

    Leftmost-first (not longest-first) keeps the head of the phrase: in
    "Generator Interlock Kit for Square D" the main keyword starts at 0 and
    wins over the later, longer "interlock kit for square d".
    """
    cand = []
    low = text.lower()
    for term in terms:
        t = term.lower().strip()
        if not t:
            continue
        start = 0
        while True:
            i = low.find(t, start)
            if i < 0:
                break
            end = i + len(t)
            ok = True
            if i > 0 and text[i - 1].isalnum() and t[0].isalnum():
                ok = False
            if ok and end < len(text) and text[end].isalnum() and t[-1].isalnum():
                ok = False
            if ok:
                cand.append((i, end, term))
            start = i + 1
    cand.sort(key=lambda c: (c[0], -(c[1] - c[0])))
    out, last = [], 0
    for i, end, term in cand:
        if i >= last:
            out.append((i, end, term))
            last = end
    return out


def runs(text, terms):
    """[(chunk, is_keyword)] covering the whole string."""
    out, pos = [], 0
    for s, e, _ in spans(text, terms):
        if s > pos:
            out.append((text[pos:s], False))
        out.append((text[s:e], True))
        pos = e
    if pos < len(text):
        out.append((text[pos:], False))
    return out


def hits(text, terms):
    got = {}
    for _, _, term in spans(text, terms):
        got[term] = got.get(term, 0) + 1
    return ", ".join(f"{k} x{v}" if v > 1 else k for k, v in
                     sorted(got.items(), key=lambda kv: -len(kv[0])))


def limit(name):
    if name.startswith("五点"):
        return MAX["五点"]
    if name.startswith("亮点"):
        return MAX["亮点"]
    return MAX.get(name)


def fields_of(data):
    """[(row name, text, budget)] in display order."""
    rows = [("标题", data.get("title") or "", limit("标题"))]
    for i, h in enumerate(data.get("highlights") or [], start=1):
        rows.append((f"亮点{i}", h, limit("亮点")))
    for i, b in enumerate(data.get("bullets") or [], start=1):
        rows.append((f"五点{i}", b, limit("五点")))
    if data.get("description"):
        rows.append(("描述", data["description"], limit("描述")))
    if data.get("searchTerms"):
        rows.append(("Search Terms", data["searchTerms"], None))
    return rows


def write_sheet(path, rows, terms):
    wb = load_workbook(path)
    if "Listing" not in wb.sheetnames:
        wb.create_sheet("Listing")
    ws = wb["Listing"]
    # A hand-built Listing sheet often has vertical merges (A4:A8, D4:D8) from
    # earlier layouts. Writes to a merged cell vanish silently, so drop them all.
    for ref in [str(m) for m in ws.merged_cells.ranges]:
        ws.unmerge_cells(ref)
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    header = ["字段", "标红版（审阅/作图）", "纯文本（直接粘贴）", "字符数",
              "预算", "关键词命中", "备注"]
    for c, v in enumerate(header, start=1):
        cell = ws.cell(row=1, column=c, value=v)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
        cell.border = BORDER
    ws.freeze_panes = "A2"

    for r, (name, text, budget) in enumerate(rows, start=2):
        rich = CellRichText()
        for chunk, is_kw in runs(text, terms):
            rich.append(TextBlock(RED if is_kw else PLAIN, chunk))
        ws.cell(row=r, column=1, value=name).font = Font(bold=True)
        c2 = ws.cell(row=r, column=2)
        c2.value = rich
        c3 = ws.cell(row=r, column=3, value=text)
        size = len(text.encode("utf-8")) if name == "Search Terms" else len(text)
        ws.cell(row=r, column=4, value=size)
        ws.cell(row=r, column=5,
                value=f"<={budget}" if budget else "<=250 bytes")
        ws.cell(row=r, column=6, value=hits(text, terms))
        ok = (size <= budget) if budget else (size <= 250)
        ws.cell(row=r, column=7,
                value="OK" if ok else f"OVER by {size - budget}")
        if not ok:
            ws.cell(row=r, column=7).font = Font(bold=True, color="FFFF0000")
        for c in range(1, 8):
            ws.cell(row=r, column=c).border = BORDER
            if c in (2, 3):
                ws.cell(row=r, column=c).alignment = Alignment(
                    wrap_text=True, vertical="top")

    for col, w in zip("ABCDEFG", (14, 78, 78, 10, 12, 34, 12)):
        ws.column_dimensions[col].width = w
    wb.save(path)
    return path


def coverage(rows, terms):
    """term -> how many times it is used across all front-end fields."""
    counts = {t: 0 for t in terms}
    for _, text, _ in rows:
        for _, _, term in spans(text, terms):
            counts[term] = counts.get(term, 0) + 1
    return counts


def html_doc(rows, terms, title):
    parts = [
        "<!DOCTYPE html><html lang=\"en\"><head><meta charset=\"utf-8\">",
        f"<title>{html.escape(title)}</title><style>",
        "body{font:14px/1.7 -apple-system,'Segoe UI',Arial,sans-serif;",
        "max-width:900px;margin:32px auto;padding:0 20px;color:#111}",
        "h1{font-size:20px}h2{font-size:15px;margin:26px 0 6px;color:#333}",
        ".meta{color:#666;font-size:12px;margin-bottom:18px}",
        ".box{border:1px solid #e3e3e3;border-radius:6px;padding:12px 14px;",
        "background:#fafafa;margin:6px 0 8px;white-space:pre-wrap}",
        ".kw{color:#e00000;font-weight:700}",
        "pre{background:#f4f4f4;border:1px solid #e3e3e3;border-radius:6px;",
        "padding:12px;white-space:pre-wrap;word-break:break-word;",
        "font:12.5px/1.6 Consolas,monospace;margin:6px 0 18px}",
        ".num{color:#888;font-size:12px;margin:4px 0}",
        "</style></head><body>",
        f"<h1>{html.escape(title)}</h1>",
        "<p class=\"meta\">红色为关键词埋词位置，供审阅与作图使用。后台不接受"
        "格式：粘贴时用每段下方的纯文本块。Search Terms 按字节计。</p>",
    ]
    for name, text, budget in rows:
        body = "".join(
            f'<span class="kw">{html.escape(chunk)}</span>' if is_kw
            else html.escape(chunk)
            for chunk, is_kw in runs(text, terms))
        size = len(text.encode("utf-8")) if name == "Search Terms" else len(text)
        cap = f"<={budget}" if budget else "<=250 bytes"
        parts.append(f"<h2>{html.escape(name)}</h2>")
        parts.append(f'<div class="box">{body}</div>')
        parts.append(f'<p class="num">{size} / {cap} · '
                     f'{html.escape(hits(text, terms) or "-")}</p>')
        parts.append(f"<pre>{html.escape(text)}</pre>")
    cov = coverage(rows, terms)
    parts.append("<h2>关键词覆盖</h2><table style=\"border-collapse:collapse\">"
                 "<tr><th style=\"text-align:left;padding:4px 12px 4px 0\">"
                 "关键词</th><th style=\"text-align:left;padding:4px 12px 4px 0\">"
                 "次数</th><th style=\"text-align:left\">判定</th></tr>")
    for term in terms:
        n = cov.get(term, 0)
        mark = "<span style=\"color:#e00000;font-weight:700\">未使用</span>" \
            if n == 0 else "OK"
        parts.append(f"<tr><td style=\"padding:4px 12px 4px 0\">"
                     f"{html.escape(term)}</td><td style=\"padding-right:12px\">"
                     f"{n}</td><td>{mark}</td></tr>")
    parts.append("</table>")
    parts.append("</body></html>")
    return "\n".join(parts)


def md_doc(rows, terms, title):
    out = [f"# {title}", "",
           "> 加粗处为埋词位置；后台不接受格式，粘贴用代码块里的纯文本。", ""]
    for name, text, budget in rows:
        body = "".join(f"**{chunk}**" if is_kw else chunk
                       for chunk, is_kw in runs(text, terms))
        size = len(text.encode("utf-8")) if name == "Search Terms" else len(text)
        cap = f"<={budget}" if budget else "<=250 bytes"
        out += [f"## {name}", "", body, "",
                f"`{size} / {cap}` · 命中：{hits(text, terms) or '无'}", "",
                "```text", text, "```", ""]
    cov = coverage(rows, terms)
    out += ["## 关键词覆盖", "", "| 关键词 | 次数 | 判定 |", "|---|---|---|"]
    for term in terms:
        n = cov.get(term, 0)
        out.append(f"| {term} | {n} | {'未使用' if n == 0 else 'OK'} |")
    out.append("")
    return "\n".join(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("-Fields", required=True)
    ap.add_argument("-Workbook", default="")
    ap.add_argument("-Html", default="")
    ap.add_argument("-Md", default="")
    ap.add_argument("-Keywords", default="",
                    help="comma separated override; default reads 'keywords'")
    ap.add_argument("-Title", default="")
    args = ap.parse_args()

    with open(args.Fields, encoding="utf-8-sig") as f:
        data = json.load(f)

    if args.Keywords:
        terms = [t.strip() for t in args.Keywords.split(",") if t.strip()]
    else:
        raw = data.get("keywords") or []
        terms = [k.get("term") if isinstance(k, dict) else k for k in raw]

    if not terms:
        print("WARN: no keywords in JSON or -Keywords; nothing will be red")

    rows = fields_of(data)
    title = args.Title or f"{data.get('sku', '')} Listing 定稿".strip()

    cov = coverage(rows, terms)
    missing = [t for t in terms if cov.get(t, 0) == 0]
    if missing:
        print("WARN unused keyword(s): " + ", ".join(missing))

    if args.Workbook:
        write_sheet(args.Workbook, rows, terms)
        print(f"OK workbook {args.Workbook} (Listing sheet, {len(rows)} rows)")
    if args.Html:
        with open(args.Html, "w", encoding="utf-8") as f:
            f.write(html_doc(rows, terms, title))
        print(f"OK html {args.Html}")
    if args.Md:
        with open(args.Md, "w", encoding="utf-8") as f:
            f.write(md_doc(rows, terms, title))
        print(f"OK md {args.Md}")
    if not (args.Workbook or args.Html or args.Md):
        print("nothing to do: pass -Workbook, -Html or -Md")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
