#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""build-workbook.py - create the 13-sheet competitor analysis workbook.

Usage:
    python build-workbook.py -Out "06-竞品分析.xlsx" -Sku "SD200A"
    python build-workbook.py -Out out.xlsx -Sku SD200A -Asins B0AAA,B0BBB,B0CCC

The five REQUIRED sheets keep their exact names (Analysis / Listing /
Keyword反查汇总 / Keyword列表 / 筛选相关性). Do not rename them: the rest of
the playbook and the review checklist refer to them by name.
"""
import argparse
import sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=10)
REQUIRED_FILL = PatternFill("solid", fgColor="C00000")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

ANALYSIS_COLS = ["#", "ASIN", "品牌", "售价", "月销量", "BSR", "评分", "评论数",
                 "上架时间", "主图链接", "标题", "亮点", "五点1", "五点2", "五点3",
                 "五点4", "五点5", "描述", "A+要点"]
LISTING_COLS = ["字段", "标红版（审阅/作图）", "纯文本（直接粘贴）", "字符数",
                "预算", "关键词命中", "备注"]
KEYWORD_LIST_COLS = ["keyword", "词根", "翻译", "月搜索量", "购买率",
                     "产品前十数量", "AMZ前台匹配度", "相关度", "来源"]
FILTER_COLS = ["keyword", "频次", "翻译", "相关性", "相关性百分比",
               "关键词表现分", "ABA周排名", "月搜索量", "产品前十数量", "决策"]
ROOT_COLS = ["词根", "出现次数", "占比", "覆盖竞品数", "备注"]
REVIEW_COLS = ["ASIN", "星级", "日期", "原文", "痛点类别", "主/次痛点",
               "买家真正缺的东西", "我方动作"]
ABA_COLS = ["搜索词", "月SFR", "周SFR-1", "周SFR-2", "周环比%", "Top1品牌",
            "Top1 ASIN", "Top1点击份额", "Top1转化份额", "CR3(商品)",
            "缺口(pt)", "判级", "用途"]
EVIDENCE_COLS = ["卖点", "证据", "证据级别", "来源", "可拍性", "落位", "状态"]
IP_COLS = ["类型", "检索词", "数据库", "日期", "命中", "结论", "处置", "复核人"]
IMAGE_COLS = ["#", "要说明什么", "机位", "必须出现", "回应哪个疑虑",
              "优先级", "状态"]
PLACE_COLS = ["位置", "字符预算", "主词", "次词A", "次词B", "长尾",
              "实际用词", "校验"]
REVIEW_POST_COLS = ["指标", "基线", "第7天", "第14天", "结论", "动作"]

SHEETS = [
    ("Analysis", ANALYSIS_COLS, True),
    ("Listing", LISTING_COLS, True),
    ("Keyword反查汇总", None, True),          # dynamic ASIN columns
    ("Keyword列表", KEYWORD_LIST_COLS, True),
    ("筛选相关性", FILTER_COLS, True),
    ("词根词频统计", ROOT_COLS, False),
    ("评论痛点", REVIEW_COLS, False),
    ("ABA汇总", ABA_COLS, False),
    ("卖点证据矩阵", EVIDENCE_COLS, False),
    ("侵权检索", IP_COLS, False),
    ("图片brief", IMAGE_COLS, False),
    ("关键词落位", PLACE_COLS, False),
    ("发布后复盘", REVIEW_POST_COLS, False),
]


def style_sheet(ws, ncols, required):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = REQUIRED_FILL if required else HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(c)].width = 18
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ncols)}1"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("-Out", required=True, help="output .xlsx path")
    ap.add_argument("-Sku", default="SKU", help="product / SKU name")
    ap.add_argument("-Asins", default="",
                    help="comma-separated ASINs for 反查汇总 header columns")
    args = ap.parse_args()

    asins = [a.strip() for a in args.Asins.split(",") if a.strip()]

    wb = Workbook()
    wb.remove(wb.active)

    for name, cols, required in SHEETS:
        ws = wb.create_sheet(name)
        if name == "Keyword反查汇总":
            if not asins:
                asins = [f"ASIN{i}" for i in range(1, 10)]
            cols = ["keyword"] + asins
        for i, col in enumerate(cols, start=1):
            ws.cell(row=1, column=i, value=col)
        style_sheet(ws, len(cols), required)

        if name == "Listing":
            for r, field in enumerate(
                    ["标题", "亮点", "五点1", "五点2", "五点3", "五点4", "五点5",
                     "描述", "Search Terms"], start=2):
                ws.cell(row=r, column=1, value=field)
            ws.column_dimensions["A"].width = 16
            ws.column_dimensions["B"].width = 78
            ws.column_dimensions["C"].width = 78
            ws.column_dimensions["D"].width = 10
            ws.column_dimensions["E"].width = 12
            ws.column_dimensions["F"].width = 34
            ws.column_dimensions["G"].width = 12
        if name == "关键词落位":
            for r, pos in enumerate(
                    ["标题", "亮点1", "亮点2", "五点1", "五点2", "五点3",
                     "五点4", "五点5", "描述", "Search Terms"], start=2):
                ws.cell(row=r, column=1, value=pos)
            ws.column_dimensions["A"].width = 16
        if name == "侵权检索":
            for r, (t, q) in enumerate(
                    [("商标", "自有型号"), ("商标", "他人品牌"),
                     ("外观", "产品外形"), ("实用新型", "核心结构"),
                     ("认证", "UL/ETL")], start=2):
                ws.cell(row=r, column=1, value=t)
                ws.cell(row=r, column=2, value=q)
        if name == "ABA汇总":
            ws.column_dimensions["A"].width = 40
            ws.column_dimensions["F"].width = 22

    wb.properties.title = f"{args.Sku} competitor analysis workbook"
    wb.properties.subject = ("14-day listing workflow. Required sheets are red. "
                             "Fill Analysis first, then keywords, then ABA.")
    wb.save(args.Out)
    print(f"OK {args.Out} sheets={len(wb.sheetnames)}")
    for i, n in enumerate(wb.sheetnames, start=1):
        print(f"  {i:02d} {n}")


if __name__ == "__main__":
    sys.exit(main())
