# -*- coding: utf-8 -*-
"""车型件批次专用质检：比对交付表里的「检索词车型/型号」与 1688 Top1 标题。

图搜按外观匹配，重卡配件常出现「外形一样但车型/左右侧/OEM 号不符」的假阳性，
通用置信度（中文词元重合）抓不到这类错误。本脚本只读交付表，不访问网站、
不改动交付表，单独产出一份核对清单。

用法：SEERFAR_CONFIG=... python check_vehicle_fit.py
"""
import os
import re

import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from config import BASE, OUT_DIR, SRC

STEM = os.path.splitext(os.path.basename(SRC))[0]
DST = os.path.join(OUT_DIR, STEM + "_车型核对清单.xlsx")

# 中文品牌检索词 -> 1688 标题里可能出现的写法（大小写不敏感）
BRAND_ALIAS = {
    "陕汽德龙": ["陕汽", "德龙", "shacman", "德龙新m3000"],
    "一汽解放": ["解放", "faw", "jiefang", "一汽"],
    "重汽豪沃": ["豪沃", "howo", "重汽", "斯太尔", "steyr"],
    "汕德卡": ["汕德卡", "sitrak"],
    "福田欧曼": ["欧曼", "auman", "福田", "foton"],
    "东风": ["东风", "dongfeng", "天龙"],
    "卡玛兹": ["卡玛兹", "kamaz"],
    "玛兹": ["玛兹", "maz", "乌拉尔", "ural"],
    "奔驰": ["奔驰", "benz", "mercedes"],
    "逍客": ["逍客", "qashqai", "日产", "nissan"],
    "坦克300": ["坦克300", "tank300", "tank 300"],
    "吉普": ["jeep", "吉普", "道奇", "dodge", "克莱斯勒"],
    "福特": ["福特", "ford", "全顺"],
    "欧萌达": ["欧萌达", "omoda"],
    "日产": ["日产", "nissan", "infiniti", "英菲尼迪"],
    "嘎斯": ["嘎斯", "gaz"],
}
MODEL_RE = re.compile(r"\b(?:[A-Za-z]{1,5}-?\d{1,6}[A-Za-z0-9-]*|\d{5,6}-[A-Za-z0-9-]{3,})\b")
MODEL_SKIP = {"24v", "12v", "7d", "9d", "led"}
OEM_RE = re.compile(r"\b\d{5,6}-[A-Za-z0-9-]{3,}\b")

HEADERS = ["核对等级", "主表行号", "OZON SKU", "检索词车型/型号", "1688 图搜 Top1 标题",
           "成本合计(¥)", "置信度", "核对结论", "建议动作"]
WIDTHS = [11, 10, 14, 30, 46, 13, 10, 40, 34]


def col_of(ws, name):
    for c in range(1, ws.max_column + 1):
        if str(ws.cell(1, c).value or "").strip() == name:
            return c
    raise RuntimeError("交付表缺少列「%s」" % name)


def models(text):
    return {m.lower() for m in MODEL_RE.findall(text or "")
            if m.lower() not in MODEL_SKIP and 3 <= len(m) <= 18}


def brands_in(text, alias_map):
    low = (text or "").lower()
    return {zh for zh, names in alias_map.items() if any(n in low for n in names)}


def main():
    from config import DST_FULL
    ws = load_workbook(DST_FULL, read_only=True, data_only=True)["Data"]
    C = {n: col_of(ws, n) for n in
         ("SKU", "中文检索关键词", "货源商品标题", "成本合计(¥)", "置信度")}
    items = []
    for r in range(2, ws.max_row + 1):
        sku = str(ws.cell(r, C["SKU"]).value or "").replace(".0", "").strip()
        kw = str(ws.cell(r, C["中文检索关键词"]).value or "")
        top = str(ws.cell(r, C["货源商品标题"]).value or "")
        if not sku or not top or top == "待补":
            continue
        cost = ws.cell(r, C["成本合计(¥)"]).value
        level = str(ws.cell(r, C["置信度"]).value or "")

        b_kw, b_top = brands_in(kw, BRAND_ALIAS), brands_in(top, BRAND_ALIAS)
        m_kw, m_top = models(kw), models(top)
        oem_kw, oem_top = set(OEM_RE.findall(kw)), set(OEM_RE.findall(top))

        flags, pri = [], ""
        if oem_kw & oem_top:
            flags.append("OEM号一致：" + "、".join(sorted(oem_kw & oem_top))[:40])
        if b_kw and b_top and not (b_kw & b_top):
            flags.append("品牌冲突：检索词 %s / 货源 %s" %
                         ("、".join(sorted(b_kw)), "、".join(sorted(b_top))))
            pri = "A-冲突"
        elif m_kw and m_top and not (m_kw & m_top):
            flags.append("型号冲突：检索词 %s / 货源 %s" %
                         ("、".join(sorted(m_kw))[:40], "、".join(sorted(m_top))[:40]))
            pri = pri or "A-冲突"
        elif b_kw and not b_top:
            flags.append("货源标题未标车型（%s）" % "、".join(sorted(b_kw)))
            pri = pri or "B-待核实"
        elif m_kw and not m_top:
            flags.append("货源标题未标型号（%s）" % "、".join(sorted(m_kw))[:40])
            pri = pri or "B-待核实"
        elif oem_kw and not (oem_kw & oem_top):
            flags.append("标题未复现 OEM 号，需按零件号核货")
            pri = pri or "B-待核实"

        if not flags:
            continue
        action = ("按主图 + OEM 零件号重新找货，勿直接采用当前报价" if pri == "A-冲突"
                  else "核对车型、左右侧与插头针数后再确认成本")
        items.append([pri, r, sku, kw, top[:120], cost, level,
                      "；".join(flags), action])

    items.sort(key=lambda x: (0 if x[0] == "A-冲突" else 1, x[1]))

    wb = openpyxl.Workbook()
    out = wb.active
    out.title = "车型一致性核对"
    out["A1"] = ("车型一致性核对 · 图搜按外观匹配，车型/OEM 号不符不会被通用置信度识别；"
                 "本清单为提示，不是判定，须以主图与零件号终审")
    out["A1"].font = Font(bold=True, size=11, color="C00000")
    out.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(HEADERS))
    out.row_dimensions[1].height = 24
    fill = PatternFill("solid", fgColor="4472C4")
    for j, h in enumerate(HEADERS, 1):
        c = out.cell(row=2, column=j, value=h)
        c.font = Font(bold=True, color="FFFFFF", size=10)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        out.column_dimensions[get_column_letter(j)].width = WIDTHS[j - 1]
    for i, row in enumerate(items, 3):
        for j, v in enumerate(row, 1):
            out.cell(row=i, column=j, value=v).alignment = Alignment(wrap_text=True, vertical="center")
        if row[0] == "A-冲突":
            out.cell(i, 1).fill = PatternFill("solid", fgColor="FFC7CE")
            out.cell(i, 1).font = Font(bold=True, color="C00000")
        else:
            out.cell(i, 1).fill = PatternFill("solid", fgColor="FFF2CC")
        out.row_dimensions[i].height = 42
    out.freeze_panes = "A3"
    out.auto_filter.ref = "A2:%s%d" % (get_column_letter(len(HEADERS)), len(items) + 2)
    wb.save(DST)
    n_a = sum(1 for x in items if x[0] == "A-冲突")
    print("SAVED", DST, "rows", len(items), "A-冲突", n_a, "B-待核实", len(items) - n_a)
    for x in items[:12]:
        print("  %-8s %-12s %s | %s" % (x[0], x[2], x[7][:44], x[4][:36]))


if __name__ == "__main__":
    main()
