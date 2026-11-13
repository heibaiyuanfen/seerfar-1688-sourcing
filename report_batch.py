# -*- coding: utf-8 -*-
"""交付表结果速览：只读统计，不访问网站、不改文件。

用法：SEERFAR_CONFIG=... python report_batch.py
"""
from collections import Counter

from openpyxl import load_workbook

from config import DST_FULL

COLS = ("SKU", "标题", "中文检索关键词", "货源商品标题", "拿货价(¥)",
        "国内运费(¥)", "成本合计(¥)", "匹配依据", "置信度", "备注")


def col_of(ws, name):
    for c in range(1, ws.max_column + 1):
        if str(ws.cell(1, c).value or "").strip() == name:
            return c
    raise RuntimeError("交付表缺少列「%s」" % name)


def main():
    ws = load_workbook(DST_FULL, read_only=True, data_only=True)["Data"]
    C = {n: col_of(ws, n) for n in COLS}
    rows = []
    for r in range(2, ws.max_row + 1):
        sku = str(ws.cell(r, C["SKU"]).value or "").replace(".0", "").strip()
        if not sku:
            continue
        rows.append({n: ws.cell(r, C[n]).value for n in COLS})

    costs = [x["成本合计(¥)"] for x in rows if isinstance(x["成本合计(¥)"], (int, float))]
    waiting = [x for x in rows if x["成本合计(¥)"] == "待补"]
    freight_wait = [x for x in rows if x["国内运费(¥)"] == "待补"]
    matched = [x for x in rows if x["置信度"] != "未匹配"]
    off = [x for x in rows if "疑似跨品类" in str(x["匹配依据"] or "")]
    rerank = [x for x in rows if "已按同类词元改选" in str(x["备注"] or "")]
    promo = [x for x in rows if "新人价" in str(x["备注"] or "")]

    print("=" * 58)
    print("批次速览 ·", DST_FULL)
    print("=" * 58)
    print("商品行：%d   有货源候选：%d   未匹配：%d" %
          (len(rows), len(matched), len(rows) - len(matched)))
    print("置信度：", dict(Counter(str(x["置信度"]) for x in rows)))
    print("成本数值：%d 条   待补：%d 条（其中运费未标：%d 条）" %
          (len(costs), len(waiting), len(freight_wait)))
    if costs:
        print("成本区间：¥%.2f ~ ¥%.2f   均价 ¥%.2f" %
              (min(costs), max(costs), sum(costs) / len(costs)))
    print("疑似跨品类：%d   候选改选：%d   页面引流价提示：%d" %
          (len(off), len(rerank), len(promo)))
    print("-" * 58)
    print("成本最高的 8 条（须核对规格/套装数量）：")
    for x in sorted([x for x in rows if isinstance(x["成本合计(¥)"], (int, float))],
                    key=lambda y: -y["成本合计(¥)"])[:8]:
        print("  ¥%-8s %-12s %s" % (x["成本合计(¥)"], x["SKU"],
                                    str(x["货源商品标题"])[:44]))
    print("-" * 58)
    print("疑似跨品类 / 需重点复核（最多 12 条）：")
    for x in off[:12]:
        print("  %-12s [%s] %s" % (x["SKU"], x["置信度"],
                                   str(x["货源商品标题"])[:44]))


if __name__ == "__main__":
    main()
