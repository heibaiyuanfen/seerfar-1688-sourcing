# -*- coding: utf-8 -*-
"""从刚生成的全表交付里截出「表头 + 前 N 条」作为待审样本。

与 build_sample.py（早期清洁刷批次专用、写死关键词）不同，这里完全复用
batch_run.py 的真实抓取结果，任何批次都能用；不重新访问网站、不编造数据。

用法：SEERFAR_CONFIG=... python make_sample.py [条数，默认5]
"""
import os
import sys

from openpyxl import load_workbook

from config import DST_FULL, DST_SAMPLE_SKELETON

N = int(sys.argv[1]) if len(sys.argv) > 1 else 5
KEEP = N + 1  # 表头 + N 条数据

if not os.path.exists(DST_FULL):
    raise SystemExit("找不到全表交付：%s，请先跑 batch_run.py" % DST_FULL)

wb = load_workbook(DST_FULL)
ws = wb["Data"]
if ws.max_row > KEEP:
    ws.delete_rows(KEEP + 1, ws.max_row - KEEP)

# delete_rows 不会同步图片锚点，手动丢弃落在被删行上的图片
kept = []
for im in ws._images:
    try:
        row0 = im.anchor._from.row
    except Exception:
        row0 = 0
    if row0 + 1 <= KEEP:
        kept.append(im)
ws._images = kept

ws.freeze_panes = "A2"
ws.auto_filter.ref = "A1:%s%d" % (ws.cell(1, ws.max_column).column_letter, ws.max_row)
wb.save(DST_SAMPLE_SKELETON)
print("SAVED", DST_SAMPLE_SKELETON, "rows", ws.max_row,
      "cols", ws.max_column, "images", len(ws._images),
      "size", os.path.getsize(DST_SAMPLE_SKELETON))
