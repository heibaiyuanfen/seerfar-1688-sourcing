# -*- coding: utf-8 -*-
"""把 OZON 主图与 1688 图搜 Top1 主图并排拼成目视核对长图（分页）。

不访问网站、不改动交付表，只读取 batch_run.py 已下载的图片缓存和交付表文字。
用法：SEERFAR_CONFIG=... python make_visual.py [每页行数，默认20]
输出：data/visual_<源表名>_p1.png ...
"""
import os
import sys

from PIL import Image, ImageDraw, ImageFont
from openpyxl import load_workbook

from config import BASE, DST_FULL, IMGDIR, SRC

PER_PAGE = int(sys.argv[1]) if len(sys.argv) > 1 else 20
STEM = os.path.splitext(os.path.basename(SRC))[0]
OUTDIR = os.path.join(BASE, "data")
os.makedirs(OUTDIR, exist_ok=True)

_FONT_DIR = os.path.join(os.environ.get("WINDIR", os.path.join("C:" + os.sep, "Windows")), "Fonts")
_FONT_FILE = next((os.path.join(_FONT_DIR, f) for f in ("msyh.ttc", "simhei.ttf", "simsun.ttc")
                   if os.path.exists(os.path.join(_FONT_DIR, f))), None)


def font(size):
    if _FONT_FILE:
        try:
            return ImageFont.truetype(_FONT_FILE, size)
        except Exception:
            pass
    return ImageFont.load_default()


F_BIG, F_MID, F_SMALL = font(15), font(13), font(12)


def col_of(ws, name):
    for c in range(1, ws.max_column + 1):
        if str(ws.cell(1, c).value or "").strip() == name:
            return c
    raise RuntimeError("交付表缺少列「%s」" % name)


def clip(s, n):
    s = " ".join(str(s or "").split())
    return s[:n] + ("…" if len(s) > n else "")


def fit(im, box=128):
    im = im.convert("RGB")
    w, h = im.size
    k = min(box / max(w, 1), box / max(h, 1))
    return im.resize((max(1, int(w * k)), max(1, int(h * k))))


def load_pair(sku):
    a = os.path.join(IMGDIR, "t_%s.png" % sku)
    b = os.path.join(IMGDIR, "s_%s.png" % sku)
    if not os.path.exists(a):
        a = os.path.join(IMGDIR, "full_%s.png" % sku)
    return (a if os.path.exists(a) else None, b if os.path.exists(b) else None)


def main():
    if not os.path.exists(DST_FULL):
        raise SystemExit("找不到交付表：%s" % DST_FULL)
    ws = load_workbook(DST_FULL, read_only=True, data_only=True)["Data"]
    C = {n: col_of(ws, n) for n in
         ("SKU", "标题", "中文检索关键词", "货源商品标题", "成本合计(¥)", "置信度")}
    rows = []
    for r in range(2, ws.max_row + 1):
        sku = str(ws.cell(r, C["SKU"]).value or "").replace(".0", "").strip()
        if not sku:
            continue
        rows.append((r, sku,
                     str(ws.cell(r, C["标题"]).value or ""),
                     str(ws.cell(r, C["中文检索关键词"]).value or ""),
                     str(ws.cell(r, C["货源商品标题"]).value or ""),
                     str(ws.cell(r, C["成本合计(¥)"]).value or ""),
                     str(ws.cell(r, C["置信度"]).value or "")))

    W, ROW_H = 1000, 152
    made = []
    for page in range((len(rows) + PER_PAGE - 1) // PER_PAGE):
        chunk = rows[page * PER_PAGE:(page + 1) * PER_PAGE]
        # Pillow 13 起颜色字面量必须带 # 前缀，或直接用 RGB 元组
        canvas = Image.new("RGB", (W, ROW_H * len(chunk) + 34), (255, 255, 255))
        d = ImageDraw.Draw(canvas)
        d.rectangle([0, 0, W, 32], fill=(47, 85, 151))
        d.text((10, 7), "%s  ·  目视核对  OZON 主图 | 1688 图搜 Top1  ·  第 %d/%d 页" %
               (STEM[:40], page + 1, (len(rows) + PER_PAGE - 1) // PER_PAGE),
               fill=(255, 255, 255), font=F_BIG)
        for i, (r, sku, ru, kw, cn, cost, level) in enumerate(chunk):
            y = 32 + i * ROW_H
            d.line([(0, y), (W, y)], fill=(217, 217, 217))
            a, b = load_pair(sku)
            for idx, path in enumerate((a, b)):
                x = 8 + idx * 146
                if path:
                    try:
                        im = fit(Image.open(path))
                        canvas.paste(im, (x + (128 - im.width) // 2, y + 10 + (128 - im.height) // 2))
                    except Exception:
                        d.text((x + 10, y + 50), "图片损坏", fill=(153, 153, 153), font=F_SMALL)
                else:
                    d.text((x + 10, y + 50), "无图", fill=(153, 153, 153), font=F_SMALL)
            d.text((8, y + 132), "OZON", fill=(102, 102, 102), font=F_SMALL)
            d.text((154, y + 132), "1688", fill=(102, 102, 102), font=F_SMALL)
            tx = 300
            d.text((tx, y + 8), "行%-3d SKU %s   置信度 %s   成本 ¥%s" % (r, sku, level, cost),
                   fill=(31, 31, 31), font=F_BIG)
            d.text((tx, y + 34), "检索词：" + clip(kw, 46), fill=(47, 85, 151), font=F_MID)
            d.text((tx, y + 58), "1688：" + clip(cn, 50), fill=(31, 31, 31), font=F_MID)
            d.text((tx, y + 84), "OZON：" + clip(ru, 56), fill=(102, 102, 102), font=F_SMALL)
            if level in ("低", "中", "未匹配"):
                d.rectangle([(W - 96, y + 8), (W - 8, y + 32)], fill=(255, 242, 204))
                d.text((W - 88, y + 12), "需复核", fill=(192, 0, 0), font=F_MID)
        out = os.path.join(OUTDIR, "visual_%s_p%d.png" % (STEM, page + 1))
        canvas.save(out)
        made.append(out)
        print("SAVED", out, canvas.size)
    print("pages", len(made), "rows", len(rows))


if __name__ == "__main__":
    main()
