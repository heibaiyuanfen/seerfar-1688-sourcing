# -*- coding: utf-8 -*-
"""只读诊断：打开 1688 图搜结果页，dump 实际 DOM/文本，判断是改版、风控还是 imageId 失效。

不抓数据、不写 results，只保存一份 HTML 快照与截图供分析。
用法：SEERFAR_CONFIG=D:/脚本/config.shop4927156.json python probe_air_page.py
"""
import os
import re

from playwright.sync_api import sync_playwright

from config import STATE, CHROME, IMGDIR

AIR_URL = ("https://air.1688.com/kapp/1688-search/pc-image-search/"
           "?tab=imageSearch&imageId=1796808885482170577"
           "&imageIdList=1796808885482170577")
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

SNAP = os.path.join(os.path.dirname(IMGDIR), "probe_air_current.html")
SHOT = os.path.join(os.path.dirname(IMGDIR), "probe_air_current.png")

with sync_playwright() as p:
    b = p.chromium.launch(executable_path=CHROME, headless=True,
                          args=["--no-sandbox", "--disable-blink-features=AutomationControlled"])
    ctx = b.new_context(storage_state=STATE, user_agent=UA, locale="zh-CN",
                        viewport={"width": 1440, "height": 900})
    page = ctx.new_page()
    try:
        page.goto(AIR_URL, wait_until="domcontentloaded", timeout=60000)
    except Exception as e:
        print("GOTO WARN", type(e).__name__, str(e)[:120], flush=True)
    page.wait_for_timeout(9000)
    print("FINAL URL:", page.url[:200], flush=True)

    body = ""
    try:
        body = page.inner_text("body")
    except Exception as e:
        print("BODY ERR", str(e)[:120], flush=True)
    print("BODY LEN:", len(body), flush=True)
    print("BODY HEAD:", body[:900].replace("\n", " | "), flush=True)

    low = body
    flags = {
        "滑块/验证": bool(re.search(r"滑块|拖动|安全验证|验证码|请 completing|punish|访问受限|异常", low)),
        "需要登录": ("登录" in low[:120] and "退出" not in low[:200]),
        "无结果/空": bool(re.search(r"没有找到|暂无|无相关|搜不到|图片失效|图片不存在|已过期|重新上传", low)),
    }
    print("FLAGS:", flags, flush=True)

    # 统计可能承载商品卡的 class 名（含哈希尾巴），帮助判断改版
    cls = page.eval_on_selector_all(
        "div[class]", "els => Array.from(new Set(els.map(e=>e.className).filter(c=>typeof c==='string'))).slice(0,400)")
    cand = [c for c in cls if re.search(r"offer|Offer|card|Card|search|Search|Wrapper|item|Item|title|price",
                                        c or "")]
    print("MATCHING CLASSES (%d, show 40):" % len(cand), flush=True)
    for c in cand[:40]:
        print("   ", (c or "")[:140], flush=True)

    old = page.eval_on_selector_all("div.searchOfferWrapper--St2OXxYo", "els => els.length")
    print("OLD SELECTOR count:", old, flush=True)

    try:
        html = page.content()
        open(SNAP, "w", encoding="utf-8").write(html)
        print("SNAP:", SNAP, "len", len(html), flush=True)
        page.screenshot(path=SHOT, full_page=False)
        print("SHOT:", SHOT, flush=True)
    except Exception as e:
        print("SAVE ERR", str(e)[:120], flush=True)
    b.close()
