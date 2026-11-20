# -*- coding: utf-8 -*-
"""只读探测：在空结果的图搜页上传一张真实图片，确认能否正常返回商品卡。

用于验证「初始 imageId 过期」的修复思路，不写 results、不生成交付表。
用法：SEERFAR_CONFIG=D:/脚本/config.shop4927156.json python probe_air_upload.py
"""
import glob
import os

from playwright.sync_api import sync_playwright

from config import STATE, CHROME, IMGDIR

AIR_URL = ("https://air.1688.com/kapp/1688-search/pc-image-search/"
           "?tab=imageSearch&imageId=1796808885482170577"
           "&imageIdList=1796808885482170577")
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

imgs = sorted(glob.glob(os.path.join(IMGDIR, "full_*.png")))
if not imgs:
    raise SystemExit("无可用图片：" + IMGDIR)
IMG = imgs[0]
print("TEST IMG:", IMG, flush=True)

with sync_playwright() as p:
    b = p.chromium.launch(executable_path=CHROME, headless=True,
                          args=["--no-sandbox", "--disable-blink-features=AutomationControlled"])
    ctx = b.new_context(storage_state=STATE, user_agent=UA, locale="zh-CN",
                        viewport={"width": 1440, "height": 900})
    air_cookies = [c for c in ctx.cookies() if "1688" in c.get("domain", "")]
    print("1688 cookies in state:", len(air_cookies), flush=True)
    page = ctx.new_page()
    page.goto(AIR_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(3000)

    # 关键修复点：初始页等「上传控件」而不是「商品卡」
    try:
        page.wait_for_selector("input[type=file].image-file-reader-wrapper",
                               state="attached", timeout=20000)
        print("UPLOAD INPUT: FOUND", flush=True)
    except Exception as e:
        print("UPLOAD INPUT: MISSING", type(e).__name__, flush=True)

    old = page.url
    try:
        page.set_input_files("input[type=file].image-file-reader-wrapper", IMG, timeout=20000)
        print("set_input_files OK", flush=True)
        page.wait_for_timeout(2000)
        page.get_by_text("搜索图片", exact=True).first.click(timeout=15000)
        print("clicked 搜索图片", flush=True)
        try:
            page.wait_for_function("(u) => window.location.href !== u", arg=old, timeout=25000)
            print("URL CHANGED ->", page.url[:160], flush=True)
        except Exception:
            print("URL not changed", flush=True)
        page.wait_for_timeout(3500)
        n = page.eval_on_selector_all("div.searchOfferWrapper--St2OXxYo", "els => els.length")
        print("CARDS after upload:", n, flush=True)
        if n == 0:
            body = page.inner_text("body")
            print("BODY HEAD:", body[:500].replace("\n", " | "), flush=True)
            low = body
            import re
            print("HAS 滑块:", bool(re.search(r"滑块|安全验证|验证码|punish", low)), flush=True)
            print("HAS 空空如也:", "空空如也" in low, flush=True)
    except Exception as e:
        print("UPLOAD FLOW ERR", type(e).__name__, str(e)[:180], flush=True)
    b.close()
