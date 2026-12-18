# -*- coding: utf-8 -*-
"""关键词搜索质量核查：打印最终 URL、标题相关性、是否出现验证/降级提示。"""
import sys
from urllib.parse import quote

from playwright.sync_api import sync_playwright

STATE = r"C:\Users\wufeifan\WorkBuddy\2026-11-12-14-47-42\1688_storage_state.json"
CHROME = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
UA = ("Mozilla/5.0 (Windows NT, 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

with sync_playwright() as p:
    browser = p.chromium.launch(
        executable_path=CHROME, headless=True,
        args=["--no-sandbox", "--disable-blink-features=AutomationControlled"])
    ctx = browser.new_context(storage_state=STATE, user_agent=UA, locale="zh-CN",
                              viewport={"width": 1440, "height": 900})
    page = ctx.new_page()
    for kw in sys.argv[1:]:
        try:
            page.goto("https://s.1688.com/selloffer/offer_search.htm?keywords=" + quote(kw),
                      wait_until="domcontentloaded", timeout=45000)
            for wait in (4000, 6000, 8000):
                page.wait_for_timeout(wait)
                titles = page.eval_on_selector_all(
                    "a[href*='detail.1688.com/offer']",
                    "els => [...new Set(els.map(a => (a.innerText||'').trim().replace(/\\s+/g,' ').slice(0,32)))].slice(0,6)")
                n = page.eval_on_selector_all(
                    "a[href*='detail.1688.com/offer']",
                    "els => new Set(els.map(a => a.href.split('?')[0])).size")
                rel = sum(1 for t in titles if kw[:2] in t)
                print("KW=%s +%ds cards=%s rel=%s url=%s" % (kw, wait // 1000, n, rel, page.url[:75]))
                print("   ", titles)
                if rel >= 3:
                    break
        except Exception as e:
            print("KW=%s ERR %s %s" % (kw, type(e).__name__, str(e)[:150]))
    browser.close()
