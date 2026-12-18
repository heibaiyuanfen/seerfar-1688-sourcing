# -*- coding: utf-8 -*-
"""开跑前的 1688 可访问性探针：复用登录态，检查首页、搜索页卡片数、登录状态、滑块验证。只读，不写任何业务数据。"""
import sys
from urllib.parse import quote

from playwright.sync_api import sync_playwright

STATE = r"C:\Users\wufeifan\WorkBuddy\2026-11-12-14-47-42\1688_storage_state.json"
CHROME = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
UA = ("Mozilla/5.0 (Windows NT, 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")
KW = sys.argv[1] if len(sys.argv) > 1 else "跑步腰包"

LOGIN_HINTS = ["请登录", "亲，请登录", "member/signin", "login.taobao.com", "请先登录"]
CAPTCHA_HINTS = ["滑动验证", "拖动滑块", "安全验证", "请按住滑块", "验证码"]
STATE_ERR = "TargetClosedError"

with sync_playwright() as p:
    try:
        browser = p.chromium.launch(
            executable_path=CHROME, headless=True,
            args=["--no-sandbox", "--disable-blink-features=AutomationControlled"])
    except Exception as e:
        print("LAUNCH ERR", type(e).__name__, str(e)[:200])
        sys.exit(2)
    ctx = browser.new_context(storage_state=STATE, user_agent=UA, locale="zh-CN",
                              viewport={"width": 1440, "height": 900})
    page = ctx.new_page()
    for label, url in [
        ("home", "https://www.1688.com/"),
        ("search", "https://s.1688.com/selloffer/offer_search.htm?keywords=" + quote(KW)),
    ]:
        try:
            resp = page.goto(url, wait_until="domcontentloaded", timeout=45000)
            page.wait_for_timeout(5000)
            body = page.inner_text("body")
            final = page.url
            cards = page.eval_on_selector_all(
                "a[href*='detail.1688.com/offer']",
                "els => new Set(els.map(a => a.href.split('?')[0])).size")
            login = [h for h in LOGIN_HINTS if h in body or h in page.content()]
            captcha = [h for h in CAPTCHA_HINTS if h in body]
            titles = page.eval_on_selector_all(
                "a[href*='detail.1688.com/offer']",
                "els => els.slice(0,4).map(a => (a.innerText||'').trim().replace(/\\s+/g,' ').slice(0,40))")
            print("[%s] http=%s final=%s cards=%s login_hints=%s captcha=%s" % (
                label, resp.status if resp else None, final[:70], cards, login, captcha))
            print("    titles:", titles)
        except Exception as e:
            print("[%s] ERR %s %s" % (label, type(e).__name__, str(e)[:160]))
    browser.close()
