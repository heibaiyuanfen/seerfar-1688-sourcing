# -*- coding: utf-8 -*-
"""打开独立有头 Chrome 让用户登录 1688，保存会话并验证搜索页可读性。"""
import json
import os
import time
from urllib.parse import quote

from playwright.sync_api import sync_playwright

from config import *

# BASE 由 config.py 提供
# PROFILE 由 config.py 提供
# STATE 由 config.py 提供
# CHROME 由 config.py 提供
# LOGIN_HINT 由 config.py 提供

with sync_playwright() as p:
    ctx = p.chromium.launch_persistent_context(
        user_data_dir=PROFILE,
        executable_path=CHROME,
        headless=False,
        viewport={"width": 1360, "height": 900},
        locale="zh-CN",
        args=["--no-sandbox", "--disable-blink-features=AutomationControlled"],
    )
    page = ctx.pages[0] if ctx.pages else ctx.new_page()
    try:
        page.goto("https://www.1688.com/", wait_until="domcontentloaded", timeout=60000)
    except Exception as e:
        print("goto warn:", type(e).__name__, str(e)[:120], flush=True)
    print("WINDOW OPEN - please sign in to 1688 in the Chrome window", flush=True)
    try:
        page.screenshot(path=LOGIN_HINT)
        print("login window screenshot:", LOGIN_HINT, flush=True)
    except Exception as e:
        print("screenshot warn:", str(e)[:120], flush=True)

    # 判定必须同时满足：核心登录 cookie（unb/_nk_/cookie2）齐全 + 搜索页不再跳转登录页且能读到商品卡片。
    # 旧逻辑只看 tracknick/sgcookie 这类长效 cookie，会在登录态过期后误判「已登录」并立刻关窗。
    CORE = {"unb", "_nk_", "cookie2"}
    page2 = ctx.new_page()

    def search_ok():
        """用搜索页实测登录是否真的有效；返回 (ok, 卡片数)。"""
        try:
            page2.goto(
                "https://s.1688.com/selloffer/offer_search.htm?keywords=" + quote("跑步腰包"),
                wait_until="domcontentloaded", timeout=60000)
            page2.wait_for_timeout(6000)
            url = page2.url
            if "login.taobao.com" in url or "login.1688.com" in url:
                print("search still redirects to login:", url[:90], flush=True)
                return False, 0
            links = page2.eval_on_selector_all(
                "a[href*='detail.1688.com/offer']", "els => els.map(e => e.href)")
            n = len(dict.fromkeys(links))
            print("search cards:", n, flush=True)
            return n > 0, n
        except Exception as e:
            print("search probe err:", type(e).__name__, str(e)[:120], flush=True)
            return False, 0

    logged = False
    deadline = time.time() + 600  # 最多等 10 分钟
    last_note = 0.0
    while time.time() < deadline:
        try:
            names = {c["name"] for c in ctx.cookies()}
            hit = sorted(names & CORE)
            if len(hit) == len(CORE):
                ok, n = search_ok()
                if ok:
                    print("LOGIN DETECTED cookies:", hit, "cards:", n, flush=True)
                    logged = True
                    break
            elif time.time() - last_note > 60:
                print("waiting for sign-in... core cookies present:", hit, flush=True)
                last_note = time.time()
        except Exception as e:
            print("poll warn:", type(e).__name__, str(e)[:100], flush=True)
        time.sleep(3)

    print("logged:", logged, flush=True)
    if logged:
        ctx.storage_state(path=STATE)
        print("storage state saved:", STATE, flush=True)
        try:
            page2.screenshot(path=os.path.join(BASE, "1688_after_login.png"))
            print("search screenshot saved", flush=True)
        except Exception as e:
            print("screenshot warn:", str(e)[:120], flush=True)
    else:
        print("TIMEOUT - no valid login within 10 minutes", flush=True)
    ctx.close()
