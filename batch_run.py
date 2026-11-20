# -*- coding: utf-8 -*-
"""批量：在图搜结果页内换图上传（绕开 punish），增量抓货源并生成全表交付。"""
import hashlib
import io
import json
import os
import re
import shutil
import time
from urllib.parse import quote

import requests
from PIL import Image as PILImage
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright

from config import *
DST = DST_FULL

# BASE 由 config.py 提供
# SRC 由 config.py 提供
# DST 由 config.py 提供
# STATE 由 config.py 提供
# RESULTS 由 config.py 提供
# CHROME 由 config.py 提供
# IMGDIR 由 config.py 提供
os.makedirs(IMGDIR, exist_ok=True)
AIR_URL = ("https://air.1688.com/kapp/1688-search/pc-image-search/"
           "?tab=imageSearch&imageId=1796808885482170577"
           "&imageIdList=1796808885482170577")
# LIMIT 由 config.py 提供

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")
H = {"User-Agent": UA, "Accept-Language": "zh-CN,zh;q=0.9"}

NEW_COLS = [
    "OZON高清主图", "中文检索关键词", "1688搜索直达", "货源链接", "货源商品标题",
    "拿货价(¥)", "起批量", "国内运费(¥)", "成本合计(¥)", "货源主图",
    "匹配依据", "置信度", "审核状态", "备注",
]
WIDTHS = [20, 34, 15, 24, 34, 12, 10, 13, 13, 20, 34, 10, 12, 52]

# 人工校准过的「SKU -> 中文检索词」可选映射；不配置则全部由 gen_kw 自动生成。
KEYWORDS = {}
if KEYWORDS_JSON and os.path.exists(KEYWORDS_JSON):
    with open(KEYWORDS_JSON, "r", encoding="utf-8") as _f:
        KEYWORDS = json.load(_f)

PARSE_CARDS = """els => els.slice(0, 6).map(e => {
  const txt = (e.innerText || '').trim();
  const rk = e.getAttribute('data-renderkey') || '';
  const mm = rk.match(/_(\\d{9,})\\s*$/);
  const offerId = mm ? mm[1] : '';
  const img = e.querySelector('img.mainImg--KwnHnbbk') || e.querySelector('img');
  const titleEl = e.querySelector('div[class*="titleText"]');
  const priceEl = e.querySelector('div[class*="priceItem"]');
  const price = priceEl ? (priceEl.innerText||'').replace(/\\s+/g,'').replace(/¥/g,'') : '';
  const fm = txt.match(/运费\\s*([\\d.]+)\\s*元/);
  const freight = fm ? fm[1] : (txt.indexOf('包邮') >= 0 ? '0' : '');
  const qm = txt.match(/(\\d+)\\s*件起批/);
  const minQty = qm ? qm[1] : '';
  const lines = txt.split('\\n').map(s => s.trim()).filter(Boolean);
  const supplier = lines.filter(l => /公司|商行|经营部|工厂|厂|店/.test(l)).pop() || '';
  const title = titleEl ? (titleEl.innerText||'').trim() : (lines[0]||'');
  const promo = /新人价|限时价|首单价|新人专享/.test(txt);
  return {offerId, title, price, freight, minQty, supplier, promo,
          img: img ? (img.getAttribute('src') || '') : '', text: txt.slice(0, 260)};
})"""


# 俄文标题 -> 中文检索词。按「先看组合词，再看单词」的顺序，做成与品类无关的通用词典，
# 换任何一批 seerfar 表都不需要改代码；需要更准可在配置里给 keywords_json 人工校准。
RU_DICT_REGEX = [
    (r"7\s*в\s*1|7в1|7-in-1", "7合1"), (r"3\s*в\s*1|3в1|3-in-1", "3合1"),
    (r"2\s*в\s*1|2в1|2-in-1", "2合1"), (r"5\s*в\s*1|5в1", "5合1"),
]
RU_DICT_WORDS = [
    # 清洁 / 家居
    ("пароочиститель", "蒸汽清洁机"), ("моющий пылесос", "洗地机"),
    ("пылесос", "吸尘器"), ("химчистка", "深层清洁"),
    ("щётк", "清洁刷"), ("щетк", "清洁刷"),
    ("отпариватель", "挂烫机"), ("увлажнитель", "加湿器"),
    ("вентилятор", "风扇"), ("обогреватель", "取暖器"),
    ("кондиционер", "空调"), ("стиральн", "洗衣机"),
    ("холодильник", "冰箱"), ("посуд", "餐具"),
    ("полотенц", "毛巾"), ("подушк", "枕头"), ("постельн", "床品"),
    ("светильник", "灯具"), ("ламп", "灯"), ("свеч", "蜡烛"),
    ("ковр", "地毯"), ("мебел", "沙发家具"), ("уборк", "家用清洁"),
    ("кухн", "厨房"), ("ванной", "卫浴"), ("окон", "窗户"),
    # 数码 / 电子
    ("геймпад", "游戏手柄"), ("контроллер", "游戏手柄"), ("джойстик", "游戏手柄"),
    ("видеорегистратор", "行车记录仪"), ("шуруповерт", "电动螺丝刀"),
    ("дрель", "电钻"), ("насос", "抽油泵"), ("аккумулятор", "电池"),
    ("наушник", "耳机"), ("клавиатур", "键盘"), ("мышк", "鼠标"),
    ("экра", "屏幕"), ("телефон", "手机"), ("ноутбук", "笔记本"),
    ("планшет", "平板"), ("монитор", "显示器"), ("микрофон", "麦克风"),
    ("колонк", "音箱"), ("роутер", "路由器"), ("принтер", "打印机"),
    ("камер", "摄像头"), ("зарядн", "充电器"), ("кабель", "数据线"),
    ("чехол", "保护套"), ("подставк", "支架"), ("часы", "手表"),
    ("беспроводн", "无线"), ("bluetooth", "蓝牙"), ("проводн", "有线"),
    ("steam", "Steam"), ("usb", "USB"),
    # 服饰 / 其他
    ("свитер", "毛衣"), ("джинсы", "牛仔裤"), ("костюм", "西装"),
    ("обув", "鞋"), ("сумк", "包"), ("одежд", "服装"),
    ("игрушк", "玩具"), ("косметик", "化妆品"), ("парфюм", "香水"),
    ("набор", "套装"), ("инструмент", "工具"),
    ("зеркало", "后视镜"), ("автомобил", "车载"),
    # 服饰 / 纺织
    ("футболк", "T恤"), ("бюстгальтер", "文胸"), ("трусы", "内裤"),
    ("термобель", "保暖内衣"), ("носк", "袜子"), ("гольф", "长筒袜"),
    ("перчатк", "手套"), ("шапк", "帽子"), ("чепчик", "针织帽"),
    ("тапочк", "拖鞋"), ("брюк", "裤子"), ("одеял", "被子"),
    ("заколк", "发夹"), ("серьг", "耳环"), ("браслет", "手链"),
    ("амулет", "红绳护身符"), ("шарф", "围巾"), ("куртк", "外套"),
    ("плать", "连衣裙"), ("шапочка для плавания", "泳帽"),
    # 食品 / 保健 / 宠物
    ("конфет", "糖果"), ("шоколад", "巧克力"), ("печенье", "饼干"),
    ("леденц", "润喉糖"), ("жевательн", "软糖"), ("псиллиум", "膳食纤维"),
    ("капсул", "胶囊"), ("витамин", "维生素"), ("корм для", "宠物粮"),
    ("овсян", "燕麦"), ("кошач", "猫咪"), ("мататби", "猫薄荷"),
    # 美妆 / 个护
    ("лак для ногтей", "指甲油"), ("гель лак", "甲油胶"),
    ("помад", "口红"), ("праймер", "妆前乳"), ("ресниц", "假睫毛"),
    ("шампунь", "洗发水"), ("мыло", "香皂"), ("зубная паста", "牙膏"),
    ("гель для душа", "沐浴露"), ("маск", "面膜"), ("мочалк", "搓澡巾"),
    ("губка для мытья", "洗碗海绵"),
    # 家居 / 节庆 / 园艺
    ("гирлянд", "灯串"), ("искусственные цвет", "仿真花"),
    ("тюльпан", "郁金香种球"), ("луковиц", "种球"), ("астр", "花种"),
    ("семен", "种子"), ("вермикулит", "蛭石"), ("ящик", "收纳盒"),
    ("ручки мебельн", "家具拉手"), ("держатель для телефона", "手机支架"),
    ("крючок", "挂钩"), ("защитное стекло", "钢化膜"),
    ("наклейк", "贴纸"), ("конверт", "信封"), ("календар", "日历"),
    ("блюд", "餐盘"), ("ночник", "小夜灯"), ("сиденье для туалета", "马桶盖"),
    ("ветка декоратив", "仿真松枝"), ("дед мороз", "圣诞装饰"),
    ("фольгирован", "铝膜气球"), ("клыки вампира", "假牙道具"),
    ("шары", "气球"), ("антистресс", "解压玩具"), ("сквиш", "解压玩具"),
    # 五金 / 工具 / 文具
    ("шайб", "平垫片"), ("скоб", "码钉"), ("клеевого пистолета", "热熔胶棒"),
    ("батарейк", "电池"), ("сетевой шнур", "电源线"),
    ("копировальный шаблон", "仿形规"), ("подрамник", "画框"),
    ("маркер", "马克笔"), ("воблер", "路亚饵"), ("таро", "塔罗牌"),
    ("книг", "图书"), ("номер на авто", "车牌框"),
    # 文具 / 纸品 / 本册
    ("записная книжка", "笔记本"), ("блокнот", "笔记本"),
    ("ежедневник", "日程本"), ("скетчбук", "速写本"),
    ("рабочая тетрадь", "练习册"), ("тетрад", "练习本"),
    ("альбом", "画册"), ("планер", "计划本"),
    ("переплет", "精装本"), ("обложк", "封皮"),
    ("бумаг", "纸品"), ("карандаш", "铅笔"), ("карандашей", "铅笔"),
    ("ручка гелевая", "中性笔"), ("гелевая", "中性笔"),
    ("шариковая ручка", "圆珠笔"), ("шариковая", "圆珠笔"), ("точилк", "卷笔刀"),
    ("штамп", "印章"), ("курс", "教材"), ("руководство", "教材"),
    ("учебн", "教材"), ("диск для записи", "刻录光盘"),
    # 发饰 / 挂饰 / 箱包配件
    ("аксессуаров для волос", "发饰套装"), ("для волос", "发饰"),
    ("резинк", "发圈"), ("ободок", "发箍"), ("краб", "抓夹"),
    ("подвеск", "挂饰"), ("шарм", "挂饰"), ("значок", "徽章"),
    ("charms", "挂饰挂件"), ("снежинк", "雪花挂饰"),
    ("вязаная сумка", "钩织包"), ("сумка через плечо", "斜挎包"),
    ("кроссбоди", "斜挎包"), ("крючком", "钩织"), ("крючковая", "钩织"),
    ("ремень для", "肩带"), ("карабин", "登山扣"),
    ("фурнитур", "箱包配件"), ("аксессуары для сумки", "箱包配件"),
    ("ароматизатор", "香薰"), ("аромасаше", "香薰包"),
    # 厨房小工具 / 餐厨（杂货店铺批次补充，尽量用较长词根避免误命中）
    ("дуршлаг", "沥水篮"), ("чеснокодавил", "压蒜器"),
    ("фрукто-овощерез", "切菜器"), ("овощерезк", "切菜器"),
    ("волнистый нож", "波浪刀"), ("венчик", "打蛋器"),
    ("противень", "烤盘"), ("форма для выпеч", "烘焙模具"),
    ("фольга пищевая", "锡纸"), ("бумага пищевая", "食品纸"),
    ("кувшин", "水壶"), ("питчер", "奶壶"),
    ("посуда для чайных", "茶具"), ("терка для овощ", "刨丝器"),
    ("решетка-гриль", "烤网"), ("шприц колбасн", "灌肠器"),
    ("измельчитель", "切碎器"), ("калибратор", "分选器"),
    ("щипцы кухон", "厨房夹"), ("зажим кухон", "厨房夹"),
    ("держатель кухон", "厨房挂架"), ("коврик для приготовления", "揉面垫"),
    ("шпажки для канапе", "小吃签"), ("кольцо для салфеток", "餐巾环"),
    ("салфетниц", "纸巾盒"), ("диспенсер для зубочисток", "牙签盒"),
    ("органайзер для холодильника", "冰箱收纳盒"),
    ("ящик для хранения", "收纳箱"), ("фартук кухон", "厨房围裙"),
    ("пистолет-распылитель", "喷枪"), ("опора для растений", "植物支架"),
    ("сердцевины перца", "去核刀"), ("многоцелевых ножа", "多功能刀"),
    ("противомоскитных спиралей", "蚊香盘"),
    # 香薰 / 驱蚊 / 灯具 / 节庆
    ("освежитель воздуха", "空气清新剂"),
    ("ароматизатор автомобильн", "车载香薰"),
    ("благовон", "熏香"), ("мокс", "艾灸"),
    ("подставка спиралей", "蚊香盘"), ("спиралей от комаров", "蚊香盘"),
    ("подсвечник", "烛台"), ("уличный светильник", "路灯"),
    ("настольный светильник", "台灯"), ("патрон для лампы", "灯座"),
    ("рождественский", "圣诞"), ("проектор", "投影灯"),
    ("солнечн", "太阳能"), ("благоухает", "香薰"),
    # 汽车养护 / 五金 / 家居杂项
    ("средство для ремонта царапин", "划痕修复剂"),
    ("антидождь", "防雨剂"), ("полиров", "抛光"),
    ("шлифовальн", "打磨片"), ("заточной круг", "磨刀石"),
    ("алмазный диск", "金刚石磨片"),
    ("ручка для переноски пакетов", "提袋器"),
    ("силиконовая ручка", "提袋器"), ("ключниц", "钥匙收纳"),
    ("бирка для ключа", "钥匙扣"), ("мешок для стирки", "洗衣袋"),
    ("лежанка для питом", "宠物垫"), ("усятница кошачья", "猫碗"),
    ("спиннер", "指尖陀螺"), ("трещотк", "助威拍手器"),
    ("резинка для рогатки", "弹弓皮筋"),
    # 服饰 / 个护
    ("комплект нижнего белья", "内衣套装"),
    ("корректирующ", "塑身衣"), ("комбинезон рабочий", "工装"),
    ("чулки", "长筒袜"), ("подследник", "船袜"),
    ("самофиксирующийся", "自粘绷带"), ("бинтом", "绷带"),
    ("крем против зуда", "止痒膏"), ("гель для салона", "清洁凝胶"),
    # 颜色 / 规格（用完整词形，避免 «белье» 被误判成 «白色»）
    ("черный", "黑色"), ("чёрный", "黑色"), ("белый", "白色"),
    ("белая", "白色"), ("белое", "白色"), ("серый", "灰色"),
    ("красный", "红色"), ("синий", "蓝色"), ("розовый", "粉色"),
]
STOP_WORDS = {"1688货源", "1688同款", "货源", "同款", "oem", "现货"}
# 规格/通用词不应被当成品牌；保留原文大小写更有利用于 1688 检索
BRAND_SKIP = {
    "для", "или", "with", "the", "and", "class", "charms", "workbook",
    "a4", "a5", "a6", "b6", "usb", "steam", "стандартный", "премиальная",
    "листов", "штук", "мм", "см", "гб", "том", "шт",
}


def gen_kw(title):
    raw = title or ""
    t = raw.lower()
    parts = []
    # 品牌/型号型拉丁词优先：品牌同款检索里它比品类名更有区分力
    latin = re.findall(r"[A-Za-z][A-Za-z0-9'&\-]{2,}", raw)
    brands = [w for w in latin
              if len(w) >= 4 and w.lower() not in BRAND_SKIP
              and not re.fullmatch(r"[A-Za-z]\d+", w)]
    parts.extend(list(dict.fromkeys(brands))[:2])
    for pat, word in RU_DICT_REGEX:
        if re.search(pat, t):
            parts.append(word)
    for key, word in RU_DICT_WORDS:
        if key in t:
            parts.append(word)
    if not parts:
        parts = ["OZON同款"]
    return " ".join(list(dict.fromkeys(parts))[:6])


def load_results():
    if os.path.exists(RESULTS):
        with open(RESULTS, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_results(res):
    tmp = RESULTS + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=1)
    os.replace(tmp, RESULTS)


def ensure_ozon_image(url, sku):
    p = os.path.join(IMGDIR, "full_%s.png" % sku)
    if os.path.exists(p):
        return p
    for v in [url.replace("/wc300/", "/wc1000/"),
              url.replace("/wc300/", "/wc500/"), url]:
        for _ in range(2):
            try:
                r = requests.get(v, headers=H, timeout=25)
                r.raise_for_status()
                im = PILImage.open(io.BytesIO(r.content)).convert("RGB")
                im.save(p)
                return p
            except Exception:
                pass
    return None


def make_thumb(src, dst):
    im = PILImage.open(src).convert("RGB")
    w = 132
    im = im.resize((w, int(im.height * w / im.width)))
    im.save(dst)
    return im.size


def fetch_img(url, dst):
    if url.startswith("//"):
        url = "https:" + url
    r = requests.get(url, headers=H, timeout=25)
    r.raise_for_status()
    im = PILImage.open(io.BytesIO(r.content)).convert("RGB")
    w = 132
    im = im.resize((w, int(im.height * w / im.width)))
    im.save(dst)
    return im.size


def search_one(page, img_path):
    old = page.url
    page.wait_for_selector("input[type=file].image-file-reader-wrapper",
                           state="attached", timeout=25000)
    page.set_input_files("input[type=file].image-file-reader-wrapper", img_path, timeout=20000)
    page.wait_for_timeout(2000)
    page.get_by_text("搜索图片", exact=True).first.click(timeout=15000)
    try:
        page.wait_for_function("(u) => window.location.href !== u", arg=old, timeout=25000)
    except Exception:
        pass
    page.wait_for_timeout(2800)
    if page.url == old:
        raise RuntimeError("imageId 未刷新")
    page.wait_for_selector("div.searchOfferWrapper--St2OXxYo", state="attached", timeout=25000)
    return page.eval_on_selector_all("div.searchOfferWrapper--St2OXxYo", PARSE_CARDS)


def _bigrams(s):
    s = re.sub(r"[^\u4e00-\u9fa5a-zA-Z0-9]", "", s or "")
    return set(s[i:i + 2] for i in range(len(s) - 1))


def confidence(cards, kw=""):
    """通用置信度 = 词元重合 + 图搜候选一致性，跨品类词降级。

    混杂品类表里中文检索词未必能命中 1688 标题，因此额外用
    Top1 与后两个候选的标题相似度衡量「图搜结果是否稳定」。
    这是启发式规则，不是视觉二次校验，结论仍需人工终审。
    """
    if not cards:
        return "未匹配", "", ""
    title = cards[0]["title"] or ""
    terms = [x for x in (kw or "").split() if len(x) >= 2 and x.lower() not in STOP_WORDS]
    terms += CATEGORY_TERMS
    hits = [k for k in dict.fromkeys(terms) if k in title]

    a = _bigrams(title)
    sims = []
    for c in cards[1:3]:
        b = _bigrams(c["title"])
        if a and b:
            sims.append(len(a & b) / len(a | b))
    stability = sum(sims) / len(sims) if sims else 0.0

    score = min(len(hits), 3) * 2 + (2 if stability >= 0.25 else (1 if stability >= 0.10 else 0))
    level = "高" if score >= 4 else ("中" if score >= 2 else "低")
    off = [k for k in OFF_CATEGORY if k in title]
    if off:
        level = {"高": "中", "中": "低"}.get(level, level)

    basis = ("图搜Top1(共%d候选)；词元命中%d；候选一致性%.2f"
             % (len(cards), len(hits), stability))
    if off:
        basis += "；疑似跨品类：" + "、".join(off[:3])
    return level, "、".join(hits), basis


def pick_best(cards, kw):
    """图搜 Top1 常把图中配件/外观相近品当主体；在 Top6 里做一次保守的同类改选。

    只用「中文词元命中 + 跨品类词扣分 + 原始排序先验」打分，
    且仅当领先优势足够大、且选中项有正向品类命中时才改选，避免乱换。
    """
    if len(cards) < 2:
        return 0, ""
    terms = [x for x in (kw or "").split() if len(x) >= 2 and x.lower() not in STOP_WORDS]
    terms = list(dict.fromkeys(terms + list(CATEGORY_TERMS)))

    def score(i, c):
        title = c.get("title") or ""
        s = 2.0 * sum(1 for t in terms if t in title)
        s -= 3.0 * sum(1 for t in OFF_CATEGORY if t in title)
        s += max(0.0, 1.5 - 0.5 * i)   # 图搜原始排序的弱先验
        return s

    scores = [score(i, c) for i, c in enumerate(cards)]
    best = max(range(len(cards)), key=lambda i: scores[i])
    if best != 0 and scores[best] > scores[0] + 1.5 and scores[best] > 0:
        return best, "图搜Top1疑似跨品类，已按同类词元改选候选%d" % (best + 1)
    return 0, ""


# ---------- 1) 读取源表 ----------
wb0 = openpyxl.load_workbook(SRC, read_only=True, data_only=True)
ws0 = wb0["Data"]
rows = list(ws0.iter_rows(min_row=2, values_only=True))
wb0.close()
print("total products:", len(rows), "limit:", LIMIT, flush=True)

# ---------- 2) 预下载本批所需 OZON 图 ----------
batch = rows[:LIMIT]
for row in batch:
    sku = str(row[5] or "").replace(".0", "")
    ensure_ozon_image(str(row[2] or ""), sku)
print("images ready", flush=True)

# ---------- 3) 增量抓货源 ----------
res = load_results()
with sync_playwright() as p:
    browser = p.chromium.launch(
        executable_path=CHROME, headless=True,
        args=["--no-sandbox", "--disable-blink-features=AutomationControlled"])
    ctx = browser.new_context(storage_state=STATE, user_agent=UA, locale="zh-CN",
                              viewport={"width": 1440, "height": 900})
    page = ctx.new_page()
    page.goto(AIR_URL, wait_until="domcontentloaded", timeout=60000)
    # 初始 URL 里的 imageId 是首次调试时的固定值，有时效；过期后页面是「空空如也」的空结果页，
    # 不再有商品卡。这里只需等「上传控件」就绪即可，真正的商品卡由 search_one() 上传新图后产生。
    page.wait_for_selector("input[type=file].image-file-reader-wrapper",
                           state="attached", timeout=30000)

    def img_md5(path):
        with open(path, "rb") as f:
            return hashlib.md5(f.read()).hexdigest()

    # 同款不同 SKU 常共用同一张 OZON 主图；图搜输入相同则结果必然相同，可直接复用
    seen_hash = {}
    for row in batch:
        sku0 = str(row[5] or "").replace(".0", "")
        if not (sku0 in res and res[sku0].get("cards")):
            continue
        p0 = os.path.join(IMGDIR, "full_%s.png" % sku0)
        if os.path.exists(p0):
            seen_hash.setdefault(img_md5(p0), sku0)

    for i, row in enumerate(batch, 1):
        sku = str(row[5] or "").replace(".0", "")
        if sku in res and res[sku].get("cards"):
            print("[%d/%d] %s cached" % (i, len(batch), sku), flush=True)
            continue
        img = os.path.join(IMGDIR, "full_%s.png" % sku)
        if not os.path.exists(img):
            res[sku] = {"cards": [], "err": "OZON图片下载失败"}
            save_results(res)
            continue
        h = img_md5(img)
        src = seen_hash.get(h)
        if src and src != sku and res.get(src, {}).get("cards"):
            res[sku] = {"cards": res[src]["cards"], "reused_from": src}
            s0 = os.path.join(IMGDIR, "s_%s.png" % src)
            s1 = os.path.join(IMGDIR, "s_%s.png" % sku)
            if os.path.exists(s0) and not os.path.exists(s1):
                shutil.copyfile(s0, s1)
            print("[%d/%d] %s reuse(from %s) cards=%d" % (
                i, len(batch), sku, src, len(res[src]["cards"])), flush=True)
            save_results(res)
            continue
        try:
            cards = search_one(page, img)
            res[sku] = {"cards": cards}
            if cards:
                seen_hash.setdefault(h, sku)
            print("[%d/%d] %s cards=%d top=%s ¥%s" % (
                i, len(batch), sku, len(cards),
                cards[0]["title"][:26] if cards else "-",
                cards[0]["price"] if cards else "-"), flush=True)
        except Exception as e:
            print("[%d/%d] %s ERR %s %s" % (
                i, len(batch), sku, type(e).__name__, str(e)[:110]), flush=True)
            res[sku] = {"cards": [], "err": str(e)[:120]}
            try:
                page.goto(AIR_URL, wait_until="domcontentloaded", timeout=60000)
                page.wait_for_selector("input[type=file].image-file-reader-wrapper",
                                       state="attached", timeout=25000)
            except Exception:
                pass
        save_results(res)
        page.wait_for_timeout(2500)
    browser.close()

print("done scraping; results:", len(res), flush=True)

# ---------- 4) 生成全表交付 ----------
wb = openpyxl.load_workbook(SRC)
ws = wb["Data"]
start = ws.max_column + 1
fill = PatternFill("solid", fgColor="4472C4")
for j, name in enumerate(NEW_COLS):
    c = ws.cell(row=1, column=start + j, value=name)
    c.font = Font(bold=True, color="FFFFFF", size=10)
    c.fill = fill
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.column_dimensions[get_column_letter(start + j)].width = WIDTHS[j]
ws.row_dimensions[1].height = 30

for r, row in enumerate(rows, 2):
    sku = str(ws.cell(row=r, column=6).value or "").replace(".0", "")
    kw = KEYWORDS.get(sku) or gen_kw(str(ws.cell(row=r, column=4).value or ""))
    heights = [100]

    full = os.path.join(IMGDIR, "full_%s.png" % sku)
    if os.path.exists(full):
        tp = os.path.join(IMGDIR, "t_%s.png" % sku)
        try:
            sz = make_thumb(full, tp)
            pic = XLImage(tp)
            pic.width, pic.height = sz
            ws.add_image(pic, "%s%d" % (get_column_letter(start), r))
            heights.append(sz[1])
        except Exception:
            ws.cell(row=r, column=start, value="图片待补")

    ws.cell(row=r, column=start + 1, value=kw).alignment = Alignment(wrap_text=True, vertical="center")
    lk = ws.cell(row=r, column=start + 2, value="点此搜 1688")
    lk.hyperlink = "https://s.1688.com/selloffer/offer_search.htm?keywords=" + quote(kw)
    lk.font = Font(color="0563C1", underline="single")
    lk.alignment = Alignment(horizontal="center", vertical="center")

    info = res.get(sku, {})
    cards = info.get("cards", [])
    if cards:
        bi, rerank_note = pick_best(cards, kw)
        if bi:
            cards = [cards[bi]] + [c for i, c in enumerate(cards) if i != bi]
        top = cards[0]
        level, hits, basis = confidence(cards, kw)
        cl = ws.cell(row=r, column=start + 3, value=top["offerId"] or "无ID")
        if top["offerId"]:
            cl.hyperlink = "https://detail.1688.com/offer/%s.html" % top["offerId"]
            cl.font = Font(color="0563C1", underline="single")
        ws.cell(row=r, column=start + 4, value=top["title"]).alignment = Alignment(wrap_text=True, vertical="center")
        ws.cell(row=r, column=start + 5, value=top["price"] or "待补")
        ws.cell(row=r, column=start + 6, value=top["minQty"] or "待补")
        freight = top["freight"] if top["freight"] != "" else "待补"
        ws.cell(row=r, column=start + 7, value=freight)
        try:
            cost = round(float(top["price"]) + float(freight), 2)
        except (ValueError, TypeError):
            cost = "待补"
        cc = ws.cell(row=r, column=start + 8, value=cost)
        cc.font = Font(bold=True, color="C00000")

        if top["img"]:
            try:
                sp = os.path.join(IMGDIR, "s_%s.png" % sku)
                # 已下载的货源图直接复用，避免重生成时偶发超时导致嵌图缺失
                sz2 = PILImage.open(sp).size if os.path.exists(sp) else fetch_img(top["img"], sp)
                pic2 = XLImage(sp)
                pic2.width, pic2.height = sz2
                ws.add_image(pic2, "%s%d" % (get_column_letter(start + 9), r))
                heights.append(sz2[1])
            except Exception:
                ws.cell(row=r, column=start + 9, value="货源图待补")
        else:
            ws.cell(row=r, column=start + 9, value="无图")

        ws.cell(row=r, column=start + 10,
                value="%s；标题命中：%s" % (basis, hits or "无")).alignment = Alignment(wrap_text=True, vertical="center")
        cf = ws.cell(row=r, column=start + 11, value=level)
        if level in ("低", "中", "未匹配"):
            cf.font = Font(bold=True, color="C00000")
            cf.fill = PatternFill("solid", fgColor="FFF2CC")
        notes = ["提示：1688标价常为单件/引流规格价，请核对起批规格与实际拿货价"]
        if rerank_note:
            notes.append(rerank_note)
        notes.extend(NOTES_EXTRA)
        if info.get("reused_from"):
            notes.append("与SKU %s 共用同一张OZON主图，图搜结果复用" % info["reused_from"])
        if top["promo"]:
            notes.append("页面价为新人价/限时价，请终审核对常规批发价")
        if top["supplier"]:
            notes.append("供应商：" + top["supplier"])
        for k, c in enumerate(cards[1:4], 2):
            notes.append("备选%d：¥%s / %s" % (k, c["price"], c["offerId"]))
        ws.cell(row=r, column=start + 13, value="；".join(notes)).alignment = Alignment(wrap_text=True, vertical="center")
    else:
        for off in range(3, 10):
            ws.cell(row=r, column=start + off, value="待补")
        ws.cell(row=r, column=start + 10, value="本批未跑或未取到货源")
        ws.cell(row=r, column=start + 11, value="未匹配")
        ws.cell(row=r, column=start + 13,
                value=("抓取异常：" + info.get("err", "")) if info.get("err") else "后续批次补跑")

    ws.cell(row=r, column=start + 12, value="待确认")
    ws.row_dimensions[r].height = max(heights) * 0.78

wb.save(DST)
print("SAVED:", DST, "size:", os.path.getsize(DST),
      "rows:", ws.max_row, "images:", len(ws._images), flush=True)
