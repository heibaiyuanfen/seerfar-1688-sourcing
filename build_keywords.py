# -*- coding: utf-8 -*-
"""把源表「中文类目 + 俄文标题」转成本批专用的中文检索词映射。

产出：data/keywords_<源表名>.json，供 config 的 keywords_json 指向，
batch_run.py 会优先用它而不是通用 gen_kw()。
图搜本身以图为准，这份映射只用于「1688搜索直达」列、置信度词元命中与人工复核。

用法：SEERFAR_CONFIG=D:/脚本/config.shop4999685.json python build_keywords.py
"""
import json
import os
import re

from openpyxl import load_workbook

from config import BASE, KEYWORDS_JSON, SRC

STEM = os.path.splitext(os.path.basename(SRC))[0]
# 配置里写了 keywords_json 就写它，保证与 batch_run.py 读取的是同一份文件
OUT_JSON = KEYWORDS_JSON or os.path.join(BASE, "data", "keywords_%s.json" % STEM)
os.makedirs(os.path.dirname(OUT_JSON), exist_ok=True)

# 车型品牌：俄文/拉丁写法 -> 1688 上常见中文写法
BRANDS = [
    (r"shacman|delong|делонг|шаанкси", "陕汽德龙"),
    (r"\bfaw\b|jiefang|цзефан", "一汽解放"),
    (r"\bhowo\b|steyr|стеир", "重汽豪沃"),
    (r"sitrak|ситрак", "汕德卡"),
    (r"dongfeng|донгфенг", "东风"),
    (r"foton|auman|ауман", "福田欧曼"),
    (r"kamaz|камаз", "卡玛兹"),
    (r"\bmaz\b|\bural\b|урал", "玛兹"),
    (r"mercedes|benz|мерседес", "奔驰"),
    (r"qashqai|кашкай", "逍客"),
    (r"tank\s*300", "坦克300"),
    (r"jeep|dodge|chrysler", "吉普"),
    (r"\bford\b", "福特"),
    (r"omoda", "欧萌达"),
    (r"nissan|infiniti|ниссан", "日产"),
    (r"gazelle|\bgaz\b", "嘎斯"),
]

# 型号 / OEM 零件号：字母数字混合 token，保留前两个
# 型号（X6000 / C7H / J6P）与纯数字 OEM 号（84140-02090 / 25260-JD01A）
MODEL_RE = re.compile(
    r"\b(?:[A-Za-z]{1,5}-?\d{1,6}[A-Za-z0-9-]*|\d{5,6}-[A-Za-z0-9-]{3,})\b")
MODEL_SKIP = {"7", "2", "4", "6"}


def category_words(cat_zh, t):
    """按俄文标题特征细分品类，比只用中文类目名更准。"""
    # 方向盘拨杆（«Переключатель подрулевой» 含 переключател，必须先于普通开关判定）
    if "подрулев" in t:
        return ["组合开关", "雨刷开关"]

    # 开关 / 按钮 / 控制台（必须排在灯具之前，否则 «Выключатель фар» 会被判成灯）
    if any(k in t for k in ("кнопка", "переключател", "выключател", "клавиш", "консол", "резервный переключатель")):
        if "противотуманн" in t:
            return ["雾灯开关", "翘板开关"]
        if "аварийн" in t:
            return ["双闪开关", "翘板开关"]
        if "рабочего света" in t or "заднего рабочего" in t:
            return ["工作灯开关", "翘板开关"]
        if "pto" in t or "отбора мощности" in t:
            return ["取力器开关", "翘板开关"]
        if "esc" in t:
            return ["ESC开关", "翘板开关"]
        if "подъём" in t or "подъема" in t:
            return ["举升开关", "翘板开关"]
        if "воды" in t or "подачи воды" in t:
            return ["喷水开关", "翘板开关"]
        if "топливн" in t:
            return ["油箱切换开关", "翘板开关"]
        if "блокировк" in t:
            return ["差速锁开关", "翘板开关"]
        if "освещен" in t or "верхнего освещ" in t:
            return ["顶灯开关", "翘板开关"]
        if "ближнего света" in t or "выключатель фар" in t:
            return ["大灯开关", "翘板开关"]
        if "зеркал" in t:
            return ["后视镜调节开关", "翘板开关"]
        return ["翘板开关", "按钮开关"]

    if "контактное кольцо" in t or "шлейф" in t or "часов" in t:
        return ["方向盘游丝", "时钟弹簧"]

    if "датчик давления" in t or "tpms" in t:
        return ["胎压传感器", "TPMS"]
    if "насос омывателя" in t:
        return ["喷水电机", "洗涤泵"]
    if "форсунк" in t:
        return ["喷水嘴", "雨刮喷嘴"]
    if "предохранител" in t:
        return ["保险丝盒", "保险丝"]
    if "подлокотник" in t:
        return ["扶手箱", "中央扶手"]
    if "замок зажигания" in t:
        return ["点火开关", "点火锁"]
    if "стойка стабилизатора" in t:
        return ["稳定杆", "平衡杆拉杆"]
    if "шланг" in t or "воздушных" in t:
        return ["螺旋气管", "挂车气管"]
    if "клапан" in t and ("пневм" in t or "быстросъ" in t):
        return ["气动接头", "快插阀"]
    if "колпачки" in t or "гайки" in t:
        return ["轮毂螺母盖", "轮胎螺丝帽"]
    if "фаркоп" in t or "буксировочного крюка" in t:
        return ["拖车钩盖", "拖车钩堵盖"]
    if "ручка в салон" in t or "внутренняя ручка" in t:
        return ["车门内拉手", "内把手"]
    if "разъем" in t or "разьём" in t or "штекер" in t:
        return ["大灯插头", "线束插头"]
    if "провод" in t:
        return ["连接线", "线束"]
    if "заглушка бампера" in t:
        return ["保险杠堵盖", "保险杠盖"]

    # 镜类
    if "зеркал" in t:
        if "крышка" in t or "корпуса зеркала" in t or "задняя крышка" in t:
            return ["后视镜外壳", "镜壳"]
        if "накладк" in t:
            return ["后视镜饰板", "镜壳饰板"]
        if "элемент" in t or "стекло" in t or "держател" in t:
            return ["后视镜片", "倒车镜片"]
        return ["后视镜", "倒车镜"]

    # 灯类
    if any(k in t for k in ("фар", "фонар", "прожектор", "свет")):
        if "стекло" in t or "рассеивател" in t:
            return ["尾灯灯罩", "尾灯壳"]
        if "задн" in t or "задний фонарь" in t:
            return ["后尾灯", "尾灯"]
        if "поворот" in t:
            return ["转向灯", "侧转向灯"]
        if "габарит" in t or "боков" in t or "козырьк" in t:
            return ["示宽灯", "边灯"]
        return ["前照灯", "大灯"]

    if "датчик" in t:
        return ["汽车传感器", "传感器"]
    return [cat_zh or "汽车配件"]


def build(title, cat):
    raw = str(title or "")
    cat_zh = str(cat or "").split("\n")[0].strip()
    t = raw.lower()
    parts = list(category_words(cat_zh, t))

    for pat, zh in BRANDS:
        if re.search(pat, t):
            parts.append(zh)
            break

    models = []
    for m in MODEL_RE.findall(raw):
        m = m.strip()
        if m.lower() in MODEL_SKIP or not (3 <= len(m) <= 18) or " " in m:
            continue
        if m not in models:
            models.append(m)
        if len(models) >= 2:
            break
    parts.extend(models)

    left = bool(re.search(r"\bL\b", raw)) or any(k in t for k in ("слева", "левый", "левая"))
    right = bool(re.search(r"\bR\b", raw)) or any(k in t for k in ("справа", "правый", "правая"))
    if left and not right:
        parts.append("左侧")
    elif right and not left:
        parts.append("右侧")
    if "подогрев" in t or "обогрев" in t:
        parts.append("加热")
    if "led" in t:
        parts.append("LED")
    if "24v" in t or "24 в" in t:
        parts.append("24V")
    elif "12v" in t:
        parts.append("12V")
    # 在词元级去重，避免型号/规格词与特征词重复（如 LED 24V）
    tokens = [x for x in " ".join(parts).split() if x]
    return " ".join(list(dict.fromkeys(tokens))[:7])


def main():
    wb = load_workbook(SRC, read_only=True, data_only=True)
    ws = wb["Data"]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()

    out = {}
    for row in rows:
        sku = str(row[5] or "").replace(".0", "").strip()
        if not sku:
            continue
        out[sku] = build(row[3], row[7])

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    print("SAVED", OUT_JSON, "rows", len(out))
    for i, (k, v) in enumerate(list(out.items())[:14], 1):
        print("%2d %s -> %s" % (i, k, v))


if __name__ == "__main__":
    main()
