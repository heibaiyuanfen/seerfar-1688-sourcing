# -*- coding: utf-8 -*-
"""杂货店铺批次专用：用源表「中文类目」+ 俄文标题特征生成中文检索词映射。

与 build_keywords.py（车型件专用）的区别：这批类目字段本身就是准确的中文名
（滑雪连体服 / 插座 / 加热器 / UGG雪地靴 …），直接作为核心词，
再从俄文标题抽取尺寸/颜色/儿童成人/材质等限定词，避免过度翻译出错。

产出由 config 的 keywords_json 指定，batch_run.py 优先读它而非通用 gen_kw()。
用法：SEERFAR_CONFIG=D:/脚本/config.shop4533672.json python build_keywords_goods.py
"""
import json
import os
import re

from openpyxl import load_workbook

from config import BASE, KEYWORDS_JSON, SRC

STEM = os.path.splitext(os.path.basename(SRC))[0]
OUT_JSON = KEYWORDS_JSON or os.path.join(BASE, "data", "keywords_%s.json" % STEM)
os.makedirs(os.path.dirname(OUT_JSON), exist_ok=True)

# 标题里出现即补充的限定词（顺序即输出优先级）
FEATURES = [
    (r"детск|kids|для девоч|для мальчик", "儿童"),
    (r"\bугги\b|уги", "雪地靴"),
    (r"горнолыжн|лыжн|сноуборд", "滑雪"),
    # 汽车座套/座椅罩类（单一类目「汽车罩」专用：区分全车/前排/后排、材质、加热）
    (r"полн\w* салон|на салон|полный комплект|полностью|весь салон", "全车套装"),
    (r"передн\w* сиден|водительск", "前排"),
    (r"задн\w* сиден", "后排"),
    (r"мех\w*|овчин|шерст|плюшев|овчины", "毛绒"),
    (r"экокож|эко.?кож", "生态皮"),
    (r"жаккард", "提花"),
    (r"оксфорд", "牛津布"),
    (r"алькантар", "翻毛皮"),
    (r"подогрев|обогрев", "加热"),
    (r"антискольз|противоскольз|нескольз", "防滑"),
    # 汽车刷/清洁类：区分除雪刷、洗车刷、轮胎刷、内饰刷（避免全部塌缩成「汽车刷子」）
    (r"для снега|от снега|снежно|уборки снега|очистки снега|льда|зимн\w*", "除雪"),
    (r"для мытья|мойка|помыв|уборки авто|чистки кузова", "洗车"),
    (r"шин\b|подкрылок|для колёс авто|для колес авто|автошины|чистка дисков авто", "轮胎刷"),
    (r"салона|интерьер|детейлинг|кожи салон|кожаный салон|автокож", "内饰刷"),
    (r"для стекол|лобового стекла|запотеван", "玻璃刷"),
    (r"телескоп\w*|раздвижн\w*", "伸缩"),
    (r"скребок|скреб\w*", "刮雪板"),
    (r"\bled\b|светодиод", "LED"),
    (r"нержавеющ|сталь", "不锈钢"),
    (r"силикон", "硅胶"),
    (r"пластик|\babs\b", "塑料"),
    (r"дерев|джуt|бамбук", "木质"),
    (r"хлопок|полиэстер|микрофибр", "布"),
    (r"的反应|\bIP66\b|влагозащит|водонепрониц", "防水"),
    (r"сенсор|датчик движения|с датчиком", "感应"),
    (r"с пультом|ДУ\b|дистанцион", "遥控"),
    (r"настен", "壁挂"),
    (r"настольн", "台式"),
    (r"напольн", "落地"),
    (r"портатив|переносн", "便携"),
    (r"электрич|\bэл\.\b", "电动"),
    (r"бензин|дизел|топлив", "燃油"),
    (r"садов|огород", "园艺"),
    (r"автомобил|авто\b", "汽车"),
    (r"баня|саун", "桑拿"),
    (r"кухон", "厨房"),
    (r"розов", "粉色"),
    (r"бел\w*", "白色"),
    (r"черн\w*", "黑色"),
    (r"сер\w*", "灰色"),
    (r"зелен\w*", "绿色"),
    (r"син\w*", "蓝色"),
    (r"коричнев", "棕色"),
    (r"желт\w*", "黄色"),
    (r"фиолет", "紫色"),
]

# 型号 / 规格 token：尺寸 (79 см)、功率 (2000 Вт)、容量 (7 л)、型号 (mzm-2026…)
SPEC_RE = re.compile(r"\b\d{1,4}\s*(?:см|мм|л|вт|метр|шт|яч|ден)\b|\b[A-Za-z]{2,}-\d{6,}\b", re.I)


def title_features(title):
    t = str(title or "").lower()
    feats = []
    for pat, zh in FEATURES:
        if re.search(pat, t):
            if zh not in feats:
                feats.append(zh)
        if len(feats) >= 4:
            break
    # 规格保留一个尺寸和一个功率/容量，避免检索词过长
    specs = []
    for m in SPEC_RE.findall(str(title or "")):
        s = re.sub(r"\s+", "", m)
        if s not in specs:
            specs.append(s)
        if len(specs) >= 2:
            break
    return feats + specs


def build(title, cat):
    cat_zh = str(cat or "").split("\n")[0].strip().split("/")[0].strip()
    parts = [cat_zh] if cat_zh else []
    for f in title_features(title):
        if f not in parts:
            parts.append(f)
    return " ".join(parts[:6])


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
    for i, (k, v) in enumerate(list(out.items())[:20], 1):
        print("%2d %s -> %s" % (i, k, v))


if __name__ == "__main__":
    main()
