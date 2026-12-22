# -*- coding: utf-8 -*-
"""集中配置。

优先级：环境变量 > config.local.json > 内置通用默认值。
config.local.json 保存本机实际路径，已被 .gitignore 排除，**不要提交**。

所有脚本通过 `from config import *` 读取这些常量，便于整体迁移到任意目录。
"""
import json
import os

BASE = os.path.dirname(os.path.abspath(__file__))
LOCAL_CFG = os.path.join(BASE, "config.local.json")
# 多表并存：用 SEERFAR_CONFIG 指向另一份 json 即可整体切换，默认仍读 config.local.json
CFG_PATH = os.environ.get("SEERFAR_CONFIG") or LOCAL_CFG

_cfg = {}
if os.path.exists(CFG_PATH):
    with open(CFG_PATH, "r", encoding="utf-8") as _f:
        _cfg = json.load(_f)


def get(key, env, default=""):
    """环境变量优先，其次本机配置文件，最后通用默认值。"""
    return os.environ.get(env) or _cfg.get(key) or default


def _find_chrome():
    candidates = [
        get("chrome", "CHROME_PATH", ""),
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return candidates[1]


# ---- 输入：seerfar 导出的 OZON 商品表（必填，在 config.local.json 或环境变量中配置）----
SRC = get("src_xlsx", "SEERFAR_SRC_XLSX", "")

# ---- 输出目录：默认与源表同目录；源表未配置时落到脚本目录 ----
OUT_DIR = get("out_dir", "SEERFAR_OUT_DIR", "") or (os.path.dirname(SRC) if SRC else BASE)


def _out(name):
    return os.path.join(OUT_DIR, name)


def _stem_name(suffix):
    """按源表文件名派生输出名，避免把上一批的品类名写死在结果文件里。"""
    stem = os.path.splitext(os.path.basename(SRC))[0] if SRC else "Seerfar"
    return _out(stem + suffix)


DST_FULL = get("dst_full", "SEERFAR_DST_FULL", _stem_name("_已补全.xlsx"))
DST_SAMPLE_FULL = get("dst_sample_full", "SEERFAR_DST_SAMPLE_FULL",
                      _stem_name("_样本5条_完整版.xlsx"))
DST_SAMPLE_SKELETON = get("dst_sample_skeleton", "SEERFAR_DST_SAMPLE_SKELETON",
                          _stem_name("_样本5条_待审.xlsx"))
AUDIT_SRC = get("audit_src", "SEERFAR_AUDIT_SRC", DST_FULL)
AUDIT_DST = get("audit_dst", "SEERFAR_AUDIT_DST", _stem_name("_重点复核清单.xlsx"))

# ---- 运行期数据（默认放在脚本目录，可用配置指向已有缓存以断点续跑）----
CHROME = _find_chrome()
STATE = get("state", "STATE_1688", os.path.join(BASE, "1688_storage_state.json"))
PROFILE = get("profile", "CHROME_PROFILE", os.path.join(BASE, "chrome_profile_1688"))
RESULTS = get("results", "SEERFAR_RESULTS", os.path.join(BASE, "results.json"))
IMGDIR = get("imgdir", "SEERFAR_IMGDIR", os.path.join(BASE, "sample_images"))
OUT = IMGDIR
FULL_IMG = os.path.join(IMGDIR, "ozon_full.png")
LOGIN_HINT = os.path.join(BASE, "1688_login_window.png")

# ---- 批量条数 ----
LIMIT = int(os.environ.get("LIMIT", "30"))


# ---- 品类相关（按批次覆盖，避免把某一批的品类名写死）----
def _terms(key, env):
    v = os.environ.get(env)
    if v:
        return [x.strip() for x in v.split(",") if x.strip()]
    return _cfg.get(key) or []


# 命中即视为同款特征，用于置信度计分；留空则由脚本按中文检索词自动取词元
CATEGORY_TERMS = _terms("category_terms", "SEERFAR_CATEGORY_TERMS")
# 通用跨品类词：1688 图搜把配件/日用品当成主体时的典型信号
DEFAULT_OFF_CATEGORY = [
    "油画", "画笔", "丙烯", "颜料", "化妆刷", "散粉刷", "腮红", "眼线", "美术", "绘画", "油漆刷",
    "牙刷", "牙缝刷", "牙间刷", "电动牙刷", "奶瓶", "婴儿", "磨牙", "棉签", "无尘净化",
    "花洒", "淋浴", "莲蓬", "浴室", "瓷砖", "灶台", "燃气灶", "锅", "杯盖", "保温杯", "吸管刷", "水杯",
    "服装", "裤夹", "裤架", "瑜伽", "按摩", "助听器", "3d打印", "热端", "榴莲", "穴位",
    "手机壳", "保护套", "贴纸", "数据线", "充电线", "摇杆帽", "硅胶套", "华强北",
    "拖把", "抹布", "浴巾", "尘袋", "滤网", "扫地机器人", "咖啡机", "榨汁机", "摇摇杯",
]
# 配置里的 off_category 作为本批次专属词「追加」到通用词表，不覆盖；
# off_category_remove 可按批次从通用词表里剔除会造成误报的词（如儿童吸管杯批的「婴儿」「水杯」）
OFF_CATEGORY = [
    w for w in dict.fromkeys(
        DEFAULT_OFF_CATEGORY + _terms("off_category", "SEERFAR_OFF_CATEGORY"))
    if w not in set(_terms("off_category_remove", "SEERFAR_OFF_CATEGORY_REMOVE"))
]
# 可选的「SKU -> 中文检索词」映射 json（人工校准过的词条优先）
KEYWORDS_JSON = get("keywords_json", "SEERFAR_KEYWORDS_JSON", "")
# 本批次附加到每行备注的提示（如品牌商品风险提示）
NOTES_EXTRA = _cfg.get("notes_extra") or []

# ---- 仅 export_context.py 使用（可选工具）----
EXPORT_OUT = get("export_out", "EXPORT_OUT", "")
EXPORT_JSONL = get("export_jsonl", "EXPORT_JSONL", "")
EXPORT_ZIP = get("export_zip", "EXPORT_ZIP", "")

__all__ = [
    "BASE", "SRC", "OUT_DIR", "DST_FULL", "DST_SAMPLE_FULL", "DST_SAMPLE_SKELETON",
    "AUDIT_SRC", "AUDIT_DST", "CHROME", "STATE", "PROFILE", "RESULTS", "IMGDIR",
    "OUT", "FULL_IMG", "LOGIN_HINT", "LIMIT", "EXPORT_OUT", "EXPORT_JSONL", "EXPORT_ZIP",
    "CFG_PATH", "CATEGORY_TERMS", "OFF_CATEGORY", "KEYWORDS_JSON", "NOTES_EXTRA",
]
