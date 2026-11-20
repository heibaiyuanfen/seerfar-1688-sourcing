# Seerfar OZON 商品表 → 1688 货源识别与成本回填

把 seerfar 导出的 OZON 品类表，用 **1688「以图搜款」** 找同款货源，回填拿货价、国内运费、成本合计与双方图片，输出一份供人工终审的 Excel。

- 主体是**浏览器自动化 + DOM 规则解析**（Playwright 驱动本机 Chrome），不是让大模型猜价格。
- 同款图像相似度由 **1688 平台自己的以图搜款算法**完成；价格、运费、起批量、供应商、offerId 均为页面原值。
- 成本 = 拿货价 + 国内运费；页面未标运费时写「待补」，**不做估算**。
- 不改动源表，另存新 xlsx；**源表原有列全部保留**（不同批次导出列数可能不同，脚本按 `max_column` 自动接在末尾），右侧新增 14 列，OZON 高清图与货源主图嵌入单元格。
- 词典、置信度、复核列定位均与品类无关，可直接换任何一批 seerfar 表运行。

## 快速开始（3 步）

```bash
# 1. 装依赖
python -m pip install -r requirements.txt

# 2. 复制配置模板并填写本机路径
cp config.example.json config.local.json
#    编辑 config.local.json：至少填 src_xlsx（源表绝对路径）

# 3. 自检 + 登录 + 试跑
python check_env.py
python login_1688.py          # 弹出 Chrome，扫码登录一次，保存会话
LIMIT=30 python batch_run.py  # 先跑 30 条验质量
LIMIT=200 python batch_run.py # 全表；结果增量写 results.json，中断可续跑

# 全表跑完后做二次质检
python post_audit.py          # 生成「重点复核清单.xlsx」
```

> `check_env.py` 是纯只读检查，不访问网络、不启动浏览器、不修改表格。跑主脚本前先执行它。

### 多表切换（同一目录跑不同批次）

`SEERFAR_CONFIG` 可指向另一份 json，整体切换源表 / 输出 / 缓存，互不污染：

```bash
SEERFAR_CONFIG="D:/脚本/config.shop3149205.json" python check_env.py
SEERFAR_CONFIG="D:/脚本/config.shop3149205.json" LIMIT=128 python batch_run.py
# 等价的一键入口（避免 Windows 批处理的中文路径编码问题）
python run_new.py 5      # 不指定配置时用默认档跑 5 条样本
SEERFAR_CONFIG="D:/脚本/config.shop3149205.json" python run_new.py 128   # 指定配置跑全表
```

每批建议给独立的 `results` 与 `imgdir`，避免不同 SKU 的结果混在一个缓存里。`state`（登录态）可共用。`run_new.py` 用 `setdefault` 读取 `SEERFAR_CONFIG`，外部已设置时不会被覆盖。

### 车型件 / 强型号批次：先建检索词映射

混杂品类表用通用 `gen_kw()` 即可；重卡配件这类**车型、OEM 零件号、左右侧决定是不是同款**的批次，建议先跑 `build_keywords.py` 生成映射（输出到配置里 `keywords_json` 指向的路径），把车型、零件号、方位写进检索词，`batch_run.py` 会优先用它：

```bash
SEERFAR_CONFIG="D:/脚本/config.mybatch.json" python build_keywords.py   # 生成 SKU -> 中文词
SEERFAR_CONFIG="D:/脚本/config.mybatch.json" python run_new.py 5        # 先跑 5 条验链路
SEERFAR_CONFIG="D:/脚本/config.mybatch.json" python make_sample.py 5    # 固化样本待审
SEERFAR_CONFIG="D:/脚本/config.mybatch.json" python run_new.py 86       # 全表（断点续跑）
SEERFAR_CONFIG="D:/脚本/config.mybatch.json" python post_audit.py       # 重点复核清单
SEERFAR_CONFIG="D:/脚本/config.mybatch.json" python make_visual.py 20   # 目视核对长图
```

`config.mybatch.json` 属于本机批次配置，已被 `.gitignore` 排除，不会进版本库。个别 SKU 因页面点击超时会写入 `results` 的空结果，全表跑完后把这些键从 `results` 里删掉、用相同命令再跑一次即可只补跑失败项。

> **同图复用**：同款不同 SKU 共用同一张 OZON 主图时，脚本按图片 MD5 复用图搜结果（输入相同则结果必然相同），并在备注里标注来源 SKU。重复款多的店铺表能显著缩短耗时，且不会改变匹配结果。

> **品牌词保留**：`gen_kw` 会优先把标题里的拉丁品牌/型号词（如 `Moleskine`、`ZHEXUANSP`）放进中文检索词，再拼品类词，便于 1688 检索与置信度计分。

> **候选重排**：图搜 Top1 把套装配件或外观相近品当主体时，`pick_best` 会在 Top6 内按「中文词元命中 + 跨品类词扣分 + 原始排序先验」保守改选同类候选；只有领先足够大且选中项有正向品类命中才改，并在备注写明「已改选候选 N」。候选池里确实没有同类时保留原 Top1 并标低置信，不会硬换。

## 排障：图搜结果页等不到商品卡

症状：主脚本一开始就在 `wait_for_selector("div.searchOfferWrapper--St2OXxYo")` 超时，5 条样本也全崩。

`AIR_URL` 里的 `imageId` 是首次调试时写死的固定值，**有时效**；过期后打开的是「空空如也」的空结果页，自然没有商品卡。这**不是登录失效、不是风控、也不是页面改版**——关键词搜索页通常仍正常。主流程现在只等「上传控件」`input[type=file].image-file-reader-wrapper` 就绪，真正的结果由 `search_one()` 上传当前 SKU 的真实图片后产生（imageId 会自动刷新）。

按顺序自查：

```bash
# 1. 只读 dump 图搜结果页：看是否有滑块/空结果/商品卡 class 是否变化
SEERFAR_CONFIG="D:/脚本/config.mybatch.json" python probe_air_page.py
# 2. 只读单条实测：上传一张真实图片，确认能返回商品卡（正常应 > 0）
SEERFAR_CONFIG="D:/脚本/config.mybatch.json" python probe_air_upload.py
# 3. 若登录态确实失效，才有必要重登（有头 Chrome 扫码，最多等 5 分钟）
SEERFAR_CONFIG="D:/脚本/config.mybatch.json" python login_1688.py
```

判断依据：`probe_air_page.py` 输出里 `FLAGS` 的「滑块/验证」为 False、正文出现「空空如也」→ 就是 imageId 过期；`probe_air_upload.py` 上传后 `CARDS after upload` > 0 → 选择器与登录态都没问题，无需改解析逻辑。登录态是否过期可查 `1688_storage_state.json` 里 `cookie2` / `unb` / `skt` / `tracknick` 等凭证（`_m_h5_tk` / `xlly_s` 这类短效 token 过期属正常，页面 JS 会自动刷新）。

## 配置

优先级：**环境变量 > `config.local.json` > 通用默认值**。`config.local.json` 已被 `.gitignore` 排除，**不要提交**。

| config.local.json 键 | 环境变量 | 含义 | 默认值 |
|---|---|---|---|
| `src_xlsx` | `SEERFAR_SRC_XLSX` | seerfar 导出的源 xlsx（**必填**） | 空 |
| `out_dir` | `SEERFAR_OUT_DIR` | 交付 xlsx 输出目录 | 源表所在目录 |
| `chrome` | `CHROME_PATH` | Chrome/Edge 可执行文件 | 自动探测常见安装位置 |
| `state` | `STATE_1688` | 1688 登录态 JSON | 脚本目录 |
| `profile` | `CHROME_PROFILE` | 登录用 Chrome 配置目录 | 脚本目录 |
| `results` | `SEERFAR_RESULTS` | 增量抓取结果 | 脚本目录 `results.json` |
| `imgdir` | `SEERFAR_IMGDIR` | 图片缓存目录 | 脚本目录 `sample_images/` |
| `dst_full` / `audit_dst` | `SEERFAR_DST_FULL` / `SEERFAR_AUDIT_DST` | 交付表 / 复核清单文件名 | 按源表文件名自动派生 |
| `keywords_json` | `SEERFAR_KEYWORDS_JSON` | 可选：`SKU -> 中文检索词` 人工校准表 | 空（全部自动生成） |
| `category_terms` | `SEERFAR_CATEGORY_TERMS` | 可选：额外的同款特征词，参与置信度计分 | 空 |
| `off_category` | `SEERFAR_OFF_CATEGORY` | 可选：本批次专属跨品类词，**追加**到通用词表（不覆盖） | 通用词表 |
| `notes_extra` | — | 可选：追加到每行备注的提示（如品牌商品风险提示） | 空 |
| — | `SEERFAR_CONFIG` | 指向另一份配置 json（多表切换） | `config.local.json` |
| — | `LIMIT` | 本批处理条数 | `30` |

把 `state` / `results` / `imgdir` 指向已有缓存，可以直接断点续跑，不必重新登录或重下图片。

## 脚本清单

**核心链路（日常只用这几个）**

| 脚本 | 作用 |
|---|---|
| `config.py` | 集中配置，所有脚本从这里取路径 |
| `run_new.py` | 新批次一键入口（设好 `SEERFAR_CONFIG` 再跑 `batch_run.py`） |
| `check_env.py` | 只读环境自检 |
| `login_1688.py` | 有头 Chrome 等扫码登录，保存 `storage_state` |
| `batch_run.py` | **主脚本**：以图搜款 → 抓候选 → 生成全表 xlsx |
| `build_keywords.py` | 按「中文类目 + 俄文标题」生成本批 `SKU -> 中文检索词` 映射（车型件/强型号批次建议先跑） |
| `build_keywords_goods.py` | 杂货店铺专用：直接以源表中文类目名为核心词 + 标题规格词生成映射（类目列本身是中文名时更准） |
| `make_sample.py` | 从全表截出前 N 条**真实抓取结果**，生成 `_样本5条_待审.xlsx` |
| `post_audit.py` | 全表质检，产出分级「重点复核清单」 |
| `report_batch.py` | 交付表速览：成本/置信度/待补/改选/跨品类统计（只读） |
| `check_vehicle_fit.py` | 车型件专用质检：比对检索词里的车型/型号/OEM 与 1688 标题，产出「车型核对清单」 |
| `make_visual.py` | 把 OZON 主图与 1688 Top1 主图并排拼成分页长图，供目视终审 |
| `export_context.py` | 可选：导出对话上下文包（需另配 `export_*` 项） |

**一次性探测脚本（保留作技术记录，日常无需运行）**

`inspect_xlsx.py`、`test_network.py`、`probe_1688.py`、`browser_probe.py`、`build_sample.py`、`build_full_sample.py`、`restore_sample.py`、`probe_logged.py`、`image_search.py`、`probe_cards.py`、`probe_captcha.py`、`pass_captcha.py`、`probe_air_direct.py`、`test_air_reupload.py`。

其中 `probe_air_direct.py` / `test_air_reupload.py` 记录了**绕过滑块验证的关键发现**：`s.1688.com` 搜索页会触发风控，但 `air.1688.com` 的图搜结果页不受影响，且可在结果页内换图上传刷新结果——批量链路即建立在此之上。

## 已知限制

- **DOM 脆弱**：卡片类名 `searchOfferWrapper--St2OXxYo`、主图 `mainImg--KwnHnbbk` 带构建 hash，1688 改版后需重调 `batch_run.py` 里的 `PARSE_CARDS` 与选择器。
- **同款判定有假阳性**：置信度是「中文词元重合 + 图搜候选一致性 + 跨品类词降级」的启发式规则，**不是视觉二次校验**。实测早期版本 200 条里 58 行 Top1 明显跨品类、其中 18 行被误判为「高」。**置信度不能单独作为终审依据**，务必配合 `post_audit.py` 的清单人工复核。混杂品类表尤其要目视核对：图搜容易把套装配件或外观相近品当成主体。
- **品牌商品 ≠ 同品牌货源**：Moleskine / Paperblanks 等品牌商品在 1688 图搜通常返回外观相近的通用款或仿款，属于「同类货源」而非品牌正品；成本仅供比价参考，终审须确认品牌与授权。
- **车型专用件看的是型号而非外观**：重卡配件（陕汽德龙 / 解放 / 豪沃 / 汕德卡）里，同为一块镜壳或翘板开关，X6000 与 M3000S、左侧与右侧、7 针与 5 针插头都不能互换。图搜常返回外形相近的其它车型件，必须核对 OEM 号、左右侧与插头针数。
- **1688 标价**常是单件/引流规格价（如 ¥0.17），不等于整套拿货价，需核对起批规格。
- 风控策略可能变化；脚本已内置失败重置页面与 2.5 秒间隔，仍建议分批慢跑。

## 安全与合规

- `1688_storage_state.json` 含登录 Cookie，属于**凭证**，已由 `.gitignore` 排除，**不要提交、不要外传**。
- 源表、交付表、`results.json`、图片缓存均为业务数据，同样已排除。
- 本仓库包含针对 1688 页面结构的抓取与风控规避逻辑，以及少量 1688 商品 ID／价格样例（见 `restore_sample.py`）。**本仓库按公开仓库发布**，上述内容会随之公开，请确认平台条款与公司数据外发合规要求；如日后需要限制访问，可在 GitHub 仓库设置中改为私有。

## 输出列（接在源表最后一列之后新增 14 列）

`OZON高清主图` · `中文检索关键词` · `1688搜索直达` · `货源链接` · `货源商品标题` · `拿货价(¥)` · `起批量` · `国内运费(¥)` · `成本合计(¥)` · `货源主图` · `匹配依据` · `置信度` · `审核状态` · `备注`

每行还附 3 个备选候选（含 offerId 与价格）、供应商、引流价提示；审核状态统一「待确认」。
