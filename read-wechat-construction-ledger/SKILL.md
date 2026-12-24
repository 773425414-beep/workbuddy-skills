---
name: read-wechat-construction-ledger
display_name: 读取微信记录生成施工台账
display_name_en: WeChat Construction Ledger
description: "读取微信聊天记录中的施工日报，自动生成施工台账（Excel 多工作表）。适用于「整理微信施工日报」「生成施工台账」「每天自动做施工台账」「捕捉群消息生成台账」「读取微信记录做台账」等场景。支持 macOS 与 Windows，覆盖微信 4.x 本地 SQLCipher 数据库读取、日报结构化解析、工序级明细与项目级汇总、照片编号索引、每日定时生成。首次使用必须先向用户确认数据源（群聊/联系人名称）与项目清单，不得使用默认值代替。触发词：施工台账、施工日报、微信群日报、微信记录、工程量台账、每日台账。"
description_zh: "读取微信群聊或联系人中的施工日报，自动解析生成含 5 个工作表的 Excel 施工台账，覆盖工序明细、项目汇总与照片索引。首次使用会先向你确认要提取哪些会话与项目。"
description_en: "Reads construction daily reports from WeChat chats and generates a structured Excel ledger with five worksheets, covering process details, per-project summaries and a photo index. It asks which chats and projects to include before the first run."
examples_zh:
  - "整理微信群里的施工日报，生成近 7 天施工台账"
  - "每天晚上自动把群里的施工日报做成台账"
  - "把张三发给我的施工日报整理成 Excel 台账"
examples_en:
  - "Turn the construction daily reports in my WeChat group into a 7-day ledger"
  - "Automatically build a ledger from the group reports every night"
  - "Organize the daily reports a contact sends me into an Excel ledger"
version: 1.0.0
author: "刘君炫"
---

# 读取微信记录生成施工台账

把微信聊天记录里的施工日报（今日完成情况 / 明日施工计划 / 现场播报 / 施工照片）
自动解析成结构化 Excel 台账。支持 **macOS 与 Windows**。

## 能力边界

| 项 | 说明 |
|---|---|
| 读数据 | 微信 4.x 本地 SQLCipher 加密库，**只读**，不改写任何微信数据 |
| 微信状态 | **运行中即可读**（含 WAL 增量），无需退出微信 |
| 跨平台 | macOS（内存扫描 + LLDB hook）/ Windows（纯内存扫描） |
| 产物 | Excel 5 工作表，公式由表格引擎真实计算并带缓存值 |
| 数据源 | 群聊与联系人均可，可同时配置多个（上限 10 个） |

## 前置条件

1. 微信 4.x 已安装并**已登录**
2. `wx-cli` 已安装并完成一次取钥（`wx init`）
3. WorkBuddy 主进程运行中（Excel 生成依赖其表格引擎）
4. Node >= 20.6

未装 wx-cli 见 `references/setup-macos.md` 或 `references/setup-windows.md`。

---

## 首次使用：必须先向用户提问

本 Skill 的配置**完全依赖用户提供的业务信息**——提取哪些会话、包含哪些项目、
台账叫什么名字。这些信息**无法从环境中推断**。

> **硬性要求：不要替用户决定数据源或项目清单，不要用示例值静默跑一遍。**
> 群名、备注名、项目名对台账内容有决定性影响——猜错等于整份台账作废。
> 示例配置里的「施工日报群」「示例项目A」只是格式示范，**不是可用的默认值**。

### 必问的四项

| # | 问题 | 为什么必须问 | 候选来源 |
|---|---|---|---|
| 1 | 要提取**哪些群聊或联系人**的聊天记录？ | 决定台账覆盖范围，选错则内容全错 | `scripts/discover_sources.py` |
| 2 | 每个数据源包含**哪些项目**？各项目的**匹配关键词**？ | 归类靠关键词，漏配则大量记录落入「（未归类）」 | `scripts/suggest_projects.py` |
| 3 | 台账**标题**叫什么？ | 写入 Excel 标题行 | 直接问用户 |
| 4 | **统计窗口**多少天（滚动）？ | 决定扫描的日期范围 | 直接问用户，建议 7 |

### 第 1 问：数据源

先列出候选，**让用户自己选**：

```bash
python3 scripts/discover_sources.py --verify
```

| 参数 | 作用 |
|---|---|
| `--type group` / `private` / `all` | 限定会话类型 |
| `--keyword 施工` | 按名称过滤（子串匹配） |
| `--limit 200` | 扫描会话数上限（默认 100） |
| `--verify` | 逐个验证能否导出聊天记录（较慢，但能提前发现不可用的源） |
| `--no-summary` | 不输出消息摘要（避免在对话中泄露群内内容） |
| `--json` | 机器可读输出 |

向用户呈现时说明三点：

- 输出的 **`name` 字段**（备注名优先）才是配置里要填的名称，**不要自己拼群名**
- 标 `✗` 的源当前无法导出，提示用户到微信里给该群/联系人设置备注名后重试
- 折叠会话（公众号等）通常不用于台账

### 第 2 问：项目清单

对用户选定的**每一个**源，扫描近期消息识别候选项目名：

```bash
python3 scripts/suggest_projects.py "<源名称>" --days 30
```

结果按置信度分三档，**必须向用户逐项确认**：

| 置信度 | 识别来源 | 处理方式 |
|---|---|---|
| 高 | 段落标题，如「一、XX项目今日完成情况」 | 通常可直接采用，仍需用户确认 |
| 中 | 日报首行标题，如「XX工程施工日报」 | 需用户确认 |
| 低 | 正文后缀短语，如「XX桥」「XX标段」 | **必须人工甄别**，含噪音 |

脚本已过滤常见噪音（段落类别名、时间词、日期前缀、字段名），并会把低置信度候选
标注为「可能是 XXX 的片段」。但**低置信度候选仍需用户判断**，不要自动采用。

确认后，为每个项目补齐关键词：项目全称 + 群内实际写法（简称、标段号、常见错别字）。
关键词**顺序即优先级**，靠前的项目优先匹配。

### 第 3、4 问：标题与窗口

直接询问。窗口天数建议 7（滚动自然日，含当天）。

### 提问话术参考

> 我需要先确认几项信息才能生成台账：
>
> 1. **提取哪些会话？** 我列出了你的群聊与联系人（见下），请告诉我要用哪些。
>    标 ✗ 的当前无法导出，需要先在微信里设置备注名。
> 2. **每个会话包含哪些项目？** 我从近期消息中识别出这些候选项目名，
>    请确认哪些要纳入台账，并补充群内常用的简称。
> 3. **台账标题**叫什么？（例如「XX项目指挥部 · 施工台账总表」）
> 4. **统计窗口**多少天？（建议 7 天滚动）

### 交互式向导（可选）

用户在真实终端里操作时，可直接跑向导一次性收集以上四项：

```bash
python3 scripts/setup_wizard.py --out ./config
```

向导会依次询问数据源（多选）→ 验证可导出 → 逐源确认项目 → 标题与窗口，
最后写出 `ledger.config.json`。

注意：

- 多选**必须明确输入编号**，回车不会全选（源可能有上百个，全选等于误选）
- 源数量上限 10 个
- 非交互环境（无 stdin）会中止并提示改由 AI 助手逐项提问——**此时按上面四问手动收集**

---

## 配置文件

`ledger.config.json`（示例见 `ledger.config.example.json`）：

```json
{
  "ledger_title": "XX项目指挥部 · 施工台账总表",
  "window_days": 7,
  "sources": [
    {
      "name": "施工日报群",
      "kind": "group",
      "projects": {
        "示例项目A·桥梁工程": ["示例项目A", "项目A", "A标"],
        "示例项目B·路基工程": ["示例项目B", "项目B", "B标"]
      }
    },
    {
      "name": "张三",
      "kind": "private",
      "projects": {
        "示例项目C·涵闸工程": ["示例项目C", "项目C", "C标"]
      }
    }
  ]
}
```

| 字段 | 说明 |
|---|---|
| `sources[].name` | **必须与 `discover_sources.py` 输出的名称完全一致**（备注名优先） |
| `sources[].kind` | `group` / `private`，仅作标注 |
| `sources[].projects` | 项目全称 → 关键词数组，**顺序即优先级** |
| `window_days` | 滚动统计窗口天数 |
| `ledger_title` | Excel 标题 |

每个数据源生成**独立**台账文件；一个源解析出 0 条可归类记录时跳过该源，不生成空表。

兼容旧版单源格式（`group_remark` + 顶层 `projects`），但新配置统一用 `sources`。

---

## 日常运行

### 1. 健康检查

```bash
python3 scripts/check_health.py
```

退出码：`0` 健康 / `2` 密钥失效 / `3` 微信未运行 / `4` wx-cli 缺失 / `5` 其他。

微信版本变更只报**警告**不阻断——小版本更新未必重置密钥，是否真失效以
`wx doctor` 的 SQLCipher 校验为准。

### 2. 生成台账

```bash
python3 scripts/run_daily.py --config ledger.config.json --out ./台账输出
```

可选 `--days N` 覆盖 `window_days`；`--skip-health` 仅调试用。

### 3. 复核「（未归类）」占比

无法匹配任何项目关键词的记录会归入「**（未归类）**」，在明细表与汇总表中都单独成行
（保证 KPI 与明细行数三向一致）。

**首次跑完后主动检查这一行的占比**：若明显偏高，说明项目关键词覆盖不足，
应回到第 2 问，让用户补充群内实际写法（简称、错别字、标段号）后重跑。

---

## 产物结构

输出 `施工台账_YYYYMMDD_HHMMSS.xlsx`，5 个工作表：

| 工作表 | 内容 |
|---|---|
| 总表汇总 | KPI 区 + 各项目 COUNTIFS 统计 + 合计行 + 口径说明 |
| 工序明细 | 15 列：项目/日期/类别/工序/施工内容/桩号/计划量/实际量/累计量/设计量/单位/完成率/报送人/报送时间/**原文** |
| 项目日汇总 | 12 列：每项目每天一行，含完成摘要、计划摘要、人员/机械/材料、存在问题 |
| 资源投入 | 5 列：人员/机械/材料分类 |
| 照片索引 | 7 列：编号 `P{YYYYMMDD}-{local_id}`，可回微信定位原图 |

「原文」列保留微信原始文本，**任何一行都可逐条回溯核对**——这是台账可审计的关键。

照片固定只建**编号索引**，不导出图片文件（微信图片消息缺可关联的文本上下文，
无法可靠归集到具体项目）。用户若要求导出照片原图，需说明当前版本不支持。

字段口径与解析规则见 `references/ledger-schema.md`。

## 每日定时

WorkBuddy 自动化任务（**不能用系统 cron/launchd**，Excel 生成依赖 WorkBuddy 表格引擎）：

- 建议 **22:30** 或更晚。施工日报报送集中在 19–22 时，21:00 触发会漏掉尾批日报
- 任务提示词里要求：失败不重试超过 1 次，直接汇报原因
- 每次运行前先跑 `check_health.py`，异常时按下方处置顺序汇报，不要静默失败

## 故障排查

| 现象 | 原因 | 处置 |
|---|---|---|
| `找不到联系人` | 用了群名而非备注名 | 用 `discover_sources.py` 查到的 `name` 原样填入 |
| `密钥不匹配` / `file is not a database` | 微信重装或大版本更新，DB 密钥已变 | 重跑取钥（macOS 重跑提取脚本 / Windows 管理员 `wx init`） |
| `微信版本已变更` 警告 | 微信升级过 | 先看 `wx doctor`：通过则继续，未通过则重新取钥 |
| `表格引擎未运行` | WorkBuddy 未启动 | 打开 WorkBuddy 后重跑 |
| `导出结果为空` | 微信未登录，或该期间该源无消息 | 登录微信 / 确认日期范围 |
| 「（未归类）」占比过高 | 项目关键词覆盖不足 | 回到第 2 问，补充群内实际写法 |
| 数量列大量空白 | 原始日报只写文字不写工程量 | 属数据源问题，非解析缺陷；推动群内按固定格式报送 |

**微信异常时的处置顺序**：先确认微信能正常登录 → 重装微信（如闪退/无法登录）→ 重跑取钥脚本。

## 硬约束

1. **只读**——任何环节都不得写微信数据目录
2. `wx history` **必须用 `discover_sources.py` 输出的名称**（备注名优先）
3. Windows 取钥需**管理员 PowerShell**；macOS 需本机 GUI 终端 + `sudo`
4. 不得为取钥而关闭 SIP 或重签原版微信（会打乱 TCC 权限、公众号与截图可能异常）
5. 中间文件写入输出目录的 `.work/`，不污染 Skill 目录
6. **不要替用户决定数据源与项目清单**——必须先提问确认（见「首次使用」）
7. 不要把真实群名、人名、项目名硬编码进脚本；一律走配置文件

## 脚本清单

| 文件 | 职责 |
|---|---|
| `scripts/discover_sources.py` | 列出可用群聊/联系人，可选逐个验证能否导出 |
| `scripts/suggest_projects.py` | 从近期消息识别候选项目名（三档置信度 + 噪音过滤 + 片段检测） |
| `scripts/setup_wizard.py` | 交互式配置向导，生成 `ledger.config.json` |
| `scripts/check_health.py` | 跨平台健康检查：微信版本/进程/密钥/wx doctor |
| `scripts/run_daily.py` | 总控：健康检查 → 逐源导出 → 解析 → 生成 → 清理 |
| `scripts/parse_daily.py` | 日报解析器：项目归类、段落识别、桩号与工程量提取 |
| `scripts/build_materials.py` | 素材构建：产出 5 个 JSON |
| `scripts/ledger.spec.mjs` | Excel 声明式构建 spec（环境变量驱动，无硬编码路径） |
