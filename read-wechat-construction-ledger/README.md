# 读取微信记录生成施工台账

读取微信聊天记录中的施工日报，自动生成结构化施工台账（Excel 多工作表）。
支持 **macOS 与 Windows**。

- 技能标识（`name`）：`read-wechat-construction-ledger`
- 版本：`1.3.0`
- 市场展示名（`display_name`）：读取微信记录生成施工台账
- 数据源：微信群聊 / 联系人，可同时配置多个（上限 10 个）
- 产物：6 个工作表（总表汇总 / 工序明细 / 项目日汇总 / 资源投入 / 照片索引 / 文件附件）
- 特点：**只读**微信数据，微信运行中即可读取；每行保留原文，可逐条回溯核对；
  **读取群内发送的文件附件内容**（PDF / Word / Excel 的正文与表格）；
  **标出未落盘文件的服务端过期倒计时**（微信 14 天后删除）

## 目录结构

```
read-wechat-construction-ledger/
├── SKILL.md                      技能入口：能力边界、首次使用提问清单、运行与排障
├── README.md                     本文件
├── LICENSE                       MIT 许可
├── ledger.config.example.json    配置示例（不含任何真实业务信息）
├── references/
│   ├── setup-macos.md            macOS 安装 wx-cli 与取钥（含多源回退）
│   ├── setup-windows.md          Windows 安装 wx-cli 与取钥（含多源回退）
│   └── ledger-schema.md          台账字段口径与解析规则
└── scripts/
    ├── _wxio.py                  跨平台命令执行层（规避 wx-daemon 管道挂起 + 统一编码）
    ├── discover_sources.py       列出可用群聊/联系人，可验证能否导出
    ├── suggest_projects.py       从近期消息识别候选项目名（三档置信度）
    ├── setup_wizard.py           交互式配置向导，生成 ledger.config.json
    ├── check_health.py           健康检查：wx-cli 版本/微信版本/进程/密钥/wx doctor
    ├── run_daily.py              总控：健康检查 → 逐源导出 → 解析 → 生成 → 清理
    ├── parse_daily.py            日报解析器：项目归类、段落识别、桩号与工程量提取
    ├── build_materials.py        素材构建：产出 5 个 JSON + 解析自检告警
    ├── attachments.py            文件附件：定位 msg/file → 三级匹配 → 解析正文与表格
    ├── wx_db.py                  本地数据库直读层：解密 SQLCipher → 跨分片定位会话表 → 取文件元数据
    ├── fetch_files.py            未落盘文件：清单 + 过期倒计时 → 尝试下载 → 手动引导
    ├── build_xlsx.py             Excel 构建器（openpyxl 直写 + 公式缓存值注入）
    └── ledger.spec.mjs           旧版 Excel spec（仅作参考，v1.1.0 起不再调用）
```

## 安装

把整个目录复制到 WorkBuddy 的用户级技能目录，重启 WorkBuddy 会话即可识别。

**macOS / Linux**

```bash
cp -R read-wechat-construction-ledger ~/.workbuddy/skills/
```

**Windows（PowerShell）**

```powershell
Copy-Item -Recurse read-wechat-construction-ledger "$env:USERPROFILE\.workbuddy\skills\"
```

## 依赖

| 依赖 | 说明 |
|---|---|
| 微信 4.x | 已安装并已登录 |
| wx-cli | **>= 0.6.0**，已安装并完成一次取钥（`wx init`），详见 `references/setup-*.md` |
| Python | 3.9+ |
| openpyxl | Excel 直写的唯一依赖：`python3 -m pip install openpyxl` |
| pycryptodome、zstandard | **可选**，仅「未落盘文件过期倒计时」需要：`python3 -m pip install pycryptodome zstandard`。缺失时该功能静默降级，不影响台账生成 |

> **未落盘文件下载的已知限制**：微信 CDN 下载需要客户端登录态票据，脚本无法构造
> （实测返回 404 / 403）。`fetch_files.py` 会尝试一次，失败后给出
> 「在微信里点开哪个文件」的清单与剩余天数——**不要期待脚本能直接下载成功**。

> **v1.1.0 起不再需要** Node、WorkBuddy 表格引擎与 `buildxlsx.mjs`。
> 表格引擎仅用于可选的公式重算，不可用时自动改用内置计算。

> ⚠ 主仓库 `botiverse/wx-cli` **已转 private**，原安装命令 404。
> 安装文档已改用公开镜像 `jackwener/wx-cli-again` 并给出多源回退顺序。

## 首次使用：需要你提供的信息

本 Skill **不会替你决定**提取哪些会话、包含哪些项目——这两项对台账内容有决定性影响。
首次使用时它会主动提问，你也可以自己跑脚本拿候选：

| # | 必填项 | 获取候选 |
|---|---|---|
| 1 | 提取哪些群聊 / 联系人的聊天记录 | `python3 scripts/discover_sources.py --verify` |
| 2 | 每个数据源包含哪些项目、匹配关键词 | `python3 scripts/suggest_projects.py "<源名称>" --days 30` |
| 3 | 台账标题 | 自行填写 |
| 4 | 统计窗口天数（滚动） | 自行填写，建议 7 |

也可以在真实终端里跑交互式向导一次性收集：

```bash
python3 scripts/setup_wizard.py --out ./config
```

向导多选**必须明确输入编号**，回车不会全选；非交互环境会中止并提示改由 AI 助手逐项提问。

## 运行

```bash
# 1. 健康检查（退出码 0 健康 / 2 密钥失效 / 3 微信未运行 / 4 wx-cli 缺失或过旧 / 5 其他）
python3 scripts/check_health.py

# 2. 生成台账
python3 scripts/run_daily.py --config ledger.config.json --out ./台账输出

# 3. 只看归类分布、不生成 Excel（调关键词时用）
python3 scripts/run_daily.py --config ledger.config.json --out ./台账输出 --dry-run
```

可选 `--days N` 覆盖配置里的窗口天数。

跑完后留意三处：

- 总表里的「**（未归类）**」行：占比偏高说明项目关键词覆盖不足，
  补充群内实际写法（简称、标段号、常见错别字）后重跑即可
- **解析自检告警**：某条日报的正文条目数明显多于解析出的条数，需核对「原文」列
- **「本期无记录」提示**：配置了但本期无记录的项目，是真的没有数据而非漏数据

## 每日定时

用 WorkBuddy 自动化任务（**不能用系统 cron / launchd**，需 wx-cli 与微信进程协同）。
建议设在 **22:30** 或更晚——施工日报报送集中在 19–22 时，过早触发会漏掉尾批日报。

自动化提示词应要求：先跑 `check_health.py`、失败不重试超过 1 次、
区分「密钥失效 / 微信未运行 / 无消息」三类原因。

## 注意事项

- 仓库内配置均为**示例**，不含任何真实业务信息；真实配置 `ledger.config.json` 已在 `.gitignore` 中排除
- 脚本内不含硬编码的群名、人名、项目名，全部走配置文件
- 照片固定只建**编号索引**（`P{YYYYMMDD}-{local_id}`），不导出图片原图
- **文件附件**读取的是 `<wxid>/msg/file/YYYY-MM/` 下的明文文件，全程只读：
  不移动、不重命名、不删除、不解压。压缩包只列清单，DWG / EXE 等只建索引
- 附件匹配是**模糊的**——微信会改文件名（加 `【报告单】` 前缀、`(1)/(3)` 后缀），
  落盘月份也可能与消息月份错位。引用附件内容前先看「匹配级别」列：
  只有 `L1-精确` 可直接引用，`L2-包含` / `L3-时间窗口` 必须人工核对「本地路径」
- 扫描件 PDF 没有文本层，解析状态是「成功」但内容为空，`解析备注` 会标注需 OCR
- 解析附件的 `pypdf` / `python-docx` / `xlrd` 是**可选依赖**，缺失只降级不阻断
- 数量列（计划量/实际量/设计量）填充率取决于原始日报是否写了工程量，属数据源问题；
  总表说明区会自动写入实际填充率，可据此推动群内按固定格式报送

## 版本记录

| 版本 | 变更 |
|---|---|
| 1.3.0 | 新增未落盘文件发现与下载（`wx_db.py` 本地数据库直读 + `fetch_files.py`）：跨 `message_N.db` 分片合并读取文件消息元数据，给出服务端过期倒计时（14 天）；尝试 CDN 直取（**当前不可用**，需登录态票据），失败则引导手动打开；附件表扩到 15 列，新增「服务端剩余天数」；`run_daily.py` 新增 `--fetch-files` / `--fetch-download`（下载须与报告开关同时给出）；SKILL.md 新增「第 5 问：是否需要下载」与「不得绕过微信鉴权」硬约束 |
| 1.2.0 | 新增文件附件内容解析（`attachments.py` + 第 6 个工作表「文件附件」）：三级模糊匹配 + 按扩展名解析 PDF / Word / Excel 正文与表格 + 施工关键行筛选；扫描件无文本层显式标注；解析依赖改为可选；修复空表 KPI 倒置区间 |
| 1.1.0 | Windows 首次实机部署反馈整改：新增 `_wxio.py` 与 `build_xlsx.py`（去 `buildxlsx.mjs` 硬依赖）；健康检查不再因版本读不到而误判、doctor 改关键项判定、新增 wx-cli 版本探测；修复日报整段丢失与施工内容被清空两类解析缺陷；安装文档改多源回退；新增 `--dry-run` 与解析自检告警 |
| 1.0.0 | 首次发布 |
