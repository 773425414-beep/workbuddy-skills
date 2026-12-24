# 读取微信记录生成施工台账

读取微信聊天记录中的施工日报，自动生成结构化施工台账（Excel 多工作表）。
支持 **macOS 与 Windows**。

- 技能标识（`name`）：`read-wechat-construction-ledger`
- 市场展示名（`display_name`）：读取微信记录生成施工台账
- 数据源：微信群聊 / 联系人，可同时配置多个（上限 10 个）
- 产物：5 个工作表（总表汇总 / 工序明细 / 项目日汇总 / 资源投入 / 照片索引）
- 特点：**只读**微信数据，微信运行中即可读取；每行保留原文，可逐条回溯核对

## 目录结构

```
read-wechat-construction-ledger/
├── SKILL.md                      技能入口：能力边界、数据与安全、首次使用提问清单、运行与排障
├── README.md                     本文件
├── LICENSE                       MIT 许可
├── .gitignore                    排除真实配置与中间文件
├── ledger.config.example.json    配置示例（不含任何真实业务信息）
├── references/
│   ├── setup-macos.md            macOS 环境准备（手动安装 wx-cli）
│   ├── setup-windows.md          Windows 环境准备（手动安装 wx-cli）
│   └── ledger-schema.md          台账字段口径与解析规则
└── scripts/
    ├── discover_sources.py       列出可用群聊/联系人，可验证能否导出
    ├── suggest_projects.py       从近期消息识别候选项目名（三档置信度）
    ├── setup_wizard.py           交互式配置向导，生成 ledger.config.json
    ├── check_health.py           跨平台健康检查：微信版本/进程/wx-cli 初始化状态/wx doctor
    ├── run_daily.py              总控：健康检查 → 逐源导出 → 解析 → 生成 → 清理
    ├── parse_daily.py            日报解析器：项目归类、段落识别、桩号与工程量提取
    ├── build_materials.py        素材构建：产出 5 个 JSON
    └── ledger.spec.mjs           Excel 声明式构建 spec（环境变量驱动）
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
| wx-cli | 已安装并**已完成一次初始化**，详见 `references/setup-*.md`（须手动安装并校验） |
| WorkBuddy | 主进程运行中（Excel 生成依赖其表格引擎） |
| Node | >= 20.6 |
| Python | 3.8+ |

## 数据与安全

| 项 | 承诺 |
|---|---|
| 网络 | **不发起任何网络请求**，只调用本机 `wx` 命令与本机表格引擎 |
| 上传 | **不上传、不外发**任何聊天内容，产物只写入你指定的本地目录 |
| 读权限 | **只读**，不写、不改、不删微信数据目录里的任何文件 |
| 读范围 | 只读取你在配置里**明确指定**的会话，不扫描其他聊天 |
| 账号 | 只处理**本机已登录账号**的数据 |
| 审计 | 工序明细表保留「原文」列，每行可回溯到原始微信消息 |

本仓库**不含任何安装脚本**，不会自动下载或执行外部程序。`wx-cli` 是独立的第三方
开源工具，安装前请自行阅读其源码与文档，**手动下载并校验 SHA256**，
不要使用任何「下载后直接执行」的一键安装写法。

请确认你有权处理这些聊天记录；台账会包含报送人姓名与原文，对外分享前请先脱敏。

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

### 配置文件

台账的一切业务信息都在 `ledger.config.json` 里。仓库只提供**示例**，
不含任何真实业务信息，需要你自己建一份：

```bash
cp ledger.config.example.json ledger.config.json
```

然后按上面四项填好。字段说明见 `SKILL.md` 的「配置文件」章节。
`ledger.config.json` 已在 `.gitignore` 中排除，不会被误提交。

## 运行

```bash
# 1. 健康检查（退出码 0 健康 / 2 数据链路失效或未初始化 / 3 微信未运行 / 4 wx-cli 缺失 / 5 其他）
python3 scripts/check_health.py

# 2. 生成台账
python3 scripts/run_daily.py --config ledger.config.json --out ./台账输出
```

可选 `--days N` 覆盖配置里的窗口天数。

跑完后留意总表里的「**（未归类）**」行：占比偏高说明项目关键词覆盖不足，
补充群内实际写法（简称、标段号、常见错别字）后重跑即可。

## 每日定时

用 WorkBuddy 自动化任务（**不能用系统 cron / launchd**，Excel 生成依赖 WorkBuddy 表格引擎）。
建议设在 **22:30** 或更晚——施工日报报送集中在 19–22 时，过早触发会漏掉尾批日报。

## 注意事项

- 仓库内配置均为**示例**，不含任何真实业务信息；真实配置 `ledger.config.json` 已在 `.gitignore` 中排除
- 脚本内不含硬编码的群名、人名、项目名，全部走配置文件
- 照片固定只建**编号索引**（`P{YYYYMMDD}-{local_id}`），不导出图片原图
- 数量列（计划量/实际量/设计量）填充率取决于原始日报是否写了工程量，属数据源问题
