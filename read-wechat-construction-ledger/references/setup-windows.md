# Windows 安装与取钥

## 环境

- 微信 4.x（进程名 `Weixin.exe`，已登录）
- Windows 10 / 11 x86_64
- Python 3.9+（含 `openpyxl`）

Windows 侧取钥为**纯内存扫描**，无 LLDB hook、不需重签，比 macOS 简单。

## 安装 wx-cli

### ⚠ 主仓库可能已不可达

原主仓库 `botiverse/wx-cli` **已转为 private**，匿名访问全部 404：

```
https://raw.githubusercontent.com/botiverse/wx-cli/main/install.ps1   → 404
https://api.github.com/repos/botiverse/wx-cli                        → 404
```

同时 npm 上的 `@jackwener/wx-cli` 已是 1.2 KB 空壳包（`bin/wx.js` 无实际内容）。
**不要把任何单一 URL 当作唯一入口**——按下面顺序逐个尝试。

### 多源回退顺序

| 优先级 | 来源 | 说明 |
|---|---|---|
| 1 | `jackwener/wx-cli-again` | 公开镜像，release 提供 5 平台二进制，v0.6.4 |
| 2 | `hum0r23/wx-cli` | 公开，但**仅 v0.3.0，缺 `doctor`/`key` 子命令**，不建议 |
| 3 | 本机已有 | 装过就跳过，`wx --version` 确认 |

### 方式一：直接下载二进制（推荐）

`wx-windows-x86_64.exe`（v0.6.4，11.3 MB）：

```powershell
# 普通权限 PowerShell 即可
$dir = "$env:LOCALAPPDATA\wx-cli"
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$dst = "$dir\wx.exe"

# 换版本前先删旧文件！否则 -C - 会把旧文件当前缀续传，产生损坏二进制
if (Test-Path $dst) { Remove-Item $dst -Force }

# 网络不稳定时用 curl 的断点续传（Invoke-WebRequest 中断后无法续传）
curl.exe -L -C - --retry 5 -o $dst `
  "https://github.com/jackwener/wx-cli-again/releases/download/v0.6.4/wx-windows-x86_64.exe"
```

> **踩坑提醒**：`curl -C -` 是「续传」，换版本时若不先删旧文件，会把
> v0.3.0 的残留字节当前缀接上 v0.6.4，得到损坏二进制，报
> 「不是此操作系统平台的有效应用程序」。

装完**双重确认**（只看命令返回 0 不够）：

```powershell
& "$env:LOCALAPPDATA\wx-cli\wx.exe" --version    # 期望 0.6.4
& "$env:LOCALAPPDATA\wx-cli\wx.exe" doctor       # 期望关键项全 ✓
```

加入 PATH（当前用户）：

```powershell
$p = [Environment]::GetEnvironmentVariable("Path","User")
if ($p -notlike "*wx-cli*") {
  [Environment]::SetEnvironmentVariable("Path", "$p;$dir", "User")
}
```

### 方式二：命令行工具（已装 gh 时）

```powershell
gh release download v0.6.4 -R jackwener/wx-cli-again `
  -p 'wx-windows-x86_64.exe' -O "$env:LOCALAPPDATA\wx-cli\wx.exe"
```

### 版本要求

**最低 0.6.0**。低于此版本的镜像缺 `doctor` / `key` 子命令，
`check_health.py` 会明确报「wx-cli 版本过旧或非官方镜像」并提示升级
（不会让你去排查密钥）。

## 取钥

保持微信运行并已登录。

### 先用普通权限

**v0.6.x 在普通权限下即可成功提取**（实测 20/20 个数据库密钥），
不必一开始就提权：

```powershell
wx init
wx key extract --hook-seconds 20    # 等待期间在微信里点开相关聊天，触发冷分片加载
```

### 提取到 0 个密钥再提权

仅当上面提取结果为 0 个密钥时，才右键 PowerShell → **以管理员身份运行**后重试。

扫描器工作流程（`src/scanner/windows.rs`）：

1. `CreateToolhelp32Snapshot` + `Process32Next` 枚举进程，定位 `Weixin.exe`
2. `OpenProcess` 取句柄（需 `PROCESS_VM_READ | PROCESS_QUERY_INFORMATION`）
3. `VirtualQueryEx` 枚举内存区域
4. `ReadProcessMemory` 分块读取（2 MB/块）
5. 与各 DB 文件头 16 字节 salt 配对，校验出 per-DB AES key

## 验证

```powershell
wx doctor
wx sessions
```

`wx doctor` 关注三个关键项：**数据库密钥**、**关键分片密钥**、**SQLCipher 在线打开**。

> `daemon 状态` 一项显示 ✗ **不算失败**——daemon 空闲退出会自动拉起，
> `check_health.py` 已把它排除在判定之外，仅作信息展示。

## 数据路径

wx-cli 自动探测：读 `%APPDATA%\Tencent\xwechat\config\*.ini` 里的 data_root，
再找 `<data_root>/xwechat_files/<wxid>/db_storage`。

ini 内容两种形态都支持：

- 绝对路径，如 `D:\WeChatFiles`
- 字面量 `MyDocument:`（表示当前用户「文档」目录，会走
  `SHGetKnownFolderPath(FOLDERID_Documents)` 解析，兼容文档目录被重定向的情况）

**若 auto-detect 失败**：说明微信装在非默认位置，或 ini 指向的目录不存在。
用 `wx init --db-dir <路径>` 显式指定。

密钥文件：`%USERPROFILE%\.wx-cli\all_keys.json`

### 微信装在非默认路径

`check_health.py` 会从**运行中的进程**反查 `Weixin.exe` 路径（Base64 传回，
规避 PowerShell GBK 输出与 Python UTF-8 解码不一致导致的 `UnicodeDecodeError`）。

即使版本读不到也**只报警告不阻断**——密钥是否有效以 `wx doctor` 为准。

## 附件解密（图片）

Windows 的 `.dat` 图片走 V2 AES + XOR 格式（文件头 `07 08 V2 08 07`）：
扫 `Weixin.exe` 内存匹配 `[A-Za-z0-9]{32|16}` 候选，按 V2 模板密文块反验。

本 Skill 的照片索引**不解码图片本体**，只建编号索引（`P{YYYYMMDD}-{local_id}`），
在微信里按 local_id 定位原图。

## 何时需要重新取钥

- 微信**重装**
- 微信**大版本更新**
- 更换电脑 / 迁移数据

## 常见问题

| 现象 | 原因 | 处置 |
|---|---|---|
| 安装命令 404 | 主仓库已转 private | 改用 `jackwener/wx-cli-again` 镜像（见上） |
| `不是此操作系统平台的有效应用程序` | 换版本时误用 `-C -` 续传了旧文件 | 删除旧文件后重新下载 |
| 下载中断、文件被截断 | `Invoke-WebRequest` 不支持续传 | 用 `curl.exe -L -C - --retry 5` |
| `wx init` 报权限不足 | 非管理员 | 先普通权限试；提取 0 个密钥再提权 |
| `unrecognized subcommand 'doctor'` | 装了 v0.3.0 等旧镜像 | 升级到 >= 0.6.0 |
| 找不到微信进程 | 微信未启动，或进程名不是 `Weixin.exe` | 启动微信；4.x 进程名为 `Weixin.exe`（旧版为 `WeChat.exe`） |
| auto-detect 失败 | 数据目录在非默认位置 | `wx init --db-dir <db_storage 路径>` |
| 密钥不匹配 | 微信重装/大版本更新 | 重跑 `wx init` |
| 脚本无输出、卡住被杀 | wx-daemon 继承管道句柄 | 已由 `scripts/_wxio.py` 修复，升级技能即可 |

## Excel 生成

**openpyxl 直写**，不依赖 WorkBuddy 内部的 `buildxlsx.mjs`（该脚本在
sheetagent 各版本间反复出现/消失，5.12.3 已移除）。

依赖只有 `openpyxl`：

```powershell
python -m pip install openpyxl
```

公式缓存值按三级降级补齐：

1. `recalc.py`（WorkBuddy editor_sdk 引擎，需 WorkBuddy 运行中）
2. **内置计算**（默认主路径，无需任何外部依赖）
3. 都没有 → Excel/WPS 打开时自动重算

总控脚本用 Python 统一实现，无平台分支：

```powershell
python scripts\run_daily.py --config ledger.config.json --out .\台账输出

# 只看归类分布、不生成 Excel（调关键词时用）
python scripts\run_daily.py --config ledger.config.json --out .\台账输出 --dry-run
```

### 关于 `formulas` 库

旧方案用 `formulas` 纯 Python 引擎重算，但它依赖 numpy / scipy / schedula，
安装约 **11 分钟**且无进度反馈。新方案改用内置计算，**无需安装**。
