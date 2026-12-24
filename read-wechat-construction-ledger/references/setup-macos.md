# macOS 安装与取钥

## 环境

- 微信 4.x（已登录）
- macOS（Apple Silicon / Intel 均可）
- **不需要**关闭 SIP

## 安装 wx-cli

### ⚠ 主仓库可能已不可达

原主仓库 `botiverse/wx-cli` **已转为 private**，匿名访问全部 404
（raw 安装脚本、API、release 均不可达）。npm 上的 `@jackwener/wx-cli`
也已是 1.2 KB 空壳包。**不要把任何单一 URL 当作唯一入口**——
按下面顺序逐个尝试。

### 多源回退顺序

| 优先级 | 来源 | 说明 |
|---|---|---|
| 1 | `jackwener/wx-cli-again` | 公开镜像，release 提供 5 平台二进制，v0.6.4 |
| 2 | `hum0r23/wx-cli` | 公开，但**仅 v0.3.0，缺 `doctor`/`key` 子命令**，不建议 |
| 3 | 本机已有 | 装过就跳过，`wx --version` 确认 |

### 方式一：直接下载二进制（推荐）

```bash
mkdir -p ~/.local/bin
# 换版本前先删旧文件！否则 -C - 会把旧文件当前缀续传，产生损坏二进制
rm -f ~/.local/bin/wx

# Apple Silicon
curl -fL -C - --retry 5 -o ~/.local/bin/wx \
  https://github.com/jackwener/wx-cli-again/releases/download/v0.6.4/wx-macos-arm64

# Intel 机型把上面 URL 末尾换成 wx-macos-x86_64
chmod +x ~/.local/bin/wx
```

> **踩坑提醒**：`curl -C -` 是「续传」，换版本时若不先删旧文件，
> 会把旧版残留字节当前缀接上新版，得到损坏二进制。

装完**双重确认**（只看命令返回 0 不够）：

```bash
wx --version     # 期望 0.6.4
wx doctor        # 期望关键项全 ✓
```

### 方式二：命令行工具（已装 gh 时）

```bash
gh release download v0.6.4 -R jackwener/wx-cli-again \
  -p 'wx-macos-arm64' -O ~/.local/bin/wx
chmod +x ~/.local/bin/wx
```

### 版本要求

**最低 0.6.0**。低于此版本的镜像缺 `doctor` / `key` 子命令，
`check_health.py` 会明确报「wx-cli 版本过旧或非官方镜像」并提示升级。

## 取钥（官方路径，优先）

保持微信运行并已登录，在**本机 GUI 终端**（Terminal.app / iTerm，**不要用 SSH**）执行：

```bash
sudo wx init
```

两阶段取钥：
1. 进程内存扫描（`x'key+salt'` + salt 邻接）
2. LLDB hook `CCCryptorCreate`，补齐尚未加载进内存的 per-DB AES key

若提示缺分片密钥或 `meta.unknown_shards` 非空：

```bash
sudo wx key extract --hook-seconds 90
# 等待期间在微信里点开相关聊天，触发冷分片加载
wx doctor
```

系统可能提示授予「开发者工具」权限，到 **系统设置 → 隐私与安全性 → 开发者工具** 勾选你的终端。

## 取钥（副本重签方案，官方路径失败时用）

官方路径在 **Hardened Runtime + 无 get-task-allow** 的官方签名包上会失败
（`task_for_pid` 被内核拒绝，报 `kr=5`）。此时用副本方案：

需要一份「副本重签」取钥脚本（本仓库不附带，因其依赖本机微信安装状态）。
原理：

1. 复制微信数据到 `/tmp/wx-probe`（**不触碰原版**）
2. 用新 bundle ID `com.tencent.xinWeChat.probe` 重签一份副本 App
3. 副本正常启动后 lldb attach，hook `CCCryptorCreate` 抓 per-DB key
4. 用原版 DB 文件头 salt 校验密钥正确性
5. 清理副本

**关键前提**：副本必须复制 `all_users/`（含明文 `key_info.db`）与 `app_data/login/`
（含 `key_info.dat`）。只复制 `db_storage` + `config` 会导致副本重新生成随机 passphrase，
提取全部失败。

### 已知缺陷

第 8 阶段清理 `/tmp/wx-probe` 会因文件带 `uchg` 标志而失败，需手动：

```bash
chflags -R nouchg /tmp/wx-probe && rm -rf /tmp/wx-probe
```

## 验证

```bash
wx doctor        # 期望三个关键项全 ✓
wx sessions      # 应能看到最近会话
```

`wx doctor` 关注三个关键项：**数据库密钥**数量、**关键分片**（聊天/session/contact）齐全、
**SQLCipher 在线打开** session.db OK。

> `daemon 状态` 一项显示 ✗ **不算失败**——daemon 空闲退出会自动拉起，
> `check_health.py` 已把它排除在判定之外，仅作信息展示。

## Excel 生成

**openpyxl 直写**，不依赖 WorkBuddy 内部的 `buildxlsx.mjs`
（该脚本在 sheetagent 各版本间反复出现/消失，5.12.3 已移除）。

依赖只有 `openpyxl`：

```bash
python3 -m pip install openpyxl
```

公式缓存值按三级降级补齐：`recalc.py`（editor_sdk 引擎）→ **内置计算**（默认主路径，
无需外部依赖）→ 都没有则由 Excel/Numbers 打开时自动重算。

```bash
python3 scripts/run_daily.py --config ledger.config.json --out ./台账输出

# 只看归类分布、不生成 Excel（调关键词时用）
python3 scripts/run_daily.py --config ledger.config.json --out ./台账输出 --dry-run
```

> 旧方案用 `formulas` 纯 Python 引擎重算，但它依赖 numpy / scipy / schedula，
> 安装约 11 分钟且无进度反馈。新方案改用内置计算，**无需安装**。

## 数据路径

```
~/Library/Containers/com.tencent.xinWeChat/Data/Documents/xwechat_files/<wxid>/db_storage
```

密钥文件：`~/.wx-cli/all_keys.json`

## 何时需要重新取钥

- 微信**重装**
- 微信**大版本更新**（如 4.1 → 4.2）
- 更换电脑 / 迁移数据

日常使用、退出重登、消息累积**不会**导致密钥变化。

## 不要做的事

- **不要**关 SIP（与能否读微信内存无关）
- **不要**对原版 WeChat.app 做 ad-hoc 重签——会打乱 TCC 权限，公众号与截图可能异常
- **不要**在 SSH 会话里取钥（TCC 完全磁盘访问权限会断链）
