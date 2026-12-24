# macOS 安装与取钥

## 环境

- 微信 4.x（已登录）
- macOS（Apple Silicon / Intel 均可）
- **不需要**关闭 SIP

## 安装 wx-cli

```bash
# 方式一：官方安装脚本
curl -fsSL https://raw.githubusercontent.com/botiverse/wx-cli/main/install.sh | sh

# 方式二：手动下载
gh release download -R botiverse/wx-cli -p 'wx-macos-arm64' -O ~/.local/bin/wx
chmod +x ~/.local/bin/wx
```

Intel 机型用 `wx-macos-x86_64`。装完确认 `wx --version`。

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
wx doctor        # 期望「全部检查通过」
wx sessions      # 应能看到最近会话
```

`wx doctor` 关键项：数据库密钥数量、关键分片（聊天/session/contact）齐全、
SQLCipher 在线打开 session.db OK。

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
