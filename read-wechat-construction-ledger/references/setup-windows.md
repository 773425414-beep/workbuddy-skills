# Windows 安装与取钥

## 环境

- 微信 4.x（进程名 `Weixin.exe`，已登录）
- Windows 10 / 11 x86_64
- **管理员权限** PowerShell

Windows 侧取钥为**纯内存扫描**，无 LLDB hook、不需重签，比 macOS 简单。

## 安装 wx-cli

以**管理员身份**打开 PowerShell：

```powershell
irm https://raw.githubusercontent.com/botiverse/wx-cli/main/install.ps1 | iex
```

装到 `%LOCALAPPDATA%\wx-cli\wx.exe`。手动安装则下载 release 里的 `wx-windows-x86_64.exe`。

确认：

```powershell
wx --version
```

## 取钥

保持微信运行并已登录，**管理员 PowerShell**：

```powershell
wx init
```

扫描器工作流程（`src/scanner/windows.rs`）：

1. `CreateToolhelp32Snapshot` + `Process32Next` 枚举进程，定位 `Weixin.exe`
2. `OpenProcess` 取句柄（需 `PROCESS_VM_READ | PROCESS_QUERY_INFORMATION`）
3. `VirtualQueryEx` 枚举内存区域
4. `ReadProcessMemory` 分块读取（2 MB/块）
5. 与各 DB 文件头 16 字节 salt 配对，校验出 per-DB AES key

若关键分片缺密钥：

```powershell
wx key extract
# 等待期间在微信里点开相关聊天，触发冷分片加载
wx doctor
```

## 验证

```powershell
wx doctor
wx sessions
```

`wx doctor` 期望「全部检查通过」。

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
| `wx init` 报权限不足 | 非管理员 | 右键 PowerShell → 以管理员身份运行 |
| 找不到微信进程 | 微信未启动，或进程名不是 `Weixin.exe` | 启动微信；4.x 进程名为 `Weixin.exe`（旧版为 `WeChat.exe`） |
| auto-detect 失败 | 数据目录在非默认位置 | `wx init --db-dir <db_storage 路径>` |
| 密钥不匹配 | 微信重装/大版本更新 | 重跑 `wx init` |

## Excel 生成

`buildxlsx.mjs` 是零依赖 Node 脚本（只用标准库，Node >= 20.6），Windows 直接可跑。
表格引擎由 WorkBuddy Windows 版提供，端口同样读 `%USERPROFILE%\.workbuddy\tencent-docs-engine.port`。

总控脚本用 Python 统一实现，无平台分支：

```powershell
python scripts\run_daily.py --config ledger.config.json --out .\台账输出
```
