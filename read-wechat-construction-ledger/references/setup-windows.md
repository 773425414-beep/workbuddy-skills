# Windows 环境准备

> 本文档只讲**环境准备**。本 Skill 自身不含任何安装脚本、不发起任何网络请求，
> 也不会自动下载或执行任何外部程序——所有安装动作都需要你手动完成并自行确认。

## 1. 环境要求

- 微信 4.x（进程名 `Weixin.exe`），已登录
- Windows 10 / 11 x86_64
- Python 3.8+
- Node.js ≥ 20.6（生成 Excel 用，零第三方依赖）

## 2. 安装 wx-cli（手动下载，不使用一键脚本）

wx-cli 是独立的第三方开源工具，本 Skill 只通过它的命令行接口读取本机数据，
不修改它、不包装它、不替它执行任何安装步骤。

**请手动下载，不要使用任何「一键安装脚本」**（即「下载后直接执行」的那类写法，
它们无法在执行前审查脚本内容）：

1. 用浏览器打开 wx-cli 的官方 GitHub 仓库，进入 **Releases** 页面
2. 下载 `wx-windows-x86_64.exe`
3. **核对发布页提供的 SHA256 校验值**（这一步不要跳过）：

   ```powershell
   Get-FileHash .\wx-windows-x86_64.exe -Algorithm SHA256
   ```

   与发布页公布的值逐字符比对，不一致就丢弃重下。
4. 放到一个固定目录并加入 PATH，例如：

   ```powershell
   New-Item -ItemType Directory -Force "$env:LOCALAPPDATA\wx-cli"
   Move-Item .\wx-windows-x86_64.exe "$env:LOCALAPPDATA\wx-cli\wx.exe"
   $env:Path += ";$env:LOCALAPPDATA\wx-cli"
   wx --version
   ```

   永久加入 PATH 请用「系统属性 → 环境变量」图形界面设置。
5. 建议你先自行阅读该项目的 README 与源码，确认其行为符合你的预期后再继续。

## 3. 完成 wx-cli 初始化

wx-cli 需要先完成一次初始化，之后才能读取本机聊天数据。

- **请严格按 wx-cli 官方文档的说明执行初始化命令**，本 Skill 不代为执行、也不提供该命令。
- 初始化可能需要**管理员权限**：右键 PowerShell →「以管理员身份运行」。
- 初始化完成后，用下面两条命令自行确认结果（这两条是只读的）：

  ```powershell
  wx doctor      # 期望输出「全部检查通过」
  wx sessions    # 应能看到最近的会话列表
  ```

如果 `wx doctor` 未通过，请按它的提示补齐缺失项；本 Skill 的健康检查脚本
（`scripts/check_health.py`）会把 `wx doctor` 的结果原样列出来，便于你排查。

## 4. 微信数据位置

wx-cli 会自行探测微信数据目录：读取 `%APPDATA%\Tencent\xwechat\config\*.ini`
里的 `data_root`，再定位到 `<data_root>\xwechat_files\<账号标识>\db_storage`。

ini 内容两种形态都支持：

- 绝对路径，如 `D:\WeChatFiles`
- 字面量 `MyDocument:`（表示当前用户「文档」目录，兼容文档目录被重定向的情况）

**若自动探测失败**：说明微信装在非默认位置，或 ini 指向的目录不存在。
此时请按 wx-cli 官方文档的说明显式指定数据目录。

本 Skill **不直接打开这些数据库文件**，只通过 `wx` 命令行读取会话与消息。
因此本 Skill 的脚本里不包含任何数据库路径拼接或文件读取逻辑。

## 5. 关于施工照片

本 Skill 的照片索引**不解码图片本体**，只建立编号索引（`P{YYYYMMDD}-{local_id}`），
你可以在微信里按 local_id 定位原图。这样做的好处是：不触碰任何图片文件，
不需要额外的解密环节，处理速度也更快。

## 6. 何时需要重新初始化

- 微信**重装**
- 微信**大版本更新**
- 更换电脑 / 迁移数据

## 7. 常见问题

| 现象 | 原因 | 处置 |
|---|---|---|
| 初始化报权限不足 | 非管理员 | 右键 PowerShell → 以管理员身份运行 |
| 找不到微信进程 | 微信未启动，或进程名不匹配 | 启动微信；4.x 进程名为 `Weixin.exe`（旧版为 `WeChat.exe`） |
| 数据目录自动探测失败 | 数据目录在非默认位置 | 按 wx-cli 官方文档显式指定数据目录 |
| `wx doctor` 未通过 | 微信重装或大版本更新 | 按 wx-cli 官方文档重新执行初始化 |

## 8. 生成 Excel

`scripts/ledger.spec.mjs` 是零依赖 Node 脚本（只用标准库），Windows 直接可跑。
表格引擎由 WorkBuddy Windows 版提供，端口读
`%USERPROFILE%\.workbuddy\tencent-docs-engine.port`。

总控脚本用 Python 统一实现，无平台分支：

```powershell
python scripts\run_daily.py --config ledger.config.json --out .\台账输出
```

## 9. 下一步

环境就绪后回到 `SKILL.md`，按「首次使用：必须先向用户提问」章节确认
要提取哪些会话与项目，再运行台账生成。
