# workbuddy-skills

个人自用的 WorkBuddy 技能合集。每个技能放在独立子目录里，手动复制到本地技能目录即可使用。

## 技能

| 技能 | 标识（`name`） | 说明 |
|---|---|---|
| [读取微信记录生成施工台账](./read-wechat-construction-ledger/) | `read-wechat-construction-ledger` | 读取微信聊天记录中的施工日报，生成 Excel 施工台账（6 个工作表，含群内文件附件内容解析） |

## 安装

把某个技能目录复制到 WorkBuddy 用户级技能目录，重启会话即可识别。

**macOS / Linux**

```bash
cp -R read-wechat-construction-ledger ~/.workbuddy/skills/
```

**Windows（PowerShell）**

```powershell
Copy-Item -Recurse read-wechat-construction-ledger "$env:USERPROFILE\.workbuddy\skills\"
```

## 说明

- 每个技能目录内含 `SKILL.md`（技能入口）、`README.md`（使用说明）与 `LICENSE`
- 真实业务配置（如 `ledger.config.json`）不纳入版本管理，请按各技能 README 自行创建
- 仓库内的示例配置不含任何真实业务信息
- 首次使用时技能会主动向你确认要提取哪些会话与项目，不会替你决定
