# memos-schedule-agent

一个写给个人 AI Agent（如 OpenClaw、Claude Code 等）调用的轻量 Go 命令行工具，用来安全地操作 **Outlook 个人日历** 和读取 **Memos (`26.11.3+`) 私密随想**。

## 为什么要写这个工具

给 AI Agent 接日历和笔记时，我不太放心把完整的读写权限直接交给模型——万一模型判断失误，要么把撞车的日程硬塞进主日历，要么把私密备忘录改成了公开，或者顺手拿走了整个邮箱的读取权限。

所以干脆把几条硬规则写死在了一个单文件 Go CLI 里，让 AI 只管思考和对话，真正在外面读写数据时必须过这层工具：

1. **Outlook 纯日历，不碰邮箱**
   - OAuth 只申请 `Calendars.ReadWrite`、`User.Read`、`offline_access`，不申请 `Mail.Read` 或 `Mail.Send`。
   - 走微软官方 Device Code Flow，适合跑在没有浏览器的 Linux VPS 上，不需要配公网回调域名。
   - `outlook add` 写入前会自动检查主日历时间冲突；一旦撞车，自动改写进「AI 建议日程」副日历并把冲突信息返回给 Agent，等本人确认后再用 `outlook promote` 转正到主日历。
   - `outlook cleanup` 只清理副日历里过期的未确认草案，不会动主日历。
2. **Memos `26.11.3+` 只读 `PRIVATE`**
   - 适配 Memos 新版 `/api/memos` 接口（已移除 `/api/v1`）。
   - 查询参数和本地代码双重过滤 `visibility == "PRIVATE"`，跳过归档项。
   - 代码里干脆没写任何创建、修改或删除 Memos 的接口，物理上避免改坏公开页面。
3. **无常驻进程**
   - 纯 CLI，用完即退，不占后台内存，所有查询和写入命令都输出标准 JSON，方便 Agent 解析。

## 命令一览

```bash
# 检查 Memos 只读和 Outlook 日历连通性
schedule-agent doctor

# 微软个人号设备码授权
schedule-agent auth outlook

# 查看某天或某个时间段的主日历与副日历
schedule-agent outlook list
schedule-agent outlook list -date 2026-12-11
schedule-agent outlook list -from "2026-12-11 00:00" -to "2026-12-14 00:00"

# 添加日程（撞车自动降级到副日历；加 -proposed 直接写副日历；加 -force 强行写主日历）
schedule-agent outlook add -title "组会" -start "2026-12-11 14:00" -end "2026-12-11 15:30"
schedule-agent outlook add -title "写论文" -start "2026-12-11 09:00" -end "2026-12-11 10:30" -proposed

# 把副日历里的草案转正到主日历（先建主日历再删草案）
schedule-agent outlook promote -id "<draft_event_id>"

# 清理指定日期（默认今天 00:00）之前副日历里的未确认过期草案
schedule-agent outlook cleanup

# 只读拉取最近的 PRIVATE 备忘录
schedule-agent memos list-private -limit 20
schedule-agent memos list-private -limit 20 -tag "thoughts"
```

## 安装与构建

需要 Go 1.22+：

```bash
git clone https://github.com/Herb3tzeitlose/memos-schedule-agent.git
cd memos-schedule-agent
go mod tidy
go build -o schedule-agent ./cmd/agent

# 可选：软链到 PATH，方便 Agent 在任意目录直接调用
mkdir -p ~/.local/bin
ln -sf "$(pwd)/schedule-agent" ~/.local/bin/schedule-agent
```

也可以在 [Releases](https://github.com/Herb3tzeitlose/memos-schedule-agent/releases) 直接下载对应平台编译好的单文件。

## 配置步骤

### 1. 创建配置文件

```bash
cp configs/config.example.yaml config.yaml
chmod 600 config.yaml
```

填入你的 Memos 地址、Access Token（在 Memos 设置 → 我的账号 → 访问令牌生成）以及下面申请到的 Outlook `client_id`。

> 程序默认会按 `SCHEDULE_AGENT_CONFIG` 环境变量 → 当前目录 `config.yaml` → 可执行文件同级目录 `config.yaml` 的顺序自动寻找配置，相对路径的 `data_dir` 也会自动基于 `config.yaml` 所在目录解析。

### 2. 注册 Outlook 个人号免费应用（避坑笔记）

注册微软应用本身免费，不需要付费订阅，但 `portal.azure.com` 很容易把新账号引导去绑信用卡。实测按下面步骤走最省事：

1. 直接打开 [Microsoft Entra 管理中心](https://entra.microsoft.com)（若仍要求绑卡，在校学生可用高校邮箱申请免卡的 Azure for Students）。
2. 搜索进入 **应用注册（App registrations）** → **+ 新注册**：
   - 受支持的账户类型：选包含 **个人 Microsoft 账户（Personal Microsoft accounts）** 的选项。
   - 重定向 URI：留空。
3. 注册后，在 **概述** 页面复制 **应用程序(客户端) ID** 填进 `config.yaml` 的 `outlook.client_id`。
4. 进入左侧 **清单（Manifest）**，确认以下三项（直接改 JSON 比在新旧版界面里翻开关更稳）：
   - `"isFallbackPublicClient": true`（允许 Device Code Flow）
   - `"signInAudience": "AzureADandPersonalMicrosoftAccount"`（或 `"PersonalMicrosoftAccount"`）
   - `"api"` 里的 `"requestedAccessTokenVersion": 2`
   点顶部 **保存**。
5. 进入左侧 **API 权限** → **+ 添加权限** → **Microsoft Graph** → **委托的权限**，搜索并勾选：
   - `Calendars.ReadWrite`
   - `User.Read`
   - `offline_access`
6. 运行授权与自检：
   ```bash
   schedule-agent auth outlook
   schedule-agent doctor
   ```

## 接入 OpenClaw

仓库里附带了一份现成的 Skill 文件 [skills/schedule-agent/SKILL.md](skills/schedule-agent/SKILL.md)：

```bash
mkdir -p ~/.openclaw/workspace/skills/schedule-agent
cp skills/schedule-agent/SKILL.md ~/.openclaw/workspace/skills/schedule-agent/SKILL.md
openclaw skills check
```

如果搭配 OpenClaw 的定时任务（`openclaw cron`），可以让 Agent 每天凌晨自动清理昨日未确认草案并排好当天副日历，早上再发消息给你确认转正。

## License

[MIT](LICENSE)
