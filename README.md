# 使用本地报表核对 Skill

## 安装一次

把完整压缩包解压到独立目录，例如 `D:\Finance_Agent`。在 Agent 客户端打开**直接包含以下文件的目录**，不要只打开 `SKILL.md`。若已有同名规则文件，先人工合并，不要覆盖。

- `AGENTS.md`：项目内所有报表任务的共同规则。
- `load_skill.py`：只读加载器，需本机已安装受支持的 Python 3，无需第三方库。
- `.agents/skills/local-cross-check/SKILL.md`：下载和核对步骤。

以后新增报表 Skill 时，放到 `.agents/skills/<技能名>/SKILL.md`，保留现有 Skill 的第 0 步并替换命令中的技能名。

## 先做两次无数据预检

在[支持项目 Skill 的 Agents 窗口](https://cursor.com/docs/skills)输入 `/`，选择 `local-cross-check`，发送：

```text
/local-cross-check 仅预检
```

在同一对话再发一次。查看两次工具记录：每次都应运行加载器，依次显示 `AGENTS.md`、`SKILL.md`，最后出现 `RULES_LOADED`。两次 `check_id` 应不同，规则文本不变时 `rules` 摘要应相同。没有新执行记录或返回 `BLOCKED` 时，不要开始业务操作。

若客户端没有 `/` 菜单，可直接对支持本地命令的 Agent 说：

> 在项目根目录运行 `py -3 -I load_skill.py local-cross-check`，按本次输出顺序阅读两份规则。本次仅预检，回显末行回执后停止。命令失败则返回 BLOCKED。

macOS/Linux 将 `py -3` 换成 `python3`。自己在终端运行同一命令只能查看加载结果，不会启动 Agent。

## 正式调用

每次都要提供已授权的报表范围、核对口径及本地工作目录。例如（请替换示例参数）：

```text
/local-cross-check 核对系统 A 和系统 B 的 2026 年 11 月华东订单报表。
按订单号逐笔双向核对人民币含税金额，容差 0.01 元；工作目录 D:\ReportRuns。
```

加载器只保证**经它加载时**两份文件的读取顺序，不包含业务系统连接器，也不能强制客户端调用它。若要求技术上不可跳过，须把预检接入唯一获准的业务工具入口，并限制其他访问渠道。不要把聊天中的回执当作授权凭证。
