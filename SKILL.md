---
name: onenote
description: 读写 OneNote 笔记本。读：云端已授权笔记本用 dsh-plugin-onenote 的只读工具（onenote_status / onenote_list_pages / onenote_search / onenote_read_page）；本机 .one 用 COM 脚本 find/show。写：本机 COM 脚本 append / replace / new / settitle，只写文字层，不动手写墨迹。当用户要查或读 OneNote 笔记、把文字写进 OneNote、给手写页追加文字层、改页面标题、新建本地 OneNote 页面时使用。
---

# OneNote 读写

## 先看：必须在非沙箱权限下运行本机 COM 脚本

本机 OneNote 的启动与 COM 写入必须在普通（无沙箱）权限下进行：

- 用 `ops_bash` 跑下文的 `onenote_text.py` 命令时，**带上** `sandbox_permissions: "danger-full-access"` 和一句 `justification`（例如「读写本机 OneNote 文字层，需要访问 AppData 并连接桌面版 OneNote COM」）。当前会话本来就是非沙箱时照常运行。
- 在 `workspace-write` 等受限沙箱里运行会**立刻**返回 `ERR_SANDBOX_RESTRICTED`（exit 3）。原因：DSH 的 Windows 沙箱用受限令牌（低完整性 + 能力 SID 白名单）启动子进程；沙箱里启动的 OneNote 写不了 `%LOCALAPPDATA%\Microsoft\OneNote\16.0`，会卡在「正在清理上次打开之后的内容」后崩溃（事件日志异常代码 0x01483052）；COM 连接沙箱外已打开的 OneNote 也会超时（实测 25s 无返回）。**不要在沙箱里 Start-Process ONENOTE.EXE。**
- 沙箱里 `Get-Process ONENOTE` 看不到沙箱外的 OneNote，别把「看不到进程」当成 OneNote 没开；直接按脚本输出处理。
- 看到 `ERR_SANDBOX_RESTRICTED`：**立刻**用 `sandbox_permissions: "danger-full-access"` 重跑同一条命令，别等、别让用户手动开。
- 非沙箱会话里，脚本会自动启动 OneNote（若未运行）并等主窗口 `Framework::CFrame` 出现（最多 30 秒）；启动阶段不关任何进度窗/弹窗。

两条通道并存，按“数据在哪 / 要读还是写”选：

| 需求 | 通道 | 依赖 |
| --- | --- | --- |
| 读云端已授权笔记本 | 插件工具 `onenote_*`（只读） | 已装 `dsh-plugin-onenote` 并在 设置→插件→OneNote 登录+勾选笔记本 |
| 读本机笔记本 | COM 脚本 `find` / `show` | 本机 OneNote 桌面版已打开笔记本 |
| 写文字（本机/稍后自行同步到云端） | COM 脚本 `append` / `replace` / `new` / `settitle` | 同上 |

插件是只读的（读 Microsoft Graph）；写入一律走本机 COM。两边互不替代：云端页在本机 OneNote 里打开了就能被 COM 找到并写。

## 读：云端（插件工具）

先 `onenote_status` 看登录账号和已允许的笔记本；然后按需：

- `onenote_list_pages`：列出已授权笔记本 → 分区 → 页面（可传 notebook_id / section_id；不带参数返回笔记本列表）
- `onenote_search`：先匹配标题，再匹配最近页面开头正文（query 大小写不敏感）
- `onenote_read_page`：把一页读成 Markdown，传 page_id 和 max_chars

白名单在插件设置页里改，工具本身不能登录/登出/改白名单。

## 读：本机（COM 脚本）

脚本：`$HOME/.dsh/skills/onenote/scripts/onenote_text.py`

```bash
# 列页面（可过滤）
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" find --query 关键词 --notebook 概率论 --section 每日学习

# 看某页文字
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" show --page-id "PAGE_ID"
```

`find` 输出 `PAGE|笔记本|分区|页名|PAGE_ID`；`show` 输出 `TITLE|…` 和 `TEXT|…`。

## 写：本机（COM 脚本）

```bash
# 往已有页追加文字（不删原有内容）
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" append --page-id "PAGE_ID" --file note.md

# 覆盖页面正文文字（只删“文字型 Outline”，手写墨迹和嵌入文件保留）
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" replace --page-id "PAGE_ID" --file note.md

# 新建页面并写入
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" new --notebook 概率论 --section 每日学习 --title "标题" --file note.md

# 只改页面标题
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" settitle --page-id "PAGE_ID" --title "新标题"
```

`note.md`（UTF-8）支持的语法只有三种：

```markdown
# 页面标题
一行正文 = 一个段落
- 短横线开头 = 项目符号
```

写完用 `show` 回读确认。

## 规则和坑

- **先 `find` 拿到 PAGE_ID，再写（或读）**。PAGE_ID 很长（如 `{3C2CF6F7-…}{1}{E19…}`），原样传。
- 写入失败报 `0x80042030` 时，是 OneNote 就绪后仍开着模态弹窗（如「共享」）。脚本只在**主窗口已就绪**时自动 `WM_CLOSE` 类名为 `NUIDialog` 的弹窗并打印 `DIALOGS_CLOSED …`；其余窗口（启动清理进度 `MsoClientFrame::CProgressDialogWindow`、启动失败提示框）一律不关；仍失败时输出里会列 `open_windows=…`。
- 退出码 / 错误码：
  - `ERR_SANDBOX_RESTRICTED`（exit 3）：当前会话是受限沙箱（对 `%LOCALAPPDATA%\Microsoft\OneNote\16.0` 无写权限）。带 `sandbox_permissions="danger-full-access"` 重跑同一条命令；不要反复在沙箱里重试。
  - `LAUNCHED_ONENOTE`：非沙箱下脚本自动启动了 OneNote，正在等主窗口（正常日志，不是错误）。
  - `ERR_ONENOTE_STARTUP_FAILED`（exit 4）：OneNote 在出现主窗口前就退出了（进程是在受限沙箱里拉起的，或崩溃了）。在桌面手动启动 OneNote、确认能打开后重试。
  - `ERR_ONENOTE_STARTING`（exit 5）：30 秒内主窗口还没出来（启动清理进度还在）。脚本不会关进度窗；等主窗口出来再重试；若一直卡在「正在清理上次打开之后的内容」超过 1 分钟，请用户完全退出 OneNote（任务管理器结束 ONENOTE.EXE）再从桌面重新打开。
  - `ERR_TIMEOUT`（exit 124）：超过 `ONENOTE_TIMEOUT`（默认 60s）未返回。先确认是不是用了非沙箱权限；再看桌面 OneNote 是否被弹窗挡住或无响应。
  - `ERR_ONENOTE_NOT_INSTALLED` / `ERR_ONENOTE_LAUNCH` / `ERR_COM_CREATE`：安装路径 / 启动 / COM 创建失败，把原文交给用户。
- 调用 `ops_bash` 时 `timeoutMs` 建议 ≥90000；脚本自身默认 60 秒超时（环境变量 `ONENOTE_TIMEOUT` 可调）。OneNote 已打开时一次正常调用约 1–3 秒。
- `append` 每次加一个独立的文字块（Outline），别对同一页连发几十次；一段话写成一个 `.md` 一次写入最省事。
- `replace` 只删除包含文字（`<one:T>`）的 Outline，不动手写笔迹和插入的文件。
- 写入 schema 固定用 `xs2013 = 2`；不要用 `0`/`1`（会报 `0x80042001`）。
- 换行、`**加粗**` 等 Markdown 不解析，会原样写入文字。表格/图片/编号列表暂未支持（可在脚本 `New-OutlineXml` 里扩展）。
- 页面能写标题、正文、项目符号；**不能把文字变成手写墨迹**（墨迹是 InkDrawing）。
- 只改本机 .one，不需要 OneDrive 客户端；同步到云端用 OneNote 自带的「共享/移动到 OneDrive」。

## 实现要点（维护时看）

- `onenote_text.py` 只负责组织 JSON 规格 → 调 `onenote_text.ps1 -SpecJson`（`subprocess.run(timeout=ONENOTE_TIMEOUT)`，默认 60s）。PS1 文件需带 UTF-8 BOM（Windows PowerShell 5.1 否则会乱码导致解析错误）。
- PS 脚本走 `New-Object -ComObject OneNote.Application`：`GetHierarchy('', 4, [ref]$xml)` 找笔记本/分区/页面，`GetPageContent` 取页面 XML，改完 `UpdatePageContent($xml, [DateTime]::MinValue, 2)`。
- 新建页：`CreateNewPage($sectionId, [ref]$newId, 0)` 后立刻 `GetPageContent` 取模板再写。
- 启动/就绪判断（PS1 开头）：先探测 `%LOCALAPPDATA%\Microsoft\OneNote\16.0` 是否可写（受限沙箱里不可写 → 立即 exit 3，不碰 COM、不启动进程）；可写则检查 `Get-Process ONENOTE` 的可见窗口，主窗口类名 `Framework::CFrame` 才算就绪，`CProgressDialogWindow` 视为启动中 → 等待不关闭；无进程则 `Start-Process` 自动启动后轮询最多 30 秒。
- 弹窗处理仅用 user32 `EnumWindows` 找**已有主窗口**的 ONENOTE 进程的可见 `NUIDialog`，`PostMessage(hwnd, 0x0010)` 关闭；绝不关 `CProgressDialogWindow`。
- 读完回 `show` 验证一遍，确认标题和正文都在。
