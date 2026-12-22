---
name: onenote
description: 读写 OneNote 笔记本。读：云端已授权笔记本用 dsh-plugin-onenote 的只读工具（onenote_status / onenote_list_pages / onenote_search / onenote_read_page）；本机 .one 用 COM 脚本 find/show。写：本机 COM 脚本 append / replace / new / settitle，只写文字层，不动手写墨迹。当用户要查或读 OneNote 笔记、把文字写进 OneNote、给手写页追加文字层、改页面标题、新建本地 OneNote 页面时使用。
---

# OneNote 读写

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
- 写入失败报 `0x80042030` 时，是 OneNote 开着模态弹窗（「共享」「Microsoft OneNote」提示框等）。脚本每次 COM 调用前都会自动 `WM_CLOSE` OneNote 的弹窗类窗口（NUIDialog / *Dialog*）；仍失败时输出里会列 `open_dialogs=…`。
- **会话卡住的根因**：OneNote 的 COM 是单线程的，只要 OneNote 里有可见弹窗（如「共享」、CProgressDialogWindow 进度框）或处于受限沙箱里没法启动 OneNote，`GetHierarchy`/`GetPageContent` 之类的调用就会阻塞。
  - `workspace-write` 等受限沙箱会话里，脚本**启动不了** OneNote（报 `Access denied` / `0x80080005 CO_E_SERVER_EXEC_FAILURE` 或挂住）。用之前先让用户**在桌面手动打开 OneNote 并关掉弹窗**；脚本发现 OneNote 没运行会立刻返回 `ERR_ONENOTE_NOT_RUNNING`。
  - 脚本默认 30 秒超时（环境变量 `ONENOTE_TIMEOUT` 可调），超时返回 `ERR_TIMEOUT` 而不是挂死；看到它就提示用户打开 OneNote / 关弹窗后重试。
  - 调用 `ops_bash` 跑脚本时 `timeoutMs` 别设太小（建议 ≥60000），否则会被转成后台任务显得像卡住；正常一次约 8 秒（PowerShell 启动 + Add-Type 编译 + COM）。
- `append` 每次加一个独立的文字块（Outline），别对同一页连发几十次；一段话写成一个 `.md` 一次写入最省事。
- `replace` 只删除包含文字（`<one:T>`）的 Outline，不动手写笔迹和插入的文件。
- 写入 schema 固定用 `xs2013 = 2`；不要用 `0`/`1`（会报 `0x80042001`）。
- 换行、`**加粗**` 等 Markdown 不解析，会原样写入文字。表格/图片/编号列表暂未支持（可在脚本 `New-OutlineXml` 里扩展）。
- 页面能写标题、正文、项目符号；**不能把文字变成手写墨迹**（墨迹是 InkDrawing）。
- 只改本机 .one，不需要 OneDrive 客户端；同步到云端用 OneNote 自带的「共享/移动到 OneDrive」。

## 实现要点（维护时看）

- `onenote_text.py` 只负责组织 JSON 规格 → 调 `onenote_text.ps1 -SpecJson`（`subprocess.run(timeout=ONENOTE_TIMEOUT)`，默认 30s）。PS1 文件需带 UTF-8 BOM（Windows PowerShell 5.1 否则会乱码导致解析错误）。
- PS 脚本走 `New-Object -ComObject OneNote.Application`：`GetHierarchy('', 4, [ref]$xml)` 找笔记本/分区/页面，`GetPageContent` 取页面 XML，改完 `UpdatePageContent($xml, [DateTime]::MinValue, 2)`。
- 新建页：`CreateNewPage($sectionId, [ref]$newId, 0)` 后立刻 `GetPageContent` 取模板再写。
- 弹窗检测用 user32 `EnumWindows` 找 ONENOTE 进程的可见 `NUIDialog`，`PostMessage(hwnd, 0x0010)` 关闭。
- 读完回 `show` 验证一遍，确认标题和正文都在。
