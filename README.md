# dsh-skill-onenote

[DeepSeek Harness (DSH)](https://github.com/deepseek-ai/deepseek-harness) 技能：**读写 OneNote**。

- **读云端已授权笔记本**：配合 [`dsh-plugin-onenote`](https://github.com/hestudio-community/dsh-plugin-onenote) 的 4 个只读工具（`onenote_status` / `onenote_list_pages` / `onenote_search` / `onenote_read_page`）。
- **读/写本机笔记本**：走 OneNote 桌面版 COM 接口的脚本：
  - 读：`find`（列页面）、`show`（读页面文字）
  - 写：`append`（追加）、`replace`（覆盖文字）、`new`（新建页面）、`settitle`（改标题）
  - 只写文字层（标题 / 正文 / 项目符号），不动手写墨迹。

## 安装

装到 DSH 技能目录，目录名用 `onenote`：

```powershell
# PowerShell
git clone https://github.com/AAlo5u/dsh-skill-onenote.git "$env:USERPROFILE\.dsh\skills\onenote"
```

```bash
# Git Bash
git clone https://github.com/AAlo5u/dsh-skill-onenote.git "$HOME/.dsh/skills/onenote"
```

装完后 DSH 技能目录里会多出 `onenote`，对话里说“读/写 OneNote 的 XX 页”即可触发，或直接 `/onenote`。

## 依赖

- Windows + 本机 OneNote 桌面版（写入走 `OneNote.Application` COM 接口；操作前先在 OneNote 里打开目标笔记本）
- Python 3.8+（只用标准库）；默认超时 60 秒（`ONENOTE_TIMEOUT` 可调）
- Windows PowerShell 5.1+（`scripts/onenote_text.ps1` 带 UTF-8 BOM，请保持）
- 可选：读云端笔记本需要先装 [`dsh-plugin-onenote`](https://github.com/hestudio-community/dsh-plugin-onenote)，并在 **设置 → 插件 → OneNote** 登录、勾选允许读取的笔记本

## 用法

脚本位置：`$HOME/.dsh/skills/onenote/scripts/onenote_text.py`

```bash
# 列页面（query / notebook / section 都可选，做模糊过滤）
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" find --query 关键词 --notebook 概率论 --section 每日学习

# 看某页文字（输出 TITLE|… 和 TEXT|…）
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" show --page-id "PAGE_ID"

# 往已有页追加文字（不删原有内容）
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" append --page-id "PAGE_ID" --file note.md

# 覆盖页面正文文字（只删“文字型 Outline”，手写墨迹和嵌入文件保留）
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" replace --page-id "PAGE_ID" --file note.md

# 新建页面并写入
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" new --notebook 概率论 --section 每日学习 --title "标题" --file note.md

# 只改页面标题
python "$HOME/.dsh/skills/onenote/scripts/onenote_text.py" settitle --page-id "PAGE_ID" --title "新标题"
```

`find` 输出格式：`PAGE|笔记本|分区|页名|PAGE_ID`。

### note.md 格式

一个 UTF-8 文本文件，只支持三种写法：

```markdown
# 页面标题
一行正文 = 一个段落
- 短横线开头 = 项目符号
```

## 在 DSH 沙箱里运行（重要）

脚本读写的是**本机桌面版 OneNote**（COM）和 `%LOCALAPPDATA%\Microsoft\OneNote\16.0`，在 DSH 的 `workspace-write` 受限沙箱里跑不通：

- 沙箱里启动的 `ONENOTE.EXE` 继承受限令牌，写不了自己的数据目录，会卡在「很抱歉，OneNote 正在清理上次打开之后的内容」然后崩溃（事件日志异常代码 `0x01483052`）。
- 沙箱里 `Get-Process ONENOTE` 看不见沙箱外已打开的 OneNote；连接它的 COM 也会超时。
- 所以用 `ops_bash` 跑脚本时要传 `sandbox_permissions: "danger-full-access"` + `justification`。脚本检测到数据目录不可写会**立刻**返回 `ERR_SANDBOX_RESTRICTED`（exit 3），不会干等 30 秒 COM 超时；带权限重跑同一条命令即可。
- 非沙箱下脚本会自动启动 OneNote（若未运行）并等主窗口 `Framework::CFrame` 出现（最多 30 秒）；启动阶段的进度窗/弹窗不会去关。主窗口就绪后才会自动 `WM_CLOSE` 挡 COM 的 `NUIDialog`（如「共享」弹窗）。

常见退出码：`ERR_SANDBOX_RESTRICTED`(3)、`ERR_ONENOTE_STARTUP_FAILED`(4)、`ERR_ONENOTE_STARTING`(5)、`ERR_COM_CREATE`(6)、`ERR_TIMEOUT`(124)。

## 能力与边界

- 能写：页面标题、正文段落、项目符号。
- 暂不支持：表格 / 图片 / 编号列表（可在 `scripts/onenote_text.ps1` 的 `New-OutlineXml` 里扩展）；换行、`**加粗**` 等 Markdown 语法不解析，会原样写入。
- 不能把文字变成手写墨迹（墨迹是 InkDrawing）；只能往手写页旁边追加文字层。
- 只改本机 `.one` 文件，不需要 OneDrive 客户端；同步到云端用 OneNote 自带的“共享 / 移动到 OneDrive”。
- `replace` 只删除包含文字（`<one:T>`）的 Outline，不动手写笔迹和嵌入文件。
- 写入失败报 `0x80042030`：OneNote 就绪后仍开着模态弹窗（如「共享」）挡住 COM。脚本只在主窗口已就绪时自动关闭 `NUIDialog`，重试一次；仍失败时输出会带 `open_windows=…`。
- 写入 schema 固定用 `xs2013 = 2`；`0`/`1` 会报 `0x80042001`。
- `append` 每次加一个独立 Outline，不要对同一页连发几十次；一段话写成一个 `.md` 一次写入最省事。

## 仓库结构

```
SKILL.md                    # DSH 技能说明（读写两个通道、命令、坑）
scripts/onenote_text.py     # 参数解析 + markdown-lite → JSON 规格 → 调 PowerShell
scripts/onenote_text.ps1    # OneNote COM 读写实现（带 UTF-8 BOM）
```

## 实现要点

- `onenote_text.py` 组织 JSON 规格，调 `onenote_text.ps1 -SpecJson`。
- PS 脚本：`New-Object -ComObject OneNote.Application`、`GetHierarchy('', 4, [ref]$xml)` 找笔记本/分区/页面、`GetPageContent` 取页面 XML，改完 `UpdatePageContent($xml, [DateTime]::MinValue, 2)`。
- 新建页：`CreateNewPage($sectionId, [ref]$newId, 0)` 后立刻 `GetPageContent` 取模板再写。
- 启动/就绪：脚本先探测 `%LOCALAPPDATA%\Microsoft\OneNote\16.0` 可写（否则 exit 3）；用 user32 `EnumWindows` 找 `Framework::CFrame` 主窗口判断就绪，`CProgressDialogWindow` 视为启动中只等不关；无进程时 `Start-Process` 自动启动 OneNote，最多等 30 秒。
- 弹窗处理：只在主窗口就绪后，用 `EnumWindows` 找 ONENOTE 进程可见的 `NUIDialog`，`PostMessage(hwnd, 0x0010)` 关闭。
- Windows PowerShell 5.1 读取无 BOM 的 UTF-8 脚本会按 ANSI 解析导致中文乱码/语法错误，所以 `onenote_text.ps1` 必须保留 UTF-8 BOM。

## License

[MIT](LICENSE)
