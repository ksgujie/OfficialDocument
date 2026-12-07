# 文件排版工具（AutoHotkey v2）

基于 GB/T 9704-2012 的 Word/WPS 文件排版工具。仓库不是常规工程：**没有构建、包管理、测试、lint 或 CI**，只有一个主脚本 `公文排版.ahk` 和配套文档；版本历史交给 Git。

## 先读这些

- `公文排版.ahk`：唯一主程序，文件名固定、不带版本号；约 5600 行，全部逻辑在这一个文件里。
- `公文排版整体情况概览.md`：跨账号接续文件（进度、下一步、风险、验证命令），换模型接手时**先读它**。
- `README.md`：面向用户的行为说明和逐版本更新日志。
- `备忘录.txt`：用户的 10 条协作约定（中文交流、先规划等）。

## 修改流程（用户的硬性约定）

1. 先只做规划，**得到用户明确同意后才写代码**。
2. **不按版本另存文件**：始终改 `公文排版.ahk` 本身；版本历史用 Git 提交/标签管理。
3. 每次改程序都要提升版本号并同步三处：文件头 `V6.8.x`、`global APP_VERSION := "6.8.x"`、文件头「修改记录」新增一条；再更新 `README.md` 的「当前版本」和概览。
4. 代码必须写**详细中文注释**，尤其解释非直观的 COM/Word 操作和边界条件。
5. **每次改完 `.ahk` 必须重新编译 `公文排版.exe`**（用户 2026-12-02 要求；命令见下节），验收以 exe 标题栏版本号为准。
6. 改完要更新 `公文排版整体情况概览.md` 第 2/5/7/9 项，**自动运行程序**供用户测试，并做一次本地 Git 提交（不 push）。
7. 只有确实修改了代码时，回复的最后一行才写 `已完成`；纯讨论/文档不需要。

## 运行与验证（AHK、Git 都不在 PATH）

```powershell
# 编译（每次改完 公文排版.ahk 后必须执行）
& 'C:\AutoHotkey\Compiler\Ahk2Exe.exe' /silent /base 'C:\AutoHotkey\v2\AutoHotkey64.exe' /in '公文排版.ahk' /out '公文排版.exe'

# 启动 GUI（优先运行编译后的 exe）
Start-Process '公文排版.exe'

# 调试时也可直接跑源码
& 'C:\AutoHotkey\v2\AutoHotkey64.exe' '公文排版.ahk'

# 静默批量：文件或文件夹作为参数；文件夹只扫第一层，~$ 锁文件跳过
& 'C:\AutoHotkey\v2\AutoHotkey64.exe' '公文排版.ahk' '示例.docx' '某文件夹'

# Git（仓库根目录就是当前目录）
& 'W:\git\cmd\git.exe' status --short
& 'W:\git\cmd\git.exe' log --oneline
```

没有测试套件。验证方式：改完先重新编译 exe，把 exe/.ahk 和一份 `.docx` 复制到临时目录，静默跑两次，检查 `公文.log` 是否按“一文件一行”追加；再启动 GUI 让用户测试（标题栏版本号应与 `APP_VERSION` 一致）。`.exe` 已被 `.gitignore` 排除。

## Git 推送代理约定（用户明确要求）

GitHub 直连经常失败（`Connection was reset` / `Failed to connect to github.com:443`）。**不要永久配置 git 代理**，每次 `push` 时按下面规则临时处理：

1. 先探测本机代理端口（用户常用 Clash，端口 `7890`）：
   ```powershell
   Test-NetConnection 127.0.0.1 -Port 7890 -InformationLevel Quiet -WarningAction SilentlyContinue
   ```
2. **端口可用** → 推送命令临时加 `-c` 参数，不改任何全局配置：
   ```powershell
   & 'W:\git\bin\git.exe' -C '<仓库目录>' -c http.proxy=http://127.0.0.1:7890 -c https.proxy=http://127.0.0.1:7890 push
   ```
3. **端口不可用** → 直接 `push`；若报连接失败，提示用户先打开代理软件再重试，不要自行改系统代理或 git 全局配置。
4. 判断推送是否成功以 `git log --oneline origin/main -1` 为准，不要只看 PowerShell 的红色报错（git 正常输出到 stderr 也会显示红字）。

## 日志（v6.8.11 起，v6.8.21 改文件名）

- 文件名固定为程序目录下的 `公文.log`（v6.8.21 起，旧名 `公文排版执行日志.txt` 不再写入），**不带日期时间，追加写入，不覆盖**。
- 每个文件处理完立即写一行，成功、失败、成功但有提示都写；全部成功也写。
- 行格式：`时间<Tab>结果<Tab>文件路径<Tab>说明`；说明中的换行/Tab 会替换为空格，保证严格一行。没有说明时省略第四列。
- 写入函数是 `AppendExecutionLog()`；`SanitizeLogField()` 负责清理字段。旧的覆盖式 `WriteLogFile()` 已删除。
- 排版失败先查日志。最常见原因是目标文档正被 Word/WPS 打开（“文件被占用”）。

## 设置与数据（全部在注册表）

- 设置只在 `HKEY_CURRENT_USER\Software\DocFormatTool`，**没有 `config.ini`，也不要再引入**。
- 子项：`Margins`、`PageNumber`、`FontScheme`、`Options`、`Profile`、`Profiles\<方案名>`、`FontSchemes\<方案名>`。
- 当前方案参数同时写在顶层键，排版逻辑读顶层键；`Profiles` 保存整套方案。内置只读方案名为「党政机关公文格式」。
- 导出设置：GUI「设置 → 导出当前所有设置」生成程序目录下的 `公文排版设置.reg`；换机双击导入后重启。
- 备份默认在 `A_MyDocuments\文件排版备份`，文件名 `原名_yyyyMMdd_HHmmss.ext`；任务列表右键可恢复最近备份。

## 架构要点

- 入口在 `公文排版.ahk` 末尾：有命令行参数 → `AppendTasksToQueue()` + `RunSilentProcessing()`；无参数 → `ShowGUI()`。
- 两条排版流水线：GUI 列表用 `RunGUIProcessing()`，静默/右键用 `RunSilentProcessing()`；两者最终都调用 `FormatWordDocument()`。
- `FormatWordDocument()` 是核心引擎：校验占用 → 备份 → 打开文档 → 自动编号转文本 → 页边距 → 清理空段 → 表格保护快照 → 识别大标题/副标题块/主送/正文/附件/落款/日期 → 页码 → 保存/PDF → 恢复表格。
- `GetWordApplication()` 按 **WPS（Kwps / WPS）优先、Microsoft Word 最后** 的顺序尝试 COM，并记录后台 PID 到 `ManagedWordPIDs`。
- GUI 主窗口在 `ShowGUI()`；方案参数编辑在 `OpenProfileEditor()`；字体/版式偏离国标时用红色星号标记。
- 多实例通过 `%TEMP%\DocFormatTool_TaskQueue.txt` 和 `DocFormatTool_Queue.lock` 串行化，锁超过 30 秒视为陈旧。

## 编辑注意事项

- 源文件是 **UTF-8（无 BOM）+ CRLF**。改动时保持原编码和换行；用 PowerShell `Get-Content` 看中文可能乱码，先设 `[Console]::OutputEncoding=[Text.Encoding]::UTF8`，或直接用 read 工具。
- 只在 `.doc`/`.docx` 上工作，跳过 `~$` 开头的 Word 锁文件。
- 文档被占用时不要强行改：提示用户关闭 Word/WPS，或让用户点「结束后台排版进程」（只杀程序自己启动的 Word）。
- 表格保护选项 `OptProtectTable` 勾选时会先快照、排版后恢复表格格式；取消勾选才按方案统一表格字体字号。
- 改右键菜单相关代码时注意：未编译运行 `"<AutoHotkey路径>" "<脚本路径>" "%1"`，编译后运行 EXE；路径修复逻辑在 `CheckAndRepairContextMenuPath()`。

## Git 状态与版本管理

- 仓库已于 2026-12-07 初始化，分支 `main`；首次提交 `af888ba`（v6.8.37），之后按版本继续本地提交。
- **不再按版本另存 `.ahk`**：只改 `公文排版.ahk`，版本号写在文件头和 `APP_VERSION`；回滚用 `git revert` / `git checkout -- 公文排版.ahk`，里程碑用 `git tag`。
- 仓库本地身份 `文件排版工具开发 <docformat@local>`，`core.autocrlf=false`（保证 UTF-8 无 BOM + CRLF 不被改写）；未改全局 Git 配置。
- `.gitignore` 已排除 `*.log`、`*.reg`、`.doc/.docx`、`.pdf`、`.exe`、`~$*`、`*备份*/`、`.opencode/`；不要提交这些生成物。
- 没有配置远程仓库；只做本地提交，push 需用户另行确认（代理规则见上）。
