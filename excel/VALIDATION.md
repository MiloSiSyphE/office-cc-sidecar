# Excel CC Sidecar v0.7.4 界面检查

2026 年 12 月 31 日　·　Windows x64 免安装预发布版

1. 运行 `Excel CC Sidecar v0.7.4.exe`，确认标题只显示应用名。检查欢迎页、工作簿对话及设置页的右下角，切换界面语言后联系信息应保持不变。
2. 将窗口收窄至 280 像素，核对联系人和版本号完整可见，权限、发送和日志按钮仍可使用。
3. 核对仓库及安装包内的说明文件只介绍产品和使用方法，未附个人信息。

界面自动化使用模拟 IPC。桌面 Excel、Claude Code 及连续回退的实机验证范围沿用下方记录。

---

# Excel CC Sidecar v0.7.3 界面与署名验证

2026 年 12 月 31 日　·　Windows x64 免安装预发布版

本版从 Excel Live Sidecar 更名为 Excel CC Sidecar，保留原应用标识、偏好目录、语言设置键、MCP 服务名和工作簿绑定协议。下方历史版本记录保留原名。

- 构建与前端测试通过，`npm test` 共 56 项。模拟 IPC 的 Chromium 界面测试通过，覆盖欢迎页、已固定工作簿、选区、设置、回退和中英文切换。
- 界面测试核验网页与 Tauri 窗口标题均为 **Excel CC Sidecar**。欢迎页、Chat 和宽屏布局右下角常驻署名。最窄 280 像素时左侧缩为版本号，署名仍完整可见。
- 本地 .NET 8 桥接检查通过 854 项，MCP 协议测试识别 49 个工具。Windows MSVC 目标的 Rust 测试代码通过编译检查。

## Windows 桌面复核步骤

1. 完整解压便携包到新目录，运行 `Excel CC Sidecar v0.7.3.exe`。确认标题只含应用名，右下角显示当时的署名。
2. 导入样本并继续对话，滚动消息、切换中英文、打开设置和调整窗口宽度。确认名字没有被截断，仍可使用权限、发送和导出日志按钮。
3. 升级时核对原有偏好及语言设置。按下方 v0.7.2 的桌面步骤复核连续回退。界面模拟与桥接协议检查无法验证真实 Excel 和 Claude Code 的多窗口联动。

---

# Excel Live Sidecar v0.7.2 回退验证

**修复目标**　写入回退成功后，新锚点必须属于本轮快照生成的恢复副本。原件保持打开，之前的对话仍可继续。仅回退对话时工作簿身份不变。

## 本次自动化验证

- 前端构建通过，`npm test` 通过 56 项。Chromium 中用模拟 IPC 执行 `npm run test:ui`，覆盖旧窗口事件迟到、连续回退和恢复后发送。
- Windows MSVC 目标通过 `cargo check --tests --locked --target x86_64-pc-windows-msvc`。在 Linux 直接引用 binding、import、rewind、execution_log 模块运行的 28 项 Rust 测试通过，未在 Windows 执行完整 Rust 套件。
- .NET 8 的 BridgeChecks 通过 854 项检查。MCP 协议测试通过，确认注册 49 个工具，未使用真实 Excel。
- Windows x64 主程序经 GNU 目标交叉编译，启用 Tauri 内嵌前端。便携包同时包含 WebView2Loader.dll 及独立的 .NET 8 win-x64 桥接程序。

## 桌面验收步骤（待 Windows Excel 实测）

1. 导入样本副本 A，打开另一份同名工作簿 B。展开顶部固定信息记录 A 的路径和绑定 ID。启用 A 的会话放行。
2. 发送「把 Raw 第一行表头填充改为蓝色」。完成后再单独发送「把刚才的蓝色改为橙色」。在第二轮结束后切到 B，点「回退上轮 → 回退并固定副本」。
3. 确认恢复副本 C 在独立窗口中打开，表头为蓝色。A 仍为橙色，B 没有变化。C 的路径与回执一致，绑定 ID 和工作簿 ID 已更新，旧引用与临时许可清空。第一轮对话仍在，第二轮问题回到草稿。
4. 等选区监听就绪。只在 C 中选中表头，添加引用并只读询问颜色。回退只读问题，核实路径和绑定 ID 均未变。再次回退第一轮写入，确认得到新的恢复副本 D，表头回到原样。关闭 A、C 后继续在 D 提问。
5. 用一份新样本分别验证取消回退、打开恢复副本时关闭该副本、Claude 初始化失败、手动切换到 B。取消或失败时不得消耗原轮次或向错误文件发送操作。主动换文件应新开会话。
6. 导出脱敏日志，按轮次检查恢复绑定和随后一次发送的 ID。写入回退成功应看到 `rewind.rebound`，失败应有 `rewind.failed`。只读回退不生成新工作簿。

自动化覆盖了恢复副本身份、跨轮历史、延迟事件、连接中断、重复发送和界面状态。模拟通信和文件验证不能替代以上桌面验收。

---

# Excel Live Sidecar v0.7.1 测试记录

2026 年 12 月 31 日　·　Windows x64 免安装测试版

本次优先解决 v0.7.0 无法固定工作簿的问题，并增加中英文切换。已完成交叉编译、可移植测试、界面模拟和压缩包校验。**发布阻断项仍需 Windows 桌面 Excel 实测。** 现有结果不能证明实际绑定、看板、审批次数或回退已经通过。

## 先验证固定，再测看板

1. 确认来源可信、组织允许运行未签名应用。右键 ZIP，打开「属性」，如有「解除锁定 / Unblock」则勾选并应用。全部解压到新的本机目录，保留 bin 和 resources。
2. 运行 Excel Live Sidecar v0.7.1.exe。默认中文。核对首页与设置的版本信息。点工具栏或设置里的 EN 可切到英文，点「中文」切回。设置保存在本机 WebView。系统控件、原始外部错误、工作簿内容、对话原文、偏好文本和离线教程保留原语言。
3. 点「＋」导入随包 CBT_Live_Raw.xlsx。应只打开一份新工作副本，顶部显示「已固定」、文件名和「副本」。先选 Raw 的 B2，确认 Chat 的预览随之更新。切换 Excel 窗口，检查固定文件名与预览仍指向这份副本。
4. 若显示「Excel 已打开，但固定失败」，展开卡片查看路径、进程、窗口、阶段和 HRESULT。先关闭 Excel 模态弹窗并退出单元格编辑。点「重试固定已有副本」，不要再次点「＋」。原件对应「重试固定所选原件」。重试不得新建副本或新开 Excel。关闭、另存或重开同路径文件后，必须拒绝接管替代实例。
5. 打开一份已保存的样本，用「连接」选择指定路径、进程和窗口。应显示「原件」。本入口会直接编辑所选文件，不提供副本放行。用另一个同名工作簿测试前台切换，确认不读写另一份。
6. 在练习副本的 Raw 表手动隐藏第 5、9 行及 C 列。重新诊断应有 2 行、1 列，三个地址都能看到。重复一次，再取消隐藏复查 0 行、0 列。失败范围应显示未知，不能计入 0。
7. 回到一份干净的工作副本，打开「副本权限」勾选「本次会话放行此副本的 Excel 操作」，点「完成」。选择「高级」，发送 Tutorial.html 首页唯一的综合看板指令。先等完成再动控件。此流程仍需记录实际耗时、弹窗和失败次数。

| W09 复核场景 | 样本基准 | 桌面验收位置 |
| --- | ---: | --- |
| UK、全部品类 | USD 6,594.24 | 联动计算 D10 |
| UK、腕表、支付单量 | 26 单 | 联动计算 H10 和右图第 9 个点 |
| 全站、全部品类 | USD 22,748.31 | 联动计算 D10 |

这些是原始样本和独立公式重算的参照值。未将它们记为桌面看板已通过。另测只固定 B3 后要求恢复站点和品类，需要先询问是否追加 E3。确认前两格应都不改变。

## 证据和修正

v0.7.0 的五次界面尝试都没有进入已固定状态。两份手动连接异常栈均在检查 Raw 之后失败，错误为 IRunningObjectTable.Register 的 0x80070057。导入入口的报错文本相同，未取得单独的导入调用栈。工作簿列表成功区分两份同名副本，文件完整性检查通过。故障发生时尚未发送模型请求。

旧版直接向运行对象表注册 Excel 进程提供的工作簿代理。这与跨进程代理用于表封送时可能返回 E_INVALIDARG 的已知限制相符。现场未对每个参数做隔离实验，尚不能确认唯一原因。参考 [Microsoft KB 148374 存档](https://ftp.zx.net.nz/pub/archive/ftp.microsoft.com/MISC/KB/en-us/148/374.HTM)、[对象注册](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-irunningobjecttable-register)和[绑定上下文参数](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-ibindctx-registerobjectparam)。

v0.7.1 用桥接 STA 本地创建的 IBindCtx 保存 Workbook，运行对象表只注册该上下文。仍使用 ItemMoniker 和标志 1。注册后读回参数，在同一 STA 比较 IUnknown，再通过独立只读桥接进程执行监听器和 MCP 使用的连接检查。核对完成后才发布绑定。校验不通过时不退回前台工作簿。重试仅向持有原工作簿的同一桥接进程发命令，核对身份并重新诊断。退出时先使存活标志失效，随后撤销注册并释放引用。

## 实际运行的测试

| 项目 | 结果和边界 |
| --- | --- |
| 构建及归档 | 两份 EXE 均为 Windows x64 PE。ZIP 7 个成员经过解压、CRC 和逐文件校验。主程序版本信息与桥接托管程序集均包含当时的署名。未签名 |
| C# | 854 项检查通过，其中 73 项覆盖注册、读回、错误、身份不符、撤销和重试。注册接口使用替身，不模拟 Windows 对象封送本身 |
| Rust | 61 项可移植测试通过，包含原进程重试、旧令牌、原件与副本隔离、日志字段筛选。Windows 目标 Clippy 无警告，测试程序交叉编译通过 |
| 前端 | 52 项单元测试通过。Chromium 加载生产构建，模拟 Tauri 通信验证中文默认、切换和重载、草稿、权限、重试、样式、引用和回退界面。设置页另测 300 至 420 像素宽度 |
| v0.7.0 证据回放 | 将 report.jsonl 中实际 findings、visibility、issues、partial 和 failures 输入模拟诊断回包。重复显示 Raw!5:5、Raw!9:9 和 Raw!C:C。追问包含两个隐藏行范围和 C 列。独立诊断计数 2 和 1 来自原实测 |
| Claude Code | 从发布包解出 ExcelComBridge.dll，与构建文件逐字节一致。用本机 CLR 跑协议测试，Claude Code 2.1.358 返回 auto 和连接成功，识别 v0.7.1 的 49 个工具。权限流程使用模拟模型和 Excel 工具响应 |
| 公式 | HyperFormula 3.1.0 独立计算 82 组、13,642 项断言通过。72 个看板公式、131 个计算表公式。约 0.84 秒，不计模型和 Excel |
| 教程 | 22 个页面、16 张模拟界面示例。1366、390、320 像素检查通过，复制指令、打印、示例筛选及内嵌 Raw 下载一致性通过 |

## 日志和 Windows 复测

底部「导出日志」保存 JSONL。重点查看 binding.failed 的 stage 和 hresult，以及 binding.retry、binding.verified、binding.closed。register 代表注册，readback 代表取回，identity 代表对象比对，probe 代表独立进程校验。readback 与 identityMatched 均为 true 且结果为 ready 才应出现已固定。正常撤销检查 revoked 和 cleanupHresult。若出现 binding.cleanup_unconfirmed，请保留该记录。此批日志不包含原始路径与工作簿名，分享完整日志前仍应检查敏感信息。

开发者可在 Windows 解压源码并构建，或把下面的 -Bridge 路径改为便携包 bin 目录内的 ExcelComBridge.exe。第一个脚本仅用临时样本副本，检查导入、直接连接、独立身份读回、两个注册分别撤销和过期 ID 拒绝。第二个脚本使用隔离测试工作簿验证同名和跨窗口读写。运行时无需向 Claude 发送提问。

```powershell
powershell.exe -NoProfile -STA -File .\scripts\anchor-rot-smoke.ps1 -Bridge .\artifacts\ExcelComBridge.exe
powershell.exe -NoProfile -STA -File .\scripts\anchor-smoke.ps1 -Bridge .\artifacts\ExcelComBridge.exe
```

## 文件校验

- Excel-Live-Sidecar-v0.7.1-Windows-x64.zip 共 34,817,396 字节。
- SHA-256 为 `457083c715af796176e119aea53df880a6f1bd992b5bce6253ea1af44c1eeb0a`。
- 原始样本仍为 144 行、12 列、12 周。没有随包分发实测用户日志、原始机器路径或隐藏样例中的用户元数据。
