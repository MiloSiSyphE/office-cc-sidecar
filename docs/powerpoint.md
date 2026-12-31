# PowerPoint Sidecar 开发说明

[返回入口](../README.md) · [通用要求](office-sidecar.md) · [执行协议](protocol.md) · [验收用例](acceptance.md) · [v1.4.4 复测包](../releases/powerpoint/v1.4.4/) · [当前实现](../powerpoint/README.md)

**目标环境**　Windows x64、桌面 PowerPoint、本地桥接进程。以下是开发要求，尚未代表任何版本通过实机验收。优先复用现有桌面壳、会话、审批、日志和恢复机制，PowerPoint 适配器负责对象解析、原生编辑与核验。

**第一个可交付动作**　用户固定 A 中的一条折线，切到另一份演示文稿 B，再要求「把刚才选的净成交额折线改成 1.5 磅」。只允许原位修改 A 中指定系列的线宽。B 的内容和当前选区保持原样。用此动作打通从固定到恢复的全流程，再做整页美化。

## 1. 交付次序

| 阶段 | 实现范围 | 通过条件 |
| --- | --- | --- |
| P0 · 只读 | 导入本地 `.pptx` 工作副本、显式连接已打开的原件、窗口选择、固定和失联处理、追加引用 | 从实际分发包启动，无需模型即可验证桥接读取、换窗隔离、关闭失效和重新固定。现场失败时先修复连接 |
| P0 · 标准编辑 | 在工作副本中修改可唯一识别的原生图表系列线宽，支持写前快照、读回、局部失败提示和恢复 | 完成 PPT-01、PPT-02 及相应通用检查。原件写入单独启用并验收。尚未支持的对象明确提示只读或不可用 |
| P1 · 高级模式 | 跨页样式引用、用已授权数据核对目标图、标题追加范围、分批改动、局部重试、保存重开与视觉检查 | 通过 PPT-03、PPT-04、ADV-01 至 ADV-03。每项结论标明实机、模拟或文件检查 |
| 扩展 | 新建幻灯片、嵌入数据编辑、表格单元格、组合子项、母版与版式 | 各自增加能力探测、权限范围和回归样例。未验证前不得降级为整页截图、解组或重建原对象 |

## 2. 固定文稿、窗口与对象

### 文稿绑定

1. 用户选定编辑窗口后，从该 `DocumentWindow.Presentation` 取得确切实例。校验窗口、进程、文稿路径、实例身份与可编辑性。为每次连接生成新 `bindingId`。同一文稿有多个编辑窗口时，选区仍归用户选定的窗口。
2. 建议由桥接进程内一个有消息循环的 STA 线程持有原生对象并串行执行。各客户端经进程间通信传入绑定和引用标识。禁止跨进程传递裸指针。比较 COM 身份时先将代理置于同一 STA，再核对规范 `IUnknown`。任何额外进程均须走实机读回验证。
3. 提示「已固定」前，让实际工具客户端按绑定重新读取同一文稿及页标识。失败时保留原窗口与已有工作副本，展示失败阶段和重试按钮。不得通过 `ActivePresentation`、同名文件或当前焦点找替身。
4. 监听关闭、窗口变化和放映事件，写前再次检查。关闭、另存产生身份变化、原窗口丢失或桥接断开时暂停，拒绝迟到的回调、批准和重试。放映、母版视图、受保护视图、嵌入对象编辑或模态对话框期间，首版暂停普通页面写入。回到编辑窗口后复核身份及内容。不得擅自结束放映、关闭弹窗或降低保护。

### 引用解析

`WindowSelectionChange` 只触发刷新。先核对来源窗口与文稿，再从固定窗口读取 `Selection`。切换幻灯片可能清空选区，已追加的引用必须独立保留。跨页读取无需导航或抢焦点。

| 类型 | 追加时记录 | 执行时的处理 |
| --- | --- | --- |
| 幻灯片 | `SlideID`、当时页码、预览 | 用 `Slides.FindBySlideID` 在固定文稿内重取。插页或重排后更新显示页码。若用户明确要求当前第 N 页且含义变化，先澄清 |
| 形状、占位符、组合子项 | 所属页、从外层组到子项的 `Shape.Id` 路径、类型、占位符用途 | 逐层核对 `GroupItems` 与目标身份。名称仅辅助展示。解组、重组或删除后新建同名元素时，无法证明身份则重新选择 |
| 文本片段 | 所属形状、原生文本起点与长度、上下文校验值 | 编辑前重新定位并比对片段。文本漂移或选区仅有光标时，不得扩大到整个文本框。混合字体、项目符号和超链接应保留 |
| 图表及系列 | 图表形状、关联数据类型、系列名称、类别顺序与数据来源特征 | 检查 `HasChart` 和 `SeriesCollection`。系列序号可变。重名、同图多系列或当前点身份有歧义时给出候选，不得默认第一个 |

引用卡片展示「当前页码 · 对象名 · 用途」，支持别名、定位、移除和重新选择。示例中的第 2、5 页仅表示初始位置。每个 `refId` 都受 `bindingId` 约束，`revision` 由适配器生成，仅作版本比对。每批写前复核相关引用，发现用户改动先展示差异。对本轮已验证的自身写入更新预期版本，避免下一步误判。角色 `source`、`style` 只读，`auto` 须在写入前消除歧义。只允许向计划中已授权的 `target` 写入。

## 3. 一条指令验证高级模式

在仓库根目录用 `python tools/make_fixture.py A.pptx` 生成练习文稿，选择尚不存在的文件名。用 [weekly.csv](../examples/weekly.csv) 做已授权的合成数据来源。另备不同目录下的同名文稿作为误写对照。标准编辑和高级模式各用一份初始副本，避免前一项测试预先完成后一项的线宽修改。

第 2 页图表 `StyleGuide` 用支付额 `paid_usd` 作图，参考线为 `#365ACB`、1.5 磅。第 5 页原生折线图 `NetTrend` 用净成交额 `net_usd` 作图，初始为 `#576778`、1.0 磅。标准任务只改线宽，须保留 `#576778`。下面的高级任务还会修改颜色。两次均须保留净成交额系列、独立标题框 `ReportTitle` 和演讲者备注。名称供测试者找对象，固定后按真实身份解析。

> 参考第 2 页的折线样式，核对第 5 页全站每周净成交额，只改这条线的颜色和粗细。告诉我第 9 周数据对不对，其他内容保持原样。

1. **规划。** 自动选择高级模式，说明需要跨页取样并对照独立数据。第 2 页图表为 `style`，十二周数据为 `source`，第 5 页指定系列为 `target`。只提取线色和线宽，保留目标文稿的主题、母版、标题和其他系列。不能发送整份文稿或未引用的备注来替代必要上下文。
2. **核对。** 按周标签而非索引盲取数据，核对 W01 至 W12 的顺序、单位和数值。全站 W09 应为 29,519.42 − 6,771.11 = 22,748.31 美元。如果第 5 页变成 29,519.42，说明误用了参考图的支付额，验收失败。若现有图表值有误，报告差异。用户只要求改样式，不得改数据、换系列或刷新外部源。
3. **范围分支。** 若用户同时要求修改独立标题，首次写入前显示「还需修改第 5 页的标题框」，提供「追加标题并继续」和「取消本轮」。取消时两个对象均未改变。已确认的范围不自动包含整页、母版或关联 Excel 文件。
4. **执行。** 在同一 `turnId` 下创建恢复点。用专用批量操作原位更新系列，按 `stepId` 回读成功项。若标题写入失败，保留已验证的线条样式。重试先核对当前标题和图表版本，仅补未完成的步骤。超时后先读回实际状态，禁止无条件重放。
5. **交接。** 回执中区分「样式已应用」「数据已核对」「数据有差异」「视觉未核实」。明确哪一项还需处理。停止后不再发起下一笔写入。若有未确认的在途操作，先显示「正在确认最后一步」，确认结束后才提示「可以继续编辑」。

**关联 Excel 的边界。** 用 `ChartData.IsLinked` 区分外链与嵌入数据，读不到就标记未知。纯样式操作无需打开数据工作簿。外链图默认不刷新、不改源文件、不解除链接。后续若实现嵌入数据写入，须显式声明该目标。PowerPoint 的 `ChartData.Workbook` 访问需要先调用 `Activate()`，可能激活 Excel 窗口。必须校验返回的确切工作簿，禁止接管用户当前活动的 Excel，禁止全局退出 Excel。源数据未取得时只报告已核对的图表值。

## 4. 交付前留三类证据

- **原生对象。** 对比修改前后对象类型、系列名称和数量、十二个类别与值、轴、线宽、线色及数据链接状态。标题、备注、参考页、非目标形状、母版、动画和相对堆叠顺序应保持原义。对照文稿仅由独立测试程序检查，执行端不采集未绑定文稿内容。
- **渲染。** 按文稿实际宽高比导出前后页图，同尺寸对照目标区域及周边。核对越界、被遮挡的标签、文本溢出、主题色和字体替换。保留原有设计性重叠。静态页图无法证明动画、媒体和可编辑性，分别用放映与原生对象检查。页图留在本地，未经明确授权不发送给模型或写入导出日志。
- **持久化与恢复。** 写前可用固定 `Presentation.SaveCopyAs` 在受控目录生成唯一快照，核实快照成功后才写入。用专用测试副本保存重开并重新固定，复核对象、图表可编辑性与备注。恢复时保留当前版本并显式选择恢复副本。外部文件更改不在文稿快照的恢复范围内。对无法验证的项目记录原因。

## Microsoft Learn 接口依据

- [Office 线程与忙碌处理](https://learn.microsoft.com/en-us/visualstudio/vsto/threading-support-in-office?view=vs-2022) · [COM 对象身份](https://learn.microsoft.com/en-us/windows/win32/com/rules-for-implementing-queryinterface)
- [DocumentWindow.Presentation](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.documentwindow.presentation) · [WindowSelectionChange](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.application.windowselectionchange) · [Selection 的生命周期](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.selection)
- [SlideID](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.slide.slideid) · [FindBySlideID](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.slides.findbyslideid) · [Shape.Id](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.shape.id) · [GroupItems](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.shape.groupitems)
- [ChartData.IsLinked](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.chartdata.islinked) · [ChartData.Activate](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.chartdata.activate) · [ChartData.Workbook](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.chartdata.workbook)
- [Presentation.SaveCopyAs](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.presentation.savecopyas) · [Slide.Export](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.slide.export)
