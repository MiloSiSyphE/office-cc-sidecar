# PowerPoint Live v1.4.4 Windows 真机复测

前次实测为 v1.4.3 提交 a0ce15c，Windows x64 ZIP 的 SHA-256 为 88e486ab95e9633f0a661ecb313913cc98cc86bbe1836a2dbb26139b7a83a86c。系统版本为 Windows 10.0.26300 x64、Office 16.0.20625.20254 x64、PowerShell 7.6.9、Claude Code 2.1.358。现场 B6 已手工保存到源 XLSX 左表，右图保留旧值。收尾被一处幻灯片 XML 差异拦截，失败后持续自动发起候选稿。保存和重连后刷新仍触发旧的 Saved 状态保护。初次生成的 SVG 和表框长宽比也不一致。

先用真实 Sidecar 完成下面的界面验收，再运行脚本对照。分别记录两组结果。

## 真实 Sidecar

1. **新建与本地导入。** 完整解压 v1.4.4，双击 PowerPointLive.exe。新建唯一空白文稿。在加号菜单选择本地 Excel，使用包内 examples/W27.xlsx 的 TrendBlock，添加为 @1。用已登录的 Claude Code 发送「从 @1 用 data_insert 做一组嵌入 Excel 源表和双轴原生图表，贡献率设为次轴」。保留实际工具记录。截图记录第 1 页初始布局与侧栏右下角的 Contact：Milo Zhuang。
2. **记录初始状态。** 左表 B6 应为 13,205.40、格式 ID 4，D6 为 23.61%、格式 ID 10。截图核对表头样式、数值的正常比例和表图间距。双击表进入原位 Excel，核对标准格式与原生可编辑性。导出初始 PPTX。
3. **手工提交后收尾。** 在原位 Excel 的 B6 输入 13305.40，按 Enter，在网格和公式栏确认新值。单击幻灯片空白退出。使用侧栏「完成 Excel 编辑」，若已自动完成则记录状态。左表应显示 13,305.40，D6 保留 23.61%，源表回到双击前记录的正常位置和尺寸，并出现「待刷新」。右图应仍为 13,205.40。导出同步前 PPTX。
4. **保存、重连、刷新和回退。** 在侧栏先「保存工作副本」，再「重新连接工作副本」。点「刷新图表」，也可选中右图让 Claude 调用 chart_sync。右图在这一步更新到 13,305.40，次轴保留。导出同步后的 PPTX。在侧栏回退刷新，左表仍为 13,305.40，右图为 13,205.40。将导出稿重开后核对双工作簿独立、金额和百分比格式可读。
5. **长表和宽表。** 用本地 XLSX 或下方剪贴板样本，在另一页建立 12 列、30 行以上的长宽表配对。截图对照默认 4 列、6 行表和长宽表，检查字号、列宽、行高和预览范围提示。长宽表双击后核对内嵌工作簿仍含完整区域。手工更新前几行并退出，确认新预览仍有表头、格式和正常字形。
6. **窗口。** 记录整个过程的可见 PowerPoint 编辑窗数。候选稿在隐藏窗口验证，交接时峰值应为 1。保持其它对照文稿和 Excel 工作簿独立。记录是否恢复可操作锚点。

在 PowerShell 生成长宽表剪贴板样本。在侧栏粘贴并发送「用这份数据做嵌入 Excel 源表与原生图表」。

~~~powershell
$rows = @((@('月份') + (1..11 | ForEach-Object { "指标 $_" })) -join "`t")
$rows += 1..40 | ForEach-Object {
    $r = $_
    (@("M$r") + (1..11 | ForEach-Object { $r * $_ })) -join "`t"
}
Set-Clipboard -Value ($rows -join "`r`n")
~~~

## 脚本对照

在 ZIP 所在目录核对 SHA-256，余下命令在解压目录运行。

~~~powershell
Get-FileHash .\PowerPoint-Live-v1.4.4-Windows-x64.zip -Algorithm SHA256
.\PowerPointComBridge.exe --self-test
.\tests\windows-smoke.ps1 -WeeklyOnly -ManualOle
.\tests\windows-smoke.ps1 -WeeklyOnly -ManualOle -ManualOleConflict
.\tests\windows-smoke.ps1 -WeeklyOnly
.\tests\windows-smoke.ps1 -LifecycleOnly
.\tests\windows-smoke.ps1 -ClaudeComOnly
.\tests\windows-smoke.ps1 -BindingOnly
.\tests\windows-smoke.ps1 -RegressionOnly
.\tests\windows-smoke.ps1 -ChartConversionOnly
.\tests\windows-smoke.ps1 -CleanupProbe Cancel
.\tests\windows-smoke.ps1 -CleanupProbe Failure
~~~

- ManualOleConflict 在验证时保存一处实际幻灯片编辑。收尾应保留当前锚定稿，显示稳定提示并停止后台候选。等候数秒后核对只有一条该冲突的修订失败，再明确请求收尾，确认修改保留。
- LifecycleOnly 保留已保存内容冲突、仅改变 Saved 标志及三种交接故障对照。采样文件期望 peakVisible 为 1、lastVisible 为 0、clean 为 true。CleanupProbe Failure 有意引发失败，仍需报告清理结果。
- WeeklyOnly 独立验算 B6/D6 数值、格式、源表几何、预览比例、回退和重开。若 Office 将 SVG 转为原生预览，需截图核对 EMF 显示。ClaudeComOnly 核对真实模型的跨页引用、注册 text_edit、局部字符 PowerShell COM 和本地 Excel 格式。

## 回传证据

保留初始、收尾前后、同步和回退的 PPTX。回传真实侧栏截图、工具记录、页与形状 ID、源表 X/Y/W/H、原生 XLSX 值与数字格式、窗口时序、包版本及 SHA-256。

在 verify_anchor_content 日志核对 changedParts、bookkeepingParts 和 slideChanges。slideChanges 指向部件、对象 ID 和字段路径，并标出可接受的 OLE 预览/图框缓存差异或保留的内容冲突。源表位置尺寸仅在两次现场 COM 几何一致时可作为保存时的表示差异。若仍失败，回传这一阶段的字段日志和 HRESULT。记录 excel_edit_finish 的 paused 状态，核对背景候选和日志停止增长。
