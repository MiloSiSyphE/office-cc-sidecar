# 更新日志

## [PowerPoint Live v1.4.4](releases/powerpoint/v1.4.4/) · 2026-12-31

- 集成 PowerPoint Live 源码、构建脚本、合成练习文稿和 Windows x64 复测包。
- 细化 Excel 原位编辑收尾和图表刷新时的对象级核验，为失败收尾提供有界重试，并使 SVG 与 EMF 表格预览采用相同布局。

[使用与构建](powerpoint/README.md) · [验证记录](releases/powerpoint/v1.4.4/VALIDATION.md) · [Windows 真机步骤](powerpoint/QA-v1.4.4.md)

## [Excel CC Sidecar v0.7.4](https://github.com/MiloSiSyphE/office-live-sidecar/releases/tag/excel-v0.7.4) · 2026-12-31

- 中英文界面改用相同的联系信息，位置保持在侧栏和设置页的右下角。[查看模拟工作簿界面](docs/images/excel-cc-sidecar-v074.png)。
- 简化仓库首页、使用说明和便携包说明。工作簿、对话、权限和回退逻辑不变。

[软件、源码与校验值](releases/excel/v0.7.4/) · [使用与构建](excel/README.md) · [验证范围](excel/VALIDATION.md)

## [Excel CC Sidecar v0.7.3](https://github.com/MiloSiSyphE/office-live-sidecar/releases/tag/excel-v0.7.3) · 2026-12-31

**Windows x64 预发布版 · 应用更名与界面调整**

- Excel Live Sidecar 更名为 **Excel CC Sidecar**。窗口标题只显示应用名，程序文件、版本信息、离线教程和下载包同步更名。
- 侧栏底部增加常驻信息栏，打开工作簿或滚动对话时仍可见。
- 保留原应用标识、偏好目录、语言设置键和 MCP 服务名。导入工作副本、连接原件、回退和授权逻辑沿用 v0.7.2。

**升级方法**　将 Windows ZIP 完整解压到新目录，保留 `WebView2Loader.dll`、`bin` 和 `resources`，运行 `Excel CC Sidecar v0.7.3.exe`。

[软件、源码与校验值](releases/excel/v0.7.3/) · [使用与构建](excel/README.md) · [验证范围和实机步骤](excel/VALIDATION.md)

## [Excel Live Sidecar v0.7.2](https://github.com/MiloSiSyphE/office-live-sidecar/releases/tag/excel-v0.7.2) · 2026-12-31

**Windows x64 预发布版 · 回退后继续操作同一份工作**

- **修复工作簿失去锚定。** 此前回退一轮写入会打开恢复副本，随后解除固定并关闭刚恢复的对话。现在先保留当前版本和安全备份，再核对恢复副本的路径、窗口与工作簿身份。验证通过后，Chat 和选区监听一起切到恢复副本。
- **保留对话上下文。** 回退时保留之前的轮次，撤回的问题回到草稿。可以接着追问或继续回退。回退只读问题不另开工作簿，手动换文件仍会开启新对话。
- **隔离旧窗口的事件和权限。** 切换到恢复副本时清空旧对象引用和会话临时授权，忽略旧窗口迟到的选区事件。需要继续引用时，在新副本上重新选择对象。恢复验证失败时，程序不会自动改用前台工作簿。
- **便于排查。** 日志增加 `rewind.rebound`，可与 `rewind.failed` 和回退后的绑定 ID 对照检查。

**如何确认改的是哪一份文件？** 点「＋」或拖入文件会创建工作副本，后续对话沿用它。选择「连接已打开的工作簿 → 连接原件」会直接编辑选中的原件。点顶部「已固定」可核对路径。写入回退后，后续修改落在新的恢复副本上，回退前的工作簿仍保留。宏和外部文件的影响需单独核查。

**快速复测**　导入样本，分两次要求把 Raw 表头改成蓝色、橙色。点「回退上轮 → 回退并固定副本」，确认新副本表头恢复蓝色，再要求加粗表头。原工作簿应保持橙色。

**验证范围**　此版未签名。已完成前端单元测试、模拟界面测试、可移植 Rust 测试、桥接检查和打包校验。真实 Windows 桌面 Excel 的多窗口切换及 Claude Code 连续回退仍待验证。

[使用与构建](excel/README.md) · [验证记录与实机步骤](excel/VALIDATION.md) · [软件、源码及校验值](releases/excel/v0.7.2/)

## [Excel Live Sidecar v0.7.1](https://github.com/MiloSiSyphE/office-live-sidecar/releases/tag/excel-v0.7.1) · 2026-12-31

- 改进工作簿固定与独立校验，固定失败时可重试已有副本或所选原件。
- 增加中英文界面切换，默认中文。
- [保留当时的 Windows 程序、源码及校验值](releases/excel/v0.7.1/)。
