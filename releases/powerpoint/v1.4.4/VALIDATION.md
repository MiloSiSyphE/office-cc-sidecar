# PowerPoint Live v1.4.4 验证记录

- 应用源提交为 5b928515eb0248614906204442379861dfa2c1a6。归档保留构建时的 Windows x64 ZIP 和源码 ZIP。[SHA-256](SHA256SUMS)
- 验证环境为 Linux，使用 .NET 8、Chromium、PowerShell 7、Rust 和 Windows x64 GNU 交叉构建工具链。真实 Windows PowerPoint、Excel 与 Claude Code 验收另行记录。[真机步骤](../../../powerpoint/QA-v1.4.4.md)

| 证据 | 检查范围 | 状态 |
| --- | --- | --- |
| M · 模拟 | 桥接协议、自检、目标绑定与回退、模拟对话、动态 COM 驱动及侧栏响应 | 通过 |
| F · 文件 | 合成数据的工作簿格式、源表与图表的独立关系、修订冲突、SVG 与 EMF 预览、ZIP 清单和散列 | 通过 |
| D · Windows 桌面 | 真实侧栏、新建与导入、手工 Excel 提交、图表同步、回退和峰值窗口数 | 待复测 |
| L · 真实模型 | 本包在已登录 Claude Code 中调用 PowerPoint 工具和动态 PowerShell | 待复测 |

在仓库根运行根目录检查。在 \`powerpoint/\` 运行应用检查。

~~~sh
python -B -m unittest discover -s tests -v

cd powerpoint
dotnet build bridge-win
dotnet run --project bridge-win --no-build -- --self-test
python tests/protocol.py
python tests/regression.py
python tests/pipe-smoke.py
python tests/dialog.py
python tests/com-runner.py
python tests/weekly-file.py
node tests/data.cjs
python tests/ui.py
bash src-tauri/build-linux.sh --locked --offline
~~~

当前状态为 Windows x64 复测候选。桌面和模型用例按仓库[验收要求](../../../docs/acceptance.md)分别记录。
