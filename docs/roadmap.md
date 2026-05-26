# 后续改进方向与规划

本文档记录 Word 公式规范化与 MathType 转换工具的后续演进方向。目标不是一次性做完所有能力，而是把项目从“可用的本地工具”逐步推进到“稳定、可测试、可扩展、可交付的公式转换平台”。

## 1. 总体目标

### 1.1 短期目标

- 稳定现有 `check`、`fix`、`convert`、`verify` 命令。
- 建立公开合成测试样本，减少对私有文档回归的依赖。
- 改善报告和日志，让普通用户能快速判断是否成功。
- 支持更安全的批量处理流程。
- 明确 MathType、OMML、MathML、LaTeX 等格式之间的转换边界。

### 1.2 中期目标

- 增加 GUI，降低非技术用户使用门槛。
- 把单文件 C# 主程序拆分为更清晰的模块。
- 增加格式转换 API，使工具不仅能处理 Word 文档，也能处理独立公式文件或公式文本。
- 增加更全面的验证：结构验证、视觉验证、公式数量验证、失败公式定位。

### 1.3 长期目标

- 做成一个可维护的公式转换工具箱。
- 支持多种输入和输出格式。
- 支持批量任务、规则模板、转换预设、可视化差异检查。
- 在不泄露文档内容的前提下，提供可复现的错误报告和测试样本生成方式。

## 2. GUI 规划

### 2.1 GUI 的定位

GUI 不是替代命令行，而是把常用工作流做成可视化操作：

- 选择输入文档或文件夹。
- 选择处理模式：检查、修复、转换、验证。
- 选择输出目录。
- 查看进度、错误、警告和转换摘要。
- 打开生成的报告、日志和输出文档。

命令行仍保留给批处理、自动化测试和高级用户。

### 2.2 首版 GUI 功能

首版建议聚焦稳定实用：

- 单文件处理。
- 多文件队列处理。
- 模式选择：
  - 只检查；
  - 安全修复；
  - 转换为 MathType；
  - 验证输出文档。
- 常用选项：
  - 是否生成备份；
  - 是否启用 PDF 渲染验证；
  - 是否只转换最后 N 个公式；
  - 自定义规则文件；
  - 输出目录。
- 结果面板：
  - 公式总数；
  - 转换数量；
  - 剩余 OMML；
  - 特殊空格；
  - 替换字符；
  - 警告和错误数量。
- 快捷按钮：
  - 打开输出文档；
  - 打开报告；
  - 打开日志；
  - 打开输出目录。

### 2.3 GUI 技术路线

可选路线：

- WinForms：与当前 .NET Framework 代码最贴近，开发成本最低。
- WPF：更适合复杂界面和长期维护，但初期成本略高。
- WebView2 桌面壳：界面体验更灵活，适合后续做任务看板和报告查看器。
- 独立 Web UI：适合未来服务化，但会增加部署复杂度。

建议路线：

1. 先做 WinForms 或 WPF 的轻量 GUI。
2. GUI 只负责参数收集、任务执行和结果展示。
3. 核心转换逻辑继续保持在可测试的命令行/库层。
4. 后续如果需要更复杂的批量任务管理，再考虑 WebView2。

### 2.4 GUI 交互流程

```text
选择文件 -> 选择模式 -> 设置输出 -> 开始处理 -> 查看进度 -> 查看报告 -> 打开结果
```

批量模式：

```text
选择文件夹 -> 过滤 .docx -> 添加到任务队列 -> 逐个处理 -> 汇总 CSV -> 查看失败项
```

### 2.5 GUI 需要特别注意的问题

- Word 和 MathType 自动化需要交互式桌面，GUI 应提示用户关闭 Word。
- 转换使用剪贴板，GUI 应在转换期间提示不要复制粘贴。
- 长文档转换可能耗时较长，必须有进度、取消和日志。
- 不应在 GUI 中默认展示完整公式文本，避免泄露敏感内容。
- 输出目录默认应在输入文件所在目录或 `private/` 下，避免误写到仓库公开路径。

## 3. 多格式转换规划

### 3.1 需要支持的格式

核心格式：

- OMML：Word 原生公式格式。
- MathML / MML：标准数学标记格式，可作为中间层。
- MathType OLE：Word 中的 MathType 嵌入对象。
- LaTeX：论文、网页和科研工具常用格式。

扩展格式：

- `.doc`：旧版 Word 二进制文档，需要通过 Word 兼容层转换。
- Office Math linear format。
- AsciiMath。
- SVG 或 PNG 公式图片。
- PDF 中提取出的公式图像或文本。
- Markdown 中的 `$...$` 和 `$$...$$` 公式。
- HTML 中的 MathML 或 KaTeX/MathJax 公式。

### 3.2 建议的转换架构

建议以 MathML 作为中心中间层：

```text
OMML       -> MathML -> MathType OLE
OMML       -> MathML -> LaTeX
LaTeX      -> MathML -> OMML
LaTeX      -> MathML -> MathType OLE
MathType   -> MathML -> OMML / LaTeX
MathML     -> OMML / LaTeX / MathType OLE
```

这样可以减少 N 对 N 转换的复杂度。

### 3.3 `.doc` 旧版 Word 文档支持规划

`.doc` 支持是有价值的，但不建议直接解析 `.doc` 二进制结构。旧版 `.doc` 不是 ZIP/XML 包，公式可能以多种形态存在：

- MathType OLE 对象；
- Microsoft Equation 3.0 OLE 对象；
- 图片；
- 兼容模式下的旧公式对象；
- 转换到 `.docx` 后才出现的 OMML。

推荐实现路线：

1. 增加 `.doc` 入口。
2. 使用 Word COM 打开 `.doc`。
3. 另存为临时 `.docx`。
4. 对临时 `.docx` 执行现有 `check`、`fix`、`convert`、`verify` 流程。
5. 报告中记录原始格式、临时 `.docx` 路径、转换后扫描到的 OMML 数量和 OLE 对象数量。
6. 输出优先使用 `.docx`，不建议默认再保存回 `.doc`。

建议命令形态：

```powershell
formula-tool.exe convert "input.doc" --out "output.docx"
formula-tool.exe check "input.doc" --report "report.md"
```

报告中应明确写出：

- 原始输入是 `.doc`。
- 是否成功通过 Word 转为临时 `.docx`。
- 转换后扫描到多少 OMML。
- 原文或转换后文档中有多少 OLE 对象。
- 哪些旧公式对象无法自动转为 OMML 或 MathType，需要人工确认。

不建议首阶段实现的能力：

- 直接解析 `.doc` 二进制格式。
- 直接修改 `.doc` 内部 OLE 结构。
- 默认输出回 `.doc`。

需要补充的测试：

- `.doc` 中没有公式。
- `.doc` 中包含 Microsoft Equation 3.0。
- `.doc` 中包含 MathType OLE。
- `.doc` 中包含图片形式公式。
- `.doc` 转 `.docx` 后能产生 OMML。
- `.doc` 转 `.docx` 后仍只有 OLE，需要报告人工确认。

### 3.4 OMML 相关规划

当前能力：

- 从 DOCX 中扫描 OMML。
- OMML 转 MathML。
- 对 OMML 文本级问题做安全修复。

后续规划：

- 支持从独立 `.omml.xml` 文件读取公式。
- 支持从剪贴板读取 Word OMML。
- 支持 MathML 转 OMML，生成可插入 Word 的公式。
- 增强页眉、页脚、脚注、尾注、批注、文本框、图形对象中的公式扫描。
- 对 OMML 结构做完整性检查和最小化修复。

### 3.5 MathML / MML 相关规划

当前能力：

- 作为 OMML 到 MathType 的中间层。
- 做符号清理、函数名正体、单位正体等规范化。

后续规划：

- 支持独立 `.mml`、`.mathml` 文件输入输出。
- 增加 MathML 规范化模式：
  - 保守模式；
  - 论文排版模式；
  - MathType 兼容模式；
  - Web MathJax/KaTeX 兼容模式。
- 增加 MathML schema 或结构检查。
- 增加风险字符映射表和回归测试。
- 支持 MathML pretty print 和 compact 输出。

### 3.6 MathType 相关规划

当前能力：

- MathML 转 MathType OLE，并写回 Word。

后续规划：

- 支持单公式 MathML 转 MathType OLE 的调试命令。
- 支持从 MathType OLE 反向提取 MathML 或其他可比对表示。
- 增加 MathType 转换失败时的失败公式包：
  - 原始 OMML；
  - 转换后 MathML；
  - 公式文本摘要；
  - 错误信息；
  - 可脱敏开关。
- 增加 MathType 环境诊断命令：
  - 检查 `MT6.dll`；
  - 检查 Word COM；
  - 检查剪贴板；
  - 检查位数匹配。

### 3.7 LaTeX 相关规划

LaTeX 是很重要的方向，但需要谨慎处理，因为 LaTeX 和 OMML/MathML 的语义并不完全等价。

优先规划：

- MathML 转 LaTeX。
- OMML 转 LaTeX。
- Markdown 文档中公式提取和转换。
- LaTeX 转 MathML，再转 OMML 或 MathType。

需要重点解决：

- 上下标、分式、根号、矩阵、cases 环境。
- 函数名、单位、正体/斜体。
- 中文说明性下标。
- 自定义宏。
- `\left...\right` 大小括号。
- 对齐环境，如 `aligned`、`split`、`equation`。
- LaTeX 宏无法无损映射时的降级策略。

建议分阶段实现：

1. 先支持常见数学表达式子集。
2. 增加 MathML 与 LaTeX 的 round-trip 测试。
3. 对复杂宏和环境给出警告，而不是静默错误转换。
4. 后续考虑接入成熟库，而不是完全手写解析器。

### 3.8 图片和 PDF 方向

这不是当前主线，但长期有价值：

- 从 PDF 或图片中识别公式，输出 LaTeX/MathML。
- 把公式渲染为 SVG/PNG，用于网页或报告预览。
- 对转换前后的公式渲染图做视觉差异比较。

注意：

- OCR/公式识别会引入不确定性。
- 应明确标记为辅助功能，不能替代人工校对。
- 涉及云端识别时必须有隐私提示和本地模式。

## 4. 命令行规划

### 4.1 新增命令建议

```text
diagnose       检查 Word、MathType、LibreOffice 和路径配置
extract        从 DOCX 提取 OMML/MathML
convert-formula 单公式格式转换
batch          批量处理目录
compare        对比转换前后公式数量和渲染结果
sanitize-log   对报告和日志脱敏
```

### 4.2 退出码规划

建议明确退出码：

```text
0  成功
1  处理完成但存在错误
2  参数错误
3  环境缺失
4  输入文件损坏或无法打开
5  MathType 转换失败
6  验证失败
```

### 4.3 配置规划

配置文件可拆成几类：

- 公式规范规则。
- MathType 兼容规则。
- 批处理默认选项。
- 脱敏与隐私选项。
- 输出报告模板。

## 5. 报告与日志规划

### 5.1 Markdown 报告

继续面向人工阅读，重点改进：

- 摘要更醒目。
- 错误优先显示。
- 警告按类型分组。
- 公式详情可选择隐藏公式文本。
- 增加“下一步建议”。

### 5.2 JSON 日志

面向机器读取，重点改进：

- 使用标准 JSON 序列化。
- 增加 schema 版本。
- 增加命令、参数、环境、耗时。
- 增加错误码而不是只有错误文本。
- 可配置是否写入绝对路径和公式文本。

### 5.3 HTML 报告

中长期可以增加 HTML 报告：

- 可折叠详情。
- 公式预览。
- 错误筛选。
- 批量任务汇总。
- GUI 内嵌查看。

## 6. 测试规划

### 6.1 当前必须保留的测试

- 构建测试。
- 私有真实文档 `fix --render-pdf` 本地回归。
- 单文档 `convert --limit 1` 烟测。
- JSON 日志可解析性检查。
- 隐私忽略规则检查。

### 6.2 公开合成测试样本

需要逐步建立不含隐私信息的 fixture：

- 空文档。
- 无公式文档。
- 单公式文档。
- 多公式文档。
- 页眉页脚公式。
- 脚注尾注公式。
- 批注公式。
- 中文说明性下标。
- 单位和函数名。
- 矢量、矩阵、分段函数。
- 含零宽空格和特殊空格。
- 含已有 OLE 对象。

### 6.3 格式转换测试

每种格式转换都应有：

- 输入样例。
- 期望输出。
- 可接受的等价输出。
- 失败时的错误信息。
- round-trip 测试。

示例：

```text
OMML -> MathML -> OMML
OMML -> MathML -> LaTeX
LaTeX -> MathML -> LaTeX
MathML -> MathType -> Word 验证
```

### 6.4 视觉回归测试

建议逐步增加：

- Word 打开页数检查。
- Word 导出 PDF。
- LibreOffice 导出 PDF。
- PDF 页面截图。
- 转换前后关键区域图像对比。

视觉回归不能完全替代人工校对，但可以尽早发现明显错位、空白页、公式丢失。

## 7. 隐私与安全规划

### 7.1 默认本地处理

所有真实文档默认只在本机处理，不上传到网络服务。

### 7.2 脱敏模式

建议增加：

- 报告不显示公式文本。
- 日志不写绝对路径。
- 失败包不导出原始公式，或只导出哈希。
- GUI 中增加“隐私模式”开关。

### 7.3 提交前保护

建议增加脚本：

```text
scripts/privacy-check.ps1
```

检查：

- `git add --dry-run .`
- 是否有 `.docx`、`.pdf`、`.png`、日志、测试输出进入可提交列表。
- README/docs 是否出现本机绝对路径或私有样本文档名。

后续可以接入 Git pre-commit hook。

## 8. 架构重构规划

当前 `FormulaTool.cs` 承担了太多职责。建议逐步拆分：

```text
Cli/
  CommandLine.cs
  Commands.cs
Docx/
  DocxScanner.cs
  OmmlPackageFixer.cs
  PackageVerifier.cs
Math/
  OmmlToMathmlConverter.cs
  MathmlSanitizer.cs
  Gb310xRuleEngine.cs
  LatexConverter.cs
MathType/
  MathTypeWriter.cs
  MathTypeDiagnostics.cs
Reports/
  MarkdownReportWriter.cs
  JsonLogWriter.cs
Testing/
  RegressionRunner.cs
```

重构原则：

- 先补测试，再拆模块。
- 每次只移动一类职责。
- 保持命令行行为不变。
- 避免在重构同时改变转换逻辑。

## 9. 发布与分发规划

### 9.1 本地发布包

构建输出应包含：

- `formula-tool.exe`
- `formula-rules.json`
- `OMML2MML.XSL`
- 第三方许可文件
- 简短 README

### 9.2 版本号

建议采用：

```text
MAJOR.MINOR.PATCH
```

例如：

- `1.1.0`：新增 GUI 首版。
- `1.2.0`：新增 LaTeX 转换实验功能。
- `1.2.1`：修复特殊字符清理问题。

### 9.3 兼容性声明

发布说明应写明：

- 支持的 Windows 版本。
- 支持的 Word 版本。
- 支持的 MathType 版本。
- 是否需要 LibreOffice。
- 已知限制和回退方案。

## 10. 建议路线图

### 阶段一：稳定现有工具

- 完成中文文档。
- 增加公开合成 fixture。
- 增加 privacy check 脚本。
- 修复报告 JSON 手写序列化问题。
- 增加 `diagnose` 命令。

### 阶段二：批量与 GUI

- 增强 `test-documents.ps1` 为正式 batch 命令。
- 增加 GUI 首版。
- 增加任务队列、进度、结果汇总。
- 增加 HTML 报告或 GUI 内报告查看。

### 阶段三：多格式转换

- 支持 `.doc` 自动导入为临时 `.docx`。
- 支持独立 MathML 文件输入输出。
- 支持 OMML 提取和写回。
- 支持 MathML 转 LaTeX。
- 支持 LaTeX 转 MathML 的常见子集。
- 增加格式转换测试集。

### 阶段四：质量验证和脱敏

- 增加 Word 导出 PDF 验证。
- 增加视觉回归。
- 增加脱敏报告。
- 增加失败公式最小复现包。

### 阶段五：工具箱化

- 提供稳定 CLI、GUI 和可复用库。
- 提供规则模板。
- 支持更多格式和批量工作流。
- 建立持续回归测试。

## 11. 优先级建议

最高优先级：

- 隐私检查脚本。
- 公开合成测试样本。
- `diagnose` 命令。
- JSON 标准序列化。
- GUI 首版。

中等优先级：

- `.doc` 到 `.docx` 的兼容导入。
- MathML 独立输入输出。
- OMML 提取命令。
- HTML 报告。
- Word 导出 PDF 验证。

探索优先级：

- LaTeX 双向转换。
- 公式 OCR。
- 视觉差异对比。
- Web UI 或服务化。
