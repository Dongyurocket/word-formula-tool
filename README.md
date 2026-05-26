# Word 公式规范化与 MathType 转换工具

这是一个面向 Windows 的 Word 公式处理工具，用于检查、规范化 `.docx` 中的 Word OMML 公式，并可通过 MathML 中间层把公式转换为 MathType OLE 公式。

本仓库只保存源代码、公开说明、默认配置和第三方许可文件。真实论文、报告、转换结果、PDF、日志和临时文件都应放在 `private/` 或其他不会提交的位置，并由 `.gitignore` 默认排除。

## 主要能力

- 扫描 Word 文档中的 OMML 公式。
- 将 OMML 转换为 MathML 进行规范化处理。
- 按 GB 3100/3101/3102 思路检查和修正常见公式排版问题。
- 清理零宽空格、特殊空格、易导致 MathType 乱码的字符和误入公式的终止标点。
- 支持三种主要模式：
  - `check`：只检查并生成报告，不修改文档。
  - `fix`：安全修复 DOCX 包内可直接处理的文本级问题，公式仍保留为 OMML。
  - `convert`：调用 Word COM 与 MathType SDK，将 OMML 转为 MathType OLE 公式。
- 支持 Word 打开验证、DOCX 包结构验证和可选 LibreOffice PDF 渲染验证。
- 支持私有文档本地回归测试脚本，测试输出默认写入 `private/`。

## 环境要求

- Windows。
- Microsoft Word 桌面版，并允许 COM 自动化。
- MathType，包含 `MT6.dll`。MathType 是外部商业软件，本项目不随包分发 MathType SDK 源码、`MT6.dll` 或任何 MathType 二进制文件；使用转换功能前请自行合法安装并授权。
- .NET Framework 4.x 编译器或开发工具。
- LibreOffice 可选，仅在使用 `--render-pdf` 做 PDF 渲染验证时需要。

x64 构建默认优先查找：

```text
C:\Program Files (x86)\MathType\System\64
```

## 项目结构

```text
src/
  formula-tool/                 # 当前工具源码、规则、构建脚本、第三方许可
  legacy-omml-to-mathtype/      # 早期实验工具，仅作参考
docs/
  usage.md                      # 命令速查
  user-manual.md                # 完整用户手册、排错、测试与改进建议
  architecture.md               # 处理流程和模块说明
  privacy-and-git.md            # 隐私与 Git 检查清单
private/                        # 本地真实文档和生成结果，默认忽略
tmp/                            # 临时工作区，默认忽略
dist/                           # 构建输出，默认忽略
```

## 构建

```powershell
powershell -ExecutionPolicy Bypass -File src\formula-tool\build.ps1
```

构建结果位于：

```text
dist\FormulaTool\formula-tool.exe
```

## 快速使用

双击：

```text
dist\FormulaTool\formula-tool.exe
```

然后选择一个 `.docx` 文件。工具会在文档旁边生成转换结果、备份、报告和日志。

也可以使用命令行：

```powershell
dist\FormulaTool\formula-tool.exe check "input.docx" --report "report.md"
dist\FormulaTool\formula-tool.exe fix "input.docx" --out "fixed_omml.docx"
dist\FormulaTool\formula-tool.exe convert "input.docx" --out "output.docx" --report "report.md" --log "conversion_log.json" --render-pdf
dist\FormulaTool\formula-tool.exe verify "output.docx" --render-pdf
```

如果输出已经写到独立测试目录，可关闭备份：

```powershell
dist\FormulaTool\formula-tool.exe fix "input.docx" --out "fixed_omml.docx" --no-backup
```

## 私有文档回归测试

真实文档不要写入公开文档示例，也不要提交到 Git。建议统一放在：

```text
private\documents\input\
```

使用回归脚本测试多个本地文档：

```powershell
powershell -ExecutionPolicy Bypass -File src\formula-tool\test-documents.ps1 `
  -Command fix `
  -RenderPdf `
  -NoBackup `
  -InputPath "private\documents\input\doc1.docx,private\documents\input\doc2.docx"
```

脚本会生成：

```text
private\documents\test-runs\<timestamp>-fix\summary.csv
```

## 详细文档

- [命令速查](docs/usage.md)
- [完整用户手册](docs/user-manual.md)
- [架构说明](docs/architecture.md)
- [后续改进方向与规划](docs/roadmap.md)
- [隐私与 Git 检查](docs/privacy-and-git.md)

## 隐私提醒

提交前务必检查：

```powershell
git status --short --ignored
git add --dry-run .
```

正常情况下，准备提交的内容只应包含：

```text
.gitignore
README.md
docs/**
src/**
```

`private/`、`tmp/`、`dist/`、真实 `.docx`、生成 `.pdf`、报告、日志和渲染图片都不应出现在可提交列表中。

## 许可证

本项目采用 [Apache License 2.0](LICENSE) 开源。

随仓库保留的第三方组件和参考代码按各自协议授权：

- `chang-shuai/omml2mml`：Apache License 2.0。
- `scalad/MathML2MathTypeEquation`：MIT License。

本项目只声明调用用户本机已安装 MathType/`MT6.dll` 所需的最小互操作接口，不包含 MathType 官方 SDK 示例源码或 MathType 程序文件。

更多说明见 [NOTICE](NOTICE) 和 `src/formula-tool/third_party/` 下的许可文件。

## 致谢

感谢 `chang-shuai/omml2mml` 提供 OMML 到 MathML 的 XSLT 参考。

感谢 `scalad/MathML2MathTypeEquation` 提供 MathML 到 MathType 转换参考。
