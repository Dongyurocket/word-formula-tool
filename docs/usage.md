# 使用速查

## 环境要求

- Windows。
- Microsoft Word 桌面版，并允许 COM 自动化。
- MathType，包含 `MT6.dll`。MathType 需要由用户自行合法安装和授权，本项目不分发 MathType SDK 源码、`MT6.dll` 或其他 MathType 二进制文件。
- .NET Framework 4.x 运行时和编译器。
- LibreOffice 可选，仅在使用 `--render-pdf` 做 PDF 渲染验证时需要。

x64 构建会优先查找：

```text
C:\Program Files (x86)\MathType\System\64
```

## 构建

```powershell
powershell -ExecutionPolicy Bypass -File src\formula-tool\build.ps1
```

构建脚本会把可执行文件、默认规则、XSLT 和第三方许可复制到：

```text
dist\FormulaTool
```

## 双击模式

双击：

```text
dist\FormulaTool\formula-tool.exe
```

选择一个 `.docx` 文件。工具会在所选文档旁边写出：

```text
*_mathtype_fixed.docx
*.backup.docx
gb310x_formula_check.md
conversion_log.json
render_check.pdf
```

如果文档包含真实或敏感内容，请把输入和输出都放在 `private/` 或其他不会提交到 Git 的位置。

## 命令行

只检查，不修改文档：

```powershell
dist\FormulaTool\formula-tool.exe check "input.docx" --report "report.md" --log "conversion_log.json"
```

安全修复 DOCX 包内文本级问题，公式仍保留为 Word OMML：

```powershell
dist\FormulaTool\formula-tool.exe fix "input.docx" --out "fixed_omml.docx" --report "report.md" --log "conversion_log.json"
```

输出已经放在独立目录时，可不创建备份：

```powershell
dist\FormulaTool\formula-tool.exe fix "input.docx" --out "fixed_omml.docx" --no-backup
```

完整转换为 MathType OLE 公式：

```powershell
dist\FormulaTool\formula-tool.exe convert "input.docx" --out "output.docx" --report "report.md" --log "conversion_log.json" --render-pdf
```

验证一个已生成文档：

```powershell
dist\FormulaTool\formula-tool.exe verify "output.docx" --render-pdf
```

只转换最后几个公式做调试：

```powershell
dist\FormulaTool\formula-tool.exe convert "input.docx" --out "sample.docx" --limit 3 --no-backup
```

使用 `--limit` 时，报告中的剩余 OMML 会作为警告处理，因为这是抽样转换的预期结果。

## 配置

默认规则文件位于：

```text
dist\FormulaTool\formula-rules.json
```

默认结构：

```json
{
  "uprightFunctions": ["sin", "cos", "tan", "log", "ln", "exp", "max", "min", "arctan2"],
  "uprightAbbreviations": ["RMSE", "SSIM", "CTI"],
  "units": ["m", "km", "s", "min", "kg", "K", "Pa", "N", "J", "W"],
  "replaceSymbols": {
    "∘": "°"
  },
  "removeSpaceChars": ["\\u200B", "\\u2001", "\\u2003", "\\u2005"],
  "autoFix": true,
  "backupOriginal": true
}
```

使用自定义规则文件：

```powershell
dist\FormulaTool\formula-tool.exe convert "input.docx" --config "my-rules.json" --out "output.docx"
```

## 私有文档本地回归

把真实测试文档放在：

```text
private\documents\input\
```

运行多个文档：

```powershell
powershell -ExecutionPolicy Bypass -File src\formula-tool\test-documents.ps1 `
  -Command fix `
  -RenderPdf `
  -NoBackup `
  -InputPath "private\documents\input\doc1.docx,private\documents\input\doc2.docx"
```

脚本会构建工具、逐个运行文档、写出报告和日志，并生成：

```text
private\documents\test-runs\<timestamp>-fix\summary.csv
```

## 重要注意事项

- `check` 只报告问题，不修改文档。
- `fix` 只做可安全直接处理的 DOCX/OMML 文本级修复。
- `convert` 会调用 Word 和 MathType，转换期间会使用剪贴板，请不要同时复制粘贴其他内容。
- 长文档转换前建议关闭所有 Word 窗口。
- 使用 `--render-pdf` 需要安装 LibreOffice。
- 公开仓库和 release 包只包含本工具、许可文件和第三方开源资源，不应包含真实文档、转换报告或 MathType 程序文件。
