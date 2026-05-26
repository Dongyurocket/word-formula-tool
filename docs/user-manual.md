# 用户手册

## 1. 工具用途

本工具用于处理 Word `.docx` 文档中的 OMML 公式。典型用途包括：

- 检查公式中可能影响 MathType 转换的特殊字符。
- 按 GB 3100/3101/3102 思路修正常见数学排版问题。
- 清理零宽空格、特殊空格、误入公式的句号或逗号。
- 把 Word 原生 OMML 公式转换为 MathType OLE 公式。
- 生成 Markdown 报告和 JSON 日志，方便人工复核和批量回归。

当前版本直接处理 `.docx`。旧版 `.doc` 是二进制 Word 格式，不是 ZIP/XML 包，不能直接走 OMML 扫描流程。后续可以增加兼容导入：先用 Word COM 把 `.doc` 另存为临时 `.docx`，再执行现有检查、修复或转换流程。

## 2. 推荐工作目录

真实文档和生成结果建议放在 `private/` 下：

```text
private/
  documents/
    input/       # 原始真实文档
    output/      # 手动指定的输出文档
    test-runs/   # 批量测试输出
```

不要把真实文档放在 `docs/`、`src/` 或仓库根目录下。即使 `.gitignore` 会忽略多数 Office 文件，也建议从目录习惯上把私有数据和源码彻底分开。

## 3. 首次安装和构建

1. 确认 Windows 上已安装 Microsoft Word。
2. 确认已安装 MathType，并能找到 `MT6.dll`。
3. 如果需要 PDF 渲染验证，安装 LibreOffice。
4. 在项目根目录执行：

MathType 是外部商业软件，需要用户自行合法安装和授权。本项目不分发 MathType SDK 源码、`MT6.dll` 或任何 MathType 二进制文件，只在运行时调用本机已安装的 MathType。

```powershell
powershell -ExecutionPolicy Bypass -File src\formula-tool\build.ps1
```

构建成功后会生成：

```text
dist\FormulaTool\formula-tool.exe
```

## 4. 基本使用流程

### 4.1 只检查

适合第一次评估文档质量，不会修改输入文档。

```powershell
dist\FormulaTool\formula-tool.exe check "private\documents\input\my-report.docx" `
  --report "private\documents\test-runs\my-report-check.md" `
  --log "private\documents\test-runs\my-report-check.json"
```

重点查看报告中的：

- `Original OMML formulas`
- `Special spaces`
- `Replacement chars`
- `Automatic fixes`
- `Warnings`
- `Errors`

### 4.2 安全修复

适合先清理特殊空格、符号替换和可直接处理的 OMML 文本问题。

```powershell
dist\FormulaTool\formula-tool.exe fix "private\documents\input\my-report.docx" `
  --out "private\documents\output\my-report_fixed_omml.docx" `
  --report "private\documents\output\my-report_fix.md" `
  --log "private\documents\output\my-report_fix.json" `
  --no-backup
```

如果输出写在原文档旁边，建议不要使用 `--no-backup`。如果输出写在独立目录，使用 `--no-backup` 可以避免生成额外备份。

### 4.3 完整转换为 MathType

转换前建议关闭 Word，并避免在转换过程中使用剪贴板。

```powershell
dist\FormulaTool\formula-tool.exe convert "private\documents\input\my-report.docx" `
  --out "private\documents\output\my-report_mathtype.docx" `
  --report "private\documents\output\my-report_convert.md" `
  --log "private\documents\output\my-report_convert.json" `
  --render-pdf
```

成功转换后，报告中通常应满足：

```text
Remaining OMML formulas: 0
Special spaces: 0
Replacement chars: 0
Errors: 0
```

`Embedded OLE objects` 应不小于实际转换成功的 MathType 公式数。少数被识别为普通文本的 `A*` 标记不一定会变成 OLE 对象。

### 4.4 抽样转换

如果文档很大，先用 `--limit` 转换最后几个公式：

```powershell
dist\FormulaTool\formula-tool.exe convert "private\documents\input\my-report.docx" `
  --out "private\documents\output\my-report_sample.docx" `
  --report "private\documents\output\my-report_sample.md" `
  --log "private\documents\output\my-report_sample.json" `
  --limit 3 `
  --no-backup
```

使用 `--limit` 时，报告中剩余 OMML 是预期行为，会作为警告显示。

## 5. 批量回归测试

使用脚本对多个本地文档做一致测试：

```powershell
powershell -ExecutionPolicy Bypass -File src\formula-tool\test-documents.ps1 `
  -Command fix `
  -RenderPdf `
  -NoBackup `
  -InputPath "private\documents\input\doc1.docx,private\documents\input\doc2.docx"
```

输出目录示例：

```text
private\documents\test-runs\<timestamp>-fix\
```

每个文档会有独立目录，里面包含：

- 修复后的 `.docx`
- Markdown 报告
- JSON 日志
- 中间 MathML/OMML 文件
- PDF 渲染检查输出

根目录会有 `summary.csv`，适合快速比较：

- `ExitCode`
- `OriginalOmml`
- `RemainingOmml`
- `OleObjects`
- `SpecialSpaces`
- `ReplacementChars`
- `AutoFixes`
- `BackupCreated`

## 6. 报告解读

### 6.1 Summary

`Original OMML formulas`：扫描到的 Word 原生公式数量。

`Converted MathType formulas`：转换为 MathType 的数量。

`Remaining OMML formulas`：验证时文档中仍存在的 OMML 数量。

`Embedded OLE objects`：DOCX 中嵌入对象数量，MathType 公式通常体现为 OLE 对象。

`Special spaces`：残留特殊空格数量，应尽量为 0。

`Replacement chars`：残留 Unicode 替换字符 `U+FFFD` 数量，应为 0。

`Warnings`：需要人工复核或环境差异提示。

`Errors`：工具认为处理失败或输出不满足验证条件。

### 6.2 Formula Details

每行代表一个公式，包含：

- 公式来源 part。
- 是否完成 MathML 清理。
- 是否转换为 MathType。
- 自动修复项。
- 需要人工确认的警告。
- 公式文本摘要。

## 7. 常见问题与解决办法

### 7.1 找不到 `csc.exe`

现象：

```text
csc.exe not found. Install .NET Framework 4.x developer tools.
```

处理：

- 安装 .NET Framework 4.x Developer Pack 或 Visual Studio Build Tools。
- 重新运行 `src\formula-tool\build.ps1`。

### 7.2 Word COM 不可用

现象：

```text
Word.Application COM server not found
```

处理：

- 确认安装的是桌面版 Microsoft Word，不是网页版。
- 手动打开一次 Word，完成首次启动配置。
- 关闭所有 Word 窗口后重试。

### 7.3 MathType SDK 转换失败

现象：

```text
MathType SDK conversion failed
```

处理：

- 确认 MathType 已安装。
- 确认 `MT6.dll` 位于 `C:\Program Files (x86)\MathType\System\64` 或相近目录。
- 确认当前机器上的 MathType 授权和版本允许本地自动化调用。
- 关闭 Word 和 MathType 后重试。
- 先使用 `--limit 1` 做抽样转换，定位是否某个公式触发失败。

### 7.4 Word 粘贴失败或转换卡住

处理：

- 转换期间不要使用剪贴板。
- 关闭其他 Word 文档。
- 对大文档先运行 `fix`，再运行 `convert`。
- 使用 `--limit 3` 确认流程可用后再完整转换。

### 7.5 LibreOffice PDF 导出失败

处理：

- 如果不需要 PDF 验证，去掉 `--render-pdf`。
- 确认 `soffice.com` 或 `soffice.exe` 在 PATH 中，或安装在 `C:\Program Files\LibreOffice\program`。
- 单独用 LibreOffice 打开该文档，确认文件本身可渲染。

### 7.6 Word 页数和 PDF 页数不同

这是警告，不一定是转换失败。可能原因包括：

- Word 和 LibreOffice 排版引擎不同。
- 字体缺失。
- 页面边距、图片、表格或浮动对象渲染差异。

处理：

- 优先用 Word 打开输出文档人工检查。
- 如需严格交付版 PDF，建议最终由 Word 导出 PDF。

### 7.7 `Special spaces` 不为 0

处理：

- 先运行 `fix`。
- 查看报告中的自动修复数量。
- 如果 `fix` 后仍不为 0，说明特殊字符可能位于未覆盖的 DOCX part，需要把对应样本作为本地回归案例继续扩展修复逻辑。

### 7.8 JSON 日志解析失败

当前版本已对控制字符做 JSON 转义。如果仍出现解析失败：

- 保留出错日志在 `private/`。
- 用最小文档复现。
- 检查 `conversion_log.json` 中是否存在未转义控制字符或异常 Unicode。

### 7.9 能否处理 `.doc` 文件

当前版本不直接处理 `.doc`。原因是 `.doc` 是旧版二进制格式，公式可能是 MathType OLE、Microsoft Equation 3.0、图片或其他兼容对象，不一定能直接得到 OMML。

推荐后续支持方式：

1. 用 Word COM 打开 `.doc`。
2. 自动另存为临时 `.docx`。
3. 对临时 `.docx` 运行现有 `check`、`fix`、`convert` 或 `verify`。
4. 报告中提示原始文件是 `.doc`，并列出转换后扫描到的 OMML 和 OLE 对象数量。
5. 默认输出 `.docx`，不建议自动保存回 `.doc`。

在功能实现前，可以手动用 Word 将 `.doc` 另存为 `.docx`，然后再使用本工具处理。

## 8. 如何进一步改进

### 8.1 工程化改进

- 引入正式测试项目，使用 synthetic `.docx` fixture 覆盖核心逻辑。
- 将 `FormulaTool.cs` 拆分为更小模块，例如 CLI、DOCX 扫描、MathML 清理、报告、验证。
- 使用标准 JSON 序列化库替代手写 JSON。
- 为命令行参数增加更严格的帮助文本、参数校验和退出码说明。
- 增加 `--dry-run` 和 `--fail-on-warning` 等批处理友好选项。

### 8.2 转换质量改进

- 建立更多 MathML 到 MathType 的字符映射回归表。
- 针对上下标、矢量、单位、函数名和缩写建立可配置规则。
- 对中文说明性下标提供更明确的规则配置。
- 记录转换前后公式图片或文本摘要，便于人工抽检。

### 8.3 验证能力改进

- 增加 Word 导出 PDF 的验证路径，与 LibreOffice 渲染结果分开。
- 对输出 DOCX 做更细粒度检查，例如关系文件、嵌入对象引用、损坏 part。
- 增加页面截图或 PDF 页图像对比，发现明显排版错位。
- 增加转换耗时、失败公式索引和重试次数统计。

### 8.4 隐私与可发布性改进

- 增加提交前脚本，自动执行 `git add --dry-run .` 并阻止 `.docx`、`.pdf`、日志和图片被提交。
- 建立 `tests/fixtures/`，只放合成的公开测试文档。
- 对报告和日志提供脱敏模式，例如隐藏公式文本摘要和文件绝对路径。

## 9. 还需要做哪些测试

### 9.1 已建议保留的本地真实文档测试

- 多篇长文档 `fix --render-pdf` 回归。
- 至少一个文档 `convert --limit 1` 烟测。
- 完整 `convert` 后人工打开 Word 检查。

### 9.2 应补充的合成公开测试

- 不含公式的文档。
- 只有 1 个公式的文档。
- 由 `.doc` 手动另存得到的 `.docx`。
- 含页眉、页脚、脚注、尾注、批注中公式的文档。
- 含特殊空格、零宽空格、全角符号、度符号的文档。
- 含 `A*` 这类容易被拆成公式的文本标记。
- 含中文说明性下标、单位、函数名、缩写的文档。
- 含已存在 OLE 对象的文档。

### 9.3 性能和稳定性测试

- 100、500、1000 个公式规模的文档。
- Word 已打开多个文档时的转换。
- 剪贴板被占用时的转换。
- MathType 缺失、Word 缺失、LibreOffice 缺失时的错误提示。
- 重复运行同一文档，确认输出稳定。

## 10. 提交前隐私检查

每次提交前执行：

```powershell
git status --short --ignored
git add --dry-run .
```

确认以下内容没有进入可提交列表：

- `private/`
- `tmp/`
- `dist/`
- `*.docx`
- `*.pdf`
- `*.png`
- `conversion_log*.json`
- `gb310x_formula_check*.md`
- `render_check*.pdf`
- `formula-tool-work/`
- `mathml_gb310x/`
- `omml_source/`

如果需要增加公开 fixture，请只使用人工合成、不含真实内容的文档，并放在专门的 fixture 目录中。
