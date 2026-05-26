# 隐私与 Git 检查

本仓库只应包含：

- 源代码；
- 公开文档；
- 默认配置；
- 第三方许可文件；
- 不含真实内容的合成测试材料。

真实文档、生成结果、报告、日志、PDF 和临时文件都不应提交。

## 不应提交的内容

以下内容默认被 `.gitignore` 排除，因为它们可能包含私人、未发表或客户相关信息：

- 真实 Word 文档：`*.docx`、`*.doc`、`*.docm`。
- 生成的 PDF 和页面图片。
- 转换报告和 JSON 日志。
- 提取出来的 OMML/MathML 中间文件。
- Word 临时锁文件。
- 本地构建输出。
- 临时目录和调试目录。

## 推荐本地目录

```text
private/
  documents/
    input/       # 真实源文档
    output/      # 转换后的文档
    test-runs/   # 批量回归输出
  reports/       # 手动保存的报告、日志、PDF
```

`private/` 整个目录默认被 Git 忽略。

## 提交前检查

先查看状态：

```powershell
git status --short --ignored
```

正常情况下，`private/`、`tmp/`、`dist/` 应显示为 ignored，类似：

```text
!! private/
!! tmp/
!! dist/
```

再做一次模拟添加：

```powershell
git add --dry-run .
```

可添加列表中通常只应该出现：

```text
.gitignore
README.md
docs/**
src/**
```

如果看到以下内容，立即停止提交并检查 `.gitignore`：

```text
private/**
tmp/**
dist/**
*.docx
*.pdf
*.png
*.jpg
conversion_log*.json
gb310x_formula_check*.md
render_check*.pdf
mathml_gb310x/**
omml_source/**
```

## 针对具体文件检查忽略规则

可以用 `git check-ignore` 确认敏感路径是否被忽略：

```powershell
git check-ignore -v private\documents\input\example.docx
git check-ignore -v private\documents\test-runs\example\summary.csv
git check-ignore -v dist\FormulaTool\formula-tool.exe
git check-ignore -v tmp\scratch.txt
```

如果命令没有输出，说明该路径没有被忽略，需要先修正 `.gitignore`。

## 公开测试材料

如果未来需要提交测试 fixture，请放在专门目录，并确保它是合成文档：

```text
tests/fixtures/
```

fixture 不应包含：

- 真实论文或报告文字；
- 姓名、单位、项目编号；
- 批注、修订、隐藏文本；
- 文档属性中的作者、公司、路径；
- 内嵌图片中的敏感信息；
- 未公开公式、图表或实验数据。

## 误提交前的处理

如果还没有提交，只需取消暂存：

```powershell
git restore --staged "path\to\private-file.docx"
```

如果已经提交但没有推送，应先确认处理方式，再重写历史或重新提交。不要在不了解影响的情况下使用破坏性命令。

如果已经推送到远端，需要按远端平台的密钥/隐私泄露流程处理。删除 Git 历史之外，还要假设内容已经暴露。
