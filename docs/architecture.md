# 架构说明

本工具以 MathML 作为中间层。它不会直接在 Word 中盲目替换公式，而是先读取 `.docx` 包中的 OMML，转换为 MathML，完成规范化后，再通过用户本机已安装的 MathType 和 Word COM 写回 MathType OLE 公式。

## 处理流程

1. 读取 `.docx` 文件包。
2. 扫描正文、页眉、页脚、脚注、尾注和批注中的 OMML 公式。
3. 使用 `OMML2MML.XSL` 将 OMML 转换为 MathML。
4. 清理 MathML：
   - 移除零宽空格和高风险特殊空格；
   - 按配置替换符号，例如把 `∘` 替换为 `°`；
   - 移除可能导致 MathType 乱码的纯空格 MathML token；
   - 移除误进入公式末尾的句号、逗号等终止标点；
   - 将部分 MathType 风险字符映射到更稳定的 Unicode 形式。
5. 应用面向 GB 3100/3101/3102 的检查和安全自动修复：
   - 常见函数名正体；
   - 配置的缩写正体；
   - 不嵌入变量名的单位正体；
   - 对中文说明性下标、疑似缺少数值与单位空格、矢量样式等问题生成警告。
6. 通过最小 P/Invoke 互操作层调用用户本机的 `MT6.dll`，将 MathML 转换为剪贴板中的 OLE 数据。
7. 使用 Word COM 将每个 Word OMath 替换为 MathType OLE 对象。
8. 后处理残留的普通星号标记，例如被拆成公式的 `A*` 算法名。
9. 验证 DOCX 包结构、剩余 OMML 数量、OLE 对象数量、特殊字符、Word 可打开性，以及可选的 PDF 渲染结果。

## 源码模块

当前实现位于 `src/formula-tool/src`，兼容 .NET Framework 编译环境。

- `FormulaTool.cs`：命令行、双击模式、DOCX 扫描、MathML 转换、清理、GB 规则、Word/MathType 转换、验证和报告生成。
- `MathTypeNativeSdk.cs`：调用用户本机已安装 MathType/`MT6.dll` 所需的最小 P/Invoke 定义。本项目不分发 MathType SDK 源码或 MathType 二进制文件。
- `MathTypeEquationAdapter.cs`：MathML 到 MathType 的转换适配层，参考 MathML2MathTypeEquation 项目。
- `formula-rules.json`：默认规则配置。
- `third_party/`：第三方 XSLT 和许可文件。

## 命令模式

`check`：

- 只扫描和检查；
- 不修改输入文档；
- 适合首次评估文档问题。

`fix`：

- 复制输入文档到输出路径；
- 做 DOCX 包级和 OMML 文本级安全清理；
- 公式仍保留为 Word OMML；
- 适合在完整转换前预清理文档。

`convert`：

- 先做与 `fix` 相同的包级清理；
- 再调用 Word COM 和本机 MathType 转为 OLE 公式；
- 适合生成最终 MathType 版本。

`verify`：

- 不做转换；
- 验证指定文档的包结构、特殊字符、Word 打开状态和可选 PDF 渲染。

## 验证标准

完整转换后的理想报告应显示：

```text
Remaining OMML formulas: 0
Special spaces: 0
Replacement chars: 0
Errors: 0
```

对于转换后的文档，`Embedded OLE objects` 应与实际转换为 MathType 的公式数量一致或合理接近。少数源 OMML 可能会被识别为普通文本，例如被拆开的 `A*` 标记，因此 OLE 数量可能低于原始 OMML 数量。

使用 `--limit` 进行抽样转换时，剩余 OMML 是预期结果，会作为警告处理。

## 已知限制

- Word COM 和 MathType 自动化需要 Windows 交互式桌面会话。
- Word 忙碌时可能拒绝 COM 调用；工具已经对关键保存和计数操作做了重试，但长文档转换前仍建议关闭 Word。
- 规则检查偏保守。存在歧义的排版问题会报告为警告，不会擅自修改。
- PDF 渲染由 LibreOffice 完成，页数和 Word 可能因排版引擎差异而不同。
- MathType 转换依赖剪贴板，转换期间不应进行其他复制粘贴操作。

## 后续架构改进方向

- 将当前较大的 `FormulaTool.cs` 拆分为扫描、清理、规则、转换、验证和报告模块。
- 使用标准 JSON 序列化库替代手写 JSON。
- 增加公开合成 fixture 和自动化测试项目。
- 增加脱敏报告模式，避免日志中出现公式文本摘要或本机绝对路径。
- 增加 Word 导出 PDF 验证，与 LibreOffice 渲染验证分开。
