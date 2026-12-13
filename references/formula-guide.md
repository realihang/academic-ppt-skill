# 原生公式与排版检查

## 写法

在幻灯片的文本框或表格单元格中，用 `$...$` 标记 LaTeX。普通美元符号写作 `\$`。行内示例为 `当 $x_i>0$ 时`。需要居中展示的公式独占一段，并把段落设为居中。

一条公式必须在同一个文本片段内。PowerPoint 可能因分段粘贴、字体变化或单独着色，将一条公式拆成多个片段。若脚本提示跨片段，请选中整条公式，按纯文本重新粘贴。颜色可用公式命令设置。

| 类型 | 示例 |
| --- | --- |
| 上下标、分式和根号 | `$x_i^2$`、`$\frac{a+b}{c}$`、`$\sqrt[3]{8}$` |
| 希腊字母、关系和函数 | `$\alpha \leq \beta$`、`$\log x$`、`$\operatorname{Dice}(P,G)$` |
| 字体和中文 | `$\mathbb{R}$`、`$\mathcal{L}$`、`$\mathbf{x}_i$`、`$\mathrm{IoU}$`、`$\text{误差}$` |
| 重音 | `$\hat{x}$`、`$\bar{x}$`、`$\vec{v}$` |
| 局部颜色 | `$\textcolor{red}{0.72}$`、`$\color[HTML]{084B99}{x+y}$` |

脚本实现常用的 LaTeX 子集。字体命令中的文字尽量使用简单字母，上下标写在命令外。中文放入 `\text{...}`。颜色支持六位 RGB 值及 blue、lightblue、lightyellow、gray、black、red、yellow、white。遇到不支持的命令时，按提示修改源稿后重试。不要使用双美元符号。

## 转换顺序

1. 完成文字、版式、动画和页码调整，按需运行 `finalize_presentation.py`。
2. 保留源稿，向 `--output` 传入尚不存在的文件名。
3. 核对 `formulas` 和 `formulas_per_slide`，确认公式数量与源稿一致。检查放映软件中的实际排版。

```bash
python scripts/apply_native_math.py --source work/final.pptx --output work/final-math.pptx
```

- 默认公式字体为 Cambria Math。若在 macOS 上使用 WPS 并已安装 STIX Two Math，可追加 `--math-font "STIX Two Math"`。自动重音模式会尽量使用预组合字符。可用 `--accent-mode acc` 选择标准公式重音。
- `--macros` 可读取 JSON 对象，例如 `{"E": "\\mathbb{E}"}`。也能从 `.tex` 或 `.sty` 提取无参数的 `\newcommand`、`\renewcommand`、`\providecommand` 和 `\DeclareMathOperator`。请先检查宏是否符合上述语法。
- 输出文件在同一形状中保留原生公式与兼容文本两种表示。支持 Office Math 的软件可以直接编辑原生公式。其他软件可能显示线性分式和上下标，嵌套结构的显示会有差异。复核时应对照源稿检查分母、根指数和上下标。

## 排版提示

`spacing_added` 记录高公式的段前、段后或顶部留白调整。传入 `--no-tall-spacing` 可关闭自动留白。`layout_checks` 依据字号和文本框尺寸估算风险，逐条核对以下情况。

| 提示 | 处理方式 |
| --- | --- |
| 行内公式靠近行尾 | 精简句子，或让公式独立成段 |
| 独立公式可能超宽 | 加宽文本框或拆分长公式 |
| 文本框可能过低 | 增加高度，检查相邻行是否重叠 |
| 未找到字号 | 在目标软件中检查继承字号 |

交付前用目标版本的 PowerPoint 或 WPS 检查页面。若只能静态渲染，请说明未做桌面放映验证。
