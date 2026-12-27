# Academic PPT

<p align="center">
  <a href="LICENSE"><img src="asset/license-mit.svg" alt="License: MIT" height="24"></a>
  &nbsp;
  <a href="SKILL.md"><img src="asset/codex-skill.svg" alt="Codex Skill" height="24"></a>
  &nbsp;
  <a href="assets/reference.pptx"><img src="asset/editable-pptx.svg" alt="Editable PPTX" height="24"></a>
</p>

<p align="center"><strong>简体中文</strong> · <a href="README.en.md">English</a></p>

Academic PPT 帮助你用 Codex 把论文、实验结果或已有幻灯片整理成可编辑的 PowerPoint，适用于组会、开题和答辩。每页备注配有中文讲稿，说明读图顺序、关键数字、结论边界和材料出处。

![Academic PPT 概览：原生模板、两种画布比例、95种组合与13类部件](asset/overview.png)

[安装与更新](#安装与更新) · [快速上手](#快速上手) · [制作流程](#制作流程) · [设计规范](#设计规范) · [模板与元素库](#模板与元素库) · [公式渲染](#可编辑数学公式) · [封面标识](#封面标识) · [辅助脚本](#辅助脚本) · [贡献与许可](#贡献与许可) · [致谢名单](#致谢名单)

## 安装与更新

将下面的请求发给 Codex 即可安装或更新。

```text
请从 https://github.com/realihang/academic-ppt-skill 安装或更新 Academic PPT。
确认当前环境的技能目录，使用 academic_ppt 作为文件夹名。
更新前备份现有版本，保留 .local/、自定义模板、配色和元素库。
完成后检查依赖、母版和元素库，并确认可以通过 $academic_ppt 调用。
```

制作和预览 PPTX 需要当前环境支持演示文稿编辑与渲染。辅助脚本使用 Python 3.10 及以上版本和 `lxml`，处理封面标识时另需 `Pillow`。

<details>
<summary>手动安装或更新</summary>

下载 [ZIP 压缩包](https://github.com/realihang/academic-ppt-skill/archive/refs/heads/main.zip)，将含有 `SKILL.md` 的目录改名为 `academic_ppt`，放入当前环境的技能目录。也可以在该目录下使用 Git 安装。

```bash
git clone https://github.com/realihang/academic-ppt-skill.git academic_ppt
cd academic_ppt
python -m pip install -r requirements.txt
# 需要处理校徽或实验室标识时安装
python -m pip install Pillow
```

确认工作区没有待保留的修改后，可在仓库根目录执行 `git pull --ff-only` 更新。若 Codex 未识别，请检查安装路径是否为 `academic_ppt/SKILL.md`，再打开新会话。

</details>

## 快速上手

上传材料后，说明听众、时长和你希望重点讲清的问题。

**论文汇报**

```text
请用 $academic_ppt 把这篇论文做成 15 分钟的中文组会汇报。
听众了解研究背景，但没读过论文。重点讲方法解决了什么问题，
用论文原图解释关键实验，并指出哪些结论还缺少证据。
```

**修订已有 PPT**

```text
请用 $academic_ppt 修改这份 PPT，保留原图、数据、来源和已有讲稿。
第 6 页用 C01 展示输入、核心步骤和结果验证，第 9 页用 E01 左图右文。
检查文字溢出和图片裁剪，另存为新的 PPTX。
```

## 制作流程

![制作流程：检查参考库、组织内容、选择版式、制作图文、补齐讲稿与交互、验证交付](asset/workflow.png)

## 设计规范

正文根据概括句的实际行数选择版式。按 28 磅排版仍超过两行时，可把解释移入讲稿或拆成两页。

![版式选择：没有精炼概括句用版式1，一行概括用版式2，两行概括用版式3](asset/layout-selection.png)

| 项目 | 默认设置 |
| --- | --- |
| 字体 | 中文用微软雅黑，英文和数字用 Arial |
| 字号 | 标题 36 磅，正文按层级使用 24、22、20 磅 |
| 字重 | 标题、正文和表头加粗，表格内容使用常规字重 |
| 配色 | 主蓝 `#084B99`，浅蓝 `#ECF2FE`，关键差异用红色 `#C00000` |
| 页码 | 右上角，Arial 20 磅，加粗 |

完整规则见 [母版与参考页指南](references/design-guide.md) 和 [内容组织与配色指南](references/composition-guide.md)。

## 模板与元素库

两套模板都可直接下载到 PowerPoint 使用。默认采用 16:9，适配 4:3 时会重新分配列宽与留白。

| 资源 | 内容 |
| --- | --- |
| [16:9参考PPT](assets/reference.pptx) · [总览](assets/previews/template-overview-16x9.png) | 7页基础参考：封面、目录、版式1—3、字体色板、自由版式 |
| [4:3参考PPT](assets/reference-4x3.pptx) · [总览](assets/previews/template-overview-4x3.png) | 相同的基础结构，按4:3重新安排画布与留白 |

[下载元素库](assets/element-reference.pptx) · [按编号查找版式与部件](references/element-catalog.md)

![元素库页面示例：流程、反馈、图文、表格、层级结构和配置比较](asset/element-gallery.png)

## 图示、文字与动态讲解

论文原图保留坐标、图例、比例和出处，可整体移动、缩放或裁剪。图旁的标签、说明、连接线和表格可以分别编辑。

![素材组合示意：独立素材作为砖块，用原生标签、箭头与容器组合成示意图](asset/visual-assembly.png)

复杂流程可按步骤淡入，对照图可点击显示说明，章节目录可跳转。讲稿会标明点击时机，放映效果请在桌面版 PowerPoint 中核对。

## 可编辑数学公式

行内公式写成 `$x_i^2$`，独立公式单独成段。同一条公式放在连续的文本中。转换后可以直接在 PowerPoint 公式编辑器中修改符号、上下标和分式。

![同一条 Dice 公式的两种显示效果，左为可编辑的上下分式，右为兼容文本](asset/native-equations.png)

支持备用格式的阅读器可以用兼容文本显示公式。

<details>
<summary>公式转换命令与排版检查</summary>

```bash
python scripts/apply_native_math.py --source work/final.pptx --output work/final-math.pptx
```

脚本会提示可能换行、超宽或高度不足的位置。遇到无法转换的公式时，会指出页码和对象并停止写出。支持的语法、宏和字体设置见[公式指南](references/formula-guide.md)。

</details>

## 封面标识

学校和实验室标识可独立使用。无封面时跳过，目录、正文和结束页不添加标识。

![封面对比，左侧无标识，右侧左下为校徽、右下为实验室标识](asset/cover-logos.png)

提供新图片时，Codex 会分别询问是否保存。选择**仅本次使用**会保留原来的默认图。选择**永久保存**后，以后的汇报会自动读取本机副本，替换已有图片前会再次确认。

<details>
<summary>标识文件与命令</summary>

默认图片保存在 `~/.academic-ppt/logos/`，校徽为 `school.png`，实验室标识为 `lab.png`。本次指定的图片优先。可用 `--no-defaults` 跳过全部默认图，或用 `--no-school-default`、`--no-lab-default` 单独跳过一类。

```bash
# 不同场景的独立命令。lab 与 school 用法相同。
python scripts/brand_logos.py status
# 首次确认保存后
python scripts/brand_logos.py save school school.png
# 已有默认图且再次确认替换后
python scripts/brand_logos.py save school new.png --replace-if SHA256
# 自动读取默认图
python scripts/brand_logos.py apply --source work/final.pptx --output work/marked.pptx
# 本次用新校徽，实验室仍按默认设置
python scripts/brand_logos.py apply --source work/final.pptx --output work/once.pptx --school-logo school.png
```

</details>

## 隐藏对照页与页码

每份新制或重制的演示稿在末尾附一张隐藏创新页，用相同的材料展示另一种排版。备注标明对应的正文页，正常放映时自动跳过。

**页码只统计可见页。** 例如，文件共 10 页，其中 1 页隐藏，最后一张可见页显示 `9/9`。手动增删页面后，可用[页码刷新命令](#辅助脚本)重新计算总数。

![创新反馈机制：正常展示页与隐藏创新页形成对照，明确反馈后分别维护Memory和主体库](asset/feedback-memory.png)

你可以在元素库末尾的「补充模板」页写下建议，每条放在独立文本框中。个人偏好和反馈记录保存在本机 `.local/` 目录。详见[反馈与素材管理](references/library-workflow.md)。

## 辅助脚本

先在仓库根目录运行只读检查。命令会显示元素库的页数、补充区状态，以及本机编辑副本是否与库内版本冲突。

```bash
python scripts/inspect_reference_state.py
```

```mermaid
flowchart TD
    A["检查元素库"] --> B{"退出码"}
    B -->|0| C["可以开始选页"]
    B -->|1| D["根据 error 检查文件与配置"]
    B -->|2| E{"副本有冲突吗？"}
    E -->|是| F["备份两份文件并比较差异"]
    E -->|否| G["检查补充入口、待处理页及同步状态"]
    D --> A
    F --> G
    G -->|整理完成| A
```

遇到 `copy_conflict=true` 时，请先按[参考库整理流程](references/library-workflow.md)合并修改。检查结果可能含本机路径、建议原文和备注，提交问题前请先脱敏。反馈记录只保存在仓库内的 `.local/`，请使用普通目录和文件，避免链接到共享资源。

检查通过后，按需运行以下命令，每次使用新文件名输出。制作 4:3 起稿时，给复制命令加上 `--aspect-ratio 4:3`。

```bash
# 复制参考页
python scripts/clone_slides.py --slides 1,2,3,4,5 --output work/draft.pptx

# 按 reveal-1、reveal-2 等对象名前缀设置分步淡入
python scripts/apply_presenter_effects.py --source work/draft.pptx --output work/animated.pptx --duration 350

# 整理页码、字重、占位框和打开视图
python scripts/finalize_presentation.py --source work/animated.pptx --output work/final.pptx

# 手动增删页面后刷新页码
python scripts/refresh_page_numbers.py --source work/edited.pptx --output work/renumbered.pptx
```

## 贡献与许可

改动脚本后，在仓库根目录运行离线测试。安装 `Pillow` 后会一并检查封面标识。测试覆盖文件结构、页码、公式和参考库检查，实际放映效果仍需在 PowerPoint 中确认。

```bash
python -m unittest discover -s tests -v
```

欢迎通过 [Issues](https://github.com/realihang/academic-ppt-skill/issues) 提出问题、排版建议或可复现的使用案例，也欢迎提交 [Pull Request](https://github.com/realihang/academic-ppt-skill/pulls)。

提交时请附上适用场景与验证方式，并按[脱敏与打包指南](references/privacy-guide.md)检查幻灯片、备注、母版和嵌入资源。

本项目采用 [MIT 许可证](LICENSE)。字体、研究材料、论文原图及第三方素材遵循各自的许可。

## 致谢名单

<a href="https://github.com/tianyouzhao789"><img src="asset/tianyouzhao789.svg" width="64" height="64" alt="@tianyouzhao789" title="tianyouzhao789"></a>
