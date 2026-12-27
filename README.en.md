# Academic PPT

<p align="center">
  <a href="LICENSE"><img src="asset/license-mit.svg" alt="License: MIT" height="24"></a>
  &nbsp;
  <a href="SKILL.md"><img src="asset/codex-skill.svg" alt="Codex Skill" height="24"></a>
  &nbsp;
  <a href="assets/reference.pptx"><img src="asset/editable-pptx.svg" alt="Editable PPTX" height="24"></a>
</p>

<p align="center"><a href="README.md">简体中文</a> · <strong>English</strong></p>

Academic PPT helps you turn papers, experimental results, or existing slides into clean, editable PowerPoint decks with Codex — built for lab meetings, research proposals, and thesis defenses. Each slide includes structured speaker notes covering figure reading order, key numbers, scope boundaries, and source citations.

![Academic PPT overview: native masters, two aspect ratios, 95 layout patterns, and 13 modular parts](asset/en/overview.png)

[Installation & Updates](#installation--updates) · [Quick Start](#quick-start) · [Workflow](#workflow) · [Design Specs](#design-specs) · [Templates & Elements](#templates--elements) · [Native Equations](#editable-math-equations) · [Cover Logos](#cover-logos) · [Helper Scripts](#helper-scripts) · [Contributing & License](#contributing--license) · [Acknowledgments](#acknowledgments)

## Installation & Updates

Send the prompt below to Codex to install or update the skill:

```text
Please install or update Academic PPT from https://github.com/realihang/academic-ppt-skill.
Check the active skills directory in this environment and name the folder academic_ppt.
Back up any existing installation first while preserving .local/, custom templates, palettes, and element libraries.
Verify dependencies, masters, and the element library, and confirm it can be invoked via $academic_ppt.
```

Creating and previewing PPTX decks requires presentation editing and rendering support in your environment. The helper scripts use Python 3.10+ and `lxml`, and handling cover logos additionally requires `Pillow`.

<details>
<summary>Manual installation or update</summary>

Download the [ZIP archive](https://github.com/realihang/academic-ppt-skill/archive/refs/heads/main.zip), rename the folder containing `SKILL.md` to `academic_ppt`, and place it inside your environment's skills directory. You can also install via Git inside that directory:

```bash
git clone https://github.com/realihang/academic-ppt-skill.git academic_ppt
cd academic_ppt
python -m pip install -r requirements.txt
# Optional for school and lab logos
python -m pip install Pillow
```

Once you confirm there are no local uncommitted edits to keep, run `git pull --ff-only` in the repo root to update. If Codex does not pick up the skill right away, verify the path is `academic_ppt/SKILL.md` and start a fresh session.

</details>

## Quick Start

After uploading your materials, specify the audience, duration, and the key questions you want to emphasize.

**Paper Presentation**

```text
Use $academic_ppt to build a 15-minute presentation from this paper.
The audience knows the domain background but has not read the paper.
Focus on what problem the method solves, walk through key experiments using source figures, and point out where evidence is still limited.
```

**Revising an Existing Deck**

```text
Use $academic_ppt to revise this PPTX while preserving original figures, data, sources, and existing speaker notes.
Use C01 on slide 6 to show inputs, core steps, and validation, and E01 (figure left, notes right) on slide 9.
Check for text overflow and image clipping, and save to a new PPTX file.
```

## Workflow

![Workflow: inspect library, structure content, pick layout and parts, build visual slides, add notes and pacing, verify and deliver](asset/en/workflow.png)

## Design Specs

Each body slide layout is chosen by the rendered length of its bottom takeaway line. If a summary exceeds two lines at 28 pt, move the extra explanation into speaker notes or split across two slides.

![Layout selection: Layout 1 for no takeaway bar, Layout 2 for a 1-line summary, Layout 3 for a 2-line summary](asset/en/layout-selection.png)

| Item | Default Setting |
| --- | --- |
| Fonts | Microsoft YaHei (Chinese), Arial (English & numbers) |
| Font Sizes | 36 pt slide title; 24 / 22 / 20 pt body levels; 28 pt summary bar |
| Font Weight | Bold for titles, body text, and table headers; regular for table body cells |
| Palette | Primary Blue `#084B99`, Light Blue `#ECF2FE`, Key Contrast Red `#C00000` |
| Pagination | Top-right corner, Arial 20 pt, Bold |

Full rules are documented in [Design Guide](references/design-guide.md) and [Composition & Palette Guide](references/composition-guide.md) *(reference docs are currently in Chinese)*.

## Templates & Elements

Both native masters can be downloaded and opened directly in PowerPoint. `16:9` is the default; adapting to `4:3` redistributes column widths and margins while keeping hierarchy intact.

| Resource | Contents |
| --- | --- |
| [16:9 Reference PPTX](assets/reference.pptx) · [Overview](assets/previews/template-overview-16x9.png) | 7 baseline slides: Cover, Agenda, Layouts 1–3, Typography & Palette, Freeform |
| [4:3 Reference PPTX](assets/reference-4x3.pptx) · [Overview](assets/previews/template-overview-4x3.png) | Same native structure reflowed for 4:3 proportions |

[Download Element Library](assets/element-reference.pptx) · [Browse Element Catalog by ID](references/element-catalog.md)

![Element library samples: flows, feedback cycles, figures, tables, trees, and ablation configs](asset/en/element-gallery.png)

## Visuals, Text & Paced Delivery

Source paper figures preserve their original axes, legends, aspect ratios, and citations, and remain freely movable, scalable, and croppable. Surrounding labels, callouts, connectors, and tables stay individually editable.

![Visual assembly: use standalone bricks and compose diagrams with native labels, arrows, and containers](asset/en/visual-assembly.png)

Multi-step workflows can use staged fade-ins, comparison views can reveal callouts on click, and agenda items support native jump links. Speaker notes record click cues; verify interactive playback in desktop PowerPoint.

## Editable Math Equations

Write inline equations as `$x_i^2$` and display equations in their own paragraph, keeping each equation within a single contiguous text run. Converted equations can be edited directly in PowerPoint's Equation Editor.

![Comparison of one Dice formula: native editable stacked fraction on the left, compatible fallback text on the right](asset/en/native-equations.png)

Viewers without Office Math support fall back cleanly to the linear compatible text embedded in the same shape.

<details>
<summary>Equation conversion command & layout checks</summary>

```bash
python scripts/apply_native_math.py --source work/final.pptx --output work/final-math.pptx
```

The script flags potential line wraps, horizontal overflow, or insufficient box height, and halts with slide/shape diagnostics if an equation cannot be parsed. Supported LaTeX syntax, macros, and math fonts are listed in [Formula Guide](references/formula-guide.md).

</details>

## Cover Logos

University and lab logos can be enabled independently and appear **only on the cover slide**. Decks without a cover skip logo placement; agenda, body, and closing slides stay logo-free.

![Cover comparison: no logos on the left, university emblem bottom-left and lab logo bottom-right on the right](asset/en/cover-logos.png)

When you provide new logo images, Codex asks whether to use them **for this deck only** or **save as default**. Stored defaults are reused automatically on future decks, and replacing an existing default asks for explicit confirmation first.

<details>
<summary>Logo storage & CLI commands</summary>

Saved defaults live in `~/.academic-ppt/logos/` as `school.png` and `lab.png`. Per-run CLI flags override defaults, and `--no-defaults`, `--no-school-default`, or `--no-lab-default` skip saved logos selectively.

```bash
# Independent commands per scenario (same usage for lab and school)
python scripts/brand_logos.py status
# Save after first confirmation
python scripts/brand_logos.py save school school.png
# Replace an existing default after confirmation
python scripts/brand_logos.py save school new.png --replace-if SHA256
# Apply saved defaults
python scripts/brand_logos.py apply --source work/final.pptx --output work/marked.pptx
# Use a custom school logo once while keeping the default lab logo
python scripts/brand_logos.py apply --source work/final.pptx --output work/once.pptx --school-logo school.png
```

</details>

## Hidden Comparison Slide & Pagination

Every newly created or revised deck appends one **hidden alternative-layout slide** at the end, presenting the same facts and evidence using a different visual grouping. Its speaker notes identify the paired body slide, and normal slideshow playback skips it automatically.

**Pagination counts visible slides only.** For example, in a 10-slide file with 1 hidden slide, the last visible slide displays `9/9`. After manually adding or removing slides, run the [page-number refresh script](#helper-scripts) to update totals.

![Innovation feedback loop: normal slide A vs hidden alt-layout slide A', updating Memory and the main library upon explicit feedback](asset/en/feedback-memory.png)

You can also jot suggestions into individual text boxes on the "Supplement Templates" page at the end of the element library. Personal preferences and feedback logs stay inside your git-ignored `.local/` folder. See [Library Workflow](references/library-workflow.md) for details.

## Helper Scripts

Run this read-only check from the repository root. It shows the number of slides in the element library, any pending additions, and whether the installed library and your working copy have conflicting edits.

```bash
python scripts/inspect_reference_state.py
```

```mermaid
flowchart TD
    A["Inspect library"] --> B{"Exit code"}
    B -->|0| C["Start selecting slides"]
    B -->|1| D["Check the error, files and settings"]
    B -->|2| E{"Conflicting edits?"}
    E -->|Yes| F["Back up both copies and compare changes"]
    E -->|No| G["Check the inbox, pending slides and sync status"]
    D --> A
    F --> G
    G -->|After resolving| A
```

If `copy_conflict=true`, reconcile the edits using the [library workflow](references/library-workflow.md). Redact local paths, feedback and speaker notes before sharing a report. Keep feedback records in the repository's private `.local/` directory. Use regular files and directories to avoid redirecting local data to shared assets.

After a successful check, run the commands you need, writing each step to a new file. Pass `--aspect-ratio 4:3` to `clone_slides.py` when starting a 4:3 deck.

```bash
# Clone baseline slides
python scripts/clone_slides.py --slides 1,2,3,4,5 --output work/draft.pptx

# Apply grouped click-to-fade-in animations by reveal-1, reveal-2 object prefixes
python scripts/apply_presenter_effects.py --source work/draft.pptx --output work/animated.pptx --duration 350

# Normalize pagination, font weights, unused placeholders, and default slide view
python scripts/finalize_presentation.py --source work/animated.pptx --output work/final.pptx

# Recalculate visible slide numbers after manual edits
python scripts/refresh_page_numbers.py --source work/edited.pptx --output work/renumbered.pptx
```

## Contributing & License

Run the offline tests from the repository root after changing the scripts. Install `Pillow` to include cover logo checks. Tests cover file structure, slide numbers, equations and library checks. Verify playback in PowerPoint separately.

```bash
python -m unittest discover -s tests -v
```

Issues, layout ideas, reproducible use cases, and Pull Requests are welcome via [Issues](https://github.com/realihang/academic-ppt-skill/issues) and [Pull Requests](https://github.com/realihang/academic-ppt-skill/pulls).

When contributing, please describe the target scenario and verification steps, and audit slides, notes, masters, and embedded media against [Privacy & Packaging Guide](references/privacy-guide.md).

Released under the [MIT License](LICENSE). Fonts, user research materials, paper figures, and third-party assets remain subject to their respective licenses.

## Acknowledgments

<a href="https://github.com/tianyouzhao789"><img src="asset/tianyouzhao789.svg" width="64" height="64" alt="@tianyouzhao789" title="tianyouzhao789"></a>
