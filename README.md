# native-report-ppt

**English** | [简体中文](README.zh-CN.md)

**A natively editable PPT skill built specifically for formal presentations and reports** — covering academic reports, competition defenses, national R&D grant proposals, project reviews, and technical interviews.

Instead of outputting flat screenshots or generic template walls, `native-report-ppt` strictly transfers proven reporting paradigms, flowchart topologies, and publication-grade visual grammar into **100% natively editable `.pptx` slides**—every title, paragraph, emphasis run, shape, connector, table, and speaker note can be directly edited in PowerPoint or WPS.

---

## Core Design Principles

1. **Paradigm-First, Zero Fabrication**: Every slide maps explicitly to a verified paradigm in the skill library (`Onsite / L01–L06`, `K01–K10`, `G01–G08`, `M01–M08`, `BW01–BW03`, `F01–F13`). No invented card templates or arbitrary decorative styles.
2. **Flow & Content Fit**: Template selection follows the actual narrative flow and logical task of each slide—never forcing mismatched layouts.
3. **Natively Editable Delivery**: All titles, body text, emphasis runs, flow boxes, arrows, tables, and speaker notes are native PowerPoint objects (`Microsoft YaHei` East Asian slot + `Arial` Latin slot + `Cambria Math` formulas). Only real photographs and scientific micro-charts are embedded as replaceable high-resolution images.
4. **Diagram Craft Standards**:
   - Direct on-diagram status & supervision tags (e.g., `Frozen` / `Trainable` pills and inline supervision labels) instead of bulky text-only legend boxes.
   - Segmented arrows around token blocks (`Block → Token Column → Block`)—zero lines piercing shapes or text.
   - Publication-grade 300-DPI micro-charts (`scripts/micro_charts.py`) instead of crude rectangle bars or stick lines.
5. **Automated Audit + Visual QA**: Every deck passes `scripts/audit_pptx.py` (object, font-slot, size, and boundary checks) plus rendered side-by-side visual inspection.

---

## Built-in Paradigm Systems

| System | IDs | Best For | Reference |
|---|---|---|---|
| **Defense & Multi-Image Composition** | `Onsite P1–P22` / `L01–L06` | Technical/competition defenses, open explainer loops, overview-to-zoom, problem-vs-response grids | [composition-recipes.md](references/composition-recipes.md) |
| **Executive & Keynote Reports** | `K01–K10` | Macro strategy, policy-to-industry hubs, timelines, pain-to-root brackets, need-capability loops, counterfactual branching, convergence summaries | [keynote-report-patterns.md](references/keynote-report-patterns.md) |
| **National R&D Grant Proposals** | `G01–G08` | High-density grant proposals, 5-task decompositions, split header bars, system integration, deliverables + tables, 2×3 risk matrices | [grant-proposal-patterns.md](references/grant-proposal-patterns.md) |
| **Top-Venue AI Paper Architectures** | `M01–M08` | World models, VLM/LLM backbones, diffusion/DiT dual-stream pipelines, training-only insets, JEPA EMA/stop-grad, red-diff graphical models | [top-venue-flowcharts.md](references/top-venue-flowcharts.md) |
| **Blue-White Standard Workflows** | `BW01–BW03` | Clean technical pipelines, stage labels, shared buses, external dashed feedback loops | [blue-white-workflows.md](references/blue-white-workflows.md) |
| **Algorithm Flows & Mindmaps** | `F01–F13` | Decision/iteration loops, optimization modeling, hierarchical metric trees, right/bilateral mindmaps | [paper-flow-patterns.md](references/paper-flow-patterns.md) |

---

## Preview Gallery

| Pain-to-Root + 300-DPI Micro-Charts (`K06`) | Top-Venue Dual-Stream Architecture (`M01/M02/M03`) |
| :---: | :---: |
| ![K06 Preview](assets/showcase/preview-k06-microcharts.png) | ![M01 Preview](assets/showcase/preview-m01-architecture.png) |

| National Grant 5-Task Decomposition (`G03`) | Multi-Image Problem vs. Response (`L03`) |
| :---: | :---: |
| ![G03 Preview](assets/showcase/preview-g03-grant-tasks.png) | ![L03 Preview](assets/showcase/preview-l03-image-text.png) |

---

## Directory Structure

```text
native-report-ppt/
├── SKILL.md                    # Agent execution specification & routing contract
├── README.md                   # English documentation
├── README.zh-CN.md             # Simplified Chinese documentation
├── agents/                     # Agent metadata
├── references/                 # Modular guides (design system, L/K/G/M/BW/F paradigms, QA)
├── assets/
│   ├── design-tokens.json      # Unified palette, typography, canvas, and line tokens
│   ├── composition/            # Onsite native ornament & layout catalog tokens
│   ├── paper-flow/             # F01–F13 SVG templates, blue-white previews & palettes
│   ├── text-composition/       # Native text visual grammar components
│   └── showcase/               # Rendered preview slides
└── scripts/
    ├── lwt_native.py           # Core native python-pptx frame, text, shape & icon helpers
    ├── onsite_composition.py   # L01–L06 native composition builders
    ├── blue_white_workflow.py  # BW01–BW03 blue-white workflow generator
    ├── paper_flow.py           # F01–F13 flowchart & mindmap generator
    ├── micro_charts.py         # 300-DPI Matplotlib micro-chart generators
    ├── text_composition.py     # Native text visual grammar builders
    ├── diagram_colors.py       # Semantic palette & legend utilities
    └── audit_pptx.py           # Automated OOXML font-slot, size & boundary auditor
```

---

## Installation & Requirements

### Requirements
- Python 3.9+
- Core packages: `python-pptx`, `matplotlib`, `Pillow`
- Optional for visual render QA: Microsoft PowerPoint (Windows COM) or LibreOffice (`soffice`)

```bash
pip install python-pptx matplotlib Pillow
```

### Install Globally via CLI (Recommended)

Once published to GitHub, install globally in one command using the open Agent Skills CLI (`-g` installs globally at user level, `-y` skips prompts):

```bash
# Install directly from GitHub
npx skills add key-tiger/native-report-ppt -g -y
```

### Install Globally via Git (No Node.js Required)

**macOS / Linux:**
```bash
git clone https://github.com/key-tiger/native-report-ppt.git ~/.agents/skills/native-report-ppt
```

**Windows (PowerShell):**
```powershell
git clone https://github.com/key-tiger/native-report-ppt.git "$HOME\.agents\skills\native-report-ppt"
```

### Manual / Offline Install
Copy the `native-report-ppt/` folder into your workspace (`.agents/skills/native-report-ppt/`) or global skills directory (`~/.agents/skills/native-report-ppt/`).

---

## Usage Examples

Explicitly invoke `native-report-ppt` in your prompt:

- *"Use `native-report-ppt` to create a 5-slide technical report on autonomous driving world models, strictly matching paradigms to the report flow."*
- *"Use `native-report-ppt` to draft a National Key R&D Program proposal deck (background, task decomposition, core architecture, expected outcomes, and risk matrix)."*
- *"Use `native-report-ppt` to draw a natively editable dual-stream DiT architecture diagram following `M01/M02`."*

Run the built-in structure auditor after generation:

```bash
python scripts/audit_pptx.py presentation.pptx --output audit.json
```

---

## License

[MIT](LICENSE) © 2026 key-tiger
