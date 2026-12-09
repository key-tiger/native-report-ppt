# native-report-ppt

[English](README.md) | **简体中文**

**专为汇报场景打造的原生可编辑 PPT 制作技能**——适用于学术汇报、竞赛答辩、项目进展/结题汇报、国家重点研发计划与基金申报以及个人面试汇报。

拒绝整页截图与泛化模板，`native-report-ppt` 严格遵循已沉淀的多套高水准汇报范式与顶会画图规范，输出 **100% 原生可编辑的 `.pptx` 文件**——全部标题、正文、重点强调、流程框、连线、表格与演讲备注均可在 PowerPoint / WPS 中直接选中和二次修改。

---

## 核心特色与硬性规范

1. **严格遵循范式，严禁自行捏造**：每一页版式骨架、图文排版与架构流程图均明确溯源至技能库既有范式（`Onsite / L01–L06`、`K01–K10`、`G01–G08`、`M01–M08`、`BW01–BW03`、`F01–F13`），不凭空发明卡片模板或随意堆砌装饰。
2. **模板紧密贴合汇报流程与内容**：先理清整套汇报主线与单页论证任务，再匹配最契合的范式体系，拒绝机械生搬硬套。
3. **原生可编辑交付**：标题、正文、局部强调、流程框、箭头、表格与演讲备注全部为 PowerPoint 原生对象（中文显式写入 `微软雅黑` 东亚字体槽，英文/数字 `Arial`，数学公式 `Cambria Math`）；仅真实照片与科学微图保留为独立可替换高分图片。
4. **图示细节三条红线**：
   - 冻结/可训练状态与训练监督语义优先**直接标注在模块或连线旁**，不单开占版面的纯文字“图例说明”框；
   - 连线严禁穿过 Token 块或节点，块间 Token 采用**分段箭头**（`前块 → Token列 → 后块`）；
   - 卡片内微观曲线/轨迹/长尾分布严禁用光秃矩形条或直棍拼凑，统一调用 `scripts/micro_charts.py` 输出 **300 DPI 出版级微图**。
5. **自动审查＋渲染目视双验收**：每份成稿运行 `scripts/audit_pptx.py` 检查对象、字体槽、字号与边界，并通过渲染出图与源范式并排核验。

---

## 内置 6 大范式体系

| 范式体系 | 编号范围 | 适用汇报场景 | 参考文档 |
|---|---|---|---|
| **竞赛答辩与多图讲解体系** | `Onsite P1–P22` / `L01–L06` | 技术/竞赛答辩、开放式循环讲解、总览选区放大、问题/对策上下多图逐列对应 | [composition-recipes.md](references/composition-recipes.md) |
| **高层专题与主旨汇报体系** | `K01–K10` | 国际/国内战略背景、政策产业枢纽、学科时间轴、现象→原因→大括号归因、需求能力闭环、反事实分叉、汇聚展望 | [keynote-report-patterns.md](references/keynote-report-patterns.md) |
| **国家重点研发计划申报体系** | `G01–G08` | 国家级重大项目申报、五课题协同分解、深蓝＋浅蓝双拼标题条、三栏系统集成、预期成果证书＋表格、六宫格红/橙/绿风险矩阵 | [grant-proposal-patterns.md](references/grant-proposal-patterns.md) |
| **顶会/顶刊 AI 架构流程图** | `M01–M08` | 世界模型、VLM/LLM 统一骨干、双轨 DiT 层间注入、`仅训练阶段`灰框隔离、JEPA 双支 EMA/stop-grad、概率图红线增量对比 | [top-venue-flowcharts.md](references/top-venue-flowcharts.md) |
| **标准蓝白流程预设** | `BW01–BW03` | 常规科研技术路线、实验流程、共享分流/汇流总线与主体外侧虚线反馈 | [blue-white-workflows.md](references/blue-white-workflows.md) |
| **传统算法流程与思维导图** | `F01–F13` | 菱形条件判断与迭代回路、目标-变量-约束建模、分层指标树、右展/双侧思维导图 | [paper-flow-patterns.md](references/paper-flow-patterns.md) |

---

## 成稿效果预览

| 痛点归因＋300 DPI 出版级微图（`K06`） | 顶会双轨架构＋图上直标（`M01/M02/M03`） |
| :---: | :---: |
| ![K06 预览](assets/showcase/preview-k06-microcharts.png) | ![M01 预览](assets/showcase/preview-m01-architecture.png) |

| 国家重点研发五课题协同分解（`G03`） | 实景多图问题与对策逐列对应（`L03`） |
| :---: | :---: |
| ![G03 预览](assets/showcase/preview-g03-grant-tasks.png) | ![L03 预览](assets/showcase/preview-l03-image-text.png) |

---

## 目录结构

```text
native-report-ppt/
├── SKILL.md                    # Agent 执行主规范与范式路由合同
├── README.md                   # 英文发布说明
├── README.zh-CN.md             # 简体中文发布说明
├── agents/                     # Agent 元数据配置
├── references/                 # 模块化参考文档（设计系统、L/K/G/M/BW/F 范式、验收规范）
├── assets/
│   ├── design-tokens.json      # 统一色板、字体槽、画布与线宽 Token
│   ├── composition/            # Onsite 原生矢量装饰与版式配置
│   ├── paper-flow/             # F01–F13 矢量 SVG 模板、蓝白预览与作图色板
│   ├── text-composition/       # 原生文字视觉语法组件库
│   └── showcase/               # 渲染成稿预览图
└── scripts/
    ├── lwt_native.py           # 核心原生 python-pptx 页框、富文本、形状与图标工具
    ├── onsite_composition.py   # L01–L06 原生讲解构图生成器
    ├── blue_white_workflow.py  # BW01–BW03 蓝白流程图生成器
    ├── paper_flow.py           # F01–F13 流程图与思维导图生成器
    ├── micro_charts.py         # 300 DPI Matplotlib 微观科学示意图生成器
    ├── text_composition.py     # 原生文字排版组件生成器
    ├── diagram_colors.py       # 语义配色与原生图例工具
    └── audit_pptx.py           # OOXML 字体槽、字号、对象与边界自动审查脚本
```

---

## 安装与环境依赖

### 环境依赖
- Python 3.9+
- 核心依赖：`python-pptx`、`matplotlib`、`Pillow`
- 渲染验收（可选）：Microsoft PowerPoint（Windows COM）或 LibreOffice（`soffice`）

```bash
pip install python-pptx matplotlib Pillow
```

### 一行指令全局安装（推荐）

发布到 GitHub 后，可通过通用 Agent Skills CLI 一键安装到全局（`-g` 表示用户级全局安装，`-y` 自动确认）：

```bash
# 从 GitHub 一键全局安装
npx skills add key-tiger/native-report-ppt -g -y
```

### 通过 Git 直接安装到全局（无需 Node.js）

**macOS / Linux：**
```bash
git clone https://github.com/key-tiger/native-report-ppt.git ~/.agents/skills/native-report-ppt
```

**Windows（PowerShell）：**
```powershell
git clone https://github.com/key-tiger/native-report-ppt.git "$HOME\.agents\skills\native-report-ppt"
```

### 本地离线安装
将整个 `native-report-ppt/` 目录复制到工作区（`<项目目录>/.agents/skills/native-report-ppt/`）或全局技能目录（`~/.agents/skills/native-report-ppt/`）即可生效。

---

## 使用示例

在对话中直接点名调用 `native-report-ppt`：

- 「使用 `native-report-ppt` 制作一份 5 页自动驾驶世界模型前沿调研汇报，按汇报逻辑匹配最贴合的范式。」
- 「使用 `native-report-ppt` 撰写国家重点研发计划申报答辩 PPT（含研究背景、课题分解、核心架构、预期成果与风险矩阵）。」
- 「使用 `native-report-ppt` 按 `M01/M02` 顶会范式绘制一张原生可编辑双轨 DiT 模型架构图。」

生成后可运行内置结构审查脚本校验字体槽与对象完整性：

```bash
python scripts/audit_pptx.py presentation.pptx --output audit.json
```

---

## 开源协议

[MIT](LICENSE) © 2026 key-tiger
