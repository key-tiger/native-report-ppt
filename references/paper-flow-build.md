# 流程图与思维导图：原生制作入口

## 后续流程图的优先入口

优先使用 [blue_white_workflow.py](../scripts/blue_white_workflow.py) 的蓝白预设BW01/BW02/BW03，规则、示例和嵌入调用见 [blue-white-workflows.md](blue-white-workflows.md)。它们学习自用户第13、15、17页右图，包含中文阶段标签、核心蓝底白字、共享分流/汇流总线和外绕虚线反馈。蓝白是后续流程图的优先视觉，拓扑按当前材料调整。

下列原有13类模板、生成入口及配色样本完整保留，待用户需要其他方案时再选用。原生文字、节点和连线的编辑原则对两套入口都适用。

## 文件

- [templates.json](../assets/paper-flow/templates.json)：13 类结构的节点、坐标、边、分区和注释。
- [paper_flow.py](../scripts/paper_flow.py)：将结构绘制为原生 PowerPoint 对象或 SVG。
- [可编辑模板](../assets/paper-flow/流程图与思维导图模板.pptx)：每类一页，13 页。
- [paper-flow-atlas.md](paper-flow-atlas.md)：53 张参考图与逐图学习点。
- [sources.json](../assets/paper-flow/sources.json)：原文件哈希、页码、裁切框、图题及归纳映射。
- [svg/](../assets/paper-flow/svg/)：与节点表同源的 13 张结构预览。

工具依赖 python-pptx；模板坐标在 1200×500 设计画布中，调用时按内容区等比缩放。实际节点、关系和标签来自当前材料。

## 生成样本

在本技能目录执行：

```text
python scripts/paper_flow.py --pptx output/templates.pptx --svg-dir output/svg
python scripts/paper_flow.py --template F02 --pptx output/mindmap.pptx
```

样本内没有原论文截图，节点、文字、连线为原生对象。每页备注给出用途与适配要求，页内保留结构来源。原论文裁图是学习参考，位于 assets/paper-flow/figures/。

## 嵌入正在制作的页面

```python
import copy
from paper_flow import load_templates, add_flow

spec = copy.deepcopy(next(t for t in load_templates() if t['id'] == 'F02'))
# 先按实际内容修改节点、边和布局；仅长度接近的改字可用 label_overrides。
add_flow(slide, spec, area, label_overrides={'root': '当前研究主题'}, palette='C06')
```

scripts 路径需与既有 lwt_native.py 调用方式一样加入 sys.path。area 为 add_frame 返回的 x/y/w/h，或其他指定内容矩形。节点增删后同时修改边；不能只改名字就把一种方法的拓扑套到另一种方法上。

## JSON 字段

| 对象 | 字段 | 含义 |
|---|---|---|
| template | id/name/use/message/sources | 编号、名称、用途、讲解重点和来源 |
| node | id/text/box | 唯一标识、文字、[x,y,w,h] |
| node | role/shape/font_pt | 色彩角色、形状、实际PPT字号 |
| edge | from/to/from_port/to_port | 起终节点与 left/right/top/bottom 边中点 |
| edge | via | 中间折点坐标列表 |
| edge | directed | 是否在末段画箭头；层级关系一般 false |
| edge | curve | 用平滑曲线连接两端；本库用于无箭头层级线，和 via 不同时使用 |
| edge | dashed | 辅助线样式；语义由实际图例定义 |
| group | id/title/box/dashed/accent | 区域容器与局部强调 |
| label | text/box/font_pt | 出口条件、层名、注释 |

本表的角色颜色映射属于保留的paper_flow.py旧接口：普通白底、输入/输出浅蓝、核心深蓝、判断与强调浅橙。后续优先蓝白入口中，普通节点白底蓝框、核心蓝底白字；用户需要旧配色方案时再使用本表角色映射。

## 适配操作

- **长文字**：先缩短标签，调整 box 或拆节点，再调整字号。绘制器不自动收缩文字。
- **增分支**：分配子树区域后，再设置父节点中心、曲线和叶节点基线。更改 F02/F08 时参考 paper-mindmaps.md。
- **改流程方向**：同时调整节点布局、端口、折点和出口标签。
- **改条件**：明确每个出口的条件，回路线回到真实更新节点。
- **突出改进**：复制 F09 的局部区域容器，范围只包含变化步骤，主干保持对应。
- **矩阵验证**：F10 是 5 折示例。分组数据与时序数据的实际划分另按研究设计，不能直接沿用随机划分。
- **公式与真实图像**：复杂公式按 editable-build.md 用 Office Math；照片/真实结果作为可替换图片，标签仍原生。

## 编辑范围与边界

每张图以 lwt:flow:<模板号> 分组；每个节点再以 lwt:flow:node:<id> 分组，便于定位。节点内包含形状与原生文字；主干为原生线段，思维导图分支为原生自由路径。复杂曲线在 PPT 与 SVG 中均为原生三次贝塞尔路径。它们不是图片。

文字可直接修改；移动节点之后需重排连线。当前版本的路由由 JSON 参数定义，未实现自动吸附和自动避障。只改颜色/文字通常可直接编辑，增删节点或整体变更结构时，改 JSON 后重新生成更稳定。

## 验证

1. 保存并重开 PPTX，确认文字、形状、自由路径和连线仍存在。
2. 运行 scripts/audit_pptx.py，检查越界、字号、中文字体槽及栅格提示。
3. 用 PowerPoint 或其他可用 Office 渲染器导出实际页面，检查连线、字形、条件标签和分组区域。
4. 选择一份临时副本，修改主题文字后保存重开，确认变更保留。检查全部缩略图，并放大树枝密集、带回路和多输入的页面。


## 选择配色与插入图例

本节仅说明保留的paper_flow.py旧模板接口：该接口默认C01，可传palette='C05'/'C06'/'C07'或命令行--palette C06。后续流程图优先使用本文开头的blue_white_workflow.py蓝白入口。C02/C03/C04为类别/数据图例，使用diagram_colors.add_legend；其颜色不直接套到流程节点。完整来源、映射和示例见 [diagram-color-legends.md](diagram-color-legends.md)。
