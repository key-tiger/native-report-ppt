# 图标、技术示意与生图素材

## 当前用户绘图偏好

2026-11-16用户要求需要新绘图时优先调用当前可用的最先进绘图模型，执行 [drawing-model-policy.md](drawing-model-policy.md)。已有的原生图标、箭头、版式和框图可以直接迁移；新画插画、装置或场景优先高能力绘图模型，精确文字和主要逻辑回到PPT原生对象中。

## 图标语言

Onsite P6/P7/P12使用车辆、趋势、安全盾牌、文档、分支、层级结构和检查等概念图标。共同特点：深蓝、几何清楚、线条适中、白色或透明底，轮廓在小尺寸仍可辨认。

图标的职责是帮助定位概念。相同概念沿用同一图标；复杂机制用示意图说明，不依靠抽象图标堆叠。

已有图标优先复用与当前稿一致的原生PPT几何组合或矢量组件；新图按上述模型优先策略执行。需要原生可编辑时再将核实的图形重建为PPT对象。交付时逐项说明编辑方式；SVG是矢量，不自动等于已拆成PPT可编辑路径。

配套图标：car、shield-check、document、chart、nodes、clock、filter、map。scripts/lwt_native.py可直接添加原生形状组合，assets/icons/提供同源SVG。

统一要求：深蓝002060；同页大小与视觉线宽一致；方向和角度一致；边缘锐利；有足够内部留白。容器圆圈是可选背景，标签在PPT里单独写。

## 技术示意的构图

- 使用稳定角色图例、相同尺度、可追踪的连接与明确的输入输出。
- 道路类图用浅灰路面、灰色虚线车道、蓝/红/绿/灰角色色；不要把这套角色色泛化到无关学科。
- 光学/医学示意按资料表达结构。装置、层次、光路和组织关系需要科学正确；色彩可按物理意义使用，页面容器仍保持蓝白体系。
- 机制、变量、公式、标尺、坐标和标签保留原生对象；已有复杂图有可编辑源文件时一并交付。
- 数据图从数据生成，可用原生图表、编辑性足够的矢量及绘图代码。实验照片、成像结果、测量曲线须来自真实材料。

## 使用生图模型的判断

适合：局部装置外观概念、白底科学插画、不可合理几何化的组织/器官示意、需要背景移除的用户素材。
流程图、框架图等已有合适模板时直接迁移。需要新绘图的视觉探索时优先高能力绘图模型，正式交付将精确节点、文字、连线和数据保留为原生对象；当前流程外观仍沿用已确认蓝白方案。

根据当前环境的实际图像生成技能/工具执行，不虚构可用工具或固定API。需要用户参考图时使用真实附件或本地路径；引用本技能参考页时，把它作为风格输入，并明确当前素材的内容。

## 生图提示词组成

提示词写明：科学对象与关系＋在页面中的用途和大小＋镜头/视角＋背景＋色彩角色＋边缘与留白＋必须保留的细节。限定无文字/无标签，标签回到PPT里添加。

局部科学插画模板：

> Create a precise scientific illustration of [object and verified physical relationships] for a formal Chinese research defense slide. Use the supplied reference for its restrained academic visual language: white or transparent background, crisp boundaries, clean geometry, navy #002060 and secondary blue #143377 for structural elements, restrained red #C00000 only for the focal mechanism. Maintain a consistent [orthographic/isometric] viewpoint and generous clear space around the object. Show [specific required details]. This is a local illustration to be placed inside a native editable PowerPoint panel. No text, numbers, labels, legends, logos, watermark, decorative glow, glass effects, or unrelated visual elements. Output [aspect ratio and resolution]; preserve transparency when requested.

需要呈现真实实验结果时，先读取用户原图并执行授权范围内的裁剪/排版。不能用此模板生成结果证据。

新图标必须使用生图模型时：

> A single clean academic pictogram representing [concept], matching the attached formal technical presentation reference. Monochrome navy #002060, consistent medium outline weight, simple geometric construction, frontal view, centered with even padding, transparent background. No text, no shadow, no gradient, no 3D rendering, no glow, no surrounding objects.

生成PNG图标仍是栅格素材。用户要求编辑图标时，将其简化重建成原生几何/矢量路径，或使用已有原生图标库；不能把栅格插入后宣称每条线可编辑。

## 生图后的检查

按最终页面尺寸查看：关系正确、没有伪文字、边缘干净、无异常肢体/零件、角色和尺度一致、背景透明无光晕、细节没有超过可读范围。
将标签、箭头、图例和结论放回PPT的原生对象中。检查插画与页面框架的颜色、视角、线宽和视觉重心协调。

“自然、专业”的验收落在这些可观察细节上，不依赖对图像创作来源作保证。

## 精确流程与思维导图

流程图、思维导图、指标树优先使用 [paper-flow-patterns.md](paper-flow-patterns.md) 的结构库及 [paper-flow-build.md](paper-flow-build.md) 的原生绘制器。主题、节点、文字、判断、分支和回路保持独立可编辑。

## 作图与图例的扩充配色

参见 [diagram-color-legends.md](diagram-color-legends.md) 与 [diagram-palettes.json](../assets/paper-flow/diagram-palettes.json)。页框以Onsite为主，类别、角色、思维导图分区和连续量按图内语义使用对应色板。颜色映射跨页固定，类别以符号/线型补充，数值色阶标范围与单位。
