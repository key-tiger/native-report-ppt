# 原生可编辑实现

## 编辑合同

| 元素 | 推荐交付形式 |
|---|---|
| 标题、正文、数值、图例、图注 | 原生文字run；强调词单独设置 |
| 框、箭头、时间轴、流程与逻辑关系 | 原生形状/连线，按逻辑模块分组 |
| 常规图标 | 原生几何组合；备选SVG转形状并验证 |
| 对比表、指标表 | 原生表格 |
| 有数据的柱/线/散点等 | 原生图表及可改数据；复杂科学图附绘图源文件 |
| 数学公式 | Office Math优先；其他矢量形式需说明编辑范围 |
| 实验照片、显微图、局部生成插画 | 独立图片，可替换、裁剪、移动；标签独立 |
| 视频案例 | 独立媒体对象，配静态封面/关键帧 |

全页截图、全页生图、把图像伪装成大量切片均不能满足主要内容可编辑的要求。
临时预览可以栅格化；最终PPT必须保留文字和主要逻辑对象。

## 实现途径

可选择当前可用的python-pptx、PptxGenJS或PowerPoint编辑能力。不要为了本技能机械切换用户已确定的工具。
背景和稳定页框可用母版或统一辅助函数；重要对象使用可识别名称，如lwt:title、lwt:footer、lwt:icon:shield-check、lwt:panel:输入。

配套Python工具只依赖python-pptx，读取assets/design-tokens.json与assets/icon-primitives.json。示例：

```python
import sys
sys.path.insert(0, str(skill_dir / 'scripts'))
from lwt_native import new_presentation, add_frame, add_panel, add_text, add_icon, add_arrow

prs = new_presentation()
slide = prs.slides.add_slide(prs.slide_layouts[6])
area = add_frame(slide, '技术方案', '三阶段架构', footer=[
    {'text': '以闭环反馈实现'},
    {'text': '联合优化', 'color': 'FFC000', 'bold': True},
], page=1)
add_panel(slide, 0.4, area['y'] + 0.15, 3.8, 4.6, '输入与约束')
add_icon(slide, 'shield-check', 0.7, area['y'] + 0.8, 0.5)
add_text(slide, 1.3, area['y'] + 0.8, 2.5, 0.45, '历史一致与背景安全')
add_arrow(slide, 4.35, 3.5, 4.8, 3.5)
prs.save(output_path)
```

坐标均为英寸；辅助函数不会自动压缩字体或完成整页排版，调用者仍需布局和渲染检查。连接线返回原生线对象；后续移动模块时需重新核对连接位置。

## 字体与内容保护

- 原生文字写入a:ea，避免中文随主题或系统映射变化。
- 普通英文/数字使用统一字体；数学run按实际公式设置。
- 为换行保留高度，控制文本框内边距。避免手动用空格排版和逐字拆文本框。
- 标签和数字保持可复制；不要把正文转换成轮廓来掩盖字体问题。
- 已有PPT编辑尽量保留未改页面、备注、视频与对象关系。复杂对象复制/删除后重新打开确认。

## 验证步骤

1. 保存后使用PPTX库重新打开，确认页数、文本、原生表格与图表仍存在。
2. 运行audit_pptx.py，检查对象类型、中文字体槽、异常边界和大面积栅格提示。
3. 选择一页复杂图，确认关键文本和至少一个模块能够独立选择/修改；程序性检查可改一个临时副本再重开。
4. 使用PowerPoint或可用的Office渲染器导出页面，按qa.md检查。PowerPoint COM可用时以只读、无编辑窗口打开原稿；只关闭本任务创建的实例。COM失败时改用当前可用的渲染器，不结束用户现有进程。

原稿中的曲线通常是图片，未来新作在获得数据后应使用原生图表或附可编辑源文件。保留风格，同时改善编辑体验。

## 交付

输出PPTX与必要源文件。简短说明编辑范围，例如：“文字、流程、图标、表格和统计图可编辑；实验照片为独立可替换图片。”如有例外，明确具体对象及原因。

## 论文流程与思维导图组件

新增 [paper_flow.py](../scripts/paper_flow.py) 使用节点表绘制13类原生结构。接口、坐标、文字替换、曲线及连线重排要求见 [paper-flow-build.md](paper-flow-build.md)，子树与曲线布局见 [paper-mindmaps.md](paper-mindmaps.md)。
