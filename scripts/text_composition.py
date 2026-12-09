"""Native text treatments learned from Onsite P3/P10/P12/P16/P21.

Use a treatment by the information role, not by applying every decoration.
Headings, bullets, numbered steps, highlighted facts and figure captions remain
separate editable objects. No text is rasterised.
"""
from pathlib import Path
import argparse
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches,Pt
from pptx.oxml.xmlchemy import OxmlElement
from lwt_native import add_text,add_arrow,_shape,new_presentation,add_frame


def add_marked_heading(target,x,y,w,text,*,size=18,color='navy',underline=True,h=.38):
    group=target.shapes.add_group_shape();group.name='lwt:text:marked-heading:'+text
    _shape(group,MSO_SHAPE.CHEVRON,x,y+h*.32,.12,h*.30,fill=color,line=None)
    shape=add_text(group,x+.20,y,w-.20,h,text,size=size,color=color,bold=True,margin=.005)
    for p in shape.text_frame.paragraphs:
        for run in p.runs:run.font.underline=underline
    return group


def add_square_bullets(target,x,y,w,h,items,*,size=16,color='ink',gap_pt=6):
    """items may be strings or lists of rich-text runs accepted by add_text."""
    group=target.shapes.add_group_shape();group.name='lwt:text:square-bullets'
    row=h/len(items)
    for i,item in enumerate(items):
        text=add_text(group,x,y+i*row,w,row-.03,item,size=size,color=color,margin=.008)
        text.text_frame.vertical_anchor=1
        for p in text.text_frame.paragraphs:
            props=p._p.get_or_add_pPr();props.set('marL',str(Inches(.18)));props.set('indent',str(-Inches(.17)))
            bullet=OxmlElement('a:buChar');bullet.set('char','□');props.append(bullet)
            p.space_after=Pt(gap_pt)
    return group


def add_numbered_steps(target,x,y,w,h,steps,*,size=17,detail_size=13,color='navy'):
    """steps=[{title, detail?}, ...]; numbered lecture steps, not BW algorithm nodes."""
    group=target.shapes.add_group_shape();group.name='lwt:text:numbered-explanation'
    row=h/len(steps);d=.34
    for i,step in enumerate(steps):
        yy=y+i*row
        if i<len(steps)-1:add_arrow(group,x+d/2,yy+d,x+d/2,yy+row,arrow=False,color=color,width=.85)
        _shape(group,MSO_SHAPE.OVAL,x,yy,d,d,fill=color,line=None)
        add_text(group,x,yy,d,d,f'{i+1:02d}',size=12,color='paper',bold=True,align='center',margin=.003)
        add_text(group,x+.48,yy-.015,w-.48,.36,step['title'],size=size,color=color,bold=True,margin=.005)
        if step.get('detail'):
            add_text(group,x+.48,yy+.40,w-.48,row-.45,step['detail'],size=detail_size,color='muted',margin=.005)
    return group


def add_figure_ribbon(target,x,y,w,text,*,h=.35,size=16,fill='navy'):
    group=target.shapes.add_group_shape();group.name='lwt:text:figure-ribbon:'+text
    _shape(group,MSO_SHAPE.RECTANGLE,x,y,w,h,fill=fill,line=None)
    add_text(group,x+.04,y+.005,w-.08,h-.01,text,size=size,color='paper',bold=True,align='center',margin=.005)
    return group


def add_labeled_value(target,x,y,w,h,value,label,*,ink='navy',fill='F5FAFE',value_size=24,label_size=13):
    group=target.shapes.add_group_shape();group.name='lwt:text:metric:'+label
    _shape(group,MSO_SHAPE.ROUNDED_RECTANGLE,x,y,w,h,fill=fill,line=None)
    add_text(group,x+.05,y+.04,w-.10,h*.49,value,size=value_size,color=ink,bold=True,align='center',margin=.005)
    add_text(group,x+.05,y+h*.64,w-.10,h*.28,label,size=label_size,color=ink,align='center',margin=.005)
    return group


def gallery(output):
    prs=new_presentation()
    s=prs.slides.add_slide(prs.slide_layouts[6])
    add_frame(s,'native-report-ppt｜文字也承担讲解结构','标题、正文与步骤的层级',
              footer='以文字角色组织层级，用少量标记引导阅读',page=1)
    add_marked_heading(s,.60,1.80,5.25,'先明确任务与输入条件',size=20)
    add_square_bullets(s,.84,2.40,5.0,1.25,[
        [dict(text='输入对象：',bold=True),dict(text='说明来源和关键边界。')],
        [dict(text='核心要求：',bold=True),dict(text='只强调承担论证的',color='ink'),dict(text='具体事实',color='red',bold=True),dict(text='。')]],size=17)
    add_marked_heading(s,.60,4.12,5.25,'再解释动作与输出',size=20)
    add_square_bullets(s,.84,4.74,5.0,1.20,[
        [dict(text='动作与对象：',bold=True),dict(text='让文字对应图中的操作。')],
        [dict(text='输出与作用：',bold=True),dict(text='把主判断放在稳定位置。')]],size=17)
    add_numbered_steps(s,7.05,1.90,5.45,4.10,[
        dict(title='定位讲解对象',detail='标题突出对象，缩进正文补充条件。'),
        dict(title='说明核心动作',detail='保持相同粒度，关键词与示意图对应。'),
        dict(title='落到一句结论',detail='数字、单位和事实依据来自当前资料。')])
    s.notes_slide.notes_text_frame.text='文字处理示例，来自Onsite P3的标题标记/下划线/方形项目符号与P10的编号讲解步骤。编号只用于讲解步骤，不改变蓝白流程图无编号约定。'
    s=prs.slides.add_slide(prs.slide_layouts[6])
    add_frame(s,'native-report-ppt｜文字也承担讲解结构','参数、图题与结论的分工',
              footer=[dict(text='文字、证据与图形共同突出'),dict(text='一项主判断',color='yellow')],page=2)
    add_marked_heading(s,.60,1.82,5.70,'设备名作为小标题',size=20,color='6D5885')
    add_text(s,.82,2.42,5.25,.45,[dict(text='规格口径：',bold=True),dict(text='数值、单位和适用条件保持在一起。')],size=17)
    add_labeled_value(s,.84,3.14,2.08,1.15,'275','TOPS INT8',ink='6D5885',fill='EEE8F5',value_size=30)
    add_labeled_value(s,3.16,3.14,2.08,1.15,'64 GB','内存',ink='6D5885',fill='EEE8F5',value_size=27)
    add_text(s,.84,4.65,4.70,.70,'参数区把“数值—指标名”成组呈现，不把每项都写成同样长度的句子。',size=17)
    add_figure_ribbon(s,7.05,1.87,5.50,'图题说明证据的具体含义',size=18)
    add_text(s,7.25,2.57,5.05,.65,[dict(text='比较时：',bold=True),dict(text='对齐指标与当前结果，说明紧邻证据。')],size=17)
    add_text(s,7.25,3.60,5.05,1.15,[dict(text='讲解重点：',bold=True),dict(text='一段只突出'),dict(text='1—2个关键词',color='red',bold=True),dict(text='，通过字号、字重、颜色和位置形成层级。')],size=18)
    add_text(s,7.25,5.20,5.05,.60,'按文字角色选择形式，让层级与讲解顺序一致。',size=17,color='navy',bold=True)
    s.notes_slide.notes_text_frame.text='图题条、局部数字强调和结论条来自Onsite P4/P16/P21。275TOPS INT8和64GB是本次用户提供N210手册规格，仅用于参数排版示例。'
    output=Path(output);output.parent.mkdir(parents=True,exist_ok=True);prs.save(output);return output


if __name__=='__main__':
    parser=argparse.ArgumentParser();parser.add_argument('--gallery',type=Path,required=True)
    print(gallery(parser.parse_args().gallery))
