"""Native presentation compositions learned from the user's Onsite source.

This module reuses presentation structure and ornaments. The protected blue-white
workflow generator and its palettes are independent and are not modified here.
Coordinates are inches. All titles, captions, frames and leaders remain editable.
"""
from pathlib import Path
import argparse
import json
from copy import deepcopy

from lxml import etree
from PIL import Image
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt

from lwt_native import new_presentation, add_frame, add_text, add_arrow, _shape

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / 'assets/composition'


def _group(slide, name):
    g = slide.shapes.add_group_shape()
    g.name = 'lwt:composition:' + name
    return g


def _box(target, x, y, w, h, *, fill=None, color='navy', dashed=False, rounded=False):
    s = _shape(target, MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
               x, y, w, h, fill=fill, line=color, width=.85)
    if dashed:
        s.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    return s


def add_native_ornament(target, name, x, y, w, h):
    """Copy the source's real preset geometry/gradient, resolving theme colours."""
    data = json.loads((ASSETS / 'native-ornaments.json').read_text(encoding='utf-8'))[name]
    el = parse_xml(data['xml'].encode('utf-8'))
    for node in el.xpath('.//p:cNvPr'):
        node.set('id', str(target.shapes._next_shape_id))
        node.set('name', 'lwt:ornament:' + name)
    target.shapes._spTree.insert_element_before(el, 'p:extLst')
    shape = target.shapes[-1]
    if int(round(shape.rotation)) % 180 == 90:
        shape.left, shape.top = Inches(x + (w-h)/2), Inches(y + (h-w)/2)
        shape.width, shape.height = Inches(h), Inches(w)
    else:
        shape.left, shape.top, shape.width, shape.height = map(Inches, [x,y,w,h])
    return shape


def _picture(target, item, x, y, w, h):
    path = Path(item['image'])
    if not path.is_file():
        raise FileNotFoundError(path)
    with Image.open(path) as im:
        iw, ih = im.size
    fit = item.get('fit', 'contain')
    if fit == 'contain':
        k = min(w/iw, h/ih)
        s = target.shapes.add_picture(str(path), Inches(x+(w-iw*k)/2), Inches(y+(h-ih*k)/2),
                                     width=Inches(iw*k), height=Inches(ih*k))
    elif fit == 'cover':
        s = target.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(w), Inches(h))
        ratio = (iw/ih)/(w/h)
        if ratio > 1:
            s.crop_left = s.crop_right = (1-1/ratio)/2
        else:
            s.crop_top = s.crop_bottom = (1-ratio)/2
    else:
        raise ValueError('Image fit must be contain or cover')
    s.name = 'lwt:figure:' + item.get('caption', path.stem)
    return s


def _caption(target, x, y, w, text, height=.36, size=16):
    _shape(target, MSO_SHAPE.RECTANGLE, x,y,w,height,fill='navy',line=None)
    return add_text(target,x+.035,y+.015,w-.07,height-.03,text,size=size,
                    color='paper',bold=True,align='center',margin=.005)


def _bullets(target, x,y,w,h,lines,size=16):
    shape = add_text(target,x,y,w,h,'\n'.join(lines),size=size,color='ink',margin=.015)
    shape.text_frame.vertical_anchor = 1  # MSO_ANCHOR.TOP
    for p in shape.text_frame.paragraphs:
        pr = p._p.get_or_add_pPr()
        pr.set('marL', str(Inches(.18)))
        pr.set('indent', str(-Inches(.17)))
        glyph = OxmlElement('a:buChar'); glyph.set('char','□'); pr.append(glyph)
        p.space_after = Pt(6)
    return shape


def add_explainer_loop(slide, area, stages):
    """L01: open headings + square bullets + source arrows; no outer card wall.

    stages = [{title, bullets:[...]}, ...]. Use for a real iterative explanation.
    The feedback ornament implies an actual update from the final to first stage.
    """
    if len(stages) < 2:
        raise ValueError('An iterative explanation needs at least two stages')
    x,y,w,h = (area[k] for k in ['x','y','w','h'])
    g = _group(slide,'L01-explainer-loop')
    row = h/len(stages)
    add_native_ornament(g,'feedback-curve',x,y+.18,w*.12,h-.35)
    for i,stage in enumerate(stages):
        yy=y+i*row
        # Source-style small arrow marker, underline and bold blue heading.
        mark=_shape(g,MSO_SHAPE.CHEVRON,x+w*.145,yy+.06,.15,.16,fill='navy',line=None)
        heading=add_text(g,x+w*.20,yy,w*.78,.40,stage['title'],size=19,color='navy',bold=True)
        for p in heading.text_frame.paragraphs:
            for run in p.runs:
                run.font.underline=True
        _bullets(g,x+w*.20,yy+.48,w*.78,row-.57,stage['bullets'],size=16)
        if i < len(stages)-1:
            add_native_ornament(g,'down-arrow',x+w*.13,yy+row-.48,.25,.44)
    return g


def add_overview_zoom(slide, area, overview, zoom, left, right):
    """L02: real overview region -> dashed leaders -> enlarged central evidence.

    overview={image, roi:[left,top,width,height]} uses fractions in the overview.
    left/right={title, bullets:[...], badge}. zoom={image} or {figures:[{image},...]}.
    """
    x,y,w,h=(area[k] for k in ['x','y','w','h'])
    g=_group(slide,'L02-overview-zoom')
    top_h=h*.34
    # Overview ROI is defined on a contained image, not on an unrelated blank box.
    pic=_picture(g,{**overview,'fit':'contain'},x,y,w,top_h)
    rx,ry,rw,rh=overview['roi']
    px,py,pw,ph=[v/914400 for v in [pic.left,pic.top,pic.width,pic.height]]
    roi=[px+rx*pw,py+ry*ph,rw*pw,rh*ph]
    _box(g,*roi,color='red',dashed=True)
    bottom_y=y+top_h+.32
    bottom_h=h-top_h-.52
    for xa,xb in [(roi[0],x),(roi[0]+roi[2],x+w)]:
        line=add_arrow(g,xa,roi[1]+roi[3],xb,bottom_y,arrow=False,color='red')
        line.line.dash_style=MSO_LINE_DASH_STYLE.DASH
    flank=w*.26; centre=w*.43
    for side,xx in [(left,x),(right,x+w-flank)]:
        _box(g,xx,bottom_y,flank,bottom_h,color='red')
        add_text(g,xx+.10,bottom_y+.10,flank-.20,.40,side['title'],size=18,color='navy',bold=True)
        _bullets(g,xx+.10,bottom_y+.63,flank-.20,bottom_h-1.18,side['bullets'],size=16)
        _shape(g,MSO_SHAPE.ROUNDED_RECTANGLE,xx+.12,bottom_y+bottom_h-.47,
               flank-.24,.36,fill='9E1B32',line=None)
        add_text(g,xx+.15,bottom_y+bottom_h-.45,flank-.30,.31,side['badge'],
                 size=16,color='paper',bold=True,align='center',margin=.005)
    if 'figures' in zoom:
        zg=.08;count=len(zoom['figures']);zw=(centre-zg*(count-1))/count
        for k,figure in enumerate(zoom['figures']):
            if 'box' in figure:
                bx,by,bw,bh=figure['box']
                _picture(g,figure,x+flank+.12+bx*centre,bottom_y+by*bottom_h,bw*centre,bh*bottom_h)
            else:
                _picture(g,figure,x+flank+.12+k*(zw+zg),bottom_y,zw,bottom_h)
    else:
        _picture(g,zoom,x+flank+.12,bottom_y,centre,bottom_h)
    _shape(g,MSO_SHAPE.RECTANGLE,x,bottom_y+bottom_h+.08,w,.12,fill='D2D2D2',line=None)
    return g


def add_problem_response(slide,area,rows):
    """L03: aligned evidence rows, vertical labels, navy captions and red claim.

    rows=[{label,claim,figures:[{image,caption,fit?}, ...]}, ...].
    Claim lives in its own white band; it does not obscure scientific evidence.
    """
    if not rows or len({len(r['figures']) for r in rows})!=1:
        raise ValueError('Each comparison row must have the same number of corresponding figures')
    x,y,w,h=(area[k] for k in ['x','y','w','h']);g=_group(slide,'L03-problem-response')
    gap=.18; rh=(h-gap*(len(rows)-1))/len(rows)
    for r,row in enumerate(rows):
        yy=y+r*(rh+gap); _box(g,x+.16,yy,w-.16,rh,dashed=True,color='305496')
        _shape(g,MSO_SHAPE.RECTANGLE,x,yy+.14,.42,rh-.28,fill='DFE8F6',line=None)
        add_text(g,x+.015,yy+.15,.39,rh-.30,'\n'.join(row['label']),size=16,
                 color='navy',bold=True,align='center',margin=.005)
        xx=x+.64; inner=w-.84; n=len(row['figures']); fg=.23; fw=(inner-fg*(n-1))/n
        image_h=rh-1.0
        for c,fig in enumerate(row['figures']):
            fx=xx+c*(fw+fg)
            _picture(g,fig,fx,yy+.12,fw,image_h)
            _caption(g,fx,yy+rh-.43,fw,fig['caption'],height=.32,size=14)
        add_text(g,xx,yy+rh-.86,inner,.38,row['claim'],size=21,color='red',bold=True,
                 align='center',margin=.005)
    return g


def add_overview_details(slide,area,overview,details):
    """L04: one dominant overview, then unboxed explanations in matching order."""
    x,y,w,h=(area[k] for k in ['x','y','w','h']);g=_group(slide,'L04-overview-details')
    top=h*.67
    _picture(g,overview,x,y,w,top)
    gap=.30;cw=(w-gap*(len(details)-1))/len(details)
    for i,item in enumerate(details):
        xx=x+i*(cw+gap)
        add_text(g,xx,y+top+.12,cw,.40,item['title'],size=20,color='navy',bold=True)
        add_text(g,xx,y+top+.61,cw,h-top-.66,item['body'],size=16)
    return g


def add_method_rows(slide,area,rows):
    """L05: short explanation at left; linked local evidence at right, row by row."""
    x,y,w,h=(area[k] for k in ['x','y','w','h']);g=_group(slide,'L05-method-rows')
    gap=.23;rh=(h-gap*(len(rows)-1))/len(rows)
    for i,row in enumerate(rows):
        yy=y+i*(rh+gap);lw=w*.30
        _box(g,x,yy,lw,rh,rounded=True,fill='F5FAFE')
        add_text(g,x+.12,yy+.08,lw-.24,.38,row['title'],size=19,color='navy',bold=True)
        step_y=yy+.64; step_h=(rh-.78)/len(row['steps']); diameter=.34
        for k,step in enumerate(row['steps']):
            sy=step_y+k*step_h
            if k<len(row['steps'])-1:
                add_arrow(g,x+.16+diameter/2,sy+diameter,
                          x+.16+diameter/2,sy+step_h,arrow=False,width=.8)
            _shape(g,MSO_SHAPE.OVAL,x+.16,sy,diameter,diameter,fill='navy',line=None)
            add_text(g,x+.16,sy,diameter,diameter,f'{k+1:02d}',size=12,
                     color='paper',bold=True,align='center',margin=.005)
            add_text(g,x+.60,sy-.015,lw-.74,.38,step,size=17,color='navy',bold=True)
        xx=x+lw+.40;rw=w-lw-.40
        _box(g,xx,yy,rw,rh,color='red',dashed=True,rounded=True)
        add_arrow(g,x+lw,yy+rh*.5,xx,yy+rh*.5,color='red',width=.9,arrow=False)
        add_text(g,xx+.14,yy+.06,rw-.28,.38,row['claim'],size=18,color='red',bold=True)
        _picture(g,row,xx+.12,yy+.53,rw-.24,rh-.64)
    return g


def add_case_evidence(slide,area,cases,evidence):
    """L06: four case frames at left, one measured evidence panel at right."""
    if len(cases)!=4:
        raise ValueError('L06 is a four-case composition; choose a different grid for other counts')
    x,y,w,h=(area[k] for k in ['x','y','w','h']);g=_group(slide,'L06-case-evidence')
    left=w*.56;gap=.20;cw=(left-gap)/2;ch=(h-gap)/2
    for i,case in enumerate(cases):
        xx=x+i%2*(cw+gap);yy=y+i//2*(ch+gap)
        _box(g,xx,yy,cw,ch,dashed=True,color='305496')
        _picture(g,case,xx+.05,yy+.05,cw-.10,ch-.50)
        add_text(g,xx+.05,yy+ch-.42,cw-.10,.34,case['caption'],size=15,
                 color='red',bold=True,align='center',margin=.005)
    ex=x+left+.30;ew=w-left-.30
    add_text(g,ex,y,ew,.44,evidence['title'],size=20,color='navy',bold=True)
    _picture(g,evidence,ex,y+.56,ew,h-.56)
    return g


def gallery(output):
    """Generate executable examples from retained source images; no fake data."""
    manifest=json.loads((ASSETS/'sample-images.json').read_text(encoding='utf-8'))
    images=[str(ASSETS/p) for p in manifest['images']]
    overview=str(ASSETS/manifest['overview'])
    prs=new_presentation()
    def page(pid,title,source):
        slide=prs.slides.add_slide(prs.slide_layouts[6])
        area=add_frame(slide,'native-report-ppt｜已学习的讲解与排版结构',pid+'  '+title,
                       footer='按当前内容迁移结构，保留清楚的讲解路径',page=len(prs.slides))
        slide.notes_slide.notes_text_frame.text=f'版式示例。来源：Onsite原稿{source}。图片为用户提供的源稿素材，仅演示编排；用于新报告时替换为当前资料，重新填写标题和结论。'
        return slide,area
    s,a=page('L01','纵向讲解与循环反馈','P3左侧')
    add_explainer_loop(s,dict(x=.45,y=1.70,w=5.10,h=4.75),[
        dict(title='明确任务与输入条件',bullets=['说明要解决的问题。','给出输入与必要约束。']),
        dict(title='执行方法与处理步骤',bullets=['按对象组织核心操作。']),
        dict(title='评估结果并反馈调整',bullets=['展示可核验的输出。','根据反馈更新前序步骤。'])])
    _picture(s,dict(image=overview),6.05,2.0,6.75,3.60)
    add_text(s,6.15,5.83,6.50,.60,'开放式标题与缩进表达层级；箭头承担顺序和反馈。',size=18,color='navy')
    s,a=page('L02','总体流程与局部放大','P3右侧')
    add_overview_zoom(s,dict(x=.50,y=1.68,w=12.28,h=4.83),
        dict(image=overview,roi=[.24,.19,.64,.53]),
        dict(figures=[{**f,'image':str(ASSETS/f['image'])} for f in manifest['details']]),
        dict(title='输入与约束',bullets=['定义输入对象','保留必要边界','明确评价口径'],badge='输入条件'),
        dict(title='输出与评价',bullets=['检查任务完成','展示核心证据','据反馈调整'],badge='评价结果'))
    s,a=page('L03','问题—对策多图对应','P4')
    add_problem_response(s,dict(x=.42,y=1.63,w=12.48,h=4.97),[
        dict(label='研究问题',claim='先用证据解释同一问题的不同方面',figures=[dict(image=images[i],caption=t) for i,t in enumerate(['分布与覆盖','交互与风险','多样性与泛化'])]),
        dict(label='对应对策',claim='再逐列给出解决路径与作用位置',figures=[dict(image=images[i+3],caption=t) for i,t in enumerate(['识别关键风险','构造协同行为','根据反馈优化'])])])
    s,a=page('L04','一张总图与分模块讲解','P9')
    add_overview_details(s,dict(x=.55,y=1.63,w=12.20,h=4.91),dict(image=overview),[
        dict(title='输入信息',body='先说明总图中的输入边界和来源。'),
        dict(title='核心处理',body='沿连接关系解释核心操作与传递对象。'),
        dict(title='输出反馈',body='指出输出如何支持评价或下一轮更新。')])
    s,a=page('L05','同构方法行与局部证据','P10–11')
    add_method_rows(s,dict(x=.50,y=1.65,w=12.30,h=4.92),[
        dict(title='第一项关键机制',steps=['说明作用对象','解释核心动作','指出预期作用'],claim='把具体证据放在对应步骤旁',image=images[4]),
        dict(title='第二项关键机制',steps=['沿用相同粒度','明确新增关系','展示对应证据'],claim='相同位置承载相同信息层级',image=images[5])])
    s,a=page('L06','案例四宫格与集中证据','P17')
    add_case_evidence(s,dict(x=.50,y=1.67,w=12.30,h=4.85),
        [dict(image=images[index],caption=f'案例 {i+1}') for i,index in enumerate([1,2,3,5])],
        dict(image=images[4],title='共同机制或统计证据'))
    output=Path(output);output.parent.mkdir(parents=True,exist_ok=True);prs.save(output)
    return output


if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('--gallery',type=Path,required=True)
    args=parser.parse_args()
    print(gallery(args.gallery))
