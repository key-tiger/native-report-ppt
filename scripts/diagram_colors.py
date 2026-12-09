"""Reusable semantic diagram palettes and native editable legends."""
from pathlib import Path
import argparse,json
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from lwt_native import new_presentation,add_frame,add_text,add_arrow,add_icon,_shape
ROOT=Path(__file__).resolve().parents[1]

def load_palettes():
    return json.loads((ROOT/'assets/paper-flow/diagram-palettes.json').read_text(encoding='utf8'))['palettes']

def get_palette(palette_id):
    for p in load_palettes():
        if p['id']==palette_id:return p
    raise ValueError('Unknown palette: '+palette_id)

def flow_colors(palette_id='C01'):
    p=get_palette(palette_id)
    if 'flow_roles' not in p:
        raise ValueError(palette_id+' is a legend/data palette; use add_legend instead of applying it to flow nodes.')
    return {key:tuple(value) for key,value in p['flow_roles'].items()}

def add_legend(slide,palette_id,x,y,w,*,labels=None,cell_h=0.65,vertical=False):
    """Add a named group of native symbols and labels. x/y/w/cell_h are inches.
    labels, when supplied, must match palette item count and current data ordering.
    C04 renders a qualitative low-to-high ramp; a numeric scale requires current data.
    """
    p=get_palette(palette_id);items=p['items']
    if labels is not None and len(labels)!=len(items):raise ValueError('Label count must match palette')
    group=slide.shapes.add_group_shape();group.name='lwt:legend:'+palette_id
    cw=w if vertical else w/len(items)
    for i,item in enumerate(items):
        xx=x if vertical else x+i*cw;yy=y+i*cell_h if vertical else y
        ink=item['hex'];label=labels[i] if labels is not None else item['label']
        if item['marker']=='car':
            add_icon(group,'car',xx+0.02,yy+(cell_h-0.40)/2,0.40,color=ink)
        elif p['kind']=='categorical_methods':
            line=add_arrow(group,xx+0.02,yy+cell_h/2,xx+0.56,yy+cell_h/2,arrow=False,color=ink,width=2)
            if item['line_style']=='dashed':line.line.dash_style=MSO_LINE_DASH_STYLE.DASH
            kind={'circle':MSO_SHAPE.OVAL,'triangle':MSO_SHAPE.ISOSCELES_TRIANGLE,
                  'diamond':MSO_SHAPE.DIAMOND,'square':MSO_SHAPE.RECTANGLE}[item['marker']]
            _shape(group,kind,xx+0.21,yy+cell_h/2-0.08,0.16,0.16,fill=ink,line=ink,width=1)
        else:
            _shape(group,MSO_SHAPE.RECTANGLE,xx+0.03,yy+(cell_h-0.34)/2,0.38,0.34,fill=ink,line='595959',width=0.6)
        add_text(group,xx+0.62,yy+0.04,cw-0.66,cell_h-0.08,label,size=14,color='ink',margin=0.015,
                 name='lwt:legend:label:'+item['role'])
    return group

def sample_deck(path):
    prs=new_presentation()
    messages={'C01':'结构、核心与文字强调各用固定角色色。','C02':'同一角色跨页固定颜色，并配对象标签。','C03':'颜色、标记和线型共同识别同一方法。','C04':'颜色深浅表达量值，比较时统一尺度。','C05':'柔和底色分区，深色文字承担可读性。','C06':'主题与分支用同色系区分层级。','C07':'主枝蓝绿、主题绿色，少量橙色标注重点。'}
    for n,p in enumerate(load_palettes(),1):
        slide=prs.slides.add_slide(prs.slide_layouts[6])
        area=add_frame(slide,'作图与图例配色',p['id']+'  '+p['name'],footer=messages[p['id']],page=n)
        add_text(slide,0.5,1.68,12.1,0.45,'来源：'+'；'.join(p['sources']),size=14,color='muted',margin=0)
        items=p['items'];cw=12.1/len(items)
        for i,item in enumerate(items):
            x=0.5+i*cw
            _shape(slide,MSO_SHAPE.RECTANGLE,x+0.08,2.50,cw-0.16,0.9,fill=item['hex'],line='D2D2D2',width=0.8)
            add_text(slide,x,3.48,cw,0.48,item['label'],size=15,color='ink',align='center')
            add_text(slide,x,4.02,cw,0.30,'#'+item['hex'],size=14,color='muted',align='center')
        if p['id']=='C04':
            add_text(slide,0.55,4.65,12,0.4,'图例结构示意：低 → 高；实际色条应附指标名称、单位、范围与缺失值说明。',size=16,color='navy')
            for i,item in enumerate(items):
                _shape(slide,MSO_SHAPE.RECTANGLE,2.0+i*1.8,5.45,1.8,0.55,fill=item['hex'],line=None)
            add_text(slide,0.8,5.45,1.1,0.55,'低值',size=16,color='ink',align='center')
            add_text(slide,11.1,5.45,1.1,0.55,'高值',size=16,color='ink',align='center')
        elif p['id']=='C01':
            add_text(slide,0.55,4.65,12,0.4,'局部机制、常规模块与结论重点使用不同颜色角色。',size=16,color='navy')
            colors=p['flow_roles']
            for i,(role,txt) in enumerate([('input','输入'),('core','核心机制'),('output','输出')]):
                x=1.2+i*4.1;fill,line,text=colors[role]
                _shape(slide,MSO_SHAPE.ROUNDED_RECTANGLE,x,5.35,2.7,0.7,fill=fill,line=line)
                add_text(slide,x+0.05,5.4,2.6,0.6,txt,size=18,color=text,align='center',bold=True)
                if i<2:add_arrow(slide,x+2.85,5.7,x+3.9,5.7)
        elif p['id'] in ('C02','C03'):
            add_text(slide,0.55,4.65,12,0.4,'原生图例示例：文字、颜色、符号与线型均可独立修改。',size=16,color='navy')
            add_legend(slide,p['id'],0.8,5.35,11.8,cell_h=0.85)
        else:
            add_text(slide,0.55,4.65,12,0.4,'流程与思维导图可通过 --palette '+p['id']+' 使用本方案，页眉与结论保留 Onsite 骨架。',size=16,color='navy')
            roles=p['flow_roles']
            for i,(role,txt) in enumerate([('input','主题 / 输入'),('process','同级分支'),('accent','局部重点'),('output','叶节点 / 输出')]):
                x=0.6+i*3.2;fill,line,text=roles[role]
                _shape(slide,MSO_SHAPE.ROUNDED_RECTANGLE,x,5.35,2.55,0.7,fill=fill,line=line)
                add_text(slide,x+0.04,5.4,2.47,0.6,txt,size=17,color=text,align='center')
        slide.notes_slide.notes_text_frame.text=p['kind']+'\n色值来源类型见 diagram-palettes.json。类别图例按当前材料定义标签；色阶需要真实数值范围。'
    path.parent.mkdir(parents=True,exist_ok=True);prs.save(path)

if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--pptx',type=Path,required=True)
    args=ap.parse_args();sample_deck(args.pptx);print('Palette samples saved')

