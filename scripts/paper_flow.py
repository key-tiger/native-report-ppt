"""Render the bundled graph templates as native editable PowerPoint objects or SVG."""
from pathlib import Path
import argparse, json, math
from xml.sax.saxutils import escape
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from lwt_native import new_presentation, add_frame, add_text, add_arrow, _shape, _rgb, _clear_effects
from pptx.util import Inches, Pt
from pptx.oxml.xmlchemy import OxmlElement

ROOT = Path(__file__).resolve().parents[1]
from diagram_colors import flow_colors
KINDS = {'rect': MSO_SHAPE.RECTANGLE, 'round': MSO_SHAPE.ROUNDED_RECTANGLE,
         'decision': MSO_SHAPE.DIAMOND, 'input': MSO_SHAPE.PARALLELOGRAM,
         'ellipse': MSO_SHAPE.OVAL}

def load_templates():
    return json.loads((ROOT/'assets/paper-flow/templates.json').read_text(encoding='utf8'))['templates']

def anchor(node, port):
    x,y,w,h = node['box']
    if node.get('shape')=='input':
        return {'left':(x+10,y+h/2),'right':(x+w-10,y+h/2),'top':(x+w/2+10,y),'bottom':(x+w/2-10,y+h)}[port]
    return {'left':(x,y+h/2), 'right':(x+w,y+h/2),
            'top':(x+w/2,y), 'bottom':(x+w/2,y+h)}[port]

def route(edge, nodes):
    return [anchor(nodes[edge['from']], edge.get('from_port','right')),
            *edge.get('via', []),
            anchor(nodes[edge['to']], edge.get('to_port','left'))]

def curve_points(edge, nodes):
    a,b=route(edge,nodes)[0],route(edge,nodes)[-1]
    vertical=edge.get('from_port') in ('top','bottom') and edge.get('to_port') in ('top','bottom')
    if vertical:
        mid=(a[1]+b[1])/2; c=(a[0],mid); d=(b[0],mid)
    else:
        mid=(a[0]+b[0])/2; c=(mid,a[1]); d=(mid,b[1])
    return a,c,d,b

def validate_template(spec):
    nodes={n['id']:n for n in spec['nodes']}
    if len(nodes)!=len(spec['nodes']): raise ValueError('Duplicate node id')
    for n in nodes.values():
        x,y,w,h=n['box']
        if w<=0 or h<=0 or x<0 or y<0 or x+w>1200 or y+h>500:
            raise ValueError(f"Node outside canvas: {n['id']}")
    for e in spec.get('edges',[]):
        if e['from'] not in nodes or e['to'] not in nodes: raise ValueError('Dangling edge')
        for x,y in route(e,nodes):
            if not 0<=x<=1200 or not 0<=y<=500: raise ValueError('Route outside canvas')
    return nodes

def add_flow(slide, spec, area, label_overrides=None, palette="C01"):
    """Coordinates use a 1200x500 design canvas. Return the diagram group.
    Override node labels by id. Edit geometry/edges in a deep-copied spec, then redraw.
    Polylines are named native segments; moving a module requires rerouting.
    """
    nodes=validate_template(spec)
    colors=flow_colors(palette)
    branchcolor='002060' if palette=='C01' else colors['process'][1]
    s=min(area['w']/1200,area['h']/500)
    ox=area['x']+(area['w']-1200*s)/2
    oy=area['y']+(area['h']-500*s)/2
    pos=lambda x,y:(ox+x*s,oy+y*s)
    group=slide.shapes.add_group_shape();group.name='lwt:flow:'+spec['id']
    for g in spec.get('groups',[]):
        x,y,w,h=g['box'];a,b=pos(x,y)
        sh=_shape(group,MSO_SHAPE.RECTANGLE,a,b,w*s,h*s,fill=g.get('fill','F5FAFE'),
                  line='C55A11' if g.get('accent') else 'D2D2D2',width=1,name='lwt:flow:region:'+g['id'])
        if g.get('dashed'):sh.line.dash_style=MSO_LINE_DASH_STYLE.DASH
        add_text(group,a+0.07,b+0.02,w*s-0.14,0.28,g['title'],size=14,
                 color='orange' if g.get('accent') else 'navy',bold=True,name='lwt:flow:region-label')
    for k,e in enumerate(spec.get('edges',[])):
        pts=route(e,nodes)
        if e.get('curve'):
            controls=curve_points(e,nodes)
            left=min(p[0] for p in controls); top=min(p[1] for p in controls)
            cw=max(1,max(p[0] for p in controls)-left); ch=max(1,max(p[1] for p in controls)-top)
            a,b=pos(left,top)
            sh=_shape(group,MSO_SHAPE.RECTANGLE,a,b,cw*s,ch*s,fill=None,line=branchcolor,width=1.25,
                      name=f"lwt:flow:branch:{k}:{e['from']}:{e['to']}")
            geom=OxmlElement('a:custGeom')
            for tag in ('a:avLst','a:gdLst','a:ahLst','a:cxnLst'):geom.append(OxmlElement(tag))
            rect=OxmlElement('a:rect')
            for key,value in {'l':'0','t':'0','r':'r','b':'b'}.items():rect.set(key,value)
            geom.append(rect);paths=OxmlElement('a:pathLst');path=OxmlElement('a:path')
            path.set('w','21600');path.set('h','21600');path.set('fill','none')
            def point(p):
                el=OxmlElement('a:pt')
                el.set('x',str(round((p[0]-left)/cw*21600)))
                el.set('y',str(round((p[1]-top)/ch*21600)))
                return el
            move=OxmlElement('a:moveTo');move.append(point(controls[0]));path.append(move)
            cubic=OxmlElement('a:cubicBezTo')
            for p in controls[1:]:cubic.append(point(p))
            path.append(cubic);paths.append(path);geom.append(paths)
            oldgeom=sh._element.spPr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}prstGeom')
            sh._element.spPr.replace(oldgeom,geom)
            continue
        for j,(p,q) in enumerate(zip(pts,pts[1:])):
            if p==q:continue
            a,b=pos(*p);c,d=pos(*q)
            sh=add_arrow(group,a,b,c,d,arrow=e.get('directed',True) and j==len(pts)-2,
                         color='muted' if e.get('dashed') else branchcolor,width=1.25,
                         name=f"lwt:flow:edge:{k}:{j}:{e['from']}:{e['to']}")
            if e.get('dashed'):sh.line.dash_style=MSO_LINE_DASH_STYLE.DASH
    for n in spec['nodes']:
        x,y,w,h=n['box'];a,b=pos(x,y)
        fill,line,ink=colors[n.get('role','process')]
        mod=group.shapes.add_group_shape();mod.name='lwt:flow:node:'+n['id']
        box=_shape(mod,KINDS[n.get('shape','round')],a,b,w*s,h*s,fill=fill,line=line,
               name='lwt:flow:box:'+n['id'])
        if n.get('shape')=='input':box.adjustments[0]=20/min(w,h)
        txt=(label_overrides or {}).get(n['id'],n['text'])
        inset=0.14 if n.get('shape')=='decision' else 0.035
        add_text(mod,a+inset,b+0.015,w*s-2*inset,h*s-0.03,txt,
                 size=n.get('font_pt',16),color=ink,bold=n.get('role')=='core',
                 align='center',margin=0.015,name='lwt:flow:label:'+n['id'])
    for k,t in enumerate(spec.get('labels',[])):
        x,y,w,h=t['box'];a,b=pos(x,y)
        add_text(group,a,b,w*s,h*s,t['text'],size=t.get('font_pt',14),
                 color=t.get('color','muted'),align=t.get('align','center'),margin=0,
                 name=f'lwt:flow:annotation:{k}')
    return group

def svg_text(text,x,y,size=26,fill='#222222',bold=False):
    lines=text.split('\n');out=[]
    for i,line in enumerate(lines):
        yy=y+(i-(len(lines)-1)/2)*size*1.2
        out.append(f'<text x="{x}" y="{yy}" text-anchor="middle" dominant-baseline="central" font-size="{size}" fill="{fill}" font-weight="{700 if bold else 400}">{escape(line)}</text>')
    return ''.join(out)

def to_svg(spec,palette="C01"):
    nodes=validate_template(spec)
    colors=flow_colors(palette)
    branchcolor="002060" if palette=="C01" else colors["process"][1]
    out=['<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1200 500" width="1200" height="500">',
         '<defs><marker id="arr" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0,0 L10,5 L0,10 Z" fill="#002060"/></marker></defs>',
         '<rect width="1200" height="500" fill="white"/>',
         '<g font-family="Microsoft YaHei,微软雅黑,Arial,sans-serif">']
    for g in spec.get('groups',[]):
        x,y,w,h=g['box'];line='#C55A11' if g.get('accent') else '#D2D2D2'
        dash=' stroke-dasharray="7 5"' if g.get('dashed') else ''
        out.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="#{g.get("fill","F5FAFE")}" stroke="{line}" stroke-width="1.5"{dash}/>')
        out.append(svg_text(g['title'],x+w/2,y+22,22,line,True))
    for e in spec.get('edges',[]):
        pts=' '.join(f'{x},{y}' for x,y in route(e,nodes))
        dash=' stroke-dasharray="7 5"' if e.get('dashed') else ''
        mark=' marker-end="url(#arr)"' if e.get('directed',True) else ''
        if e.get('curve'):
            a,c,d,b=curve_points(e,nodes)
            path=f'M {a[0]},{a[1]} C {c[0]},{c[1]} {d[0]},{d[1]} {b[0]},{b[1]}'
            out.append(f'<path d="{path}" fill="none" stroke="#002060" stroke-width="2"/>')
        else:
            out.append(f'<polyline points="{pts}" fill="none" stroke="#002060" stroke-width="2"{dash}{mark}/>')
    for n in spec['nodes']:
        x,y,w,h=n['box'];fill,line,ink=colors[n.get('role','process')];kind=n.get('shape','round')
        st=f'fill="#{fill}" stroke="#{line}" stroke-width="1.7"'
        if kind=='decision':
            out.append(f'<polygon points="{x+w/2},{y} {x+w},{y+h/2} {x+w/2},{y+h} {x},{y+h/2}" {st}/>')
        elif kind=='input':
            out.append(f'<polygon points="{x+20},{y} {x+w},{y} {x+w-20},{y+h} {x},{y+h}" {st}/>')
        elif kind=='ellipse':
            out.append(f'<ellipse cx="{x+w/2}" cy="{y+h/2}" rx="{w/2}" ry="{h/2}" {st}/>')
        else:
            out.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{8 if kind=="round" else 0}" {st}/>')
        out.append(svg_text(n['text'],x+w/2,y+h/2,n.get('font_pt',16)*1.55,'#'+ink,n.get('role')=='core'))
    for t in spec.get('labels',[]):
        x,y,w,h=t['box'];color=t.get('color','595959')
        color={'muted':'595959','navy':'002060','orange':'C55A11'}.get(color,color)
        out.append(svg_text(t['text'],x+w/2,y+h/2,t.get('font_pt',14)*1.55,'#'+color))
    out.append('</g></svg>')
    return ''.join(out).replace('stroke="#002060"',f'stroke="#{branchcolor}"').replace('fill="#002060"/></marker>',f'fill="#{branchcolor}"/></marker>')

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--template',help='F01 through F13; omit for all')
    ap.add_argument('--palette',choices=['C01','C05','C06','C07'],default='C01')
    ap.add_argument('--pptx',type=Path)
    ap.add_argument('--svg-dir',type=Path)
    args=ap.parse_args()
    specs=load_templates()
    if args.template:
        specs=[s for s in specs if s['id']==args.template]
        if not specs:ap.error('Unknown template id')
    if not(args.pptx or args.svg_dir):ap.error('Choose --pptx and/or --svg-dir')
    if args.svg_dir:
        args.svg_dir.mkdir(parents=True,exist_ok=True)
        for spec in specs:(args.svg_dir/(spec['id']+'.svg')).write_text(to_svg(spec,args.palette),encoding='utf8')
    if args.pptx:
        prs=new_presentation()
        for index,spec in enumerate(specs,1):
            slide=prs.slides.add_slide(prs.slide_layouts[6])
            area=add_frame(slide,'论文流程图模板库',spec['id']+'  '+spec['name'],
                           footer=spec['message'],page=index)
            # Reserve a short provenance line inside the content region.
            add_flow(slide,spec,dict(x=area['x'],y=area['y'],w=area['w'],h=area['h']-0.35),palette=args.palette)
            add_text(slide,area['x'],area['y']+area['h']-0.28,area['w']-0.4,0.25,
                     '结构参考：'+'；'.join(spec['sources'])+'。示例文字可替换。',size=12,color='muted',margin=0)
            slide.notes_slide.notes_text_frame.text=spec['use']+'\n'+spec['message']+'\n模板为结构归纳；应用时以当前材料校验节点、条件和连接关系。'
        args.pptx.parent.mkdir(parents=True,exist_ok=True);prs.save(args.pptx)
    print(json.dumps({'templates':len(specs),'pptx':str(args.pptx),'svg_dir':str(args.svg_dir)},ensure_ascii=True))

if __name__=='__main__':main()

