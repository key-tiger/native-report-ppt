"""Native editable Onsite-style components. Requires python-pptx; all coordinates in inches."""
from pathlib import Path
import json
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
TOKENS = json.loads((ROOT / 'assets/design-tokens.json').read_text(encoding='utf-8'))
ICONS = json.loads((ROOT / 'assets/icon-primitives.json').read_text(encoding='utf-8'))
COLORS = TOKENS['colors']


def _rgb(value):
    return RGBColor.from_string(COLORS.get(value, value).lstrip('#').upper())


def _font(run, size, color, bold=False, latin=None, east_asian=None):
    font = run.font
    font.name = latin or TOKENS['fonts']['latin']
    font.size, font.bold, font.color.rgb = Pt(size), bold, _rgb(color)
    props = run._r.get_or_add_rPr()
    props.set('lang', 'zh-CN')
    for tag, face in [('a:ea', east_asian or TOKENS['fonts']['east_asian']),
                      ('a:cs', TOKENS['fonts']['complex_script'])]:
        nodes = props.findall(tag.replace('a:', '{http://schemas.openxmlformats.org/drawingml/2006/main}'))
        node = nodes[0] if nodes else OxmlElement(tag)
        node.set('typeface', face)
        if not nodes:
            props.append(node)



def _clear_effects(shape):
    # Default Office theme styles can add shadows even without explicit effects.
    props = shape._element.spPr
    for child in list(props):
        if child.tag.rsplit('}', 1)[-1] in ('effectLst', 'effectDag', 'scene3d', 'sp3d'):
            props.remove(child)
    props.append(OxmlElement('a:effectLst'))
    for effect_ref in shape._element.xpath('./p:style/a:effectRef'):
        effect_ref.set('idx', '0')


def new_presentation():
    prs = Presentation()
    prs.slide_width = Inches(TOKENS['canvas']['width_in'])
    prs.slide_height = Inches(TOKENS['canvas']['height_in'])
    return prs


def add_text(target, x, y, w, h, content, *, size=16, color='ink',
             bold=False, align='left', name='lwt:text', margin=0.03):
    """content is a string or list of {text, color?, bold?, size?, latin?, east_asian?}."""
    shape = target.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = name
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap, tf.auto_size = True, MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(margin)
    tf.margin_top = tf.margin_bottom = Inches(margin)
    items = [{'text': content}] if isinstance(content, str) else content
    p = tf.paragraphs[0]

    def style_paragraph(paragraph):
        paragraph.alignment = {'left': PP_ALIGN.LEFT, 'center': PP_ALIGN.CENTER,
                               'right': PP_ALIGN.RIGHT}[align]
        paragraph.space_before = paragraph.space_after = Pt(0)
        paragraph.line_spacing = 1.1

    style_paragraph(p)
    for item in items:
        for index, piece in enumerate(str(item['text']).split('\n')):
            if index:
                p = tf.add_paragraph()
                style_paragraph(p)
            if not piece:
                continue
            run = p.add_run()
            run.text = piece
            _font(run, item.get('size', size), item.get('color', color),
                  item.get('bold', bold), item.get('latin'), item.get('east_asian'))
    return shape


def _shape(target, kind, x, y, w, h, *, fill=None, line='blue', width=1,
           name='lwt:shape'):
    shape = target.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = name
    _clear_effects(shape)
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = _rgb(fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb, shape.line.width = _rgb(line), Pt(width)
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        shape.adjustments[0] = 0.10
    return shape


def add_arrow(target, x1, y1, x2, y2, *, color='navy', width=1.25,
              arrow=True, name='lwt:connector'):
    shape = target.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                       Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    shape.name = name
    _clear_effects(shape)
    shape.line.color.rgb, shape.line.width = _rgb(color), Pt(width)
    if arrow:
        end = OxmlElement('a:tailEnd')
        end.set('type', 'triangle')
        shape._element.spPr.get_or_add_ln().append(end)
    return shape


def add_panel(slide, x, y, w, h, title, *, accent='navy', title_h=0.43,
              fill='paper'):
    group = slide.shapes.add_group_shape()
    group.name = 'lwt:panel:' + title
    _shape(group, MSO_SHAPE.RECTANGLE, x, y, w, h, fill=fill, line=accent)
    _shape(group, MSO_SHAPE.RECTANGLE, x, y, w, title_h, fill=accent, line=None)
    add_text(group, x + 0.08, y + 0.01, w - 0.16, title_h - 0.02, title,
             size=20, color='paper', bold=True, align='center', name='lwt:module-title')
    return group


def add_frame(slide, header, title=None, *, footer=None, page=None,
              stages=None, active=0):
    """Return available content box. No logos or sample identity are copied."""
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _rgb('paper')
    width = TOKENS['canvas']['width_in']
    add_text(slide, 0.30, 0.16, width - 0.60, 0.56, header, size=28,
             color='navy', bold=True, name='lwt:header')
    add_arrow(slide, 0, 0.88, width, 0.88, arrow=False, width=1,
              name='lwt:header-rule')
    title_y = 1.0
    if stages:
        gap = 0.06
        cell_w = (width - 0.60 - gap * (len(stages) - 1)) / len(stages)
        for i, label in enumerate(stages):
            x = 0.30 + i * (cell_w + gap)
            _shape(slide, MSO_SHAPE.RECTANGLE, x, 0.96, cell_w, 0.50,
                   fill='active_blue' if i == active else 'inactive', line=None,
                   name='lwt:stage')
            add_text(slide, x + 0.03, 0.97, cell_w - 0.06, 0.48, label,
                     size=18, bold=True, color='paper', align='center',
                     name='lwt:stage-label')
        title_y = 1.61
    if title:
        add_text(slide, 0.35, title_y, width - 0.70, 0.46, title,
                 size=24, bold=True, color='navy', name='lwt:title')
    if footer:
        _shape(slide, MSO_SHAPE.RECTANGLE, 0, 6.90, width, 0.60,
               fill='navy', line=None, name='lwt:footer-background')
        add_text(slide, 0.25, 6.93, width - 0.50, 0.54, footer, size=26,
                 color='paper', bold=True, align='center', name='lwt:footer')
    if page is not None:
        add_text(slide, width - 0.70, 6.64 if footer else 7.12, 0.38, 0.25,
                 str(page), size=12, color='navy', align='right', name='lwt:page')
    top = title_y + 0.58 if title else (1.62 if stages else 1.02)
    bottom = (6.60 if page is not None else 6.75) if footer else 7.00
    return {'x': 0.35, 'y': top, 'w': width - 0.70, 'h': bottom - top}


def add_icon(slide, name, x, y, size=0.5, *, color='navy'):
    """Add grouped native PowerPoint paths/shapes, not an embedded SVG/PNG."""
    primitives = ICONS['icons'][name]
    group = slide.shapes.add_group_shape()
    group.name = 'lwt:icon:' + name
    for index, primitive in enumerate(primitives):
        kind = primitive['type']
        stroke_pt = size * 72 * primitive.get('stroke', ICONS['stroke']) / 100
        if kind in ('rect', 'roundrect', 'ellipse'):
            a, b, w, h = primitive['box']
            shape = _shape(
                group, {'rect': MSO_SHAPE.RECTANGLE,
                        'roundrect': MSO_SHAPE.ROUNDED_RECTANGLE,
                        'ellipse': MSO_SHAPE.OVAL}[kind],
                x + a * size / 100, y + b * size / 100,
                w * size / 100, h * size / 100,
                fill=color if primitive.get('fill') else None,
                line=color, width=stroke_pt)
        else:
            pts = primitive['points']
            builder = group.shapes.build_freeform(*pts[0], scale=Inches(size) / 100)
            builder.add_line_segments(pts[1:], close=(kind == 'polygon'))
            shape = builder.convert_to_shape(Inches(x), Inches(y))
            shape.fill.background()
            shape.line.color.rgb, shape.line.width = _rgb(color), Pt(stroke_pt)
        _clear_effects(shape)
        shape.name = f'lwt:icon:{name}:{index}'
        ln = shape._element.spPr.get_or_add_ln()
        ln.set('cap', 'rnd')
        join = OxmlElement('a:round')
        ln.append(join)
    return group


def export_icon_svgs(output_dir=None):
    """Write portable SVG counterparts using the same geometric primitives."""
    from xml.etree.ElementTree import Element, SubElement, ElementTree
    output_dir = Path(output_dir) if output_dir else ROOT / 'assets/icons'
    output_dir.mkdir(parents=True, exist_ok=True)
    for name, primitives in ICONS['icons'].items():
        svg = Element('svg', {'xmlns': 'http://www.w3.org/2000/svg',
                            'viewBox': '0 0 100 100', 'width': '100', 'height': '100'})
        g = SubElement(svg, 'g', {'fill': 'none', 'stroke': '#' + COLORS['navy'],
                                 'stroke-width': str(ICONS['stroke']),
                                 'stroke-linecap': 'round', 'stroke-linejoin': 'round'})
        for primitive in primitives:
            typ = primitive['type']
            attrs = {}
            if typ in ('rect', 'roundrect'):
                a, b, w, h = primitive['box']
                attrs.update(x=str(a), y=str(b), width=str(w), height=str(h))
                if typ == 'roundrect':
                    attrs['rx'] = '4'
                typ = 'rect'
            elif typ == 'ellipse':
                a, b, w, h = primitive['box']
                attrs.update(cx=str(a+w/2), cy=str(b+h/2), rx=str(w/2), ry=str(h/2))
            else:
                attrs['points'] = ' '.join(f'{a},{b}' for a, b in primitive['points'])
            if primitive.get('fill'):
                attrs['fill'] = '#' + COLORS['navy']
            if 'stroke' in primitive:
                attrs['stroke-width'] = str(primitive['stroke'])
            SubElement(g, typ, attrs)
        ElementTree(svg).write(output_dir / (name + '.svg'), encoding='utf-8',
                               xml_declaration=True)
    return output_dir


if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--export-icons', type=Path, required=True)
    args = parser.parse_args()
    print(export_icon_svgs(args.export_icons))
