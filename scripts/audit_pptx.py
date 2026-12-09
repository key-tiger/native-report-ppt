"""Inspect PPTX editability and basic style risks; render separately for visual QA."""
import argparse
from collections import Counter
import json
from pathlib import Path
import re
from zipfile import ZipFile
from lxml import etree
from pptx import Presentation

NS = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math'}


def _walk(shapes, depth=0):
    for shape in shapes:
        yield shape, depth
        if str(shape.shape_type).startswith('GROUP'):
            yield from _walk(shape.shapes, depth + 1)


def audit(path):
    path = Path(path)
    prs = Presentation(str(path))
    result = {'file': str(path), 'slide_count': len(prs.slides),
              'canvas_in': [round(prs.slide_width/914400, 4), round(prs.slide_height/914400, 4)],
              'limits': ['Font inheritance is not resolved.',
                         'Geometry checks cover top-level bounding boxes; rotation is not modeled.',
                         'Raster and small-text warnings require visual interpretation.',
                         'This report does not detect overlaps, scientific errors, or actual font availability.'],
              'slides': []}
    with ZipFile(path) as z:
        for number, slide in enumerate(prs.slides, 1):
            counts, east_asian, latin, explicit_sizes = Counter(), Counter(), Counter(), Counter()
            warnings, missing_ea, small_runs = [], [], []
            native_chars, raster_area, largest_raster = 0, 0.0, 0.0
            page_area = prs.slide_width * prs.slide_height
            for shape, depth in _walk(slide.shapes):
                typ = str(shape.shape_type).split(' (')[0]
                counts[typ] += 1
                if depth == 0 and (shape.left < -9144 or shape.top < -9144
                                  or shape.left + shape.width > prs.slide_width + 9144
                                  or shape.top + shape.height > prs.slide_height + 9144):
                    warnings.append({'type': 'top_level_out_of_bounds', 'shape': shape.name})
                if typ == 'PICTURE':
                    try:
                        if shape.image.ext.lower() not in ('svg', 'emf', 'wmf'):
                            fraction = shape.width * shape.height / page_area
                            raster_area += fraction
                            largest_raster = max(largest_raster, fraction)
                    except (ValueError, AttributeError):
                        warnings.append({'type': 'image_metadata_unreadable', 'shape': shape.name})
                if getattr(shape, 'has_text_frame', False):
                    native_chars += len(shape.text.strip())
                    for p in shape.text_frame.paragraphs:
                        for run in p.runs:
                            if not run.text.strip():
                                continue
                            props = run._r.get_or_add_rPr()
                            ea = props.xpath('./a:ea/@typeface')
                            if ea:
                                east_asian[ea[0]] += len(run.text)
                            if run.font.name:
                                latin[run.font.name] += len(run.text)
                            if run.font.size:
                                explicit_sizes[str(round(run.font.size.pt, 2))] += len(run.text)
                                if run.font.size.pt < 12 and re.search('[\u4e00-\u9fff]', run.text):
                                    small_runs.append({'shape': shape.name, 'pt': run.font.size.pt,
                                                       'text': run.text[:40]})
                            if re.search('[\u4e00-\u9fff]', run.text) and not ea:
                                missing_ea.append({'shape': shape.name, 'text': run.text[:40]})
                if getattr(shape, 'has_table', False):
                    native_chars += sum(len(c.text.strip()) for row in shape.table.rows for c in row.cells)
            if largest_raster >= 0.65 or (raster_area >= 0.85 and native_chars < 60):
                warnings.append({'type': 'large_raster_review',
                                 'reason': 'Check whether primary text/logic is flattened; legitimate photos may also trigger.'})
            if missing_ea:
                warnings.append({'type': 'east_asian_font_inherited_or_missing',
                                 'count': len(missing_ea), 'examples': missing_ea[:5]})
            if small_runs:
                warnings.append({'type': 'small_cjk_text_review',
                                 'count': len(small_runs), 'examples': small_runs[:5]})
            xml = etree.fromstring(z.read(f'ppt/slides/slide{number}.xml'))
            result['slides'].append({
                'page': number, 'objects_including_group_children': dict(counts),
                'native_text_chars': native_chars,
                'east_asian_fonts_by_char': dict(east_asian), 'latin_fonts_by_char': dict(latin),
                'explicit_sizes_by_char': dict(explicit_sizes),
                'office_math_objects': len(xml.xpath('//m:oMath', namespaces=NS)),
                'largest_raster_bbox_fraction': round(largest_raster, 4),
                'sum_raster_bbox_fractions': round(raster_area, 4), 'warnings': warnings
            })
        result['chart_parts'] = len([n for n in z.namelist()
                                     if re.fullmatch(r'ppt/charts/chart\d+\.xml', n)])
    summary = Counter()
    for s in result['slides']:
        summary.update(s['objects_including_group_children'])
    result['summary_objects'] = dict(summary)
    result['pages_with_warnings'] = [s['page'] for s in result['slides'] if s['warnings']]
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('presentation', type=Path)
    parser.add_argument('--output', type=Path)
    args = parser.parse_args()
    report = audit(args.presentation)
    content = json.dumps(report, ensure_ascii=False, indent=2)
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(content, encoding='utf-8')
        print(json.dumps({'file': str(args.output), 'slides': report['slide_count'],
                          'objects': report['summary_objects'],
                          'pages_with_warnings': report['pages_with_warnings']}, ensure_ascii=False))
    else:
        print(content)


if __name__ == '__main__':
    main()
