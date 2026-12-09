"""Three native blue/white workflows learned from the approved P13/P15/P17 diagrams.

add_blue_white_workflow(slide, template="BW01", area={x,y,w,h}, labels={...})
returns an editable group. Coordinates in area are inches. It fits uniformly;
fonts/strokes scale with the diagram. labels accepts node ids, stage-0..2 and
feedback. Change layout/segment geometry when adding nodes or longer labels.
"""
from copy import deepcopy
from pathlib import Path
import argparse
import json
import sys

from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from lwt_native import new_presentation, add_text, add_arrow, _shape

ROOT = Path(__file__).resolve().parents[1]
ASSET = ROOT / "assets" / "paper-flow" / "blue-white-workflows.json"
BLUE, WHITE = "002060", "FFFFFF"


def load_templates():
    """Return independent specs; editing a result does not mutate bundled assets."""
    return json.loads(ASSET.read_text(encoding="utf8"))["templates"]


def get_template(template_id):
    for spec in load_templates():
        if spec["id"] == template_id:
            return spec
    raise ValueError(f"Unknown blue/white workflow {template_id!r}; choose BW01/BW02/BW03")


def validate_template(spec):
    """Validate drawable geometry and semantic node references."""
    width, height = spec["canvas"]
    if width <= 0 or height <= 0:
        raise ValueError("Canvas must have positive dimensions")
    ids = set()
    node_ids = set()
    for item in spec["items"]:
        if item["id"] in ids:
            raise ValueError(f"Duplicate item id: {item['id']}")
        ids.add(item["id"])
        if item["type"] == "segment":
            points = [item["start"], item["end"]]
        else:
            x, y, w, h = item["box"]
            if w <= 0 or h <= 0:
                raise ValueError(f"Non-positive box: {item['id']}")
            points = [(x, y), (x + w, y + h)]
            if item["type"] == "node":
                node_ids.add(item["id"])
        if any(x < -1e-4 or y < -1e-4 or x > width + 1e-4 or y > height + 1e-4
               for x, y in points):
            raise ValueError(f"Item outside canvas: {item['id']}")
    for edge in spec.get("topology", []):
        if edge["from"] not in node_ids or edge["to"] not in node_ids:
            raise ValueError(f"Dangling topology edge: {edge}")
    return node_ids


def add_blue_white_workflow(slide, template="BW01", area=None, labels=None, *, font_scale=1.0):
    """Draw a native workflow in an arbitrary area; return its named group.

    template: BW01/BW02/BW03 or a deep-copied editable specification.
    area: dict(x, y, w, h), in inches. The fitted group is centred in this box.
    labels: {semantic_id: replacement_text}; node ids, stage-0..2, feedback.
    font_scale: additional font multiplier; geometry and strokes are unaffected.
    """
    spec = get_template(template) if isinstance(template, str) else deepcopy(template)
    validate_template(spec)
    if area is None:
        w, h = spec["reference_size_in"]
        area = dict(x=0, y=0, w=w, h=h)
    if area["w"] <= 0 or area["h"] <= 0 or font_scale <= 0:
        raise ValueError("Area dimensions and font_scale must be positive")
    labels = labels or {}
    label_ids = {item["id"] for item in spec["items"] if item["type"] in ("node", "label")}
    unknown = set(labels) - label_ids
    if unknown:
        raise ValueError(f"Unknown label ids {sorted(unknown)}; valid ids: {sorted(label_ids)}")
    if any(not isinstance(value, str) for value in labels.values()):
        raise ValueError("Every label override must be a string")
    cw, ch = spec["canvas"]
    unit = min(area["w"] / cw, area["h"] / ch)
    ox = area["x"] + (area["w"] - cw * unit) / 2
    oy = area["y"] + (area["h"] - ch * unit) / 2
    scale = cw * unit / spec["reference_size_in"][0]
    pos = lambda p: (ox + p[0] * unit, oy + p[1] * unit)
    box = lambda b: (*pos(b), b[2] * unit, b[3] * unit)
    group = slide.shapes.add_group_shape()
    group.name = "lwt:blue-white-workflow:" + spec["id"]

    def label(target, item, ink, node=False):
        x, y, w, h = box(item["label_box"] if node else item["box"])
        text = labels.get(item["id"], item["text"])
        content = [{"text": text, "latin": "Arial", "east_asian": "微软雅黑"}]
        shape = add_text(
            target, x, y, w, h, content,
            size=item.get("font_pt", 14) * scale * font_scale,
            color=ink, bold=item.get("bold", False),
            align=item.get("align", "center"), margin=.005 * scale,
            name="lwt:blue-white:label:" + item["id"])
        for paragraph in shape.text_frame.paragraphs:
            paragraph.line_spacing = 1.0 if node else 1.1
        return shape

    for item in spec["items"]:
        kind = item["type"]
        if kind == "region":
            _shape(group, MSO_SHAPE.ROUNDED_RECTANGLE, *box(item["box"]),
                   fill=WHITE, line=None, name="lwt:blue-white:region:" + item["id"])
        elif kind == "node":
            node = group.shapes.add_group_shape()
            node.name = "lwt:blue-white:node:" + item["id"]
            _shape(node, MSO_SHAPE.ROUNDED_RECTANGLE, *box(item["box"]),
                   fill=BLUE if item["core"] else WHITE, line=BLUE,
                   width=item.get("line_pt", .85) * scale,
                   name="lwt:blue-white:box:" + item["id"])
            label(node, item, WHITE if item["core"] else BLUE, node=True)
        elif kind == "label":
            label(group, item, BLUE)
        elif kind == "segment":
            segment = add_arrow(
                group, *pos(item["start"]), *pos(item["end"]),
                color=BLUE, width=item.get("line_pt", 1.25) * scale,
                arrow=item.get("arrow", False),
                name="lwt:blue-white:" + ("feedback:" if item.get("feedback") else "edge:") + item["id"])
            if item.get("dashed"):
                segment.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        else:
            raise ValueError(f"Unknown item type: {kind}")
    return group


def write_examples(path, template_ids=None, labels=None, area=None):
    """Build an editable gallery; notes retain the source-page provenance."""
    templates = [get_template(t) for t in template_ids] if template_ids else load_templates()
    presentation = new_presentation()
    for spec in templates:
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        add_text(slide, .45, .30, 12.40, .50,
                 spec["id"] + "  " + spec["name"], size=24,
                 color=BLUE, bold=True, name="lwt:blue-white:example-title")
        add_blue_white_workflow(slide, spec, area or dict(x=.50, y=1.15, w=12.30, h=5.80),
                                labels=labels)
        slide.notes_slide.notes_text_frame.text = (
            spec["use"] + "\n来源：" + spec["source_file"] +
            " 第" + str(spec["source_page"]) + "页具名原生流程图。\n"
            "示例机制来自该页；复用时替换语义标签并核对依赖，不把并行控制器强套到无关任务。")
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    presentation.save(path)
    return path


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf8", errors="replace")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template", choices=["BW01", "BW02", "BW03"])
    parser.add_argument("--pptx", type=Path)
    parser.add_argument("--labels", type=Path, help="JSON object of semantic id -> replacement text")
    parser.add_argument("--area", nargs=4, type=float, metavar=("X", "Y", "W", "H"))
    parser.add_argument("--list", action="store_true", help="List templates and editable label ids")
    args = parser.parse_args()
    if args.list:
        print(json.dumps([
            dict(id=s["id"], name=s["name"], source_page=s["source_page"],
                 labels={i["id"]: i["text"] for i in s["items"] if i["type"] in ("node", "label")})
            for s in load_templates()], ensure_ascii=False, indent=2))
    if args.pptx:
        labels = json.loads(args.labels.read_text(encoding="utf-8-sig")) if args.labels else None
        area = dict(zip(("x", "y", "w", "h"), args.area)) if args.area else None
        path = write_examples(args.pptx, [args.template] if args.template else None, labels, area)
        print(json.dumps({"pptx": str(path), "templates": [args.template] if args.template else ["BW01", "BW02", "BW03"]},
                         ensure_ascii=False))
    if not args.list and not args.pptx:
        parser.error("Choose --list and/or --pptx")


if __name__ == "__main__":
    main()
