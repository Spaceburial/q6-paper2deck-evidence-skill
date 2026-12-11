#!/usr/bin/env python3
"""Pure-standard-library PPTX template inspection and editable deck writer.

The input package is copied. Existing master/layout/theme parts are not rewritten.
New slides use layout relationships and placeholder inheritance; no third-party
PowerPoint module is imported.
"""
import copy
import hashlib
import math
import os
import posixpath
import re
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
EMU = 914400
PT = 12700
for prefix, uri in (("p", P), ("a", A), ("r", R), ("ep", EP)):
    ET.register_namespace(prefix, uri)
ET.register_namespace("", REL)


def q(namespace, tag):
    return "{%s}%s" % (namespace, tag)


def xml_bytes(root):
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def rels_bytes(root):
    ET.register_namespace("", REL)
    return xml_bytes(root)


def content_types_bytes(root):
    # OPC readers require the content-types namespace to be the default namespace.
    ET.register_namespace("", CT)
    return xml_bytes(root)


def rels_part(part):
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def resolve_target(source_part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))


def parse_xml(parts, name):
    return ET.fromstring(parts[name])


def relationship_map(parts, source_part):
    path = rels_part(source_part)
    if path not in parts:
        return {}, path
    root = parse_xml(parts, path)
    records = {}
    for rel in root.findall(q(REL, "Relationship")):
        target = rel.get("Target", "")
        records[rel.get("Id")] = {
            "id": rel.get("Id"), "type": rel.get("Type", ""),
            "target": target, "target_mode": rel.get("TargetMode"),
            "part": None if rel.get("TargetMode") == "External" else resolve_target(source_part, target)
        }
    return records, path


def _shape_geometry(shape):
    transform = shape.find("p:spPr/a:xfrm", {"p": P, "a": A})
    if transform is None:
        return None
    offset, extent = transform.find(q(A, "off")), transform.find(q(A, "ext"))
    if offset is None or extent is None:
        return None
    try:
        return {"x": int(offset.get("x")), "y": int(offset.get("y")),
                "w": int(extent.get("cx")), "h": int(extent.get("cy"))}
    except (TypeError, ValueError):
        return None


def _layout_name(root, fallback):
    common = root.find("p:cSld", {"p": P})
    return (common.get("name") if common is not None else None) or root.get("type") or fallback


def inspect_template(path):
    with zipfile.ZipFile(path, "r") as archive:
        parts = {name: archive.read(name) for name in archive.namelist() if not name.endswith("/")}
    presentation = parse_xml(parts, "ppt/presentation.xml")
    pres_rels, _ = relationship_map(parts, "ppt/presentation.xml")
    size = presentation.find(q(P, "sldSz"))
    slide_size = {"w": int(size.get("cx")), "h": int(size.get("cy"))} if size is not None else {"w": 12192000, "h": 6858000}
    master_entry = presentation.find("p:sldMasterIdLst/p:sldMasterId", {"p": P})
    master_rel = master_entry.get(q(R, "id")) if master_entry is not None else None
    master_part = pres_rels.get(master_rel, {}).get("part")
    if not master_part or master_part not in parts:
        raise ValueError("template has no resolvable slide master")
    master = parse_xml(parts, master_part)
    master_rels, _ = relationship_map(parts, master_part)
    master_geometry = {}
    for shape in master.findall("p:cSld/p:spTree/p:sp", {"p": P}):
        ph = shape.find("p:nvSpPr/p:nvPr/p:ph", {"p": P})
        if ph is not None:
            master_geometry[(ph.get("type", "body"), ph.get("idx", "0"))] = _shape_geometry(shape)
    layouts = []
    for position, entry in enumerate(master.findall("p:sldLayoutIdLst/p:sldLayoutId", {"p": P})):
        rel = master_rels.get(entry.get(q(R, "id")), {})
        part = rel.get("part")
        if not part or part not in parts:
            continue
        root = parse_xml(parts, part)
        placeholders = []
        for shape in root.findall("p:cSld/p:spTree/p:sp", {"p": P}):
            ph = shape.find("p:nvSpPr/p:nvPr/p:ph", {"p": P})
            if ph is None:
                continue
            kind = ph.get("type", "body")
            idx = ph.get("idx", "0")
            geometry = _shape_geometry(shape) or master_geometry.get((kind, idx))
            name_node = shape.find("p:nvSpPr/p:cNvPr", {"p": P})
            placeholders.append({"type": kind, "idx": idx,
                                 "name": name_node.get("name") if name_node is not None else kind,
                                 "geometry": geometry,
                                 "geometry_inherited_from_master": _shape_geometry(shape) is None and geometry is not None})
        layouts.append({"position": position, "part": part,
                        "name": _layout_name(root, os.path.basename(part)),
                        "type": root.get("type", "obj"), "placeholders": placeholders})
    theme_part = next((rel["part"] for rel in master_rels.values()
                       if rel["type"].endswith("/theme") and rel.get("part") in parts), None)
    fonts, colors = {}, {}
    if theme_part:
        theme = parse_xml(parts, theme_part)
        for level in ("majorFont", "minorFont"):
            node = theme.find(".//a:" + level, {"a": A})
            if node is not None:
                latin = node.find(q(A, "latin"))
                east_asian = node.find(q(A, "ea"))
                fonts[level] = {"latin": latin.get("typeface") if latin is not None else None,
                                "east_asian": east_asian.get("typeface") if east_asian is not None else None}
        color_scheme = theme.find(".//a:clrScheme", {"a": A})
        if color_scheme is not None:
            for child in list(color_scheme):
                name = child.tag.rsplit("}", 1)[-1]
                color = child.find(q(A, "srgbClr"))
                if color is None:
                    color = child.find(q(A, "sysClr"))
                if color is not None:
                    colors[name] = color.get("val") or color.get("lastClr")
    notes_master = None
    notes_entry = presentation.find("p:notesMasterIdLst/p:notesMasterId", {"p": P})
    if notes_entry is not None:
        notes_master = pres_rels.get(notes_entry.get(q(R, "id")), {}).get("part")
    existing = []
    slide_list = presentation.find(q(P, "sldIdLst"))
    if slide_list is not None:
        for entry in slide_list.findall(q(P, "sldId")):
            rel = pres_rels.get(entry.get(q(R, "id")), {})
            part = rel.get("part")
            texts = []
            if part in parts:
                texts = [node.text or "" for node in parse_xml(parts, part).iter(q(A, "t"))]
            existing.append({"part": part, "id": entry.get("id"), "text": " ".join(texts)})
    preserved_parts = [master_part, theme_part] + [item["part"] for item in layouts]
    return {"path": os.path.abspath(path), "slide_size": slide_size,
            "master_part": master_part, "theme_part": theme_part,
            "notes_master_part": notes_master, "layouts": layouts,
            "theme_fonts": fonts, "theme_colors": colors,
            "existing_slides": existing,
            "preserved_sha256": {part: hashlib.sha256(parts[part]).hexdigest()
                                 for part in preserved_parts if part and part in parts}}


def public_layout_map(report):
    return {key: value for key, value in report.items() if key != "preserved_sha256"}


def _title_ph(layout):
    return next((ph for ph in layout["placeholders"] if ph["type"] in ("title", "ctrTitle")), None)


def _body_phs(layout):
    ignored = {"title", "ctrTitle", "dt", "ftr", "sldNum", "hdr"}
    values = [ph for ph in layout["placeholders"] if ph["type"] not in ignored and ph["type"] != "subTitle"]
    return sorted(values, key=lambda ph: ((ph.get("geometry") or {}).get("x", 0), int(ph["idx"]) if str(ph["idx"]).isdigit() else 0))


def choose_layout(report, slide):
    layouts = report.get("layouts") or []
    if not layouts:
        raise ValueError("template contains no usable slide layouts")
    role = slide.get("role")
    visual = (slide.get("visual") or {}).get("kind", "none")
    if role == "title":
        preferences = ({"title"}, {"ctrTitle"}, set())
    elif visual == "table":
        preferences = ({"titleOnly", "blank"}, {"obj", "twoObj"}, set())
    elif visual != "none":
        preferences = ({"twoObj", "twoTx", "twoCol", "twoTxAndObj", "twoObjAndTx"},
                       {"objOnly", "blank", "obj", "txAndObj"}, set())
    else:
        preferences = ({"obj", "tx"}, {"twoObj", "twoTx", "titleOnly"}, set())
    for wanted in preferences:
        for layout in layouts:
            if not wanted or layout.get("type") in wanted:
                if role != "title" and _title_ph(layout) is None and layout.get("type") != "blank":
                    continue
                if wanted:
                    return layout
    if role == "title":
        titled = [layout for layout in layouts if _title_ph(layout)]
        if titled:
            return titled[0]
    return max(layouts, key=lambda item: len(_body_phs(item)) + (2 if _title_ph(item) else 0))


def _base_group():
    return ('<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>')


def _run(text, size, bold=False, italic=False, inherit=True):
    attributes = ' lang="en-US" sz="%d" dirty="0"' % int(round(size * 100))
    if bold:
        attributes += ' b="1"'
    if italic:
        attributes += ' i="1"'
    # Deliberately no a:latin/a:ea/a:solidFill: template theme owns these.
    return '<a:r><a:rPr%s/><a:t>%s</a:t></a:r>' % (attributes, escape(str(text)))


def _paragraph(text, size, bullet=False, bold=False, level=0, after=500, align=None):
    attrs = ' lvl="%d"' % level if level else ""
    if align:
        attrs += ' algn="%s"' % align
    if bullet:
        attrs += ' marL="228600" indent="-228600"'
    bullet_xml = '<a:buChar char="•"/>' if bullet else '<a:buNone/>'
    return ('<a:p><a:pPr%s><a:spcAft><a:spcPts val="%d"/></a:spcAft>%s</a:pPr>%s</a:p>' %
            (attrs, int(after), bullet_xml, _run(text, size, bold)))


def _text_shape(shape_id, name, paragraphs, ph=None, box=None, textbox=False, anchor="t"):
    if ph:
        ph_xml = '<p:ph%s%s/>' % ((' type="%s"' % ph["type"]) if ph.get("type") else "",
                                  (' idx="%s"' % ph["idx"]) if str(ph.get("idx", "0")) != "0" else "")
        geometry = ""
    else:
        ph_xml = ""
        box = box or {"x": 0, "y": 0, "w": 1000000, "h": 1000000}
        geometry = ('<a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>' %
                    (int(box["x"]), int(box["y"]), int(box["w"]), int(box["h"])))
    tx_box = ' txBox="1"' if textbox else ""
    return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr%s/><p:nvPr>%s</p:nvPr></p:nvSpPr>'
            '<p:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            '<p:txBody><a:bodyPr wrap="square" lIns="72000" tIns="36000" rIns="72000" bIns="36000" anchor="%s">'
            '<a:noAutofit/></a:bodyPr><a:lstStyle/>%s</p:txBody></p:sp>' %
            (shape_id, escape(name), tx_box, ph_xml, geometry, anchor, "".join(paragraphs)))


def _picture(shape_id, name, rel_id, box):
    return ('<p:pic><p:nvPicPr><p:cNvPr id="%d" name="%s"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
            '<p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>' %
            (shape_id, escape(name), rel_id, int(box["x"]), int(box["y"]), int(box["w"]), int(box["h"])))


def image_size(data):
    if data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
        return int.from_bytes(data[16:20], "big"), int.from_bytes(data[20:24], "big"), "png"
    if data.startswith(b"\xff\xd8"):
        index = 2
        while index + 9 < len(data):
            if data[index] != 0xff:
                index += 1
                continue
            marker = data[index + 1]
            if marker in (0xc0, 0xc1, 0xc2, 0xc3):
                return (int.from_bytes(data[index + 7:index + 9], "big"),
                        int.from_bytes(data[index + 5:index + 7], "big"), "jpg")
            if marker in (0x01,) or 0xd0 <= marker <= 0xd9:
                index += 2
            else:
                length = int.from_bytes(data[index + 2:index + 4], "big")
                index += 2 + max(length, 1)
    if data.startswith(b"GIF8") and len(data) >= 10:
        return int.from_bytes(data[6:8], "little"), int.from_bytes(data[8:10], "little"), "gif"
    raise ValueError("only source-extracted PNG/JPEG/GIF images are supported")


def contain_box(pixel_w, pixel_h, bounds):
    scale = min(bounds["w"] / max(pixel_w, 1), bounds["h"] / max(pixel_h, 1))
    width, height = int(pixel_w * scale), int(pixel_h * scale)
    return {"x": int(bounds["x"] + (bounds["w"] - width) / 2),
            "y": int(bounds["y"] + (bounds["h"] - height) / 2),
            "w": max(width, 1), "h": max(height, 1)}


def _text_width(text, size):
    units = 0.0
    for char in str(text):
        code = ord(char)
        if char.isspace():
            units += 0.30
        elif unicodedata_east_asian(char):
            units += 1.0
        elif char in "iljItf.,:;!|'":
            units += 0.28
        elif char in "MW@#%":
            units += 0.90
        else:
            units += 0.55
    return units * size


def unicodedata_east_asian(char):
    import unicodedata
    return unicodedata.east_asian_width(char) in ("W", "F")


def fit_font(texts, box, initial=20, floor=16, reserve=0):
    """Conservative metric-independent fit; never silently uses auto-fit."""
    if not box:
        return initial, {"status": "geometry_unknown", "font_pt": initial}
    width_pt = max(10, (box["w"] - 144000) / PT)
    height_pt = max(10, (box["h"] - 72000 - reserve) / PT)
    for size in range(int(initial), int(floor) - 1, -1):
        line_count = 0
        for text in texts:
            words = str(text).split()
            if not words:
                line_count += 1
                continue
            current = ""
            lines = 1
            for word in words:
                candidate = (current + " " + word).strip()
                if current and _text_width(candidate, size) > width_pt:
                    lines += 1
                    current = word
                else:
                    current = candidate
            long_lines = max(1, math.ceil(_text_width(current, size) / width_pt))
            line_count += lines + long_lines - 1
        needed = line_count * size * 1.28 + len(texts) * 5
        if needed <= height_pt:
            return size, {"status": "pass", "font_pt": size, "estimated_lines": line_count,
                          "required_height_pt": round(needed, 1), "available_height_pt": round(height_pt, 1)}
    raise ValueError("text overflows at %d pt floor; shorten or redistribute evidence-backed content" % floor)


def _table_shape(shape_id, rows, box, font_size=13):
    column_count = max(len(row) for row in rows)
    grid = "".join('<a:gridCol w="%d"/>' % int(box["w"] / column_count) for _ in range(column_count))
    row_xml = []
    height = min(int(0.48 * EMU), max(int(0.30 * EMU), int(box["h"] / max(len(rows), 1))))
    for row_index, row in enumerate(rows):
        cells = []
        for column in range(column_count):
            value = row[column] if column < len(row) else ""
            paragraph = _paragraph(str(value), font_size, bold=(row_index == 0), after=0)
            cells.append('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>%s</a:txBody><a:tcPr/></a:tc>' % paragraph)
        row_xml.append('<a:tr h="%d">%s</a:tr>' % (height, "".join(cells)))
    return ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="%d" name="Editable source table"/>'
            '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="%d" y="%d"/>'
            '<a:ext cx="%d" cy="%d"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            '<a:tbl><a:tblPr firstRow="1"/><a:tblGrid>%s</a:tblGrid>%s</a:tbl></a:graphicData>'
            '</a:graphic></p:graphicFrame>' %
            (shape_id, box["x"], box["y"], box["w"], height * len(rows), grid, "".join(row_xml)))


def _next_shape_id(shapes):
    return 2 + len(shapes)


def _next_rel_id(relations):
    numbers = [int(match.group(1)) for rel in relations for match in [re.match(r"rId(\d+)$", rel.get("Id", ""))] if match]
    return "rId%d" % (max(numbers or [0]) + 1)


def _next_part_number(parts, pattern):
    values = []
    for name in parts:
        match = re.fullmatch(pattern, name)
        if match:
            values.append(int(match.group(1)))
    return max(values or [0]) + 1


def _content_override(parts, part_name, content_type):
    root = parse_xml(parts, "[Content_Types].xml")
    node = next((item for item in root.findall(q(CT, "Override")) if item.get("PartName") == part_name), None)
    if node is None:
        node = ET.SubElement(root, q(CT, "Override"), {"PartName": part_name, "ContentType": content_type})
    else:
        node.set("ContentType", content_type)
    parts["[Content_Types].xml"] = content_types_bytes(root)


def _content_default(parts, extension, content_type):
    root = parse_xml(parts, "[Content_Types].xml")
    if not any(item.get("Extension", "").lower() == extension.lower() for item in root.findall(q(CT, "Default"))):
        ET.SubElement(root, q(CT, "Default"), {"Extension": extension, "ContentType": content_type})
    parts["[Content_Types].xml"] = content_types_bytes(root)


def _add_relationship(parts, source_part, rel_type, target, rel_id=None):
    path = rels_part(source_part)
    if path in parts:
        root = parse_xml(parts, path)
    else:
        root = ET.Element(q(REL, "Relationships"))
    relations = list(root.findall(q(REL, "Relationship")))
    rel_id = rel_id or _next_rel_id(relations)
    ET.SubElement(root, q(REL, "Relationship"), {"Id": rel_id, "Type": rel_type, "Target": target})
    parts[path] = rels_bytes(root)
    return rel_id


def ensure_notes_master(parts, presentation, report):
    if report.get("notes_master_part") in parts:
        return report["notes_master_part"]
    number = _next_part_number(parts, r"ppt/notesMasters/notesMaster(\d+)\.xml")
    part = "ppt/notesMasters/notesMaster%d.xml" % number
    theme = report.get("theme_part")
    theme_target = posixpath.relpath(theme, posixpath.dirname(part)) if theme else None
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<p:notesMaster xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>%s</p:spTree></p:cSld>'
           '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
           'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
           '<p:notesStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:notesStyle></p:notesMaster>' %
           (A, R, P, _base_group()))
    parts[part] = xml.encode("utf-8")
    if theme_target:
        _add_relationship(parts, part, R + "/theme", theme_target, "rId1")
    _content_override(parts, "/" + part, "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml")
    rel_id = _add_relationship(parts, "ppt/presentation.xml", R + "/notesMaster",
                               posixpath.relpath(part, "ppt"))
    notes_list = presentation.find(q(P, "notesMasterIdLst"))
    if notes_list is None:
        notes_list = ET.Element(q(P, "notesMasterIdLst"))
        slide_list = presentation.find(q(P, "sldIdLst"))
        index = list(presentation).index(slide_list) if slide_list is not None else 1
        presentation.insert(index, notes_list)
    ET.SubElement(notes_list, q(P, "notesMasterId"), {"id": "2147483647", q(R, "id"): rel_id})
    report["notes_master_part"] = part
    return part


def _notes_xml(text):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:notes xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>%s>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Speaker notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>%s</a:t></a:r></a:p>'
            '</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>' %
            (A, R, P, _base_group(), escape(text)))


def build_from_template(template_path, outline, visual_files, output_path, layout_log_path=None):
    report = inspect_template(template_path)
    with zipfile.ZipFile(template_path, "r") as archive:
        infos = {info.filename: info for info in archive.infolist() if not info.is_dir()}
        parts = {name: archive.read(name) for name in infos}
    presentation = parse_xml(parts, "ppt/presentation.xml")
    pres_rels_path = rels_part("ppt/presentation.xml")
    pres_rels_root = parse_xml(parts, pres_rels_path)
    slide_list = presentation.find(q(P, "sldIdLst"))
    if slide_list is None:
        slide_list = ET.Element(q(P, "sldIdLst"))
        size_node = presentation.find(q(P, "sldSz"))
        presentation.insert(list(presentation).index(size_node) if size_node is not None else len(presentation), slide_list)
    preserve = bool((outline.get("meta") or {}).get("preserve_existing_slides", False))
    existing_entries = list(slide_list.findall(q(P, "sldId")))
    max_slide_id = max([int(item.get("id")) for item in existing_entries if str(item.get("id", "")).isdigit()] or [255])
    if not preserve:
        for item in existing_entries:
            slide_list.remove(item)
    notes_master = ensure_notes_master(parts, presentation, report)
    slide_number = _next_part_number(parts, r"ppt/slides/slide(\d+)\.xml")
    notes_number = _next_part_number(parts, r"ppt/notesSlides/notesSlide(\d+)\.xml")
    slide_w, slide_h = report["slide_size"]["w"], report["slide_size"]["h"]
    layout_records = []
    for index, slide in enumerate(outline.get("slides", []), 1):
        layout = choose_layout(report, slide)
        title_ph = _title_ph(layout)
        body_phs = _body_phs(layout)
        visual_kind = (slide.get("visual") or {}).get("kind", "none")
        shapes = []
        slide_relations = []
        title_box = title_ph.get("geometry") if title_ph else None
        if not title_box:
            title_box = {"x": int(0.5 * EMU), "y": int(0.25 * EMU),
                         "w": int(slide_w - 1.0 * EMU), "h": int(0.85 * EMU)}
        title_size, title_fit = fit_font([slide.get("title", "")], title_box,
                                         initial=30 if slide.get("role") == "title" else 28,
                                         floor=26 if slide.get("role") == "title" else 24)
        title_paragraph = [_paragraph(slide.get("title", ""), title_size, bold=True,
                                      align="ctr" if slide.get("role") == "title" else None, after=0)]
        shapes.append(_text_shape(_next_shape_id(shapes), "Claim title", title_paragraph,
                                  ph=title_ph, box=title_box, textbox=title_ph is None,
                                  anchor="ctr" if slide.get("role") == "title" else "t"))
        slide_part = "ppt/slides/slide%d.xml" % slide_number
        slide_rel_id = "rId1"
        slide_relations.append('<Relationship Id="%s" Type="%s/slideLayout" Target="%s"/>' %
                               (slide_rel_id, R, posixpath.relpath(layout["part"], posixpath.dirname(slide_part))))
        bullets = [str(item) for item in slide.get("bullets") or []]
        source = {"kind": "footer", "text": ""}
        from .evidence import source_footer, notes_text
        footer = source_footer(slide)
        records = {"slide": index, "part": slide_part, "layout": layout["name"],
                   "layout_part": layout["part"], "layout_type": layout["type"],
                   "title_placeholder": title_ph, "body_placeholders": [], "fit": {"title": title_fit}}
        content_top = title_box["y"] + title_box["h"] + int(0.16 * EMU)
        content_box = {"x": int(0.55 * EMU), "y": content_top,
                       "w": int(slide_w - 1.1 * EMU), "h": max(int(1.5 * EMU), slide_h - content_top - int(0.45 * EMU))}
        if slide.get("role") == "title":
            subtitle = slide.get("subtitle") or []
            if isinstance(subtitle, str):
                subtitle = [subtitle]
            subtitle_ph = next((ph for ph in layout["placeholders"] if ph["type"] == "subTitle"), None)
            sub_box = subtitle_ph.get("geometry") if subtitle_ph else {"x": int(EMU), "y": int(3.8 * EMU),
                                  "w": int(slide_w - 2 * EMU), "h": int(1.2 * EMU)}
            if subtitle:
                sub_size, sub_fit = fit_font(subtitle, sub_box, initial=18, floor=14)
                records["fit"]["subtitle"] = sub_fit
                shapes.append(_text_shape(_next_shape_id(shapes), "Paper / audience context",
                                          [_paragraph(text, sub_size, after=300, align="ctr") for text in subtitle],
                                          ph=subtitle_ph, box=sub_box, textbox=subtitle_ph is None))
            footer_box = {"x": int(0.65 * EMU), "y": slide_h - int(0.42 * EMU),
                          "w": slide_w - int(1.3 * EMU), "h": int(0.24 * EMU)}
            shapes.append(_text_shape(_next_shape_id(shapes), "Source locator",
                                      [_paragraph(footer, 9, after=0)], box=footer_box, textbox=True))
        elif visual_kind != "none" and visual_kind != "table":
            if len(body_phs) >= 2 and all(ph.get("geometry") for ph in body_phs[:2]):
                text_box, visual_box = body_phs[0]["geometry"], body_phs[1]["geometry"]
                inheritance = "two_template_content_regions"
            else:
                region = body_phs[0].get("geometry") if body_phs else content_box
                region = region or content_box
                gap = int(0.24 * EMU)
                text_box = {"x": region["x"], "y": region["y"], "w": int(region["w"] * 0.43), "h": region["h"]}
                visual_box = {"x": text_box["x"] + text_box["w"] + gap, "y": region["y"],
                              "w": region["w"] - text_box["w"] - gap, "h": region["h"]}
                inheritance = "template_region_derived_textboxes"
            text_fit_size, text_fit = fit_font(bullets + [footer], text_box, initial=20, floor=16,
                                               reserve=int(0.12 * EMU))
            records["fit"]["body"] = text_fit
            paragraphs = [_paragraph(text, text_fit_size, bullet=True) for text in bullets]
            paragraphs.append(_paragraph(footer, 9, after=0))
            shapes.append(_text_shape(_next_shape_id(shapes), "Evidence-backed claim details", paragraphs,
                                      box=text_box, textbox=True))
            visual_file = visual_files.get(str(index))
            if visual_kind == "table":
                pass
            elif not visual_file:
                raise ValueError("slide %d visual was not materialized from the source" % index)
            else:
                with open(visual_file, "rb") as handle:
                    data = handle.read()
                pixel_w, pixel_h, extension = image_size(data)
                caption_box_height = int(0.40 * EMU)
                image_bounds = dict(visual_box)
                image_bounds["h"] = max(int(0.5 * EMU), image_bounds["h"] - caption_box_height)
                picture_box = contain_box(pixel_w, pixel_h, image_bounds)
                extension = "jpg" if extension == "jpg" else extension
                media_part = "ppt/media/source-slide-%d.%s" % (slide_number, extension)
                parts[media_part] = data
                _content_default(parts, extension, "image/jpeg" if extension == "jpg" else "image/" + extension)
                image_rel = "rId2"
                slide_relations.append('<Relationship Id="%s" Type="%s/image" Target="%s"/>' %
                                       (image_rel, R, posixpath.relpath(media_part, posixpath.dirname(slide_part))))
                shapes.append(_picture(_next_shape_id(shapes), "Source visual p.%s" % (slide.get("visual") or {}).get("page"),
                                       image_rel, picture_box))
                caption = str((slide.get("visual") or {}).get("caption") or (slide.get("visual") or {}).get("label") or "Source visual")
                caption_box = {"x": visual_box["x"], "y": visual_box["y"] + visual_box["h"] - caption_box_height,
                               "w": visual_box["w"], "h": caption_box_height}
                shapes.append(_text_shape(_next_shape_id(shapes), "Original figure/table locator",
                                          [_paragraph(caption, 10, after=0, align="ctr")], box=caption_box, textbox=True))
                records["visual"] = {"media_part": media_part, "pixel_size": [pixel_w, pixel_h],
                                     "container": visual_box, "placed": picture_box,
                                     "aspect_ratio_preserved": True}
            records["inheritance"] = inheritance
        elif visual_kind == "table":
            rows = (slide.get("table") or {}).get("rows") or []
            region = body_phs[0].get("geometry") if body_phs else content_box
            region = region or content_box
            table_height = max(int(0.4 * EMU), region["h"] - int(0.42 * EMU))
            shapes.append(_table_shape(_next_shape_id(shapes), rows,
                                       {"x": region["x"], "y": region["y"], "w": region["w"], "h": table_height},
                                       font_size=13))
            shapes.append(_text_shape(_next_shape_id(shapes), "Source locator",
                                      [_paragraph(footer, 9, after=0)],
                                      box={"x": region["x"], "y": region["y"] + table_height + int(0.04 * EMU),
                                           "w": region["w"], "h": int(0.28 * EMU)}, textbox=True))
            records["inheritance"] = "template_region_derived_editable_table"
        else:
            body_ph = body_phs[0] if body_phs else None
            body_box = body_ph.get("geometry") if body_ph else content_box
            if body_box is None:
                body_box = content_box
            body_size, body_fit = fit_font(bullets + [footer], body_box, initial=20, floor=16,
                                           reserve=int(0.10 * EMU))
            records["fit"]["body"] = body_fit
            paragraphs = [_paragraph(text, body_size, bullet=True) for text in bullets]
            paragraphs.append(_paragraph(footer, 9, after=0))
            shapes.append(_text_shape(_next_shape_id(shapes), "Evidence-backed claim details", paragraphs,
                                      ph=body_ph, box=body_box, textbox=body_ph is None))
            if body_ph:
                records["body_placeholders"] = [body_ph]
            records["inheritance"] = "template_placeholders" if title_ph and body_ph else "template_layout_plus_textbox_fallback"
        slide_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                     '<p:sld xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>%s%s</p:spTree></p:cSld>'
                     '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>' %
                     (A, R, P, _base_group(), "".join(shapes)))
        parts[slide_part] = slide_xml.encode("utf-8")
        note_part = "ppt/notesSlides/notesSlide%d.xml" % notes_number
        parts[note_part] = _notes_xml(notes_text(slide)).encode("utf-8")
        note_rel_id = "rId%d" % (len(slide_relations) + 1)
        slide_relations.append('<Relationship Id="%s" Type="%s/notesSlide" Target="%s"/>' %
                               (note_rel_id, R, posixpath.relpath(note_part, posixpath.dirname(slide_part))))
        parts[rels_part(slide_part)] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                                       '<Relationships xmlns="%s">%s</Relationships>' %
                                       (REL, "".join(slide_relations))).encode("utf-8")
        note_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                     '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/slide" Target="%s"/>'
                     '<Relationship Id="rId2" Type="%s/notesMaster" Target="%s"/></Relationships>' %
                     (REL, R, posixpath.relpath(slide_part, posixpath.dirname(note_part)),
                      R, posixpath.relpath(notes_master, posixpath.dirname(note_part))))
        parts[rels_part(note_part)] = note_rels.encode("utf-8")
        _content_override(parts, "/" + slide_part, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")
        _content_override(parts, "/" + note_part, "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml")
        rel_id = _next_rel_id(list(pres_rels_root.findall(q(REL, "Relationship"))))
        ET.SubElement(pres_rels_root, q(REL, "Relationship"),
                      {"Id": rel_id, "Type": R + "/slide",
                       "Target": posixpath.relpath(slide_part, "ppt")})
        max_slide_id += 1
        ET.SubElement(slide_list, q(P, "sldId"), {"id": str(max_slide_id), q(R, "id"): rel_id})
        records["notes_part"] = note_part
        layout_records.append(records)
        slide_number += 1
        notes_number += 1
    parts["ppt/presentation.xml"] = xml_bytes(presentation)
    parts[pres_rels_path] = rels_bytes(pres_rels_root)
    if "docProps/app.xml" in parts:
        try:
            app = parse_xml(parts, "docProps/app.xml")
            count = app.find(q(EP, "Slides"))
            if count is not None:
                count.text = str(len(slide_list.findall(q(P, "sldId"))))
                parts["docProps/app.xml"] = xml_bytes(app)
        except ET.ParseError:
            pass
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    descriptor, temporary = tempfile.mkstemp(suffix=".pptx", dir=os.path.dirname(os.path.abspath(output_path)))
    os.close(descriptor)
    try:
        with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as archive:
            for name, data in parts.items():
                if name in infos:
                    info = copy.copy(infos[name])
                    archive.writestr(info, data)
                else:
                    archive.writestr(name, data)
        os.replace(temporary, output_path)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)
    after = inspect_template(output_path)
    preservation = {part: {"unchanged": after.get("preserved_sha256", {}).get(part) == digest,
                           "before_sha256": digest, "after_sha256": after.get("preserved_sha256", {}).get(part)}
                    for part, digest in report["preserved_sha256"].items()}
    log = {"writer": "stdlib_ooxml_template_clone", "template": os.path.abspath(template_path),
           "slides": layout_records, "preserved_parts": preservation,
           "all_master_layout_theme_parts_unchanged": all(item["unchanged"] for item in preservation.values()),
           "font_policy": "no run-level typeface or fill overrides; theme inherited",
           "autofit_policy": "a:noAutofit on every generated text body"}
    if layout_log_path:
        from .caseio import write_json
        write_json(layout_log_path, log)
    return log


def create_fallback_template(path):
    """Create a minimal academic template only when no organizer template exists."""
    slide_w, slide_h = 12192000, 6858000
    content_types = ('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="%s">'
                     '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                     '<Default Extension="xml" ContentType="application/xml"/>'
                     '<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>'
                     '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
                     '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
                     '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
                     '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>' % CT)
    root_rels = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="%s">'
                 '<Relationship Id="rId1" Type="%s/officeDocument" Target="ppt/presentation.xml"/></Relationships>' % (REL, R))
    presentation = ('<p:presentation xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:sldMasterIdLst>'
                    '<p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst/>'
                    '<p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>' % (A, R, P, slide_w, slide_h))
    pres_rels = ('<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/slideMaster" Target="slideMasters/slideMaster1.xml"/></Relationships>' % (REL, R))
    master = ('<p:sldMaster xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>%s</p:spTree></p:cSld>'
              '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
              '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>' % (A, R, P, _base_group()))
    master_rels = ('<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                   '<Relationship Id="rId2" Type="%s/theme" Target="../theme/theme1.xml"/></Relationships>' % (REL, R, R))
    title = _text_shape(2, "Title", [_paragraph("", 28)], ph={"type": "title", "idx": "0"})
    # Replace inherited title geometry with an explicit layout box.
    title = title.replace("<p:spPr>", '<p:spPr><a:xfrm><a:off x="500000" y="280000"/><a:ext cx="11192000" cy="800000"/></a:xfrm>', 1)
    body = _text_shape(3, "Content", [_paragraph("", 20)], ph={"type": "body", "idx": "1"})
    body = body.replace("<p:spPr>", '<p:spPr><a:xfrm><a:off x="550000" y="1320000"/><a:ext cx="11092000" cy="4800000"/></a:xfrm>', 1)
    layout = ('<p:sldLayout xmlns:a="%s" xmlns:r="%s" xmlns:p="%s" type="obj" preserve="1">'
              '<p:cSld name="Evidence Academic"><p:spTree>%s%s%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>' %
              (A, R, P, _base_group(), title, body))
    layout_rels = '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>' % (REL, R)
    theme = ('<a:theme xmlns:a="%s" name="Evidence Academic"><a:themeElements><a:clrScheme name="Academic">'
             '<a:dk1><a:srgbClr val="172033"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
             '<a:dk2><a:srgbClr val="29435C"/></a:dk2><a:lt2><a:srgbClr val="EEF3F7"/></a:lt2>'
             '<a:accent1><a:srgbClr val="286A8E"/></a:accent1><a:accent2><a:srgbClr val="9A5B36"/></a:accent2>'
             '<a:accent3><a:srgbClr val="657A58"/></a:accent3><a:accent4><a:srgbClr val="806A92"/></a:accent4>'
             '<a:accent5><a:srgbClr val="4D7E82"/></a:accent5><a:accent6><a:srgbClr val="8B6A74"/></a:accent6>'
             '<a:hlink><a:srgbClr val="286A8E"/></a:hlink><a:folHlink><a:srgbClr val="806A92"/></a:folHlink></a:clrScheme>'
             '<a:fontScheme name="System inherited"><a:majorFont><a:latin typeface="Liberation Sans"/><a:ea typeface="Noto Sans CJK SC"/><a:cs typeface=""/></a:majorFont>'
             '<a:minorFont><a:latin typeface="Liberation Sans"/><a:ea typeface="Noto Sans CJK SC"/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
             '<a:fmtScheme name="Plain"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
             '<a:lnStyleLst><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
             '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
             '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>'
             '</a:themeElements></a:theme>' % A)
    parts = {"[Content_Types].xml": content_types, "_rels/.rels": root_rels,
             "ppt/presentation.xml": presentation, "ppt/_rels/presentation.xml.rels": pres_rels,
             "ppt/slideMasters/slideMaster1.xml": master,
             "ppt/slideMasters/_rels/slideMaster1.xml.rels": master_rels,
             "ppt/slideLayouts/slideLayout1.xml": layout,
             "ppt/slideLayouts/_rels/slideLayout1.xml.rels": layout_rels,
             "ppt/theme/theme1.xml": theme}
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, value in parts.items():
            archive.writestr(name, value.encode("utf-8") if isinstance(value, str) else value)
    return path
