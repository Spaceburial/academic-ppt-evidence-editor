# -*- coding: utf-8 -*-
"""Small, dependency-free OOXML presentation reader and writer.

The module deliberately operates on OPC/ZIP packages directly.  It does not
require (or attempt to import) python-pptx, Pillow, lxml, or LibreOffice.
Coordinates exposed by the public API are English Metric Units (EMUs).
"""

from __future__ import annotations

import os
import posixpath
import re
import struct
import tempfile
import unicodedata
import urllib.parse
import uuid
import xml.etree.ElementTree as ET
import zipfile
from typing import Any, Dict, Iterable, List, Mapping, Optional, Sequence, Tuple


P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"

OFFICE_DOCUMENT_REL = R_NS + "/officeDocument"
SLIDE_REL = R_NS + "/slide"
LAYOUT_REL = R_NS + "/slideLayout"
MASTER_REL = R_NS + "/slideMaster"
NOTES_MASTER_REL = R_NS + "/notesMaster"
NOTES_SLIDE_REL = R_NS + "/notesSlide"
IMAGE_REL = R_NS + "/image"
THEME_REL = R_NS + "/theme"

SLIDE_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
NOTES_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"

EMU_PER_POINT = 12700
DEFAULT_SLIDE_WIDTH = 12192000
DEFAULT_SLIDE_HEIGHT = 6858000

__all__ = ["inspect_deck", "extract_deck_text", "minimal_base", "build_deck"]


def _q(namespace: str, local: str) -> str:
    return "{%s}%s" % (namespace, local)


def _e(parent: ET.Element, namespace: str, local: str, **attributes: Any) -> ET.Element:
    element = ET.SubElement(parent, _q(namespace, local))
    for key, value in attributes.items():
        if value is None:
            continue
        # A trailing underscore permits Python keywords such as ``type``.
        if key.endswith("_"):
            key = key[:-1]
        if "__" in key:
            prefix, key = key.split("__", 1)
            namespaces = {"r": R_NS, "xml": XML_NS, "a": A_NS, "p": P_NS}
            key = _q(namespaces[prefix], key)
        element.set(key.replace("_", "-"), str(value))
    return element


def _xml_bytes(root: ET.Element, default_namespace: Optional[str] = None) -> bytes:
    """Serialize with conventional OOXML prefixes and an explicit declaration."""
    ET.register_namespace("p", P_NS)
    ET.register_namespace("a", A_NS)
    ET.register_namespace("r", R_NS)
    if default_namespace:
        ET.register_namespace("", default_namespace)
    data = ET.tostring(root, encoding="utf-8", xml_declaration=False, short_empty_elements=True)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + data + b"\n"


def _static_xml(source: str) -> bytes:
    source = source.strip()
    if not source.startswith("<?xml"):
        source = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + source
    return (source + "\n").encode("utf-8")


def _load_parts(path: os.PathLike[str] | str) -> Tuple[Dict[str, bytes], Dict[str, zipfile.ZipInfo]]:
    parts: Dict[str, bytes] = {}
    infos: Dict[str, zipfile.ZipInfo] = {}
    try:
        with zipfile.ZipFile(os.fspath(path), "r") as archive:
            for info in archive.infolist():
                if info.is_dir():
                    continue
                # Last-one-wins mirrors ZipFile.read(name) for malformed packages
                # containing duplicate names, while producing a clean output ZIP.
                parts[info.filename] = archive.read(info)
                infos[info.filename] = info
    except (OSError, zipfile.BadZipFile) as exc:
        raise ValueError("Cannot read PPTX package %r: %s" % (os.fspath(path), exc)) from exc
    if "[Content_Types].xml" not in parts:
        raise ValueError("Not an OPC presentation: [Content_Types].xml is missing")
    return parts, infos


def _parse_xml(parts: Mapping[str, bytes], part: str) -> ET.Element:
    try:
        return ET.fromstring(parts[part])
    except KeyError as exc:
        raise ValueError("Missing package part: %s" % part) from exc
    except ET.ParseError as exc:
        raise ValueError("Malformed XML in %s: %s" % (part, exc)) from exc


def _rels_name(part: str) -> str:
    if not part:
        return "_rels/.rels"
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def _resolve_target(source_part: str, target: str) -> str:
    target = urllib.parse.unquote(target.replace("\\", "/"))
    if target.startswith("/"):
        resolved = posixpath.normpath(target.lstrip("/"))
    else:
        resolved = posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))
    return resolved.lstrip("/")


def _relative_target(source_part: str, target_part: str) -> str:
    return posixpath.relpath(target_part, posixpath.dirname(source_part) or ".")


def _relationship_list(parts: Mapping[str, bytes], source_part: str) -> List[Dict[str, str]]:
    name = _rels_name(source_part)
    if name not in parts:
        return []
    root = _parse_xml(parts, name)
    result = []
    for relationship in list(root):
        if relationship.tag != _q(REL_NS, "Relationship"):
            continue
        result.append({key: relationship.get(key, "") for key in ("Id", "Type", "Target", "TargetMode")})
    return result


def _relationship_by_id(parts: Mapping[str, bytes], source_part: str) -> Dict[str, Dict[str, str]]:
    return {item["Id"]: item for item in _relationship_list(parts, source_part)}


def _presentation_part(parts: Mapping[str, bytes]) -> str:
    for relationship in _relationship_list(parts, ""):
        if relationship["Type"] == OFFICE_DOCUMENT_REL and relationship.get("TargetMode") != "External":
            return _resolve_target("", relationship["Target"])
    if "ppt/presentation.xml" in parts:
        return "ppt/presentation.xml"
    raise ValueError("The package has no officeDocument presentation relationship")


def _placeholder(shape: ET.Element) -> Optional[ET.Element]:
    nv_pr = shape.find("p:nvSpPr/p:nvPr", {"p": P_NS})
    if nv_pr is None:
        nv_pr = shape.find("p:nvPicPr/p:nvPr", {"p": P_NS})
    if nv_pr is None:
        return None
    return nv_pr.find("p:ph", {"p": P_NS})


def _ph_kind(ph: Optional[ET.Element]) -> Tuple[int, str]:
    if ph is None:
        return 0, "body"
    try:
        index = int(ph.get("idx", "0"))
    except ValueError:
        index = 0
    return index, ph.get("type", "body")


def _shape_xfrm(shape: ET.Element) -> Optional[Dict[str, int]]:
    xfrm = shape.find("p:spPr/a:xfrm", {"p": P_NS, "a": A_NS})
    if xfrm is None:
        return None
    offset = xfrm.find("a:off", {"a": A_NS})
    extent = xfrm.find("a:ext", {"a": A_NS})
    if offset is None or extent is None:
        return None
    try:
        values = {
            "x": int(offset.get("x", "0")),
            "y": int(offset.get("y", "0")),
            "cx": int(extent.get("cx", "0")),
            "cy": int(extent.get("cy", "0")),
        }
    except ValueError:
        return None
    if values["cx"] <= 0 or values["cy"] <= 0:
        return None
    return values


def _layout_shapes(root: ET.Element) -> Iterable[ET.Element]:
    tree = root.find("p:cSld/p:spTree", {"p": P_NS})
    if tree is None:
        return []
    return [child for child in list(tree) if child.tag == _q(P_NS, "sp") and _placeholder(child) is not None]


def _matching_master_placeholder(
    master_root: Optional[ET.Element], index: int, kind: str
) -> Optional[ET.Element]:
    if master_root is None:
        return None
    candidates = list(_layout_shapes(master_root))
    for shape in candidates:
        master_index, master_kind = _ph_kind(_placeholder(shape))
        if master_index == index and (master_kind == kind or index != 0):
            return shape
    for shape in candidates:
        master_index, master_kind = _ph_kind(_placeholder(shape))
        if master_kind == kind and (index == 0 or master_index == index):
            return shape
    # Title and centered-title placeholders are interchangeable for geometry.
    if kind in ("title", "ctrTitle"):
        for shape in candidates:
            _, master_kind = _ph_kind(_placeholder(shape))
            if master_kind in ("title", "ctrTitle"):
                return shape
    return None


def _paragraph_text(paragraph: ET.Element) -> str:
    chunks: List[str] = []
    for node in paragraph.iter():
        if node.tag == _q(A_NS, "t"):
            chunks.append(node.text or "")
        elif node.tag == _q(A_NS, "br"):
            chunks.append("\n")
        elif node.tag == _q(A_NS, "tab"):
            chunks.append("\t")
    return "".join(chunks)


def _shape_text(shape: ET.Element) -> str:
    paragraphs = [_paragraph_text(p) for p in shape.findall(".//a:p", {"a": A_NS})]
    return "\n".join(paragraphs)


def _text_shapes(root: ET.Element) -> List[ET.Element]:
    wanted = {_q(P_NS, "sp"), _q(P_NS, "cxnSp"), _q(P_NS, "graphicFrame")}
    return [element for element in root.iter() if element.tag in wanted]


def _slide_texts(root: ET.Element) -> List[str]:
    result = []
    for shape in _text_shapes(root):
        text = _shape_text(shape)
        if text.strip():
            result.append(text)
    return result


def _content_texts(root: ET.Element) -> List[str]:
    """Scientific slide content, excluding slide-number/date/footer furniture."""
    result = []
    for shape in _text_shapes(root):
        ph = _placeholder(shape)
        kind = _ph_kind(ph)[1] if ph is not None else "body"
        name_node = shape.find(".//p:cNvPr", {"p": P_NS})
        shape_name = (name_node.get("name", "") if name_node is not None else "").strip().casefold()
        if kind in ("sldNum", "dt", "ftr", "hdr", "sldImg") or re.match(r"^(?:slide|page)[ _-]*(?:number|no\.?)\b", shape_name) or shape_name.startswith(("幻灯片编号", "幻灯片页码", "页码")):
            continue
        text = _shape_text(shape)
        if text.strip():
            result.append(text)
    return result


def _notes_text(root: ET.Element) -> str:
    shapes = _text_shapes(root)
    body_text = []
    for shape in shapes:
        ph = _placeholder(shape)
        if ph is not None and _ph_kind(ph)[1] == "body":
            text = _shape_text(shape)
            if text.strip():
                body_text.append(text)
    if body_text:
        return "\n".join(body_text)
    # Some producers omit the notes body placeholder type.  In that case,
    # exclude the standard slide-number/date/footer placeholders.
    fallback = []
    for shape in shapes:
        ph = _placeholder(shape)
        kind = _ph_kind(ph)[1] if ph is not None else "body"
        if kind in ("sldNum", "sldImg", "dt", "ftr", "hdr"):
            continue
        text = _shape_text(shape)
        if text.strip():
            fallback.append(text)
    return "\n".join(fallback)


def inspect_deck(path: os.PathLike[str] | str) -> Dict[str, Any]:
    """Inspect presentation order, layout inheritance, text, notes, and images.

    Layout indices are zero-based and follow the presentation's master/layout
    lists, not ZIP filename order.  Internal relationship targets are returned
    as normalized package part names; external image targets remain URIs.
    """
    parts, _ = _load_parts(path)
    presentation_part = _presentation_part(parts)
    presentation = _parse_xml(parts, presentation_part)
    presentation_rels = _relationship_by_id(parts, presentation_part)
    size = presentation.find("p:sldSz", {"p": P_NS})
    try:
        slide_width = int(size.get("cx", DEFAULT_SLIDE_WIDTH)) if size is not None else DEFAULT_SLIDE_WIDTH
        slide_height = int(size.get("cy", DEFAULT_SLIDE_HEIGHT)) if size is not None else DEFAULT_SLIDE_HEIGHT
    except ValueError:
        slide_width, slide_height = DEFAULT_SLIDE_WIDTH, DEFAULT_SLIDE_HEIGHT

    layouts: List[Dict[str, Any]] = []
    seen_layouts = set()
    master_list = presentation.find("p:sldMasterIdLst", {"p": P_NS})
    master_ids = list(master_list) if master_list is not None else []
    for master_id in master_ids:
        rel_id = master_id.get(_q(R_NS, "id"), "")
        master_rel = presentation_rels.get(rel_id)
        if not master_rel or master_rel.get("TargetMode") == "External":
            continue
        master_part = _resolve_target(presentation_part, master_rel["Target"])
        if master_part not in parts:
            continue
        master_root = _parse_xml(parts, master_part)
        master_rels = _relationship_by_id(parts, master_part)
        layout_list = master_root.find("p:sldLayoutIdLst", {"p": P_NS})
        layout_ids = list(layout_list) if layout_list is not None else []
        for layout_id in layout_ids:
            layout_rel = master_rels.get(layout_id.get(_q(R_NS, "id"), ""))
            if not layout_rel or layout_rel.get("TargetMode") == "External":
                continue
            layout_part = _resolve_target(master_part, layout_rel["Target"])
            if layout_part in seen_layouts or layout_part not in parts:
                continue
            seen_layouts.add(layout_part)
            layout_root = _parse_xml(parts, layout_part)
            common = layout_root.find("p:cSld", {"p": P_NS})
            name = common.get("name", "") if common is not None else ""
            if not name:
                name = posixpath.splitext(posixpath.basename(layout_part))[0]
            placeholders = []
            for shape in _layout_shapes(layout_root):
                ph = _placeholder(shape)
                index, kind = _ph_kind(ph)
                geometry = _shape_xfrm(shape)
                inherited = False
                if geometry is None:
                    master_shape = _matching_master_placeholder(master_root, index, kind)
                    if master_shape is not None:
                        geometry = _shape_xfrm(master_shape)
                        inherited = geometry is not None
                entry: Dict[str, Any] = {"idx": index, "type": kind}
                if geometry:
                    entry.update(geometry)
                else:
                    entry.update({"x": None, "y": None, "cx": None, "cy": None})
                entry["inherited"] = inherited
                placeholders.append(entry)
            layouts.append({
                "part": layout_part,
                "name": name,
                "index": len(layouts),
                "placeholders": placeholders,
            })

    slides: List[Dict[str, Any]] = []
    slide_list = presentation.find("p:sldIdLst", {"p": P_NS})
    slide_ids = list(slide_list) if slide_list is not None else []
    for number, slide_id in enumerate(slide_ids, 1):
        relationship = presentation_rels.get(slide_id.get(_q(R_NS, "id"), ""))
        if not relationship or relationship.get("TargetMode") == "External":
            continue
        slide_part = _resolve_target(presentation_part, relationship["Target"])
        if slide_part not in parts:
            continue
        slide_root = _parse_xml(parts, slide_part)
        slide_rels = _relationship_by_id(parts, slide_part)
        layout_part = None
        notes = ""
        images = []
        for rel in slide_rels.values():
            target = rel.get("Target", "")
            if rel.get("Type") == LAYOUT_REL and rel.get("TargetMode") != "External":
                candidate = _resolve_target(slide_part, target)
                if candidate in parts:
                    layout_part = candidate
            elif rel.get("Type") == NOTES_SLIDE_REL and rel.get("TargetMode") != "External":
                notes_part = _resolve_target(slide_part, target)
                if notes_part in parts:
                    notes = _notes_text(_parse_xml(parts, notes_part))
            elif rel.get("Type") == IMAGE_REL:
                if rel.get("TargetMode") == "External":
                    images.append(target)
                else:
                    images.append(_resolve_target(slide_part, target))
        slides.append({
            "number": len(slides) + 1,
            "part": slide_part,
            "layout_part": layout_part,
            "texts": _slide_texts(slide_root), "content_texts": _content_texts(slide_root),
            "notes": notes,
            "images": images,
        })
    return {
        "slide_width": slide_width,
        "slide_height": slide_height,
        "layouts": layouts,
        "slides": slides,
    }


def extract_deck_text(path: os.PathLike[str] | str) -> Dict[int, Dict[str, Any]]:
    """Return slide-number-keyed text for evidence extraction pipelines."""
    inspected = inspect_deck(path)
    return {
        slide["number"]: {"texts": list(slide.get("content_texts", slide["texts"])), "notes": slide["notes"]}
        for slide in inspected["slides"]
    }


def _group_tree(parent: ET.Element) -> ET.Element:
    tree = _e(parent, P_NS, "spTree")
    nv_group = _e(tree, P_NS, "nvGrpSpPr")
    _e(nv_group, P_NS, "cNvPr", id="1", name="")
    _e(nv_group, P_NS, "cNvGrpSpPr")
    _e(nv_group, P_NS, "nvPr")
    group_props = _e(tree, P_NS, "grpSpPr")
    xfrm = _e(group_props, A_NS, "xfrm")
    _e(xfrm, A_NS, "off", x="0", y="0")
    _e(xfrm, A_NS, "ext", cx="0", cy="0")
    _e(xfrm, A_NS, "chOff", x="0", y="0")
    _e(xfrm, A_NS, "chExt", cx="0", cy="0")
    return tree


def _empty_placeholder_shape(
    parent: ET.Element,
    shape_id: int,
    name: str,
    kind: str,
    index: int = 0,
    geometry: Optional[Mapping[str, int]] = None,
) -> ET.Element:
    shape = _e(parent, P_NS, "sp")
    nv = _e(shape, P_NS, "nvSpPr")
    _e(nv, P_NS, "cNvPr", id=str(shape_id), name=name)
    _e(nv, P_NS, "cNvSpPr")
    nv_pr = _e(nv, P_NS, "nvPr")
    ph = _e(nv_pr, P_NS, "ph", type=kind)
    if index:
        ph.set("idx", str(index))
    sp_pr = _e(shape, P_NS, "spPr")
    if geometry:
        xfrm = _e(sp_pr, A_NS, "xfrm")
        _e(xfrm, A_NS, "off", x=geometry["x"], y=geometry["y"])
        _e(xfrm, A_NS, "ext", cx=geometry["cx"], cy=geometry["cy"])
    tx_body = _e(shape, P_NS, "txBody")
    _e(tx_body, A_NS, "bodyPr")
    _e(tx_body, A_NS, "lstStyle")
    paragraph = _e(tx_body, A_NS, "p")
    _e(paragraph, A_NS, "endParaRPr")
    return shape


def _minimal_theme() -> bytes:
    # Empty typeface names intentionally leave font selection to the consumer;
    # no theme font family is imposed by generated slides.
    return _static_xml(r'''
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Neutral Office Theme">
  <a:themeElements>
    <a:clrScheme name="Neutral Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
      <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Inherited fonts">
      <a:majorFont><a:latin typeface=""/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface=""/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Neutral Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
        <a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
        <a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
  <a:objectDefaults/><a:extraClrSchemeLst/>
</a:theme>''')


def _minimal_master() -> bytes:
    root = ET.Element(_q(P_NS, "sldMaster"))
    common = _e(root, P_NS, "cSld")
    background = _e(common, P_NS, "bg")
    bg_pr = _e(background, P_NS, "bgPr")
    solid = _e(bg_pr, A_NS, "solidFill")
    _e(solid, A_NS, "schemeClr", val="bg1")
    _e(bg_pr, A_NS, "effectLst")
    tree = _group_tree(common)
    _empty_placeholder_shape(tree, 2, "Title Placeholder 1", "title", geometry={
        "x": 457200, "y": 274638, "cx": 11277600, "cy": 1143000,
    })
    _empty_placeholder_shape(tree, 3, "Content Placeholder 2", "body", 1, {
        "x": 457200, "y": 1600200, "cx": 11277600, "cy": 4400550,
    })
    _empty_placeholder_shape(tree, 4, "Date Placeholder 3", "dt", 10, {
        "x": 457200, "y": 6356350, "cx": 1828800, "cy": 228600,
    })
    _empty_placeholder_shape(tree, 5, "Footer Placeholder 4", "ftr", 11, {
        "x": 2743200, "y": 6356350, "cx": 6400800, "cy": 228600,
    })
    _empty_placeholder_shape(tree, 6, "Slide Number Placeholder 5", "sldNum", 12, {
        "x": 9906000, "y": 6356350, "cx": 1828800, "cy": 228600,
    })
    _e(root, P_NS, "clrMap", bg1="lt1", tx1="dk1", bg2="lt2", tx2="dk2",
         accent1="accent1", accent2="accent2", accent3="accent3", accent4="accent4",
         accent5="accent5", accent6="accent6", hlink="hlink", folHlink="folHlink")
    layout_list = _e(root, P_NS, "sldLayoutIdLst")
    for number in range(1, 4):
        relation = _e(layout_list, P_NS, "sldLayoutId", id=str(2147483648 + number))
        relation.set(_q(R_NS, "id"), "rId%d" % number)
    styles = _e(root, P_NS, "txStyles")
    title_style = _e(styles, P_NS, "titleStyle")
    title_level = _e(title_style, A_NS, "lvl1pPr", algn="l")
    _e(title_level, A_NS, "defRPr", sz="3200", b="1")
    body_style = _e(styles, P_NS, "bodyStyle")
    for level in range(1, 10):
        level_pr = _e(body_style, A_NS, "lvl%dpPr" % level,
                      marL=str(228600 + (level - 1) * 228600), indent="-228600")
        if level > 1:
            level_pr.set("indent", "-228600")
        _e(level_pr, A_NS, "buChar", char="•" if level % 2 else "–")
        _e(level_pr, A_NS, "defRPr", sz=str(max(1200, 2400 - (level - 1) * 200)))
    other_style = _e(styles, P_NS, "otherStyle")
    other_level = _e(other_style, A_NS, "lvl1pPr")
    _e(other_level, A_NS, "defRPr", sz="1800")
    return _xml_bytes(root)


def _minimal_layout(name: str, layout_type: str, which: str) -> bytes:
    root = ET.Element(_q(P_NS, "sldLayout"))
    root.set("type", layout_type)
    root.set("preserve", "1")
    common = _e(root, P_NS, "cSld", name=name)
    tree = _group_tree(common)
    title_kind = "ctrTitle" if which == "title" else "title"
    _empty_placeholder_shape(tree, 2, "Title 1", title_kind)
    if which == "title":
        _empty_placeholder_shape(tree, 3, "Subtitle 2", "subTitle", 1, {
            "x": 1524000, "y": 3429000, "cx": 9144000, "cy": 1600200,
        })
    elif which == "content":
        _empty_placeholder_shape(tree, 3, "Content Placeholder 2", "body", 1)
    else:
        _empty_placeholder_shape(tree, 3, "Left Content Placeholder 2", "body", 1, {
            "x": 457200, "y": 1600200, "cx": 5400000, "cy": 4400550,
        })
        _empty_placeholder_shape(tree, 4, "Right Content Placeholder 3", "body", 2, {
            "x": 6324600, "y": 1600200, "cx": 5400000, "cy": 4400550,
        })
    color_override = _e(root, P_NS, "clrMapOvr")
    _e(color_override, A_NS, "masterClrMapping")
    return _xml_bytes(root)


def _minimal_notes_master() -> bytes:
    root = ET.Element(_q(P_NS, "notesMaster"))
    common = _e(root, P_NS, "cSld")
    tree = _group_tree(common)
    _empty_placeholder_shape(tree, 2, "Slide Image Placeholder 1", "sldImg", 0, {
        "x": 1371600, "y": 685800, "cx": 5486400, "cy": 3086100,
    })
    _empty_placeholder_shape(tree, 3, "Notes Placeholder 2", "body", 1, {
        "x": 1371600, "y": 4114800, "cx": 5486400, "cy": 4114800,
    })
    _empty_placeholder_shape(tree, 4, "Slide Number Placeholder 3", "sldNum", 10, {
        "x": 6858000, "y": 8686800, "cx": 1371600, "cy": 228600,
    })
    _e(root, P_NS, "clrMap", bg1="lt1", tx1="dk1", bg2="lt2", tx2="dk2",
         accent1="accent1", accent2="accent2", accent3="accent3", accent4="accent4",
         accent5="accent5", accent6="accent6", hlink="hlink", folHlink="folHlink")
    notes_style = _e(root, P_NS, "notesStyle")
    level = _e(notes_style, A_NS, "lvl1pPr")
    _e(level, A_NS, "defRPr", sz="1200")
    return _xml_bytes(root)


def _content_types(overrides: Mapping[str, str], defaults: Optional[Mapping[str, str]] = None) -> bytes:
    root = ET.Element(_q(CT_NS, "Types"))
    default_values = {"rels": "application/vnd.openxmlformats-package.relationships+xml", "xml": "application/xml"}
    if defaults:
        default_values.update(defaults)
    for extension, content_type in default_values.items():
        _e(root, CT_NS, "Default", Extension=extension, ContentType=content_type)
    for part, content_type in overrides.items():
        _e(root, CT_NS, "Override", PartName="/" + part.lstrip("/"), ContentType=content_type)
    return _xml_bytes(root, CT_NS)


def _relationships_xml(relationships: Sequence[Tuple[str, str, str]]) -> bytes:
    root = ET.Element(_q(REL_NS, "Relationships"))
    for rel_id, rel_type, target in relationships:
        _e(root, REL_NS, "Relationship", Id=rel_id, Type=rel_type, Target=target)
    return _xml_bytes(root, REL_NS)


def _write_package(path: os.PathLike[str] | str, parts: Mapping[str, bytes],
                   infos: Optional[Mapping[str, zipfile.ZipInfo]] = None) -> None:
    destination = os.path.abspath(os.fspath(path))
    parent = os.path.dirname(destination)
    os.makedirs(parent, exist_ok=True)
    descriptor, temporary = tempfile.mkstemp(prefix=".ooxml-", suffix=".pptx", dir=parent)
    try:
        with os.fdopen(descriptor, "wb") as raw:
            with zipfile.ZipFile(raw, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
                for name, data in parts.items():
                    if infos and name in infos:
                        old = infos[name]
                        info = zipfile.ZipInfo(name, date_time=old.date_time)
                        info.compress_type = zipfile.ZIP_DEFLATED
                        info.external_attr = old.external_attr
                        info.comment = old.comment
                        info.extra = old.extra
                        archive.writestr(info, data)
                    else:
                        info = zipfile.ZipInfo(name, date_time=(2000, 1, 1, 0, 0, 0))
                        info.compress_type = zipfile.ZIP_DEFLATED
                        info.external_attr = 0o600 << 16
                        archive.writestr(info, data)
        os.replace(temporary, destination)
    except Exception:
        try:
            os.unlink(temporary)
        except OSError:
            pass
        raise


def minimal_base(path: os.PathLike[str] | str) -> Dict[str, Any]:
    """Create an editable, XML-only 16:9 PPTX with three useful layouts.

    The initial title slide makes the package convenient as a standalone test
    fixture.  :func:`build_deck` replaces that slide in the presentation list.
    """
    overrides = {
        "ppt/presentation.xml": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
        "ppt/slideMasters/slideMaster1.xml": "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
        "ppt/slideLayouts/slideLayout1.xml": "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
        "ppt/slideLayouts/slideLayout2.xml": "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
        "ppt/slideLayouts/slideLayout3.xml": "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
        "ppt/notesMasters/notesMaster1.xml": "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
        "ppt/theme/theme1.xml": "application/vnd.openxmlformats-officedocument.theme+xml",
        "ppt/slides/slide1.xml": SLIDE_CONTENT_TYPE,
        "docProps/core.xml": "application/vnd.openxmlformats-package.core-properties+xml",
        "docProps/app.xml": "application/vnd.openxmlformats-officedocument.extended-properties+xml",
    }
    presentation = _static_xml(r'''
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:notesMasterIdLst><p:notesMasterId id="2147483649" r:id="rId2"/></p:notesMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId3"/></p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000" type="screen16x9"/><p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>''')
    initial_slide = _static_xml(r'''
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Presentation</a:t></a:r><a:endParaRPr/></a:p></p:txBody></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="3" name="Subtitle 2"/><p:cNvSpPr/><p:nvPr><p:ph type="subTitle" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Editable 16:9 presentation</a:t></a:r><a:endParaRPr/></a:p></p:txBody></p:sp>
  </p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>''')
    parts = {
        "[Content_Types].xml": _content_types(overrides),
        "_rels/.rels": _relationships_xml([
            ("rId1", OFFICE_DOCUMENT_REL, "ppt/presentation.xml"),
            ("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"),
            ("rId3", R_NS + "/extended-properties", "docProps/app.xml"),
        ]),
        "docProps/core.xml": _static_xml(r'''
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Presentation</dc:title><dc:creator>OOXML standard-library engine</dc:creator><cp:lastModifiedBy>OOXML standard-library engine</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2000-01-01T00:00:00Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2000-01-01T00:00:00Z</dcterms:modified></cp:coreProperties>'''),
        "docProps/app.xml": _static_xml(r'''
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>OOXML standard-library engine</Application><PresentationFormat>Widescreen</PresentationFormat><Slides>1</Slides><Notes>0</Notes><HiddenSlides>0</HiddenSlides><ScaleCrop>false</ScaleCrop><Company></Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>'''),
        "ppt/presentation.xml": presentation,
        "ppt/_rels/presentation.xml.rels": _relationships_xml([
            ("rId1", MASTER_REL, "slideMasters/slideMaster1.xml"),
            ("rId2", NOTES_MASTER_REL, "notesMasters/notesMaster1.xml"),
            ("rId3", SLIDE_REL, "slides/slide1.xml"),
        ]),
        "ppt/slideMasters/slideMaster1.xml": _minimal_master(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _relationships_xml([
            ("rId1", LAYOUT_REL, "../slideLayouts/slideLayout1.xml"),
            ("rId2", LAYOUT_REL, "../slideLayouts/slideLayout2.xml"),
            ("rId3", LAYOUT_REL, "../slideLayouts/slideLayout3.xml"),
            ("rId4", THEME_REL, "../theme/theme1.xml"),
        ]),
        "ppt/slideLayouts/slideLayout1.xml": _minimal_layout("Title Slide", "title", "title"),
        "ppt/slideLayouts/slideLayout2.xml": _minimal_layout("Title and Content", "obj", "content"),
        "ppt/slideLayouts/slideLayout3.xml": _minimal_layout("Two Content", "twoObj", "two"),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _relationships_xml([
            ("rId1", MASTER_REL, "../slideMasters/slideMaster1.xml"),
        ]),
        "ppt/slideLayouts/_rels/slideLayout2.xml.rels": _relationships_xml([
            ("rId1", MASTER_REL, "../slideMasters/slideMaster1.xml"),
        ]),
        "ppt/slideLayouts/_rels/slideLayout3.xml.rels": _relationships_xml([
            ("rId1", MASTER_REL, "../slideMasters/slideMaster1.xml"),
        ]),
        "ppt/notesMasters/notesMaster1.xml": _minimal_notes_master(),
        "ppt/notesMasters/_rels/notesMaster1.xml.rels": _relationships_xml([
            ("rId1", THEME_REL, "../theme/theme1.xml"),
        ]),
        "ppt/theme/theme1.xml": _minimal_theme(),
        "ppt/slides/slide1.xml": initial_slide,
        "ppt/slides/_rels/slide1.xml.rels": _relationships_xml([
            ("rId1", LAYOUT_REL, "../slideLayouts/slideLayout1.xml"),
        ]),
    }
    _write_package(path, parts)
    return {"path": os.path.abspath(os.fspath(path)), "slide_width": DEFAULT_SLIDE_WIDTH,
            "slide_height": DEFAULT_SLIDE_HEIGHT, "slides": 1}


def _safe_geometry(slide_width: int, slide_height: int, kind: str) -> Dict[str, int]:
    if kind == "title":
        return {"x": int(slide_width * 0.05), "y": int(slide_height * 0.04),
                "cx": int(slide_width * 0.90), "cy": int(slide_height * 0.13)}
    if kind == "body_left":
        return {"x": int(slide_width * 0.05), "y": int(slide_height * 0.22),
                "cx": int(slide_width * 0.42), "cy": int(slide_height * 0.64)}
    if kind == "image_right":
        return {"x": int(slide_width * 0.52), "y": int(slide_height * 0.22),
                "cx": int(slide_width * 0.43), "cy": int(slide_height * 0.64)}
    return {"x": int(slide_width * 0.05), "y": int(slide_height * 0.22),
            "cx": int(slide_width * 0.90), "cy": int(slide_height * 0.64)}


def _valid_geometry(geometry: Optional[Mapping[str, Any]]) -> bool:
    if not geometry:
        return False
    try:
        return all(geometry.get(key) is not None for key in ("x", "y", "cx", "cy")) and int(geometry["cx"]) > 0 and int(geometry["cy"]) > 0
    except (TypeError, ValueError):
        return False


def _geometry(geometry: Mapping[str, Any]) -> Dict[str, int]:
    return {key: int(geometry[key]) for key in ("x", "y", "cx", "cy")}


def _select_placeholder(layout: Mapping[str, Any], kinds: Sequence[str], occurrence: int = 0,
                        exclude: Optional[set] = None) -> Optional[Dict[str, Any]]:
    excluded = exclude or set()
    matches = []
    for ph in layout.get("placeholders", []):
        if ph.get("idx") in excluded:
            continue
        if ph.get("type") in kinds:
            matches.append(ph)
    if occurrence < len(matches):
        return dict(matches[occurrence])
    return None


def _layout_type(parts: Mapping[str, bytes], layout_part: str) -> str:
    try:
        return _parse_xml(parts, layout_part).get("type", "")
    except ValueError:
        return ""


def _is_two_content(layout: Mapping[str, Any], parts: Mapping[str, bytes]) -> bool:
    name = layout.get("name", "").casefold()
    layout_type = _layout_type(parts, layout["part"]).casefold()
    if layout_type in ("twoobj", "twocoltx") or "two" in name or "两栏" in name or "双栏" in name:
        return True
    body = [p for p in layout.get("placeholders", []) if p.get("type") in ("body", "obj")]
    return len(body) >= 2


def _choose_layout(layouts: Sequence[Mapping[str, Any]], parts: Mapping[str, bytes], page: Mapping[str, Any],
                   position: int, has_visual: bool, errors: List[Dict[str, Any]]) -> Mapping[str, Any]:
    requested = page.get("layout")
    if requested is not None:
        selected = None
        if isinstance(requested, int) and not isinstance(requested, bool):
            selected = next((layout for layout in layouts if layout.get("index") == requested), None)
        else:
            text = os.fspath(requested) if isinstance(requested, os.PathLike) else str(requested)
            folded = text.casefold()
            selected = next((layout for layout in layouts if layout.get("part", "").casefold() == folded), None)
            if selected is None:
                selected = next((layout for layout in layouts if layout.get("name", "").casefold() == folded), None)
        if selected is not None:
            return selected
        errors.append({"page_id": page.get("id"), "stage": "layout",
                       "message": "Requested layout %r was not found; using an inferred layout" % (requested,)})
    if has_visual:
        for layout in layouts:
            if _is_two_content(layout, parts):
                return layout
    role = str(page.get("role", "")).casefold()
    if role in ("title", "cover", "title_slide", "titleslide") or (position == 0 and role == "opening"):
        for layout in layouts:
            if _layout_type(parts, layout["part"]) == "title" or "title slide" in layout.get("name", "").casefold():
                return layout
    # Prefer the ordinary title-and-content layout over unrelated specialized
    # layouts.  A body/object placeholder is more important than the name.
    for layout in layouts:
        name = layout.get("name", "").casefold()
        if ("title and content" in name or "title + content" in name or "标题和内容" in name) and _select_placeholder(layout, ("body", "obj")):
            return layout
    for layout in layouts:
        if _select_placeholder(layout, ("title", "ctrTitle")) and _select_placeholder(layout, ("body", "obj")):
            return layout
    if layouts:
        return layouts[0]
    raise ValueError("The base presentation has no usable slide layouts")


def _layout_master(parts: Mapping[str, bytes], layout_part: str) -> Tuple[Optional[str], Optional[ET.Element]]:
    for relationship in _relationship_list(parts, layout_part):
        if relationship.get("Type") == MASTER_REL and relationship.get("TargetMode") != "External":
            part = _resolve_target(layout_part, relationship["Target"])
            if part in parts:
                return part, _parse_xml(parts, part)
    return None, None


def _font_size_from_shape(shape: Optional[ET.Element]) -> Optional[int]:
    if shape is None:
        return None
    candidates = [
        "p:txBody/a:lstStyle/a:lvl1pPr/a:defRPr",
        "p:txBody/a:p/a:pPr/a:defRPr",
        "p:txBody/a:p/a:r/a:rPr",
        "p:txBody/a:p/a:endParaRPr",
    ]
    for path in candidates:
        node = shape.find(path, {"p": P_NS, "a": A_NS})
        if node is not None and node.get("sz"):
            try:
                size = int(node.get("sz", ""))
                if size > 0:
                    return size
            except ValueError:
                pass
    return None


def _inherited_font_size(parts: Mapping[str, bytes], presentation: ET.Element, layout_part: str,
                         ph: Mapping[str, Any], title: bool) -> int:
    layout_root = _parse_xml(parts, layout_part)
    index, kind = _ph_kind_from_mapping(ph)
    layout_shape = None
    for shape in _layout_shapes(layout_root):
        candidate_index, candidate_kind = _ph_kind(_placeholder(shape))
        if candidate_index == index and (candidate_kind == kind or index != 0):
            layout_shape = shape
            break
    size = _font_size_from_shape(layout_shape)
    if size:
        return size
    _, master_root = _layout_master(parts, layout_part)
    master_shape = _matching_master_placeholder(master_root, index, kind)
    size = _font_size_from_shape(master_shape)
    if size:
        return size
    if master_root is not None:
        style_name = "titleStyle" if title else ("otherStyle" if kind == "subTitle" else "bodyStyle")
        style = master_root.find("p:txStyles/p:" + style_name, {"p": P_NS})
        if style is not None:
            default = style.find("a:lvl1pPr/a:defRPr", {"a": A_NS})
            if default is not None:
                try:
                    size = int(default.get("sz", ""))
                    if size > 0:
                        return size
                except ValueError:
                    pass
    default_style = presentation.find("p:defaultTextStyle/a:lvl1pPr/a:defRPr", {"a": A_NS, "p": P_NS})
    if default_style is not None:
        try:
            size = int(default_style.get("sz", ""))
            if size > 0:
                return size
        except ValueError:
            pass
    return 3200 if title else 2400


def _ph_kind_from_mapping(ph: Mapping[str, Any]) -> Tuple[int, str]:
    try:
        index = int(ph.get("idx", 0))
    except (TypeError, ValueError):
        index = 0
    return index, str(ph.get("type", "body"))


def _character_weight(character: str) -> float:
    if not character:
        return 0.0
    if unicodedata.combining(character):
        return 0.0
    if character == "\t":
        return 1.12
    if character.isspace():
        return 0.28
    if unicodedata.east_asian_width(character) in ("W", "F"):
        return 1.0
    if unicodedata.east_asian_width(character) == "A":
        return 0.72
    category = unicodedata.category(character)
    if category.startswith("P"):
        return 0.34
    if category.startswith("S"):
        return 0.66
    if character.isupper():
        return 0.64
    if character.isdigit():
        return 0.56
    return 0.51


def _text_units(text: str) -> float:
    return sum(_character_weight(character) for character in text)


def _wrapped_line_count(text: str, width_points: float, font_points: float) -> int:
    """A concise Unicode-aware word/CJK wrapping estimate, not a renderer."""
    if width_points <= 0:
        return max(1, len(text))
    total_lines = 0
    logical_lines = text.split("\n") or [""]
    for logical in logical_lines:
        if not logical:
            total_lines += 1
            continue
        tokens = re.findall(r"[A-Za-z0-9]+(?:[._/:'+-][A-Za-z0-9]+)*|\s+|.", logical, re.UNICODE)
        lines = 1
        current = 0.0
        for token in tokens:
            token_width = _text_units(token) * font_points
            if token.isspace() and current == 0:
                continue
            if current + token_width <= width_points:
                current += token_width
                continue
            if current > 0:
                lines += 1
                current = 0.0
            if token.isspace():
                continue
            # Break an overlong URL/word or a wide CJK token by character.
            for character in token:
                char_width = _character_weight(character) * font_points
                if current and current + char_width > width_points:
                    lines += 1
                    current = 0.0
                current += char_width
        total_lines += lines
    return max(1, total_lines)


def _estimate_fit(paragraphs: Sequence[str], geometry: Mapping[str, int], font_hundredths: int,
                  body: bool = True) -> Dict[str, float]:
    font_points = font_hundredths / 100.0
    # DrawingML's default text-body insets are 0.1in left/right and 0.05in
    # top/bottom.  A small bullet allowance avoids optimistic content estimates.
    available_width = geometry["cx"] / EMU_PER_POINT - 14.4
    available_height = geometry["cy"] / EMU_PER_POINT - 7.2
    if body:
        available_width -= 18.0
    available_width = max(1.0, available_width)
    available_height = max(1.0, available_height)
    lines = [_wrapped_line_count(text, available_width, font_points) for text in (paragraphs or [""])]
    required = sum(count * font_points * 1.20 for count in lines)
    required += max(0, len(lines) - 1) * font_points * 0.30
    return {"required_height": required, "available_height": available_height,
            "lines": sum(lines), "available_width": available_width}


def _set_run_text(paragraph: ET.Element, text: str, font_hundredths: Optional[int] = None,
                  color: Optional[str] = None) -> None:
    lines = text.split("\n")
    for line_number, line in enumerate(lines):
        if line_number:
            br = _e(paragraph, A_NS, "br")
            if font_hundredths or color:
                rpr = _e(br, A_NS, "rPr")
                if font_hundredths:
                    rpr.set("sz", str(font_hundredths))
        run = _e(paragraph, A_NS, "r")
        if font_hundredths or color:
            rpr = _e(run, A_NS, "rPr")
            if font_hundredths:
                rpr.set("sz", str(font_hundredths))
            if color:
                fill = _e(rpr, A_NS, "solidFill")
                _e(fill, A_NS, "srgbClr", val=color)
        text_node = _e(run, A_NS, "t")
        if line[:1].isspace() or line[-1:].isspace() or "  " in line:
            text_node.set(_q(XML_NS, "space"), "preserve")
        text_node.text = line
    end = _e(paragraph, A_NS, "endParaRPr")
    if font_hundredths:
        end.set("sz", str(font_hundredths))


def _text_shape(parent: ET.Element, shape_id: int, name: str, paragraphs: Sequence[str],
                ph: Optional[Mapping[str, Any]] = None, geometry: Optional[Mapping[str, int]] = None,
                font_hundredths: Optional[int] = None, color: Optional[str] = None,
                align: Optional[str] = None) -> ET.Element:
    shape = _e(parent, P_NS, "sp")
    nv = _e(shape, P_NS, "nvSpPr")
    _e(nv, P_NS, "cNvPr", id=str(shape_id), name=name)
    _e(nv, P_NS, "cNvSpPr")
    nv_pr = _e(nv, P_NS, "nvPr")
    if ph is not None:
        index, kind = _ph_kind_from_mapping(ph)
        attributes = {"type": kind}
        if index:
            attributes["idx"] = str(index)
        _e(nv_pr, P_NS, "ph", **attributes)
    sp_pr = _e(shape, P_NS, "spPr")
    if geometry is not None:
        xfrm = _e(sp_pr, A_NS, "xfrm")
        _e(xfrm, A_NS, "off", x=geometry["x"], y=geometry["y"])
        _e(xfrm, A_NS, "ext", cx=geometry["cx"], cy=geometry["cy"])
        preset = _e(sp_pr, A_NS, "prstGeom", prst="rect")
        _e(preset, A_NS, "avLst")
    tx_body = _e(shape, P_NS, "txBody")
    _e(tx_body, A_NS, "bodyPr")
    _e(tx_body, A_NS, "lstStyle")
    for text in (list(paragraphs) if paragraphs else [""]):
        paragraph = _e(tx_body, A_NS, "p")
        if align:
            _e(paragraph, A_NS, "pPr", algn=align)
        _set_run_text(paragraph, str(text), font_hundredths, color)
    return shape


def _image_size(data: bytes) -> Tuple[str, int, int]:
    if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n" and data[12:16] == b"IHDR":
        width, height = struct.unpack(">II", data[16:24])
        if width <= 0 or height <= 0:
            raise ValueError("PNG has zero dimensions")
        return "png", width, height
    if len(data) >= 4 and data[:2] == b"\xff\xd8":
        offset = 2
        sof_markers = {0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                       0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF}
        while offset + 3 < len(data):
            while offset < len(data) and data[offset] != 0xFF:
                offset += 1
            while offset < len(data) and data[offset] == 0xFF:
                offset += 1
            if offset >= len(data):
                break
            marker = data[offset]
            offset += 1
            if marker in (0xD8, 0xD9) or 0xD0 <= marker <= 0xD7 or marker == 0x01:
                continue
            if offset + 2 > len(data):
                break
            segment_length = struct.unpack(">H", data[offset:offset + 2])[0]
            if segment_length < 2 or offset + segment_length > len(data):
                raise ValueError("Malformed JPEG segment")
            if marker in sof_markers:
                if segment_length < 7:
                    raise ValueError("Malformed JPEG frame header")
                height, width = struct.unpack(">HH", data[offset + 3:offset + 7])
                if width <= 0 or height <= 0:
                    raise ValueError("JPEG has zero dimensions")
                return "jpg", width, height
            if marker == 0xDA:
                break
            offset += segment_length
        raise ValueError("JPEG dimensions were not found")
    raise ValueError("Only PNG and JPEG images are supported")


def _picture(parent: ET.Element, shape_id: int, name: str, rel_id: str,
             geometry: Mapping[str, int], ph: Optional[Mapping[str, Any]] = None) -> ET.Element:
    picture = _e(parent, P_NS, "pic")
    nv = _e(picture, P_NS, "nvPicPr")
    _e(nv, P_NS, "cNvPr", id=str(shape_id), name=name)
    picture_props = _e(nv, P_NS, "cNvPicPr")
    _e(picture_props, A_NS, "picLocks", noChangeAspect="1")
    nv_pr = _e(nv, P_NS, "nvPr")
    if ph is not None:
        index, kind = _ph_kind_from_mapping(ph)
        attributes = {"type": kind}
        if index:
            attributes["idx"] = str(index)
        _e(nv_pr, P_NS, "ph", **attributes)
    blip_fill = _e(picture, P_NS, "blipFill")
    blip = _e(blip_fill, A_NS, "blip")
    blip.set(_q(R_NS, "embed"), rel_id)
    stretch = _e(blip_fill, A_NS, "stretch")
    _e(stretch, A_NS, "fillRect")
    sp_pr = _e(picture, P_NS, "spPr")
    xfrm = _e(sp_pr, A_NS, "xfrm")
    _e(xfrm, A_NS, "off", x=geometry["x"], y=geometry["y"])
    _e(xfrm, A_NS, "ext", cx=geometry["cx"], cy=geometry["cy"])
    preset = _e(sp_pr, A_NS, "prstGeom", prst="rect")
    _e(preset, A_NS, "avLst")
    return picture


def _fit_image(frame: Mapping[str, int], width: int, height: int) -> Dict[str, int]:
    scale = min(frame["cx"] / float(width), frame["cy"] / float(height))
    cx = max(1, min(frame["cx"], int(round(width * scale))))
    cy = max(1, min(frame["cy"], int(round(height * scale))))
    return {"x": int(frame["x"] + (frame["cx"] - cx) / 2),
            "y": int(frame["y"] + (frame["cy"] - cy) / 2), "cx": cx, "cy": cy}


def _notes_slide(notes: str) -> bytes:
    root = ET.Element(_q(P_NS, "notes"))
    common = _e(root, P_NS, "cSld")
    tree = _group_tree(common)
    # The slide image placeholder makes this a conventional notesSlide, while
    # the body stores speaker notes rather than a text extraction side channel.
    shape = _e(tree, P_NS, "sp")
    nv = _e(shape, P_NS, "nvSpPr")
    _e(nv, P_NS, "cNvPr", id="2", name="Slide Image Placeholder 1")
    _e(nv, P_NS, "cNvSpPr")
    nv_pr = _e(nv, P_NS, "nvPr")
    _e(nv_pr, P_NS, "ph", type="sldImg")
    _e(shape, P_NS, "spPr")
    lines = str(notes or "").split("\n")
    _text_shape(tree, 3, "Notes Placeholder 2", lines, ph={"type": "body", "idx": 1})
    _e(root, P_NS, "clrMapOvr")
    color_override = root.find("p:clrMapOvr", {"p": P_NS})
    _e(color_override, A_NS, "masterClrMapping")
    return _xml_bytes(root)


def _source_label(item: Any) -> str:
    if item is None:
        return ""
    if isinstance(item, str):
        return item.strip()
    if isinstance(item, Mapping):
        for key in ("citation", "source", "label", "reference"):
            value = item.get(key)
            if value:
                return str(value).strip()
        title = str(item.get("title", "")).strip()
        authors = item.get("authors", item.get("author", ""))
        if isinstance(authors, (list, tuple)):
            authors = ", ".join(str(value) for value in authors)
        year = str(item.get("year", "")).strip()
        prefix = ", ".join(value for value in (str(authors).strip(), year) if value)
        label = ""
        if prefix and title:
            label = prefix + ". " + title
        else:
            label = title or prefix
        locator = str(item.get("doi") or item.get("url") or item.get("id") or "").strip()
        if locator:
            label = (label + ". " if label else "") + locator
        if label:
            return label
        for key in ("text", "quote", "evidence"):
            if item.get(key):
                return str(item[key]).strip()
    return str(item).strip()


def _footer_text(page: Mapping[str, Any]) -> str:
    labels = []
    evidence = page.get("evidence", [])
    if isinstance(evidence, (str, Mapping)):
        evidence = [evidence]
    if isinstance(evidence, Iterable):
        for item in evidence:
            label = _source_label(item)
            if isinstance(item, Mapping) and item.get("source"):
                label = posixpath.basename(str(item.get("source")))
            if isinstance(item, Mapping):
                locators = []
                for key in ("page", "slide", "figure", "table", "section", "row"):
                    if item.get(key) is not None:
                        locators.append("%s %s" % (key, item[key]))
                if locators:
                    label = (label + " " if label else "") + "(" + "; ".join(locators) + ")"
            if label and label not in labels:
                labels.append(label)
    visual = page.get("visual")
    if isinstance(visual, Mapping):
        for key in ("citation", "source"):
            label = _source_label(visual.get(key))
            if key == "source" and visual.get(key):
                label = posixpath.basename(str(visual.get(key)))
            locators = []
            for locator in ("page", "slide", "figure", "table", "section"):
                if visual.get(locator) is not None:
                    locators.append("%s %s" % (locator, visual[locator]))
            if locators:
                label = (label + " " if label else "") + "(" + "; ".join(locators) + ")"
            if label and label not in labels:
                labels.append(label)
    return "Sources: " + " | ".join(labels) if labels else ""


def _next_part_number(names: Iterable[str], pattern: str) -> int:
    highest = 0
    regex = re.compile(pattern, re.IGNORECASE)
    for name in names:
        match = regex.fullmatch(name)
        if match:
            highest = max(highest, int(match.group(1)))
    return highest + 1


def _new_relationship(root: ET.Element, rel_id: str, rel_type: str, target: str) -> ET.Element:
    return _e(root, REL_NS, "Relationship", Id=rel_id, Type=rel_type, Target=target)


def _next_rid(used: set) -> str:
    highest = 0
    for value in used:
        match = re.fullmatch(r"rId(\d+)", value or "")
        if match:
            highest = max(highest, int(match.group(1)))
    candidate = highest + 1
    while "rId%d" % candidate in used:
        candidate += 1
    return "rId%d" % candidate


def _ensure_override(content_types: ET.Element, part: str, content_type: str) -> None:
    part_name = "/" + part.lstrip("/")
    for override in content_types.findall(_q(CT_NS, "Override")):
        if override.get("PartName") == part_name:
            override.set("ContentType", content_type)
            return
    _e(content_types, CT_NS, "Override", PartName=part_name, ContentType=content_type)


def _ensure_media_type(content_types: ET.Element, part: str, extension: str, content_type: str) -> None:
    for default in content_types.findall(_q(CT_NS, "Default")):
        if default.get("Extension", "").casefold() == extension.casefold():
            if default.get("ContentType") != content_type:
                _ensure_override(content_types, part, content_type)
            return
    _e(content_types, CT_NS, "Default", Extension=extension, ContentType=content_type)


def _notes_master_part(parts: Mapping[str, bytes], presentation_part: str,
                       presentation: ET.Element) -> Optional[str]:
    relationships = _relationship_by_id(parts, presentation_part)
    notes_list = presentation.find("p:notesMasterIdLst", {"p": P_NS})
    if notes_list is not None:
        for item in notes_list:
            rel = relationships.get(item.get(_q(R_NS, "id"), ""))
            if rel and rel.get("Type") == NOTES_MASTER_REL and rel.get("TargetMode") != "External":
                part = _resolve_target(presentation_part, rel["Target"])
                if part in parts:
                    return part
    for rel in relationships.values():
        if rel.get("Type") == NOTES_MASTER_REL and rel.get("TargetMode") != "External":
            part = _resolve_target(presentation_part, rel["Target"])
            if part in parts:
                return part
    return None


def _update_app_properties(parts: Dict[str, bytes], slide_count: int) -> None:
    name = "docProps/app.xml"
    if name not in parts:
        return
    try:
        root = ET.fromstring(parts[name])
    except ET.ParseError:
        return
    namespace = root.tag[1:].split("}", 1)[0] if root.tag.startswith("{") else ""
    for local, value in (("Slides", slide_count), ("Notes", slide_count)):
        tag = _q(namespace, local) if namespace else local
        node = root.find(tag)
        if node is not None:
            node.text = str(value)
    if namespace:
        ET.register_namespace("", namespace)
    ET.register_namespace("vt", "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes")
    parts[name] = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(root, encoding="utf-8") + b"\n"


def _edit_failure(errors: List[Dict[str, Any]], page_id: Any, slide: int,
                  stage: str, message: str, **details: Any) -> None:
    """Abort a hybrid edit without writing a partially edited presentation."""
    entry = {"page_id": page_id, "slide": slide, "stage": stage, "message": message}
    entry.update(details)
    errors.append(entry)
    error = ValueError("Slide %d %s error: %s" % (slide, stage, message))
    # Callers that need structured diagnostics can inspect this attribute; the
    # long-standing report-based error API remains unchanged for normal pages.
    error.errors = [dict(item) for item in errors]
    raise error


def _edit_replacements(page: Mapping[str, Any], errors: List[Dict[str, Any]],
                       page_id: Any, position: int) -> List[Tuple[str, str]]:
    raw = page.get("replacements", [])
    if raw is None:
        return []
    if isinstance(raw, (str, bytes, Mapping)) or not isinstance(raw, Sequence):
        _edit_failure(errors, page_id, position + 1, "replacement",
                      "replacements must be a list of {old, new} mappings")
    result: List[Tuple[str, str]] = []
    for index, item in enumerate(raw):
        if not isinstance(item, Mapping) or "old" not in item or "new" not in item:
            _edit_failure(errors, page_id, position + 1, "replacement",
                          "replacement %d must contain old and new strings" % index,
                          replacement=index)
        old, new = item["old"], item["new"]
        if not isinstance(old, str) or not isinstance(new, str) or not old:
            _edit_failure(errors, page_id, position + 1, "replacement",
                          "replacement %d requires a non-empty string old and a string new" % index,
                          replacement=index)
        result.append((old, new))
    return result


def _text_scopes(root: ET.Element) -> List[List[ET.Element]]:
    """Return independent a:p scopes, plus rare a:t nodes outside paragraphs."""
    scopes: List[List[ET.Element]] = []
    covered = set()
    for paragraph in root.iter(_q(A_NS, "p")):
        nodes = [node for node in paragraph.iter() if node.tag == _q(A_NS, "t")]
        if nodes:
            scopes.append(nodes)
            covered.update(id(node) for node in nodes)
    for node in root.iter(_q(A_NS, "t")):
        if id(node) not in covered:
            scopes.append([node])
    return scopes


def _replace_text_once(root: ET.Element, old: str, new: str) -> Tuple[str, int]:
    """Replace one occurrence, returning (status, occurrence_count).

    Matching is scoped to each paragraph's concatenated a:t values.  Breaks,
    tabs and paragraph boundaries are deliberately not searchable characters.
    """
    matches = []
    for scope_index, nodes in enumerate(_text_scopes(root)):
        texts = [node.text or "" for node in nodes]
        joined = "".join(texts)
        start = 0
        while True:
            index = joined.find(old, start)
            if index < 0:
                break
            matches.append((scope_index, nodes, texts, joined, index))
            # Overlapping matches are ambiguous too (e.g. aa in aaa).
            start = index + 1
    if not matches:
        return "missing", 0
    if len(matches) != 1:
        return "ambiguous", len(matches)

    _, nodes, texts, joined, index = matches[0]
    end = index + len(old)
    offsets = []
    offset = 0
    for text in texts:
        offsets.append(offset)
        offset += len(text)
    first = next(i for i, text in enumerate(texts)
                 if offsets[i] <= index < offsets[i] + len(text))
    last = next(i for i, text in enumerate(texts)
                if offsets[i] <= end - 1 < offsets[i] + len(text))
    if first == last:
        local = index - offsets[first]
        nodes[first].text = texts[first][:local] + new + texts[first][local + len(old):]
    else:
        prefix = texts[first][:index - offsets[first]]
        suffix = texts[last][end - offsets[last]:]
        nodes[first].text = prefix + new
        for affected in range(first + 1, last):
            nodes[affected].text = ""
        nodes[last].text = suffix
    return "ok", 1


def _xml_with_blank_text(data: bytes) -> bytes:
    """Canonical-enough structural comparison with only a:t values blanked."""
    root = ET.fromstring(data)
    for node in root.iter(_q(A_NS, "t")):
        node.text = ""
    return ET.tostring(root, encoding="utf-8", short_empty_elements=True)


def _numbered_clone_part(parts: Mapping[str, bytes], source_part: str, stem: str,
                         start: int = 1) -> Tuple[str, int]:
    """Allocate beside the source so unchanged relative rels remain valid."""
    directory = posixpath.dirname(source_part)
    extension = posixpath.splitext(source_part)[1] or ".xml"
    prefix = posixpath.join(directory, stem)
    number = max(start, _next_part_number(parts, re.escape(prefix) + r"(\d+)" + re.escape(extension)))
    while True:
        candidate = "%s%d%s" % (prefix, number, extension)
        if candidate not in parts:
            return candidate, number + 1
        number += 1


def _retarget_relationship(data: Optional[bytes], source_owner: str, clone_owner: str,
                           rel_type: str, old_target: str, new_target: str,
                           add_if_missing: bool = False) -> Tuple[Optional[bytes], bool]:
    """Change one required internal target, preserving every other relationship."""
    if data is None and not add_if_missing:
        return data, False
    root = ET.fromstring(data) if data is not None else ET.Element(_q(REL_NS, "Relationships"))
    found = False
    for relationship in list(root):
        if relationship.tag != _q(REL_NS, "Relationship"):
            continue
        if relationship.get("Type") != rel_type or relationship.get("TargetMode") == "External":
            continue
        target = _resolve_target(source_owner, relationship.get("Target", ""))
        if target == old_target:
            relationship.set("Target", _relative_target(clone_owner, new_target))
            found = True
            break
    if not found and add_if_missing:
        used = {relationship.get("Id", "") for relationship in list(root)}
        _new_relationship(root, _next_rid(used), rel_type, _relative_target(clone_owner, new_target))
        found = True
    if found:
        return _xml_bytes(root, REL_NS), True
    return data, False


def _notes_body_shapes(root: ET.Element) -> List[ET.Element]:
    shapes = _text_shapes(root)
    body = []
    for shape in shapes:
        ph = _placeholder(shape)
        if ph is not None and _ph_kind(ph)[1] == "body":
            body.append(shape)
    if body:
        return body
    fallback = []
    for shape in shapes:
        ph = _placeholder(shape)
        kind = _ph_kind(ph)[1] if ph is not None else "body"
        if kind not in ("sldNum", "sldImg", "dt", "ftr", "hdr"):
            fallback.append(shape)
    return fallback


def _notes_text_events(shape: ET.Element) -> List[Tuple[str, Any]]:
    events: List[Tuple[str, Any]] = []
    paragraphs = shape.findall(".//a:p", {"a": A_NS})
    for paragraph_index, paragraph in enumerate(paragraphs):
        if paragraph_index:
            events.append(("fixed", "\n"))
        for node in paragraph.iter():
            if node.tag == _q(A_NS, "t"):
                events.append(("text", node))
            elif node.tag == _q(A_NS, "br"):
                events.append(("fixed", "\n"))
            elif node.tag == _q(A_NS, "tab"):
                events.append(("fixed", "\t"))
    return events


def _notes_assignment(events: Sequence[Tuple[str, Any]], target: str) -> Optional[Dict[ET.Element, str]]:
    """Fit target around fixed note breaks without changing non-text XML."""
    plan: Dict[ET.Element, str] = {}
    position = 0
    last_text: Optional[ET.Element] = None
    for kind, value in events:
        if kind == "text":
            last_text = value
            continue
        fixed = value
        if last_text is None:
            if target[position:position + len(fixed)] != fixed:
                return None
            position += len(fixed)
            continue
        index = target.find(fixed, position)
        if index < 0:
            return None
        plan[last_text] = target[position:index]
        position = index + len(fixed)
        last_text = None
    if last_text is not None:
        plan[last_text] = target[position:]
        position = len(target)
    if position != len(target):
        return None
    return plan


def _replace_notes_body(root: ET.Element, target: str) -> bool:
    """Change a:t values only, returning False if structure cannot represent target."""
    shapes = _notes_body_shapes(root)
    original = [(node, node.text) for shape in shapes
                for node in shape.iter() if node.tag == _q(A_NS, "t")]
    for selected in shapes:
        plan = _notes_assignment(_notes_text_events(selected), target)
        if plan is None:
            continue
        for node, _ in original:
            node.text = ""
        for node, text in plan.items():
            node.text = text
        if _notes_text(root) == target:
            return True
        for node, text in original:
            node.text = text
    for node, text in original:
        node.text = text
    return False


def build_deck(base_path_or_none: Optional[os.PathLike[str] | str], pages: Sequence[Mapping[str, Any]],
               visual_paths: Optional[Mapping[Any, os.PathLike[str] | str]], out_path: os.PathLike[str] | str,
               work_dir: Optional[os.PathLike[str] | str] = None) -> Dict[str, Any]:
    """Build a presentation from page dictionaries using only the stdlib.

    Pages without ``edit_mode`` use the generated-placeholder path below.  A
    page with ``edit_mode='preserve'`` and a one-based ``source_slide`` exposes
    that original slide part (and therefore its original rels/notes) directly.
    ``edit_mode='surgical'`` instead clones the slide beside its source and
    changes only requested a:t values.  Replacements are exact, non-empty
    strings, matched uniquely within each source slide's a:p/concatenated-a:t
    scope; paragraph boundaries, a:br and a:tab are not searchable separators.
    A match wholly in one run edits that run, while a cross-run match keeps the
    prefix/suffix and unaffected runs and places new text in the first run.

    Preserve pages reject visuals, replacements and changed notes.  Surgical
    pages reject visuals and require at least one replacement or changed notes.
    Supplying ``notes`` replaces speaker notes only when its string differs
    from the source.  Unchanged surgical notes are reused; changed existing
    notes are cloned with only body a:t values changed, apart from the required
    slide/notes relationship back-reference retargeting.  If the source has no
    notes part, the ordinary generated-notes fallback is used and reported.
    Invalid or ambiguous edits raise ValueError with a structured ``errors``
    attribute and do not write out_path.  Non-hybrid image/layout diagnostics
    continue to be returned in the report's ``errors`` list.

    Unselected source slide parts intentionally remain orphans for fidelity.
    The presentation relationship list and ``p:sldIdLst`` expose only requested
    slides in page order.  Text that still does not fit after a maximum 4pt
    body-font reduction is reported in ``overflow`` and never silently dropped.
    """
    if isinstance(pages, (str, bytes)) or not isinstance(pages, Sequence):
        raise TypeError("pages must be a sequence of dictionaries")
    for page in pages:
        if not isinstance(page, Mapping):
            raise TypeError("every page must be a dictionary-like mapping")
    visual_paths = visual_paths or {}
    errors: List[Dict[str, Any]] = []
    overflow: List[Dict[str, Any]] = []
    media_report: List[Dict[str, Any]] = []

    if base_path_or_none is None:
        if work_dir is not None:
            base_directory = os.path.abspath(os.fspath(work_dir))
            os.makedirs(base_directory, exist_ok=True)
        else:
            base_directory = tempfile.mkdtemp(prefix="ooxml-minimal-base-")
        base_path = os.path.join(base_directory, "minimal-base-%s.pptx" % uuid.uuid4().hex[:10])
        minimal_base(base_path)
    else:
        base_path = os.path.abspath(os.fspath(base_path_or_none))
    parts, infos = _load_parts(base_path)
    presentation_part = _presentation_part(parts)
    presentation = _parse_xml(parts, presentation_part)
    presentation_rels_name = _rels_name(presentation_part)
    if presentation_rels_name in parts:
        presentation_rels_root = _parse_xml(parts, presentation_rels_name)
    else:
        presentation_rels_root = ET.Element(_q(REL_NS, "Relationships"))
    inspected = inspect_deck(base_path)
    layouts = inspected["layouts"]
    if not layouts:
        raise ValueError("The base presentation contains no slide layouts")
    slide_width = int(inspected["slide_width"])
    slide_height = int(inspected["slide_height"])
    notes_master = _notes_master_part(parts, presentation_part, presentation)

    content_types = _parse_xml(parts, "[Content_Types].xml")
    package_dir = posixpath.dirname(presentation_part)
    slide_dir = posixpath.join(package_dir, "slides")
    notes_dir = posixpath.join(package_dir, "notesSlides")
    media_dir = posixpath.join(package_dir, "media")
    next_slide_part = _next_part_number(parts, re.escape(slide_dir) + r"/slide(\d+)\.xml")
    next_notes_part = _next_part_number(parts, re.escape(notes_dir) + r"/notesSlide(\d+)\.xml")
    next_media_part = _next_part_number(parts, re.escape(media_dir) + r"/image(\d+)\.(?:png|jpe?g)")

    old_slide_list = presentation.find("p:sldIdLst", {"p": P_NS})
    old_slide_ids = []
    if old_slide_list is not None:
        for item in old_slide_list:
            try:
                old_slide_ids.append(int(item.get("id", "0")))
            except ValueError:
                pass
    used_slide_ids = set(old_slide_ids)
    next_slide_id = max([255] + old_slide_ids) + 1
    if next_slide_id > 4294967295:
        next_slide_id = 256
        while next_slide_id in used_slide_ids:
            next_slide_id += 1

    # Remove old presentation-to-slide relationships; all master, layout,
    # notes-master, theme, footer-related and custom parts remain untouched.
    for relationship in list(presentation_rels_root):
        if relationship.get("Type") == SLIDE_REL:
            presentation_rels_root.remove(relationship)
    used_presentation_rids = {relationship.get("Id", "") for relationship in presentation_rels_root}
    if old_slide_list is not None:
        insertion_index = list(presentation).index(old_slide_list)
        presentation.remove(old_slide_list)
    else:
        insertion_index = len(list(presentation))
        for index, child in enumerate(list(presentation)):
            if child.tag in (_q(P_NS, "sldSz"), _q(P_NS, "notesSz"), _q(P_NS, "defaultTextStyle"), _q(P_NS, "extLst")):
                insertion_index = index
                break
    new_slide_list = ET.Element(_q(P_NS, "sldIdLst"))
    presentation.insert(insertion_index, new_slide_list)

    slide_reports = []
    preservation: List[Dict[str, Any]] = []
    for position, page in enumerate(pages):
        page_id = page.get("id", position)
        edit_mode = page.get("edit_mode")
        if edit_mode is not None:
            slide_number = position + 1
            if edit_mode not in ("preserve", "surgical"):
                _edit_failure(errors, page_id, slide_number, "edit_mode",
                              "edit_mode must be 'preserve' or 'surgical'")
            source_slide = page.get("source_slide")
            if (not isinstance(source_slide, int) or isinstance(source_slide, bool)
                    or source_slide < 1 or source_slide > len(inspected["slides"])):
                _edit_failure(errors, page_id, slide_number, "source_slide",
                              "source_slide must be a one-based slide number from the base deck",
                              source_slide=source_slide)
            replacements = _edit_replacements(page, errors, page_id, position)
            visual_value = page.get("visual")
            visual = visual_value if isinstance(visual_value, Mapping) else {}
            image_path = visual_paths.get(page_id)
            if image_path is None and visual.get("path"):
                image_path = visual.get("path")
            if image_path is not None or bool(visual_value):
                _edit_failure(errors, page_id, slide_number, edit_mode,
                              "new visuals are not allowed for preserve/surgical pages")
            if edit_mode == "preserve" and replacements:
                _edit_failure(errors, page_id, slide_number, "preserve",
                              "text replacements are not allowed in preserve mode")

            source = inspected["slides"][source_slide - 1]
            source_part = source["part"]
            source_bytes = parts[source_part]
            source_rels_name = _rels_name(source_part)
            source_rels_bytes = parts.get(source_rels_name)
            source_layout = source.get("layout_part")
            source_notes_part = None
            for relationship in _relationship_list(parts, source_part):
                if (relationship.get("Type") == NOTES_SLIDE_REL
                        and relationship.get("TargetMode") != "External"):
                    candidate = _resolve_target(source_part, relationship.get("Target", ""))
                    if candidate in parts:
                        source_notes_part = candidate
                        break
            source_notes_rels_name = _rels_name(source_notes_part) if source_notes_part else None
            source_notes_bytes = parts.get(source_notes_part) if source_notes_part else None
            source_notes_rels_bytes = parts.get(source_notes_rels_name) if source_notes_rels_name else None
            original_notes = str(source.get("notes", "") or "")
            desired_notes = str(page.get("notes", "") or "")
            notes_changed = "notes" in page and desired_notes != original_notes
            if edit_mode == "preserve" and notes_changed:
                _edit_failure(errors, page_id, slide_number, "preserve",
                              "preserve mode cannot change speaker notes; omit notes or supply the original text")
            if edit_mode == "surgical" and not replacements and not notes_changed:
                _edit_failure(errors, page_id, slide_number, "surgical",
                              "an empty replacement list is allowed only when notes change")

            notes_part = source_notes_part
            notes_mode = "original" if source_notes_part else "none"
            notes_fallback = False
            notes_backlink_updated = False
            notes_xml_integrity = None
            slide_rels_data = source_rels_bytes
            if edit_mode == "preserve":
                slide_part = source_part
                preserved_xml = parts[slide_part] == source_bytes
                if not preserved_xml:
                    _edit_failure(errors, page_id, slide_number, "preserve",
                                  "the original slide XML changed unexpectedly")
                final_root = _parse_xml(parts, slide_part)
                surgical_integrity = None
                slide_rels_identical = parts.get(source_rels_name) == source_rels_bytes
            else:
                clone_start = next_slide_part if posixpath.dirname(source_part) == slide_dir else 1
                slide_part, allocated_next = _numbered_clone_part(
                    parts, source_part, "slide", clone_start)
                if posixpath.dirname(source_part) == slide_dir:
                    next_slide_part = allocated_next
                root = _parse_xml(parts, source_part)
                for replacement_index, (old, new) in enumerate(replacements):
                    status, occurrences = _replace_text_once(root, old, new)
                    if status != "ok":
                        message = ("replacement %d old text is missing from the source slide"
                                   if status == "missing" else
                                   "replacement %d old text occurs %d times; exactly one is required"
                                   % (replacement_index, occurrences))
                        _edit_failure(errors, page_id, slide_number, "replacement",
                                      message, replacement=replacement_index, old=old,
                                      occurrences=occurrences, source_part=source_part)
                slide_data = _xml_bytes(root) if replacements else source_bytes
                surgical_integrity = _xml_with_blank_text(source_bytes) == _xml_with_blank_text(slide_data)
                if not surgical_integrity:
                    _edit_failure(errors, page_id, slide_number, "surgical_integrity",
                                  "non-text slide XML changed during surgical editing")

                if notes_changed and source_notes_part:
                    notes_start = next_notes_part if posixpath.dirname(source_notes_part) == notes_dir else 1
                    notes_part, allocated_next = _numbered_clone_part(
                        parts, source_notes_part, "notesSlide", notes_start)
                    if posixpath.dirname(source_notes_part) == notes_dir:
                        next_notes_part = allocated_next
                    notes_root = _parse_xml(parts, source_notes_part)
                    if not _replace_notes_body(notes_root, desired_notes):
                        _edit_failure(errors, page_id, slide_number, "notes",
                                      "the requested notes text cannot be represented by changing only existing body a:t values",
                                      source_part=source_notes_part)
                    notes_data = _xml_bytes(notes_root)
                    notes_xml_integrity = (
                        _xml_with_blank_text(parts[source_notes_part]) == _xml_with_blank_text(notes_data))
                    if not notes_xml_integrity:
                        _edit_failure(errors, page_id, slide_number, "notes",
                                      "non-text notes XML changed during surgical editing")
                    notes_rels_data, notes_backlink_updated = _retarget_relationship(
                        source_notes_rels_bytes, source_notes_part, notes_part, SLIDE_REL,
                        source_part, slide_part, add_if_missing=True)
                    slide_rels_data, _ = _retarget_relationship(
                        source_rels_bytes, source_part, slide_part, NOTES_SLIDE_REL,
                        source_notes_part, notes_part, add_if_missing=True)
                    parts[notes_part] = notes_data
                    if notes_rels_data is not None:
                        parts[_rels_name(notes_part)] = notes_rels_data
                    _ensure_override(content_types, notes_part, NOTES_CONTENT_TYPE)
                    notes_mode = "cloned"
                elif notes_changed:
                    notes_part = posixpath.join(notes_dir, "notesSlide%d.xml" % next_notes_part)
                    next_notes_part += 1
                    while notes_part in parts:
                        notes_part = posixpath.join(notes_dir, "notesSlide%d.xml" % next_notes_part)
                        next_notes_part += 1
                    parts[notes_part] = _notes_slide(desired_notes)
                    notes_relationships = []
                    next_notes_rid = 1
                    if notes_master:
                        notes_relationships.append(("rId1", NOTES_MASTER_REL,
                                                    _relative_target(notes_part, notes_master)))
                        next_notes_rid = 2
                    notes_relationships.append(("rId%d" % next_notes_rid, SLIDE_REL,
                                                _relative_target(notes_part, slide_part)))
                    parts[_rels_name(notes_part)] = _relationships_xml(notes_relationships)
                    _ensure_override(content_types, notes_part, NOTES_CONTENT_TYPE)
                    slide_rels_data, _ = _retarget_relationship(
                        source_rels_bytes, source_part, slide_part, NOTES_SLIDE_REL,
                        "", notes_part, add_if_missing=True)
                    notes_mode = "generated"
                    notes_fallback = True

                parts[slide_part] = slide_data
                if slide_rels_data is not None:
                    parts[_rels_name(slide_part)] = slide_rels_data
                _ensure_override(content_types, slide_part, SLIDE_CONTENT_TYPE)
                preserved_xml = None
                slide_rels_identical = slide_rels_data == source_rels_bytes
                final_root = _parse_xml(parts, slide_part)

            presentation_rid = _next_rid(used_presentation_rids)
            used_presentation_rids.add(presentation_rid)
            _new_relationship(presentation_rels_root, presentation_rid, SLIDE_REL,
                              _relative_target(presentation_part, slide_part))
            slide_id_element = _e(new_slide_list, P_NS, "sldId", id=str(next_slide_id))
            slide_id_element.set(_q(R_NS, "id"), presentation_rid)
            used_slide_ids.add(next_slide_id)
            next_slide_id += 1
            if next_slide_id > 4294967295:
                next_slide_id = 256
                while next_slide_id in used_slide_ids:
                    next_slide_id += 1

            final_notes = desired_notes if notes_changed else original_notes
            layout_name = ""
            if source_layout:
                layout_name = next((item.get("name", "") for item in layouts
                                    if item.get("part") == source_layout), "")
            report: Dict[str, Any] = {
                "page_id": page_id, "slide": slide_number, "part": slide_part,
                "edit_mode": edit_mode, "source_slide": source_slide,
                "source_part": source_part, "layout": layout_name,
                "layout_part": source_layout, "notes_part": notes_part,
                "notes_mode": notes_mode, "notes_changed": notes_changed,
                "notes_fallback": notes_fallback, "texts": _content_texts(final_root),
                "notes": final_notes, "replacements": len(replacements),
                "placeholders": [],
            }
            if edit_mode == "preserve":
                report["preserved_xml"] = preserved_xml
                report["preserved_rels"] = slide_rels_identical
                notes_untouched = True
                if source_notes_part:
                    notes_untouched = (
                        parts.get(source_notes_part) == source_notes_bytes
                        and parts.get(source_notes_rels_name) == source_notes_rels_bytes)
                report["preserved_notes"] = notes_untouched
            else:
                report["surgical_integrity"] = surgical_integrity
                report["slide_rels_byte_identical"] = slide_rels_identical
                report["notes_backlink_updated"] = notes_backlink_updated
                if notes_xml_integrity is not None:
                    report["notes_xml_integrity"] = notes_xml_integrity
            slide_reports.append(report)
            # Keep a shallow copy so the top-level preservation audit has the
            # same integrity evidence as the corresponding slide report.
            preservation.append(dict(report))
            continue

        visual = page.get("visual") if isinstance(page.get("visual"), Mapping) else {}
        image_path = visual_paths.get(page_id)
        if image_path is None and visual.get("path"):
            image_path = visual.get("path")
        has_visual_intent = image_path is not None or bool(page.get("visual"))
        layout = _choose_layout(layouts, parts, page, position, has_visual_intent, errors)
        layout_part = layout["part"]
        slide_part = posixpath.join(slide_dir, "slide%d.xml" % next_slide_part)
        next_slide_part += 1
        notes_part = posixpath.join(notes_dir, "notesSlide%d.xml" % next_notes_part)
        next_notes_part += 1

        root = ET.Element(_q(P_NS, "sld"))
        common = _e(root, P_NS, "cSld")
        tree = _group_tree(common)
        next_shape_id = 2
        used_placeholders = []
        occupied_indices = set()

        title_ph = _select_placeholder(layout, ("title", "ctrTitle"))
        if title_ph is None:
            title_ph = {"idx": 0, "type": "title", "inherited": False}
            title_geometry = _safe_geometry(slide_width, slide_height, "title")
        else:
            title_geometry = _geometry(title_ph) if _valid_geometry(title_ph) else _safe_geometry(slide_width, slide_height, "title")
        title = str(page.get("title", "") or "")
        title_size = _inherited_font_size(parts, presentation, layout_part, title_ph, True)
        title_fit = _estimate_fit([title], title_geometry, title_size, body=False)
        if title_fit["required_height"] > title_fit["available_height"] * 1.02:
            overflow.append({"page_id": page_id, "slide": position + 1, "shape": "title",
                             "font_size": title_size / 100.0, "minimum_font_size": title_size / 100.0,
                             "required_height": round(title_fit["required_height"], 2),
                             "available_height": round(title_fit["available_height"], 2)})
        # If layout/master geometry exists, spPr intentionally has no a:xfrm.
        title_explicit_geometry = None if _valid_geometry(title_ph) else title_geometry
        _text_shape(tree, next_shape_id, "Title %d" % (position + 1), [title], ph=title_ph,
                    geometry=title_explicit_geometry)
        used_placeholders.append(dict(title_ph, kind="title", x=title_geometry["x"], y=title_geometry["y"],
                                      cx=title_geometry["cx"], cy=title_geometry["cy"]))
        occupied_indices.add(title_ph.get("idx", 0))
        next_shape_id += 1

        is_title_layout = _layout_type(parts, layout_part) == "title" or "title slide" in layout.get("name", "").casefold()
        body_kinds = ("subTitle",) if is_title_layout and _select_placeholder(layout, ("subTitle",)) else ("body", "obj")
        body_ph = _select_placeholder(layout, body_kinds, exclude=occupied_indices)
        if body_ph is None and not is_title_layout:
            body_ph = _select_placeholder(layout, ("subTitle",), exclude=occupied_indices)
        body_paragraphs = []
        if page.get("subtitle") is not None and str(page.get("subtitle")):
            body_paragraphs.append(str(page.get("subtitle")))
        body = page.get("body", [])
        if isinstance(body, str):
            body = [body]
        if body is not None:
            body_paragraphs.extend(str(item) for item in body)
        if not body_paragraphs:
            body_paragraphs = [""]

        second_ph = None
        if has_visual_intent:
            second_ph = _select_placeholder(layout, ("body", "obj"), occurrence=1, exclude=occupied_indices)
            if second_ph is None and body_ph is not None:
                candidates = [p for p in layout.get("placeholders", [])
                              if p.get("type") in ("body", "obj") and p.get("idx") not in occupied_indices
                              and p.get("idx") != body_ph.get("idx")]
                if candidates:
                    second_ph = dict(candidates[0])

        if body_ph is None:
            body_ph = {"idx": 1, "type": "subTitle" if is_title_layout else "body", "inherited": False}
            while body_ph["idx"] in occupied_indices:
                body_ph["idx"] += 1
            body_geometry = _safe_geometry(slide_width, slide_height, "body_left" if has_visual_intent else "body")
        elif _valid_geometry(body_ph):
            body_geometry = _geometry(body_ph)
            if has_visual_intent and second_ph is None and not is_title_layout:
                # A single-content layout cannot safely place a full-width body
                # beside an image; explicit half-width geometry avoids overlap.
                body_geometry = _safe_geometry(slide_width, slide_height, "body_left")
        else:
            body_geometry = _safe_geometry(slide_width, slide_height, "body_left" if has_visual_intent else "body")
        body_size = _inherited_font_size(parts, presentation, layout_part, body_ph, False)
        minimum_body_size = max(100, body_size - 400)
        chosen_size = body_size
        fit = _estimate_fit(body_paragraphs, body_geometry, chosen_size)
        while fit["required_height"] > fit["available_height"] * 1.02 and chosen_size > minimum_body_size:
            chosen_size = max(minimum_body_size, chosen_size - 50)
            fit = _estimate_fit(body_paragraphs, body_geometry, chosen_size)
        if fit["required_height"] > fit["available_height"] * 1.02:
            overflow.append({"page_id": page_id, "slide": position + 1, "shape": "body",
                             "font_size": chosen_size / 100.0, "minimum_font_size": minimum_body_size / 100.0,
                             "required_height": round(fit["required_height"], 2),
                             "available_height": round(fit["available_height"], 2)})
        body_explicit_geometry = None if _valid_geometry(body_ph) else body_geometry
        if has_visual_intent and second_ph is None and not is_title_layout and _valid_geometry(body_ph):
            body_explicit_geometry = body_geometry
        _text_shape(tree, next_shape_id, "Body %d" % (position + 1), body_paragraphs, ph=body_ph,
                    geometry=body_explicit_geometry,
                    font_hundredths=chosen_size if chosen_size != body_size else None)
        used_placeholders.append(dict(body_ph, kind="body", x=body_geometry["x"], y=body_geometry["y"],
                                      cx=body_geometry["cx"], cy=body_geometry["cy"]))
        occupied_indices.add(body_ph.get("idx", 0))
        next_shape_id += 1

        slide_relationships: List[Tuple[str, str, str]] = [
            ("rId1", LAYOUT_REL, _relative_target(slide_part, layout_part)),
            ("rId2", NOTES_SLIDE_REL, _relative_target(slide_part, notes_part)),
        ]
        if image_path is not None:
            try:
                with open(os.fspath(image_path), "rb") as image_file:
                    image_data = image_file.read()
                image_format, pixel_width, pixel_height = _image_size(image_data)
                extension = "png" if image_format == "png" else "jpg"
                media_part = posixpath.join(media_dir, "image%d.%s" % (next_media_part, extension))
                next_media_part += 1
                parts[media_part] = image_data
                _ensure_media_type(content_types, media_part, extension,
                                   "image/png" if extension == "png" else "image/jpeg")
                if second_ph is not None and _valid_geometry(second_ph):
                    image_frame = _geometry(second_ph)
                else:
                    image_frame = _safe_geometry(slide_width, slide_height, "image_right")
                image_geometry = _fit_image(image_frame, pixel_width, pixel_height)
                _picture(tree, next_shape_id, "Visual %d" % (position + 1), "rId3",
                         image_geometry, ph=second_ph)
                next_shape_id += 1
                slide_relationships.append(("rId3", IMAGE_REL, _relative_target(slide_part, media_part)))
                if second_ph is not None:
                    used_placeholders.append(dict(second_ph, kind="image", x=image_frame["x"], y=image_frame["y"],
                                                  cx=image_frame["cx"], cy=image_frame["cy"]))
                media_report.append({"page_id": page_id, "slide": position + 1, "part": media_part,
                                     "format": image_format, "width": pixel_width, "height": pixel_height,
                                     "bytes": len(image_data), "frame": image_frame, "geometry": image_geometry})
            except (OSError, ValueError) as exc:
                errors.append({"page_id": page_id, "slide": position + 1, "stage": "image",
                               "message": str(exc), "path": os.fspath(image_path)})
        elif has_visual_intent:
            errors.append({"page_id": page_id, "slide": position + 1, "stage": "image",
                           "message": "A visual was requested but no resolved PNG/JPEG path was supplied"})

        footer_geometry = {"x": int(slide_width * 0.04), "y": slide_height - 330000,
                           "cx": int(slide_width * 0.84), "cy": 220000}
        _text_shape(tree, next_shape_id, "Citation Footer %d" % (position + 1), [_footer_text(page)],
                    geometry=footer_geometry, font_hundredths=900, color="666666")
        next_shape_id += 1
        number_geometry = {"x": int(slide_width * 0.90), "y": slide_height - 330000,
                           "cx": int(slide_width * 0.06), "cy": 220000}
        _text_shape(tree, next_shape_id, "Slide Number %d" % (position + 1), [str(position + 1)],
                    geometry=number_geometry, font_hundredths=900, color="666666", align="r")
        color_override = _e(root, P_NS, "clrMapOvr")
        _e(color_override, A_NS, "masterClrMapping")
        parts[slide_part] = _xml_bytes(root)
        parts[_rels_name(slide_part)] = _relationships_xml(slide_relationships)
        _ensure_override(content_types, slide_part, SLIDE_CONTENT_TYPE)

        parts[notes_part] = _notes_slide(str(page.get("notes", "") or ""))
        notes_relationships = []
        next_notes_rid = 1
        if notes_master:
            notes_relationships.append(("rId1", NOTES_MASTER_REL, _relative_target(notes_part, notes_master)))
            next_notes_rid = 2
        notes_relationships.append(("rId%d" % next_notes_rid, SLIDE_REL, _relative_target(notes_part, slide_part)))
        parts[_rels_name(notes_part)] = _relationships_xml(notes_relationships)
        _ensure_override(content_types, notes_part, NOTES_CONTENT_TYPE)

        presentation_rid = _next_rid(used_presentation_rids)
        used_presentation_rids.add(presentation_rid)
        _new_relationship(presentation_rels_root, presentation_rid, SLIDE_REL,
                          _relative_target(presentation_part, slide_part))
        slide_id_element = _e(new_slide_list, P_NS, "sldId", id=str(next_slide_id))
        slide_id_element.set(_q(R_NS, "id"), presentation_rid)
        used_slide_ids.add(next_slide_id)
        next_slide_id += 1
        if next_slide_id > 4294967295:
            next_slide_id = 256
            while next_slide_id in used_slide_ids:
                next_slide_id += 1
        slide_reports.append({"page_id": page_id, "slide": position + 1, "part": slide_part,
                              "edit_mode": "generated", "source_slide": None, "source_part": None,
                              "layout": layout.get("name", ""), "layout_part": layout_part,
                              "notes_part": notes_part, "replacements": 0,
                              "placeholders": used_placeholders})

    parts[presentation_part] = _xml_bytes(presentation)
    parts[presentation_rels_name] = _xml_bytes(presentation_rels_root, REL_NS)
    parts["[Content_Types].xml"] = _xml_bytes(content_types, CT_NS)
    _update_app_properties(parts, len(pages))
    _write_package(out_path, parts, infos)
    return {"slides": slide_reports, "slide_width": slide_width, "slide_height": slide_height,
            "template_base": base_path, "overflow": overflow, "media": media_report,
            "preservation": preservation, "errors": errors}
