"""Inspect native slide/shape identifiers without launching or changing Office."""

import posixpath
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from .config import DataError


NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
MAX_XML_BYTES = 16 * 1024 * 1024


def _read_xml(archive, name):
    info = archive.getinfo(name)
    if info.file_size > MAX_XML_BYTES:
        raise DataError("XML part too large: " + name)
    data = archive.read(name)
    if b"<!DOCTYPE" in data.upper() or b"<!ENTITY" in data.upper():
        raise DataError("DTD/entity declarations are not supported: " + name)
    return ET.fromstring(data)


def inspect_deck(path):
    path = Path(path).resolve()
    if path.suffix.lower() != ".pptx":
        raise DataError("Inspection requires a .pptx file")
    try:
        with zipfile.ZipFile(str(path)) as archive:
            root = _read_xml(archive, "ppt/presentation.xml")
            relationships = _read_xml(archive, "ppt/_rels/presentation.xml.rels")
            targets = {}
            for rel in relationships.findall("{%s}Relationship" % REL_NS):
                if rel.get("Type", "").endswith("/slide") and rel.get("TargetMode") != "External":
                    raw = rel.get("Target", "")
                    target = posixpath.normpath(raw.lstrip("/") if raw.startswith("/")
                                               else posixpath.join("ppt", raw))
                    if not target.startswith("ppt/"):
                        raise DataError("Slide relationship escapes the presentation package")
                    targets[rel.get("Id")] = target
            slides = []
            for index, item in enumerate(root.findall("p:sldIdLst/p:sldId", NS), 1):
                target = targets[item.get("{%s}id" % NS["r"])]
                slide = _read_xml(archive, target)
                common = slide.find("p:cSld", NS)
                triggers = set()
                for condition in slide.findall(".//p:timing//p:cond", NS):
                    if condition.get("evt") == "onClick":
                        shape = condition.find("p:tgtEl/p:spTgt", NS)
                        if shape is not None:
                            triggers.add(int(shape.get("spid")))
                shapes = []
                tree = slide.find("p:cSld/p:spTree", NS)
                if tree is not None:
                    for shape in tree.iter():
                        kind = shape.tag.rsplit("}", 1)[-1]
                        if kind not in ("sp", "pic", "graphicFrame", "cxnSp", "grpSp"):
                            continue
                        identity = next((element for nv in list(shape)
                                         for element in list(nv)
                                         if element.tag == "{%s}cNvPr" % NS["p"]), None)
                        if identity is None:
                            continue
                        shape_id = int(identity.get("id"))
                        shapes.append({"shapeId": shape_id, "name": identity.get("name", ""),
                                       "text": " ".join(node.text or "" for node in shape.findall(".//a:t", NS)),
                                       "type": kind, "isTrigger": shape_id in triggers})
                slides.append({"slideId": int(item.get("id")), "index": index,
                               "name": common.get("name", "") if common is not None else "",
                               "text": " ".join(node.text or "" for node in slide.findall(".//a:t", NS)),
                               "shapes": shapes})
        return {"path": str(path), "slides": slides}
    except DataError:
        raise
    except (OSError, KeyError, ValueError, ET.ParseError, zipfile.BadZipFile, RuntimeError) as exc:
        raise DataError("Cannot inspect {}: {}".format(path, exc)) from exc
