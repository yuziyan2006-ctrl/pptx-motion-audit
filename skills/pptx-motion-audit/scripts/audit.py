#!/usr/bin/env python3
"""Read-only inspection of PPTX slide order, Morph, timing and media references."""

import argparse
from collections import Counter
import json
from pathlib import Path
import posixpath
import re
import sys
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PS = "http://purl.oclc.org/ooxml/presentationml/main"
RS = "http://purl.oclc.org/ooxml/officeDocument/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
AS = "http://purl.oclc.org/ooxml/drawingml/main"
P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
MODES = {"byObject", "byWord", "byChar"}
OBJECTS = {"sp", "pic", "graphicFrame", "cxnSp", "grpSp", "contentPart"}


class PackageError(ValueError):
    pass


def tag(ns, name):
    return f"{{{ns}}}{name}"


def local(tag_name):
    return tag_name.rsplit("}", 1)[-1]


def rel_attr(node, name):
    return node.get(tag(R, name)) or node.get(tag(RS, name))


def relationship_part(part):
    folder, file = posixpath.split(part)
    return posixpath.join(folder, "_rels", file + ".rels")


def target_of(part, target):
    if not target:
        raise PackageError("relationship has no target")
    uri = urlsplit(target)
    path = unquote(uri.path, errors="strict")
    if uri.scheme or uri.netloc or uri.query or uri.fragment or "\\" in path or "\x00" in path or not path:
        raise PackageError("invalid internal relationship target")
    result = posixpath.normpath(path[1:] if path.startswith("/") else
                               posixpath.join(posixpath.dirname(part), path))
    if result in ("", ".", "..") or result.startswith(("../", "/")):
        raise PackageError("internal relationship leaves the package")
    return result


class Package:
    def __init__(self, z):
        self.z = z
        names = z.namelist()
        if len(names) > 20000 or len(set(names)) != len(names):
            raise PackageError("ZIP contains too many or duplicate entries")
        self.names = set(names)
        self.xml_bytes = 0

    def xml(self, part):
        if part not in self.names:
            raise PackageError(f"part not found: {part}")
        file = self.z.getinfo(part)
        if file.file_size > 8 * 1024**2 or self.xml_bytes + file.file_size > 64 * 1024**2:
            raise PackageError("XML size limit exceeded")
        self.xml_bytes += file.file_size
        data = self.z.read(file)
        if re.search(br'<!\s*(?:DOCTYPE|ENTITY)\b', data.replace(b"\x00", b""), re.I):
            raise PackageError("DTD and entity declarations are not allowed")
        try:
            return ET.fromstring(data)
        except ET.ParseError as e:
            raise PackageError(f"malformed XML in {part}: {e}") from e

    def relationships(self, part, *, required=False):
        file = relationship_part(part)
        if not required and file not in self.names:
            return {}
        root = self.xml(file)
        if root.tag != tag(PKG, "Relationships"):
            raise PackageError(f"invalid relationship part: {file}")
        rels = {}
        for row in root.findall(tag(PKG, "Relationship")):
            rid = row.get("Id")
            if not rid or rid in rels:
                raise PackageError(f"missing or duplicate relationship ID: {file}")
            rels[rid] = (row.get("Type", "").rsplit("/", 1)[-1],
                         row.get("Target"), row.get("TargetMode", "Internal"))
        return rels

    def slides(self):
        roots = self.relationships("", required=True)
        docs = [v for v in roots.values() if v[0] == "officeDocument"]
        if len(docs) != 1 or docs[0][2] != "Internal":
            raise PackageError("one internal officeDocument relationship is required")
        main = target_of("", docs[0][1])
        pres = self.xml(main)
        if pres.tag not in {tag(P, "presentation"), tag(PS, "presentation")}:
            raise PackageError("officeDocument is not a presentation")
        ns = pres.tag.split("}", 1)[0][1:]
        index = pres.find(tag(ns, "sldIdLst"))
        if index is None or not len(index):
            raise PackageError("presentation has no slides")
        rels = self.relationships(main, required=True)
        order = []
        for entry in index.findall(tag(ns, "sldId")):
            rel = rels.get(rel_attr(entry, "id"))
            if not rel or rel[0] != "slide" or rel[2] != "Internal":
                raise PackageError("missing or invalid slide relationship")
            order.append(target_of(main, rel[1]))
        if not order or len(order) != len(set(order)):
            raise PackageError("missing or duplicate slide parts in presentation order")
        return ns, order


def visual_objects(tree, ns):
    if tree is None:
        return
    for obj in tree:
        kind = local(obj.tag)
        if obj.tag == tag(ns, kind) and kind in OBJECTS:
            prop = next((p for c in obj for p in c.findall(tag(ns, "cNvPr"))), None)
            if prop is not None:
                if kind == "graphicFrame":
                    # Tables, charts and diagrams are distinct object types.
                    for graphic_ns in (A, AS):
                        data = obj.find(f".//{tag(graphic_ns, 'graphicData')}")
                        if data is not None:
                            kind += ":" + data.get("uri", "")
                            break
                yield prop.get("id"), prop.get("name", ""), kind
            if obj.tag == tag(ns, "grpSp"):
                yield from visual_objects(obj, ns)
        elif obj.tag == tag(MC, "AlternateContent"):
            # Report the first choice as an authored representation; don't count fallback twice.
            choice = obj.find(tag(MC, "Choice"))
            if choice is None:
                choice = obj.find(tag(MC, "Fallback"))
            yield from visual_objects(choice, ns)


def transitions(root, ns):
    for child in root:
        if child.tag == tag(ns, "transition"):
            yield child, "direct"
        elif child.tag == tag(MC, "AlternateContent"):
            for branch in child:
                if branch.tag in (tag(MC, "Choice"), tag(MC, "Fallback")):
                    for transition in branch.findall(tag(ns, "transition")):
                        yield transition, local(branch.tag)


def motion_report(package):
    ns, order = package.slides()
    errors, warnings, records = [], [], []
    def record(where, code, level, **extra):
        (errors if level == "error" else warnings).append({"slide": where, "code": code, **extra})

    previous = {}
    for number, part in enumerate(order, 1):
        root = package.xml(part)
        if root.tag != tag(ns, "sld"):
            raise PackageError(f"slide {number} has an invalid XML root")
        objects = list(visual_objects(root.find(f"./{tag(ns, 'cSld')}/{tag(ns, 'spTree')}"), ns))
        ids = Counter(x[0] for x in objects if x[0])
        named = Counter(x[1] for x in objects if x[1].startswith("!!") and len(x[1]) > 2)
        unique = {name: kind for _, name, kind in objects if named[name] == 1}
        if any(v > 1 for v in named.values()):
            record(number, "duplicate_forced_morph_names", "warning")
        if any(v > 1 for v in ids.values()):
            record(number, "duplicate_object_ids", "warning")
        morph, fallback = [], []
        for transition, branch in transitions(root, ns):
            for node in transition:
                if node.tag == tag(P159, "morph"):
                    mode = node.get("option")
                    morph.append({"branch": branch, "mode": mode})
                    if mode not in MODES:
                        record(number, "invalid_morph_option", "error")
                elif branch == "Fallback" and node.tag != tag(ns, "sndAc"):
                    fallback.append(local(node.tag))
        matched = sum(previous[k] == unique[k] for k in previous.keys() & unique.keys()) if morph else None
        if morph and number == 1:
            record(number, "morph_has_no_previous_slide", "warning")
        elif morph and any(previous[k] != unique[k] for k in previous.keys() & unique.keys()):
            record(number, "forced_name_object_type_mismatch", "warning")
        previous = unique

        timing = root.find(tag(ns, "timing"))
        timing_targets = Counter(x.get("spid") for x in timing.iter(tag(ns, "spTgt"))) if timing is not None else Counter()
        if any(k not in ids for k in timing_targets):
            record(number, "timing_target_not_found", "warning", count=sum(k not in ids for k in timing_targets))
        rels = package.relationships(part)
        media = []
        for node in root.iter():
            if node.tag not in {tag(A, "videoFile"), tag(A, "audioFile"), tag(AS, "videoFile"),
                               tag(AS, "audioFile"), tag(P14, "media")}:
                continue
            # videoFile and p14:media can be two references to one underlying video.
            for attr in ("link", "embed"):
                rid = rel_attr(node, attr)
                if not rid:
                    continue
                rel = rels.get(rid)
                mode = "missing"
                if rel and rel[2] == "External":
                    mode = "external_not_opened"
                    record(number, "external_media_reference", "warning")
                elif rel and rel[2] == "Internal":
                    target = target_of(part, rel[1])
                    mode = "embedded_part_present" if target in package.names else "missing"
                if mode == "missing":
                    record(number, "missing_media_reference", "error")
                elif rel and rel[0] not in {"audio", "video", "media"}:
                    record(number, "unexpected_media_relationship_type", "warning")
                media.append({"source": local(node.tag), "relationship_id": rid, "status": mode})
        records.append({"slide": number, "part": part, "object_count": len(objects),
                        "forced_name_count": sum(named.values()), "morph": morph, "fallback": fallback,
                        "explicit_same_type_pairs_from_previous": matched,
                        "has_slide_timing": timing is not None, "distinct_timing_targets": len(timing_targets),
                        "media_references": media})
    return {"status": "errors" if errors else "warnings" if warnings else "ok",
            "slide_count": len(records), "slides_with_morph": sum(bool(row["morph"]) for row in records),
            "slides": records, "errors": errors, "warnings": warnings,
            "scope": "Selected OOXML structures only; not full package validation.",
            "playback": "not_tested"}


def inspect(path):
    with ZipFile(path) as z:
        return motion_report(Package(z))


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--require-morph", action="store_true", help="exit 2 if no Morph is present")
    args = parser.parse_args(argv)
    if args.pptx.suffix.lower() != ".pptx":
        parser.error("input must be a .pptx file")
    try:
        report = inspect(args.pptx)
    except (ValueError, OSError, BadZipFile, RuntimeError, NotImplementedError, RecursionError) as e:
        print(json.dumps({"status": "unreadable", "detail": str(e), "playback": "not_tested"},
                         ensure_ascii=True, indent=2))
        return 2
    if args.require_morph and not report["slides_with_morph"]:
        report["status"] = "errors"
        report["errors"].append({"code": "morph_required_but_not_found"})
    print(json.dumps(report, ensure_ascii=True, indent=2))
    return 2 if report["errors"] else 0


if __name__ == "__main__":
    sys.exit(main())
