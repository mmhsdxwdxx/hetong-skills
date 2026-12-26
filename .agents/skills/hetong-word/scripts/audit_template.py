#!/usr/bin/env python3
"""Read-only checks for DOCX templates and an optional template ZIP.

This module deliberately uses only the Python 3.10+ standard library.  It
reads ZIP members in memory and never extracts a document to disk.  Findings
contain only a location and a category; document text and sensitive words are
never printed.
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable
from zipfile import BadZipFile, ZipFile


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
Q = lambda name: "{" + W + "}" + name

STORY_RE = re.compile(r"^word/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$")
REVISION_TAGS = {
    "ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange",
    "tblPrChange", "trPrChange", "tcPrChange", "sectPrChange",
    "tblGridChange", "numberingChange", "cellIns", "cellDel", "cellMerge",
}
REVISION_Q_TAGS = {Q(name) for name in REVISION_TAGS}
TRACKING_TAGS = {
    "trackRevisions",
}
TRACKING_Q_TAGS = {Q(name) for name in TRACKING_TAGS}
IDENTITY_FIELDS = {
    "creator", "lastmodifiedby", "lastprinted", "author", "initials",
    "company", "manager", "username", "owner", "modifiedby",
}
MAX_ENTRIES = 50_000
MAX_UNCOMPRESSED = 512 * 1024 * 1024


class MachineError(Exception):
    """An input cannot be safely or reliably inspected."""


@dataclass
class Collector:
    findings: list[dict[str, str]] = field(default_factory=list)
    machine_errors: list[dict[str, str]] = field(default_factory=list)
    _seen: set[tuple[str, str]] = field(default_factory=set)
    _error_seen: set[tuple[str, str]] = field(default_factory=set)

    def finding(self, location: str, category: str) -> None:
        key = (location, category)
        if key not in self._seen:
            self._seen.add(key)
            self.findings.append({"location": location, "category": category})

    def error(self, location: str, category: str = "machine_error") -> None:
        key = (location, category)
        if key not in self._error_seen:
            self._error_seen.add(key)
            self.machine_errors.append({"location": location, "category": category})


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _safe_member_name(name: str) -> bool:
    """Allow relative UTF-8/Chinese names while rejecting traversal/control chars."""
    if (not name or name.startswith("/") or "\\" in name or ":" in name or
            "\x00" in name or re.match(r"^[A-Za-z]:", name)):
        return False
    if any(ord(ch) < 0x20 or ord(ch) == 0x7F for ch in name):
        return False
    parts = name.split("/")
    return not any(part in {"", ".", ".."} for part in parts)


def _sha(blob: bytes) -> str:
    return hashlib.sha256(blob).hexdigest()


def _secure_xml(blob: bytes) -> ET.Element:
    upper = blob.upper()
    if b"<!DOCTYPE" in upper or b"<!ENTITY" in upper:
        raise MachineError("DTD")
    try:
        return ET.fromstring(blob)
    except ET.ParseError as exc:
        raise MachineError("XML") from exc


def _xml_text(node: ET.Element) -> str:
    out: list[str] = []
    for current in node.iter():
        if current.text:
            out.append(current.text)
        for value in current.attrib.values():
            out.append(value)
    return "".join(out)


def _story_text(node: ET.Element) -> str:
    """Text for a paragraph, retaining run boundaries as one stream."""
    out: list[str] = []
    for current in node.iter():
        kind = _local(current.tag)
        if kind in {"t", "delText", "instrText"} and current.text:
            out.append(current.text)
        elif kind == "tab":
            out.append("\t")
        elif kind in {"br", "cr"}:
            out.append("\n")
    return "".join(out)


def _sensitive_terms(path: Path) -> list[str]:
    try:
        lines = path.read_text(encoding="utf-8-sig").splitlines()
    except (OSError, UnicodeError) as exc:
        raise MachineError("sensitive_words") from exc
    terms: list[str] = []
    seen: set[str] = set()
    for line in lines:
        term = line.strip()
        if not term or term.startswith("#"):
            continue
        folded = term.casefold()
        if folded not in seen:
            seen.add(folded)
            terms.append(folded)
    return terms


def _has_sensitive(text: str, terms: Iterable[str]) -> bool:
    folded = text.casefold()
    return any(term in folded for term in terms if term)


def _property_enabled(node: ET.Element) -> bool:
    value = node.attrib.get(Q("val"), "").strip().casefold()
    return value not in {"0", "false", "off", "no"}


def _mask_sensitive(value: str, terms: Iterable[str]) -> str:
    """Mask terms in output-facing names without ever printing the term."""
    masked = value
    for term in terms:
        if term:
            masked = re.sub(re.escape(term), lambda match: "*" * len(match.group(0)), masked,
                            flags=re.IGNORECASE)
    return "[已遮蔽]" if _has_sensitive(masked, terms) else masked


def _same_or_alias(left: Path, right: Path) -> bool:
    """Catch lexical aliases, symlinks and existing hard links before --out writes."""
    try:
        left_stat = os.stat(left)
        right_stat = os.stat(right)
    except OSError:
        try:
            return left.resolve() == right.resolve()
        except OSError:
            return False
    return (left_stat.st_dev, left_stat.st_ino) == (right_stat.st_dev, right_stat.st_ino)


def _path_category(name: str) -> str:
    lowered = name.casefold()
    if lowered.startswith("__macosx/") or lowered.endswith("/.ds_store"):
        return "zip_internal_record"
    base = posixpath.basename(lowered)
    if base.startswith("~$") or base in {"thumbs.db", "desktop.ini"}:
        return "zip_internal_record"
    if posixpath.splitext(base)[1] in {".md", ".txt", ".json", ".csv", ".log", ".yaml", ".yml", ".py"}:
        return "zip_internal_record"
    return "zip_unexpected_member"


def _read_zip(blob: bytes, location: str, collector: Collector,
              terms: list[str] | None = None) -> tuple[dict[str, bytes], list[dict[str, object]]]:
    """Read safe members in memory, retaining a manifest for the caller."""
    try:
        archive = ZipFile(io.BytesIO(blob))
    except (BadZipFile, OSError, ValueError) as exc:
        raise MachineError("ZIP") from exc
    terms = terms or []
    with archive:
        infos = archive.infolist()
        if len(infos) > MAX_ENTRIES:
            raise MachineError("ZIP entries")
        total = 0
        data: dict[str, bytes] = {}
        manifest: list[dict[str, object]] = []
        names: set[str] = set()
        for index, info in enumerate(infos, 1):
            name = info.filename
            member_location = f"{location}/member#{index}"
            normalized_name = name.rstrip("/").casefold()
            if normalized_name in names:
                collector.finding(member_location, "zip_duplicate_member")
            names.add(normalized_name)
            if _has_sensitive(name, terms):
                collector.finding(member_location, "sensitive_word")
            if not _safe_member_name(name.rstrip("/")):
                collector.finding(member_location, "zip_unsafe_path")
                continue
            if info.flag_bits & 0x1:
                raise MachineError("encrypted ZIP")
            if info.is_dir() or name.endswith("/"):
                continue
            total += info.file_size
            if total > MAX_UNCOMPRESSED:
                raise MachineError("ZIP size")
            try:
                value = archive.read(info)
            except (BadZipFile, OSError, RuntimeError) as exc:
                raise MachineError("ZIP member") from exc
            manifest.append({"location": member_location, "name": name,
                             "sha256": _sha(value), "bytes": len(value)})
            if name not in data:
                data[name] = value
    return data, manifest


def _element_location(part: str, paragraph: int | None) -> str:
    return f"{part}:p#{paragraph}" if paragraph is not None else part


def _scan_xml_part(base: str, part: str, root: ET.Element, terms: list[str], collector: Collector) -> None:
    part_location = f"{base}/{part}"
    is_story = bool(STORY_RE.fullmatch(part))
    paragraphs = list(root.iter(Q("p"))) if is_story else []
    paragraph_ids = {id(node): index for index, node in enumerate(paragraphs, 1)}
    if is_story:
        for paragraph in paragraphs:
            if _has_sensitive(_story_text(paragraph), terms):
                collector.finding(_element_location(part_location, paragraph_ids[id(paragraph)]), "sensitive_word")
    elif _has_sensitive(_xml_text(root), terms):
        collector.finding(part_location, "sensitive_word")

    parents: dict[int, ET.Element] = {id(child): parent for parent in root.iter() for child in parent}

    def location(node: ET.Element) -> str:
        current: ET.Element | None = node
        while current is not None:
            if id(current) in paragraph_ids:
                return _element_location(part_location, paragraph_ids[id(current)])
            current = parents.get(id(current))
        return part_location

    for node in root.iter():
        kind = _local(node.tag)
        if is_story and any(_has_sensitive(value, terms) for value in node.attrib.values()):
            collector.finding(location(node), "sensitive_word")
        if kind in {"commentRangeStart", "commentRangeEnd", "commentReference"}:
            collector.finding(location(node), "residual_comment_anchor")
        if node.tag in REVISION_Q_TAGS:
            collector.finding(location(node), "residual_revision")
        if node.tag in TRACKING_Q_TAGS and _property_enabled(node):
            collector.finding(location(node), "review_tracking")
        if node.tag in {Q("vanish"), Q("specVanish")} and _property_enabled(node):
            collector.finding(location(node), "hidden_text")
        if any(_local(key).casefold() in IDENTITY_FIELDS for key in node.attrib):
            collector.finding(location(node), "metadata_identity")


def _relationship_source(part: str) -> str | None:
    if not part.casefold().endswith(".rels"):
        return None
    parent = posixpath.dirname(part)
    if posixpath.basename(parent).casefold() != "_rels":
        return None
    return posixpath.join(posixpath.dirname(parent), posixpath.basename(part)[:-5])


def _resolve_relationship_target(source: str, target: str) -> str:
    return posixpath.normpath(posixpath.join(posixpath.dirname(source), target)).lstrip("/")


def _check_comment_integrity(xml_roots: dict[str, ET.Element], location: str,
                             collector: Collector) -> None:
    story_markers: set[str] = set()
    for part, root in xml_roots.items():
        if STORY_RE.fullmatch(part) and any(
                node.tag in {Q("commentRangeStart"), Q("commentRangeEnd"), Q("commentReference")}
                for node in root.iter()):
            story_markers.add(part)
    comments_parts = [
        part for part in xml_roots
        if xml_roots[part].tag == Q("comments") or (part.casefold().startswith("word/comments") and part.casefold().endswith(".xml"))
    ]
    content_types = xml_roots.get("[Content_Types].xml")
    for node in content_types if content_types is not None else ():
        if "comment" in node.get("ContentType", "").casefold() and node.get("PartName", "").lstrip("/") not in xml_roots:
            collector.finding(f"{location}/[Content_Types].xml", "comment_content_type_dangling")
    for part in comments_parts:
        valid = False
        if content_types is not None:
            valid = any(
                _local(node.tag) == "Override"
                and node.attrib.get("PartName", "").lstrip("/") == part
                and "comment" in node.attrib.get("ContentType", "").casefold()
                for node in content_types.iter()
            )
        if not valid:
            collector.finding(f"{location}/{part}", "comment_content_type_missing")

    incoming: dict[str, list[str]] = {part: [] for part in comments_parts}
    for rel_part, rel_root in xml_roots.items():
        source = _relationship_source(rel_part)
        if source is None:
            continue
        for relation in rel_root.iter():
            if _local(relation.tag) != "Relationship":
                continue
            rel_type = relation.attrib.get("Type", "").casefold()
            target_mode = relation.attrib.get("TargetMode", "").casefold()
            target = relation.attrib.get("Target", "")
            if target_mode == "external" or "comment" not in rel_type:
                continue
            resolved = _resolve_relationship_target(source, target)
            if resolved in incoming:
                incoming[resolved].append(source)
            else:
                collector.finding(f"{location}/{rel_part}", "comment_relationship_dangling")

    for story in story_markers:
        targets = [part for part, sources in incoming.items() if story in sources]
        if not targets:
            collector.finding(f"{location}/{story}", "comment_relationship_missing")
        elif len(targets) > 1:
            collector.finding(f"{location}/{story}", "comment_relationship_duplicate")
    for part, sources in incoming.items():
        if not sources:
            collector.finding(f"{location}/{part}", "comment_relationship_hanging")


def _audit_parts(data: dict[str, bytes], location: str, terms: list[str], collector: Collector) -> None:
    xml_roots: dict[str, ET.Element] = {}
    for part, blob in data.items():
        lower = part.casefold()
        if lower.endswith("/media/") or "/media/" in lower:
            collector.finding(f"{location}/{part}", "image_manual_review")
        if "/embeddings/" in lower or "/activex/" in lower or "vbaproject" in lower or "/oleobject" in lower:
            collector.finding(f"{location}/{part}", "embedded_object")
        if lower.startswith("word/externallinks/"):
            collector.finding(f"{location}/{part}", "external_link")
        if lower.endswith(".xml") or lower.endswith(".rels"):
            try:
                xml_roots[part] = _secure_xml(blob)
            except MachineError:
                collector.error(f"{location}/{part}", "malformed_xml")

    document = xml_roots.get("word/document.xml")
    if document is None or document.tag != Q("document"):
        collector.error(location, "not_a_docx")
        return

    for part, root in xml_roots.items():
        _scan_xml_part(location, part, root, terms, collector)
        if root.tag == Q("comments") or part.casefold().startswith("word/comments"):
            collector.finding(f"{location}/{part}", "residual_comment")
        if part.casefold().startswith("docprops/"):
            # Dates/revision counters are normal DOCX bookkeeping.  Identity
            # fields are the part that must be removed or manually confirmed.
            identity_value = False
            for node in root.iter():
                field = _local(node.tag)
                if field.casefold() in IDENTITY_FIELDS and ((node.text or "").strip() or any(node.attrib.values())):
                    identity_value = True
                if field in {"property", "Properties"} and any((v or "").strip() for v in node.attrib.values()):
                    identity_value = True
            if identity_value:
                collector.finding(f"{location}/{part}", "metadata_identity")
        if part.casefold().endswith("commentsextended.xml") or part.casefold().endswith("commentsids.xml") or part.casefold().endswith("commentsextensible.xml"):
            collector.finding(f"{location}/{part}", "residual_comment_reply")
        base = posixpath.basename(part).casefold()
        if base.startswith("people") or base.startswith("person"):
            collector.finding(f"{location}/{part}", "metadata_people_identity")

    _check_comment_integrity(xml_roots, location, collector)

    for part, root in xml_roots.items():
        if not part.casefold().endswith(".rels"):
            continue
        for relation in root.iter():
            if _local(relation.tag) != "Relationship":
                continue
            target = relation.attrib.get("Target", "")
            if relation.attrib.get("TargetMode", "").casefold() == "external" or re.match(r"^[a-z][a-z0-9+.-]*:", target, re.I):
                collector.finding(f"{location}/{part}", "external_link")


def _audit_blob(blob: bytes, location: str, terms: list[str], collector: Collector) -> dict[str, object]:
    data, _ = _read_zip(blob, location, collector, terms)
    if "[Content_Types].xml" not in data or "word/document.xml" not in data:
        collector.error(location, "not_a_docx")
        return {"location": location, "sha256": _sha(blob)}
    _audit_parts(data, location, terms, collector)
    return {"location": location, "sha256": _sha(blob)}


def audit(paths: list[Path], zip_path: Path | None = None, sensitive_words: Path | None = None) -> dict[str, object]:
    """Audit local DOCX files and optionally compare/audit a template ZIP."""
    collector = Collector()
    terms = _sensitive_terms(sensitive_words) if sensitive_words else []
    documents: list[dict[str, object]] = []
    local_by_name: dict[str, list[tuple[int, str]]] = {}
    for index, path in enumerate(paths, 1):
        location = f"docx[{index}]"
        if _has_sensitive(path.name, terms):
            collector.finding(location, "sensitive_word")
        try:
            blob = path.read_bytes()
        except OSError:
            collector.error(location, "input_unreadable")
            continue
        documents.append(_audit_blob(blob, location, terms, collector))
        local_by_name.setdefault(path.name.casefold(), []).append((index, _sha(blob)))

    zip_manifest: dict[str, object] | None = None
    if zip_path is not None:
        if _has_sensitive(zip_path.name, terms):
            collector.finding("zip", "sensitive_word")
        try:
            archive_blob = zip_path.read_bytes()
            data, manifest = _read_zip(archive_blob, "zip", collector, terms)
        except (OSError, MachineError):
            collector.error("zip", "input_unreadable")
        else:
            for item in manifest:
                name = str(item["name"])
                category = _path_category(name)
                if not name.casefold().endswith(".docx"):
                    collector.finding(str(item["location"]), category)
                elif category == "zip_internal_record":
                    collector.finding(str(item["location"]), category)
            doc_members = [(item, data[str(item["name"])]) for item in manifest if str(item["name"]).casefold().endswith(".docx") and str(item["name"]) in data]
            local_ambiguous = {base for base, matches in local_by_name.items() if len(matches) > 1}
            for base in local_ambiguous:
                collector.finding("docx", "zip_manifest_ambiguous")
            package_by_base: dict[str, list[dict[str, object]]] = {}
            package_by_hash: dict[str, list[dict[str, object]]] = {}
            for item, _ in doc_members:
                base = posixpath.basename(str(item["name"]).casefold())
                package_by_base.setdefault(base, []).append(item)
                package_by_hash.setdefault(str(item["sha256"]), []).append(item)
            for items in package_by_base.values():
                if len(items) > 1:
                    for item in items:
                        collector.finding(str(item["location"]), "zip_duplicate_basename")
            for items in package_by_hash.values():
                if len(items) > 1:
                    for item in items:
                        collector.finding(str(item["location"]), "zip_duplicate_content")
            for item, blob in doc_members:
                _audit_blob(blob, str(item["location"]), terms, collector)
                base = posixpath.basename(str(item["name"]).casefold())
                matches = local_by_name.get(base, [])
                if len(matches) > 1 or len(package_by_base.get(base, [])) > 1:
                    collector.finding(str(item["location"]), "zip_manifest_ambiguous")
                elif not matches:
                    collector.finding(str(item["location"]), "zip_manifest_extra_docx")
                elif all(digest != str(item["sha256"]) for _, digest in matches):
                    collector.finding(str(item["location"]), "zip_manifest_hash_mismatch")
            member_bases = set(package_by_base)
            for base, matches in local_by_name.items():
                if base not in member_bases:
                    collector.finding("zip", "zip_manifest_missing_docx")
            zip_manifest = {
                "location": "zip",
                "members": [
                    {**item, "name": _mask_sensitive(str(item["name"]), terms)}
                    for item in manifest
                ],
            }

    for item in (*collector.findings, *collector.machine_errors):
        item["location"] = _mask_sensitive(item["location"], terms)
    manual = bool(collector.findings)
    status = "machine_error" if collector.machine_errors else "manual_review" if manual else "pass"
    code = 2 if collector.machine_errors else 1 if manual else 0
    return {
        "status": status,
        "exit_code": code,
        "documents": documents,
        "findings": collector.findings,
        "machine_errors": collector.machine_errors,
        "zip_manifest": zip_manifest,
        "coverage": {
            "checked": ["DOCX ZIP members", "comments/replies and comment anchors", "tracked revisions and review IDs", "core/app/custom metadata presence", "external links and embedded objects", "text in runs, headers, footers and XML properties", "ZIP member names, paths, duplicates and SHA-256"],
            "manual_review": ["images and their visual content", "semantic meaning, layout and rendering", "unlisted or visually hidden data", "whether a remaining image is commercially acceptable"],
            "not_performed": ["automatic redaction or deletion", "native Word/WPS open-save round trip", "claim of complete de-identification"],
        },
    }


def _configure_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, OSError):
            pass


def main(argv: list[str] | None = None) -> int:
    _configure_utf8()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", nargs="+", type=Path, help="one or more local DOCX files")
    parser.add_argument("--zip", dest="zip_path", type=Path, help="optional ZIP package to audit and compare by DOCX basename/hash")
    parser.add_argument("--sensitive-words", type=Path, help="UTF-8 file, one literal term per line; terms are never printed")
    parser.add_argument("--out", type=Path, help="optional JSON output path")
    args = parser.parse_args(argv)
    try:
        result = audit(args.docx, args.zip_path, args.sensitive_words)
    except (OSError, UnicodeError, ValueError, BadZipFile, MachineError):
        result = {
            "status": "machine_error", "exit_code": 2, "documents": [],
            "findings": [], "machine_errors": [{"location": "input", "category": "machine_error"}],
            "zip_manifest": None,
            "coverage": {"checked": [], "manual_review": [], "not_performed": ["audit aborted before reliable inspection"]},
        }
    payload = json.dumps(result, ensure_ascii=False, indent=2)
    if args.out:
        try:
            input_paths = list(args.docx)
            if args.zip_path:
                input_paths.append(args.zip_path)
            if args.sensitive_words:
                input_paths.append(args.sensitive_words)
            if any(_same_or_alias(args.out, path) for path in input_paths):
                raise FileExistsError("output overlaps input")
            args.out.parent.mkdir(parents=True, exist_ok=True)
            with args.out.open("x", encoding="utf-8") as output:
                output.write(payload + "\n")
        except FileExistsError:
            result = {"status": "machine_error", "exit_code": 2, "documents": [], "findings": [], "machine_errors": [{"location": "output", "category": "output_exists"}], "zip_manifest": None, "coverage": {"checked": [], "manual_review": [], "not_performed": []}}
            payload = json.dumps(result, ensure_ascii=False, indent=2)
        except OSError:
            result = {"status": "machine_error", "exit_code": 2, "documents": [], "findings": [], "machine_errors": [{"location": "output", "category": "output_unwritable"}], "zip_manifest": None, "coverage": {"checked": [], "manual_review": [], "not_performed": []}}
            payload = json.dumps(result, ensure_ascii=False, indent=2)
    print(payload)
    return int(result["exit_code"])


if __name__ == "__main__":
    raise SystemExit(main())
