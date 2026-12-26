#!/usr/bin/env python3
"""Fictional regression tests for audit_template.py (stdlib only)."""

from __future__ import annotations

import io
import json
import os
import tempfile
import unittest
import warnings
import zipfile
from contextlib import redirect_stdout
from pathlib import Path

import audit_template as audit


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def make_docx(*, body: str = "清洁模板", extras: dict[str, bytes] | None = None) -> bytes:
    if "<" not in body:
        body = f"<w:r><w:t>{body}</w:t></w:r>"
    document = f'''<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="{W}"><w:body><w:p>{body}</w:p></w:body></w:document>'''.encode()
    parts = {
        "[Content_Types].xml": b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        "word/document.xml": document,
    }
    if extras:
        parts.update(extras)
    stream = io.BytesIO()
    with zipfile.ZipFile(stream, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, value in parts.items():
            archive.writestr(name, value)
    return stream.getvalue()


class AuditTemplateTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def write(self, name: str, value: bytes) -> Path:
        path = self.root / name
        path.write_bytes(value)
        return path

    def test_clean_document_passes_and_python_docx_style_properties_are_compatible(self) -> None:
        doc = make_docx(extras={
            "docProps/core.xml": b'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/"><dcterms:created>2026-01-01T00:00:00Z</dcterms:created><cp:revision>1</cp:revision><dc:title xmlns:dc="http://purl.org/dc/elements/1.1/"/></cp:coreProperties>',
        })
        path = self.write("清洁模板.docx", doc)
        result = audit.audit([path])
        self.assertEqual(result["exit_code"], 0)
        self.assertEqual(result["findings"], [])

    def test_findings_are_locations_and_categories_without_sensitive_term(self) -> None:
        extras = {
            "word/settings.xml": f'<w:settings xmlns:w="{W}"><w:trackRevisions/></w:settings>'.encode(),
            "word/comments.xml": f'<w:comments xmlns:w="{W}"><w:comment w:id="0" w:author="Alice"><w:p><w:r><w:t>批注</w:t></w:r></w:p></w:comment></w:comments>'.encode(),
            "word/commentsExtended.xml": b'<x:commentsEx xmlns:x="urn:example"><x:comment w15:paraIdParent="1" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"/></x:commentsEx>',
            "word/_rels/document.xml.rels": b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Target="https://example.invalid/a" TargetMode="External" Type="x"/></Relationships>',
            "word/media/image1.png": b"PNG",
            "word/embeddings/oleObject1.bin": b"OLE",
            "docProps/core.xml": b'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"><cp:creator>Someone</cp:creator></cp:coreProperties>',
        }
        # The sensitive term is split across two runs; it must still be found.
        body = '<w:ins w:id="1" w:author="Alice"><w:r><w:t>机密</w:t></w:r></w:ins><w:r><w:t>词</w:t></w:r>'
        path = self.write("有问题.docx", make_docx(body=body, extras=extras))
        words = self.write("敏感词.txt", "机密词\n".encode())
        result = audit.audit([path], sensitive_words=words)
        categories = {item["category"] for item in result["findings"]}
        self.assertEqual(result["exit_code"], 1)
        self.assertIn("sensitive_word", categories)
        self.assertIn("residual_comment", categories)
        self.assertIn("residual_comment_reply", categories)
        self.assertIn("residual_revision", categories)
        self.assertIn("review_tracking", categories)
        self.assertIn("metadata_identity", categories)
        self.assertIn("external_link", categories)
        self.assertIn("embedded_object", categories)
        self.assertIn("image_manual_review", categories)
        serialized = json.dumps(result, ensure_ascii=False)
        self.assertNotIn("机密词", serialized)

    def test_zip_manifest_hash_duplicate_internal_record_and_safe_chinese_name(self) -> None:
        local = self.write("模板.docx", make_docx())
        package = self.root / "模板包.zip"
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            with zipfile.ZipFile(package, "w") as archive:
                archive.writestr("模板/模板.docx", make_docx(body="不同"))
                archive.writestr("内部记录.md", b"do not ship")
                archive.writestr("重复/重复.docx", make_docx(body="重复一"))
                archive.writestr("重复/重复.docx", make_docx(body="重复二"))
        result = audit.audit([local], zip_path=package)
        categories = {item["category"] for item in result["findings"]}
        self.assertEqual(result["exit_code"], 1)
        self.assertIn("zip_duplicate_member", categories)
        self.assertIn("zip_internal_record", categories)
        self.assertIn("zip_manifest_hash_mismatch", categories)
        self.assertTrue(result["zip_manifest"]["members"])

    def test_zip_member_name_is_scanned_and_masked_in_manifest(self) -> None:
        local = self.write("模板.docx", make_docx())
        package = self.root / "包.zip"
        with zipfile.ZipFile(package, "w") as archive:
            archive.writestr("目录/机密词.docx", make_docx())
        words = self.write("words.txt", "机密词\n".encode())
        result = audit.audit([local], zip_path=package, sensitive_words=words)
        self.assertIn("sensitive_word", {item["category"] for item in result["findings"]})
        self.assertNotIn("机密词", json.dumps(result, ensure_ascii=False))

    def test_sensitive_local_filename_and_property_are_found_without_echo(self) -> None:
        path = self.write("含敏感词.docx", make_docx(extras={
            "docProps/core.xml": '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"><cp:lastModifiedBy>敏感词</cp:lastModifiedBy></cp:coreProperties>'.encode(),
        }))
        words = self.write("words.txt", "敏感词\n".encode())
        result = audit.audit([path], sensitive_words=words)
        self.assertIn("sensitive_word", {item["category"] for item in result["findings"]})
        self.assertNotIn("敏感词", json.dumps(result, ensure_ascii=False))

    def test_tracking_false_display_and_non_w_revision_are_not_misreported(self) -> None:
        extras = {
            "word/settings.xml": f'<w:settings xmlns:w="{W}"><w:trackRevisions w:val="false"/><w:revisionView w:markup="0"/></w:settings>'.encode(),
            "docProps/core.xml": b'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"><cp:lastModifiedBy>Reviewer</cp:lastModifiedBy></cp:coreProperties>',
        }
        body = '<x:ins xmlns:x="urn:not-word"><x:t>fake</x:t></x:ins>'
        path = self.write("跟踪设置.docx", make_docx(body=body, extras=extras))
        result = audit.audit([path])
        categories = {item["category"] for item in result["findings"]}
        self.assertNotIn("review_tracking", categories)
        self.assertNotIn("residual_revision", categories)
        self.assertIn("metadata_identity", categories)

    def test_hanging_comment_relationship_content_type_people_and_hidden_text(self) -> None:
        extras = {
            "word/comments.xml": f'<w:comments xmlns:w="{W}"><w:comment w:id="1"><w:p><w:r><w:t>批注</w:t></w:r></w:p></w:comment></w:comments>'.encode(),
            "word/people.xml": b'<p:people xmlns:p="urn:people"><p:person name="Reviewer"/></p:people>',
        }
        body = '<w:r><w:rPr><w:vanish/></w:rPr><w:t>隐藏字</w:t></w:r>'
        path = self.write("批注隐藏.docx", make_docx(body=body, extras=extras))
        result = audit.audit([path])
        categories = {item["category"] for item in result["findings"]}
        self.assertIn("comment_content_type_missing", categories)
        self.assertIn("comment_relationship_hanging", categories)
        self.assertIn("metadata_people_identity", categories)
        self.assertIn("hidden_text", categories)

    def test_linked_comment_parts_are_not_called_hanging(self) -> None:
        content_types = b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>'
        rels = f'<Relationships xmlns="{PKG_REL}"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>'.encode()
        body = '<w:commentReference w:id="1"/>'
        extras = {
            "[Content_Types].xml": content_types,
            "word/comments.xml": f'<w:comments xmlns:w="{W}"><w:comment w:id="1"><w:p/></w:comment></w:comments>'.encode(),
            "word/_rels/document.xml.rels": rels,
        }
        path = self.write("有批注链接.docx", make_docx(body=body, extras=extras))
        result = audit.audit([path])
        categories = {item["category"] for item in result["findings"]}
        self.assertIn("residual_comment", categories)
        self.assertIn("residual_comment_anchor", categories)
        self.assertNotIn("comment_content_type_missing", categories)
        self.assertNotIn("comment_relationship_hanging", categories)
        self.assertNotIn("comment_relationship_missing", categories)

    def test_complete_multiple_docx_set_matches_zip_manifest(self) -> None:
        first = self.write("第一份.docx", make_docx(body="一"))
        second = self.write("第二份.docx", make_docx(body="二"))
        package = self.root / "成套.zip"
        with zipfile.ZipFile(package, "w") as archive:
            archive.writestr("第一份.docx", first.read_bytes())
            archive.writestr("第二份.docx", second.read_bytes())
        result = audit.audit([first, second], zip_path=package)
        categories = {item["category"] for item in result["findings"]}
        self.assertEqual(len(result["documents"]), 2)
        self.assertNotIn("zip_manifest_missing_docx", categories)
        self.assertNotIn("zip_manifest_ambiguous", categories)

    def test_out_must_be_a_new_file_and_cannot_overwrite_existing_unrelated_file(self) -> None:
        source = self.write("源.docx", make_docx())
        output = self.root / "已有结果.json"
        output.write_text("保留", encoding="utf-8")
        with redirect_stdout(io.StringIO()):
            result = audit.main([str(source), "--out", str(output)])
        self.assertEqual(result, 2)
        self.assertEqual(output.read_text(encoding="utf-8"), "保留")

    def test_zip_casefold_duplicate_basename_and_windows_path_are_not_merged(self) -> None:
        local = self.write("模板.docx", make_docx())
        package = self.root / "重复.zip"
        with zipfile.ZipFile(package, "w") as archive:
            archive.writestr("A/模板.docx", make_docx(body="甲"))
            archive.writestr("a/模板.docx", make_docx(body="乙"))
            archive.writestr("C:/绝对盘符.docx", make_docx())
        result = audit.audit([local], zip_path=package)
        categories = {item["category"] for item in result["findings"]}
        self.assertIn("zip_duplicate_basename", categories)
        self.assertIn("zip_manifest_ambiguous", categories)
        self.assertIn("zip_unsafe_path", categories)

    def test_out_hardlink_to_input_is_rejected(self) -> None:
        source = self.write("源.docx", make_docx())
        output = self.root / "结果.json"
        os.link(source, output)
        with redirect_stdout(io.StringIO()):
            result = audit.main([str(source), "--out", str(output)])
        self.assertEqual(result, 2)

    def test_standard_python_docx_blank_document_has_no_machine_error(self) -> None:
        try:
            from docx import Document
        except ImportError:
            self.skipTest("python-docx not installed; CLI itself is stdlib-only")
        path = self.root / "标准空白.docx"
        Document().save(path)
        result = audit.audit([path])
        self.assertEqual(result["machine_errors"], [])
        self.assertNotEqual(result["status"], "machine_error")

    def test_private_internal_paths_story_attributes_and_real_member_index(self) -> None:
        extras = {"word/media/虚构公司.png": b"image", "word/虚构公司.xml": b"<broken>"}
        body = '<w:bookmarkStart w:id="0" w:name="虚构字段"/>'
        local = self.write("模板.docx", make_docx(body=body, extras=extras))
        words = self.write("words.txt", "虚构公司\n虚构字段".encode())
        package = self.root / "模板.zip"
        with zipfile.ZipFile(package, "w") as archive:
            archive.writestr("中文/", b"")
            archive.write(local, "中文/模板.docx")
        result = audit.audit([local], package, words)
        self.assertEqual(result["exit_code"], 2)
        self.assertNotIn("虚构公司", json.dumps(result, ensure_ascii=False))
        self.assertIn({"location":"zip/member#2/word/document.xml:p#1", "category":"sensitive_word"}, result["findings"])
        self.assertTrue(any(e["location"].startswith("zip/member#2/") for e in result["machine_errors"]))

    def test_registration_without_any_comment_part_is_reported(self) -> None:
        extras = {
            "[Content_Types].xml": b'<Types><Override PartName="/word/comments.xml" ContentType="a.comments+xml"/></Types>',
            "word/_rels/document.xml.rels": b'<Relationships><Relationship Type="a/comments" Target="comments.xml"/></Relationships>',
        }
        local = self.write("残留.docx", make_docx(extras=extras))
        categories = {i["category"] for i in audit.audit([local])["findings"]}
        self.assertEqual(categories, {"comment_content_type_dangling", "comment_relationship_dangling"})

    def test_bad_docx_is_a_machine_error_at_cli_boundary(self) -> None:
        path = self.write("坏文件.docx", b"not a zip")
        with redirect_stdout(io.StringIO()):
            result = audit.main([str(path)])
        self.assertEqual(result, 2)


if __name__ == "__main__":
    unittest.main(verbosity=2)
