"""End-to-end tests for the OOXML audit/fix engine using only temporary fixtures."""
from __future__ import annotations

import getpass
import hashlib
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from datetime import datetime, timedelta, timezone
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

HERE = Path(__file__).resolve().parent
ENGINE = HERE.parent / "lib" / "word_style_guard.py"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
DC = "http://purl.org/dc/elements/1.1/"
CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DCTERMS = "http://purl.org/dc/terms/"
EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"


def run_engine(*args: str) -> tuple[int, dict]:
    completed = subprocess.run(
        [sys.executable, "-X", "utf8", str(ENGINE), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=60,
    )
    if not completed.stdout.strip():
        raise AssertionError(f"engine produced no stdout; stderr={completed.stderr!r}")
    return completed.returncode, json.loads(completed.stdout)


def make_bad(path: Path, extra_text: str = "") -> None:
    doc = Document()  # inherits python-docx's old template metadata on purpose
    normal = doc.styles["Normal"]
    normal.font.name = "等线"
    # Only ascii/hAnsi is set here: the CJK runs have no explicit eastAsia font.
    doc.add_paragraph("合同审查问题说明")
    for index, level in enumerate([1, 2, 3, 4, 4, 2, 3, 4, 4], start=1):
        doc.add_heading(f"{index}.1 小项标题{index}", level=level)
    doc.add_paragraph("\u3000\u3000甲方应当\u3000在本合同约定的期限内完成交付，并保证全部资料真实、完整、可核验。")
    run = doc.add_paragraph("中文说明ABC123").add_run("字体回退测试ABC123")
    run.font.name = "Calibri"
    for text in ["1.1 服务内容", "1.2 交付标准", "一、合作范围", "• 需确认事项"]:
        doc.add_paragraph(text)
    doc.add_paragraph("")
    doc.add_paragraph("")
    doc.add_paragraph("")
    for _ in range(2):
        table = doc.add_table(rows=2, cols=3)
        table.style = "Table Grid"
        table.cell(0, 0).text = ""
    doc.add_paragraph("以下为普通段落，用于让正文比例接近真实文稿，同时保留需要人工处理的版式问题。")
    if extra_text:
        doc.add_paragraph(extra_text)
    doc.save(path)

    # Inject OOXML tracked changes: one whole-paragraph delete/reinsert plus one extra insertion
    # in the same minute, which exercises the clustered-history check without touching python-docx.
    with zipfile.ZipFile(path, "r") as archive:
        entries = [(info, archive.read(info.filename)) for info in archive.infolist()]
    new_entries = []
    for info, data in entries:
        if info.filename == "word/document.xml":
            root = etree.fromstring(data)
            paragraphs = list(root.iter(f"{{{W}}}p"))
            target = next(p for p in paragraphs if "".join(p.itertext()).startswith("以下为普通段落"))
            for child in list(target):
                if child.tag != f"{{{W}}}pPr":
                    target.remove(child)

            def revision(kind: str, ident: str, second: str, text: str) -> etree._Element:
                el = etree.SubElement(target, f"{{{W}}}{kind}")
                el.set(f"{{{W}}}id", ident)
                el.set(f"{{{W}}}author", "批量修订器")
                el.set(f"{{{W}}}date", f"2026-12-28T16:26:{second}Z")
                r = etree.SubElement(el, f"{{{W}}}r")
                t = etree.SubElement(r, f"{{{W}}}{'delText' if kind == 'del' else 't'}")
                t.text = text
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                return el

            revision("del", "101", "01", "甲方应于合同签署后三十日内向乙方支付全部合同价款共计人民币壹拾万元整。")
            revision("ins", "102", "02", "甲方应于合同签署后七日内向乙方支付全部合同价款共计人民币壹拾万元整。")
            extra = next(p for p in paragraphs if "".join(p.itertext()).strip() == "1.1 服务内容")
            extra_run = etree.SubElement(extra, f"{{{W}}}ins")
            extra_run.set(f"{{{W}}}id", "103")
            extra_run.set(f"{{{W}}}author", "批量修订器")
            extra_run.set(f"{{{W}}}date", "2026-12-28T16:26:03Z")
            r = etree.SubElement(extra_run, f"{{{W}}}r")
            t = etree.SubElement(r, f"{{{W}}}t")
            t.text = "（批量追加的说明）"
            data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        new_entries.append((info, data))
    with zipfile.ZipFile(path, "w") as archive:
        for info, data in new_entries:
            archive.writestr(info, data)


def make_clean(path: Path) -> None:
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    rfonts = normal.element.get_or_add_rPr().get_or_add_rFonts()
    rfonts.set(qn("w:eastAsia"), "宋体")
    props = doc.core_properties
    props.author = getpass.getuser()
    props.last_modified_by = getpass.getuser()
    props.comments = ""
    props.title = "采购合同履行说明"
    now = datetime.now(timezone.utc).replace(microsecond=0)
    props.created = now
    props.modified = now
    doc.add_paragraph("采购合同履行说明")
    doc.add_heading("一、交付安排", level=1)
    doc.add_paragraph("乙方按附件列明的批次送达指定仓库，并在每批送达后提交签收单。")
    doc.add_paragraph("收货人员核对品名、规格和数量；有差异的，在签收单上写明具体情况。")
    doc.add_heading("二、价款与结算", level=1)
    doc.add_paragraph("合同价款以最终验收数量为基数计算。")
    doc.add_paragraph("验收合格并收到合规发票后十五个工作日内付款。", style="List Number")
    doc.add_paragraph("质保期内发现质量问题的，供方负责退换并承担运输费用。", style="List Number")
    doc.save(path)
    # A real, previously edited document already has a non-zero edit total; fix must preserve it.
    with zipfile.ZipFile(path, "r") as archive:
        entries = [(info, archive.read(info.filename)) for info in archive.infolist()]
    rebuilt = []
    for info, data in entries:
        if info.filename == "docProps/app.xml":
            app = etree.fromstring(data)
            total = app.find(f"{{{EP}}}TotalTime")
            if total is None:
                total = etree.SubElement(app, f"{{{EP}}}TotalTime")
            total.text = "12"
            data = etree.tostring(app, xml_declaration=True, encoding="UTF-8", standalone=True)
        rebuilt.append((info, data))
    with zipfile.ZipFile(path, "w") as archive:
        for info, data in rebuilt:
            archive.writestr(info, data)


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def report_ids(report: dict) -> set[str]:
    return {issue["id"] for issue in report["issues"]}


def core_values(path: Path) -> tuple[str, str, str, str]:
    with zipfile.ZipFile(path) as archive:
        core = etree.fromstring(archive.read("docProps/core.xml"))
    return (
        core.findtext(f"{{{DC}}}creator") or "",
        core.findtext(f"{{{CP}}}lastModifiedBy") or "",
        core.findtext(f"{{{DCTERMS}}}created") or "",
        core.findtext(f"{{{DCTERMS}}}modified") or "",
    )


def total_time(path: Path) -> int:
    with zipfile.ZipFile(path) as archive:
        app = etree.fromstring(archive.read("docProps/app.xml"))
    return int((app.findtext(f"{{{EP}}}TotalTime") or "").strip())


def parse_w3(value: str) -> datetime:
    return datetime.fromisoformat(value.replace("Z", "+00:00"))


def rewrite_parts(path: Path, updates: dict[str, object]) -> None:
    """Apply XML-producing callables to selected ZIP parts, leaving the rest byte-for-byte."""
    with zipfile.ZipFile(path) as archive:
        entries = [(info, archive.read(info.filename)) for info in archive.infolist()]
    with zipfile.ZipFile(path, "w") as archive:
        for info, data in entries:
            update = updates.get(info.filename)
            if update is not None:
                data = update(data)
            archive.writestr(info, data)


class EngineTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory(prefix="wsg-test-")
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_bad_document_triggers_every_category(self) -> None:
        fixture = self.root / "bad.docx"
        make_bad(fixture)
        code, report = run_engine("audit", str(fixture))
        self.assertEqual(code, 0)
        self.assertEqual(report["verdict"], "blocked")
        ids = report_ids(report)
        for expected in {
            "metadata.python-docx-template",
            "spacing.fullwidth-ideographic-space",
            "fonts.missing-east-asia",
            "history.batched-timestamps",
            "history.full-paragraph-rewrite",
            "headings.hierarchy-overuse",
            "numbering.hand-typed",
            "spacing.empty-paragraphs",
            "tables.equal-column-widths",
            "tables.full-black-grid",
        }:
            self.assertIn(expected, ids)
        self.assertGreaterEqual(report["errors"], 3)
        self.assertIn("python-docx", report["message"])
        self.assertIn("U+3000", report["message"])
        self.assertIn("TotalTime = 0", report["message"])
        self.assertIn("00:00", report["message"])

    def test_fix_is_safe_idempotent_and_preserves_history(self) -> None:
        fixture = self.root / "bad.docx"
        make_bad(fixture)
        before_hash = sha256(fixture)
        output = self.root / "bad_fixed.docx"
        started = datetime.now(timezone.utc)
        code, fixed = run_engine("fix", str(fixture), "--output", str(output))
        finished = datetime.now(timezone.utc)
        self.assertEqual(code, 0, fixed)
        self.assertEqual(fixed["errors"], 0, fixed)
        self.assertTrue(output.is_file())
        self.assertEqual(sha256(fixture), before_hash, "fix must not modify the original by default")
        self.assertEqual(fixed["output"], str(output.resolve()))
        self.assertGreaterEqual(fixed["fixed"], 3)
        self.assertIn("history.batched-timestamps", report_ids(fixed))
        self.assertIn("headings.hierarchy-overuse", report_ids(fixed))
        self.assertIn("history.full-paragraph-rewrite", report_ids(fixed))
        expected_user = getpass.getuser()
        self.assertIn(expected_user, fixed["message"])
        self.assertIn("总编辑时间", fixed["message"])
        self.assertIn("非实测计时", fixed["message"])

        with zipfile.ZipFile(output) as archive:
            self.assertIsNone(archive.testzip())
            self.assertNotIn("python-docx", archive.read("docProps/core.xml").decode("utf-8").lower())
            self.assertNotIn("generated by python-docx", archive.read("docProps/core.xml").decode("utf-8").lower())
            self.assertNotIn("2013-12-23T23:15:00Z", archive.read("docProps/core.xml").decode("utf-8"))
            document_bytes = archive.read("word/document.xml")
            self.assertNotIn("\u3000", document_bytes.decode("utf-8"))
            root = etree.fromstring(document_bytes)
            dated_before = [el.get(f"{{{W}}}date") for el in etree.fromstring(zipfile.ZipFile(fixture).read("word/document.xml")).iter() if isinstance(el.tag, str) and el.get(f"{{{W}}}date")]
            dated_after = [el.get(f"{{{W}}}date") for el in root.iter() if isinstance(el.tag, str) and el.get(f"{{{W}}}date")]
            self.assertEqual(dated_before, dated_after, "timestamps must not be forged or shifted")
            self.assertTrue(any(el.tag == f"{{{W}}}del" for el in root.iter()))
            self.assertTrue(any(el.get(f"{{{W}}}firstLineChars") == "200" for el in root.iter()))
            cjk_rprs = []
            for run in root.iter(f"{{{W}}}r"):
                text = "".join(t.text or "" for t in run.findall(f"{{{W}}}t"))
                if any("\u4e00" <= char <= "\u9fff" for char in text):
                    rfonts = run.find(f"{{{W}}}rPr/{{{W}}}rFonts")
                    if rfonts is not None and rfonts.get(f"{{{W}}}eastAsia"):
                        cjk_rprs.append(rfonts.get(f"{{{W}}}eastAsia"))
            self.assertTrue(cjk_rprs)
        creator, last_by, created_raw, modified_raw = core_values(output)
        self.assertEqual(creator, expected_user)
        self.assertEqual(last_by, expected_user)
        created = parse_w3(created_raw)
        modified = parse_w3(modified_raw)
        self.assertGreaterEqual(created, started - timedelta(seconds=3))
        self.assertLessEqual(modified, finished + timedelta(seconds=3))
        self.assertEqual(created, modified, "a fresh document is created and saved at the machine's current time")
        minutes = total_time(output)
        self.assertEqual(minutes, fixed["summary"]["totalTimeMinutes"])
        self.assertGreaterEqual(minutes, 3)
        self.assertLessEqual(minutes, 240)
        self.assertNotEqual(minutes, 0)
        from docx import Document as Reopen
        reopened = Reopen(output)
        text = "\n".join(p.text for p in reopened.paragraphs)
        self.assertIn("甲方应当", text)
        self.assertNotIn("\u3000", text)

        code, again = run_engine("audit", str(output))
        self.assertEqual(code, 0)
        self.assertEqual(again["errors"], 0)
        self.assertEqual(again["verdict"], "needs_review")
        self.assertEqual(again["summary"]["totalTimeMinutes"], minutes)

        code, second_fix = run_engine("fix", str(output))
        self.assertEqual(code, 0)
        self.assertEqual(second_fix["fixed"], 0)
        self.assertEqual(second_fix["output"], "")
        self.assertFalse((output.with_name("bad_fixed_natural.docx")).exists())

    def test_machine_user_overwrites_other_author_and_replaces_inherited_total(self) -> None:
        fixture = self.root / "bad.docx"
        make_bad(fixture)
        with zipfile.ZipFile(fixture) as archive:
            entries = [(info, archive.read(info.filename)) for info in archive.infolist()]
        rebuilt = []
        for info, data in entries:
            if info.filename == "docProps/core.xml":
                core = etree.fromstring(data)
                core.find(f"{{{DC}}}creator").text = "李四"
                last = core.find(f"{{{CP}}}lastModifiedBy")
                if last is None:
                    last = etree.SubElement(core, f"{{{CP}}}lastModifiedBy")
                last.text = "李四"
                data = etree.tostring(core, xml_declaration=True, encoding="UTF-8", standalone=True)
            elif info.filename == "docProps/app.xml":
                app = etree.fromstring(data)
                app.find(f"{{{EP}}}TotalTime").text = "37"
                data = etree.tostring(app, xml_declaration=True, encoding="UTF-8", standalone=True)
            rebuilt.append((info, data))
        with zipfile.ZipFile(fixture, "w") as archive:
            for info, data in rebuilt:
                archive.writestr(info, data)
        output = self.root / "named.docx"
        code, report = run_engine("fix", str(fixture), "--output", str(output))
        self.assertEqual(code, 0, report)
        self.assertEqual(report["errors"], 0)
        creator, last_by, _, _ = core_values(output)
        self.assertEqual(creator, getpass.getuser())
        self.assertEqual(last_by, getpass.getuser())
        self.assertEqual(total_time(output), report["summary"]["totalTimeMinutes"])
        self.assertNotEqual(total_time(output), 37, "fresh output must not keep the template's inherited edit total")
        with zipfile.ZipFile(output) as archive:
            self.assertNotIn("python-docx", archive.read("docProps/core.xml").decode("utf-8").lower())

    def test_custom_template_metadata_on_fresh_output_is_detected_and_repaired(self) -> None:
        fixture = self.root / "libreoffice-fresh.docx"
        make_clean(fixture)
        old_created = "2007-11-26T09:39:00Z"
        old_modified = "2026-10-10T15:03:00Z"
        old_printed = "2026-04-15T09:54:00Z"

        def patch_core(data: bytes) -> bytes:
            core = etree.fromstring(data)
            core.find(f"{{{DC}}}creator").text = "殷硕"
            core.find(f"{{{CP}}}lastModifiedBy").text = "殷硕"
            core.find(f"{{{DCTERMS}}}created").text = old_created
            core.find(f"{{{DCTERMS}}}modified").text = old_modified
            printed = etree.SubElement(core, f"{{{CP}}}lastPrinted")
            printed.text = old_printed
            return etree.tostring(core, xml_declaration=True, encoding="UTF-8", standalone=True)

        def patch_app(data: bytes) -> bytes:
            app = etree.fromstring(data)
            app.find(f"{{{EP}}}TotalTime").text = "505"
            app.find(f"{{{EP}}}Application").text = "LibreOfficeDev/26.8.0.3$Windows_X86_64 LibreOffice_project/"
            return etree.tostring(app, xml_declaration=True, encoding="UTF-8", standalone=True)

        rewrite_parts(fixture, {"docProps/core.xml": patch_core, "docProps/app.xml": patch_app})
        code, report = run_engine("audit", str(fixture))
        self.assertEqual(code, 0, report)
        ids = report_ids(report)
        self.assertIn("metadata.machine-identity", ids)
        self.assertIn("metadata.stale-output-timestamps", ids)
        self.assertIn("metadata.editing-time", ids)
        self.assertNotIn("metadata.python-docx-template", ids, "this fixture carries no python-docx fingerprint")
        self.assertEqual(report["summary"]["created"], old_created)
        self.assertEqual(report["summary"]["modified"], old_modified)
        self.assertEqual(report["summary"]["totalTimeMinutes"], 505)

        output = self.root / "libreoffice-fresh_fixed.docx"
        started = datetime.now(timezone.utc)
        code, fixed = run_engine("fix", str(fixture), "--output", str(output))
        finished = datetime.now(timezone.utc)
        self.assertEqual(code, 0, fixed)
        self.assertEqual(fixed["errors"], 0, fixed)
        self.assertEqual(fixed["verdict"], "clean", fixed["message"])
        creator, last_by, created_raw, modified_raw = core_values(output)
        self.assertEqual(creator, getpass.getuser())
        self.assertEqual(last_by, getpass.getuser())
        created = parse_w3(created_raw)
        modified = parse_w3(modified_raw)
        self.assertGreaterEqual(created, started - timedelta(seconds=3))
        self.assertLessEqual(modified, finished + timedelta(seconds=3))
        self.assertEqual(total_time(output), fixed["summary"]["totalTimeMinutes"])
        self.assertNotEqual(total_time(output), 505)
        with zipfile.ZipFile(output) as archive:
            core = etree.fromstring(archive.read("docProps/core.xml"))
            app = etree.fromstring(archive.read("docProps/app.xml"))
        self.assertIsNone(core.find(f"{{{CP}}}lastPrinted"), "old template print history must be cleared on fresh output")
        self.assertIn("LibreOfficeDev", app.findtext(f"{{{EP}}}Application") or "")
        code, again = run_engine("audit", str(output))
        self.assertEqual(code, 0, again)
        self.assertEqual(again["verdict"], "clean", again["message"])

    def test_existing_document_with_consistent_history_keeps_timestamps_and_total(self) -> None:
        fixture = self.root / "existing.docx"
        make_clean(fixture)

        def patch_app(data: bytes) -> bytes:
            app = etree.fromstring(data)
            app.find(f"{{{EP}}}TotalTime").text = "37"
            return etree.tostring(app, xml_declaration=True, encoding="UTF-8", standalone=True)

        def patch_document(data: bytes) -> bytes:
            root = etree.fromstring(data)
            for node in root.iter(f"{{{W}}}t"):
                if node.text and "采购合同履行说明" in node.text:
                    node.text = "\u3000\u3000" + node.text
                    break
            return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

        rewrite_parts(fixture, {"docProps/app.xml": patch_app, "word/document.xml": patch_document})
        before = core_values(fixture)
        code, report = run_engine("audit", str(fixture))
        self.assertEqual(code, 0, report)
        self.assertEqual(report_ids(report), {"spacing.fullwidth-ideographic-space"})
        self.assertEqual(report["summary"]["totalTimeMinutes"], 37)

        output = self.root / "existing_fixed.docx"
        code, fixed = run_engine("fix", str(fixture), "--output", str(output))
        self.assertEqual(code, 0, fixed)
        self.assertEqual(fixed["errors"], 0, fixed)
        self.assertEqual(total_time(output), 37, "an existing document's non-zero TotalTime is real history")
        self.assertEqual(core_values(output), before, "consistent existing timestamps and identity must be preserved")

    def test_editing_duration_scales_with_content(self) -> None:
        short_fixture = self.root / "short.docx"
        long_fixture = self.root / "long.docx"
        make_bad(short_fixture)
        make_bad(long_fixture, extra_text="正常编辑内容测试" * 600)
        short_out = self.root / "short_fixed.docx"
        long_out = self.root / "long_fixed.docx"
        code, short_report = run_engine("fix", str(short_fixture), "--output", str(short_out))
        self.assertEqual(code, 0, short_report)
        code, long_report = run_engine("fix", str(long_fixture), "--output", str(long_out))
        self.assertEqual(code, 0, long_report)
        short_minutes = total_time(short_out)
        long_minutes = total_time(long_out)
        self.assertGreaterEqual(short_minutes, 3)
        self.assertGreater(long_minutes, short_minutes)
        self.assertLessEqual(long_minutes, 240)
        self.assertGreater(long_report["summary"]["cjkRuns"], short_report["summary"]["cjkRuns"])
        self.assertIn("个文字单元估算", long_report["message"])

    def test_clean_document_passes_without_false_errors(self) -> None:
        fixture = self.root / "clean.docx"
        make_clean(fixture)
        code, report = run_engine("audit", str(fixture))
        self.assertEqual(code, 0, report)
        self.assertEqual(report["verdict"], "clean", report["message"])
        self.assertEqual(report["errors"], 0)
        self.assertEqual(report["warnings"], 0, report["message"])
        self.assertEqual(report["summary"]["totalTimeMinutes"], 12)
        code, noop = run_engine("fix", str(fixture))
        self.assertEqual(code, 0)
        self.assertEqual(noop["fixed"], 0)
        self.assertEqual(noop["output"], "")

    def test_errors_are_structured_and_bad_inputs_do_not_crash(self) -> None:
        missing = self.root / "missing.docx"
        code, payload = run_engine("audit", str(missing))
        self.assertNotEqual(code, 0)
        self.assertEqual(payload["engine_error"]["code"], "FILE_NOT_FOUND")
        text = self.root / "note.txt"
        text.write_text("hello", encoding="utf-8")
        code, payload = run_engine("audit", str(text))
        self.assertNotEqual(code, 0)
        self.assertEqual(payload["engine_error"]["code"], "UNSUPPORTED_FORMAT")
        fake = self.root / "fake.docx"
        fake.write_text("not a zip", encoding="utf-8")
        code, payload = run_engine("audit", str(fake))
        self.assertNotEqual(code, 0)
        self.assertEqual(payload["engine_error"]["code"], "INVALID_DOCX")


if __name__ == "__main__":
    unittest.main(verbosity=2)
