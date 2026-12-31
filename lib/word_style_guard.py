#!/usr/bin/env python3
"""Audit and safely normalise a .docx against common machine-template tells.

The engine is intentionally dependency-light: it edits OOXML parts directly and copies every
other ZIP entry byte-for-byte. It uses the real machine login name and machine clock for fresh
template metadata, estimates TotalTime from content, and never invents a reviewer or revision timestamp.
"""
from __future__ import annotations

import argparse
import getpass
import json
import math
import os
import re
import sys
import tempfile
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime, timezone
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

from lxml import etree

# ---------------------------------------------------------------------------
# OOXML names
# ---------------------------------------------------------------------------

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC_NS = "http://purl.org/dc/elements/1.1/"
DCTERMS_NS = "http://purl.org/dc/terms/"
XSI_NS = "http://www.w3.org/2001/XMLSchema-instance"
EP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
XML_NS = "http://www.w3.org/XML/1998/namespace"
CORE_PART = "docProps/core.xml"
APP_PART = "docProps/app.xml"
DOCUMENT_PART = "word/document.xml"
STYLES_PART = "word/styles.xml"


def w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def cp(tag: str) -> str:
    return f"{{{CP_NS}}}{tag}"


def dc(tag: str) -> str:
    return f"{{{DC_NS}}}{tag}"


def dcterms(tag: str) -> str:
    return f"{{{DCTERMS_NS}}}{tag}"


def ep(tag: str) -> str:
    return f"{{{EP_NS}}}{tag}"


TEXT_PART_RE = re.compile(r"^word/(?:document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$")
CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
EDIT_UNIT_RE = re.compile(r"[A-Za-z0-9]|[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
IDEOGRAPHIC_SPACE = "\u3000"
PARSER = etree.XMLParser(resolve_entities=False, no_network=True, remove_blank_text=False, huge_tree=False)

# A deliberately simple, deterministic estimate for app.xml <TotalTime> (whole minutes).
# It is NOT measured usage telemetry: it gives a freshly generated template a plausible
# duration instead of Word's conspicuous 00:00. Existing non-zero totals are never changed.
EDIT_UNITS_PER_MINUTE = 120
EDIT_BASE_OVERHEAD_MINUTES = 2
EDIT_TABLE_OVERHEAD_CAP_MINUTES = 8
EDIT_MIN_MINUTES = 3
EDIT_MAX_MINUTES = 240
FRESH_METADATA_TOLERANCE_SECONDS = 300
RECENT_OUTPUT_WINDOW_SECONDS = 24 * 60 * 60
AFTER_TOTAL_TIME = {
    "HiddenSlides", "MMClips", "ScaleCrop", "HeadingPairs", "TitlesOfParts",
    "LinksUpToDate", "CharactersWithSpaces", "SharedDoc", "HyperlinkBase",
    "HLinks", "HyperlinksChanged", "DigSig", "Application", "AppVersion", "DocSecurity",
}

REVISION_TAGS = {
    "ins", "del", "moveFrom", "moveTo",
    "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "tblGridChange",
    "trPrChange", "tcPrChange", "numberingChange",
    "cellIns", "cellDel", "cellMerge", "customXmlInsRangeStart", "customXmlDelRangeStart",
}
TEMPLATE_STAMPS = {
    "2013-12-23t23:15:00z",
    "2013-12-24t07:15:00z",
    "2013-12-24t07:15:00",
    "2013-12-23t23:15:00",
}
CORE_PYTHON_FIELDS = (
    ("creator", dc("creator")),
    ("title", dc("title")),
    ("subject", dc("subject")),
    ("description", dc("description")),
    ("keywords", cp("keywords")),
    ("lastModifiedBy", cp("lastModifiedBy")),
    ("category", cp("category")),
    ("contentStatus", cp("contentStatus")),
    ("identifier", dc("identifier")),
    ("language", dc("language")),
    ("version", cp("version")),
)


class GuardError(Exception):
    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code = code
        self.message = message


@dataclass
class Issue:
    id: str
    severity: str  # "error" or "warning"
    category: str
    title: str
    message: str
    fixable: bool = False
    evidence: list[str] = field(default_factory=list)

    def as_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "severity": self.severity,
            "category": self.category,
            "title": self.title,
            "message": self.message,
            "fixable": self.fixable,
            "evidence": self.evidence,
        }


def snippet(text: str, limit: int = 34) -> str:
    clean = re.sub(r"[\r\n\t]+", " ", text)
    clean = re.sub(r" {2,}", " ", clean).strip()
    return clean if len(clean) <= limit else clean[: limit - 1] + "…"


def parse_xml(data: bytes, part: str) -> etree._Element:
    try:
        return etree.fromstring(data, parser=PARSER)
    except etree.XMLSyntaxError as exc:
        raise GuardError("INVALID_XML", f"{part} 不是有效的 XML：{exc}") from exc


def to_xml(root: etree._Element) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ---------------------------------------------------------------------------
# Package and styles
# ---------------------------------------------------------------------------


def validate_source(path_text: str) -> Path:
    path = Path(path_text).expanduser().resolve()
    if path.suffix.lower() != ".docx":
        raise GuardError("UNSUPPORTED_FORMAT", "只支持未加密的 .docx 文件；.doc / .docm / .dotx 请先另存为 .docx。")
    if not path.is_file():
        raise GuardError("FILE_NOT_FOUND", f"找不到文件：{path}")
    return path


def read_entries(path: Path) -> list[tuple[zipfile.ZipInfo, bytes]]:
    try:
        with zipfile.ZipFile(path, "r") as archive:
            infos = archive.infolist()
            names = {info.filename for info in infos}
            if DOCUMENT_PART not in names:
                raise GuardError("NOT_A_WORD_DOCUMENT", "压缩包内缺少 word/document.xml，不是有效的 Word .docx。")
            return [(info, archive.read(info.filename)) for info in infos]
    except zipfile.BadZipFile as exc:
        raise GuardError("INVALID_DOCX", "无法读取 .docx：文件不是有效的 ZIP/OOXML 包，可能已加密或损坏。") from exc


def entries_map(entries: list[tuple[zipfile.ZipInfo, bytes]]) -> dict[str, bytes]:
    return {info.filename: data for info, data in entries}


@dataclass
class StyleInfo:
    type: str | None
    name: str
    based_on: str | None
    rfonts: etree._Element | None
    paragraph_properties: etree._Element | None
    outline_level: str | None


class Styles:
    def __init__(self, entries: dict[str, bytes]):
        self.styles: dict[str, StyleInfo] = {}
        self.default_paragraph: str | None = None
        data = entries.get(STYLES_PART)
        if data is None:
            return
        root = parse_xml(data, STYLES_PART)
        for style in root.findall(w("style")):
            style_id = style.get(w("styleId"))
            if not style_id:
                continue
            name_el = style.find(w("name"))
            based_el = style.find(w("basedOn"))
            ppr = style.find(w("pPr"))
            rpr = style.find(w("rPr"))
            outline = None
            if ppr is not None and ppr.find(w("outlineLvl")) is not None:
                outline = ppr.find(w("outlineLvl")).get(w("val"))
            info = StyleInfo(
                type=style.get(w("type")),
                name=(name_el.get(w("val")) if name_el is not None else "") or "",
                based_on=(based_el.get(w("val")) if based_el is not None else None),
                rfonts=(rpr.find(w("rFonts")) if rpr is not None else None),
                paragraph_properties=ppr,
                outline_level=outline,
            )
            self.styles[style_id] = info
            if style.get(w("type")) == "paragraph" and style.get(w("default")) in {"1", "true", "on"}:
                self.default_paragraph = style_id

    def chain(self, style_id: str | None) -> list[StyleInfo]:
        result: list[StyleInfo] = []
        seen: set[str] = set()
        current = style_id
        while current and current not in seen and current in self.styles:
            seen.add(current)
            info = self.styles[current]
            result.append(info)
            current = info.based_on
        return result

    def name_of(self, style_id: str | None) -> str:
        if style_id and style_id in self.styles:
            return self.styles[style_id].name
        return ""

    def paragraph_style_id(self, paragraph: etree._Element | None) -> str | None:
        if paragraph is None:
            return self.default_paragraph
        ppr = paragraph.find(w("pPr"))
        if ppr is not None:
            style = ppr.find(w("pStyle"))
            if style is not None and style.get(w("val")):
                return style.get(w("val"))
        return self.default_paragraph

    def heading_level(self, paragraph: etree._Element) -> int | None:
        ppr = paragraph.find(w("pPr"))
        if ppr is not None:
            direct = ppr.find(w("outlineLvl"))
            if direct is not None:
                val = direct.get(w("val"))
                if val is not None and val.isdigit() and 0 <= int(val) <= 8:
                    return int(val) + 1
        for info in self.chain(self.paragraph_style_id(paragraph)):
            match = re.match(r"^(?:heading|标题)\s*([1-9])$", info.name.strip(), re.I)
            if match:
                return int(match.group(1))
            match = re.match(r"^Heading([1-9])$", info.name.strip(), re.I)
            if match:
                return int(match.group(1))
            if info.outline_level is not None and info.outline_level.isdigit() and 0 <= int(info.outline_level) <= 8:
                return int(info.outline_level) + 1
        return None


def rfonts_has_east_asia(rfonts: etree._Element | None) -> bool:
    if rfonts is None:
        return False
    return bool((rfonts.get(w("eastAsia")) or "").strip() or (rfonts.get(w("eastAsiaTheme")) or "").strip())


def run_has_east_asia(run: etree._Element, styles: Styles) -> bool:
    rpr = run.find(w("rPr"))
    if rpr is not None:
        if rfonts_has_east_asia(rpr.find(w("rFonts"))):
            return True
        rstyle = rpr.find(w("rStyle"))
        if rstyle is not None:
            for info in styles.chain(rstyle.get(w("val"))):
                if rfonts_has_east_asia(info.rfonts):
                    return True
    paragraph = next(run.iterancestors(w("p")), None)
    for info in styles.chain(styles.paragraph_style_id(paragraph)):
        if rfonts_has_east_asia(info.rfonts):
            return True
    # docDefaults only supplies the neutral theme fallback. It does not make the intended
    # Chinese font explicit, so it deliberately does not satisfy this check.
    return False


def insert_rfonts(rpr: etree._Element, rfonts: etree._Element) -> None:
    rstyle = rpr.find(w("rStyle"))
    if rstyle is not None:
        rpr.insert(rpr.index(rstyle) + 1, rfonts)
    else:
        rpr.insert(0, rfonts)


def ensure_run_east_asia(run: etree._Element, font: str) -> None:
    rpr = run.find(w("rPr"))
    if rpr is None:
        rpr = etree.Element(w("rPr"))
        run.insert(0, rpr)
    rfonts = rpr.find(w("rFonts"))
    if rfonts is None:
        rfonts = etree.Element(w("rFonts"))
        insert_rfonts(rpr, rfonts)
    if not (rfonts.get(w("eastAsia")) or "").strip() and not (rfonts.get(w("eastAsiaTheme")) or "").strip():
        rfonts.set(w("eastAsia"), font)


# ---------------------------------------------------------------------------
# Audit checks
# ---------------------------------------------------------------------------


def text_part_names(entries: dict[str, bytes]) -> list[str]:
    return sorted(name for name in entries if TEXT_PART_RE.match(name))


@dataclass(frozen=True)
class EditEstimate:
    minutes: int
    units: int
    tables: int


def machine_username() -> str:
    """Return the real account name of the machine running this process."""
    try:
        value = getpass.getuser().strip()
    except Exception:
        value = ""
    if not value:
        for key in ("USERNAME", "USER", "LOGNAME"):
            candidate = os.environ.get(key, "").strip()
            if candidate:
                value = candidate
                break
    if not value:
        raise GuardError("MACHINE_USER_UNAVAILABLE", "无法读取当前机器的登录用户名，未写入作者，也未改动任何文件。")
    return value


def estimate_editing_minutes(entries: dict[str, bytes]) -> EditEstimate:
    """Estimate a plausible whole-minute editing duration from visible document content."""
    document = parse_xml(entries[DOCUMENT_PART], DOCUMENT_PART)
    tables = len(list(document.iter(w("tbl"))))
    units = 0
    for name in text_part_names(entries):
        if name == "word/comments.xml":
            continue
        root = document if name == DOCUMENT_PART else parse_xml(entries[name], name)
        for node in root.iter(w("t")):
            units += len(EDIT_UNIT_RE.findall(node.text or ""))
    overhead = EDIT_BASE_OVERHEAD_MINUTES + min(EDIT_TABLE_OVERHEAD_CAP_MINUTES, tables)
    minutes = math.ceil(units / EDIT_UNITS_PER_MINUTE) + overhead
    minutes = max(EDIT_MIN_MINUTES, min(EDIT_MAX_MINUTES, minutes))
    return EditEstimate(minutes=minutes, units=units, tables=tables)


def read_total_time_minutes(app_root: etree._Element) -> int | None:
    el = app_root.find(ep("TotalTime"))
    raw = (el.text or "").strip() if el is not None else ""
    return int(raw) if raw.isdigit() else None


def read_core_text(root: etree._Element, tag: str) -> str:
    el = root.find(tag)
    return (el.text or "").strip() if el is not None else ""


def stamp_key(value: str) -> str:
    return value.strip().lower().replace(".000z", "z")


def format_machine_epoch(value: float) -> str:
    return datetime.fromtimestamp(value).astimezone().strftime("%Y-%m-%d %H:%M:%S %z")


def filesystem_birth_and_mtime(path_text: str | None) -> tuple[float | None, float | None]:
    """Return when this file was created and last written on this machine, when available."""
    if not path_text:
        return None, None
    try:
        stat = os.stat(path_text)
    except OSError:
        return None, None
    birth = getattr(stat, "st_birthtime", None)
    if birth is None:
        # On platforms without st_birthtime, ctime is the closest available creation signal.
        birth = stat.st_ctime
    return float(birth), float(stat.st_mtime)


def audit_metadata(entries: dict[str, bytes], file_path: str | None = None) -> tuple[list[Issue], dict[str, Any]]:
    info: dict[str, Any] = {}
    core_data = entries.get(CORE_PART)
    if core_data is None:
        return [], info
    root = parse_xml(core_data, CORE_PART)
    stamps: dict[str, str] = {}
    for label, tag in (
        ("created", dcterms("created")),
        ("modified", dcterms("modified")),
        ("lastPrinted", cp("lastPrinted")),
    ):
        stamps[label] = read_core_text(root, tag)
    info.update(stamps)
    try:
        current_user: str | None = machine_username()
    except GuardError:
        current_user = None
    if current_user:
        info["machineUser"] = current_user

    template_evidence: list[str] = []
    for label, tag in CORE_PYTHON_FIELDS:
        value = read_core_text(root, tag)
        if "python-docx" in value.lower():
            template_evidence.append(f"{label} = {value!r}" if label != "creator" else f"creator = {value!r}")
    for label in ("created", "modified", "lastPrinted"):
        if stamps[label] and stamp_key(stamps[label]) in TEMPLATE_STAMPS:
            template_evidence.append(f"{label} = {stamps[label]}（python-docx 模板的旧时间戳）")
    app_data = entries.get(APP_PART)
    total_time: int | None = None
    if app_data is not None:
        app_root = parse_xml(app_data, APP_PART)
        for node in app_root.iter():
            if isinstance(node.tag, str) and node.text and "python-docx" in node.text.lower():
                template_evidence.append(f"app.xml/{etree.QName(node).localname} = {node.text.strip()!r}")
        total_time = read_total_time_minutes(app_root)
        if total_time is not None:
            info["totalTimeMinutes"] = total_time

    identity_evidence: list[str] = []
    if current_user:
        for label, tag in (("creator", dc("creator")), ("lastModifiedBy", cp("lastModifiedBy"))):
            value = read_core_text(root, tag)
            if value != current_user:
                identity_evidence.append(f"{label} = {value!r}（当前机器用户名是 {current_user!r}）")

    created_epoch = parse_stamp(stamps["created"])
    modified_epoch = parse_stamp(stamps["modified"])
    birth_epoch, mtime_epoch = filesystem_birth_and_mtime(file_path)
    freshness_evidence: list[str] = []
    if created_epoch is None:
        freshness_evidence.append("created 缺失（全新输出应有实际创建时间）")
    elif birth_epoch is not None and abs(created_epoch - birth_epoch) > FRESH_METADATA_TOLERANCE_SECONDS:
        freshness_evidence.append(
            f"created = {stamps['created']}，但文件首次生成于本机 {format_machine_epoch(birth_epoch)}（明显早于本次输出）"
        )
    elif stamps["created"] and stamp_key(stamps["created"]) in TEMPLATE_STAMPS:
        freshness_evidence.append(f"created = {stamps['created']}（模板旧时间，不是本次输出时间）")
    if modified_epoch is None:
        freshness_evidence.append("modified 缺失（全新输出应有本次保存时间）")
    elif mtime_epoch is not None and abs(modified_epoch - mtime_epoch) > FRESH_METADATA_TOLERANCE_SECONDS:
        freshness_evidence.append(
            f"modified = {stamps['modified']}，但文件最后写入本机是 {format_machine_epoch(mtime_epoch)}（保存时间沿用了旧值）"
        )
    elif stamps["modified"] and stamp_key(stamps["modified"]) in TEMPLATE_STAMPS:
        freshness_evidence.append(f"modified = {stamps['modified']}（模板旧时间，不是本次保存时间）")

    recent_file = birth_epoch is not None and (datetime.now().timestamp() - birth_epoch) <= RECENT_OUTPUT_WINDOW_SECONDS
    needs_fresh_metadata = bool(freshness_evidence) or (
        recent_file and (bool(identity_evidence) or bool(template_evidence))
    )
    info["needsFreshMetadata"] = needs_fresh_metadata

    editing_time_evidence: list[str] = []
    estimate = estimate_editing_minutes(entries)
    info["estimatedEditingMinutes"] = estimate.minutes
    if total_time is None:
        editing_time_evidence.append(f"app.xml/TotalTime 缺失（Word 属性“总编辑时间”应为约 {estimate.minutes} 分钟）")
    elif total_time == 0:
        editing_time_evidence.append(f"app.xml/TotalTime = 0（Word 属性“总编辑时间”显示为 00:00；按内容约 {estimate.minutes} 分钟）")
    elif needs_fresh_metadata and total_time != estimate.minutes:
        editing_time_evidence.append(
            f"app.xml/TotalTime = {total_time} 分钟（沿用了模板或旧稿的累计值；按本文约 {estimate.units} 个文字单元估算应约 {estimate.minutes} 分钟）"
        )

    if needs_fresh_metadata and stamps["lastPrinted"]:
        freshness_evidence.append(f"lastPrinted = {stamps['lastPrinted']}（模板的旧打印记录，全新输出应清除）")

    issues: list[Issue] = []
    if template_evidence:
        issues.append(Issue(
            id="metadata.python-docx-template",
            severity="error",
            category="metadata",
            title="Word 属性里残留 python-docx 模板指纹",
            message=(
                "作者/备注/旧版默认时间/总编辑时间 00:00 会直接暴露机器生成痕迹。修复会把作者和最后修改者设为当前机器的真实登录用户名，"
                "首次输出会把模板默认创建/修改时间改为当前机器时间，清除占位备注，并按文档内容估算总编辑时间；"
                "不会编造审阅人或修订历史。"
            ),
            fixable=True,
            evidence=template_evidence,
        ))
    if identity_evidence:
        issues.append(Issue(
            id="metadata.machine-identity",
            severity="error",
            category="metadata",
            title="作者/最后修改者不是当前机器用户名",
            message=(
                f"本机输出应统一使用真实登录用户名 {current_user!r}，不能沿用参考模板作者或其他脚本写入的人名。"
                "修复会把 creator/lastModifiedBy 都改为当前机器用户名。"
            ),
            fixable=True,
            evidence=identity_evidence,
        ))
    if freshness_evidence:
        issues.append(Issue(
            id="metadata.stale-output-timestamps",
            severity="error",
            category="metadata",
            title="创建/保存时间沿用了模板，不是本次机器输出时间",
            message=(
                "使用自定义 Word 模板时，模板里的旧 created/modified 会被一起复制。"
                "首次创建的修复会用当前机器时间覆盖它们，并清除模板旧 lastPrinted；真正的既有文档保留其历史。"
            ),
            fixable=True,
            evidence=freshness_evidence,
        ))
    if editing_time_evidence:
        issues.append(Issue(
            id="metadata.editing-time",
            severity="error",
            category="metadata",
            title="总编辑时间不是正常的新稿时长",
            message=(
                "Word 的“总编辑时间”来自 app.xml/TotalTime。新稿为 0、缺失，或明显沿用了模板累计值时会显示成 00:00 或不合理的时长；"
                "修复会按正文字符与表格量估算正常分钟数。真正既有文档的合理非零值保留。"
            ),
            fixable=True,
            evidence=editing_time_evidence,
        ))
    return issues, info


def audit_fonts(entries: dict[str, bytes], styles: Styles) -> tuple[list[Issue], dict[str, Any]]:
    missing = 0
    total = 0
    parts: Counter[str] = Counter()
    samples: list[str] = []
    for name in text_part_names(entries):
        if name == "word/comments.xml":
            continue
        root = parse_xml(entries[name], name)
        for run in root.iter(w("r")):
            text = "".join((node.text or "") for node in run.findall(w("t")))
            if not text.strip() or not CJK_RE.search(text):
                continue
            total += 1
            if run_has_east_asia(run, styles):
                continue
            missing += 1
            parts[name] += 1
            if len(samples) < 3:
                samples.append(f"{name}：{snippet(text)!r}")
    info = {"cjkRuns": total, "missingEastAsiaRuns": missing}
    if not missing:
        return [], info
    evidence = [f"涉及 {missing} 个含中文的 run，分布：{', '.join(f'{k}×{v}' for k, v in parts.most_common(4))}"]
    evidence.extend(samples)
    return [Issue(
        id="fonts.missing-east-asia",
        severity="error",
        category="fonts",
        title="中文没有显式东亚字体，英数字与中文会各走一套回退",
        message=(
            "这些 run 只继承了模板的 theme 回退，未在 run 或段落/字符样式里显式设置 w:eastAsia。"
            "修复会在这些 run 上补齐 w:eastAsia；生成新稿时应在样式中统一同时设置 ascii/hAnsi/eastAsia。"
        ),
        fixable=True,
        evidence=evidence,
    )], info


def visible_t_nodes(paragraph: etree._Element) -> list[etree._Element]:
    nodes: list[etree._Element] = []
    for node in paragraph.iter(w("t")):
        parent = node.getparent()
        deleted = False
        while parent is not None and parent is not paragraph:
            if parent.tag == w("del"):
                deleted = True
                break
            parent = parent.getparent()
        if not deleted:
            nodes.append(node)
    return nodes


def audit_spaces(entries: dict[str, bytes]) -> tuple[list[Issue], dict[str, Any]]:
    total = 0
    leading = 0
    parts: Counter[str] = Counter()
    samples: list[str] = []
    for name in text_part_names(entries):
        root = parse_xml(entries[name], name)
        for node in root.iter(w("t")):
            text = node.text or ""
            count = text.count(IDEOGRAPHIC_SPACE)
            if count == 0:
                continue
            total += count
            parts[name] += count
            if text.lstrip(IDEOGRAPHIC_SPACE) != text:
                leading += min(count, len(text) - len(text.lstrip(IDEOGRAPHIC_SPACE)))
            if len(samples) < 3:
                samples.append(f"{name}：{snippet(text.replace(IDEOGRAPHIC_SPACE, '□'))!r}")
    info = {"ideographicSpaces": total, "leadingIdeographicSpaces": leading}
    if not total:
        return [], info
    evidence = [f"共 {total} 个全角 U+3000（显示为 □），其中段首缩进用途 {leading} 个；{', '.join(f'{k}×{v}' for k, v in parts.most_common(4))}"]
    evidence.extend(samples)
    return [Issue(
        id="spacing.fullwidth-ideographic-space",
        severity="error",
        category="spacing",
        title="正文混入了全角空格 U+3000",
        message=(
            "全角空格与半角空格肉眼难分，混排时缩进和间距会漂移。修复把段首的全角空格改为段落首行缩进"
            "（firstLineChars=200），其余全角空格改为普通半角空格；新稿应直接使用段落缩进、制表位或样式。"
        ),
        fixable=True,
        evidence=evidence,
    )], info


def parse_stamp(raw: str | None) -> float | None:
    if not raw:
        return None
    value = raw.strip()
    if value.endswith(("Z", "z")):
        value = value[:-1] + "+00:00"
    try:
        parsed = datetime.fromisoformat(value)
    except ValueError:
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.timestamp()


def clean_revision_text(text: str) -> str:
    return re.sub(r"\s+", "", text)


def live_text_outside_revisions(paragraph: etree._Element) -> str:
    pieces: list[str] = []
    for node in paragraph.iter(w("t")):
        parent = node.getparent()
        hidden = False
        while parent is not None and parent is not paragraph:
            if parent.tag in {w("ins"), w("del"), w("moveFrom"), w("moveTo")}:
                hidden = True
                break
            parent = parent.getparent()
        if not hidden:
            pieces.append(node.text or "")
    return "".join(pieces)


def revision_texts(paragraph: etree._Element) -> tuple[str, str]:
    deleted = "".join(
        paragraph.xpath(".//w:del//w:delText/text() | .//w:del//w:t/text() | .//w:moveFrom//w:t/text()", namespaces={"w": W_NS})
    )
    inserted = "".join(
        paragraph.xpath(".//w:ins//w:t/text() | .//w:moveTo//w:t/text()", namespaces={"w": W_NS})
    )
    return deleted, inserted


def audit_history(entries: dict[str, bytes]) -> tuple[list[Issue], dict[str, Any]]:
    events: list[tuple[float, str, str, str]] = []  # timestamp, author, kind, part
    for name in text_part_names(entries):
        root = parse_xml(entries[name], name)
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            qname = etree.QName(el)
            if qname.namespace != W_NS:
                continue
            local = qname.localname
            if local not in REVISION_TAGS and local != "comment":
                continue
            raw = el.get(w("date"))
            stamp = parse_stamp(raw)
            if stamp is None:
                continue
            author = el.get(w("author")) or ""
            events.append((stamp, author, "comment" if local == "comment" else local, name))
    issues: list[Issue] = []
    revisions = sum(1 for event in events if event[2] != "comment")
    comments = sum(1 for event in events if event[2] == "comment")
    info = {"trackedChanges": revisions, "comments": comments}
    if events:
        ordered = sorted(events)
        minute = Counter(datetime.fromtimestamp(ts, tz=timezone.utc).strftime("%Y-%m-%d %H:%M") for ts, *_ in ordered)
        second = Counter(datetime.fromtimestamp(ts, tz=timezone.utc).strftime("%Y-%m-%d %H:%M:%S") for ts, *_ in ordered)
        top_minute, minute_count = minute.most_common(1)[0]
        top_second, second_count = second.most_common(1)[0]
        span = ordered[-1][0] - ordered[0][0]
        # One tracked replacement naturally emits a <w:del> and a <w:ins> at nearly the
        # same instant, so two same-second records are not enough. Three or more records
        # in one minute/second, or a larger burst over a few minutes, are the real tells.
        suspicious = second_count >= 3 or minute_count >= 3 or (len(events) >= 5 and span <= 180)
        info["timestampSpanSeconds"] = round(span, 3)
        if suspicious:
            evidence = [
                f"带时间戳的修订/批注共 {len(events)} 条（修订 {revisions}、批注 {comments}）",
                f"最密集的一分钟 {top_minute} UTC 内有 {minute_count} 条；同一秒 {top_second} UTC 内有 {second_count} 条；总跨度 {span:.0f} 秒",
            ]
            issues.append(Issue(
                id="history.batched-timestamps",
                severity="warning",
                category="history",
                title="修订/批注时间戳高度聚集",
                message=(
                    "逐条人工审阅的修订通常分散；批量写入会在同一分钟甚至同一秒留下大量记录。"
                    "本工具不会修改时间戳或伪造审阅历史。请只保留真实需要的修订/批注；若是机器批量生成，应改为干净稿或由真实审阅者分次处理。"
                ),
                evidence=evidence,
            ))
    # Whole-paragraph delete + reinsert detection.
    pairs: list[str] = []
    document = parse_xml(entries[DOCUMENT_PART], DOCUMENT_PART)
    for paragraph in document.iter(w("p")):
        deleted, inserted = revision_texts(paragraph)
        d, i = clean_revision_text(deleted), clean_revision_text(inserted)
        if len(d) >= 20 and len(i) >= 20:
            ratio = SequenceMatcher(None, d, i, autojunk=False).ratio()
            if ratio >= 0.60:
                pairs.append(f"同段删除 {len(d)} 字 / 插入 {len(i)} 字，相似度 {ratio:.0%}：{snippet(d, 30)!r}")
    body = document.find(w("body"))
    if body is not None:
        paragraphs = [child for child in body if child.tag == w("p")]
        states: list[tuple[str, str, str]] = []
        for paragraph in paragraphs:
            deleted, inserted = revision_texts(paragraph)
            states.append((clean_revision_text(deleted), clean_revision_text(inserted), clean_revision_text(live_text_outside_revisions(paragraph))))
        for index in range(len(states) - 1):
            d, i, live = states[index]
            nxt_d, nxt_i, nxt_live = states[index + 1]
            if len(d) >= 20 and not i and not live and len(nxt_i) >= 20 and not nxt_d and not nxt_live:
                ratio = SequenceMatcher(None, d, nxt_i, autojunk=False).ratio()
                if ratio >= 0.60:
                    pairs.append(f"相邻整段先删后插：删 {len(d)} 字 / 插 {len(nxt_i)} 字，相似度 {ratio:.0%}：{snippet(d, 30)!r}")
    if pairs:
        issues.append(Issue(
            id="history.full-paragraph-rewrite",
            severity="warning",
            category="history",
            title="只改少量文字，却整段删除后重写",
            message=(
                "高相似度的整段删除+重插会制造大量红色修订，是批量生成修订的典型痕迹。"
                "请改为对真正变化的词句做最小范围修订，或直接交付无修订的干净稿；本工具不会自动重写修订历史。"
            ),
            evidence=pairs[:4],
        ))
        info["fullParagraphRewriteCandidates"] = len(pairs)
    return issues, info


MANUAL_PATTERNS = [
    re.compile(r"^\s*\d+(?:[.．]\d+)+(?:[\s、.．:：]*)"),  # 1.1 / 2.3.1
    re.compile(r"^\s*\d+\s*[、．)）]\s*"),  # 1. / 1、 / 1)
    re.compile(r"^\s*[（(]\s*(?:\d+|[一二三四五六七八九十百]+)\s*[）)]\s*"),  # （一） / (1)
    re.compile(r"^\s*[一二三四五六七八九十百]+[、.．]\s*"),  # 一、
    re.compile(r"^\s*[①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳]\s*"),
    re.compile(r"^\s*[•●▪■◆◇○◦·]\s*"),  # hand-typed bullets
    re.compile(r"^\s*[-*–—]\s+"),
    re.compile(r"^\s*[A-Za-z][.)）]\s+"),
]


def paragraph_has_numbering(paragraph: etree._Element, styles: Styles) -> bool:
    ppr = paragraph.find(w("pPr"))
    if ppr is not None:
        numpr = ppr.find(w("numPr"))
        if numpr is not None:
            num = numpr.find(w("numId"))
            return num is None or (num.get(w("val")) or "") not in {"", "0"}
    for info in styles.chain(styles.paragraph_style_id(paragraph)):
        props = info.paragraph_properties
        if props is not None and props.find(w("numPr")) is not None:
            num = props.find(w("numPr")).find(w("numId"))
            return num is None or (num.get(w("val")) or "") not in {"", "0"}
    return False


def is_visually_empty(paragraph: etree._Element) -> bool:
    for node in paragraph.iter(w("t")):
        if (node.text or "").strip():
            return False
    for tag in ("drawing", "pict", "object", "br", "cr", "sym", "sectPr"):
        if next(paragraph.iter(w(tag)), None) is not None:
            return False
    return True


def audit_body_layout(document: etree._Element, styles: Styles) -> tuple[list[Issue], list[Issue], list[Issue], dict[str, Any]]:
    issues_headings: list[Issue] = []
    issues_numbering: list[Issue] = []
    issues_empty: list[Issue] = []
    body = document.find(w("body"))
    if body is None:
        return issues_headings, issues_numbering, issues_empty, {}

    paragraphs = list(document.iter(w("p")))
    nonempty = 0
    headings: list[tuple[int, str]] = []
    for paragraph in paragraphs:
        text = "".join(visible_t_nodes_text(paragraph)).strip()
        if not text:
            continue
        nonempty += 1
        level = styles.heading_level(paragraph)
        if level is not None:
            headings.append((level, text))
    info: dict[str, Any] = {"nonEmptyParagraphs": nonempty, "headings": len(headings)}
    if headings and nonempty:
        ratio = len(headings) / nonempty
        deep = sum(1 for level, _ in headings if level >= 4)
        if (len(headings) >= 6 and ratio >= 0.35) or (len(headings) >= 12 and ratio >= 0.25) or (len(headings) >= 8 and deep >= 4):
            evidence = [f"{len(headings)} 个标题 / {nonempty} 个非空段落（{ratio:.0%}），其中四级及以下 {deep} 个"]
            evidence.extend(f"{'　' * (min(level, 4) - 1)}H{level} {snippet(text, 28)}" for level, text in headings[:4])
            issues_headings.append(Issue(
                id="headings.hierarchy-overuse",
                severity="warning",
                category="headings",
                title="标题样式过密，普通小项也被当成章节",
                message=(
                    "导航窗格里的密密麻麻的小黑块通常来自给每个小项调用 add_heading / 套 Heading 样式。"
                    "标题只留给真实章节；并列细项用列表或普通段落，层级按 H1→H2→H3 递进。本工具不自动改标题，请回到生成代码重排。"
                ),
                evidence=evidence,
            ))

    # Manual numbering and bullets in ordinary body paragraphs (not inside tables).
    manual_samples: list[str] = []
    manual_count = 0
    auto_count = 0
    for paragraph in paragraphs:
        if next(paragraph.iterancestors(w("tbl")), None) is not None:
            continue
        text = "".join(visible_t_nodes_text(paragraph)).strip()
        if not text:
            continue
        if paragraph_has_numbering(paragraph, styles):
            auto_count += 1
            continue
        # “一、交付安排” as a real Heading 1 is ordinary Chinese document structure,
        # not the undetected plain-text numbering this check looks for. A genuine
        # hand-typed sub-item appears in Normal/list paragraphs and is still caught.
        if styles.heading_level(paragraph) is not None:
            continue
        if any(pattern.search(text) for pattern in MANUAL_PATTERNS):
            manual_count += 1
            if len(manual_samples) < 4:
                manual_samples.append(snippet(text, 40))
    info["manualNumberingCandidates"] = manual_count
    info["autoNumberedParagraphs"] = auto_count
    if manual_count >= 3 or (manual_count >= 1 and auto_count >= 1):
        evidence = [f"检测到手打编号/项目符号的普通段落 {manual_count} 个；文档中使用 Word 自动编号的段落 {auto_count} 个"]
        evidence.extend(f"{sample!r}" for sample in manual_samples)
        issues_numbering.append(Issue(
            id="numbering.hand-typed",
            severity="warning",
            category="numbering",
            title="编号或项目符号靠手打纯文本",
            message=(
                "手打“1.1 / 一、/ •”再靠空格缩进，会与原合同的自动编号混用，换字体或缩进时对不齐。"
                "请改用 Word 自动编号（numbering / list style，或至少统一样式与悬挂缩进）；本工具不会猜测并强行重排编号。"
            ),
            evidence=evidence,
        ))

    # Empty paragraphs used to create vertical space.
    empties: list[int] = []
    direct_paragraphs = [child for child in body if child.tag == w("p")]
    for index, paragraph in enumerate(direct_paragraphs):
        if is_visually_empty(paragraph):
            empties.append(index)
    longest = 0
    current = 0
    previous = None
    for index in empties:
        if previous is not None and index == previous + 1:
            current += 1
        else:
            current = 1
        longest = max(longest, current)
        previous = index
    info["emptyTopLevelParagraphs"] = len(empties)
    info["longestEmptyRun"] = longest
    if longest >= 2 or len(empties) >= 4:
        issues_empty.append(Issue(
            id="spacing.empty-paragraphs",
            severity="warning",
            category="spacing",
            title="用空段落/狂敲回车撑间距",
            message=(
                "连续的空段落会在改字号、增删内容后留下大片空白。请改用段落样式的段前/段后、行距或分页符。"
                "封面等有意留白请人工确认；本工具不会擅自删除空段落，以免破坏版式。"
            ),
            evidence=[f"正文顶层空段落 {len(empties)} 个，最长连续 {longest} 个（按正文顶层第 1 段起算：{empties[:8]}）"],
        ))
    return issues_headings, issues_numbering, issues_empty, info


def visible_t_nodes_text(paragraph: etree._Element) -> list[str]:
    return [node.text or "" for node in visible_t_nodes(paragraph)]


def audit_tables(document: etree._Element, styles: Styles) -> tuple[list[Issue], dict[str, Any]]:
    uniform_tables = 0
    dense_tables = 0
    multi_col = 0
    uniform_samples: list[str] = []
    dense_samples: list[str] = []
    tables = list(document.iter(w("tbl")))
    for index, table in enumerate(tables, start=1):
        grid = table.find(w("tblGrid"))
        widths: list[int] = []
        if grid is not None:
            for column in grid.findall(w("gridCol")):
                raw = column.get(w("w"))
                if raw and raw.isdigit() and int(raw) > 0:
                    widths.append(int(raw))
        ncols = len(widths)
        if ncols == 0:
            first_row = table.find(w("tr"))
            ncols = len(first_row.findall(w("tc"))) if first_row is not None else 0
        if ncols >= 2:
            multi_col += 1
            if len(widths) == ncols and len(set(widths)) == 1:
                uniform_tables += 1
                if len(uniform_samples) < 3:
                    uniform_samples.append(f"第 {index} 个表格：{ncols} 列，每列都是 {widths[0]} twips")
        tblpr = table.find(w("tblPr"))
        style_name = ""
        dense = False
        if tblpr is not None:
            tblstyle = tblpr.find(w("tblStyle"))
            if tblstyle is not None:
                style_id = tblstyle.get(w("val"))
                style_name = f"{style_id or ''} {styles.name_of(style_id)}"
            normalized = re.sub(r"[\s_-]+", "", style_name.lower())
            if "tablegrid" in normalized or "网格型" in style_name:
                dense = True
            borders = tblpr.find(w("tblBorders"))
            if borders is not None:
                visible: dict[str, bool] = {}
                for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                    edge = borders.find(w(side))
                    val = (edge.get(w("val")) if edge is not None else "") or ""
                    visible[side] = val not in {"", "nil", "none", "clear"}
                if visible["insideH"] and visible["insideV"] and any(visible[s] for s in ("top", "left", "bottom", "right")):
                    dense = True
        if dense:
            dense_tables += 1
            if len(dense_samples) < 3:
                dense_samples.append(f"第 {index} 个表格：{ncols} 列，样式/边框={style_name.strip() or '显式全网格边框'}")
    info = {"tables": len(tables), "uniformColumnTables": uniform_tables, "denseGridTables": dense_tables}
    issues: list[Issue] = []
    if uniform_tables:
        issues.append(Issue(
            id="tables.equal-column-widths",
            severity="warning",
            category="tables",
            title="表格所有列强制等宽",
            message=(
                "等宽列不等于不可用，但新建表格直接套默认等宽常常让窄列文字被挤成竖排、宽列又留大片空白。"
                "请按每列内容的实际长度分配列宽。本工具无法在不看渲染结果的情况下安全重排列宽，请回到生成代码设置 gridCol / tcW。"
            ),
            evidence=[f"{uniform_tables}/{max(multi_col, 1)} 个多列表格所有列等宽"] + uniform_samples,
        ))
    if dense_tables:
        issues.append(Issue(
            id="tables.full-black-grid",
            severity="warning",
            category="tables",
            title="表格套用默认全网格黑框",
            message=(
                "所有单元格都被黑色网格线围住会显得像刚由脚本生成的草稿。除确需密集对照的数据表外，"
                "优先三线表或仅保留必要的横线，并按文档用途统一表头、对齐和边框。本工具不会擅自改表样式。"
            ),
            evidence=[f"{dense_tables}/{max(len(tables), 1)} 个表格使用 Table Grid / 全网格边框"] + dense_samples,
        ))
    return issues, info


# ---------------------------------------------------------------------------
# Safe fixes
# ---------------------------------------------------------------------------


def set_core_text(root: etree._Element, tag: str, value: str) -> bool:
    el = root.find(tag)
    if el is None:
        el = etree.SubElement(root, tag)
        if tag in {dcterms("created"), dcterms("modified")}:
            el.set(f"{{{XSI_NS}}}type", "dcterms:W3CDTF")
    old = el.text or ""
    if old == value:
        return False
    el.text = value
    return True


def remove_core_element(root: etree._Element, tag: str) -> bool:
    el = root.find(tag)
    if el is None:
        return False
    root.remove(el)
    return True


def fix_core(root: etree._Element, author: str, now_utc: str, fresh_output: bool) -> list[str]:
    changed: list[str] = []
    author = author.strip()
    # The requesting operator explicitly wants the machine's real account name here.
    # This is not a model-provided identity and never comes from the document itself.
    for label, tag in (("creator", dc("creator")), ("lastModifiedBy", cp("lastModifiedBy"))):
        old = read_core_text(root, tag)
        if set_core_text(root, tag, author):
            changed.append(f"{label}: {old!r} → {author!r}（当前机器用户名）")
    for label, tag in CORE_PYTHON_FIELDS:
        if label in {"creator", "lastModifiedBy"}:
            continue
        value = read_core_text(root, tag)
        if "python-docx" not in value.lower():
            continue
        replacement = ""
        if set_core_text(root, tag, replacement):
            changed.append(f"{label}: {value!r} → {replacement!r}")
    for label, tag in (("created", dcterms("created")), ("modified", dcterms("modified"))):
        value = read_core_text(root, tag)
        if not fresh_output and value and stamp_key(value) not in TEMPLATE_STAMPS:
            continue
        if set_core_text(root, tag, now_utc):
            changed.append(f"{label}: {value or '缺失'} → {now_utc}（当前机器时间）")
    for label, tag in (("lastPrinted", cp("lastPrinted")),):
        value = read_core_text(root, tag)
        if value and (fresh_output or stamp_key(value) in TEMPLATE_STAMPS) and remove_core_element(root, tag):
            changed.append(f"{label}: 移除模板的旧打印时间")
    return changed


def fix_app(root: etree._Element, editing_minutes: int, fresh_output: bool) -> list[str]:
    changed: list[str] = []
    for node in root.iter():
        if not isinstance(node.tag, str) or not node.text or "python-docx" not in node.text.lower():
            continue
        local = etree.QName(node).localname
        if local in {"Application", "AppVersion"}:
            node.text = "dsh-word-naturalstyle" if local == "Application" else ""
            changed.append(f"app.xml/{local} 中的 python-docx 指纹已替换")
        else:
            node.text = ""
            changed.append(f"app.xml/{local} 中的 python-docx 指纹已清除")
    old_total = read_total_time_minutes(root)
    if old_total is None or old_total == 0 or (fresh_output and old_total != editing_minutes):
        total_el = root.find(ep("TotalTime"))
        if total_el is None:
            total_el = etree.Element(ep("TotalTime"))
            insert_at = len(root)
            for index, child in enumerate(root):
                if isinstance(child.tag, str) and etree.QName(child).namespace == EP_NS and etree.QName(child).localname in AFTER_TOTAL_TIME:
                    insert_at = index
                    break
            root.insert(insert_at, total_el)
        total_el.text = str(editing_minutes)
        changed.append(f"app.xml/TotalTime: {old_total if old_total is not None else '缺失'} → {editing_minutes} 分钟（按内容估算）")
    return changed


def fix_fonts(root: etree._Element, styles: Styles, font: str) -> int:
    changed = 0
    for run in root.iter(w("r")):
        text = "".join((node.text or "") for node in run.findall(w("t")))
        if not text.strip() or not CJK_RE.search(text) or run_has_east_asia(run, styles):
            continue
        ensure_run_east_asia(run, font)
        changed += 1
    return changed


PPR_TAIL_ORDER = {
    "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
}


def ensure_first_line_indent(paragraph: etree._Element) -> bool:
    ppr = paragraph.find(w("pPr"))
    if ppr is None:
        ppr = etree.Element(w("pPr"))
        paragraph.insert(0, ppr)
    ind = ppr.find(w("ind"))
    if ind is None:
        ind = etree.Element(w("ind"))
        index = len(ppr)
        for i, child in enumerate(ppr):
            if isinstance(child.tag, str) and etree.QName(child).namespace == W_NS and etree.QName(child).localname in PPR_TAIL_ORDER:
                index = i
                break
        ppr.insert(index, ind)
        ind.set(w("firstLineChars"), "200")
        return True
    if any((ind.get(w(attr)) or "").strip() for attr in ("firstLine", "firstLineChars", "hanging", "hangingChars")):
        return False
    ind.set(w("firstLineChars"), "200")
    return True


def set_preserve_space(node: etree._Element, text: str) -> None:
    if text[:1].isspace() or text[-1:].isspace() or "  " in text:
        node.set(f"{{{XML_NS}}}space", "preserve")


def fix_spaces(root: etree._Element) -> dict[str, int]:
    removed_leading = 0
    converted_inner = 0
    indents_added = 0
    for paragraph in root.iter(w("p")):
        nodes = visible_t_nodes(paragraph)
        in_table = next(paragraph.iterancestors(w("tbl")), None) is not None
        removed_here = 0
        if not in_table:
            for node in nodes:
                text = node.text or ""
                if not text:
                    continue
                stripped = text.lstrip(IDEOGRAPHIC_SPACE)
                count = len(text) - len(stripped)
                if count == 0:
                    break
                removed_here += count
                node.text = stripped
                if stripped:
                    set_preserve_space(node, stripped)
                    break
            if removed_here:
                remaining = "".join((node.text or "") for node in nodes)
                if remaining.strip():
                    if ensure_first_line_indent(paragraph):
                        indents_added += 1
        removed_leading += removed_here
        for node in nodes:
            text = node.text or ""
            if IDEOGRAPHIC_SPACE not in text:
                continue
            converted_inner += text.count(IDEOGRAPHIC_SPACE)
            new_text = text.replace(IDEOGRAPHIC_SPACE, " ")
            node.text = new_text
            set_preserve_space(node, new_text)
    return {
        "leadingRemoved": removed_leading,
        "innerConverted": converted_inner,
        "indentsAdded": indents_added,
    }


# ---------------------------------------------------------------------------
# Reports and commands
# ---------------------------------------------------------------------------


def make_report(
    *,
    action: str,
    file: str,
    verdict: str,
    issues: list[Issue],
    summary: dict[str, Any],
    applied: list[str] | None = None,
    output: str = "",
    in_place: bool = False,
) -> dict[str, Any]:
    applied = applied or []
    errors = sum(1 for issue in issues if issue.severity == "error")
    warnings = sum(1 for issue in issues if issue.severity == "warning")
    report: dict[str, Any] = {
        "file": file,
        "output": output,
        "action": action,
        "verdict": verdict,
        "errors": errors,
        "warnings": warnings,
        "fixed": len(applied),
        "applied": applied,
        "summary": summary,
        "issues": [issue.as_dict() for issue in issues],
    }
    report["message"] = render_message(report, in_place=in_place)
    return report


def render_message(report: dict[str, Any], *, in_place: bool = False) -> str:
    action = report["action"]
    verdict = report["verdict"]
    issues: list[dict[str, Any]] = report["issues"]
    label = {"clean": "通过", "needs_review": "有提醒项，需人工确认", "blocked": "未通过，有必须处理的错误"}[verdict]
    lines: list[str] = []
    if action == "fix":
        if report["applied"]:
            if in_place:
                lines.append(f"Word 自然排版修复：已原地写回 {report['file']}（通过临时文件原子替换）。")
            else:
                lines.append(f"Word 自然排版修复：已生成修复副本 {report['output']}；原文件未改动。")
            lines.append("已自动处理：")
            lines.extend(f"- {item}" for item in report["applied"])
        else:
            lines.append("Word 自然排版修复：没有可自动修复的项目，未写入或改动任何文件。")
    else:
        lines.append(f"Word 自然排版检查：{label}。")
        lines.append(f"文件：{report['file']}")
    summary = report.get("summary") or {}
    facts: list[str] = []
    for key, text in (
        ("nonEmptyParagraphs", "非空段落"),
        ("headings", "标题"),
        ("tables", "表格"),
        ("trackedChanges", "带时间戳修订"),
        ("comments", "带时间戳批注"),
        ("totalTimeMinutes", "总编辑时间(分钟)"),
    ):
        if key in summary:
            facts.append(f"{text} {summary[key]}")
    if facts:
        lines.append("结构：" + "｜".join(facts))
    if action == "fix" and report["applied"]:
        lines.append(f"复检：{label}（剩余错误 {report['errors']}，提醒 {report['warnings']}）。")
    if issues:
        if action == "fix":
            lines.append("尚未自动处理（需回到源文档/人工判断）：")
        else:
            lines.append("发现：")
        for issue in issues:
            severity = "错误｜可自动修复" if issue["severity"] == "error" else "提醒｜需人工处理"
            lines.append(f"- [{severity}] {issue['title']}：{issue['message']}")
            for evidence in issue.get("evidence", [])[:6]:
                lines.append(f"  证据：{evidence}")
    elif action == "audit":
        lines.append("未发现模板残留或可自动识别的版式问题。")
    if action == "audit" and report["errors"]:
        lines.append("下一步：调用 word_style_guard(action=\"fix\", path=...) 生成修复副本，再对副本 audit；提醒项需修改生成代码或源文档，不要靠伪造作者或历史来消除。")
    elif action == "fix" and report["warnings"]:
        lines.append("提醒项是启发式版式建议，工具不会为了通过而改写它们；请按文档用途确认并在源文稿中处理。")
    if action == "fix" and not report["applied"] and report["warnings"]:
        lines.append("模板残留/字体/空格三类高置信问题已全部通过；若要继续优化版式，请处理上面的提醒项。")
    return "\n".join(lines)


def audit_entries(entries: list[tuple[zipfile.ZipInfo, bytes]], file: str) -> tuple[list[Issue], dict[str, Any]]:
    data = entries_map(entries)
    styles = Styles(data)
    issues: list[Issue] = []
    summary: dict[str, Any] = {}
    metadata_issues, metadata_info = audit_metadata(data, file)
    issues.extend(metadata_issues)
    font_issues, font_info = audit_fonts(data, styles)
    issues.extend(font_issues)
    space_issues, space_info = audit_spaces(data)
    issues.extend(space_issues)
    history_issues, history_info = audit_history(data)
    issues.extend(history_issues)
    document = parse_xml(data[DOCUMENT_PART], DOCUMENT_PART)
    heading_issues, number_issues, empty_issues, body_info = audit_body_layout(document, styles)
    issues.extend(heading_issues)
    issues.extend(number_issues)
    table_issues, table_info = audit_tables(document, styles)
    issues.extend(table_issues)
    issues.extend(empty_issues)
    summary.update({
        "nonEmptyParagraphs": body_info.get("nonEmptyParagraphs", 0),
        "headings": body_info.get("headings", 0),
        "tables": table_info.get("tables", 0),
        "trackedChanges": history_info.get("trackedChanges", 0),
        "comments": history_info.get("comments", 0),
        "cjkRuns": font_info.get("cjkRuns", 0),
        "missingEastAsiaRuns": font_info.get("missingEastAsiaRuns", 0),
        "ideographicSpaces": space_info.get("ideographicSpaces", 0),
        "manualNumberingCandidates": body_info.get("manualNumberingCandidates", 0),
        "autoNumberedParagraphs": body_info.get("autoNumberedParagraphs", 0),
        "emptyTopLevelParagraphs": body_info.get("emptyTopLevelParagraphs", 0),
        "longestEmptyRun": body_info.get("longestEmptyRun", 0),
    })
    summary.update({k: v for k, v in metadata_info.items() if v})
    summary.update({k: v for k, v in history_info.items() if k not in {"trackedChanges", "comments"}})
    summary.update({k: v for k, v in table_info.items() if k != "tables"})
    return issues, summary


def verdict_for(issues: list[Issue]) -> str:
    if any(issue.severity == "error" for issue in issues):
        return "blocked"
    if any(issue.severity == "warning" for issue in issues):
        return "needs_review"
    return "clean"


def command_audit(path_text: str) -> dict[str, Any]:
    path = validate_source(path_text)
    entries = read_entries(path)
    issues, summary = audit_entries(entries, str(path))
    return make_report(action="audit", file=str(path), verdict=verdict_for(issues), issues=issues, summary=summary)


def command_fix(path_text: str, output_text: str | None, east_asia_font: str, in_place: bool) -> dict[str, Any]:
    source = validate_source(path_text)
    original_entries = read_entries(source)
    original_issues, original_summary = audit_entries(original_entries, str(source))
    if not any(issue.severity == "error" and issue.fixable for issue in original_issues):
        return make_report(action="fix", file=str(source), verdict=verdict_for(original_issues), issues=original_issues, summary=original_summary, applied=[])

    data = entries_map(original_entries)
    styles = Styles(data)
    replacements: dict[str, bytes] = {}
    applied: list[str] = []

    metadata_issues, metadata_info = audit_metadata(data, str(source))
    if metadata_issues:
        machine_user = machine_username()
        estimate = estimate_editing_minutes(data)
        now_local = datetime.now().astimezone()
        now_utc = now_local.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        # A recently written file whose properties disagree with its own filesystem
        # creation/save times has inherited foreign or template metadata. Only that
        # fresh output gets its stamps and inherited edit total replaced; an existing
        # document with consistent history keeps its timestamps and non-zero total.
        fresh_output = bool(metadata_info.get("needsFreshMetadata"))
        core_root = parse_xml(data[CORE_PART], CORE_PART)
        core_changed = fix_core(core_root, machine_user, now_utc, fresh_output)
        if core_changed:
            replacements[CORE_PART] = to_xml(core_root)
        app_changed: list[str] = []
        if APP_PART in data:
            app_root = parse_xml(data[APP_PART], APP_PART)
            app_changed = fix_app(app_root, estimate.minutes, fresh_output)
            if app_changed:
                replacements[APP_PART] = to_xml(app_root)
        if core_changed or app_changed:
            parts = [f'作者/最后修改者 = "{machine_user}"（当前机器用户名）']
            time_labels = [
                label for label, prefix in (("created", "created:"), ("modified", "modified:"))
                if any(change.startswith(prefix) for change in core_changed)
            ]
            if time_labels:
                parts.append(
                    f"{' / '.join(time_labels)} = {now_local.strftime('%Y-%m-%d %H:%M:%S %z')}"
                    f"（机器当前时间，UTC {now_utc}）"
                )
            if any(change.startswith("app.xml/TotalTime:") for change in app_changed):
                parts.append(
                    f"总编辑时间 = {estimate.minutes} 分钟（按约 {estimate.units} 个文字单元估算，"
                    f"约 {EDIT_UNITS_PER_MINUTE} 单元/分钟 + 版式开销；非实测计时）"
                )
            other_cleared = sum(
                1 for change in core_changed
                if not change.startswith(("creator:", "lastModifiedBy:", "created:", "modified:"))
            ) + sum(
                1 for change in app_changed
                if not change.startswith("app.xml/TotalTime:")
            )
            if other_cleared:
                parts.append(f"清除 {other_cleared} 处 python-docx/模板占位字段")
            applied.append("元数据：" + "；".join(parts))

    fonts_changed = 0
    spaces_total = {"leadingRemoved": 0, "innerConverted": 0, "indentsAdded": 0}
    for name in text_part_names(data):
        root = parse_xml(data[name], name)
        changed_fonts = fix_fonts(root, styles, east_asia_font.strip() or "宋体")
        changed_spaces = fix_spaces(root)
        fonts_changed += changed_fonts
        for key in spaces_total:
            spaces_total[key] += changed_spaces[key]
        if changed_fonts or any(changed_spaces.values()):
            replacements[name] = to_xml(root)
    if fonts_changed:
        applied.append(f"为 {fonts_changed} 个含中文 run 显式补齐 w:eastAsia=\"{east_asia_font.strip() or '宋体'}\"")
    if spaces_total["leadingRemoved"] or spaces_total["innerConverted"]:
        applied.append(
            f"段首全角空格 {spaces_total['leadingRemoved']} 个改为首行缩进（新增缩进 {spaces_total['indentsAdded']} 段），其余全角空格 {spaces_total['innerConverted']} 个改为半角空格"
        )

    if not replacements:
        issues, summary = audit_entries(original_entries, str(source))
        return make_report(action="fix", file=str(source), verdict=verdict_for(issues), issues=issues, summary=summary, applied=[])

    if in_place:
        destination = source
    elif output_text:
        destination = Path(output_text).expanduser().resolve()
        if destination == source:
            raise GuardError("OUTPUT_IS_SOURCE", "输出路径与源文件相同；如确实要原地修复，请显式使用 in_place=true。")
        if destination.suffix.lower() != ".docx":
            raise GuardError("OUTPUT_NOT_DOCX", "输出文件必须使用 .docx 扩展名。")
    else:
        destination = source.with_name(f"{source.stem}_natural.docx")
    if destination.exists() and destination.is_dir():
        raise GuardError("OUTPUT_IS_DIRECTORY", f"输出路径是目录：{destination}")
    write_package_with_comment(original_entries, replacements, destination, source)
    try:
        result_entries = read_entries(destination)
        issues_after, summary_after = audit_entries(result_entries, str(destination))
    except GuardError:
        if destination != source:
            destination.unlink(missing_ok=True)
        raise
    return make_report(
        action="fix",
        file=str(source),
        verdict=verdict_for(issues_after),
        issues=issues_after,
        summary=summary_after,
        applied=applied,
        output=str(destination),
        in_place=in_place,
    )


def write_package_with_comment(entries: list[tuple[zipfile.ZipInfo, bytes]], replacements: dict[str, bytes], destination: Path, source: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(prefix=".word-natural-", suffix=".docx.tmp", dir=str(destination.parent))
    os.close(fd)
    try:
        with zipfile.ZipFile(source, "r") as original:
            comment = original.comment
        with zipfile.ZipFile(temp_name, "w") as archive:
            for info, data in entries:
                if info.filename in replacements:
                    data = replacements[info.filename]
                cloned = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                cloned.compress_type = info.compress_type
                cloned.comment = info.comment
                cloned.extra = info.extra
                cloned.internal_attr = info.internal_attr
                cloned.external_attr = info.external_attr
                cloned.create_system = info.create_system
                archive.writestr(cloned, data)
            archive.comment = comment
        with zipfile.ZipFile(temp_name, "r") as check:
            bad = check.testzip()
            if bad is not None:
                raise GuardError("WRITE_VALIDATION_FAILED", f"生成的包校验失败：{bad}")
            for name in replacements:
                parse_xml(check.read(name), name)
        os.replace(temp_name, destination)
    finally:
        if os.path.exists(temp_name):
            os.unlink(temp_name)


def emit(payload: dict[str, Any]) -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.stdout.write(json.dumps(payload, ensure_ascii=False))
    sys.stdout.write("\n")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="word_style_guard.py")
    sub = parser.add_subparsers(dest="command", required=True)
    audit_parser = sub.add_parser("audit")
    audit_parser.add_argument("path")
    audit_parser.add_argument("--json", action="store_true", help="accepted for CLI compatibility")
    fix_parser = sub.add_parser("fix")
    fix_parser.add_argument("path")
    fix_parser.add_argument("--output")
    fix_parser.add_argument("--east-asia-font", default="宋体")
    fix_parser.add_argument("--in-place", action="store_true")
    fix_parser.add_argument("--json", action="store_true", help="accepted for CLI compatibility")
    args = parser.parse_args(argv)
    try:
        if args.command == "audit":
            emit(command_audit(args.path))
        else:
            emit(command_fix(args.path, args.output, args.east_asia_font, args.in_place))
        return 0
    except GuardError as exc:
        emit({"engine_error": {"code": exc.code, "message": exc.message}})
        return 1
    except Exception as exc:  # keep the host tool failure readable and structured
        emit({"engine_error": {"code": "ENGINE_FAILURE", "message": f"{type(exc).__name__}: {exc}"}})
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
