#!/usr/bin/env python3
"""
Style-preserving Galvin-Rowley shortlist report formatter.

Correct direction for your two files:
    --source   = gre-sample shortlist summary from custom gpt-editable.docx
    --template = galvin-rowley-shortlist-report-template-edit.docx

This version works by opening the Galvin-Rowley template itself and replacing
its placeholders in-place. That keeps the template's fonts, colours, table
shading, spacing, headers, footers and page setup as close as possible to the
original Word template.

Run:
    py shortlist_reformatter.py --source "gre-sample shortlist summary from custom gpt-editable.docx" --template "galvin-rowley-shortlist-report-template-edit.docx" --output "galvin-rowley-shortlist-report-final.docx"
"""

from __future__ import annotations

import argparse
import re
import sys
from copy import deepcopy
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Tuple

from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import RGBColor
from docx.table import _Cell, Table
from docx.text.paragraph import Paragraph
from docx.shared import RGBColor


SUMMARY_HEADINGS = {
    "qualifications": "Qualifications",
    "career_summary": "Career Summary",
    "executive_summary": "Executive Summary",
    "role_alignment": "Role Alignment",
    "areas_of_consideration": "Areas of Consideration",
    "location": "Location",
    "remuneration": "Remuneration",
    "notice_period": "Notice Period",
}

RESUME_HEADINGS = {
    "professional_profile": "Professional Profile",
    "areas_of_expertise": "Areas of Expertise / Core Capabilities",
    "employment_history": "Employment History",
    "education": "Education / Qualifications",
    "additional_information": "Additional Information",
}

SECTION_HEADINGS = {
    "search_overview": "Search Overview",
    "candidate_heatmap": "Candidate Heatmap",
    "heatmap_commentary": "Heatmap Commentary",
    "shortlisted_candidates": "Shortlisted Candidates",
    "resume_reproductions": "Standardised Full Candidate Resume Reproductions",
}

NOT_AVAILABLE = "Not available in source material"


@dataclass
class ResumeData:
    name: str = ""
    contact_lines: List[str] = field(default_factory=list)
    professional_profile: List[str] = field(default_factory=list)
    areas_of_expertise: List[str] = field(default_factory=list)
    employment_history: List[str] = field(default_factory=list)
    education: List[str] = field(default_factory=list)
    additional_information: List[str] = field(default_factory=list)


@dataclass
class CandidateSummary:
    name: str
    linkedin: str = "Not provided"
    qualifications: List[str] = field(default_factory=list)
    career_summary: List[str] = field(default_factory=list)
    executive_summary: List[str] = field(default_factory=list)
    role_alignment: List[str] = field(default_factory=list)
    areas_of_consideration: List[str] = field(default_factory=list)
    location: str = NOT_AVAILABLE
    remuneration: str = NOT_AVAILABLE
    notice_period: str = NOT_AVAILABLE
    resume: Optional[ResumeData] = None


@dataclass
class ParsedReport:
    metadata: Dict[str, str]
    search_overview: List[str]
    heatmap_table: List[List[str]]
    heatmap_commentary: List[str]
    candidates: List[CandidateSummary]


# ------------------------- parsing helpers -------------------------


def clean(text: str) -> str:
    text = (text or "").replace("\xa0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def clean_heading(text: str) -> str:
    return clean(text).strip(" :").lower()


def split_doc_lines(doc: DocumentObject) -> List[str]:
    lines: List[str] = []
    for para in doc.paragraphs:
        for raw in para.text.splitlines():
            line = clean(raw)
            if line:
                lines.append(line)
    return lines


def strip_bullet(text: str) -> str:
    text = clean(text)
    return re.sub(r"^[\u2022\-\*\u2013\u2014]\s*", "", text).strip()


def heading_key(line: str, headings: Dict[str, str]) -> Optional[str]:
    normal = clean_heading(line)
    for key, heading in headings.items():
        if normal == clean_heading(heading):
            return key
    if normal in {"education", "education / qualifications / memberships", "education / qualifications / development"}:
        return "education"
    if normal == "areas of expertise":
        return "areas_of_expertise"
    if normal == "other roles":
        return "employment_history"
    return None


def non_empty(items: Iterable[str]) -> List[str]:
    return [clean(x) for x in items if clean(x)]


def bullet_items(items: Iterable[str]) -> List[str]:
    return [strip_bullet(x) for x in items if strip_bullet(x)]


def table_to_matrix(table: Table) -> List[List[str]]:
    rows: List[List[str]] = []
    for row in table.rows:
        rows.append([clean(cell.text) for cell in row.cells])
    return rows


def first_candidate_table(doc: DocumentObject) -> List[List[str]]:
    for table in doc.tables:
        matrix = table_to_matrix(table)
        if matrix and matrix[0] and clean_heading(matrix[0][0]) == "candidate":
            return matrix
    return []


def extract_metadata(lines: Sequence[str]) -> Dict[str, str]:
    metadata: Dict[str, str] = {}
    labels = ["Company", "Position", "Client", "Report Prepared By", "Date"]
    for line in lines:
        for label in labels:
            match = re.match(rf"^{re.escape(label)}\s*:\s*(.+)$", line, flags=re.I)
            if match:
                metadata[label] = clean(match.group(1))
    if "Position" not in metadata:
        for i, line in enumerate(lines[:8]):
            if clean_heading(line) == "executive search" and i + 1 < len(lines):
                metadata["Position"] = lines[i + 1]
                break
    return metadata


def find_line(lines: Sequence[str], text: str, start: int = 0) -> int:
    target = clean_heading(text)
    for i in range(start, len(lines)):
        if clean_heading(lines[i]) == target:
            return i
    return -1


def section_between(lines: Sequence[str], start_heading: str, end_heading: Optional[str]) -> List[str]:
    start = find_line(lines, start_heading)
    if start == -1:
        return []
    if end_heading is None:
        end = len(lines)
    else:
        end = find_line(lines, end_heading, start + 1)
        if end == -1:
            end = len(lines)
    return [line for line in lines[start + 1 : end] if clean(line)]


def candidate_names_from_heatmap(matrix: List[List[str]]) -> List[str]:
    if not matrix or len(matrix) <= 1:
        return []
    return [clean(row[0]) for row in matrix[1:] if row and clean(row[0])]


def parse_summary_block(block: Sequence[str], name: str) -> CandidateSummary:
    candidate = CandidateSummary(name=name)
    current_key: Optional[str] = None
    i = 1 if block and clean_heading(block[0]) == clean_heading(name) else 0

    while i < len(block):
        line = clean(block[i])
        if clean_heading(line).startswith("linkedin profile"):
            candidate.linkedin = clean(re.sub(r"^LinkedIn Profile\s*:\s*", "", line, flags=re.I)) or "Not provided"
            i += 1
            continue
        key = heading_key(line, SUMMARY_HEADINGS)
        if key:
            current_key = key
            i += 1
            continue
        if current_key == "qualifications":
            candidate.qualifications.append(strip_bullet(line))
        elif current_key == "career_summary":
            candidate.career_summary.append(strip_bullet(line))
        elif current_key == "executive_summary":
            candidate.executive_summary.append(line)
        elif current_key == "role_alignment":
            candidate.role_alignment.append(strip_bullet(line))
        elif current_key == "areas_of_consideration":
            candidate.areas_of_consideration.append(strip_bullet(line))
        elif current_key == "location":
            candidate.location = line
        elif current_key == "remuneration":
            candidate.remuneration = line
        elif current_key == "notice_period":
            candidate.notice_period = line
        i += 1

    candidate.qualifications = bullet_items(candidate.qualifications)
    candidate.career_summary = bullet_items(candidate.career_summary)
    candidate.role_alignment = bullet_items(candidate.role_alignment)
    candidate.areas_of_consideration = bullet_items(candidate.areas_of_consideration)
    candidate.executive_summary = non_empty(candidate.executive_summary)
    return candidate


def parse_candidate_summaries(lines: Sequence[str], names: Sequence[str]) -> List[CandidateSummary]:
    summaries_area = section_between(lines, SECTION_HEADINGS["shortlisted_candidates"], SECTION_HEADINGS["resume_reproductions"])
    candidates: List[CandidateSummary] = []
    if not summaries_area:
        return candidates

    starts: List[Tuple[int, str]] = []
    for name in names:
        for i, line in enumerate(summaries_area):
            if clean_heading(line) == clean_heading(name):
                starts.append((i, name))
                break
    starts.sort(key=lambda item: item[0])

    for pos, (start_idx, name) in enumerate(starts):
        end_idx = starts[pos + 1][0] if pos + 1 < len(starts) else len(summaries_area)
        candidates.append(parse_summary_block(summaries_area[start_idx:end_idx], name))
    return candidates


def is_numbered_resume_start(line: str) -> Optional[str]:
    match = re.match(r"^\s*\d+\.\s+(.+?)\s*$", clean(line))
    return clean(match.group(1)) if match else None


def parse_resume_block(block: Sequence[str], expected_name: str) -> ResumeData:
    resume = ResumeData(name=expected_name)
    current_key: Optional[str] = None
    seen_name_line = False

    idx = 1 if block and is_numbered_resume_start(block[0]) else 0
    while idx < len(block):
        line = clean(block[idx])
        key = heading_key(line, RESUME_HEADINGS)
        if key:
            current_key = key
            if clean_heading(line) == "other roles":
                resume.employment_history.append("Other Roles")
            idx += 1
            continue

        if not current_key:
            if not seen_name_line and clean_heading(line) == clean_heading(expected_name):
                seen_name_line = True
            else:
                resume.contact_lines.append(line)
        elif current_key == "professional_profile":
            resume.professional_profile.append(line)
        elif current_key == "areas_of_expertise":
            resume.areas_of_expertise.append(strip_bullet(line))
        elif current_key == "employment_history":
            resume.employment_history.append(line)
        elif current_key == "education":
            resume.education.append(line)
        elif current_key == "additional_information":
            resume.additional_information.append(line)
        idx += 1

    resume.contact_lines = non_empty(resume.contact_lines)
    resume.professional_profile = non_empty(resume.professional_profile)
    resume.areas_of_expertise = bullet_items(resume.areas_of_expertise)
    resume.employment_history = non_empty(resume.employment_history)
    resume.education = non_empty(resume.education)
    resume.additional_information = non_empty(resume.additional_information)
    return resume


def parse_resumes(lines: Sequence[str], names: Sequence[str]) -> Dict[str, ResumeData]:
    resume_area = section_between(lines, SECTION_HEADINGS["resume_reproductions"], None)
    starts: List[Tuple[int, str]] = []
    for i, line in enumerate(resume_area):
        resume_name = is_numbered_resume_start(line)
        if resume_name:
            starts.append((i, resume_name))
    resumes: Dict[str, ResumeData] = {}
    for pos, (start_idx, resume_name) in enumerate(starts):
        end_idx = starts[pos + 1][0] if pos + 1 < len(starts) else len(resume_area)
        expected = next((n for n in names if clean_heading(n) == clean_heading(resume_name)), resume_name)
        resumes[clean_heading(expected)] = parse_resume_block(resume_area[start_idx:end_idx], expected)
    return resumes


def attach_resumes(candidates: List[CandidateSummary], resumes: Dict[str, ResumeData]) -> None:
    for candidate in candidates:
        candidate.resume = resumes.get(clean_heading(candidate.name))


def parse_report(source_path: Path) -> ParsedReport:
    doc = Document(str(source_path))
    lines = split_doc_lines(doc)
    metadata = extract_metadata(lines)
    heatmap = first_candidate_table(doc)
    names = candidate_names_from_heatmap(heatmap)
    search_overview = section_between(lines, SECTION_HEADINGS["search_overview"], SECTION_HEADINGS["candidate_heatmap"])
    heatmap_commentary = section_between(lines, SECTION_HEADINGS["heatmap_commentary"], SECTION_HEADINGS["shortlisted_candidates"])
    candidates = parse_candidate_summaries(lines, names)
    resumes = parse_resumes(lines, names)
    attach_resumes(candidates, resumes)
    return ParsedReport(metadata, search_overview, heatmap, heatmap_commentary, candidates)


# ------------------------- style-preserving write helpers -------------------------


def get_rpr_from_run(run) -> Optional[object]:
    try:
        rpr = run._r.rPr
        return deepcopy(rpr) if rpr is not None else None
    except Exception:
        return None


def rpr_at(paragraph: Paragraph, idx: int) -> Optional[object]:
    if len(paragraph.runs) > idx:
        return get_rpr_from_run(paragraph.runs[idx])
    if paragraph.runs:
        return get_rpr_from_run(paragraph.runs[0])
    return None


def first_non_bold_rpr(paragraph: Paragraph) -> Optional[object]:
    for run in paragraph.runs:
        if run.bold is not True:
            rpr = get_rpr_from_run(run)
            if rpr is not None:
                return rpr
    return rpr_at(paragraph, 0)


def visible_body_rpr(paragraph: Paragraph) -> Optional[object]:
    # For resume title/contact paragraphs, the first non-bold run can be only a
    # spacer in the large title size. Prefer the first visible, non-bold body run
    # such as the email/phone placeholder.
    visible = []
    for run in paragraph.runs:
        if run.bold is True:
            continue
        if not clean(run.text):
            continue
        rpr = get_rpr_from_run(run)
        if rpr is not None:
            size = run.font.size.pt if run.font.size is not None else 999
            visible.append((size, rpr))
    if visible:
        visible.sort(key=lambda item: item[0])
        return visible[0][1]
    return first_non_bold_rpr(paragraph)


def clear_paragraph_runs(paragraph: Paragraph) -> None:
    p = paragraph._p
    for child in list(p):
        # Keep paragraph properties, bookmarks and proofing anchors out of the way.
        if child.tag == qn("w:pPr"):
            continue
        p.remove(child)


def make_text_run(text: str, rpr: Optional[object] = None, leading_break: bool = False):
    r = OxmlElement("w:r")
    if rpr is not None:
        r.append(deepcopy(rpr))
    if leading_break:
        r.append(OxmlElement("w:br"))
    parts = str(text).split("\n")
    for i, part in enumerate(parts):
        if i:
            r.append(OxmlElement("w:br"))
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = part
        r.append(t)
    return r


def set_paragraph_text(paragraph: Paragraph, text: str) -> None:
    rpr = rpr_at(paragraph, 0)
    clear_paragraph_runs(paragraph)
    paragraph._p.append(make_text_run(text, rpr))


def set_two_part_paragraph(paragraph: Paragraph, prefix: str, rest: str) -> None:
    prefix_rpr = rpr_at(paragraph, 0)
    rest_rpr = first_non_bold_rpr(paragraph)
    clear_paragraph_runs(paragraph)
    paragraph._p.append(make_text_run(prefix, prefix_rpr))
    if rest:
        paragraph._p.append(make_text_run(rest, rest_rpr))


def set_label_value_paragraph(paragraph: Paragraph, label: str, value: str) -> None:
    label_text = label.rstrip(":") + ":  "
    set_two_part_paragraph(paragraph, label_text, value or NOT_AVAILABLE)


def set_resume_title_paragraph(paragraph: Paragraph, title: str, contact_lines: Sequence[str]) -> None:
    title_rpr = rpr_at(paragraph, 0)
    contact_rpr = visible_body_rpr(paragraph)
    clear_paragraph_runs(paragraph)
    paragraph._p.append(make_text_run(title, title_rpr))
    for line in contact_lines:
        paragraph._p.append(make_text_run(line, contact_rpr, leading_break=True))


def set_multiline_first_bold(paragraph: Paragraph, lines: Sequence[str]) -> None:
    lines = [clean(x) for x in lines if clean(x)] or [NOT_AVAILABLE]
    first_rpr = rpr_at(paragraph, 0)
    rest_rpr = first_non_bold_rpr(paragraph)
    clear_paragraph_runs(paragraph)
    paragraph._p.append(make_text_run(lines[0], first_rpr))
    for line in lines[1:]:
        paragraph._p.append(make_text_run(line, rest_rpr, leading_break=True))


def replace_placeholders_in_paragraph(paragraph: Paragraph, replacements: Dict[str, str]) -> None:
    # First try simple run-level replacement to preserve mixed formatting.
    for run in paragraph.runs:
        for old, new in replacements.items():
            if old in run.text:
                run.text = run.text.replace(old, new)
    # If Word split a placeholder across runs, rebuild the paragraph with the
    # first run's formatting. This is a fallback; normal placeholders are not split.
    text = paragraph.text
    changed = False
    for old, new in replacements.items():
        if old in text:
            text = text.replace(old, new)
            changed = True
    if changed and paragraph.text != text:
        set_paragraph_text(paragraph, text)


def replace_placeholders_everywhere(doc: DocumentObject, replacements: Dict[str, str]) -> None:
    for paragraph in doc.paragraphs:
        replace_placeholders_in_paragraph(paragraph, replacements)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_placeholders_in_paragraph(paragraph, replacements)
    for section in doc.sections:
        for story in (section.header, section.footer, section.first_page_header, section.first_page_footer):
            for paragraph in story.paragraphs:
                replace_placeholders_in_paragraph(paragraph, replacements)
            for table in story.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            replace_placeholders_in_paragraph(paragraph, replacements)


def paragraph_after(paragraph: Paragraph, text: str) -> Paragraph:
    new_p = deepcopy(paragraph._p)
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    set_paragraph_text(new_para, text)
    return new_para


def paragraph_before(paragraph: Paragraph, text: str) -> Paragraph:
    new_p = deepcopy(paragraph._p)
    paragraph._p.addprevious(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    set_paragraph_text(new_para, text)
    return new_para


def delete_paragraph(paragraph: Paragraph) -> None:
    element = paragraph._element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def replace_range_with_lines(paragraphs: List[Paragraph], start: int, end: int, lines: Sequence[str]) -> None:
    lines = [clean(x) for x in lines if clean(x)] or [NOT_AVAILABLE]
    if start >= end:
        return
    base = paragraphs[start]
    extras = paragraphs[start + 1 : end]
    set_paragraph_text(base, lines[0])
    current = base
    for line in lines[1:]:
        current = paragraph_after(current, line)
    for paragraph in extras:
        delete_paragraph(paragraph)


def replace_range_with_bold_prefix_lines(paragraphs: List[Paragraph], start: int, end: int, lines: Sequence[str], candidates: Sequence[CandidateSummary]) -> None:
    lines = [clean(x) for x in lines if clean(x)] or [NOT_AVAILABLE]
    if start >= end:
        return
    base = paragraphs[start]
    extras = paragraphs[start + 1 : end]
    # Keep a clean copy of the original template bullet paragraph. If we clone
    # an already-modified paragraph, subsequent bullet lines can accidentally
    # inherit bold formatting for the whole paragraph.
    template_p = deepcopy(base._p)
    parent = base._parent

    def split_prefix(line: str) -> Tuple[str, str]:
        for cand in candidates:
            if line.lower().startswith(cand.name.lower()):
                return cand.name, line[len(cand.name):]
        return "", line

    prefix, rest = split_prefix(lines[0])
    if prefix:
        set_two_part_paragraph(base, prefix, rest)
    else:
        set_paragraph_text(base, lines[0])
    current = base
    for line in lines[1:]:
        new_p = deepcopy(template_p)
        current._p.addnext(new_p)
        current = Paragraph(new_p, parent)
        prefix, rest = split_prefix(line)
        if prefix:
            set_two_part_paragraph(current, prefix, rest)
        else:
            set_paragraph_text(current, line)
    for paragraph in extras:
        delete_paragraph(paragraph)


def replace_range_with_employment(paragraphs: List[Paragraph], start: int, end: int, groups: Sequence[Sequence[str]]) -> None:
    groups = [[clean(x) for x in group if clean(x)] for group in groups if any(clean(x) for x in group)]
    if not groups:
        groups = [[NOT_AVAILABLE]]
    if start >= end:
        return
    base = paragraphs[start]
    extras = paragraphs[start + 1 : end]
    # Preserve the original template paragraph XML before modifying the first
    # paragraph. New employment items must be cloned from this original, not from
    # the previously-filled item, otherwise all following lines can inherit bold.
    template_p = deepcopy(base._p)
    template_parent = base._parent
    set_multiline_first_bold(base, groups[0])
    current = base
    for group in groups[1:]:
        new_p = deepcopy(template_p)
        current._p.addnext(new_p)
        current = Paragraph(new_p, template_parent)
        set_multiline_first_bold(current, group)
    for paragraph in extras:
        delete_paragraph(paragraph)


def find_para_index(doc: DocumentObject, text: str, start: int = 0, exact: bool = True) -> int:
    target = clean_heading(text)
    paragraphs = doc.paragraphs
    for i in range(start, len(paragraphs)):
        current = clean_heading(paragraphs[i].text)
        if (exact and current == target) or ((not exact) and target in current):
            return i
    return -1


def find_next_index(doc: DocumentObject, texts: Sequence[str], start: int, end: Optional[int] = None) -> int:
    targets = {clean_heading(t) for t in texts}
    paragraphs = doc.paragraphs
    if end is None:
        end = len(paragraphs)
    for i in range(start, min(end, len(paragraphs))):
        if clean_heading(paragraphs[i].text) in targets:
            return i
    return -1


def find_next_contains(doc: DocumentObject, needle: str, start: int, end: Optional[int] = None) -> int:
    paragraphs = doc.paragraphs
    if end is None:
        end = len(paragraphs)
    for i in range(start, min(end, len(paragraphs))):
        if needle in paragraphs[i].text:
            return i
    return -1


def cell_set_text(cell: _Cell, text: str) -> None:
    if not cell.paragraphs:
        cell.text = text
        return
    first_p = cell.paragraphs[0]
    tc = cell._tc
    for child in list(tc):
        if child.tag == qn("w:tcPr") or child is first_p._p:
            continue
        tc.remove(child)
    set_paragraph_text(first_p, text)


def clone_row_after(table: Table, row_idx: int) -> None:
    template_tr = table.rows[row_idx]._tr
    new_tr = deepcopy(template_tr)
    table._tbl.append(new_tr)


def trim_or_extend_table_rows(table: Table, target_rows: int) -> None:
    while len(table.rows) < target_rows:
        # Reuse the last data row's styling. Most templates have the exact row count already.
        clone_row_after(table, max(len(table.rows) - 1, 0))
    while len(table.rows) > target_rows:
        table._tbl.remove(table.rows[-1]._tr)


def fill_table_preserve_style(table: Table, matrix: List[List[str]]) -> None:
    if not matrix:
        return
    trim_or_extend_table_rows(table, len(matrix))
    table_cols = len(table.columns)
    for r_idx, row in enumerate(matrix):
        for c_idx in range(table_cols):
            value = row[c_idx] if c_idx < len(row) else ""
            cell_set_text(table.cell(r_idx, c_idx), value)


def set_cell_shading(cell: _Cell, fill_hex: str) -> None:
    """Force direct cell shading, overriding template/table-style banding.

    Word table styles can apply their own row/column banding through conditional
    cell formatting. This helper removes the conditional cell markers and any
    existing direct shading, then writes a fresh direct cell fill. That makes the
    Core Capabilities colours show correctly in Word, Word Online, LibreOffice
    and OneDrive previews.
    """
    fill_hex = fill_hex.replace("#", "").upper()
    tc_pr = cell._tc.get_or_add_tcPr()

    # Remove direct shading and table-style conditional cell hints that can make
    # Word display the old blue banding instead of the requested score colours.
    for tag in ("w:shd", "w:cnfStyle", "w:tcStyle"):
        for existing in list(tc_pr.findall(qn(tag))):
            tc_pr.remove(existing)

    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tc_pr.append(shd)


def set_cell_font(cell: _Cell, color_hex: Optional[str] = None, bold: Optional[bool] = None) -> None:
    rgb = RGBColor.from_string(color_hex.replace("#", "").upper()) if color_hex else None
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            if rgb is not None:
                run.font.color.rgb = rgb
            if bold is not None:
                run.bold = bold


def parse_numeric(text: str) -> Optional[float]:
    try:
        return float(clean(text))
    except ValueError:
        return None


# Core Capabilities conditional heatmap palette.
# These are deliberately more contrasted than the template's original alternating
# table fills so the thresholds are obvious in Word and in previews.
SCORE_LIGHT_RED = "F4CCCC"
SCORE_LIGHT_YELLOW = "FFF2CC"
SCORE_LIGHT_BLUE = "DDEBF7"
SCORE_DARKER_BLUE = "1F4E79"
TOTAL_COLUMN_BLUE = "0B1F3A"


def score_band_fill(score: float) -> Optional[str]:
    # Individual capability scores are colour-banded on a 0-10 scale:
    # 0 <= score < 5 red; 5 <= score < 7 yellow; 7 <= score < 9 light blue;
    # 9 <= score <= 10 darker blue.
    if 0 <= score < 5:
        return SCORE_LIGHT_RED
    if 5 <= score < 7:
        return SCORE_LIGHT_YELLOW
    if 7 <= score < 9:
        return SCORE_LIGHT_BLUE
    if 9 <= score <= 10:
        return SCORE_DARKER_BLUE
    return None


def apply_core_capability_colours(table: Table) -> None:
    if not table.rows:
        return

    header_values = [clean(cell.text) for cell in table.rows[0].cells]
    total_idx = next((idx for idx, value in enumerate(header_values) if clean_heading(value) == "total"), None)

    # The Total column gets its own strong treatment so it stands apart from
    # the conditional score colours. This applies to the header and all data rows.
    if total_idx is not None:
        for row in table.rows:
            if total_idx < len(row.cells):
                set_cell_shading(row.cells[total_idx], TOTAL_COLUMN_BLUE)
                set_cell_font(row.cells[total_idx], "FFFFFF", bold=True)

    for r_idx, row in enumerate(table.rows):
        if r_idx == 0:
            continue
        for c_idx, cell in enumerate(row.cells):
            if c_idx == 0 or c_idx == total_idx:
                continue
            score = parse_numeric(cell.text)
            if score is None:
                continue
            fill = score_band_fill(score)
            if fill:
                set_cell_shading(cell, fill)
                is_top_band = fill == SCORE_DARKER_BLUE
                set_cell_font(cell, "FFFFFF" if is_top_band else "000000", bold=True)


def insert_page_break_before_table(table: Table) -> None:
    # Use a real Word page break paragraph immediately before a table. This is
    # only used when the source Search Overview is long enough that Word would
    # otherwise strand the candidate table's header row at the bottom of a page.
    previous = table._tbl.getprevious()
    if previous is not None and previous.tag == qn("w:p"):
        for br in previous.iter(qn("w:br")):
            if br.get(qn("w:type")) == "page":
                return
    p = OxmlElement("w:p")
    r = OxmlElement("w:r")
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    r.append(br)
    p.append(r)
    table._tbl.addprevious(p)


# ------------------------- output content mapping -------------------------


def metadata_value(report: ParsedReport, key: str) -> str:
    return report.metadata.get(key, "") or NOT_AVAILABLE


def current_recent_role(candidate: CandidateSummary) -> str:
    return candidate.career_summary[0] if candidate.career_summary else NOT_AVAILABLE


def candidate_overview_matrix(report: ParsedReport) -> List[List[str]]:
    matrix = [["Candidate", "Current/Recent Role", "Remuneration", "Availability"]]
    for c in report.candidates:
        matrix.append([
            c.name,
            current_recent_role(c),
            c.remuneration or NOT_AVAILABLE,
            c.notice_period or NOT_AVAILABLE,
        ])
    return matrix


def max_numeric_score(matrix: List[List[str]]) -> float:
    values: List[float] = []
    for row in matrix[1:]:
        for cell in row[1:]:
            try:
                values.append(float(cell))
            except ValueError:
                pass
    return max(values) if values else 0.0


def scoring_guide_text(matrix: List[List[str]]) -> str:
    return "Scoring guide: 10 = exceptional strength, 5 = solid alignment, 1 = limited evidence." if max_numeric_score(matrix) > 5 else "Scoring guide: 5 = exceptional strength, 3 = solid alignment, 1 = limited evidence."


def format_employment_groups(lines: Sequence[str]) -> List[List[str]]:
    lines = [clean(x) for x in lines if clean(x)]
    groups: List[List[str]] = []
    current: List[str] = []

    def looks_like_company(line: str, next_line: Optional[str]) -> bool:
        if line == "Other Roles":
            return True
        if line.startswith("Earlier "):
            return False
        if "|" in line:
            return False
        # Employer headings in the source are short labels. Long sentence-like
        # achievement lines may be followed by another role line, but should not
        # be promoted to bold employer headings.
        words = line.split()
        if len(words) > 8 or line.endswith(".") or line.endswith(";"):
            return False
        if next_line and "|" in next_line:
            return True
        return len(words) <= 7 and not line.endswith(".")

    for idx, line in enumerate(lines):
        next_line = lines[idx + 1] if idx + 1 < len(lines) else None
        if looks_like_company(line, next_line) and current:
            groups.append(current)
            current = [line]
        else:
            current.append(line)
    if current:
        groups.append(current)
    return groups


def replace_section_content(doc: DocumentObject, heading: str, next_headings: Sequence[str], lines: Sequence[str], start_at: int = 0, bold_prefix_candidates: Optional[Sequence[CandidateSummary]] = None) -> None:
    h_idx = find_para_index(doc, heading, start_at)
    if h_idx == -1:
        return
    paragraphs = doc.paragraphs
    end_idx = find_next_index(doc, next_headings, h_idx + 1)
    if end_idx == -1:
        end_idx = len(paragraphs)
    if h_idx + 1 >= end_idx:
        return
    if bold_prefix_candidates is not None:
        replace_range_with_bold_prefix_lines(paragraphs, h_idx + 1, end_idx, lines, bold_prefix_candidates)
    else:
        replace_range_with_lines(paragraphs, h_idx + 1, end_idx, lines)


def replace_section_content_in_block(doc: DocumentObject, block_start: int, heading: str, next_headings: Sequence[str], lines: Sequence[str], bold_prefix_candidates: Optional[Sequence[CandidateSummary]] = None) -> None:
    block_end = next_candidate_placeholder_index(doc, block_start + 1)
    if block_end == -1:
        block_end = len(doc.paragraphs)
    h_idx = find_next_index(doc, [heading], block_start, block_end)
    if h_idx == -1:
        return
    end_idx = find_next_index(doc, next_headings, h_idx + 1, block_end)
    if end_idx == -1:
        end_idx = block_end
    paragraphs = doc.paragraphs
    if h_idx + 1 >= end_idx:
        return
    if bold_prefix_candidates is not None:
        replace_range_with_bold_prefix_lines(paragraphs, h_idx + 1, end_idx, lines, bold_prefix_candidates)
    else:
        replace_range_with_lines(paragraphs, h_idx + 1, end_idx, lines)


def next_candidate_placeholder_index(doc: DocumentObject, start: int = 0) -> int:
    paragraphs = doc.paragraphs
    for i in range(start, len(paragraphs)):
        if clean_heading(paragraphs[i].text) == clean_heading("[Candidate Name]"):
            return i
    return -1


def remove_marker_in_block(doc: DocumentObject, block_start: int, marker: str) -> None:
    block_end = next_candidate_placeholder_index(doc, block_start + 1)
    if block_end == -1:
        block_end = len(doc.paragraphs)
    idx = find_next_index(doc, [marker], block_start, block_end)
    if idx != -1:
        delete_paragraph(doc.paragraphs[idx])


def insert_areas_of_expertise_if_needed(doc: DocumentObject, block_start: int, resume: ResumeData) -> None:
    if not resume.areas_of_expertise:
        return
    block_end = next_candidate_placeholder_index(doc, block_start + 1)
    if block_end == -1:
        block_end = len(doc.paragraphs)
    employment_idx = find_next_index(doc, ["Employment History"], block_start, block_end)
    if employment_idx == -1:
        return
    employment_heading = doc.paragraphs[employment_idx]
    new_heading = paragraph_before(employment_heading, "Areas of Expertise / Core Capabilities")
    # Use the closest existing bullet paragraph in the block as the bullet template.
    paragraphs = doc.paragraphs
    bullet_base = None
    new_heading_idx = paragraphs.index(new_heading) if new_heading in paragraphs else employment_idx
    for p in paragraphs[new_heading_idx + 1 : block_end]:
        if p.style is not None and "bullet" in p.style.name.lower():
            bullet_base = p
            break
    if bullet_base is None:
        # Fall back to cloning the heading and changing its style to List Bullet if available.
        bullet_base = paragraph_after(new_heading, resume.areas_of_expertise[0])
        try:
            bullet_base.style = "List Bullet"
        except Exception:
            pass
        start_para = bullet_base
        set_paragraph_text(start_para, resume.areas_of_expertise[0])
        current = start_para
        for item in resume.areas_of_expertise[1:]:
            current = paragraph_after(current, item)
        return

    # Insert bullet clones between the new heading and Employment History heading.
    current = new_heading
    for item in resume.areas_of_expertise:
        new_p = deepcopy(bullet_base._p)
        current._p.addnext(new_p)
        current = Paragraph(new_p, current._parent)
        set_paragraph_text(current, item)


def fill_candidate_block(doc: DocumentObject, candidate: CandidateSummary, all_candidates: Sequence[CandidateSummary]) -> bool:
    start_idx = next_candidate_placeholder_index(doc, 0)
    if start_idx == -1:
        return False

    # Candidate summary section.
    set_paragraph_text(doc.paragraphs[start_idx], candidate.name)
    linkedin_idx = find_next_contains(doc, "LinkedIn Profile", start_idx, next_candidate_placeholder_index(doc, start_idx + 1) if next_candidate_placeholder_index(doc, start_idx + 1) != -1 else None)
    if linkedin_idx != -1:
        set_label_value_paragraph(doc.paragraphs[linkedin_idx], "LinkedIn Profile", candidate.linkedin or "Not provided")

    replace_section_content_in_block(doc, start_idx, "Qualifications", ["Career Summary"], candidate.qualifications)
    replace_section_content_in_block(doc, start_idx, "Career Summary", ["Executive Summary"], candidate.career_summary)
    replace_section_content_in_block(doc, start_idx, "Executive Summary", ["Role Alignment"], candidate.executive_summary)
    replace_section_content_in_block(doc, start_idx, "Role Alignment", ["Areas of Consideration"], candidate.role_alignment)
    replace_section_content_in_block(doc, start_idx, "Areas of Consideration", ["Location"], candidate.areas_of_consideration)
    replace_section_content_in_block(doc, start_idx, "Location", ["Remuneration"], [candidate.location or NOT_AVAILABLE])
    replace_section_content_in_block(doc, start_idx, "Remuneration", ["Notice Period"], [candidate.remuneration or NOT_AVAILABLE])
    replace_section_content_in_block(doc, start_idx, "Notice Period", ["[repeat candidate summary for each of the candidates in this format]"], [candidate.notice_period or NOT_AVAILABLE])
    remove_marker_in_block(doc, start_idx, "[repeat candidate summary for each of the candidates in this format]")

    # Resume section inside the same block.
    resume = candidate.resume
    if resume:
        block_end = next_candidate_placeholder_index(doc, start_idx + 1)
        if block_end == -1:
            block_end = len(doc.paragraphs)
        resume_title_idx = find_next_contains(doc, "[Candidate Name Resume]", start_idx, block_end)
        if resume_title_idx != -1:
            set_resume_title_paragraph(doc.paragraphs[resume_title_idx], f"{candidate.name} Resume", resume.contact_lines)

        replace_section_content_in_block(doc, start_idx, "Professional Profile", ["Employment History"], resume.professional_profile)
        insert_areas_of_expertise_if_needed(doc, start_idx, resume)

        # Employment history is a special case because the template uses the first line in bold inside each role paragraph.
        block_end = next_candidate_placeholder_index(doc, start_idx + 1)
        if block_end == -1:
            block_end = len(doc.paragraphs)
        employment_idx = find_next_index(doc, ["Employment History"], start_idx, block_end)
        education_idx = find_next_index(doc, ["Education / Qualifications / Memberships", "Education / Qualifications", "Education"], employment_idx + 1 if employment_idx != -1 else start_idx, block_end)
        if employment_idx != -1 and education_idx != -1 and employment_idx + 1 < education_idx:
            replace_range_with_employment(doc.paragraphs, employment_idx + 1, education_idx, format_employment_groups(resume.employment_history))

        replace_section_content_in_block(doc, start_idx, "Education / Qualifications / Memberships", ["[repeat candidate resume for each of the candidates in this format]"], resume.education)

        if resume.additional_information:
            # Insert before the resume repeat marker.
            block_end = next_candidate_placeholder_index(doc, start_idx + 1)
            if block_end == -1:
                block_end = len(doc.paragraphs)
            marker_idx = find_next_index(doc, ["[repeat candidate resume for each of the candidates in this format]"], start_idx, block_end)
            if marker_idx != -1:
                marker_para = doc.paragraphs[marker_idx]
                add_heading = paragraph_before(marker_para, "Additional Information")
                current = add_heading
                # Clone the paragraph created from the heading but with normal paragraph formatting from the marker.
                for line in resume.additional_information:
                    new_p = deepcopy(marker_para._p)
                    current._p.addnext(new_p)
                    current = Paragraph(new_p, current._parent)
                    set_paragraph_text(current, line)

    remove_marker_in_block(doc, start_idx, "[repeat candidate resume for each of the candidates in this format]")
    return True


def remove_unused_candidate_blocks(doc: DocumentObject) -> None:
    # If the template contains more candidate placeholders than the source, remove those placeholder blocks.
    while True:
        start = next_candidate_placeholder_index(doc, 0)
        if start == -1:
            break
        end = next_candidate_placeholder_index(doc, start + 1)
        paragraphs = doc.paragraphs
        if end == -1:
            end = len(paragraphs)
        for p in paragraphs[start:end]:
            delete_paragraph(p)


def fill_template(report: ParsedReport, template_path: Path, output_path: Path) -> None:
    doc = Document(str(template_path))
    company = metadata_value(report, "Company")
    position = metadata_value(report, "Position")
    client = metadata_value(report, "Client")
    author = metadata_value(report, "Report Prepared By")
    date = metadata_value(report, "Date")

    replacements = {
        "[Role Title]": position,
        "[Client Company Name]": company,
        "[Primary Client Contact]": client,
        "[Report Author]": author,
        "[Report Date]": date,
        "[number]": str(len(report.candidates)),
    }
    replace_placeholders_everywhere(doc, replacements)

    # Front metadata table.
    if doc.tables:
        metadata_matrix = [
            ["Company", company],
            ["Position", position],
            ["Client", client],
            ["Report Prepared By", author],
            ["Date", date],
        ]
        fill_table_preserve_style(doc.tables[0], metadata_matrix)

    # Main Search Overview content comes from the information/source document.
    if report.search_overview:
        replace_section_content(doc, "Search Overview", ["Executive Summary"], report.search_overview)

    # Candidate overview table and core capability / heatmap table.
    if len(doc.tables) >= 2:
        fill_table_preserve_style(doc.tables[1], candidate_overview_matrix(report))
        if len(report.search_overview) > 3:
            insert_page_break_before_table(doc.tables[1])
    if len(doc.tables) >= 3 and report.heatmap_table:
        fill_table_preserve_style(doc.tables[2], report.heatmap_table)
        apply_core_capability_colours(doc.tables[2])

    # Insights & Alignment content comes from Heatmap Commentary.
    insight_heading = f"Insights & Alignment to {company}"
    replace_section_content(doc, insight_heading, ["Core Capabilities"], report.heatmap_commentary, bold_prefix_candidates=report.candidates)

    # Update the scoring guide if the source heatmap uses a 10-point scale.
    score_idx = find_para_index(doc, "Scoring guide", 0, exact=False)
    if score_idx != -1:
        set_paragraph_text(doc.paragraphs[score_idx], scoring_guide_text(report.heatmap_table))

    # Fill each repeated candidate summary/resume block in the template.
    filled = 0
    for candidate in report.candidates:
        if fill_candidate_block(doc, candidate, report.candidates):
            filled += 1
    remove_unused_candidate_blocks(doc)

    doc.save(str(output_path))
    if filled != len(report.candidates):
        print(f"Warning: filled {filled} candidate template blocks, but parsed {len(report.candidates)} candidates.")




# ------------------------- robust file resolution -------------------------


def normalise_filename(value: str) -> str:
    value = value.lower().replace("&", " and ")
    value = re.sub(r"\.docx$", "", value, flags=re.I)
    value = re.sub(r"[^a-z0-9]+", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def docx_candidates_near(base_dir: Path) -> List[Path]:
    base_dir = base_dir if base_dir and str(base_dir) not in {"", "."} else Path.cwd()
    candidates: List[Path] = []
    try:
        candidates.extend(sorted(base_dir.glob("*.docx")))
    except Exception:
        pass
    # Also check one level down. This helps when a ZIP extracts into a nested folder.
    try:
        for child in sorted(base_dir.iterdir()):
            if child.is_dir():
                candidates.extend(sorted(child.glob("*.docx")))
    except Exception:
        pass
    # Keep unique paths while preserving order.
    seen = set()
    unique = []
    for item in candidates:
        key = str(item.resolve()).lower()
        if key not in seen:
            seen.add(key)
            unique.append(item)
    return unique


def score_docx_candidate(path: Path, kind: str) -> int:
    name = normalise_filename(path.name)
    score = 0
    if kind == "source":
        positive = ["gre", "sample", "shortlist", "summary", "custom", "gpt", "editable"]
        negative = ["galvin", "rowley", "template", "final", "output"]
    else:
        positive = ["galvin", "rowley", "shortlist", "report", "template", "edit"]
        negative = ["gre", "sample", "custom", "gpt", "final", "output"]
    for token in positive:
        if token in name.split() or token in name:
            score += 4
    for token in negative:
        if token in name.split() or token in name:
            score -= 6
    if "shortlist" in name:
        score += 1
    return score


def resolve_docx_path(requested: Path, kind: str) -> Path:
    """Resolve DOCX paths robustly for non-technical Windows users.

    The runner normally passes exact paths, but users may copy files with hidden
    extensions, "(1)" suffixes, or into a one-level nested extracted folder.
    This function finds the most likely source/template DOCX before failing.
    """
    if requested and requested.exists():
        return requested

    base_dir = requested.parent if requested.parent and str(requested.parent) not in {""} else Path.cwd()
    raw = requested.name
    direct_names = [raw]
    if not raw.lower().endswith(".docx"):
        direct_names.append(raw + ".docx")
    if raw.lower().endswith(".docx"):
        stem = raw[:-5]
        direct_names.extend([stem + " (1).docx", stem + "(1).docx"])

    for name in direct_names:
        candidate = base_dir / name
        if candidate.exists():
            return candidate

    candidates = docx_candidates_near(base_dir)
    if not candidates:
        raise FileNotFoundError(
            f"{kind.title()} DOCX not found. I looked in: {base_dir}\n"
            "No .docx files were visible in that folder."
        )

    # If the requested stem is close to a real filename, prefer that.
    requested_norm = normalise_filename(raw)
    close_matches = []
    for candidate in candidates:
        candidate_norm = normalise_filename(candidate.name)
        if requested_norm and (requested_norm in candidate_norm or candidate_norm in requested_norm):
            close_matches.append(candidate)
    if len(close_matches) == 1:
        return close_matches[0]

    ranked = sorted(((score_docx_candidate(c, kind), c) for c in candidates), key=lambda item: item[0], reverse=True)
    if ranked and ranked[0][0] > 0 and (len(ranked) == 1 or ranked[0][0] > ranked[1][0]):
        return ranked[0][1]

    visible = "\n".join(f"  - {c.name}" for c in candidates)
    raise FileNotFoundError(
        f"Could not confidently identify the {kind} DOCX. Files found near {base_dir}:\n{visible}\n\n"
        "Rename the files to the standard names or pass the exact file name with --source and --template."
    )


# ------------------------- CLI -------------------------


def main() -> None:
    parser = argparse.ArgumentParser(description="Fill the Galvin-Rowley shortlist template while preserving its Word styling.")
    parser.add_argument("--source", required=True, type=Path, help="GRE custom-GPT shortlist summary DOCX containing the information")
    parser.add_argument("--template", type=Path, default=None, help="Galvin-Rowley shortlist report template DOCX to style-match")
    parser.add_argument("--style-template", type=Path, default=None, help="Alias for --template, kept for backwards compatibility")
    parser.add_argument("--output", required=True, type=Path, help="Output DOCX path")
    args = parser.parse_args()

    template = args.template or args.style_template
    if template is None:
        raise FileNotFoundError("Template DOCX not supplied. Use --template followed by the Galvin-Rowley template file name.")

    source_path = resolve_docx_path(args.source, "source")
    template_path = resolve_docx_path(template, "template")

    report = parse_report(source_path)
    fill_template(report, template_path, args.output)

    print(f"Wrote {args.output}")
    print(f"Source used: {source_path}")
    print(f"Template used: {template_path}")
    print(f"Candidates parsed: {len(report.candidates)}")
    print(f"Resumes parsed: {sum(1 for c in report.candidates if c.resume)}")
    print(f"Heatmap rows: {max(len(report.heatmap_table) - 1, 0)}")
    print("Style mode: filled the supplied Galvin-Rowley template in-place")
    print("Core Capabilities colours: v4 hard-applied; Total column navy; scores: 0-2 red, 3-4 yellow, 5-6 light blue, 7-10 dark blue")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("\nERROR:", exc, file=sys.stderr)
        sys.exit(1)
