"""Summarize the selected work reports and build the editable KPI presentation."""

import re
import unicodedata
from collections import Counter, defaultdict
from copy import deepcopy
from dataclasses import dataclass
from datetime import date
from io import BytesIO
from typing import Optional
from zipfile import BadZipFile

from lxml.etree import XMLSyntaxError
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.exc import PackageNotFoundError
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

FONT = "Microsoft JhengHei"
INK = "25292A"
TEXT = "313638"
MUTED = "555D5F"
ACCENT = "A6371F"
WHITE = "FFFFFF"
PALE = "F8EEEB"
STRIPE = "F4F4F4"
EMPTY_VALUES = {"", "-", "--", "n/a", "na", "n.a.", "無", "未填"}
STATUS_LABELS = {
    "完成": "已完成", "結案": "已完成", "已結案": "已完成",
    "進行中": "未完成", "執行中": "未完成", "開發中": "未完成",
    "暫停": "暫停開發",
}
PROJECT_LABELS = {
    "rd": "研發", "r&d": "研發", "pm": "PM", "fae": "FAE",
    "fae/客訴": "FAE/客訴", "fae客訴": "FAE/客訴", "客訴": "FAE/客訴",
}
IMPORTANT_LIMIT = 4


class KpiTemplateError(ValueError):
    pass


def clean_text(value):
    # Legacy spreadsheet text can contain characters that are invalid in XML.
    return " ".join("".join(
        " " if char.isspace() else char for char in str(value or "")
        if char.isspace() or not unicodedata.category(char).startswith("C")
    ).split())


def normalized(value):
    return unicodedata.normalize("NFKC", value).casefold()


def known_value(value):
    return "" if normalized(value) in EMPTY_VALUES else value


@dataclass(frozen=True)
class WorkEntry:
    id: int
    activity: date
    updated: str
    follow_up: Optional[date]
    data: dict


@dataclass(frozen=True)
class Project:
    title: str
    customer: str
    category: str
    status: str
    follow_up: Optional[date]
    activity: date
    progress: str
    details: str
    reason: str
    priority: int
    source: int


@dataclass(frozen=True)
class WorkSummary:
    project_count: int
    report_count: int
    customer_count: int
    completed: int
    overdue: int
    customers: Counter
    customer_types: Counter
    categories: Counter
    statuses: Counter
    important: list


def date_key(entry):
    return entry.activity, entry.updated or "", entry.id


def project_summary(entries, cutoff):
    latest = entries[0]
    data = latest.data
    category = data["專案類別"]
    status = data["執行狀態"]
    customer_status = data["客戶狀態"]
    due = latest.follow_up
    if due and due < cutoff and status != "已完成":
        priority, reason = 6, "追蹤逾期"
    elif category == "FAE/客訴":
        priority, reason = 5, "客訴案件"
    elif status == "暫停開發":
        priority, reason = 4, "暫停開發"
    elif customer_status in ("送樣中", "已量產", "已導入"):
        priority, reason = 3, customer_status
    elif status == "已完成":
        priority, reason = 2, "已完成"
    elif due:
        priority, reason = 1, "已有追蹤日期"
    else:
        priority, reason = 0, "近期更新"
    progress_entry = next((entry for entry in entries if entry.data["進度說明"]), latest)
    progress = progress_entry.data["進度說明"] or data["專案內容"] or data["備註"]
    return Project(
        title=data["專案名稱"] or data["專案內容"] or f"工作報告 {latest.id}",
        customer=data["客戶名稱"], category=category, status=status,
        follow_up=due, activity=latest.activity, progress=progress,
        details=data["專案內容"], reason=reason, priority=priority, source=progress_entry.id,
    )


def summarize(entries, cutoff):
    projects_by_key = defaultdict(list)
    customer_names = {}
    customer_types = {}
    for entry in sorted(entries, key=date_key, reverse=True):
        data = {key: known_value(clean_text(value)) for key, value in entry.data.items()}
        title, details = data["專案名稱"], data["專案內容"]
        if not any((title, details, data["進度說明"], data["備註"])):
            continue
        customer = normalized(data["客戶名稱"])
        if customer:
            customer_names.setdefault(customer, data["客戶名稱"])
            if data["客戶類型"]:
                customer_types.setdefault(customer, data["客戶類型"])
        category = data["專案類別"]
        status = data["執行狀態"]
        data["專案類別"] = PROJECT_LABELS.get(normalized(category).replace(" ", ""), category or "未分類")
        data["執行狀態"] = STATUS_LABELS.get(status, status or "未填寫")
        key = (customer, normalized(title)) if title else (customer, normalized(details), entry.id if not details else None)
        projects_by_key[key].append(WorkEntry(entry.id, entry.activity, entry.updated, entry.follow_up, data))
    projects = [project_summary(group, cutoff) for group in projects_by_key.values()]
    labels = {}
    types = Counter()
    for name in customer_names:
        label = customer_types.get(name, "未分類")
        types[labels.setdefault(normalized(label), label)] += 1
    return WorkSummary(
        len(projects), len(entries), len(customer_names),
        sum(project.status == "已完成" for project in projects),
        sum(project.priority == 6 for project in projects),
        Counter(customer_names[normalized(project.customer)] for project in projects if project.customer),
        types, Counter(project.category for project in projects), Counter(project.status for project in projects),
        sorted(projects, key=lambda project: (project.priority, project.activity, project.source), reverse=True)[:IMPORTANT_LIMIT],
    )


def clip(text, limit):
    units = 0
    prefix = 0
    for index, char in enumerate(text):
        units += 2 if unicodedata.east_asian_width(char) in ("W", "F", "A") else 1
        if units <= limit - 2:
            prefix = index + 1
        if units > limit:
            return text[:prefix].rstrip() + "…"
    return text


def format_frame(frame, lines, size, color, bold=False, alignment=PP_ALIGN.LEFT):
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    for index, line in enumerate(lines.split("\n")):
        paragraph = frame.add_paragraph() if index else frame.paragraphs[0]
        paragraph.alignment = alignment
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(0)
        paragraph.line_spacing = 1.12
        run = paragraph.add_run()
        run.text = line
        font = run.font
        font.name = FONT
        font.size = Pt(size)
        font.color.rgb = RGBColor.from_string(color)
        font.bold = bold
        properties = run._r.get_or_add_rPr()
        east_asian = OxmlElement("a:ea")
        east_asian.set("typeface", FONT)
        properties.append(east_asian)


def text_box(slide, x, y, width, height, value, size, color=TEXT, bold=False, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(width), Inches(height))
    frame = box.text_frame
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    format_frame(frame, value, size, color, bold, align)


def data_table(slide, x, y, widths, row_heights, rows, size, number_columns=()):
    table = slide.shapes.add_table(
        len(rows), len(widths), Inches(x), Inches(y), Inches(sum(widths)), Inches(sum(row_heights)),
    ).table
    table.first_row = table.horz_banding = False
    for column, width in zip(table.columns, widths):
        column.width = Inches(width)
    for index, (values, height) in enumerate(zip(rows, row_heights)):
        table.rows[index].height = Inches(height)
        for col, value in enumerate(values):
            cell = table.cell(index, col)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(PALE if index == 0 else STRIPE if index % 2 == 0 else WHITE)
            properties = cell._tc.get_or_add_tcPr()
            for edge in ("L", "R", "T", "B"):
                line = OxmlElement(f"a:ln{edge}")
                line.append(OxmlElement("a:noFill"))
                properties.insert(len(properties) - 1, line)
            cell.margin_left = cell.margin_right = Inches(0.12)
            cell.margin_top = cell.margin_bottom = Inches(0.035)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            format_frame(
                cell.text_frame, str(value), size, INK if index == 0 else TEXT,
                index == 0, PP_ALIGN.RIGHT if col in number_columns else PP_ALIGN.LEFT,
            )


def open_kpi_template(template):
    try:
        deck = Presentation(BytesIO(template))
    except (BadZipFile, KeyError, OSError, PackageNotFoundError, ValueError, XMLSyntaxError) as error:
        raise KpiTemplateError("無法讀取 TRIO PowerPoint 範本。") from error
    sample = next((
        slide for slide in deck.slides
        if slide.slide_layout.name == "Blank" and slide.shapes.title is not None
        and any(shape.placeholder_format.type == PP_PLACEHOLDER.FOOTER for shape in slide.placeholders)
    ), None)
    if sample is None or not (13.3 < deck.slide_width.inches < 13.4 and deck.slide_height.inches == 7.5):
        raise KpiTemplateError("TRIO 範本缺少附有公司標頭及頁尾的內容版面。")
    return deck, sample


def person_slide(deck, sample, person, period, title):
    slide = deck.slides.add_slide(sample.slide_layout)
    for shape in list(slide.shapes):
        slide.shapes._spTree.remove(shape._element)
    # The sample's text placeholders have no slide-owned resources. Logo and header stay in the layout.
    for placeholder in sample.placeholders:
        slide.shapes._spTree.insert_element_before(deepcopy(placeholder._element), "p:extLst")
    slide.shapes.title.text_frame.paragraphs[0].add_run().text = title
    text_box(slide, 0.92, 1.08, 8.45, 0.40, clip(clean_text(person), 54), 17, ACCENT, True)
    text_box(slide, 9.34, 1.08, 3.35, 0.40, period, 15, MUTED, align=PP_ALIGN.RIGHT)
    return slide


def distribution_rows(counter, max_rows=5):
    ranked = sorted(counter.items(), key=lambda item: (-item[1], normalized(item[0])))
    rows = [(clip(label, 18), str(value)) for label, value in ranked[:max_rows]]
    if len(ranked) > max_rows:
        rows.append(("其餘", str(sum(value for _, value in ranked[max_rows:]))))
    return rows or [("無資料", "")]


def add_overview(deck, sample, person, period, summary, cutoff):
    slide = person_slide(deck, sample, person, period, "工作概況")
    metrics = (
        ("專案數", summary.project_count), ("客戶數", summary.customer_count),
        ("已完成專案", summary.completed), ("逾期追蹤", summary.overdue),
    )
    for index, (label, value) in enumerate(metrics):
        x = 0.92 + index * 3.00
        text_box(slide, x, 1.72, 2.78, 0.68, str(value), 39, INK, True)
        text_box(slide, x, 2.43, 2.78, 0.37, label, 16, MUTED)
    text_box(slide, 0.92, 3.00, 11.77, 0.37, f"本期工作報告 {summary.report_count} 筆", 16, ACCENT, True)
    if not summary.project_count:
        return
    categories = (
        ("主要客戶", "專案", summary.customers), ("客戶類別", "客戶", summary.customer_types),
        ("專案類別", "專案", summary.categories), ("執行狀態", "專案", summary.statuses),
    )
    for index, (label, unit, counts) in enumerate(categories):
        rows = [(label, unit), *distribution_rows(counts)]
        data_table(slide, 0.92 + index * 3.00, 3.52, (2.07, 0.70), [0.45] + [0.43] * (len(rows) - 1), rows, 14, (1,))
    slide.notes_slide.notes_text_frame.text = "\n\n".join(
        "\n".join([label, *(f"{name}　{count} {unit}" for name, count in counts.most_common())])
        for label, unit, counts in categories if counts
    )
    text_box(
        slide, 0.92, 6.67, 11.77, 0.28,
        f"同一客戶同名專案合併計算。客戶類別採本期最近填寫值。逾期判定日 {cutoff:%Y/%m/%d}。",
        11, MUTED,
    )


def add_important(deck, sample, person, period, summary):
    slide = person_slide(deck, sample, person, period, "重要專案")
    if not summary.important:
        text_box(slide, 0.92, 2.04, 11.77, 0.55, "本期沒有可整理的專案。", 20, MUTED)
        return
    rows = [("專案與客戶", "工作進度摘錄", "入選原因與追蹤")]
    notes = []
    for project in summary.important:
        identity = "\n".join((clip(project.title, 36), clip(project.customer or "未填客戶", 20)))
        due = f"追蹤 {project.follow_up:%Y/%m/%d}" if project.follow_up else "追蹤日期未填"
        state = project.reason if project.reason == project.status else f"{project.reason}／{project.status}"
        rows.append((identity, clip(project.progress or "尚未填寫進度。", 96), f"{clip(state, 24)}\n{due}"))
        notes.append(
            f"{project.title}\n客戶 {project.customer or '未填寫'}　專案類別 {project.category}　"
            f"最近更新 {project.activity:%Y/%m/%d}　來源報告 #{project.source}\n"
            f"專案內容 {project.details or '未填寫'}\n進度 {project.progress or '未填寫'}"
        )
    data_table(slide, 0.92, 1.74, (3.00, 5.97, 2.80), [0.49] + [1.05] * (len(rows) - 1), rows, 15)
    text_box(
        slide, 0.92, 6.67, 11.77, 0.28,
        f"最多列出 {IMPORTANT_LIMIT} 個專案。完整摘錄與來源報告編號見簡報備註。", 11, MUTED,
    )
    slide.notes_slide.notes_text_frame.text = "\n\n".join(notes)


def write_kpi_presentation(output, people, start, end, cutoff, template):
    deck, sample = open_kpi_template(template)
    source_slide_ids = list(deck.slides._sldIdLst)
    deck.core_properties.title = "TDL 研發 KPI 月報"
    deck.core_properties.author = "TDL 研發報告管理系統"
    period = start if start == end else f"{start} 至 {end}"
    for person, entries in people:
        summary = summarize(entries, cutoff)
        add_overview(deck, sample, person, period, summary, cutoff)
        add_important(deck, sample, person, period, summary)
    for slide_id in source_slide_ids:
        deck.part.drop_rel(slide_id.rId)
        deck.slides._sldIdLst.remove(slide_id)
    deck.save(output)
