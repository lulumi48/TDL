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
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.exc import PackageNotFoundError
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from excel_import import CUSTOMER_TYPE_OPTIONS, customer_type_matches
from market_signals import AI_SERVER, AUTO, CONSUMER, OPTICAL, POWER, RENEWABLE
from market_project import SECTORS

FONT = "Microsoft JhengHei"
INK = "25292A"
TEXT = "313638"
MUTED = "555D5F"
ACCENT = "2368A8"
WHITE = "FFFFFF"
PALE = "EAF1F9"
STRIPE = "F4F4F4"
NAVY = "14273E"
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
TRIO_NAMES = {
    "trio", "triotechnologyinternationalgroup", "triotechnologyinternationalgroupcoltd",
    "三集瑞", "三集瑞科技", "三集瑞科技國際集團", "三集瑞科技國際集團股份有限公司",
}
SERVER = "伺服器／資料中心"
NETWORK = "一般網通"
APPLICATION_TERMS = (
    (AI_SERVER, r"(?:ai|gpu)[ /-]*(?:伺服器|服务器|server|機櫃|机柜|rack|資料中心|数据中心|data[ -]?center)|ai[ -]*(?:加速器|訓練|训练|推論|推理)|\b(?:nvl72|nvl144|gb200|gb300|hgx|dgx)\b"),
    (OPTICAL, r"光模[組组塊块]|光[收接][發发]模[組组塊块]|光收[發发]器|矽光子|硅光子|光[引]擎|\b(?:optical[ -](?:transceiver|module)|cpo|lpo|npo)\b"),
    (SERVER, r"伺服器|服务器|資料中心|數據中心|数据中心|\b(?:server|data[ -]?cent(?:er|re)|hpc)\b"),
    (NETWORK, r"網通|网通|交換器|交换机|路由器|基地台|光通訊|光通信|\b(?:router|ethernet|pon|telecom)\b"),
    (AUTO, r"車[用載規]|车[用载规]|汽車|汽车|電動車|电动车|新能源[車车]|\b(?:bev|phev|ev|automotive|aec[- ]?q\d+)\b"),
    ("工業／自動化", r"工業|工业|機器人|机器人|自動化|自动化|\b(?:ipc|plc|robotics?)\b"),
    (CONSUMER, r"消費性|消費電子|消费电子|消费性|筆電|筆記型電腦|手机|手機|平板電腦|穿戴|\b(?:notebook|laptop|smartphone|tablet|atx)\b"),
    ("醫療", r"醫療|医疗|醫電|\bmedical\b"),
    (RENEWABLE, r"新能源(?![汽車车])|儲能|储能|逆變器|逆变器|光伏|太陽能|太阳能|風電|风电|\b(?:bess|ess|inverter)\b"),
)
APPLICATION_PATTERNS = tuple((label, re.compile(pattern)) for label, pattern in APPLICATION_TERMS)
POWER_TERMS = re.compile(r"電源|电源|供電|供电|功率轉換|\b(?:psu|ups|bbu|hvdc|ac[ -/]*dc|dc[ -/]*dc)\b")
ADOPTION_STAGES = {"已導入", "已量產", "入bom"}
APPLICATION_ACTIONS = {
    AI_SERVER: "確認 AI 機櫃功耗、磁性元件密度及驗證時程。",
    POWER: "核對效率、溫升及 HVDC 或高頻供電規格。",
    RENEWABLE: "核對儲能及逆變器的功率、壽命與認證。",
    AUTO: "核對車規可靠度、送樣與平台認證時程。",
    OPTICAL: "確認 800G／1.6T 平台的尺寸、功耗與送樣時程。",
    CONSUMER: "核對拉貨、成本目標及新品導入時程。",
}
EQUIPMENT_TERMS = re.compile(
    r"儀器|仪器|設備|设备|機台|机台|實驗桌|实验桌|測試機|测试机|量測機|量测机|"
    r"測試儀|测试仪|分析儀|分析仪|示波器|可程式電源|可编程电源|溫控器|温控器|"
    r"壓機|压机|高溫爐|高温炉|均質機|均质机|攪拌機|搅拌机|3d[列打]印機|3d打印机|"
    r"\b(?:lcr|lrc)\s*meter\b|\b(?:oscilloscope|bh analyzer|impedance analyzer|equipment|instrument)\b",
    re.IGNORECASE,
)
PROCUREMENT_TERMS = re.compile(
    r"採購|采购|購置|购置|請購|请购|下單|下单|訂購|订购|詢價|询价|比價|比价|報價|报价|"
    r"到貨|到货|進廠|进厂|到廠|到厂|進場|进场|驗收|验收|交機|交机|"
    r"\b(?:purchase|procurement|ordered|quotation|delivery|commissioning)\b", re.IGNORECASE,
)
EQUIPMENT_STAGES = (
    ("到貨／驗收", r"已(?:到貨|到货|進廠|进厂|到廠|到厂|進場|进场|交機|交机|驗收|验收)|(?:驗收|验收)(?:完成|通過|通过)|\bdelivered\b"),
    ("已採購／採購中", r"已(?:採購|采购|購置|购置|訂購|订购|下單|下单|請購|请购)|(?:採購|采购|請購|请购|訂購|订购)中|待(?:到貨|到货|交機|交机)|\bordered\b"),
    ("計畫／評估", r"計畫|计划|規劃|规划|評估|评估|詢價|询价|比價|比价|報價|报价|待(?:採購|采购|請購|请购|下單|下单)|\bquotation\b"),
)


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


def customer_key(value):
    key = normalized(value)
    return "trio" if re.sub(r"[\W_]+", "", key) in TRIO_NAMES else key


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
    customer_status: str
    category: str
    status: str
    follow_up: Optional[date]
    activity: date
    progress: str
    details: str
    reason: str
    priority: int
    source: int
    customer_application: str


@dataclass(frozen=True)
class WorkSummary:
    project_count: int
    report_count: int
    customer_count: int
    completed: int
    overdue: int
    customers: list
    customer_types: Counter
    categories: Counter
    statuses: Counter
    important: list
    projects: list
    applications: Counter


@dataclass(frozen=True)
class CustomerSummary:
    name: str
    category: str
    projects: list

    def row(self, denominator):
        return (
            self.name, self.category, len(self.projects), percent(len(self.projects), denominator),
            sum(project.status == "已完成" for project in self.projects),
            sum(project.customer_status == "送樣中" for project in self.projects),
            sum(normalized(project.customer_status) in ADOPTION_STAGES for project in self.projects),
            sum(project.priority == 6 for project in self.projects),
        )


@dataclass(frozen=True)
class DepartmentProject:
    project: Project
    people: frozenset
    application: str
    adopted: bool


@dataclass(frozen=True)
class ProcurementRecord:
    project: Project
    owners: str
    entry: WorkEntry
    evidence: str
    stage: str


def date_key(entry):
    return entry.activity, entry.updated or "", entry.id


def project_summary(entries, cutoff):
    latest = entries[0]
    data = latest.data
    category = data["專案類別"]
    status = data["執行狀態"]
    customer_status = data["客戶狀態"]
    due = latest.follow_up
    if due and due < cutoff and status not in ("已完成", "暫停開發"):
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
        customer=data["客戶名稱"], customer_status=customer_status, category=category, status=status,
        follow_up=due, activity=latest.activity, progress=progress,
        details=data["專案內容"], reason=reason, priority=priority, source=progress_entry.id,
        customer_application=classify_customer_application(entries),
    )


def normalize_work(entries):
    for entry in sorted(entries, key=date_key, reverse=True):
        data = {key: known_value(clean_text(value)) for key, value in entry.data.items()}
        if not any(data[key] for key in ("專案名稱", "專案內容", "進度說明", "備註")):
            continue
        category = data["專案類別"]
        status = data["執行狀態"]
        data["專案類別"] = PROJECT_LABELS.get(normalized(category).replace(" ", ""), category or "未分類")
        data["執行狀態"] = STATUS_LABELS.get(status, status or "未填寫")
        yield WorkEntry(entry.id, entry.activity, entry.updated, entry.follow_up, data)


def group_projects(entries):
    projects_by_key = defaultdict(list)
    for entry in entries:
        data = entry.data
        customer = customer_key(data["客戶名稱"])
        title, details = data["專案名稱"], data["專案內容"]
        key = (customer, normalized(title)) if title else (customer, normalized(details), entry.id if not details else None)
        projects_by_key[key].append(entry)
    return projects_by_key.values()


def customer_labels(entries):
    names, types = {}, {}
    for entry in entries:
        data = entry.data
        key = customer_key(data["客戶名稱"])
        if key:
            names.setdefault(key, "TRIO" if key == "trio" else data["客戶名稱"])
            if data["客戶類型"]:
                types.setdefault(key, data["客戶類型"])
    return names, types


def summarize(entries, cutoff):
    work = list(normalize_work(entries))
    customer_names, customer_types = customer_labels(work)
    projects = [project_summary(group, cutoff) for group in group_projects(work)]
    customers = [
        CustomerSummary(customer_names[key], customer_types.get(key, "未分類"), group)
        for key, group in group_analysis((project for project in projects if project.customer),
                                         lambda project: customer_key(project.customer))
    ]
    important = sorted(projects, key=project_priority, reverse=True)[:IMPORTANT_LIMIT]
    customer_order = {key: index for index, key in enumerate(dict.fromkeys(customer_key(p.customer) for p in important))}
    important.sort(key=lambda project: customer_order[customer_key(project.customer)])
    labels = {}
    types = Counter()
    for name in customer_names:
        label = customer_types.get(name, "未分類")
        types[labels.setdefault(normalized(label), label)] += 1
    return WorkSummary(
        len(projects), len(entries), len(customer_names),
        sum(project.status == "已完成" for project in projects),
        sum(project.priority == 6 for project in projects),
        customers,
        types, Counter(project.category for project in projects), Counter(project.status for project in projects),
        important, projects, Counter(project.customer_application for project in projects),
    )


def project_priority(project):
    return project.priority, project.activity, project.source


def classify_customer_application(entries):
    # Respect the report's selected application, including the explicit "其他" option.
    for entry in entries:
        label = entry.data["客戶類型"]
        if label:
            matches = customer_type_matches(label)
            if len(matches) == 1:
                return matches[0]
            if len(matches) > 1:
                return "待確認"
    for field in ("專案名稱", "專案內容", "進度說明"):
        matches = {match for entry in entries for match in customer_type_matches(entry.data[field])
                   if match != "其他"}
        if matches:
            return next(iter(matches)) if len(matches) == 1 else "待確認"
    return "未分類"


def classify_application(entries):
    field_weights = (("專案名稱", 5), ("客戶類型", 3), ("專案內容", 3), ("進度說明", 1))
    scores = {}
    for label, pattern in APPLICATION_PATTERNS:
        score = sum(
            weight for field, weight in field_weights
            if any(pattern.search(normalized(entry.data[field])) for entry in entries)
        )
        if score:
            scores[label] = score
    if AI_SERVER in scores:
        scores.pop(SERVER, None)
    if OPTICAL in scores:
        scores.pop(NETWORK, None)
    if not scores:
        if any(POWER_TERMS.search(normalized(entry.data[field])) for entry in entries for field, _ in field_weights):
            return POWER
        return "未分類"
    highest = max(scores.values())
    leaders = [label for label, score in scores.items() if score == highest]
    return leaders[0] if len(leaders) == 1 else "待確認"


def department_projects(people, cutoff):
    owners = {entry.id: index for index, (_, reports) in enumerate(people) for entry in reports}
    entries = list(normalize_work(entry for _, reports in people for entry in reports))
    projects = [
        DepartmentProject(
            project_summary(group, cutoff), frozenset(owners[entry.id] for entry in group),
            classify_application(group), normalized(group[0].data["客戶狀態"]) in ADOPTION_STAGES,
        )
        for group in group_projects(entries)
    ]
    names, types = customer_labels(entries)
    return projects, names, types


def equipment_evidence(entry):
    title = clean_text(entry.data.get("專案名稱"))
    title_equipment = bool(EQUIPMENT_TERMS.search(title))
    title_purchase = title_equipment and bool(PROCUREMENT_TERMS.search(title))
    matches = []
    for field in ("進度說明", "專案內容", "備註"):
        content = str(entry.data.get(field) or "")
        clauses = [clean_text(part) for part in re.split(r"[\r\n。；;]+", content) if part.strip()]
        for clause in clauses:
            equipment = bool(EQUIPMENT_TERMS.search(clause))
            purchase = bool(PROCUREMENT_TERMS.search(clause))
            describes_stage = any(re.search(pattern, clause, re.IGNORECASE) for _, pattern in EQUIPMENT_STAGES)
            if (purchase and (equipment or title_equipment)) or (title_purchase and (equipment or describes_stage)):
                matches.append(clause)
    if title_purchase:
        matches.append(title)
    return "；".join(dict.fromkeys(matches))


def procurement_stage(evidence):
    stages = [label for label, pattern in EQUIPMENT_STAGES if re.search(pattern, evidence, re.IGNORECASE)]
    if len(stages) > 1:
        return "多階段進度"
    return stages[0] if stages else "進度待確認"


def equipment_procurements(people, cutoff):
    raw = {entry.id: entry for _, reports in people for entry in reports}
    owners = {entry.id: person for person, reports in people for entry in reports}
    records = []
    for group in group_projects(normalize_work(raw.values())):
        for entry in group:
            evidence = equipment_evidence(raw[entry.id])
            if evidence:
                participants = "、".join(dict.fromkeys(owners[item.id] for item in group))
                records.append(ProcurementRecord(project_summary(group, cutoff), participants,
                                                 entry, evidence, procurement_stage(evidence)))
                break
    return sorted(records, key=lambda record: date_key(record.entry), reverse=True)


def group_analysis(projects, key):
    groups = defaultdict(list)
    for project in projects:
        groups[key(project)].append(project)
    return sorted(groups.items(), key=lambda item: (-len(item[1]), normalized(item[0])))


def completed(projects):
    return sum(entry.project.status == "已完成" for entry in projects)


def overdue(projects):
    return sum(entry.project.priority == 6 for entry in projects)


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


def text_chunks(text, limit):
    """Split long procurement evidence into table-sized rows without dropping text."""
    chunk = []
    units = 0
    for char in text:
        width = 2 if unicodedata.east_asian_width(char) in ("W", "F", "A") else 1
        if units + width > limit:
            yield "".join(chunk)
            chunk, units = [], 0
        chunk.append(char)
        units += width
    if chunk:
        yield "".join(chunk)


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
    return box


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
    return table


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


def rounded_panel(slide, x, y, width, height, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(width), Inches(height))
    shape.adjustments[0] = 0.10
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(color)
    shape.line.fill.background()


def metric_strip(slide, metrics, shaded=False):
    if shaded:
        rounded_panel(slide, 0.78, 1.56, 12.03, 1.22, NAVY)
    for index, (label, value) in enumerate(metrics):
        x = 0.92 + index * 3.00
        text_box(slide, x, 1.72, 2.78, 0.68, str(value), 39, WHITE if shaded else INK, True)
        text_box(slide, x, 2.43, 2.78, 0.37, label, 16, PALE if shaded else MUTED)


def person_role(summary):
    roles = {"FAE" if label == "FAE/客訴" else "RD" if label == "研發" else label
             for label in summary.categories}
    labels = [role for role in ("FAE", "PM", "RD") if role in roles]
    return "／".join(labels) + " 工作整理" if labels else "工作整理"


def project_customer(project):
    return "TRIO" if customer_key(project.customer) == "trio" else project.customer or "未填客戶"


def add_overview(deck, sample, person, period, summary, cutoff):
    slide = person_slide(deck, sample, f"{person}｜工作概況與重點成果", period, person_role(summary))
    metric_strip(slide, (
        ("專案件數", summary.project_count), ("客戶數", summary.customer_count),
        ("已完成", summary.completed), ("逾期追蹤", summary.overdue),
    ), shaded=True)
    if not summary.project_count:
        text_box(slide, 0.92, 3.05, 11.77, 0.43, "本期沒有可整理的工作報告。", 17, MUTED)
        return
    named = sum(len(customer.projects) for customer in summary.customers)
    statuses = "　".join(f"{label} {count} 件" for label, count in summary.statuses.most_common(4))
    text_box(slide, 0.92, 2.85, 11.77, 0.32,
             clip(f"{statuses}　｜　工作報告 {summary.report_count} 筆", 112), 15, ACCENT, True)
    text_box(slide, 0.92, 3.23, 7.05, 0.27, "工作內容｜主要客戶", 15, ACCENT, True)
    text_box(slide, 8.23, 3.23, 4.46, 0.27, "主要客戶應用", 15, ACCENT, True)
    customers = [("客戶", "專案", "完成", "送樣", "導入／量產")]
    for customer in summary.customers[:4]:
        name, _, count, _, done, sampling, adopted, _ = customer.row(named)
        customers.append((clip(name, 28), count, done, sampling, adopted))
    data_table(slide, 0.92, 3.57, (2.66, 0.96, 0.96, 0.96, 1.50),
               [0.33] * len(customers), customers, 11.5, (1, 2, 3, 4))
    applications = [("應用分類", "專案", "完成")]
    for label, count in summary.applications.most_common(4):
        done = sum(p.customer_application == label and p.status == "已完成" for p in summary.projects)
        applications.append((clip(label, 30), count, done))
    data_table(slide, 8.23, 3.57, (2.64, 0.91, 0.91),
               [0.33] * len(applications), applications, 11.5, (1, 2))
    text_box(slide, 0.92, 5.35, 11.77, 0.28, "本期工作重點", 16, ACCENT, True)
    highlights = sorted(summary.important, key=project_priority, reverse=True)[:3]
    for index, project in enumerate(highlights):
        x = 0.92 + 3.99 * index
        rounded_panel(slide, x, 5.68, 3.70, 1.02, PALE)
        title = f"{project_customer(project)}｜{project.title}"
        text_box(slide, x + 0.12, 5.78, 3.46, 0.26, clip(title, 35), 12.5, INK, True)
        text_box(slide, x + 0.12, 6.06, 3.46, 0.58, clip(project.progress or "尚未填寫進度。", 77), 11.5, TEXT)
    department_footnote(slide, f"依本期最近紀錄統計，未填客戶 {summary.project_count - named} 件。全部客戶及專案分類數據見簡報備註。", y=6.78)
    notes = ["全部客戶明細", f"專案 {summary.project_count} 件；報告 {summary.report_count} 筆"]
    for customer in summary.customers:
        name, category, total, share, done, sampling, adopted, late = customer.row(named)
        notes.append(f"{name}　{category}　{total} 件（{share}）　完成 {done}　送樣 {sampling}　導入或量產 {adopted}　逾期 {late}")
    for label, counter in (("客戶應用", summary.applications), ("專案類別", summary.categories), ("執行狀態", summary.statuses)):
        notes.extend(["", label, *(f"{category}　{count}" for category, count in counter.most_common())])
    notes.extend(["", f"逾期判定日 {cutoff:%Y/%m/%d}", *(project_note(p) for p in highlights)])
    slide.notes_slide.notes_text_frame.text = "\n".join(notes)


def add_important(deck, sample, person, period, summary):
    slide = person_slide(deck, sample, person, period, person_role(summary))
    text_box(slide, 0.92, 1.61, 11.77, 0.32, "關鍵專案／執行進展", 16, ACCENT, True)
    if not summary.important:
        text_box(slide, 0.92, 2.04, 11.77, 0.55, "本期沒有可整理的專案。", 20, MUTED)
        return
    rows = [("客戶／應用", "專案", "需求及最新進度", "狀態／追蹤")]
    for project in summary.important:
        rows.append((
            f"{clip(project_customer(project), 24)}\n{clip(project.customer_application, 24)}",
            clip(project.title, 38),
            clip(project.progress or "尚未填寫進度。", 118),
            f"{clip(project.status + '／' + (project.customer_status or '階段未填'), 27)}\n{follow_up_label(project)}",
        ))
    data_table(slide, 0.92, 2.02, (2.35, 2.65, 4.67, 2.10),
               [0.38] + [0.69] * (len(rows) - 1), rows, 12.5)
    text_box(slide, 0.92, 5.34, 11.77, 0.30, "後續追蹤重點", 16, ACCENT, True)
    pending = sorted(
        (project for project in summary.projects if project.status not in ("已完成", "暫停開發")),
        key=lambda project: (project.follow_up is None, project.follow_up or date.max, -project.priority),
    )
    for index, project in enumerate(pending[:3]):
        identity = f"{project_customer(project)}｜{project.title}"
        detail = f"{project.reason}・{follow_up_label(project)}"
        text_box(slide, 0.92, 5.76 + index * 0.34, 11.77, 0.31,
                 clip(f"• {identity}　{detail}", 112), 13, TEXT)
    if not pending:
        text_box(slide, 0.92, 5.76, 11.77, 0.30, "本期專案均已完成或暫停開發。", 14, MUTED)
    department_footnote(slide, "依專案追蹤優先順序整理。完整關鍵專案進度、追蹤清單與來源見簡報備註。", y=6.80)
    slide.notes_slide.notes_text_frame.text = "\n\n".join([
        "關鍵專案／執行進展", *(project_note(project) for project in summary.important),
        "後續追蹤明細", *(project_note(project) for project in pending),
    ])


def follow_up_label(project):
    return f"{project.follow_up:%Y/%m/%d}" if project.follow_up else "未填日期"


def project_note(project):
    return (
        f"{project.title}\n客戶 {project.customer or '未填寫'}　客戶階段 {project.customer_status or '未填寫'}\n"
        f"客戶應用 {project.customer_application}　專案類別 {project.category}　執行狀態 {project.status}　追蹤 {follow_up_label(project)}\n"
        f"最近更新 {project.activity:%Y/%m/%d}　來源報告 #{project.source}\n"
        f"專案內容 {project.details or '未填寫'}\n進度 {project.progress or '未填寫'}"
    )


def department_table(slide, widths, headers, values, number_columns, y=3.03):
    rows = [headers, *values]
    return data_table(slide, 0.92, y, widths, [0.45] + [0.47] * len(values), rows, 15, number_columns)


def department_footnote(slide, text, y=6.64):
    text_box(slide, 0.92, y, 11.77, 0.25, text, 11, MUTED)


def percent(numerator, denominator):
    return f"{100 * numerator / denominator:.1f}%" if denominator else "—"


def add_project_analysis(deck, sample, period, projects, cutoff):
    slide = person_slide(deck, sample, "部門研發 KPI 月報", period, "專案分析")
    cross_team = sum(len(entry.people) > 1 for entry in projects)
    metric_strip(slide, (
        ("去重後專案", len(projects)), ("專案完成率", percent(completed(projects), len(projects))),
        ("跨人員專案", cross_team), ("逾期追蹤", overdue(projects)),
    ))
    if not projects:
        text_box(slide, 0.92, 3.14, 11.77, 0.5, "所選期間沒有可分析的專案。", 17, MUTED)
        return
    groups = group_analysis(projects, lambda entry: entry.project.category)
    visible = groups[:5]
    if len(groups) > 5:
        visible.append(("其他類別", [entry for _, group in groups[5:] for entry in group]))
    statuses = Counter(entry.project.status for entry in projects)
    values = [
        (clip(label, 31), len(group), completed(group),
         sum(entry.project.status == "暫停開發" for entry in group), overdue(group))
        for label, group in visible
    ]
    department_table(slide, (4.15, 1.91, 1.90, 1.90, 1.91),
                     ("專案類別", "專案", "已完成", "暫停開發", "逾期追蹤"), values, (1, 2, 3, 4))
    department_footnote(slide, f"全員同客戶同名專案合併，採期內最近紀錄。逾期判定日 {cutoff:%Y/%m/%d}。")
    slide.notes_slide.notes_text_frame.text = "\n".join([
        "專案類別明細", *(f"{label}　{len(group)} 件" for label, group in groups),
        "", "最新執行狀態", *(f"{label}　{value} 件" for label, value in statuses.most_common()),
        "", "未填案名時以專案內容去重，欠缺案名與內容時按報告編號計算。",
    ])


def add_customer_analysis(deck, sample, period, projects, names, types):
    slide = person_slide(deck, sample, "部門研發 KPI 月報", period, "客戶分析")
    named = [entry for entry in projects if entry.project.customer]
    groups = group_analysis(named, lambda entry: customer_key(entry.project.customer))
    top_three = sum(len(group) for _, group in groups[:3])
    metric_strip(slide, (
        ("具名客戶", len(groups)), ("客戶專案", len(named)),
        ("前三大客戶專案占比", percent(top_three, len(named))),
        ("已導入或量產專案", sum(entry.adopted for entry in named)),
    ))
    if not named:
        text_box(slide, 0.92, 3.14, 11.77, 0.5, "所選期間沒有具名客戶的專案。", 17, MUTED)
        return
    shown = groups[:6]
    values = [
        (clip(names[key], 25), clip(types.get(key, "未分類"), 17), len(group),
         sum(entry.adopted for entry in group), overdue(group), len(set().union(*(entry.people for entry in group))))
        for key, group in shown
    ]
    department_table(slide, (3.22, 2.26, 1.20, 1.88, 1.58, 1.63),
                     ("重點客戶", "客戶類型", "專案", "導入／量產", "逾期追蹤", "參與人數"), values, (2, 3, 4, 5))
    omitted = len(projects) - len(named)
    department_footnote(slide, f"以具名客戶的專案計算占比。未填客戶的 {omitted} 個專案計入專案分析。")
    slide.notes_slide.notes_text_frame.text = "\n".join([
        "按專案數排序的全部具名客戶",
        *(f"{names[key]}　{types.get(key, '未分類')}　{len(group)} 件" for key, group in groups),
    ])


def add_trio_analysis(deck, sample, period, projects, people):
    trio = sorted((entry for entry in projects if customer_key(entry.project.customer) == "trio"),
                  key=lambda entry: project_priority(entry.project), reverse=True)
    page_size = 4
    page_count = max(1, (len(trio) + page_size - 1) // page_size)
    for page in range(page_count):
        section = "部門研發 KPI 月報" if page_count == 1 else f"部門研發 KPI 月報　{page + 1}／{page_count}"
        slide = person_slide(deck, sample, section, period, "TRIO 客戶專案")
        if not trio:
            text_box(slide, 0.92, 2.04, 11.77, 0.5, "本期沒有客戶登記為 TRIO 的專案。", 18, MUTED)
            return
        if page == 0:
            metric_strip(slide, (("去重後專案", len(trio)), ("已完成", completed(trio)),
                                 ("已導入或量產", sum(entry.adopted for entry in trio)), ("逾期追蹤", overdue(trio))))
            sampling = sum(entry.project.customer_status == "送樣中" for entry in trio)
            unscheduled = sum(not entry.project.follow_up and entry.project.status != "已完成" for entry in trio)
            staff_count = len(set().union(*(entry.people for entry in trio)))
            text_box(slide, 0.92, 2.90, 11.77, 0.29,
                     f"送樣中 {sampling} 件　未完成且未填追蹤日期 {unscheduled} 件　參與 {staff_count} 人", 14, ACCENT, True)
        rows = [("專案與類別", "負責人員", "最新進度", "狀態與追蹤")]
        notes = []
        for entry in trio[page * page_size : (page + 1) * page_size]:
            project = entry.project
            owners = "、".join(people[index][0] for index in sorted(entry.people))
            stage = project.customer_status or "階段未填"
            follow_up = f"逾期 {follow_up_label(project)}" if project.priority == 6 else follow_up_label(project)
            rows.append((f"{clip(project.title, 44)}\n{clip(project.category, 22)}", clip(owners, 34),
                         clip(project.progress or "尚未填寫進度。", 66),
                         f"{clip(f'{project.status}／{stage}', 26)}\n{follow_up}"))
            notes.append(f"{project_note(project)}\n參與人員 {owners}\n推估應用 {entry.application}")
        data_table(slide, 0.92, 3.32 if page == 0 else 1.76, (3.23, 2.10, 4.04, 2.40),
                   [0.42] + [0.73] * (len(rows) - 1), rows, 12.5)
        department_footnote(slide, "同名專案跨人員去重，依追蹤優先順序列出。完整案名、進度與來源見簡報備註。", y=6.76)
        slide.notes_slide.notes_text_frame.text = "\n\n".join(notes)


def add_equipment_procurement(deck, sample, period, records):
    if not records:
        return
    counts = Counter(record.stage for record in records)
    entries = [(record, chunk) for record in records for chunk in text_chunks(record.evidence, 124)]
    page_size = 4
    pages = (len(entries) + page_size - 1) // page_size
    for page in range(pages):
        section = f"硬體設備｜採購相關專案　{page + 1}／{pages}"
        slide = person_slide(deck, sample, section, period, "研發儀器採購報告")
        text_box(slide, 0.92, 1.65, 11.77, 0.35, f"採購相關專案 {len(records)} 件", 21, INK, True)
        stages = "　".join(f"{stage} {count} 件" for stage, count in counts.most_common())
        text_box(slide, 0.92, 2.12, 11.77, 0.42, clip(stages, 119), 14, ACCENT, True)
        rows = [("儀器／採購專案", "負責人員", "採購進度與需求", "回報日期／階段")]
        notes = []
        seen = set()
        for record, chunk in entries[page * page_size:(page + 1) * page_size]:
            rows.append((clip(record.project.title, 42), clip(record.owners, 26),
                         chunk, f"{record.entry.activity:%Y/%m/%d}\n{record.stage}"))
            if record.entry.id in seen:
                continue
            seen.add(record.entry.id)
            notes.append(f"{record.project.title}　{record.owners}　{record.stage}\n"
                         f"回報日期 {record.entry.activity:%Y/%m/%d}　來源報告 #{record.entry.id}\n"
                         f"採購相關紀錄 {record.evidence}\n"
                         f"專案內容 {record.entry.data.get('專案內容') or '未填寫'}\n"
                         f"進度 {record.entry.data.get('進度說明') or '未填寫'}\n"
                         f"備註 {record.entry.data.get('備註') or '未填寫'}")
        data_table(slide, 0.92, 2.69, (2.65, 1.88, 5.12, 2.12),
                   [0.40] + [0.86] * (len(rows) - 1), rows, 12.5)
        department_footnote(slide, "依報告中的儀器與採購相關文字彙整，件數以專案計。完整原始文字及來源見簡報備註。", y=6.76)
        slide.notes_slide.notes_text_frame.text = "\n\n".join(notes)


def add_application_analysis(deck, sample, period, projects, groups):
    counts = dict(groups)
    unknown = len(counts.get("未分類", []))
    uncertain = len(counts.get("待確認", []))
    order = (*CUSTOMER_TYPE_OPTIONS, "待確認", "未分類")
    ordered = [(label, counts[label]) for label in order if label in counts]
    page_size = 6
    pages = max(1, (len(ordered) + page_size - 1) // page_size)
    for page in range(pages):
        section = f"應用分類總覽　{page + 1}／{pages}" if pages > 1 else "應用分類總覽"
        slide = person_slide(deck, sample, section, period, "客戶應用分類")
        metric_strip(slide, (
            ("全部專案", len(projects)), ("已辨識應用", len(projects) - unknown - uncertain),
            ("待確認", uncertain), ("未分類", unknown),
        ))
        if not projects:
            text_box(slide, 0.92, 3.14, 11.77, 0.50, "所選期間沒有可整理的專案。", 17, MUTED)
            return
        values = [(label, len(group), percent(len(group), len(projects)), completed(group),
                   sum(entry.adopted for entry in group), overdue(group))
                  for label, group in ordered[page * page_size:(page + 1) * page_size]]
        department_table(slide, (3.26, 1.50, 1.70, 1.60, 2.00, 1.71),
                         ("客戶應用", "專案", "占比", "已完成", "導入／量產", "逾期"), values, (1, 2, 3, 4, 5))
        department_footnote(slide, "優先依報告的客戶類型分類，缺少類型時辨識案名與內容。每案僅計一次。", y=6.75)

    for label, group in ordered:
        slide = person_slide(deck, sample, "部門研發 KPI 月報｜客戶應用", period, clip(label, 45))
        customers = group_analysis((entry for entry in group if entry.project.customer),
                                   lambda entry: customer_key(entry.project.customer))
        metric_strip(slide, (("專案件數", len(group)), ("客戶數", len(customers)),
                             ("已完成", completed(group)), ("導入／量產", sum(e.adopted for e in group))))
        names = "　".join(f"{project_customer(entries[0].project)} {len(entries)} 件"
                          for _, entries in customers[:5])
        text_box(slide, 0.92, 2.87, 11.77, 0.32,
                 clip(f"主要客戶　{names or '未填客戶'}　｜　逾期 {overdue(group)} 件", 116), 14, ACCENT, True)
        text_box(slide, 0.92, 3.28, 11.77, 0.29, "重點專案與進展", 15, ACCENT, True)
        rows = [("客戶", "專案", "最新進度", "狀態與追蹤")]
        ranked = sorted(group, key=lambda entry: project_priority(entry.project), reverse=True)
        for entry in ranked[:4]:
            project = entry.project
            rows.append((clip(project_customer(project), 24), clip(project.title, 45),
                         clip(project.progress or "尚未填寫進度。", 97),
                         f"{clip(project.status, 22)}\n{follow_up_label(project)}"))
        data_table(slide, 0.92, 3.64, (2.10, 2.90, 4.57, 2.20),
                   [0.35] + [0.64] * (len(rows) - 1), rows, 12)
        department_footnote(slide, "列出最多四件重點專案。各客戶件數、全部專案內容及來源見簡報備註。", y=6.78)
        notes = ["客戶及專案件數", *(f"{project_customer(entries[0].project)}　{len(entries)} 件"
                                  for _, entries in customers), "", "全部專案明細"]
        notes.extend(project_note(entry.project) for entry in ranked)
        slide.notes_slide.notes_text_frame.text = "\n\n".join(notes)


def market_follow_up(signal, group):
    if signal.declined and group:
        return "核對客戶拉貨、庫存與送樣時程是否有變。"
    return APPLICATION_ACTIONS[signal.application]


def add_market_analysis(deck, sample, period, as_of, market, applications, market_project):
    slide = person_slide(deck, sample, "部門研發 KPI 月報", period, "市場需求對照")
    if not market:
        text_box(slide, 0.92, 2.0, 11.77, 0.56, "目前無可用的公開市場指標。", 18, MUTED)
        return
    by_application = dict(applications)
    rows = [("產業方向", "產業資料與來源", "本期專案", "建議核對事項")]
    notes = []
    for signal in market:
        group = by_application.get(signal.application, [])
        date_label = signal.source_date.strftime("%Y-%m" if signal.publisher == "Ember" else "%Y-%m-%d")
        freshness = "（備用）" if signal.fallback else ""
        citation = f"{signal.publisher}　{date_label}{freshness}"
        rows.append((
            signal.application, f"{signal.evidence}\n{citation}",
            f"{len(group)} 件\n逾期 {overdue(group)} 件", market_follow_up(signal, group),
        ))
        notes.append(
            f"{signal.application}\n{signal.evidence}\n{citation}\n{signal.url}"
        )
    table = data_table(
        slide, 0.92, 1.65, (1.67, 4.90, 1.42, 3.78), [0.40] + [0.73] * len(market), rows, 13.5,
    )
    for index, signal in enumerate(market, 1):
        citation = table.cell(index, 1).text_frame.paragraphs[-1].runs[0]
        citation.hyperlink.address = signal.url
    department_footnote(
        slide, f"產業資料整理日 {as_of:%Y/%m/%d}。各列標示發布日或資料月份，實績、預測與技術動向的口徑各異。", y=6.75,
    )
    slide.notes_slide.notes_text_frame.text = "\n\n".join([
        "內部案件按所選月份及每案主要應用統計。一般伺服器與一般網通按各自應用統計。",
        "匯出時會定期重新讀取 Dell、Ember 與 IDC。其他方向列出已核對的產業報告及日期。備用資料採最近一次可用資料或已核對的公開資料。",
        "Dell 訂單為單一廠商實績。IEA 為再生能源裝置容量預測。光模塊為可插拔產品的營收預測。智慧手機為消費性電子的一個子市場。",
        *notes,
        "AI 伺服器補充展望。TrendForce 於 2026-12-01 下修 2027 年出貨成長展望，並指出供電及管制可能影響後續建置時程。\n"
        "https://www.trendforce.com.tw/research/download/RP261201HE",
        (f"市場分析專案最近查核日 {market_project.checked_on:%Y/%m/%d}。研究摘要與數據見簡報末段。\n"
         f"{market_project.overview_url}" if market_project else "本次未能讀取市場分析專案的同步資料。"),
    ])


def display_value(value):
    return f"{value:,}"


def market_link(slide, x, y, width, label, url):
    link = text_box(slide, x, y, width, 0.25, label, 11, MUTED)
    link.text_frame.paragraphs[0].runs[0].hyperlink.address = url


def add_market_project(deck, sample, period, project, applications, as_of):
    slide = person_slide(deck, sample, "部門研發 KPI 月報", period, "六大市場專案件數")
    classified = dict(applications)
    groups = [(name, classified.get(POWER if name == "電源轉換" else name, [])) for name in SECTORS]
    total = sum(len(group) for _, group in groups)
    rows = [(name, len(group), percent(len(group), total), completed(group),
             sum(entry.adopted for entry in group), overdue(group)) for name, group in groups]
    department_table(slide, (3.26, 1.50, 1.70, 1.60, 2.00, 1.71),
                     ("市場方向", "專案", "六大市場占比", "已完成", "導入／量產", "逾期"),
                     rows, (1, 2, 3, 4, 5), y=2.18)
    text_box(slide, 0.92, 1.66, 11.77, 0.34, f"六大市場合計 {total} 件", 19, INK, True)
    department_footnote(slide, "市場分類依案名、應用及內容辨識。其餘應用專案請見客戶應用分類。", y=6.45)
    if project is None:
        department_footnote(slide, "市場分析專案同步資料暫時無法讀取。市場需求對照仍提供公開產業資料。", y=6.77)
        return
    freshness = "（最近一次同步，已超過兩週）" if (as_of - project.checked_on).days > 14 else ""
    market_link(slide, 0.92, 6.77, 11.77, f"市場分析專案　查核日 {project.checked_on:%Y/%m/%d}{freshness}", project.overview_url)

    for sector in project.sectors:
        for metric in sector.metrics or (None,):
            points = metric.points if metric else ()
            page_size = 8
            for start in range(0, max(1, len(points)), page_size):
                slide = person_slide(deck, sample, "市場分析專案", period, sector.name)
                text_box(slide, 0.92, 1.58, 11.77, 0.34, clip(sector.topic, 95), 18, INK, True)
                text_box(slide, 0.92, 1.97, 11.77, 0.66, sector.summary, 13, TEXT)
                if metric:
                    title = f"{metric.title}（{metric.unit}）"
                    if len(points) > page_size:
                        title += f"　{start // page_size + 1}／{(len(points) + page_size - 1) // page_size}"
                    text_box(slide, 0.92, 2.65, 11.77, 0.29, clip(title, 115), 15, ACCENT, True)
                    values = points[start:start + page_size]
                    total = sum(value for _, value in points)
                    if metric.kind == "composition":
                        rows = [("類別或期間", f"數值（{metric.unit}）", "占比")] + [
                            (label, display_value(value), percent(value, total)) for label, value in values]
                        widths = (6.1, 3.1, 2.57)
                        number_columns = (1, 2)
                    else:
                        rows = [("類別或期間", f"數值（{metric.unit}）")] + [
                            (label, display_value(value)) for label, value in values]
                        widths = (7.4, 4.37)
                        number_columns = (1,)
                    data_table(slide, 0.92, 2.99, widths, [0.36] + [0.32] * len(values),
                               rows, 12.5, number_columns)
                    text_box(slide, 0.92, 6.02, 11.77, 0.40, metric.condition, 11.5, TEXT)
                    market_link(slide, 0.92, 6.49, 11.77, metric_credit(metric), metric.source_url)
                else:
                    text_box(slide, 0.92, 3.10, 11.77, 0.50, "研究頁目前提供技術動向，數值待確認。", 16, MUTED)
                    text_box(slide, 0.92, 4.05, 11.77, 1.0, sector.action, 15, TEXT)
                research_note(slide, sector, (metric,) if metric else (), project.checked_on)


def metric_credit(metric):
    label = f"{metric.evidence}　{metric.publisher}"
    return f"{label}　{metric.source_date:%Y/%m/%d}" if metric.source_date else label


def metric_values(metric):
    return "、".join(f"{label} {display_value(value)} {metric.unit}" for label, value in metric.points)


def research_note(slide, sector, metrics, checked_on):
    market_link(slide, 0.92, 6.83, 11.77, f"{sector.name}研究頁　查核日 {checked_on:%Y/%m/%d}", sector.page_url)
    slide.notes_slide.notes_text_frame.text = "\n\n".join([
        f"{sector.topic}\n{sector.summary}\n{sector.action}", sector.page_url,
        *(f"{metric.title}（{metric.unit}）\n{metric_values(metric)}\n{metric_credit(metric)}\n"
          f"{metric.condition}\n{metric.source_url}" for metric in metrics),
    ])


def write_kpi_presentation(output, people, start, end, cutoff, template, market, as_of, *, market_project=None):
    deck, sample = open_kpi_template(template)
    source_slide_ids = list(deck.slides._sldIdLst)
    deck.core_properties.title = "TDL 研發 KPI 月報"
    deck.core_properties.author = "TDL 研發報告管理系統"
    period = start if start == end else f"{start} 至 {end}"
    projects, names, types = department_projects(people, cutoff)
    applications = group_analysis(projects, lambda entry: entry.application)
    customer_applications = group_analysis(projects, lambda entry: entry.project.customer_application)
    add_project_analysis(deck, sample, period, projects, cutoff)
    add_customer_analysis(deck, sample, period, projects, names, types)
    add_application_analysis(deck, sample, period, projects, customer_applications)
    add_market_analysis(deck, sample, period, as_of, market, applications, market_project)
    add_trio_analysis(deck, sample, period, projects, people)
    for person, entries in people:
        summary = summarize(entries, cutoff)
        add_overview(deck, sample, person, period, summary, cutoff)
        add_important(deck, sample, person, period, summary)
    add_equipment_procurement(deck, sample, period, equipment_procurements(people, cutoff))
    add_market_project(deck, sample, period, market_project, applications, as_of)
    for slide_id in source_slide_ids:
        deck.part.drop_rel(slide_id.rId)
        deck.slides._sldIdLst.remove(slide_id)
    deck.save(output)
