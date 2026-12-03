"""Validated handoff from the six market research pages to the KPI exporter."""

import json
import math
import re
from dataclasses import dataclass
from datetime import date
from typing import Optional
from urllib.parse import urlsplit


MAX_SNAPSHOT_BYTES = 256 * 1024
SECTORS = ("AI 伺服器", "車用", "消費性電子", "電源轉換", "新能源", "光模塊")
EVIDENCE_TYPES = ("原廠規格", "市場實績", "市場預測", "工程推估")


@dataclass(frozen=True)
class MarketMetric:
    title: str
    unit: str
    evidence: str
    condition: str
    publisher: str
    source_url: str
    source_date: Optional[date]
    kind: str
    points: tuple


@dataclass(frozen=True)
class MarketSector:
    name: str
    topic: str
    summary: str
    action: str
    page_url: str
    metrics: tuple


@dataclass(frozen=True)
class MarketProject:
    checked_on: date
    overview_url: str
    sectors: tuple


def bounded_text(value, limit):
    if not isinstance(value, str) or not 1 <= len(value.strip()) <= limit:
        raise ValueError(f"Expected text with at most {limit} characters.")
    if any(not character.isprintable() for character in value):
        raise ValueError("Control characters are not allowed in market text.")
    return value.strip()


def source_link(url):
    url = bounded_text(url, 600)
    parsed = urlsplit(url)
    if parsed.scheme != "https" or not parsed.hostname or parsed.username or parsed.password:
        raise ValueError("A market figure requires an HTTPS source URL.")
    if parsed.hostname == "fred.stlouisfed.org" or parsed.hostname == "mof.gov.tw" or parsed.hostname.endswith(".mof.gov.tw"):
        raise ValueError("This source is outside the market research scope.")
    return url


def project_page(url):
    if not re.fullmatch(r"https://chatgpt\.com/space/page_[0-9a-f]{32}", url):
        raise ValueError("Expected a market research page link.")
    return url


def parse_metric(metric, checked_on):
    points = []
    for label, value in metric["points"]:
        if type(value) not in (int, float) or not math.isfinite(value) or abs(value) > 10**15:
            raise ValueError("Market chart values must be finite numbers.")
        points.append((bounded_text(label, 24), value))
    if not 1 <= len(points) <= 16 or len({label for label, _ in points}) != len(points):
        raise ValueError("A metric needs 1–16 distinct chart categories.")
    kind = metric["kind"]
    if kind not in ("comparison", "trend", "composition") or (kind == "trend" and len(points) < 2):
        raise ValueError("Use comparison, trend with ordered periods, or composition of a stated total.")
    if kind == "composition" and (not 2 <= len(points) <= 8 or any(value < 0 for _, value in points)
                                  or not any(value > 0 for _, value in points)):
        raise ValueError("A composition needs 2–8 nonnegative parts with a positive total.")
    evidence = metric["evidence"]
    if evidence not in EVIDENCE_TYPES:
        raise ValueError("Choose a supported market evidence type.")
    source_date = date.fromisoformat(metric["source_date"]) if metric["source_date"] else None
    if source_date is not None and source_date > checked_on:
        raise ValueError("Publication date is after the project's check date.")
    return MarketMetric(
        bounded_text(metric["title"], 38), bounded_text(metric["unit"], 12), evidence,
        bounded_text(metric["condition"], 105), bounded_text(metric["publisher"], 30),
        source_link(metric["source_url"]), source_date, kind, tuple(points),
    )


def parse_market_project(content, today):
    if len(content) > MAX_SNAPSHOT_BYTES:
        raise ValueError("Market snapshot is too large.")
    try:
        data = json.loads(content)
        if data["version"] != 1:
            raise ValueError("Unsupported market snapshot version.")
        checked_on = date.fromisoformat(data["checked_on"])
        if checked_on > today:
            raise ValueError("Project check date is in the future.")
        sectors = {}
        for item in data["sectors"]:
            name = item["name"]
            if name not in SECTORS or name in sectors:
                raise ValueError("Market sectors must be distinct entries from the six research pages.")
            metrics = tuple(parse_metric(metric, checked_on) for metric in item["metrics"])
            if len(metrics) > 12 or len({metric.title for metric in metrics}) != len(metrics):
                raise ValueError("Use at most 12 distinct metrics per sector.")
            sectors[name] = MarketSector(
                name, bounded_text(item["topic"], 50), bounded_text(item["summary"], 180),
                bounded_text(item["action"], 130),
                project_page(item["page_url"]), metrics,
            )
        if set(sectors) != set(SECTORS) or len({sector.page_url for sector in sectors.values()}) != len(SECTORS):
            raise ValueError("The snapshot must include the six market research pages.")
        return MarketProject(checked_on, project_page(data["overview_url"]), tuple(sectors[name] for name in SECTORS))
    except (KeyError, TypeError, OverflowError) as error:
        raise ValueError("Invalid market snapshot format.") from error
