"""Source market observations from public industry releases and datasets."""

import csv
import io
import logging
import re
import time
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, replace
from datetime import date, datetime
from math import isfinite
from threading import Lock
from urllib.parse import urljoin, urlsplit

import requests
from lxml import etree, html


AI_SERVER = "AI 伺服器"
POWER = "電源"
RENEWABLE = "新能源"
AUTO = "車用"
OPTICAL = "光模塊"
CONSUMER = "消費性電子"

DELL_PRESS = "https://investors.delltechnologies.com/news-events/press-releases"
EMBER_EV_CSV = "https://files.ember-energy.org/public-downloads/transport/outputs/monthly_ev_sales.csv"
EMBER_PAGE = "https://ember-energy.org/data/monthly-ev-sales-data/"
IDC_TRACKER = "https://www.idc.com/promo/smartphone-market-share/"
ALLOWED_HOSTS = {"investors.delltechnologies.com", "files.ember-energy.org", "www.idc.com"}
QUARTERS = {"First": 1, "Second": 2, "Third": 3, "Fourth": 4}
RETRYABLE = (requests.RequestException, ValueError, KeyError, TypeError, IndexError, etree.LxmlError)


@dataclass(frozen=True)
class MarketSignal:
    application: str
    evidence: str
    publisher: str
    source_date: date
    url: str
    declined: bool = False
    fallback: bool = False


# Dated public releases also serve as evidence when an update source is temporarily unavailable.
BASELINE = (
    MarketSignal(
        AI_SERVER, "Dell FY2027 Q3 AI 訂單 602 億美元（單一廠商）", "Dell", date(2026, 11, 24),
        DELL_PRESS + "/detail/1665/dell-technologies-delivers-third-quarter-fiscal-2027-financial-results",
    ),
    MarketSignal(
        POWER, "高階供電規格升級，HVDC 導入受標準及認證影響", "TrendForce", date(2026, 11, 26),
        "https://www.trendforce.com.tw/research/download/RP261126PF",
    ),
    MarketSignal(
        RENEWABLE, "IEA 預估 2026–2031 年全球新增再生能源約 4,800 GW", "IEA", date(2026, 11, 6),
        "https://www.iea.org/reports/renewables-2026/executive-summary",
    ),
    MarketSignal(
        AUTO, "2026 Q3 全球新能源車銷量 579 萬輛，年增 7.6%", "TrendForce", date(2026, 11, 26),
        "https://www.trendforce.com.tw/presscenter/news/20261126-13322.html",
    ),
    MarketSignal(
        OPTICAL, "2027 年可插拔光模塊營收估年增 76%，1.6T 占 56%", "TrendForce", date(2026, 11, 2),
        "https://www.trendforce.com.tw/presscenter/news/20261102-13289.html",
    ),
    MarketSignal(
        CONSUMER, "2026 Q3 全球智慧手機出貨年減 21.2%", "IDC", date(2026, 11, 27), IDC_TRACKER, True,
    ),
)


def download_public(url, max_bytes=768 * 1024):
    target = urlsplit(url)
    if target.scheme != "https" or target.netloc not in ALLOWED_HOSTS:
        raise ValueError("Unexpected market source")
    with requests.get(url, timeout=(3, 4), allow_redirects=False, stream=True) as response:
        if response.status_code != 200:
            raise ValueError(f"Market source HTTP {response.status_code}")
        payload = bytearray()
        for chunk in response.iter_content(64 * 1024):
            payload.extend(chunk)
            if len(payload) > max_bytes:
                raise ValueError("Market source exceeds size limit")
    return bytes(payload)


def document(url):
    return html.fromstring(download_public(url))


def element_text(element):
    return " ".join(element.text_content().split())


def dell_orders(as_of):
    candidates = []
    for link in document(DELL_PRESS).xpath("//a[contains(@href, '/press-releases/detail/')]"):
        title = element_text(link)
        quarter = re.fullmatch(r"Dell Technologies Delivers (First|Second|Third|Fourth) Quarter(?: and Full Year)? Fiscal (20\d{2}) Financial Results", title)
        if quarter is None:
            continue
        container = next((node for node in link.iterancestors() if "media-body" in node.get("class", "").split()), None)
        observed = re.search(r"\b[A-Z][a-z]{2} \d{1,2}, 20\d{2}\b", element_text(container)) if container is not None else None
        if observed:
            published = datetime.strptime(observed[0], "%b %d, %Y").date()
            if published <= as_of:
                candidates.append((published, urljoin(DELL_PRESS, link.get("href")), quarter[2], QUARTERS[quarter[1]]))
    published, url, fiscal_year, quarter = max(candidates)
    body = element_text(document(url))
    order = re.search(r"AI backlog after booking \$([\d.]+) billion (?:of|in) orders", body, re.I)
    if order is None:
        order = re.search(r"booked \$([\d.]+) billion in AI(?:[- ]server)? orders", body, re.I)
    if order is None:
        raise ValueError("Dell did not publish a comparable AI order figure")
    billions = float(order[1])
    if not isfinite(billions) or billions <= 0:
        raise ValueError("Invalid order figure")
    return MarketSignal(
        AI_SERVER, f"Dell FY{fiscal_year} Q{quarter} AI 訂單 {billions * 10:g} 億美元（單一廠商）", "Dell", published, url,
    )


def parse_ember_ev(content, as_of):
    matches = []
    for row in csv.DictReader(io.StringIO(content.decode("utf-8-sig"))):
        if (row["Area"], row["Data frequency"], row["Drivetrain"]) != ("World", "Monthly", "Electric vehicle (BEV+PHEV)"):
            continue
        period = date.fromisoformat(row["Date"])
        if period > as_of or not row["Registrations YoY change (%)"]:
            continue
        count = int(row["Registrations"])
        annual_change = float(row["Registrations YoY change (%)"])
        if isfinite(annual_change) and count > 0:
            matches.append((period, count, annual_change))
    return max(matches)


def electric_vehicle_demand(as_of):
    period, count, annual_change = parse_ember_ev(download_public(EMBER_EV_CSV, 14 * 1024 * 1024), as_of)
    direction = "增" if annual_change >= 0 else "減"
    return MarketSignal(
        AUTO, f"{period:%Y-%m} 全球純電與插混掛牌 {count / 10000:.0f} 萬輛，年{direction} {abs(annual_change):.1f}%",
        "Ember", period, EMBER_PAGE, annual_change < 0,
    )


def parse_idc_phone_tracker(root, as_of):
    release_tag = root.xpath('//meta[@property="article:modified_time"]/@content')
    published = date.fromisoformat(release_tag[0][:10])
    if published > as_of:
        raise ValueError("IDC publication date is in the future")
    title = next((element_text(element) for element in root.xpath("//h1") if re.search(r"\bQ[1-4]\s+20\d{2}\b", element_text(element))), "")
    quarter = re.search(r"\bQ([1-4])\s+(20\d{2})\b", title)
    if quarter is None or "shipment" not in title.lower():
        raise ValueError("IDC shipment quarter not found")
    for table in root.xpath("//table"):
        if "year-over-year" not in element_text(table).lower():
            continue
        for row in table.xpath(".//tr"):
            cells = [element_text(cell) for cell in row.xpath("./td|./th")]
            if len(cells) >= 6 and cells[0].lower() == "total":
                value = re.fullmatch(r"([+−-]?\d+(?:\.\d+)?)\s*%", cells[-1])
                if value:
                    change = float(value[1].replace("−", "-"))
                    return published, quarter[2], quarter[1], change
    raise ValueError("IDC global shipment change not found")


def consumer_shipments(as_of):
    published, year, quarter, change = parse_idc_phone_tracker(document(IDC_TRACKER), as_of)
    direction = "增" if change >= 0 else "減"
    return MarketSignal(
        CONSUMER, f"{year} Q{quarter} 全球智慧手機出貨年{direction} {abs(change):.1f}%",
        "IDC", published, IDC_TRACKER, change < 0,
    )


def _fetch(fetcher, as_of):
    try:
        return fetcher(as_of)
    except RETRYABLE as error:
        logging.getLogger(__name__).info("Market source %s unavailable: %s", fetcher.__name__, type(error).__name__)
        return None


_cache_lock = Lock()
_date = None
_refresh_at = 0
_available = {}
_selection = ()


def current_market_signals(as_of):
    global _date, _refresh_at, _selection
    with _cache_lock:
        if _date == as_of and time.monotonic() < _refresh_at:
            return _selection
        refreshers = {AI_SERVER: dell_orders, AUTO: electric_vehicle_demand, CONSUMER: consumer_shipments}
        with ThreadPoolExecutor(max_workers=len(refreshers)) as workers:
            results = list(workers.map(lambda fetcher: _fetch(fetcher, as_of), refreshers.values()))
        live = dict(zip(refreshers, results))
        chosen = []
        for seed in BASELINE:
            if seed.application not in refreshers:
                if seed.source_date <= as_of:
                    chosen.append(seed)
                continue
            fresh = live[seed.application]
            prior = _available.get(seed.application)
            # Only compare observations from the same dynamic source.
            if fresh and (prior is None or fresh.source_date >= prior.source_date):
                _available[seed.application] = fresh
                chosen.append(fresh)
            elif prior and prior.source_date <= as_of:
                chosen.append(replace(prior, fallback=True))
            elif seed.source_date <= as_of:
                chosen.append(replace(seed, fallback=True))
        _selection = tuple(chosen)
        _date = as_of
        _refresh_at = time.monotonic() + (900 if any(record is None for record in results) else 14400)
        return _selection
