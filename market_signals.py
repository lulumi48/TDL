"""Read public demand indicators. No customer or project data is sent to the sources."""

import csv
import io
import logging
import re
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, replace
from datetime import date
from math import isfinite
from threading import Lock
from urllib.parse import unquote, urljoin, urlsplit
from zipfile import BadZipFile, ZipFile

import requests
from lxml import etree, html
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


SERVER = "伺服器／資料中心"
NETWORK = "網通"
POWER = "電源／儲能"
AUTO = "車用電子"
MOF_LIST = "https://www.mof.gov.tw/multiplehtml/384fb3077bb349ea973e7fc6f13b6974?categoryCode=STAT_EXP"
MOF_SEED = "https://service.mof.gov.tw/public/Data/statistic/trade/news/11510/表4.xlsx"
FRED = "https://fred.stlouisfed.org"
ALLOWED_HOSTS = {"www.mof.gov.tw", "service.mof.gov.tw", "fred.stlouisfed.org"}
MAX_RESPONSE = 768 * 1024
RETRYABLE = (
    requests.RequestException, ValueError, KeyError, TypeError, IndexError,
    BadZipFile, InvalidFileException, etree.LxmlError,
)


@dataclass(frozen=True)
class MarketSignal:
    application: str
    period: date
    indicator: str
    change: float
    publisher: str
    url: str
    cached: bool = False


BASELINE = (
    MarketSignal(SERVER, date(2026, 10, 1), "台灣電腦及附屬單元出口額", 67.5, "台灣財政部", MOF_SEED),
    MarketSignal(NETWORK, date(2026, 10, 1), "台灣交換器及路由器出口額", 132.2, "台灣財政部", MOF_SEED),
    MarketSignal(POWER, date(2026, 10, 1), "美國電氣設備、家電及零組件新訂單", 6.1, "美國 Census Bureau／FRED", FRED + "/series/A35SNO"),
    MarketSignal(AUTO, date(2026, 10, 1), "美國汽車及零件新訂單", 10.3, "美國 Census Bureau／FRED", FRED + "/series/AMVPNO"),
)


def download_public(url):
    target = urlsplit(url)
    if target.scheme != "https" or target.netloc not in ALLOWED_HOSTS:
        raise ValueError("Unexpected market data source")
    with requests.get(url, timeout=(3, 4), allow_redirects=False, stream=True) as response:
        if response.status_code != 200:
            raise ValueError(f"Market source HTTP {response.status_code}")
        payload = bytearray()
        for chunk in response.iter_content(32 * 1024):
            payload.extend(chunk)
            if len(payload) > MAX_RESPONSE:
                raise ValueError("Market source response is too large")
    return bytes(payload)


def mof_monthly_table(as_of):
    listing = html.fromstring(download_public(MOF_LIST))
    releases = []
    for link in listing.xpath("//a[@href]"):
        title = "".join(link.text_content().split())
        match = re.fullmatch(r"(\d{2,3})年(\d{1,2})月海關進出口貿易初步統計", title)
        if match:
            year, month = map(int, match.groups())
            period = date(year + 1911, month, 1)
            if period <= as_of:
                releases.append((period, urljoin(MOF_LIST, link.get("href"))))
    if not releases:
        raise ValueError("No monthly customs release found")
    period, release = max(releases)
    document = html.fromstring(download_public(release))
    tables = [
        urljoin(release, link.get("href")) for link in document.xpath("//a[@href]")
        if unquote(urlsplit(link.get("href")).path).endswith("/表4.xlsx")
    ]
    if not tables:
        raise ValueError("Customs indicator workbook not found")
    return period, tables[0], download_public(tables[0])


def parse_mof_rates(payload, period):
    # Bound the uncompressed size before openpyxl reads the public workbook.
    with ZipFile(io.BytesIO(payload)) as archive:
        if sum(part.file_size for part in archive.infolist()) > 4 * 1024 * 1024:
            raise ValueError("Customs workbook is too large")
    book = load_workbook(io.BytesIO(payload), read_only=True, data_only=True, keep_links=False)
    try:
        rows = list(book.worksheets[0].iter_rows(max_row=72, max_col=34, values_only=True))
    finally:
        book.close()
    header, units = rows[3], rows[5]
    columns = [header.index(label) + 1 for label in ("電腦及其附屬單元", "交換器及路由器")]
    if any(units[column] != "年增率" for column in columns):
        raise ValueError("Unexpected customs indicator units")
    roc_year = period.year - 1911
    values = None
    in_year = False
    for row in rows[6:]:
        key = "".join(unicodedata.normalize("NFKC", str(row[0] or "")).split())
        if key == f"{roc_year}年{period.month}月" or (in_year and key == f"{period.month}月"):
            values = row
            break
        if re.match(r"\d+年", key):
            in_year = key.startswith(f"{roc_year}年")
    if values is None:
        raise ValueError("Customs indicator month not found")
    rates = tuple(float(values[column]) for column in columns)
    if not all(isfinite(rate) for rate in rates):
        raise ValueError("Missing customs growth rates")
    return rates


def customs_signals(as_of):
    period, url, payload = mof_monthly_table(as_of)
    rates = parse_mof_rates(payload, period)
    return [replace(seed, period=period, change=rate, url=url) for seed, rate in zip(BASELINE[:2], rates)]


def parse_fred_change(content, series, as_of):
    values = {}
    for row in csv.DictReader(io.StringIO(content.decode("utf-8-sig"))):
        sample = row[series]
        if sample in ("", "."):
            continue
        period = date.fromisoformat(row["observation_date"])
        amount = float(sample)
        if period <= as_of and isfinite(amount) and amount > 0:
            values[period] = amount
    latest = max(values)
    previous = latest.replace(year=latest.year - 1)
    return latest, 100 * (values[latest] / values[previous] - 1)


def fred_signals(as_of, seed, series):
    content = download_public(f"{FRED}/graph/fredgraph.csv?id={series}")
    period, change = parse_fred_change(content, series, as_of)
    return [replace(seed, period=period, change=change)]


def _fetch(task, as_of):
    fetcher, parameters = task
    try:
        return fetcher(as_of, *parameters)
    except RETRYABLE as error:
        logging.getLogger(__name__).info("Market data could not be refreshed: %s", type(error).__name__)
        return []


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
        tasks = [
            (customs_signals, ()), (fred_signals, (BASELINE[2], "A35SNO")), (fred_signals, (BASELINE[3], "AMVPNO")),
        ]
        with ThreadPoolExecutor(max_workers=len(tasks)) as workers:
            sources = list(workers.map(lambda task: _fetch(task, as_of), tasks))
        fresh = {signal.application: signal for source in sources for signal in source}
        selected = []
        for seed in BASELINE:
            signal = fresh.get(seed.application)
            prior = _available.get(seed.application)
            candidates = [record for record in (seed, prior, signal) if record and record.period <= as_of]
            if candidates:
                newest = max(candidates, key=lambda record: (record.period, record is signal))
                _available[seed.application] = newest
                selected.append(replace(newest, cached=newest is not signal))
        _selection = tuple(selected)
        _date = as_of
        _refresh_at = time.monotonic() + (900 if any(not source for source in sources) else 14400)
        return _selection
