from __future__ import annotations

import argparse
import json
import random
import threading
import time
from collections.abc import Iterable
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.parse import urlencode, urlparse
from xml.etree import ElementTree as ET

import pandas as pd
import requests
from bs4 import BeautifulSoup


BASE_URL = "https://www.datacentermap.com"
SITEMAP_INDEX_URL = f"{BASE_URL}/sitemap.xml"
PROFILE_DATA_PATH = "/datacenters/profile.json"
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/134.0.0.0 Safari/537.36"
)
XML_NS = {"sm": "http://www.sitemaps.org/schemas/sitemap/0.9"}

HTML_HEADERS = {
    "User-Agent": USER_AGENT,
    "Accept": (
        "text/html,application/xhtml+xml,application/xml;q=0.9,"
        "image/avif,image/webp,*/*;q=0.8"
    ),
    "Accept-Language": "en-US,en;q=0.9",
    "Cache-Control": "no-cache",
    "Pragma": "no-cache",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "none",
    "Sec-Fetch-User": "?1",
    "Upgrade-Insecure-Requests": "1",
}
JSON_HEADERS = {
    "User-Agent": USER_AGENT,
    "Accept": "application/json,text/plain,*/*",
    "Accept-Language": "en-US,en;q=0.9",
    "X-Nextjs-Data": "1",
}
XML_HEADERS = {
    "User-Agent": USER_AGENT,
    "Accept": "application/xml,text/xml,*/*;q=0.9",
    "Accept-Language": "en-US,en;q=0.9",
}

# Labels are taken from the site's front-end service metadata.
SERVICE_LABELS: dict[str, dict[str, str]] = {
    "colo": {
        "suites": "Suites",
        "cages": "Cages",
        "cabinets": "Full Cabinets",
        "partialcabinets": "Partial Cabinets",
        "sharedrackspace": "Shared Rackspace",
        "build": "Build-to-Suit",
        "footprints": "Footprints",
        "remotehands": "Remote Hands",
    },
    "cloud": {
        "baremetal": "Bare Metal Servers",
        "publiccloud": "Public Cloud",
        "privatecloud": "Private Cloud",
        "hybridcloud": "Hybrid Cloud",
        "containers": "Containers",
        "managed": "Managed Services",
        "gpu": "GPU",
        "storage": "Object Storage",
        "cdn": "CDN",
        "app": "App Hosting",
    },
    "net": {
        "ownfiber": "Own Fiber",
        "presence": "Network Presence",
        "darkfiber": "Dark Fiber",
        "transport": "Transport",
        "internet": "Internet",
        "iptransit": "IP Transit",
        "privateic": "Private Interconnection",
        "sdn": "SDN Interconnection",
        "ixp": "Internet Exchange",
        "peering": "Peering",
        "cloud": "Cloud Connect",
        "interconnection": "Interconnection",
        "closed": "Closed Networks",
    },
}


@dataclass
class ScrapeResult:
    summary_row: dict[str, Any] | None
    flat_rows: list[dict[str, Any]]
    failure_row: dict[str, Any] | None


_thread_local = threading.local()
_proxy_config: dict[str, str] | None = None


def get_session() -> requests.Session:
    session = getattr(_thread_local, "session", None)
    if session is None:
        session = requests.Session()
        if _proxy_config:
            session.proxies.update(_proxy_config)
        _thread_local.session = session
    return session


class BuildIdManager:
    def __init__(self, timeout: float, retries: int, retry_backoff: float) -> None:
        self.timeout = timeout
        self.retries = retries
        self.retry_backoff = retry_backoff
        self._lock = threading.Lock()
        self._build_id: str | None = None

    def get(self, refresh: bool = False) -> str:
        with self._lock:
            if self._build_id is None or refresh:
                self._build_id = self._fetch_build_id()
            return self._build_id

    def _fetch_build_id(self) -> str:
        response = request_with_retries(
            f"{BASE_URL}/datacenters/",
            headers=HTML_HEADERS,
            timeout=self.timeout,
            retries=self.retries,
            retry_backoff=self.retry_backoff,
        )
        soup = BeautifulSoup(response.text, "html.parser")
        next_data = soup.find("script", id="__NEXT_DATA__")
        if next_data is None or not next_data.string:
            raise RuntimeError("Could not locate __NEXT_DATA__ when resolving buildId.")
        payload = json.loads(next_data.string)
        build_id = payload.get("buildId")
        if not build_id:
            raise RuntimeError("Could not find buildId in __NEXT_DATA__.")
        return build_id


def request_with_retries(
    url: str,
    *,
    headers: dict[str, str],
    timeout: float,
    retries: int,
    retry_backoff: float,
    params: dict[str, Any] | None = None,
    acceptable_statuses: Iterable[int] | None = None,
) -> requests.Response:
    acceptable = set(acceptable_statuses or [])
    last_error: Exception | None = None
    last_response: requests.Response | None = None

    for attempt in range(1, retries + 1):
        try:
            response = get_session().get(
                url,
                headers=headers,
                timeout=timeout,
                params=params,
            )
            last_response = response
            if response.status_code in acceptable:
                return response
            if response.status_code in {429, 500, 502, 503, 504}:
                raise requests.HTTPError(
                    f"retryable status {response.status_code}",
                    response=response,
                )
            response.raise_for_status()
            return response
        except (requests.RequestException, requests.HTTPError) as exc:
            last_error = exc
            if attempt >= retries:
                break
            delay = retry_backoff * (2 ** (attempt - 1)) + random.uniform(0, 0.25)
            time.sleep(delay)

    if last_response is not None:
        last_response.raise_for_status()
    if last_error is not None:
        raise last_error
    raise RuntimeError(f"Request failed without response: {url}")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Scrape all data center records from datacentermap.com and export to Excel."
    )
    parser.add_argument(
        "--output",
        default="datacentermap_datacenters.xlsx",
        help="Output Excel file path.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="Only scrape the first N data centers for verification.",
    )
    parser.add_argument(
        "--offset",
        type=int,
        default=0,
        help="Skip the first N sitemap URLs before scraping.",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=4,
        help="Number of concurrent workers for profile requests.",
    )
    parser.add_argument(
        "--timeout",
        type=float,
        default=20.0,
        help="HTTP timeout in seconds.",
    )
    parser.add_argument(
        "--retries",
        type=int,
        default=5,
        help="Retries per request on transient failures.",
    )
    parser.add_argument(
        "--retry-backoff",
        type=float,
        default=1.5,
        help="Base backoff in seconds for transient failures.",
    )
    parser.add_argument(
        "--between-tabs-delay",
        type=float,
        default=0.1,
        help="Delay in seconds between overview and ecosystem requests.",
    )
    parser.add_argument(
        "--proxy",
        default=None,
        help="Proxy URL, for example http://user:pass@host:port or socks5://host:port.",
    )
    parser.add_argument(
        "--progress-every",
        type=int,
        default=25,
        help="Print a progress line after every N completed data centers.",
    )
    parser.add_argument(
        "--state-dir",
        default=".scrape_state",
        help="Directory used for checkpoint files.",
    )
    parser.add_argument(
        "--resume",
        action="store_true",
        help="Resume from existing checkpoint files in --state-dir.",
    )
    parser.add_argument(
        "--finalize-only",
        action="store_true",
        help="Skip scraping and build the Excel workbook from checkpoint files only.",
    )
    return parser.parse_args()


def fetch_datacenter_urls(timeout: float, retries: int, retry_backoff: float) -> list[str]:
    index_response = request_with_retries(
        SITEMAP_INDEX_URL,
        headers=XML_HEADERS,
        timeout=timeout,
        retries=retries,
        retry_backoff=retry_backoff,
    )
    root = ET.fromstring(index_response.text)
    sitemap_urls = [
        loc.text
        for loc in root.findall("sm:sitemap/sm:loc", XML_NS)
        if loc.text and "/sitemap/dcs_" in loc.text
    ]

    urls: list[str] = []
    for sitemap_url in sitemap_urls:
        response = request_with_retries(
            sitemap_url,
            headers=XML_HEADERS,
            timeout=timeout,
            retries=retries,
            retry_backoff=retry_backoff,
        )
        sitemap_root = ET.fromstring(response.text)
        urls.extend(
            loc.text
            for loc in sitemap_root.findall("sm:url/sm:loc", XML_NS)
            if loc.text
        )
    return urls


def derive_query_from_url(url: str) -> dict[str, str]:
    segments = [normalize_url_segment(segment) for segment in urlparse(url).path.split("/") if segment]
    if len(segments) == 4:
        country, state, market, profile = segments
        return {
            "country": country,
            "state": state,
            "market": market,
            "profile": profile,
            "rw": "true",
        }
    if len(segments) == 3:
        country, market, profile = segments
        return {
            "country": country,
            "market": market,
            "profile": profile,
            "rw": "true",
        }
    raise ValueError(f"Unsupported URL structure: {url}")


def normalize_url_segment(segment: str) -> str:
    # Some sitemap entries arrive as mojibake, e.g. "tÃ¡vora" instead of "távora".
    if "Ã" in segment or "Â" in segment:
        try:
            repaired = segment.encode("latin1").decode("utf-8")
            if repaired:
                return repaired
        except UnicodeError:
            pass
    return segment


def build_profile_json_url(build_id: str, query: dict[str, str], tab: str) -> str:
    params = dict(query)
    params["tab"] = tab
    return f"{BASE_URL}/_next/data/{build_id}{PROFILE_DATA_PATH}?{urlencode(params)}"


def fetch_profile_tab(
    build_id_manager: BuildIdManager,
    query: dict[str, str],
    tab: str,
    *,
    timeout: float,
    retries: int,
    retry_backoff: float,
    referer: str,
) -> dict[str, Any]:
    for allow_refresh in (False, True):
        build_id = build_id_manager.get(refresh=allow_refresh)
        url = build_profile_json_url(build_id, query, tab)
        response = request_with_retries(
            url,
            headers={**JSON_HEADERS, "Referer": referer},
            timeout=timeout,
            retries=retries,
            retry_backoff=retry_backoff,
            acceptable_statuses={404},
        )
        if response.status_code == 404 and not allow_refresh:
            continue
        response.raise_for_status()
        payload = response.json()
        page_props = payload.get("pageProps")
        if not isinstance(page_props, dict):
            raise RuntimeError(f"Missing pageProps for {referer} tab={tab}")
        return page_props
    raise RuntimeError(f"Could not resolve JSON data for {referer} tab={tab}")


def compose_address(dc: dict[str, Any]) -> str | None:
    operator = nested_get(dc, "companies", "name")
    line1 = dc.get("address")
    postal_city = " ".join(part for part in [dc.get("postal"), dc.get("city")] if part)
    trailing = [part for part in [postal_city or None, dc.get("state"), dc.get("country")] if part]
    parts = [part for part in [operator, line1] if part]
    parts.extend(trailing)
    return ", ".join(parts) if parts else None


def nested_get(data: dict[str, Any], *keys: str) -> Any:
    current: Any = data
    for key in keys:
        if not isinstance(current, dict):
            return None
        current = current.get(key)
    return current


def normalize_power(dc: dict[str, Any]) -> str | None:
    raw = (
        nested_get(dc, "meta_power", "totalmw")
        or nested_get(dc, "meta_capacity", "mw_referenced")
        or nested_get(dc, "meta_capacity", "mw_builtout")
    )
    if raw in (None, ""):
        return None
    return f"{raw} MW"


def normalize_year(dc: dict[str, Any]) -> Any:
    year = nested_get(dc, "meta_building", "year_operational")
    if year in (None, ""):
        return None
    try:
        return int(year)
    except (TypeError, ValueError):
        return year


def prettify_service_code(code: str) -> str:
    return " ".join(chunk.capitalize() for chunk in code.replace("_", " ").split())


def active_service_rows(ecosystem_item: dict[str, Any]) -> list[dict[str, str]]:
    rows: list[dict[str, str]] = []
    services = ecosystem_item.get("services") or {}
    for category, values in services.items():
        if not isinstance(values, dict):
            continue
        for code, flag in values.items():
            if flag != 1:
                continue
            label = SERVICE_LABELS.get(category, {}).get(code, prettify_service_code(code))
            rows.append(
                {
                    "provider": ecosystem_item.get("cname")
                    or ecosystem_item.get("headline")
                    or ecosystem_item.get("clink"),
                    "connectivity": label,
                    "connectivity_category": category,
                    "connectivity_code": code,
                }
            )
    return rows


def scrape_profile(
    url: str,
    *,
    build_id_manager: BuildIdManager,
    timeout: float,
    retries: int,
    retry_backoff: float,
    between_tabs_delay: float,
) -> ScrapeResult:
    last_error: Exception | None = None

    for attempt in range(1, 3):
        try:
            query = derive_query_from_url(url)
            overview = fetch_profile_tab(
                build_id_manager,
                query,
                "overview",
                timeout=timeout,
                retries=retries,
                retry_backoff=retry_backoff,
                referer=url,
            )
            if between_tabs_delay > 0:
                time.sleep(between_tabs_delay)
            ecosystem_page = fetch_profile_tab(
                build_id_manager,
                query,
                "ecosystem",
                timeout=timeout,
                retries=retries,
                retry_backoff=retry_backoff,
                referer=url,
            )

            dc = overview.get("dc")
            if not isinstance(dc, dict):
                raise RuntimeError(f"Missing dc payload for {url}")

            ecosystem = ecosystem_page.get("ecosystem") or []
            if not isinstance(ecosystem, list):
                ecosystem = []

            summary_row = {
                "name": dc.get("name"),
                "operator": nested_get(dc, "companies", "name"),
                "address": compose_address(dc),
                "power": normalize_power(dc),
                "build_year": normalize_year(dc),
                "latitude": dc.get("latitude"),
                "longitude": dc.get("longitude"),
                "country": dc.get("country"),
                "state": dc.get("state"),
                "market": dc.get("market"),
                "profile_slug": dc.get("link"),
                "datacenter_id": dc.get("id"),
                "source_url": url,
                "ecosystem_pair_count": 0,
            }

            flat_rows: list[dict[str, Any]] = []
            for item in ecosystem:
                for service_row in active_service_rows(item):
                    flat_rows.append({**summary_row, **service_row})

            if not flat_rows:
                flat_rows.append(
                    {
                        **summary_row,
                        "provider": None,
                        "connectivity": None,
                        "connectivity_category": None,
                        "connectivity_code": None,
                    }
                )

            summary_row["ecosystem_pair_count"] = sum(
                1 for row in flat_rows if row.get("provider") or row.get("connectivity")
            )
            for row in flat_rows:
                row["ecosystem_pair_count"] = summary_row["ecosystem_pair_count"]

            return ScrapeResult(
                summary_row=summary_row,
                flat_rows=flat_rows,
                failure_row=None,
            )
        except Exception as exc:  # noqa: BLE001
            last_error = exc
            if attempt < 2:
                time.sleep(retry_backoff + random.uniform(0, 0.5))

    return ScrapeResult(
        summary_row=None,
        flat_rows=[],
        failure_row={
            "source_url": url,
            "error": str(last_error),
        },
    )


def export_excel(
    output_path: Path,
    flat_rows: list[dict[str, Any]],
    summary_rows: list[dict[str, Any]],
    failures: list[dict[str, Any]],
) -> None:
    flat_df = pd.DataFrame(flat_rows)
    summary_df = pd.DataFrame(summary_rows)
    failure_df = pd.DataFrame(failures)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        flat_df.to_excel(writer, sheet_name="flattened_rows", index=False)
        summary_df.to_excel(writer, sheet_name="datacenter_summary", index=False)
        failure_df.to_excel(writer, sheet_name="failures", index=False)


def append_jsonl(path: Path, row: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("a", encoding="utf-8") as handle:
        handle.write(json.dumps(row, ensure_ascii=False) + "\n")


def load_jsonl(path: Path) -> list[dict[str, Any]]:
    if not path.exists():
        return []
    rows: list[dict[str, Any]] = []
    with path.open("r", encoding="utf-8") as handle:
        for line in handle:
            line = line.strip()
            if not line:
                continue
            rows.append(json.loads(line))
    return rows


def count_jsonl_rows(path: Path) -> int:
    if not path.exists():
        return 0
    with path.open("r", encoding="utf-8") as handle:
        return sum(1 for line in handle if line.strip())


def format_duration(seconds: float | None) -> str:
    if seconds is None:
        return "--"
    total_seconds = max(0, int(seconds))
    hours, remainder = divmod(total_seconds, 3600)
    minutes, secs = divmod(remainder, 60)
    if hours:
        return f"{hours}h{minutes:02d}m{secs:02d}s"
    if minutes:
        return f"{minutes}m{secs:02d}s"
    return f"{secs}s"


def load_completed_urls(state_dir: Path) -> set[str]:
    completed: set[str] = set()
    for filename in ("summary.jsonl", "failures.jsonl"):
        path = state_dir / filename
        if not path.exists():
            continue
        with path.open("r", encoding="utf-8") as handle:
            for line in handle:
                line = line.strip()
                if not line:
                    continue
                row = json.loads(line)
                source_url = row.get("source_url")
                if source_url:
                    completed.add(source_url)
    return completed


def finalize_from_state(state_dir: Path, output_path: Path) -> tuple[int, int, int]:
    flat_rows = load_jsonl(state_dir / "flat_rows.jsonl")
    summary_rows = load_jsonl(state_dir / "summary.jsonl")
    failures = load_jsonl(state_dir / "failures.jsonl")
    export_excel(output_path, flat_rows, summary_rows, failures)
    return len(summary_rows), len(flat_rows), len(failures)


def main() -> None:
    args = parse_args()
    output_path = Path(args.output).resolve()
    state_dir = Path(args.state_dir).resolve()
    summary_path = state_dir / "summary.jsonl"
    flat_path = state_dir / "flat_rows.jsonl"
    failure_path = state_dir / "failures.jsonl"

    start = time.time()
    global _proxy_config
    if args.proxy:
        _proxy_config = {
            "http": args.proxy,
            "https": args.proxy,
        }

    build_id_manager = BuildIdManager(
        timeout=args.timeout,
        retries=args.retries,
        retry_backoff=args.retry_backoff,
    )

    if args.finalize_only:
        summaries, flat, failures = finalize_from_state(state_dir, output_path)
        elapsed = time.time() - start
        print(f"Excel written to: {output_path}")
        print(
            f"Finalized in {elapsed:.1f}s | "
            f"datacenters={summaries} | flat_rows={flat} | failures={failures}"
        )
        return

    urls = fetch_datacenter_urls(
        timeout=args.timeout,
        retries=args.retries,
        retry_backoff=args.retry_backoff,
    )
    if args.offset:
        urls = urls[args.offset :]
    if args.limit is not None:
        urls = urls[: args.limit]

    if args.resume:
        completed_urls = load_completed_urls(state_dir)
        urls = [url for url in urls if url not in completed_urls]
    else:
        state_dir.mkdir(parents=True, exist_ok=True)
        for path in (summary_path, flat_path, failure_path):
            if path.exists():
                path.unlink()

    summary_count = count_jsonl_rows(summary_path)
    flat_count = count_jsonl_rows(flat_path)
    failure_count = count_jsonl_rows(failure_path)
    already_completed = summary_count + failure_count

    queued_total = len(urls)
    full_total = already_completed + queued_total
    print(
        f"Discovered {full_total} datacenter URLs | "
        f"already_completed={already_completed} | queued_now={queued_total}",
        flush=True,
    )

    if queued_total == 0:
        summaries, flat, failures = finalize_from_state(state_dir, output_path)
        elapsed = time.time() - start
        print(f"Excel written to: {output_path}", flush=True)
        print(
            f"Completed in {elapsed:.1f}s | "
            f"datacenters={summaries} | flat_rows={flat} | failures={failures}",
            flush=True,
        )
        return

    progress_start = time.time()
    with ThreadPoolExecutor(max_workers=args.workers) as executor:
        future_map = {
            executor.submit(
                scrape_profile,
                url,
                build_id_manager=build_id_manager,
                timeout=args.timeout,
                retries=args.retries,
                retry_backoff=args.retry_backoff,
                between_tabs_delay=args.between_tabs_delay,
            ): url
            for url in urls
        }

        for index, future in enumerate(as_completed(future_map), start=1):
            result = future.result()
            if result.summary_row is not None:
                summary_count += 1
                append_jsonl(summary_path, result.summary_row)
            if result.flat_rows:
                for row in result.flat_rows:
                    flat_count += 1
                    append_jsonl(flat_path, row)
            if result.failure_row is not None:
                failure_count += 1
                append_jsonl(failure_path, result.failure_row)

            if index % args.progress_every == 0 or index == queued_total:
                done_total = already_completed + index
                pct = (done_total / full_total) * 100 if full_total else 100.0
                elapsed_progress = time.time() - progress_start
                rate = index / elapsed_progress if elapsed_progress > 0 else 0.0
                remaining = queued_total - index
                eta = (remaining / rate) if rate > 0 else None
                print(
                    f"[{done_total}/{full_total}] {pct:5.1f}% | "
                    f"summary_rows={summary_count} | "
                    f"flat_rows={flat_count} | "
                    f"failures={failure_count} | "
                    f"rate={rate:.2f} dc/s | "
                    f"eta={format_duration(eta)}"
                    ,
                    flush=True,
                )

    summaries, flat, failures = finalize_from_state(state_dir, output_path)

    elapsed = time.time() - start
    print(f"Excel written to: {output_path}", flush=True)
    print(
        f"Completed in {elapsed:.1f}s | "
        f"datacenters={summaries} | flat_rows={flat} | failures={failures}"
        ,
        flush=True,
    )


if __name__ == "__main__":
    main()
