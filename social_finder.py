import argparse
import csv
import html as htmllib
import os
import re
import sys
import time
from collections import Counter
from pathlib import Path
from urllib.parse import urlparse, urljoin, unquote

import pandas as pd
import requests
from bs4 import BeautifulSoup

# ==========================================================
# CONFIGURATION
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent

DEFAULT_INPUT = BASE_DIR / "companies_input.csv"
DEFAULT_OUTPUT = BASE_DIR / "company_socials.csv"
DEFAULT_EVIDENCE = BASE_DIR / "company_socials_evidence.csv"

PLATFORMS = ["Facebook", "Instagram", "X (Twitter)", "YouTube", "TikTok"]

FIELDS = [
    "Company Name", "LinkedIn", "Domain", "Website",
    *PLATFORMS, "Status", "Pages Checked"
]

EVIDENCE_FIELDS = ["Company Name", "Platform", "Profile URL", "Source Page"]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/120.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}

HOSTS = {
    "Facebook": ("facebook.com", "fb.com"),
    "Instagram": ("instagram.com",),
    "X (Twitter)": ("twitter.com", "x.com"),
    "YouTube": ("youtube.com", "youtu.be"),
    "TikTok": ("tiktok.com",),
}

BLOCKED_SEGMENTS = {
    "share", "sharer", "sharing", "intent", "search", "hashtag",
    "hashtags", "posts", "post", "reel", "reels", "watch", "video",
    "videos", "shorts", "stories", "story", "explore", "login",
    "signup", "home", "events", "photo", "photos", "groups",
    "playlist", "results", "embed", "p", "tr", "plugins", "dialog",
    "accounts", "direct", "about", "privacy", "legal", "developer",
    "policies", "help", "i", "settings",
}

# Internal pages worth following (the "2nd page reference")
PAGE_KEYWORDS = (
    "about", "contact", "connect", "follow", "social", "community",
    "team", "press", "media", "company", "who-we-are", "reach",
)

REQUEST_TIMEOUT = 15
REQUEST_DELAY = 0.4
MAX_PAGES_PER_SITE = 8


# ==========================================================
# SAFE URL HELPERS
# ==========================================================

def safe_parse(url):
    try:
        if not isinstance(url, str):
            return None
        url = url.strip()
        if not url:
            return None
        parsed = urlparse(url)
        _ = parsed.hostname  # may raise ValueError
        return parsed
    except (ValueError, TypeError):
        return None


def clean_host(parsed):
    return (
        (parsed.hostname or "").lower()
        .removeprefix("www.")
        .removeprefix("m.")
    )


def approved_host(url):
    parsed = safe_parse(url)
    if parsed is None:
        return ""
    return (parsed.hostname or "").lower().removeprefix("www.")


def on_approved_site(url, approved_hosts):
    host = approved_host(url)
    if not host:
        return False
    return any(
        host == a or host.endswith("." + a) for a in approved_hosts if a
    )


def platform_for(url):
    parsed = safe_parse(url)
    if parsed is None:
        return None
    host = clean_host(parsed)
    for platform, domains in HOSTS.items():
        if any(host == d or host.endswith("." + d) for d in domains):
            return platform
    return None


def normalized(url, platform=None):
    parsed = safe_parse(url)
    if parsed is None:
        return ""
    host = clean_host(parsed)
    path = parsed.path.rstrip("/")
    if platform in ("Instagram", "X (Twitter)", "TikTok", "Facebook"):
        path = path.lower()
    return "https://" + host + path


def valid_profile(url, platform):
    try:
        parsed = safe_parse(url)
        if parsed is None or parsed.scheme not in ("http", "https"):
            return False
        if platform_for(url) != platform:
            return False

        segments = [
            unquote(s).lower() for s in parsed.path.split("/") if s
        ]
        if not segments or segments[0] in BLOCKED_SEGMENTS:
            return False

        if platform == "YouTube":
            return (
                (segments[0].startswith("@") and len(segments) == 1)
                or (segments[0] in ("channel", "user", "c")
                    and len(segments) == 2)
            )
        if platform == "TikTok":
            return segments[0].startswith("@") and len(segments) == 1
        if platform == "Instagram":
            return (
                len(segments) == 1
                and bool(re.fullmatch(r"[a-z0-9._]{1,30}", segments[0]))
            )
        if platform == "Facebook":
            return len(segments) <= 2 and segments[0] != "profile.php"
        if platform == "X (Twitter)":
            return (
                len(segments) == 1
                and bool(re.fullmatch(r"[A-Za-z0-9_]{1,15}", segments[0]))
            )
        return False
    except (ValueError, TypeError):
        return False


# ==========================================================
# DOMAIN CLEANING
# ==========================================================

def clean_domain(value):
    """'https://www.Example.com/about' -> 'example.com'"""
    if not value:
        return ""
    value = str(value).strip().strip("'\"")
    if not value or value.lower() == "nan":
        return ""
    if "://" not in value:
        value = "https://" + value
    parsed = safe_parse(value)
    if parsed is None or not parsed.hostname:
        return ""
    host = (parsed.hostname or "").lower().removeprefix("www.")
    if "." not in host:
        return ""
    return host


# ==========================================================
# WEBSITE CRAWLER
# ==========================================================

def fetch_page(session, url):
    try:
        response = session.get(
            url, timeout=REQUEST_TIMEOUT, allow_redirects=True
        )
        response.raise_for_status()

        content_type = response.headers.get("Content-Type", "").lower()
        if "html" not in content_type:
            return None, None

        return response.url, response.text

    except requests.RequestException as error:
        print(f"  Request failed: {url} | {error}", flush=True)
        return None, None
    except (ValueError, TypeError):
        return None, None


def find_working_root(session, domain):
    """Try https/http with and without www. Returns the final root URL."""
    for candidate in (
        f"https://{domain}",
        f"https://www.{domain}",
        f"http://{domain}",
        f"http://www.{domain}",
    ):
        final_url, html_text = fetch_page(session, candidate)
        if html_text is not None:
            parsed = safe_parse(final_url)
            if parsed is not None and parsed.hostname:
                return f"{parsed.scheme}://{parsed.netloc}", final_url, html_text
    return "", "", None


SOCIAL_REGEX = re.compile(
    r"https?://(?:www\.|m\.)?"
    r"(?:facebook\.com|fb\.com|instagram\.com|twitter\.com|x\.com|"
    r"youtube\.com|youtu\.be|tiktok\.com)/[^\s\"'<>\\)]+",
    re.I,
)


def collect_candidates(html_text, soup, source):
    """Absolute URLs that might be social profiles."""
    urls = []

    for anchor in soup.select("a[href]"):
        href = anchor.get("href", "").strip()
        if not href or href.lower().startswith(
            ("#", "javascript:", "mailto:", "tel:", "data:")
        ):
            continue
        urls.append(urljoin(source, href))

    # Links hidden in scripts / JSON-LD "sameAs" / meta tags
    cleaned = html_text.replace("\\/", "/")
    urls.extend(m.group(0) for m in SOCIAL_REGEX.finditer(cleaned))

    return urls


def internal_followups(soup, source, approved):
    """Internal pages (about/contact/team...) referenced from this page."""
    found = []
    for anchor in soup.select("a[href]"):
        href = anchor.get("href", "").strip()
        if not href or href.lower().startswith(
            ("#", "javascript:", "mailto:", "tel:", "data:")
        ):
            continue

        url = urljoin(source, href).split("#")[0]
        parsed = safe_parse(url)
        if parsed is None or parsed.scheme not in ("http", "https"):
            continue
        if not on_approved_site(url, approved):
            continue

        path = parsed.path.lower()
        if re.search(r"\.(pdf|jpg|jpeg|png|gif|zip|docx?|xlsx?|mp4)$", path):
            continue
        if len([s for s in path.split("/") if s]) > 2:
            continue
        if any(k in path for k in PAGE_KEYWORDS):
            found.append(url)

    return found


def crawl_domain(session, domain):
    """
    Start from the domain, crawl home + about/contact pages, then any
    internal pages those pages reference.
    Returns (website, selected_socials, evidence, pages_checked, notes)
    """
    root, first_url, first_html = find_working_root(session, domain)

    if not root:
        return "", {}, [], 0, "Website unreachable"

    approved = {approved_host(root), domain}

    queue = [
        first_url,
        urljoin(root, "/about"),
        urljoin(root, "/about-us"),
        urljoin(root, "/contact"),
        urljoin(root, "/contact-us"),
    ]

    # Reuse the homepage we already downloaded
    cache = {first_url.rstrip("/").lower(): (first_url, first_html)}

    visited = set()
    pages_checked = 0
    counts = Counter()
    first_source = {}
    evidence = []

    while queue and pages_checked < MAX_PAGES_PER_SITE:
        page = queue.pop(0)
        key = page.rstrip("/").lower()
        if key in visited:
            continue
        visited.add(key)

        if key in cache:
            final_url, html_text = cache[key]
        else:
            final_url, html_text = fetch_page(session, page)
            time.sleep(REQUEST_DELAY)

        if html_text is None:
            continue

        if not on_approved_site(final_url, approved):
            print(f"  External redirect skipped: {final_url}", flush=True)
            continue

        pages_checked += 1
        print(f"  Checking: {final_url}", flush=True)

        soup = BeautifulSoup(html_text, "html.parser")

        for url in collect_candidates(html_text, soup, final_url):
            url = htmllib.unescape(url).rstrip(".,;")
            platform = platform_for(url)
            if not platform or not valid_profile(url, platform):
                continue

            clean_url = normalized(url, platform)
            if not clean_url:
                continue

            item = (platform, clean_url)
            counts[item] += 1

            if item not in first_source:
                first_source[item] = final_url
                evidence.append({
                    "Platform": platform,
                    "Profile URL": clean_url,
                    "Source Page": final_url,
                })

        # 2nd-page references: follow about/contact/team links found here
        for follow in internal_followups(soup, final_url, approved):
            if follow.rstrip("/").lower() not in visited:
                queue.append(follow)

    # Most frequently seen profile per platform
    selected = {}
    notes = []

    for platform in PLATFORMS:
        options = [
            (n, url) for (plat, url), n in counts.items() if plat == platform
        ]
        if not options:
            continue
        options.sort(key=lambda x: -x[0])
        selected[platform] = options[0][1]
        if len(options) > 1:
            notes.append(f"Multiple {platform} links - verify")

    return root, selected, evidence, pages_checked, "; ".join(notes)


# ==========================================================
# CSV HELPERS
# ==========================================================

def save_csv_atomic(path, fieldnames, rows):
    temporary = path.with_name(path.name + ".tmp")
    with temporary.open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(
            file, fieldnames=fieldnames, extrasaction="ignore"
        )
        writer.writeheader()
        writer.writerows(rows)
        file.flush()
        os.fsync(file.fileno())
    os.replace(temporary, path)


def read_existing(path):
    if not path.exists():
        return []
    with path.open(newline="", encoding="utf-8-sig") as file:
        return list(csv.DictReader(file))


# ==========================================================
# MAIN
# ==========================================================

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", default=str(DEFAULT_INPUT))
    parser.add_argument("--output", default=str(DEFAULT_OUTPUT))
    parser.add_argument("--evidence", default=str(DEFAULT_EVIDENCE))
    parser.add_argument(
        "--redo", action="store_true",
        help="Ignore previously completed domains."
    )
    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = Path(args.output)
    evidence_path = Path(args.evidence)

    if not input_path.exists():
        raise SystemExit(f"Missing input file: {input_path}")

    df = pd.read_csv(input_path, dtype=str).fillna("")

    # Domain comes from "Domain" or, if missing, from "Official Website"
    if "Domain" not in df.columns:
        if "Official Website" in df.columns:
            df["Domain"] = df["Official Website"]
        else:
            raise SystemExit("Missing column: Official Website")

    if "Company Name" not in df.columns:
        df["Company Name"] = ""

    if "LinkedIn" not in df.columns:
        df["LinkedIn"] = ""

    # Clean domains, drop blanks and duplicates
    df["Domain"] = df["Domain"].apply(clean_domain)
    df = df[df["Domain"] != ""].drop_duplicates(subset=["Domain"])

    companies = df.to_dict("records")

    completed = {}
    if not args.redo:
        for row in read_existing(output_path):
            if row.get("Domain", "").strip() and row.get("Status", "").startswith(
                ("OK", "No social links found")
            ):
                completed[row["Domain"].strip()] = row

    evidence_rows = read_existing(evidence_path)
    results = dict(completed)

    def checkpoint():
        ordered = [
            results[c["Domain"]] for c in companies if c["Domain"] in results
        ]
        save_csv_atomic(output_path, FIELDS, ordered)
        save_csv_atomic(evidence_path, EVIDENCE_FIELDS, evidence_rows)

    print("=" * 60)
    print("COMPANY WEBSITE -> SOCIAL LINK FINDER")
    print("=" * 60)
    print(f"Total domains: {len(companies)}")
    print(f"Already completed: {len(completed)}")

    session = requests.Session()
    session.headers.update(HEADERS)

    for index, row in enumerate(companies, start=1):
        domain = row["Domain"]
        name = (row.get("Company Name") or "").strip() or domain

        print(f"\n[{index}/{len(companies)}] {name} ({domain})", flush=True)

        if domain in completed:
            print("  Already completed. Skipped.")
            continue

        website, socials, evidence, pages, notes = crawl_domain(
            session, domain
        )

        result = {
            "Company Name": name,
            "LinkedIn": (row.get("LinkedIn") or "").strip(),
            "Domain": domain,
            "Website": website,
            **{pl: socials.get(pl, "Not Found") for pl in PLATFORMS},
            "Pages Checked": pages,
        }

        if pages == 0:
            result["Status"] = "Website unreachable"
        elif socials:
            result["Status"] = "OK" + (f" ({notes})" if notes else "")
        else:
            result["Status"] = "No social links found"

        existing = {
            (e.get("Company Name"), e.get("Platform"),
             e.get("Profile URL"), e.get("Source Page"))
            for e in evidence_rows
        }
        for item in evidence:
            ev = {"Company Name": name, **item}
            key = (ev["Company Name"], ev["Platform"],
                   ev["Profile URL"], ev["Source Page"])
            if key not in existing:
                evidence_rows.append(ev)
                existing.add(key)

        results[domain] = result
        checkpoint()

        print(
            f"  Instagram: {result['Instagram']} | "
            f"{len(socials)} platform(s) found | {result['Status']}",
            flush=True
        )

    session.close()
    checkpoint()

    print("\n" + "=" * 60)
    print("FINISHED")
    print(f"Output: {output_path}")
    print(f"Evidence: {evidence_path}")
    print("=" * 60)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as error:
        print("\nERROR:", error, flush=True)
        sys.exit(1)