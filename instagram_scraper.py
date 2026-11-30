import re
import sys
import html
import json
from pathlib import Path
from datetime import datetime
from urllib.parse import urlsplit

import pandas as pd
from playwright.sync_api import sync_playwright
from pymongo import MongoClient, UpdateOne
from pymongo.errors import PyMongoError


# ==================================================
# CONFIGURATION
# ==================================================

MONGO_URI = "mongodb://localhost:27017"
MONGO_DB = "instagram_database"
MONGO_FOLLOWERS = "followers"
MONGO_RUNS = "scrape_runs"

# True = run without displaying the browser.
# If the saved session is not logged in, a visible browser
# is opened automatically so you can log in first.
HEADLESS = True

LOGIN_URL = "https://www.instagram.com/accounts/login/"
LOGIN_TIMEOUT = 600  # seconds to wait for manual login

BASE_DIR = Path(__file__).resolve().parent

BROWSER_DIR = BASE_DIR / "instagram_browser"
DEBUG_SCREENSHOT = BASE_DIR / "instagram_debug.png"
SCRAPE_LOG_FILE = BASE_DIR / "instagram_scrape_log.jsonl"

MASTER_EXCEL_FILE = BASE_DIR / "instagram_followers.xlsx"
MASTER_CSV_FILE = BASE_DIR / "instagram_followers.csv"

MAX_SCROLLS = 100000
SCROLL_WAIT = 1.5
NO_NEW_LIMIT = 5000
RECOVERY_EVERY = 5
COMPLETE_RATIO = 0.98

UNAVAILABLE_MESSAGE = (
    "you'll see all the people who follow you here"
)


# ==================================================
# CUSTOM EXCEPTIONS
# ==================================================

class InstagramAccessIssue(Exception):

    def __init__(self, status, message):
        self.status = status
        super().__init__(message)


class FollowerListUnavailable(Exception):

    def __init__(self, message):
        self.status = "Follower List Unavailable"
        super().__init__(message)


# ==================================================
# INSTAGRAM URL VALIDATION
# ==================================================

def clean_instagram_url(value):

    if not value:
        raise ValueError("Please provide an Instagram URL.")

    url = html.unescape(str(value)).strip()
    url = url.replace("\\", "")
    url = url.strip("'\"")

    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    try:
        parsed = urlsplit(url)

        if parsed.hostname is None:
            raise ValueError("Invalid Instagram hostname.")

        hostname = parsed.hostname.lower()

        if hostname not in ("instagram.com", "www.instagram.com"):
            raise ValueError("Invalid Instagram domain.")

        path_parts = [
            part for part in parsed.path.split("/") if part
        ]

        if len(path_parts) != 1:
            raise ValueError(
                "Please enter an Instagram company profile URL."
            )

        username = path_parts[0]

        if not re.fullmatch(r"[A-Za-z0-9._]{1,30}", username):
            raise ValueError("Invalid Instagram username.")

        return f"https://www.instagram.com/{username}/"

    except ValueError as error:
        raise ValueError(
            f"Invalid Instagram URL: {value}. {error}"
        )


# ==================================================
# DETECT FOLLOWER LIST UNAVAILABLE MESSAGE
# ==================================================

def detect_follower_list_unavailable(page):

    try:
        body_text = page.locator("body").inner_text(
            timeout=5000
        ).lower()

        if UNAVAILABLE_MESSAGE in body_text:
            raise FollowerListUnavailable(
                "Instagram displayed: "
                "You'll see all the people who follow you here. "
                "Follower collection has been stopped."
            )

    except FollowerListUnavailable:
        raise

    except Exception:
        pass


# ==================================================
# DETECT INSTAGRAM ACCOUNT RESTRICTIONS
# ==================================================

def detect_instagram_issue(page):

    current_url = page.url.lower()

    if "/accounts/login" in current_url or "/login/" in current_url:
        return InstagramAccessIssue(
            "Login Required",
            "Instagram redirected to the login page."
        )

    if any(path in current_url for path in (
        "/challenge/",
        "/checkpoint/",
        "/accounts/suspended/"
    )):
        return InstagramAccessIssue(
            "Checkpoint Required",
            "Instagram requires account verification or a security checkpoint."
        )

    try:
        body_text = page.locator("body").inner_text(
            timeout=5000
        ).lower()
    except Exception:
        body_text = ""

    rate_limit_messages = [
        "please wait a few minutes",
        "try again later",
        "we restrict certain activity",
        "your request couldn't be processed",
        "temporarily blocked",
        "you are temporarily blocked",
        "we limit how often you can do certain things"
    ]

    for message in rate_limit_messages:
        if message in body_text:
            return InstagramAccessIssue(
                "Rate Limited",
                f"Instagram restriction message detected: {message}"
            )

    account_messages = [
        "your account has been disabled",
        "your account has been suspended",
        "your account was suspended"
    ]

    for message in account_messages:
        if message in body_text:
            return InstagramAccessIssue(
                "Account Restricted",
                f"Instagram account restriction detected: {message}"
            )

    return None


# ==================================================
# LOGIN-FIRST SESSION HANDLING
# ==================================================


def launch_context(p):
    return p.chromium.launch_persistent_context(
        user_data_dir=str(BROWSER_DIR),
        headless=False,
        viewport={"width": 1280, "height": 900},
        args=["--start-maximized"]
    )


def is_logged_in(page):
    try:
        page.goto(
            "https://www.instagram.com/",
            wait_until="domcontentloaded",
            timeout=60000
        )
        page.wait_for_timeout(5000)

        url = page.url.lower()

        if any(path in url for path in (
            "/accounts/login",
            "/login/",
            "/challenge/",
            "/checkpoint/"
        )):
            return False

        if page.locator('input[name="username"]').count() > 0:
            return False

        return (
            page.locator('a[href="/direct/inbox/"]').count() > 0
            or page.locator('svg[aria-label="Home"]').count() > 0
        )

    except Exception:
        return False


def wait_for_manual_login(page):
    print("\n" + "=" * 60, flush=True)
    print("INSTAGRAM LOGIN REQUIRED", flush=True)
    print("1. Enter your Instagram username and password.", flush=True)
    print("2. Complete CAPTCHA or security verification.", flush=True)
    print("3. Wait until your Instagram home page opens.", flush=True)
    print("Waiting for successful login...", flush=True)
    print("=" * 60, flush=True)

    waited = 0
    consecutive_success = 0

    while waited < LOGIN_TIMEOUT:

        page.wait_for_timeout(2000)
        waited += 2

        try:
            url = page.url.lower()

            auth_paths = (
                "/accounts/login",
                "/login/",
                "/challenge/",
                "/checkpoint/",
                "/accounts/onetap",
                "/accounts/suspended"
            )

            if any(path in url for path in auth_paths):
                consecutive_success = 0
                continue

            if page.locator('input[name="username"]').count() > 0:
                consecutive_success = 0
                continue

            inbox = page.locator(
                'a[href="/direct/inbox/"]'
            ).count() > 0

            home = page.locator(
                'svg[aria-label="Home"]'
            ).count() > 0

            if inbox or home:
                consecutive_success += 1
            else:
                consecutive_success = 0

            if consecutive_success >= 3:
                print("Instagram login successful!", flush=True)
                return True

        except Exception:
            consecutive_success = 0

    raise InstagramAccessIssue(
        "Login Required",
        "Instagram login or CAPTCHA was not verified within 10 minutes."
    )


def open_logged_in_session(p):

    context = launch_context(p)

    page = (
        context.pages[0]
        if context.pages
        else context.new_page()
    )

    try:
        if is_logged_in(page):
            print("Existing Instagram session is valid.", flush=True)
            return context, page

        print("Opening Instagram login page...", flush=True)

        page.goto(
            LOGIN_URL,
            wait_until="domcontentloaded",
            timeout=60000
        )

        wait_for_manual_login(page)

        print("Instagram login verified.", flush=True)

        return context, page

    except Exception:
        # Keep Chrome open so login/CAPTCHA can be inspected.
        raise



# ==================================================
# MONGODB CONNECTION
# ==================================================

def get_mongo_db():

    client = MongoClient(
        MONGO_URI,
        serverSelectionTimeoutMS=5000
    )

    client.admin.command("ping")

    db = client[MONGO_DB]

    db[MONGO_FOLLOWERS].create_index(
        [("company_key", 1), ("username", 1)],
        unique=True
    )

    db[MONGO_RUNS].create_index(
        [("scraped_at", -1)]
    )

    return db


# ==================================================
# SCRAPING RUN LOG
# ==================================================

def log_scrape_run(
    company_name,
    instagram_url,
    status,
    collected_count,
    error_message=""
):

    record = {
        "company_name": company_name,
        "instagram_url": instagram_url,
        "status": status,
        "collected_count": collected_count,
        "scraped_at": datetime.now().astimezone().isoformat(
            timespec="seconds"
        ),
        "error_message": error_message
    }

    with open(
        SCRAPE_LOG_FILE,
        "a",
        encoding="utf-8"
    ) as file:

        file.write(
            json.dumps(record, ensure_ascii=False) + "\n"
        )

    print("\nSCRAPING RUN STATUS:", status, flush=True)
    print("Collected followers:", collected_count, flush=True)

    if error_message:
        print("Details:", error_message, flush=True)


def log_scrape_run_mongo(
    company_name,
    instagram_url,
    status,
    collected_count,
    error_message=""
):

    get_mongo_db()[MONGO_RUNS].insert_one({
        "company_name": company_name,
        "instagram_url": instagram_url,
        "status": status,
        "collected_count": collected_count,
        "scraped_at": datetime.now().astimezone().isoformat(
            timespec="seconds"
        ),
        "error_message": error_message
    })


# ==================================================
# SAVE FOLLOWERS TO MONGODB
# ==================================================

def save_followers_mongo(
    collected,
    company_name,
    instagram_url,
    scrape_status="Completed",
    error_message=""
):

    if not collected:
        return 0

    scraped_at = datetime.now().astimezone().isoformat(
        timespec="seconds"
    )

    company_key = str(company_name).strip().lower()

    operations = []

    for follower in collected.values():

        operations.append(
            UpdateOne(
                {
                    "company_key": company_key,
                    "username": follower["username"]
                },
                {
                    "$set": {
                        "company_name": company_name,
                        "instagram_url": instagram_url,
                        "full_name": follower["full_name"],
                        "instagram_profile_url": follower.get(
                            "instagram_profile_url",
                            f"https://www.instagram.com/{follower['username']}/"
                        ),
                        "scrape_status": scrape_status,
                        "scraped_at": scraped_at,
                        "error_message": error_message
                    },
                    "$setOnInsert": {
                        "first_seen_at": scraped_at
                    }
                },
                upsert=True
            )
        )

    db = get_mongo_db()

    result = db[MONGO_FOLLOWERS].bulk_write(
        operations,
        ordered=False
    )

    total = db[MONGO_FOLLOWERS].count_documents({
        "company_key": company_key
    })

    print("\nMONGODB SAVED", flush=True)
    print(
        f"Database: {MONGO_DB}.{MONGO_FOLLOWERS}",
        flush=True
    )
    print(
        f"New: {result.upserted_count}, "
        f"updated: {result.modified_count}",
        flush=True
    )
    print(
        f"Total followers stored for {company_name}: {total}",
        flush=True
    )

    return total


# ==================================================
# CLEAN USERNAME
# ==================================================

def clean_username(value):

    if not value:
        return ""

    return str(value).strip().strip("/").lower()


# ==================================================
# PARSE FOLLOWER COUNT
# ==================================================

def parse_count(text):

    if not text:
        return None

    match = re.search(
        r"([\d.,]+)\s*([KkMm]|Mio)?",
        text
    )

    if not match:
        return None

    number = match.group(1)
    suffix = (match.group(2) or "").lower()

    try:

        if suffix:
            value = float(number.replace(",", "."))

            return int(
                value * (
                    1000 if suffix == "k" else 1000000
                )
            )

        return int(
            re.sub(r"[.,]", "", number)
        )

    except ValueError:
        return None


# ==================================================
# EXTRACT COMPANY NAME
# ==================================================

def get_company_name(page, instagram_url):

    try:

        meta = page.locator(
            'meta[property="og:title"]'
        ).get_attribute(
            "content",
            timeout=5000
        )

        if meta:

            match = re.match(
                r"^(.*?)\s*\(@",
                meta
            )

            if match and match.group(1).strip():
                return match.group(1).strip()

        heading = page.locator("header h2").first

        if heading.count() > 0:

            name = heading.inner_text(
                timeout=5000
            ).strip()

            if name:
                return name

    except Exception as error:

        print(
            "Company name extraction warning:",
            error,
            flush=True
        )

    return instagram_url.rstrip("/").split("/")[-1]


# ==================================================
# FOLLOWER EXTRACTION JAVASCRIPT
# ==================================================

EXTRACT_JS = r"""
() => {
  const IGNORED = new Set([
    "explore", "accounts", "direct", "reels", "stories",
    "about", "privacy", "terms", "developer", "legal",
    "notifications", "emails", "p"
  ]);

  const userOf = (a) => {
    const m = (a.getAttribute("href") || "")
      .match(/^\/([A-Za-z0-9._]{1,30})\/?$/);

    return m && !IGNORED.has(m[1].toLowerCase())
      ? m[1]
      : null;
  };

  let root = document.body;

  const input = document.querySelector(
    'input[aria-label="Search input"]'
  );

  if (input) {
    let el = input;

    while (el.parentElement) {
      el = el.parentElement;

      if (
        [...el.querySelectorAll("a[href]")]
          .filter(userOf).length >= 2
      ) {
        root = el;
        break;
      }
    }
  }

  const results = [];
  const seen = new Set();

  for (const a of root.querySelectorAll("a[href]")) {

    const username = userOf(a);

    if (!username) continue;

    const key = username.toLowerCase();

    if (seen.has(key)) continue;

    seen.add(key);

    let row = a;

    while (
      row.parentElement &&
      row.parentElement !== root
    ) {

      const users = new Set(
        [...row.parentElement.querySelectorAll("a[href]")]
          .map(userOf)
          .filter(Boolean)
          .map(u => u.toLowerCase())
      );

      if (users.size > 1) break;

      row = row.parentElement;
    }

    let fullName = "";

    for (const span of row.querySelectorAll("span")) {

      if (span.closest("a")) continue;
      if (span.querySelector("span")) continue;

      const value = (span.innerText || "").trim();

      if (!value || value.length > 80) continue;
      if (value.toLowerCase() === key) continue;

      if (
        /^(follow|following|requested|message|remove)$/i
          .test(value)
      ) {
        continue;
      }

      fullName = value;
      break;
    }

    results.push({
      username: username,
      full_name: fullName,
      instagram_profile_url:
        "https://www.instagram.com/" + username + "/"
    });
  }

  return results;
}
"""


# ==================================================
# SCROLL FOLLOWER LIST JAVASCRIPT
# ==================================================

SCROLL_JS = r"""
(mode) => {

  const IGNORED = new Set([
    "explore", "accounts", "direct", "reels", "stories",
    "about", "privacy", "terms", "developer", "legal",
    "notifications", "emails", "p"
  ]);

  const userOf = (a) => {
    const m = (a.getAttribute("href") || "")
      .match(/^\/([A-Za-z0-9._]{1,30})\/?$/);

    return m && !IGNORED.has(m[1].toLowerCase())
      ? m[1]
      : null;
  };

  let root = document.body;

  const input = document.querySelector(
    'input[aria-label="Search input"]'
  );

  if (input) {
    let el = input;

    while (el.parentElement) {
      el = el.parentElement;

      if (
        [...el.querySelectorAll("a[href]")]
          .filter(userOf).length >= 2
      ) {
        root = el;
        break;
      }
    }
  }

  const anchors = [
    ...root.querySelectorAll("a[href]")
  ].filter(userOf);

  if (!anchors.length) {
    return {
      found: false,
      reason: "no profile links found"
    };
  }

  let el = anchors[anchors.length - 1];
  let scroller = null;

  while (
    el &&
    el !== document.documentElement
  ) {

    const overflowY = getComputedStyle(el).overflowY;

    if (
      (overflowY === "auto" || overflowY === "scroll") &&
      el.scrollHeight > el.clientHeight + 5
    ) {
      scroller = el;
      break;
    }

    el = el.parentElement;
  }

  if (!scroller) {
    return {
      found: false,
      reason: "no scrollable ancestor",
      links: anchors.length
    };
  }

  const before = scroller.scrollTop;

  if (mode === "up") {

    scroller.scrollTop = Math.max(
      0,
      scroller.scrollTop - scroller.clientHeight * 2
    );

  } else if (mode === "bottom") {

    scroller.scrollTop = scroller.scrollHeight;

  } else {

    scroller.scrollTop += scroller.clientHeight * 0.9;
  }

  scroller.dispatchEvent(
    new Event("scroll", { bubbles: true })
  );

  const rect = scroller.getBoundingClientRect();

  return {
    found: true,
    moved: scroller.scrollTop !== before,
    scrollTop: scroller.scrollTop,
    scrollHeight: scroller.scrollHeight,
    clientHeight: scroller.clientHeight,
    links: anchors.length,
    centerX: rect.left + rect.width / 2,
    centerY: rect.top + rect.height / 2
  };
}
"""


def extract_followers(page):
    detect_follower_list_unavailable(page)
    return page.evaluate(EXTRACT_JS)


def scroll_follower_list(page, mode="down"):
    detect_follower_list_unavailable(page)
    return page.evaluate(SCROLL_JS, mode)


# ==================================================
# OPEN FOLLOWERS LIST
# ==================================================

def open_followers_modal(page):

    page.wait_for_timeout(5000)

    detect_follower_list_unavailable(page)

    print(
        "Searching for Followers button...",
        flush=True
    )

    candidates = [
        page.locator('a[href*="/followers/"]'),
        page.get_by_role(
            "link",
            name=re.compile(r"followers", re.I)
        ),
        page.get_by_role(
            "button",
            name=re.compile(r"followers", re.I)
        ),
        page.get_by_text(
            re.compile(r"followers", re.I)
        )
    ]

    clicked = False
    expected = None

    for locator in candidates:

        try:

            count = locator.count()

            for index in range(count):

                item = locator.nth(index)

                if not item.is_visible():
                    continue

                text = item.inner_text().strip()

                print(
                    "Found Followers control:",
                    text,
                    flush=True
                )

                expected = parse_count(text)

                item.click(timeout=5000)

                clicked = True
                break

            if clicked:
                break

        except FollowerListUnavailable:
            raise

        except Exception as error:

            print(
                "Follower locator attempt:",
                str(error),
                flush=True
            )

            detect_follower_list_unavailable(page)

    if not clicked:

        detect_follower_list_unavailable(page)

        page.screenshot(
            path=str(DEBUG_SCREENSHOT),
            full_page=True
        )

        raise RuntimeError(
            "Could not locate Followers control. "
            "Check instagram_debug.png."
        )

    # Check for the unavailable message before waiting
    # for the follower modal.
    page.wait_for_timeout(1500)

    detect_follower_list_unavailable(page)

    try:

        page.wait_for_selector(
            'input[aria-label="Search input"]',
            timeout=15000
        )

        detect_follower_list_unavailable(page)

        page.wait_for_function(
            r"""() => [...document.querySelectorAll('a[href]')]
                .filter(a => /^\/[A-Za-z0-9._]{1,30}\/$/
                    .test(a.getAttribute('href') || ''))
                .length > 3""",
            timeout=15000
        )

        detect_follower_list_unavailable(page)

    except FollowerListUnavailable:
        raise

    except Exception as error:

        # Check the special message before reporting a timeout.
        detect_follower_list_unavailable(page)

        page.screenshot(
            path=str(DEBUG_SCREENSHOT),
            full_page=True
        )

        raise RuntimeError(
            "Followers button clicked but the follower list "
            f"did not load: {error}"
        )

    print(
        "Follower list detected successfully!",
        flush=True
    )

    return expected


# ==================================================
# LOAD EXISTING FOLLOWER FILE
# ==================================================

def load_existing_followers():

    if MASTER_EXCEL_FILE.exists():

        try:

            return pd.read_excel(
                MASTER_EXCEL_FILE,
                sheet_name="All Followers"
            )

        except Exception as error:

            raise RuntimeError(
                "Could not read existing Excel file. "
                f"Close it if it is open. Details: {error}"
            )

    if MASTER_CSV_FILE.exists():

        try:
            return pd.read_csv(MASTER_CSV_FILE)

        except Exception as error:

            print(
                "Existing CSV could not be loaded:",
                error,
                flush=True
            )

    return pd.DataFrame(
        columns=[
            "company_name",
            "instagram_url",
            "username",
            "full_name"
        ]
    )


# ==================================================
# CREATE EXCEL SHEET NAME
# ==================================================

def create_sheet_name(company_name, used_names):

    name = re.sub(
        r'[\\/*?:\[\]]',
        "_",
        str(company_name)
    ).strip()

    name = name[:31] or "Company"

    original = name
    counter = 1

    while name.lower() in used_names:

        suffix = f"_{counter}"

        name = (
            original[:31 - len(suffix)] +
            suffix
        )

        counter += 1

    used_names.add(name.lower())

    return name


# ==================================================
# SAVE FOLLOWERS TO EXCEL AND CSV
# ==================================================

def save_followers_csv(
    collected,
    company_name,
    instagram_url,
    scrape_status="Completed",
    error_message=""
):

    if not collected:

        print(
            "No follower records available to save.",
            flush=True
        )

        return None

    print(
        "\nLoading existing company follower records...",
        flush=True
    )

    existing = load_existing_followers()

    new_rows = []

    scraped_at = datetime.now().astimezone().isoformat(
        timespec="seconds"
    )

    for follower in collected.values():

        new_rows.append({
            "company_name": company_name,
            "instagram_url": instagram_url,
            "username": follower["username"],
            "full_name": follower["full_name"],
            "instagram_profile_url": follower.get(
                "instagram_profile_url",
                f"https://www.instagram.com/{follower['username']}/"
            ),
            "scrape_status": scrape_status,
            "scraped_at": scraped_at,
            "error_message": error_message
        })

    new_data = pd.DataFrame(new_rows)

    required_columns = [
        "company_name",
        "instagram_url",
        "username",
        "full_name",
        "instagram_profile_url",
        "scrape_status",
        "scraped_at",
        "error_message"
    ]

    for column in required_columns:

        if column not in existing.columns:
            existing[column] = ""

        if column not in new_data.columns:
            new_data[column] = ""

    existing = existing[required_columns]
    new_data = new_data[required_columns]

    combined = pd.concat(
        [existing, new_data],
        ignore_index=True
    )

    combined["_company_key"] = (
        combined["company_name"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
    )

    combined["_username_key"] = (
        combined["username"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
    )

    combined = combined[
        (combined["_company_key"] != "") &
        (combined["_username_key"] != "")
    ]

    combined = combined.drop_duplicates(
        subset=[
            "_company_key",
            "_username_key"
        ],
        keep="last"
    )

    combined = combined.drop(
        columns=[
            "_company_key",
            "_username_key"
        ]
    )

    try:

        used_names = {"all followers"}

        with pd.ExcelWriter(
            MASTER_EXCEL_FILE,
            engine="openpyxl"
        ) as writer:

            combined.to_excel(
                writer,
                sheet_name="All Followers",
                index=False
            )

            for company in combined[
                "company_name"
            ].dropna().unique():

                company_data = combined[
                    combined["company_name"] == company
                ].copy()

                sheet_name = create_sheet_name(
                    company,
                    used_names
                )

                company_data.to_excel(
                    writer,
                    sheet_name=sheet_name,
                    index=False
                )

                print(
                    f"Company sheet updated: {sheet_name}",
                    flush=True
                )

    except PermissionError:

        raise RuntimeError(
            "Cannot update instagram_followers.xlsx. "
            "Please close the Excel workbook and try again."
        )

    combined.to_csv(
        MASTER_CSV_FILE,
        index=False,
        encoding="utf-8-sig"
    )

    company_total = len(
        combined[
            combined["company_name"]
            .astype(str)
            .str.lower() == str(company_name).lower()
        ]
    )

    print(
        "\nFOLLOWER DATA SAVED SUCCESSFULLY",
        flush=True
    )

    print("Current company:", company_name, flush=True)
    print(
        "Current company followers:",
        company_total,
        flush=True
    )
    print(
        "Total followers across all companies:",
        len(combined),
        flush=True
    )
    print("Excel file:", MASTER_EXCEL_FILE, flush=True)
    print("CSV file:", MASTER_CSV_FILE, flush=True)

    return MASTER_EXCEL_FILE


# ==================================================
# MAIN FOLLOWER COLLECTION
# ==================================================

def collect_followers(instagram_url):

    stop_execution = False

    instagram_url = clean_instagram_url(
        instagram_url
    )

    print(
        "\nInstagram URL:",
        instagram_url,
        flush=True
    )

    collected = {}

    company_name = instagram_url.rstrip("/").split("/")[-1]

    scrape_status = "Completed"
    error_message = ""
    expected = None

    try:

        with sync_playwright() as p:

            # STEP 1: Login first.
            # Opens a visible browser if the session is not logged in.
            context, page = open_logged_in_session(p)

            try:

                print(
                    "Browser opened successfully.",
                    flush=True
                )

                # STEP 2: Logged in -> redirect to the company page.
                page.goto(
                    instagram_url,
                    wait_until="domcontentloaded",
                    timeout=60000
                )

                page.wait_for_timeout(5000)

                detect_follower_list_unavailable(page)

                issue = detect_instagram_issue(page)

                if issue:
                    raise issue

                company_name = get_company_name(
                    page,
                    instagram_url
                )

                print(
                    "Company profile:",
                    page.url,
                    flush=True
                )

                print(
                    "Company name:",
                    company_name,
                    flush=True
                )

                # Open followers list.
                expected = open_followers_modal(page)

                print(
                    "Expected followers:",
                    expected,
                    flush=True
                )

                detect_follower_list_unavailable(page)

                issue = detect_instagram_issue(page)

                if issue:
                    raise issue

                print(
                    "\nStarting follower collection...",
                    flush=True
                )

                no_new_count = 0

                # IMPORTANT: There is only ONE scrolling loop.
                for scroll_number in range(MAX_SCROLLS):

                    # Stop immediately if Instagram displays
                    # the unavailable follower-list message.
                    detect_follower_list_unavailable(page)

                    issue = detect_instagram_issue(page)

                    if issue:
                        raise issue

                    # Extract currently visible followers.
                    records = extract_followers(page)

                    previous_count = len(collected)

                    for record in records:

                        username = clean_username(
                            record.get("username", "")
                        )

                        full_name = (
                            record.get("full_name") or ""
                        ).strip()

                        if not username:
                            continue

                        if username not in collected:

                            collected[username] = {
                                "username": username,
                                "full_name": full_name,
                                "instagram_profile_url": record.get(
                                    "instagram_profile_url",
                                    f"https://www.instagram.com/{username}/"
                                )
                            }

                        elif (
                            not collected[username]["full_name"]
                            and full_name
                        ):

                            collected[username]["full_name"] = full_name

                    current_count = len(collected)

                    print(
                        f"Scroll {scroll_number + 1}: "
                        f"{current_count}/{expected or '?'} "
                        "unique followers",
                        flush=True
                    )

                    # Stop if nearly all expected followers
                    # have been collected.
                    if (
                        expected and
                        current_count >= expected * COMPLETE_RATIO
                    ):

                        print(
                            "All followers collected.",
                            flush=True
                        )

                        break

                    # Detect whether new records were collected.
                    if current_count == previous_count:

                        no_new_count += 1

                        if no_new_count >= NO_NEW_LIMIT:

                            print(
                                "List stopped loading. Giving up.",
                                flush=True
                            )

                            break

                    else:

                        no_new_count = 0

                    # Recovery scrolling.
                    if (
                        no_new_count and
                        no_new_count % RECOVERY_EVERY == 0
                    ):

                        scroll_follower_list(page, "up")

                        page.wait_for_timeout(1500)

                        info = scroll_follower_list(
                            page,
                            "bottom"
                        )

                    else:

                        info = scroll_follower_list(
                            page,
                            "down"
                        )

                    if not info.get("found"):

                        print(
                            "Scroll container not found:",
                            info,
                            flush=True
                        )

                        if scroll_number == 0:

                            page.screenshot(
                                path=str(DEBUG_SCREENSHOT),
                                full_page=True
                            )

                        no_new_count += 1

                    else:

                        # Native wheel movement can trigger
                        # Instagram lazy loading.
                        try:

                            page.mouse.move(
                                info["centerX"],
                                info["centerY"]
                            )

                            page.mouse.wheel(0, 600)

                        except Exception:
                            pass

                    page.wait_for_timeout(
                        int(SCROLL_WAIT * 1000)
                    )

                    # Check again after loading.
                    detect_follower_list_unavailable(page)

                    issue = detect_instagram_issue(page)

                    if issue:
                        raise issue

                print(
                    "\nFollower collection finished.",
                    flush=True
                )

            finally:

                try:

                    context.close()

                    print(
                        "Browser closed successfully.",
                        flush=True
                    )

                except Exception as close_error:

                    print(
                        "Browser close warning:",
                        close_error,
                        flush=True
                    )

        # Mark incomplete collection as Partial.
        if (
            expected and
            len(collected) < expected * 0.95
        ):

            scrape_status = "Partial"

            error_message = (
                f"Collected {len(collected)} "
                f"of {expected} followers."
            )

    # This exception handler MUST align with the outer try.
    except FollowerListUnavailable as error:

        stop_execution = True

        scrape_status = error.status
        error_message = str(error)

        print("\n" + "=" * 60, flush=True)
        print(
            "FOLLOWER SCRAPING STOPPED",
            flush=True
        )
        print(
            "Reason:",
            error_message,
            flush=True
        )
        print(
            "No further scraping will be performed.",
            flush=True
        )
        print("=" * 60, flush=True)

    except InstagramAccessIssue as error:

        scrape_status = error.status
        error_message = str(error)

        print(
            "\nINSTAGRAM ACCESS RESTRICTION DETECTED",
            flush=True
        )

        print(
            "Status:",
            scrape_status,
            flush=True
        )

        print(
            "Reason:",
            error_message,
            flush=True
        )

    except Exception as error:

        scrape_status = (
            "Partial" if collected else "Failed"
        )

        error_message = str(error)

        print(
            "\nSCRAPING ERROR:",
            error_message,
            flush=True
        )

    # ==================================================
    # SAVE COLLECTED DATA
    # ==================================================

    if collected:

        try:

            save_followers_mongo(
                collected,
                company_name,
                instagram_url,
                scrape_status,
                error_message
            )

        except PyMongoError as mongo_error:

            print(
                "\nMONGODB SAVE ERROR:",
                str(mongo_error),
                flush=True
            )

        try:

            saved_file = save_followers_csv(
                collected,
                company_name,
                instagram_url,
                scrape_status,
                error_message
            )

            print(
                "\nCollected follower data saved:",
                saved_file,
                flush=True
            )

        except Exception as save_error:

            print(
                "\nDATA SAVE ERROR:",
                str(save_error),
                flush=True
            )

            if not error_message:
                error_message = str(save_error)

            scrape_status = "Save Failed"

    else:

        print(
            "\nNo follower records were collected.",
            flush=True
        )

    # ==================================================
    # SAVE SCRAPING RUN LOG
    # ==================================================

    try:

        log_scrape_run(
            company_name,
            instagram_url,
            scrape_status,
            len(collected),
            error_message
        )

        log_scrape_run_mongo(
            company_name,
            instagram_url,
            scrape_status,
            len(collected),
            error_message
        )

    except Exception as log_error:

        print(
            "Could not write scraping log:",
            str(log_error),
            flush=True
        )

    # Exit with code 2 so the parent Streamlit app
    # can detect this special stop condition.
    if stop_execution:

        print(
            "\nSTOPPING ENTIRE SCRAPING PROCESS.",
            flush=True
        )

        sys.exit(2)

    return collected


# ==================================================
# RUN SCRIPT
# ==================================================

if __name__ == "__main__":

    if len(sys.argv) < 2:

        print(
            "Usage: python instagram_scraper.py INSTAGRAM_URL"
        )

        sys.exit(1)

    try:

        collect_followers(sys.argv[1])

    except Exception as error:

        print(
            "\nERROR:",
            str(error),
            flush=True
        )

        sys.exit(1)