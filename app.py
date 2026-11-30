import io
import re
import subprocess
import sys
from pathlib import Path

import pandas as pd
import streamlit as st
from rapidfuzz import fuzz

# ==========================================================
# CONFIGURATION
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent

FOLLOWER_FILE = BASE_DIR / "instagram_followers.csv"
MASTER_EXCEL_FILE = BASE_DIR / "instagram_followers.xlsx"
SCRAPER_FILE = BASE_DIR / "instagram_scraper.py"
FINDER_FILE = BASE_DIR / "social_finder.py"

COMPANY_INPUT = BASE_DIR / "companies_input.csv"
SOCIALS_FILE = BASE_DIR / "company_socials.csv"

st.set_page_config(
    page_title="Instagram Prospect Intelligence",
    page_icon="📸",
    layout="wide"
)

st.title("Instagram Prospect Intelligence")
st.caption(
    "Upload companies → find social links from the website → "
    "scrape Instagram followers → match LinkedIn prospects."
)


# ==========================================================
# HELPERS
# ==========================================================

def normalize(value):
    if value is None or pd.isna(value):
        return ""
    value = str(value).lower().strip()
    value = re.sub(r"[^a-z0-9 ]", " ", value)
    return " ".join(value.split())


def is_valid_instagram_url(url):
    pattern = r"^https?://(www\.)?instagram\.com/[A-Za-z0-9._]+/?$"
    return bool(re.fullmatch(pattern, str(url).strip(), re.IGNORECASE))


def normalize_instagram_url(url):
    return url.strip().rstrip("/") + "/"


def read_table(upload):
    if upload.name.lower().endswith(".csv"):
        return pd.read_csv(upload)
    return pd.read_excel(upload)


def find_column(columns, keywords):
    for col in columns:
        if str(col).strip().lower() in keywords:
            return col
    return columns[0]


def get_follower_name_column(followers):
    if "full_name" in followers.columns:
        return "full_name"
    if "display_name" in followers.columns:
        return "display_name"
    return None

LINK_COLUMNS = {
    "Website", "LinkedIn", "Facebook", "Instagram", "X (Twitter)",
    "YouTube", "TikTok",
    "instagram_url", "instagram_profile_url",
    "LinkedIn Profile URL", "Instagram Company URL",
    "Instagram Profile URL",
}


def link_config(df):
    """Make every URL column in this table a clickable link."""
    return {
        col: st.column_config.LinkColumn(col)
        for col in df.columns
        if col in LINK_COLUMNS
    }

def already_scraped_urls():
    """Instagram URLs that already have a Completed scrape."""
    if not FOLLOWER_FILE.exists():
        return set()
    try:
        data = pd.read_csv(FOLLOWER_FILE, dtype=str).fillna("")
        if "scrape_status" in data.columns:
            data = data[data["scrape_status"] == "Completed"]
        return {
            u.strip().rstrip("/").lower()
            for u in data["instagram_url"].unique()
        }
    except Exception:
        return set()


# ==========================================================
# MATCHING
# ==========================================================

def match_prospects(
    prospects, followers, first_col, last_col,
    company_col, linkedin_col, threshold, instagram_url
):
    results = []

    name_column = get_follower_name_column(followers)
    if name_column is None:
        raise ValueError(
            "Follower CSV must contain 'full_name' or 'display_name'."
        )
    if "username" not in followers.columns:
        raise ValueError("Follower CSV must contain a 'username' column.")

    follower_records = []
    for _, follower in followers.iterrows():
        display_name = normalize(follower[name_column])
        username = str(follower["username"]).strip()
        if display_name and username:
            follower_records.append({
                "full_name": display_name,
                "original_name": str(follower[name_column]).strip(),
                "username": username,
                "instagram_url": str(follower.get("instagram_url", "")),
            })

    for _, prospect in prospects.iterrows():
        first_name = "" if pd.isna(prospect[first_col]) else str(prospect[first_col]).strip()
        last_name = "" if pd.isna(prospect[last_col]) else str(prospect[last_col]).strip()
        full_name = normalize(first_name + " " + last_name)

        best_match, best_score = None, 0

        if full_name:
            for follower in follower_records:
                score = fuzz.token_set_ratio(full_name, follower["full_name"])
                if score > best_score:
                    best_score, best_match = score, follower

        is_match = best_match is not None and best_score >= threshold

        company_name = ""
        if company_col != "(Not available)":
            company_name = prospect[company_col]
            if pd.isna(company_name):
                company_name = ""

        linkedin_url = prospect[linkedin_col]
        if pd.isna(linkedin_url):
            linkedin_url = ""

        results.append({
            "First Name": first_name,
            "Last Name": last_name,
            "Full Name": (first_name + " " + last_name).strip(),
            "Company Name": company_name,
            "LinkedIn Profile URL": linkedin_url,
            "Instagram Company URL": instagram_url,
            "Instagram Username": best_match["username"] if is_match else "",
            "Instagram Profile URL": (
                f"https://www.instagram.com/{best_match['username']}/"
                if is_match else ""
            ),
            "Instagram Display Name": best_match["original_name"] if is_match else "",
            "Match Score": round(best_score, 2),
            "Match Status": "Possible Match" if is_match else "Not Matched",
        })

    return pd.DataFrame(results)


# ==========================================================
# STEP 1: UPLOAD COMPANIES -> FIND SOCIAL LINKS FROM WEBSITE
# ==========================================================

st.header("Step 1 — Upload Companies & Find Social Links")

st.caption("Excel columns: Company Name | LinkedIn | Official Website")

company_file = st.file_uploader(
    "Upload Company Excel or CSV",
    type=["xlsx", "xls", "csv"],
    key="company_upload"
)

if company_file:

    try:
        companies_df = read_table(company_file)
    except Exception as error:
        st.error(f"Could not read file: {error}")
        companies_df = None

    if companies_df is not None and not companies_df.empty:

        cols = list(companies_df.columns)

        c1, c2, c3 = st.columns(3)

        name_col = c1.selectbox(
            "Company Name column", cols,
            index=cols.index(find_column(cols, ["company name", "company", "name"]))
        )

        li_options = ["(None)"] + cols
        li_default = find_column(
            cols, ["linkedin", "linkedin url", "company linkedin"]
        )
        li_col = c2.selectbox(
            "LinkedIn column (reference only)", li_options,
            index=li_options.index(li_default) if li_default in li_options else 0
        )

        web_col = c3.selectbox(
            "Official Website column", cols,
            index=cols.index(find_column(
                cols,
                ["official website", "website", "domain", "company website", "url"]
            ))
        )

        redo = st.checkbox("Re-process domains already completed")

        st.dataframe(companies_df.head(10), width="stretch")

        if st.button(
            "Find Social Links",
            type="primary",
            width="stretch"
        ):
            prepared = pd.DataFrame({
                "Company Name": companies_df[name_col].astype(str).str.strip(),
                "LinkedIn": (
                    companies_df[li_col].astype(str).str.strip()
                    if li_col != "(None)" else ""
                ),
                "Official Website": companies_df[web_col].astype(str).str.strip(),
            })
            prepared = prepared.replace("nan", "")
            prepared = prepared[prepared["Official Website"] != ""]
            prepared.to_csv(COMPANY_INPUT, index=False, encoding="utf-8-sig")

            command = [sys.executable, str(FINDER_FILE),
                       "--input", str(COMPANY_INPUT),
                       "--output", str(SOCIALS_FILE)]
            if redo:
                command.append("--redo")

            try:
                with st.spinner("Searching company websites for social links..."):
                    subprocess.run(command, cwd=str(BASE_DIR), check=True)
                st.success("Social link search finished.")
            except subprocess.CalledProcessError:
                st.error("Finder failed. Check the PowerShell output.")
            except Exception as error:
                st.exception(error)


# ==========================================================
# STEP 2: SCRAPE INSTAGRAM FOLLOWERS FOR FOUND LINKS
# ==========================================================

st.header("Step 2 — Scrape Instagram Followers")

if SOCIALS_FILE.exists():

    socials = pd.read_csv(SOCIALS_FILE, dtype=str).fillna("")

    c1, c2, c3 = st.columns(3)
    has_ig = socials["Instagram"].str.startswith("http")
    c1.metric("Companies", f"{len(socials):,}")
    c2.metric("Instagram found", f"{int(has_ig.sum()):,}")
    c3.metric("No Instagram", f"{int((~has_ig).sum()):,}")

    socials_view = socials.replace("Not Found", "")

    st.dataframe(
        socials_view,
        column_config=link_config(socials_view),
        width="stretch",
        height=350,
        hide_index=True
    )

    st.download_button(
        "Download Company Social Links (CSV)",
        data=SOCIALS_FILE.read_bytes(),
        file_name="company_socials.csv",
        mime="text/csv"
    )

    targets = socials[has_ig].copy()

    skip_done = st.checkbox("Skip companies already scraped", value=True)

    if skip_done:
        done = already_scraped_urls()
        targets = targets[
            ~targets["Instagram"].str.rstrip("/").str.lower().isin(done)
        ]

    selected_names = st.multiselect(
        "Companies to scrape (empty = all listed)",
        options=targets["Company Name"].tolist()
    )
    if selected_names:
        targets = targets[targets["Company Name"].isin(selected_names)]

    st.caption(f"{len(targets)} Instagram profile(s) will be scraped.")

    if st.button(
        "Start Instagram Follower Collection",
        type="primary",
        width="stretch",
        disabled=targets.empty
    ):
        if not SCRAPER_FILE.exists():
            st.error("instagram_scraper.py was not found.")
        else:
            progress = st.progress(0.0)
            status_box = st.empty()
            log = []
            stopped = False

            for i, (_, row) in enumerate(targets.iterrows(), start=1):
                ig_url = normalize_instagram_url(row["Instagram"])

                if not is_valid_instagram_url(ig_url):
                    log.append({"Company": row["Company Name"],
                                "Instagram": ig_url, "Result": "Invalid URL"})
                    continue

                status_box.info(
                    f"[{i}/{len(targets)}] Scraping {row['Company Name']} "
                    f"→ {ig_url}"
                )

                result = subprocess.run(
                    [sys.executable, str(SCRAPER_FILE), ig_url],
                    cwd=str(BASE_DIR)
                )

                if result.returncode == 0:
                    outcome = "Done"
                elif result.returncode == 2:
                    outcome = "Follower list unavailable - STOPPED"
                    stopped = True
                else:
                    outcome = f"Failed (exit {result.returncode})"

                log.append({"Company": row["Company Name"],
                            "Instagram": ig_url, "Result": outcome})
                progress.progress(i / len(targets))

                st.session_state["instagram_url"] = ig_url

                if stopped:
                    break

            status_box.empty()
            st.dataframe(pd.DataFrame(log), width="stretch", hide_index=True)

            if stopped:
                st.warning("Stopped: Instagram follower list unavailable.")
            else:
                st.success("Instagram follower collection finished.")

else:
    st.info("Run Step 1 first to create the company social links file.")


# ==========================================================
# DISPLAY ALL COMPANY FOLLOWERS
# ==========================================================

st.subheader("All Instagram Company Followers")

if MASTER_EXCEL_FILE.exists():
    try:
        follower_data = pd.read_excel(
            MASTER_EXCEL_FILE, sheet_name="All Followers"
        )

        if not follower_data.empty:
            c1, c2, c3 = st.columns(3)
            c1.metric("Total Companies", f"{follower_data['company_name'].nunique():,}")
            c2.metric("Total Followers", f"{len(follower_data):,}")
            c3.metric("Unique Usernames", f"{follower_data['username'].nunique():,}")

            st.divider()
            st.subheader("Company-wise Follower Summary")

            summary = (
                follower_data.groupby("company_name")
                .agg(Total_Followers=("username", "count"),
                     Unique_Usernames=("username", "nunique"))
                .reset_index()
                .sort_values("Total_Followers", ascending=False)
            )
            st.dataframe(summary, width="stretch", hide_index=True)

            st.divider()
            search = st.text_input(
                "Search company, username or full name",
                key="all_follower_search"
            )

            filtered = follower_data.copy()
            if search.strip():
                mask = (
                    filtered.astype(str)
                    .apply(lambda col: col.str.contains(
                        search, case=False, na=False, regex=False))
                    .any(axis=1)
                )
                filtered = filtered[mask]

            st.caption(f"Showing {len(filtered):,} of {len(follower_data):,} followers")
            st.dataframe(
                filtered,
                column_config=link_config(filtered),
                width="stretch",
                height=500,
                hide_index=True
            )

            st.download_button(
                "Download All Company Followers Excel",
                data=MASTER_EXCEL_FILE.read_bytes(),
                file_name="instagram_followers.xlsx",
                mime=("application/vnd.openxmlformats-officedocument."
                      "spreadsheetml.sheet"),
                type="primary"
            )
        else:
            st.warning("No follower records available.")

    except Exception as error:
        st.error(f"Could not read company follower data: {error}")
else:
    st.info("Follower data will appear here after Step 2.")


# ==========================================================
# STEP 3: UPLOAD LINKEDIN PROSPECTS AND MATCH
# ==========================================================

st.header("Step 3 — Upload LinkedIn Prospects")

prospect_file = st.file_uploader(
    "Upload Prospect Excel or CSV",
    type=["xlsx", "xls", "csv"],
    key="prospect_upload"
)

if prospect_file:

    if not FOLLOWER_FILE.exists():
        st.warning("Please complete Instagram follower collection first.")
    else:
        try:
            prospects = read_table(prospect_file)
            followers = pd.read_csv(FOLLOWER_FILE)

            if prospects.empty:
                st.error("Prospect file is empty.")
            elif followers.empty:
                st.error("Instagram follower file is empty.")
            else:
                st.success(
                    f"Prospects: {len(prospects):,} | "
                    f"Instagram followers: {len(followers):,}"
                )

                # Optionally restrict to one company's followers
                company_choices = ["(All companies)"] + sorted(
                    followers["company_name"].dropna().astype(str).unique()
                )
                chosen_company = st.selectbox(
                    "Match against followers of", company_choices
                )
                if chosen_company != "(All companies)":
                    followers = followers[
                        followers["company_name"].astype(str) == chosen_company
                    ]

                st.subheader("Map Prospect Excel Columns")
                columns = list(prospects.columns)

                first_default = find_column(columns, ["first name", "firstname", "first_name"])
                last_default = find_column(columns, ["last name", "lastname", "last_name"])
                linkedin_default = find_column(
                    columns,
                    ["linkedin url", "linkedin profile url",
                     "linkedinprofilelink", "profile url"]
                )
                company_default = find_column(
                    columns, ["company", "company name", "current company"]
                )

                c1, c2 = st.columns(2)
                with c1:
                    first_col = st.selectbox("First Name", columns,
                                             index=columns.index(first_default))
                    last_col = st.selectbox("Last Name", columns,
                                            index=columns.index(last_default))
                with c2:
                    linkedin_col = st.selectbox("LinkedIn Profile URL", columns,
                                                index=columns.index(linkedin_default))
                    company_options = ["(Not available)"] + columns
                    company_col = st.selectbox(
                        "Company Name", company_options,
                        index=(company_options.index(company_default)
                               if company_default in company_options else 0)
                    )

                threshold = st.slider("Minimum matching confidence", 50, 100, 85)

                if st.button("Match LinkedIn Prospects", type="primary",
                             width="stretch"):
                    with st.spinner("Matching prospect names..."):
                        result = match_prospects(
                            prospects, followers, first_col, last_col,
                            company_col, linkedin_col, threshold,
                            chosen_company if chosen_company != "(All companies)"
                            else st.session_state.get("instagram_url", "")
                        )
                    st.session_state["match_result"] = result
                    st.success("LinkedIn and Instagram matching completed!")

                if "match_result" in st.session_state:
                    result = st.session_state["match_result"]
                    matched = result[result["Match Status"] == "Possible Match"]
                    unmatched = result[result["Match Status"] == "Not Matched"]

                    st.divider()
                    st.subheader("Matching Summary")
                    c1, c2, c3 = st.columns(3)
                    c1.metric("Total Prospects", f"{len(result):,}")
                    c2.metric("Possible Matches", f"{len(matched):,}")
                    c3.metric("Unmatched", f"{len(unmatched):,}")

                    st.subheader("Matched Prospects")
                    st.dataframe(
                        matched,
                        column_config=link_config(matched),
                        width="stretch"
                    )

                    st.subheader("Unmatched Prospects")
                    st.dataframe(
                        unmatched,
                        column_config=link_config(unmatched),
                        width="stretch"
                    )

                    summary = None
                    if company_col != "(Not available)":
                        st.subheader("Company-wise Summary")
                        summary = (
                            result.groupby("Company Name", dropna=False)
                            .agg(
                                Total_Prospects=("Full Name", "count"),
                                Possible_Matches=("Match Status",
                                                  lambda x: (x == "Possible Match").sum()),
                                Unmatched=("Match Status",
                                           lambda x: (x == "Not Matched").sum()),
                            )
                            .reset_index()
                        )
                        st.dataframe(summary, width="stretch")

                    output = io.BytesIO()
                    with pd.ExcelWriter(output, engine="openpyxl") as writer:
                        result.to_excel(writer, sheet_name="All Results", index=False)
                        matched.to_excel(writer, sheet_name="Possible Matches", index=False)
                        unmatched.to_excel(writer, sheet_name="Unmatched", index=False)
                        if summary is not None:
                            summary.to_excel(writer, sheet_name="Company Summary", index=False)

                    st.download_button(
                        "Download Company-wise Excel Report",
                        data=output.getvalue(),
                        file_name="instagram_linkedin_matching.xlsx",
                        mime=("application/vnd.openxmlformats-officedocument."
                              "spreadsheetml.sheet"),
                        type="primary",
                        width="stretch"
                    )

        except Exception as error:
            st.error("An error occurred while processing the files.")
            st.exception(error)