import csv
import getpass
import json
import os
import time
from urllib.parse import quote_plus

import requests
from camoufox.sync_api import Camoufox

from extract_excel import extract_json_to_excel

# ================= Configuration =================
TARGET_URL = "https://fasih-sm.bps.go.id/app"

# Global delays & rate limit configuration (in seconds)
DEFAULT_DELAY = 2  # Delay between iterative requests
DETAIL_DELAY = 1   # Delay between fetching respondent detail data

# Region configuration
# The respondent list API returns empty pages past this many rows (page 3 at 100 rows/page), so any
# region whose total exceeds it is split into its sub-regions at the next level, recursively.
MAX_ROWS_PER_REGION = 200
ROOT_REGION_NAME = "JAWA TIMUR"         # Root region name to start building hierarchy
ROOT_REGION_CODE = "35"                 # Root region code

# Output configuration
RESULT_DIR = "result"                   # Folder to save output Excel files
OUTPUT_FILENAME = "data.xlsx"          # Output file name

# Selectors (Full XPaths, prefixed for Playwright's locator engine)
INIT_LOGIN_BTN_SELECTOR = "xpath=/html/body/div[1]/div/div/div/div[1]/div/div/div/div/div/div[2]/a[1]/span"
USERNAME_SELECTOR = "xpath=/html/body/div/div[2]/div/div/div/div/form/div[1]/input"
PASSWORD_SELECTOR = "xpath=/html/body/div/div[2]/div/div/div/div/form/div[2]/input"
LOGIN_BTN_SELECTOR = "xpath=/html/body/div/div[2]/div/div/div/div/form/div[4]/input[2]"

OTP_INPUT_SELECTOR = "xpath=/html/body/div/div[2]/div/div/form[1]/div[1]/div[2]/input"
OTP_SUBMIT_BTN_SELECTOR = "xpath=/html/body/div/div[2]/div/div/form[1]/div[2]/div[2]/input[2]"

# Request capture filter for surveys datatable (kept for reference; not used for network interception below)
SURVEY_DATATABLE_KEYWORD = "survey/api/v1/surveys/datatable"

# Camoufox persistent profile (equivalent to the old CHROME_PROFILE_DIR) so login/cookies can
# persist across runs if you want that. Delete this folder to force a clean session.
CAMOUFOX_PROFILE_DIR = os.path.join(os.getcwd(), "camoufox_profile")
HEADLESS = False  # Set True once you've validated the flow; keep False while testing login/OTP
# =================================================


def login_and_verify_otp(page, url, username, password, otp=""):
    """Navigates to the website, clicks login, enters credentials, and handles OTP if provided."""
    print(f"[*] Navigating to: {url}")
    page.goto(url, timeout=60000)

    print("[*] Waiting for initial login button...")
    page.locator(INIT_LOGIN_BTN_SELECTOR).click(timeout=60000)

    print("[*] Waiting for username element...")
    page.locator(USERNAME_SELECTOR).wait_for(state="visible", timeout=60000)
    page.locator(USERNAME_SELECTOR).fill(username)

    print("[*] Entering password...")
    page.locator(PASSWORD_SELECTOR).wait_for(state="visible", timeout=60000)
    page.locator(PASSWORD_SELECTOR).fill(password)

    print("[*] Clicking login button...")
    page.locator(LOGIN_BTN_SELECTOR).click(timeout=60000)

    # If OTP was entered by the user in terminal
    if otp:
        print("[*] Waiting for OTP element...")
        page.locator(OTP_INPUT_SELECTOR).wait_for(state="visible", timeout=60000)
        page.locator(OTP_INPUT_SELECTOR).fill(otp)

        print("[*] Submitting OTP...")
        page.locator(OTP_SUBMIT_BTN_SELECTOR).click(timeout=60000)
        print("[*] OTP submitted.")
    else:
        print("[*] No OTP entered. Proceeding to home page...")

    # Wait briefly for post-login page/requests to settle
    time.sleep(5)


def get_session_auth(page, referer="https://fasih-sm.bps.go.id"):
    """Extracts session cookies and headers (including XSRF & Bearer token) from the active browser."""
    context_cookies = page.context.cookies()
    cookies = {c["name"]: c["value"] for c in context_cookies}
    xsrf_token = cookies.get("XSRF-TOKEN", "")

    user_agent = page.evaluate("() => navigator.userAgent")

    headers = {
        "accept": "*/*",
        "accept-language": "en-US,en;q=0.9,id;q=0.8",
        "origin": "https://fasih-sm.bps.go.id",
        "referer": referer,
        # NOTE: Camoufox is Firefox-based. sec-ch-ua / sec-ch-ua-mobile / sec-ch-ua-platform are
        # Chromium-only Client Hints — a real Firefox never sends them, so they're intentionally
        # dropped here (sending them would be a fingerprint mismatch, defeating the point of Camoufox).
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "same-origin",
        "user-agent": user_agent,
    }

    if xsrf_token:
        headers["x-xsrf-token"] = xsrf_token

    try:
        token_val = page.evaluate("""
            () => {
                for (let storage of [localStorage, sessionStorage]) {
                    for (let i = 0; i < storage.length; i++) {
                        let key = storage.key(i);
                        let val = storage.getItem(key);
                        if (!val) continue;
                        if (key.toLowerCase().includes('token') || key.toLowerCase().includes('auth')) {
                            try {
                                let parsed = JSON.parse(val);
                                if (typeof parsed === 'object' && parsed !== null) {
                                    val = parsed.token || parsed.accessToken || parsed.access_token || parsed.jwt || val;
                                }
                            } catch (e) {}
                            if (typeof val === 'string' && val.length > 20) return val;
                        }
                    }
                }
                return null;
            }
        """)
        if token_val:
            headers["authorization"] = token_val if token_val.startswith("Bearer ") else f"Bearer {token_val}"
    except Exception:
        pass

    return cookies, headers


def capture_survey_list(page, survey_type="", timeout=30):
    """Captures cookies from the logged-in browser and uses requests to fetch all surveys."""
    print("\n[*] Extracting session cookies and requesting all surveys...")

    start_time = time.time()
    while time.time() - start_time < timeout:
        try:
            cookies, headers = get_session_auth(page, referer="https://fasih-sm.bps.go.id/app/surveys?page=0&perPage=10&layout=list")
            headers["content-type"] = "application/json"

            payload = {
                "pageNumber": 0,
                "pageSize": 100,
                "keywordSearch": "",
                "sortBy": "CREATED_AT",
                "sortDirection": "DESC",
            }

            resp = requests.post(
                "https://fasih-sm.bps.go.id/app/api/survey/api/v1/surveys/datatable",
                params={"surveyType": survey_type},
                cookies=cookies,
                headers=headers,
                json=payload,
                timeout=10,
            )

            if resp.status_code == 200:
                data = resp.json()
                surveys = data.get("data", {}).get("content", [])
                if surveys:
                    print(f"[+] Successfully fetched {len(surveys)} surveys.")
                    return surveys
            else:
                print(f"[!] Request returned status code: {resp.status_code}")

        except Exception as e:
            print(f"[!] Error: {e}")

        time.sleep(2)

    print("[!] Could not capture survey content.")
    return []


def prompt_user_select_survey(surveys):
    """Displays the list of surveys in terminal and prompts user to pick one."""
    if not surveys:
        print("[!] No surveys available to display.")
        return None

    print("\n" + "=" * 60)
    print("                    SURVEY LIST                    ")
    print("=" * 60)
    for idx, survey in enumerate(surveys, start=1):
        name = survey.get("name", "N/A")
        survey_type = survey.get("surveyType", "N/A")
        print(f"[{idx}] {name}")
        print(f"    Type: {survey_type}")

    print("=" * 60)
    while True:
        choice = input(f"Select a survey (1-{len(surveys)}): ").strip()
        if choice.isdigit() and 1 <= int(choice) <= len(surveys):
            selected = surveys[int(choice) - 1]
            print(f"\n[+] Selected Survey: {selected.get('name')}")
            return selected
        print("[!] Invalid choice. Please enter a valid number.")


def fetch_survey_periods(page, survey_id, timeout=30):
    """Fetches survey periods for the selected survey using the authenticated session."""
    print(f"\n[*] Fetching survey periods for survey ID: {survey_id}...")

    start_time = time.time()
    while time.time() - start_time < timeout:
        try:
            cookies, headers = get_session_auth(page, referer=f"https://fasih-sm.bps.go.id/app/surveys/{survey_id}")

            resp = requests.get(
                "https://fasih-sm.bps.go.id/app/api/survey/api/v1/survey-periods/my",
                params={"surveyId": survey_id},
                cookies=cookies,
                headers=headers,
                timeout=10,
            )

            if resp.status_code == 200:
                data = resp.json()
                periods = data.get("data", [])
                if periods:
                    print(f"[+] Successfully fetched {len(periods)} survey period(s).")
                    return periods
                else:
                    print("[!] No survey periods found in response data.")
                    return []
            else:
                print(f"[!] Request returned status code: {resp.status_code}")

        except Exception as e:
            print(f"[!] Error: {e}")

        time.sleep(2)

    print("[!] Could not retrieve survey periods.")
    return []


def prompt_user_select_periods(periods):
    """Displays period names and allows single or multi-selection (e.g. '1', '1,2', or 'all')."""
    if not periods:
        print("[!] No survey periods available to display.")
        return []

    print("\n" + "=" * 60)
    print("                 SURVEY PERIOD LIST                 ")
    print("=" * 60)
    for idx, period in enumerate(periods, start=1):
        name = period.get("name", "N/A")
        print(f"[{idx}] {name}")

    print("=" * 60)
    while True:
        choice = input(f"Select period(s) (e.g., 1 or 1,2 or all): ").strip()
        if not choice:
            print("[!] Please enter at least one choice.")
            continue

        if choice.lower() == "all":
            selected = periods
            print(f"\n[+] Selected all {len(selected)} period(s):")
            for p in selected:
                print(f"    - {p.get('name')}")
            return selected

        parts = [p.strip() for p in choice.split(",") if p.strip()]
        if parts and all(p.isdigit() and 1 <= int(p) <= len(periods) for p in parts):
            # deduplicate while maintaining order
            selected_indices = list(dict.fromkeys(int(p) - 1 for p in parts))
            selected = [periods[i] for i in selected_indices]
            print(f"\n[+] Selected {len(selected)} period(s):")
            for p in selected:
                print(f"    - {p.get('name')}")
            return selected

        print(f"[!] Invalid selection. Please enter numbers between 1 and {len(periods)} separated by commas, or 'all'.")


def prompt_user_select_mode():
    """Displays action mode prompt immediately after credentials."""
    print("\n" + "=" * 60)
    print("                    ACTION MODE                    ")
    print("=" * 60)
    print("[1] Start a new download (delete existing data.xlsx and json results)")
    print("[2] Resume download (skip completed regions & existing JSON details)")
    print("[3] Extract only (generate Excel from existing JSON files without downloading)")
    print("=" * 60)
    while True:
        choice = input("Select action mode (1, 2, or 3): ").strip()
        if choice in ("1", "2", "3"):
            selected_mode = int(choice)
            mode_names = {
                1: "Start New Download",
                2: "Resume Download",
                3: "Extract Only"
            }
            print(f"\n[+] Selected Mode: [{selected_mode}] {mode_names[selected_mode]}")
            return selected_mode
        print("[!] Invalid choice. Please enter 1, 2, or 3.")


def get_progress_filepath(survey_id, period_id):
    """Returns path to the region progress JSON file for a period."""
    return os.path.join(RESULT_DIR, str(survey_id), str(period_id), "region_progress.json")


def load_region_progress(survey_id, period_id):
    """Loads region completion tracking for a period."""
    progress_file = get_progress_filepath(survey_id, period_id)
    if os.path.exists(progress_file):
        try:
            with open(progress_file, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {"completed_regions": []}


def save_region_progress(survey_id, period_id, progress):
    """Saves region completion tracking for a period."""
    progress_file = get_progress_filepath(survey_id, period_id)
    os.makedirs(os.path.dirname(progress_file), exist_ok=True)
    try:
        with open(progress_file, "w", encoding="utf-8") as f:
            json.dump(progress, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"[!] Error saving region progress: {e}")


def clear_period_data(survey_id, period_id):
    """Deletes data.xlsx and json directory for a specific survey period."""
    import shutil
    period_dir = os.path.join(RESULT_DIR, str(survey_id), str(period_id))
    json_dir = os.path.join(period_dir, "json")
    excel_file = os.path.join(period_dir, OUTPUT_FILENAME)
    progress_file = get_progress_filepath(survey_id, period_id)

    if os.path.exists(excel_file):
        try:
            os.remove(excel_file)
            print(f"[+] Deleted existing Excel file: {excel_file}")
        except Exception as e:
            print(f"[!] Warning: Could not delete {excel_file}: {e}")

    if os.path.exists(json_dir):
        try:
            shutil.rmtree(json_dir)
            print(f"[+] Deleted existing JSON directory: {json_dir}")
        except Exception as e:
            print(f"[!] Warning: Could not delete {json_dir}: {e}")

    if os.path.exists(progress_file):
        try:
            os.remove(progress_file)
            print(f"[+] Reset region progress tracking: {progress_file}")
        except Exception as e:
            print(f"[!] Warning: Could not delete {progress_file}: {e}")


def fetch_survey_metadata(page, survey_id, timeout=30):
    """Fetches survey details to obtain regionGroupId."""
    print(f"\n[*] Fetching metadata for survey ID: {survey_id}...")
    start_time = time.time()
    while time.time() - start_time < timeout:
        try:
            cookies, headers = get_session_auth(page, referer=f"https://fasih-sm.bps.go.id/app/surveys/{survey_id}")
            resp = requests.get(
                f"https://fasih-sm.bps.go.id/app/api/survey/api/v1/surveys/{survey_id}",
                cookies=cookies,
                headers=headers,
                timeout=10,
            )
            if resp.status_code == 200:
                data = resp.json().get("data", {})
                region_group_id = (
                    data.get("regionGroupId")
                    or data.get("regionGroup", {}).get("id")
                    or data.get("regionMetadataId")
                    or data.get("groupId")
                )
                if region_group_id:
                    print(f"[+] Region Group ID: {region_group_id}")
                    return region_group_id, data
                else:
                    print(f"[!] Warning: regionGroupId not found in survey response: {list(data.keys())}")
                    return None, data
            else:
                print(f"[!] Survey metadata request returned status code: {resp.status_code}")
        except Exception as e:
            print(f"[!] Error fetching survey metadata: {e}")
        time.sleep(2)
    return None, {}


def fetch_region_metadata(page, region_group_id, timeout=30):
    """Fetches region metadata levels for the given region group ID."""
    print(f"\n[*] Fetching region metadata for Group ID: {region_group_id}...")
    start_time = time.time()
    while time.time() - start_time < timeout:
        try:
            cookies, headers = get_session_auth(page)
            resp = requests.get(
                "https://fasih-sm.bps.go.id/app/api/region/api/v1/region-metadata",
                params={"id": region_group_id},
                cookies=cookies,
                headers=headers,
                timeout=10,
            )
            if resp.status_code == 200:
                metadata = resp.json().get("data", {})
                levels = metadata.get("level", [])
                print(f"[+] Region metadata loaded. Total levels: {len(levels)}")
                return metadata
            else:
                print(f"[!] Region metadata returned status code: {resp.status_code}")
        except Exception as e:
            print(f"[!] Error fetching region metadata: {e}")
        time.sleep(2)
    return {}


def get_max_region_level(region_metadata):
    """Returns how many region levels this survey's region group has (varies per survey)."""
    levels = region_metadata.get("level", []) if region_metadata else []
    max_level = region_metadata.get("levelCount") if region_metadata else None
    max_level = max_level or len(levels) or 1
    level_names = " > ".join(lvl.get("name", f"Level {i}") for i, lvl in enumerate(levels, start=1))
    print(f"[+] Region levels available: {max_level}" + (f" ({level_names})" if level_names else ""))
    return max_level


def prompt_user_select_region_scope():
    """Asks whether to scrape all regions or only specific region codes (any level, comma-separated).

    Returns an empty list for "all regions", otherwise the list of selected region codes.
    """
    print("\n" + "=" * 60)
    print("                    REGION SCOPE                    ")
    print("=" * 60)
    print(f"[1] All regions under {ROOT_REGION_NAME} ({ROOT_REGION_CODE})")
    print("[2] Specific region code(s) only")
    print("=" * 60)
    while True:
        choice = input("Select region scope (1 or 2): ").strip()
        if choice == "1":
            print("\n[+] Selected Scope: All regions")
            return []
        if choice == "2":
            break
        print("[!] Invalid choice. Please enter 1 or 2.")

    while True:
        raw = input("Enter region code(s), any level, separated by commas (e.g. 3501, 3578010): ").strip()
        codes = list(dict.fromkeys(c.strip() for c in raw.split(",") if c.strip()))
        if codes:
            print(f"\n[+] Selected Region Code(s): {', '.join(codes)}")
            return codes
        print("[!] Please enter at least one region code.")


def fetch_regions_for_level(page, group_id, level_num, parent_full_code=None):
    """Fetches regions at a specific level."""
    cookies, headers = get_session_auth(page)
    url = f"https://fasih-sm.bps.go.id/app/api/region/api/v1/region/level{level_num}"
    params = {"groupId": group_id}
    if level_num > 1 and parent_full_code:
        params[f"level{level_num - 1}FullCode"] = parent_full_code

    try:
        resp = requests.get(url, params=params, cookies=cookies, headers=headers, timeout=10)
        if resp.status_code == 200:
            return resp.json().get("data", [])
        else:
            print(f"[!] Level {level_num} request failed with status: {resp.status_code}")
    except Exception as e:
        print(f"[!] Error fetching regions at level {level_num}: {e}")
    return []


def fetch_survey_template_file(page, template_id, template_version, validation_version, referer, timeout=15):
    """Fetches a survey template's JSON definition file from the designer API."""
    cookies, headers = get_session_auth(page, referer=referer)
    url = f"https://fasih-sm.bps.go.id/app/api/designer/api/template/file/{template_id}"
    params = {"templateVersion": template_version, "validationVersion": validation_version}

    try:
        resp = requests.get(url, params=params, cookies=cookies, headers=headers, timeout=timeout)
        if resp.status_code == 200:
            return resp.json()
        else:
            print(f"[!] Template file request for {template_id} returned status code: {resp.status_code}")
    except Exception as e:
        print(f"[!] Error fetching template file {template_id}: {e}")
    return None


def save_survey_templates(page, survey_data, survey_id, period_id):
    """Fetches each surveyTemplates entry's JSON file and saves it to result/{survey_id}/{period_id}/template/."""
    templates = survey_data.get("surveyTemplates", []) if survey_data else []
    if not templates:
        print("[!] No surveyTemplates found in survey detail response.")
        return

    template_dir = os.path.join(RESULT_DIR, str(survey_id), str(period_id), "template")
    os.makedirs(template_dir, exist_ok=True)

    csv_path = os.path.join(template_dir, "surveyTemplates.csv")
    try:
        fieldnames = sorted({key for tmpl in templates for key in tmpl.keys()})
        with open(csv_path, "w", encoding="utf-8", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(templates)
        print(f"[+] Saved surveyTemplates CSV: {csv_path}")
    except Exception as e:
        print(f"[!] Error saving surveyTemplates CSV {csv_path}: {e}")

    print(f"\n[*] Fetching {len(templates)} survey template file(s)...")
    for tmpl in templates:
        template_id = tmpl.get("templateId")
        template_version = tmpl.get("templateVersion")
        validation_version = tmpl.get("validationVersion")
        mode = tmpl.get("mode", "template")
        if not template_id:
            continue

        print(f"[*] Fetching template for mode '{mode}' (templateId: {template_id})...")
        template_data = fetch_survey_template_file(
            page,
            template_id,
            template_version,
            validation_version,
            referer=f"https://fasih-sm.bps.go.id/app/surveys/{survey_id}/{period_id}",
        )

        if template_data is not None:
            template_path = os.path.join(template_dir, f"{template_id}.json")
            try:
                with open(template_path, "w", encoding="utf-8") as f:
                    json.dump(template_data, f, ensure_ascii=False, indent=2)
                print(f"[+] Saved template file: {template_path}")
            except Exception as e:
                print(f"[!] Error saving template file {template_path}: {e}")


def build_region_hierarchy(page, group_id, target_level, region_codes=None, max_level=None):
    """Traverses regions starting from root region down to target_level and returns list of paths.

    If region_codes is given, only branches belonging to those codes are traversed. Codes may be at
    any level (region fullCodes are hierarchical prefixes, e.g. 35 > 3501 > 3501010):
      - a code at or above target_level is expanded down to target_level;
      - a code below target_level is scraped as that region itself (traversal goes down to its level).
    """
    region_codes = [c for c in (region_codes or []) if c]
    max_level = max(max_level or target_level, target_level)
    print(f"\n[*] Fetching Level 1 regions...")
    level1_regions = fetch_regions_for_level(page, group_id, 1)

    # Locate root region
    jt_region = next(
        (r for r in level1_regions if r.get("name", "").strip().upper() == ROOT_REGION_NAME.upper() or r.get("fullCode") == ROOT_REGION_CODE),
        None,
    )
    if not jt_region:
        print(f"[!] Warning: '{ROOT_REGION_NAME}' not found in Level 1 regions. Available provinces:")
        for r in level1_regions:
            print(f"    - {r.get('name')} (code: {r.get('fullCode')})")
        if level1_regions:
            jt_region = level1_regions[0]
            print(f"[*] Falling back to: {jt_region.get('name')}")
        else:
            return []

    print(f"[+] Root region selected: {jt_region.get('name')} (Code: {jt_region.get('fullCode')})")

    root_code = str(jt_region.get("fullCode", ""))
    if region_codes:
        valid_codes = [c for c in region_codes if c.startswith(root_code) or root_code.startswith(c)]
        for c in region_codes:
            if c not in valid_codes:
                print(f"[!] Warning: Region code '{c}' is not under root region {root_code}. Ignoring it.")
        region_codes = valid_codes
        if not region_codes:
            print("[!] No valid region codes left to scrape.")
            return []

    def is_within_selection(code):
        # The region itself is a selected code or lies inside one
        return not region_codes or any(code.startswith(c) for c in region_codes)

    def leads_to_selection(code):
        # The region is a selected code, inside one, or an ancestor of one
        return any(code.startswith(c) or c.startswith(code) for c in region_codes)

    # List of lists representing region branch paths from Level 1 down to current level
    current_paths = [[jt_region]]
    finished_paths = []

    for lvl in range(2, max_level + 1):
        to_expand = []
        for path in current_paths:
            parent_code = str(path[-1].get("fullCode", ""))
            # Past target level: stop once the path is inside a selected region; keep
            # descending only for paths that are ancestors of a deeper selected code.
            if lvl > target_level and is_within_selection(parent_code):
                finished_paths.append(path)
            else:
                to_expand.append(path)

        if not to_expand:
            current_paths = []
            break

        print(f"[*] Fetching Level {lvl} sub-regions for {len(to_expand)} parent region(s)...")
        next_paths = []
        for path in to_expand:
            parent = path[-1]
            children = fetch_regions_for_level(page, group_id, lvl, parent_full_code=parent.get("fullCode"))
            for child in children:
                if region_codes and not leads_to_selection(str(child.get("fullCode", ""))):
                    continue
                next_paths.append(path + [child])
        current_paths = next_paths
        print(f"[+] Total region paths at Level {lvl}: {len(current_paths)}")

    finished_paths.extend(current_paths)

    if region_codes:
        # Drop ancestor-only paths whose deeper selected code was never found
        finished_paths = [p for p in finished_paths if is_within_selection(str(p[-1].get("fullCode", "")))]
        found_codes = {str(r.get("fullCode", "")) for p in finished_paths for r in p}
        for c in region_codes:
            if not any(fc.startswith(c) for fc in found_codes):
                print(f"[!] Warning: Region code '{c}' did not match any region.")

    return finished_paths


def build_assignment_extra_param(survey_period_id, region_path=None, status_alias=None):
    """Builds the assignmentExtraParam filter shared by the respondent list and status aggregation APIs."""
    param = {
        "surveyPeriodId": survey_period_id,
        "assignmentErrorStatusType": -1,
        "filterTargetType": "TARGET_ONLY",
    }
    if region_path:
        for idx, reg in enumerate(region_path, start=1):
            param[f"region{idx}Id"] = reg["id"]
    if status_alias:
        param["assignmentStatusAlias"] = status_alias
    return param


def fetch_status_aggregation(page, survey_id, survey_period_id, region_paths=None, timeout=15):
    """Fetches assignment status counts (e.g. OPEN, DRAFT, SUBMITTED BY Pencacah) for a period.

    Counts are summed over the given starting region paths. Returns a list of (status, count),
    largest first, or None if every request failed.
    """
    print(f"\n[*] Fetching assignment status summary...")
    endpoint = "https://fasih-sm.bps.go.id/app/api/analytic/api/v2/assignment/datatable-all-user-survey-periode-aggregation"
    counts = {}
    any_ok = False

    for path in (region_paths or [None]):
        cookies, headers = get_session_auth(
            page,
            referer=f"https://fasih-sm.bps.go.id/app/surveys/{survey_id}/{survey_period_id}/data?page=1&perPage=100",
        )
        headers["content-type"] = "application/json"
        payload = {
            "search": {"value": "", "regex": False},
            "assignmentExtraParam": build_assignment_extra_param(survey_period_id, path),
        }
        try:
            resp = requests.post(endpoint, cookies=cookies, headers=headers, json=payload, timeout=timeout)
            if resp.status_code == 200:
                any_ok = True
                for agg in resp.json().get("searchAggregation", []) or []:
                    key = agg.get("keyAggregation")
                    if key:
                        counts[key] = counts.get(key, 0) + (agg.get("docCount") or 0)
            else:
                print(f"[!] Status summary request returned status code: {resp.status_code}")
        except Exception as e:
            print(f"[!] Error fetching status summary: {e}")

    if not any_ok:
        return None
    return sorted(counts.items(), key=lambda kv: kv[1], reverse=True)


def prompt_user_select_statuses(status_counts):
    """Lets the user pick one or more assignment statuses (e.g. '2', '2,3') or 0 for all statuses.

    The API accepts only one assignmentStatusAlias per request, so each selected status is
    scraped in its own pass. Returns a list of status aliases, or [None] for no filter.
    """
    if not status_counts:
        print("[!] No status summary available. Scraping all statuses.")
        return [None]

    total = sum(c for _, c in status_counts)
    print("\n" + "=" * 60)
    print("                   ASSIGNMENT STATUS                ")
    print("=" * 60)
    print(f"[0] All statuses, no filter ({total})")
    for idx, (status, count) in enumerate(status_counts, start=1):
        print(f"[{idx}] {status} ({count})")
    print("=" * 60)
    while True:
        choice = input(f"Select status(es) (e.g., 0 or 2 or 2,3): ").strip()
        parts = [p.strip() for p in choice.split(",") if p.strip()]
        if parts and all(p.isdigit() and 0 <= int(p) <= len(status_counts) for p in parts):
            indices = list(dict.fromkeys(int(p) for p in parts))
            if 0 in indices:
                if len(indices) > 1:
                    print("[!] 0 (all statuses) cannot be combined with other choices.")
                    continue
                print("\n[+] Selected Status: All statuses")
                return [None]
            selected = [status_counts[i - 1][0] for i in indices]
            print(f"\n[+] Selected {len(selected)} status(es):")
            for i in indices:
                print(f"    - {status_counts[i - 1][0]} ({status_counts[i - 1][1]})")
            return selected
        print(f"[!] Invalid selection. Enter numbers between 0 and {len(status_counts)} separated by commas.")


def fetch_survey_respondents(page, survey_period_id, survey_id, region_path=None, delay=DEFAULT_DELAY, max_rows=None, status_alias=None):
    """Fetches all respondents for a survey period and region path by paginating through results.

    Returns a dict:
      respondents - list of fetched rows
      total       - totalHit reported by the server (None if the first request failed)
      ok          - False if a request failed
      too_many    - True if max_rows is set and total exceeds it (only the first page is fetched then)
    """
    region_desc = " > ".join([r.get("name", "") for r in region_path]) if region_path else f"Period {survey_period_id}"
    print(f"\n[*] Fetching respondents for: {region_desc}...")
    ok = True
    too_many = False

    referer = f"https://fasih-sm.bps.go.id/app/surveys/{survey_id}/{survey_period_id}/data?page=1&perPage=100"
    if status_alias:
        referer += f"&status={quote_plus(status_alias)}"
    cookies, headers = get_session_auth(page, referer=referer)
    headers["content-type"] = "application/json"

    endpoint = "https://fasih-sm.bps.go.id/app/api/analytic/api/v2/assignment/datatable-all-user-survey-periode"
    all_respondents = []
    start = 0
    page_size = 100
    total_hit = None

    assignment_extra_param = build_assignment_extra_param(survey_period_id, region_path, status_alias)

    while True:
        payload = {
            "start": start,
            "length": page_size,
            "columns": [
                {"data": "id", "orderable": True},
                {"data": "codeIdentity", "orderable": True},
                {"data": "data1", "orderable": True},
                {"data": "data2", "orderable": True},
                {"data": "data3", "orderable": True},
                {"data": "data4", "orderable": True},
                {"data": "data5", "orderable": True},
                {"data": "data6", "orderable": True},
                {"data": "data7", "orderable": True},
                {"data": "data8", "orderable": True},
                {"data": "data9", "orderable": True},
                {"data": "data10", "orderable": True},
            ],
            "order": [],
            "search": {"value": "", "regex": False},
            "assignmentExtraParam": assignment_extra_param,
        }

        try:
            resp = requests.post(
                endpoint,
                cookies=cookies,
                headers=headers,
                json=payload,
                timeout=15,
            )

            if resp.status_code != 200:
                print(f"[!] Error at start={start}: Status {resp.status_code}")
                ok = False
                break

            data = resp.json()
            if total_hit is None:
                total_hit = data.get("totalHit", 0)
                print(f"[+] Total respondents: {total_hit}")
                if max_rows is not None and total_hit > max_rows:
                    print(f"[*] {total_hit} rows exceeds the {max_rows}-row limit; will split into sub-regions.")
                    too_many = True
                    break

            if total_hit == 0:
                break

            batch = data.get("searchData", [])
            if not batch:
                break

            all_respondents.extend(batch)
            print(f"[*] Fetched {len(all_respondents)}/{total_hit} respondents")

            if len(all_respondents) >= total_hit or len(batch) < page_size:
                break

            start += page_size
            time.sleep(delay)

        except Exception as e:
            print(f"[!] Exception at start={start}: {e}")
            ok = False
            break

    if not too_many:
        print(f"[+] Retrieved {len(all_respondents)} respondents for [{region_desc}].")
    return {"respondents": all_respondents, "total": total_hit, "ok": ok, "too_many": too_many}


def get_progress_key(status_alias=None):
    """Key in region_progress.json holding completed regions. Each status filter is tracked
    separately, since a region completed for one status is not complete for another."""
    return f"completed_regions::{status_alias}" if status_alias else "completed_regions"


def scrape_regions_adaptive(page, survey_id, period_id, group_id, start_paths, max_level, progress, respondents_map, status_alias=None):
    """Scrapes respondents region by region, going one level deeper wherever a region has more
    than MAX_ROWS_PER_REGION rows. Works with any number of region levels (max_level).

    A region is recorded in region_progress.json only once all its rows were fetched (or, if it
    was split, once all its sub-regions are complete), so a resume re-tries anything incomplete.
    """
    progress_key = get_progress_key(status_alias)
    completed = set(progress.get(progress_key, []))
    state = {"requests": 0}

    def key_of(path):
        return " > ".join(str(r.get("fullCode", r.get("id", ""))) for r in path)

    def name_of(path):
        return " > ".join(r.get("name", "") for r in path)

    def mark_done(path):
        completed.add(key_of(path))
        progress[progress_key] = sorted(completed)
        save_region_progress(survey_id, period_id, progress)
        print(f"[+] Region [{name_of(path)}] completed and saved to region_progress.json.")

    def process(path):
        if key_of(path) in completed:
            print(f"[*] Region [{name_of(path)}] is present in region_progress.json. Skipping.")
            return True

        if state["requests"] > 0:
            time.sleep(DEFAULT_DELAY)
        state["requests"] += 1

        can_go_deeper = len(path) < max_level
        result = fetch_survey_respondents(
            page, period_id, survey_id, region_path=path, delay=DEFAULT_DELAY,
            max_rows=MAX_ROWS_PER_REGION if can_go_deeper else None, status_alias=status_alias,
        )
        if not result["ok"] and result["total"] is None:
            print(f"[!] Region [{name_of(path)}] request failed. Not marked complete; resume will retry it.")
            return False

        if result["too_many"]:
            child_level = len(path) + 1
            print(f"[*] Splitting [{name_of(path)}] into Level {child_level} sub-regions...")
            children = fetch_regions_for_level(page, group_id, child_level, parent_full_code=path[-1].get("fullCode"))
            if children:
                print(f"[+] Found {len(children)} sub-region(s) at Level {child_level}.")
                all_ok = True
                for child in children:
                    all_ok = process(path + [child]) and all_ok
                if all_ok:
                    mark_done(path)
                return all_ok

            # No sub-regions available: fetch what this level allows
            print(f"[!] No Level {child_level} sub-regions for [{name_of(path)}]. Fetching at this level anyway.")
            time.sleep(DEFAULT_DELAY)
            result = fetch_survey_respondents(page, period_id, survey_id, region_path=path, delay=DEFAULT_DELAY, status_alias=status_alias)

        for item in result["respondents"]:
            item_id = str(item.get("id", ""))
            if item_id:
                respondents_map[item_id] = item

        if result["respondents"]:
            print(f"[*] Writing respondents for [{name_of(path)}] to data.xlsx...")
            save_respondents_to_excel(list(respondents_map.values()), survey_id, period_id)

        total = result["total"] or 0
        if result["ok"] and len(result["respondents"]) >= total:
            mark_done(path)
            return True

        print(
            f"[!] Region [{name_of(path)}] incomplete: got {len(result['respondents'])}/{total} rows"
            + (" (deepest level reached, cannot split further)." if not can_go_deeper else ".")
            + " Not marked complete."
        )
        return False

    all_ok = True
    for path in start_paths:
        all_ok = process(path) and all_ok
    return all_ok


def fetch_assignment_detail(page, assignment_id, period_id, timeout=15):
    """Fetches full assignment details for a given assignment ID."""
    cookies, headers = get_session_auth(
        page,
        referer=f"https://fasih-sm.bps.go.id/app/assignment/{period_id}/{assignment_id}",
    )
    url = "https://fasih-sm.bps.go.id/app/api/assignment-general/api/assignment/get-by-assignment-id"
    params = {"assignmentId": assignment_id}

    try:
        resp = requests.get(url, params=params, cookies=cookies, headers=headers, timeout=timeout)
        if resp.status_code == 200:
            return resp.json().get("data", {})
        elif resp.status_code == 429:
            print(f"[!] Rate limited (429). Pausing for 10 seconds before retrying assignment {assignment_id}...")
            time.sleep(10)
            resp = requests.get(url, params=params, cookies=cookies, headers=headers, timeout=timeout)
            if resp.status_code == 200:
                return resp.json().get("data", {})
            else:
                print(f"[!] Retry for assignment {assignment_id} failed with status: {resp.status_code}")
        else:
            print(f"[!] Assignment detail request failed with status: {resp.status_code}")
    except Exception as e:
        print(f"[!] Exception fetching detail for assignment {assignment_id}: {e}")
    return {}


def enrich_respondents_with_details(page, respondents, survey_id, period_id, delay=DETAIL_DELAY):
    """Fetches details for each respondent, caches to result/{survey_id}/{period_id}/json/{id}.json, and loads existing JSON if present."""
    if not respondents:
        return respondents

    json_dir = os.path.join(RESULT_DIR, str(survey_id), str(period_id), "json")
    os.makedirs(json_dir, exist_ok=True)

    print(f"\n[*] Processing details for {len(respondents)} respondent(s)...")
    for idx, item in enumerate(respondents, start=1):
        assignment_id = item.get("id")
        if not assignment_id:
            continue

        json_path = os.path.join(json_dir, f"{assignment_id}.json")

        if os.path.exists(json_path):
            print(f"[*] [{idx}/{len(respondents)}] Loading cached detail from JSON: {json_path}")
            try:
                with open(json_path, "r", encoding="utf-8") as f:
                    detail = json.load(f)
                item["assignment_detail"] = detail
                item["detail_data_raw"] = detail.get("data")
                item["detail_predefined_raw"] = detail.get("pre_defined_data")
                continue
            except Exception as e:
                print(f"[!] Error reading cached JSON for {assignment_id}: {e}. Re-fetching...")

        print(f"[*] [{idx}/{len(respondents)}] Fetching detail for assignment ID: {assignment_id}...")
        detail = fetch_assignment_detail(page, assignment_id, period_id)
        if detail:
            item["assignment_detail"] = detail
            item["detail_data_raw"] = detail.get("data")
            item["detail_predefined_raw"] = detail.get("pre_defined_data")

            try:
                with open(json_path, "w", encoding="utf-8") as f:
                    json.dump(detail, f, ensure_ascii=False, indent=2)
                print(f"[+] Saved JSON detail: {json_path}")
            except Exception as e:
                print(f"[!] Error saving JSON for {assignment_id}: {e}")

        time.sleep(delay)

    return respondents


def save_respondents_to_excel(respondents, survey_id, period_id):
    """Saves collected respondents to {RESULT_DIR}/{survey_id}/{period_id}/{OUTPUT_FILENAME}."""
    if not respondents:
        print(f"[!] No respondents to save for period {period_id}.")
        return

    output_dir = os.path.join(RESULT_DIR, str(survey_id), str(period_id))
    os.makedirs(output_dir, exist_ok=True)
    filepath = os.path.join(output_dir, OUTPUT_FILENAME)

    flattened_data = []
    for item in respondents:
        row = {}
        for k, v in item.items():
            if isinstance(v, (dict, list)):
                row[k] = json.dumps(v, ensure_ascii=False)
            else:
                row[k] = v
        flattened_data.append(row)

    try:
        import pandas as pd
        df = pd.DataFrame(flattened_data)
        df.to_excel(filepath, index=False)
        print(f"[+] Saved {len(respondents)} respondents to: {filepath}")
    except ImportError:
        try:
            import openpyxl
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Data"
            if flattened_data:
                headers = list(flattened_data[0].keys())
                ws.append(headers)
                for item in flattened_data:
                    ws.append([item.get(h, "") for h in headers])
            wb.save(filepath)
            print(f"[+] Saved {len(respondents)} respondents to: {filepath}")
        except Exception as e:
            print(f"[!] Error saving Excel file with openpyxl: {e}")
    except Exception as e:
        print(f"[!] Error saving Excel file: {e}")


def main():
    print("=" * 50)
    print("      FASIH SCRAPER - LOGIN & CAPTURE       ")
    print("=" * 50)

    os.makedirs(CAMOUFOX_PROFILE_DIR, exist_ok=True)

    # Camoufox launches its own patched Firefox (no attaching to an existing debug-port Chrome
    # like the old seleniumwire/CDP setup). persistent_context=True + user_data_dir keeps the
    # profile (and login session, if you want to reuse it) between runs.
    with Camoufox(
        headless=HEADLESS,
        persistent_context=True,
        user_data_dir=CAMOUFOX_PROFILE_DIR,
        humanize=True,
    ) as context:
        page = context.pages[0] if context.pages else context.new_page()

        try:
            # Prompt user in terminal for credentials (after the browser is already open)
            username = input("Enter Username / Email            : ").strip()
            password = getpass.getpass("Enter Password                    : ")
            otp = input("Enter OTP (leave blank if none)      : ").strip()

            # Step 1: Open website, perform login flow, submit OTP if provided
            login_and_verify_otp(page, TARGET_URL, username, password, otp=otp)

            # Mode option asked only after the login navigation/flow succeeds
            action_mode = prompt_user_select_mode()

            # Step 2: Capture all surveys (surveyType='')
            surveys = capture_survey_list(page)

            # Step 3: Present surveys to user to select
            selected_survey = prompt_user_select_survey(surveys)

            # Step 4: Fetch and select survey period(s)
            if selected_survey and "id" in selected_survey:
                survey_id = selected_survey["id"]
                periods = fetch_survey_periods(page, survey_id)
                selected_periods = prompt_user_select_periods(periods)

                if action_mode == 3:
                    # Mode 3: Extract only from existing downloaded JSON files
                    for period in selected_periods:
                        period_id = period.get("id")
                        period_name = period.get("name", "N/A")
                        print("\n" + "=" * 60)
                        print(f"[*] Extracting Excel for Period: {period_name}")
                        print("=" * 60)
                        extract_json_to_excel(survey_id, period_id)
                else:
                    # Modes 1 & 2: Downloading data
                    # Step 5: Fetch survey detail (needed for both region metadata and template files)
                    region_group_id, survey_data = fetch_survey_metadata(page, survey_id)
                    if region_group_id:
                        region_metadata = fetch_region_metadata(page, region_group_id)
                        max_level = get_max_region_level(region_metadata)
                        region_codes = prompt_user_select_region_scope()

                        # Step 6: Resolve starting region(s): the root (JAWA TIMUR) for "all regions",
                        # or the regions matching the selected codes. Deeper levels are only fetched
                        # later, when a region has too many rows.
                        region_paths = build_region_hierarchy(
                            page, region_group_id, 1, region_codes=region_codes, max_level=max_level
                        )
                        print(f"\n[+] Starting region(s) to scrape: {len(region_paths)}")
                        for p in region_paths:
                            print(f"    - {' > '.join(r.get('name', '') for r in p)}")

                        if selected_periods and region_paths:
                            for period in selected_periods:
                                period_id = period.get("id")
                                period_name = period.get("name", "N/A")
                                print("\n" + "=" * 60)
                                print(f"[*] Processing Period: {period_name}")
                                print("=" * 60)

                                # Step 5b: Save each survey template's JSON file before fetching regions
                                save_survey_templates(page, survey_data, survey_id, period_id)

                                if action_mode == 1:
                                    print(f"[*] Mode 1 (New Download): Clearing existing data for Period '{period_name}'...")
                                    clear_period_data(survey_id, period_id)

                                # Status filter(s), based on this period's status counts
                                status_counts = fetch_status_aggregation(page, survey_id, period_id, region_paths)
                                status_aliases = prompt_user_select_statuses(status_counts)

                                progress = load_region_progress(survey_id, period_id)

                                # Starting regions count as complete once all their sub-regions are complete
                                all_target_keys = {" > ".join(str(r.get("fullCode", r.get("id", ""))) for r in p) for p in region_paths} if region_paths else set()

                                # Load existing respondents from data.xlsx or cached JSONs if resuming
                                existing_respondents_by_id = {}
                                excel_path = os.path.join(RESULT_DIR, str(survey_id), str(period_id), OUTPUT_FILENAME)
                                if os.path.exists(excel_path):
                                    try:
                                        import pandas as pd
                                        df_existing = pd.read_excel(excel_path)
                                        id_col = "assignment_id" if "assignment_id" in df_existing.columns else ("id" if "id" in df_existing.columns else None)
                                        if id_col:
                                            records = df_existing.to_dict("records")
                                            for row_dict in records:
                                                rid = str(row_dict.get(id_col, ""))
                                                if rid and rid != "nan":
                                                    row_dict["id"] = rid
                                                    existing_respondents_by_id[rid] = row_dict
                                            print(f"[+] Loaded {len(existing_respondents_by_id)} existing respondent(s) from data.xlsx checkpoint.")
                                    except Exception as e:
                                        print(f"[!] Warning reading existing Excel checkpoint: {e}")

                                json_dir = os.path.join(RESULT_DIR, str(survey_id), str(period_id), "json")
                                if os.path.exists(json_dir):
                                    for j_file in os.listdir(json_dir):
                                        if j_file.endswith(".json"):
                                            j_id = j_file[:-5]
                                            if j_id not in existing_respondents_by_id:
                                                existing_respondents_by_id[j_id] = {"id": j_id}

                                period_respondents_map = dict(existing_respondents_by_id)

                                # The API takes only one assignmentStatusAlias per request, so each
                                # selected status gets its own pass over the regions.
                                for s_idx, status_alias in enumerate(status_aliases, start=1):
                                    status_label = status_alias or "All statuses"
                                    if len(status_aliases) > 1:
                                        print("\n" + "-" * 60)
                                        print(f"[*] Status {s_idx}/{len(status_aliases)}: {status_label}")
                                        print("-" * 60)
                                        if s_idx > 1:
                                            time.sleep(DEFAULT_DELAY)

                                    completed_region_keys = set(progress.get(get_progress_key(status_alias), []))
                                    all_regions_completed = all_target_keys.issubset(completed_region_keys) if all_target_keys else False

                                    if not all_regions_completed:
                                        # Start at the highest selected level; any region with more than
                                        # MAX_ROWS_PER_REGION rows is split into the next level, recursively.
                                        all_done = scrape_regions_adaptive(
                                            page, survey_id, period_id, region_group_id, region_paths,
                                            max_level, progress, period_respondents_map, status_alias=status_alias,
                                        )
                                        if all_done:
                                            print(f"\n[+] All regions for Period '{period_name}' [{status_label}] completed.")
                                        else:
                                            print(f"\n[!] Some regions for Period '{period_name}' [{status_label}] are incomplete. Run Resume (mode 2) to retry them.")
                                    else:
                                        print(f"[*] All regions for Period '{period_name}' [{status_label}] were completed. Skipping region network requests.")

                                period_respondents = list(period_respondents_map.values())

                                if period_respondents:
                                    print(f"[*] Processing detail JSONs for {len(period_respondents)} respondent(s)...")
                                    enrich_respondents_with_details(page, period_respondents, survey_id, period_id, delay=DETAIL_DELAY)
                                    save_respondents_to_excel(period_respondents, survey_id, period_id)

                                # Step 8: Extract dynamic respondent details to Excel
                                extract_json_to_excel(survey_id, period_id)

            # Keep browser open for inspection if needed
            input("\nPress Enter to close browser...")

        except Exception as e:
            print(f"[!] Error occurred: {e}")
        # No explicit driver.quit() needed — the `with Camoufox(...)` block closes the
        # browser/context automatically on exit, including on exception.


if __name__ == "__main__":
    main()