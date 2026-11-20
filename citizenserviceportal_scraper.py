# citizenserviceportal Scrapper (High-Speed Concurrent Final Roll 2026)
import os
import re
import time
import requests
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

# ============================================================
# CONFIGURATION
# ============================================================

OUTPUT_ROOT = Path(r"D:\Python__\Electoral roll 2026\Electoral roll pdf")

TARGET_DISTRICTS = [
    "B.B.M.P(CENTRAL)",
    "B.B.M.P(NORTH)",
    "B.B.M.P(SOUTH)",
    "BANGALORE RURAL",
    "BANGALORE URBAN",
]

SITE_URL = "https://voters.eci.gov.in/download-eroll"
PDF_BASE = "https://voters.eci.gov.in/eroll/2026/s10/sir-finalroll"

MAX_ATTEMPTS = 3
CONNECT_TIMEOUT = 30
READ_TIMEOUT = 120
CHUNK_SIZE = 1024 * 1024
MAX_WORKERS = 8  # Download up to 8 PDFs in parallel

parts_by_ac = {}
failed_downloads = []
failed_ac_lists = []


# ============================================================
# GENERAL HELPERS
# ============================================================

def safe_name(value):
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(value or ""))
    value = re.sub(r"\s+", " ", value).strip(" .")
    return value[:150] or "Unknown"


def valid_pdf(path):
    try:
        path = Path(path)
        if not path.is_file() or path.stat().st_size < 10_000:
            return False
        with path.open("rb") as f:
            return f.read(5) == b"%PDF-"
    except OSError:
        return False


def write_failure_report():
    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)
    report = OUTPUT_ROOT / "FAILED_PARTS.txt"

    lines = [
        "ECI Karnataka SIR Final Roll 2026",
        "Items requiring recovery",
        "",
        "FAILED PDF DOWNLOADS",
    ]

    if failed_downloads:
        for item in failed_downloads:
            lines.append(
                f"District={item['district']} | "
                f"AC={item['ac_number']} | "
                f"Part={item['part_number']} | "
                f"File={item['path']} | "
                f"URL={item['url']}"
            )
    else:
        lines.append("None")

    lines.extend(["", "MISSING PART LISTS"])

    if failed_ac_lists:
        for item in failed_ac_lists:
            lines.append(
                f"District={item['district']} | "
                f"AC={item['ac_number']} | "
                f"Name={item['ac_name']}"
            )
    else:
        lines.append("None")

    report.write_text("\n".join(lines), encoding="utf-8")


# ============================================================
# BROWSER STARTUP AND DROPDOWNS
# ============================================================

def find_select_with_option(page, label, timeout=120):
    deadline = time.time() + timeout

    while time.time() < deadline:
        selects = page.locator("select")

        for i in range(selects.count()):
            select = selects.nth(i)

            try:
                if not select.is_visible():
                    continue

                labels = select.locator("option").evaluate_all(
                    "(opts) => opts.map(o => o.textContent.trim())"
                )

                if label in labels:
                    return select

            except Exception:
                pass

        time.sleep(1)

    raise TimeoutError(
        f"Could not find a visible dropdown option: {label}"
    )


def wait_for_eci_form(page):
    for attempt in range(1, 4):
        print(f"\n[OPEN] ECI page loading attempt {attempt}/3...", flush=True)

        try:
            page.goto(SITE_URL, wait_until="domcontentloaded", timeout=60000)
        except PlaywrightTimeoutError:
            print("[WARNING] Page loading timed out. Checking the form...", flush=True)
        except Exception as exc:
            print(f"[WARNING] Navigation issue: {exc}", flush=True)

        try:
            find_select_with_option(page, "Karnataka", timeout=20)
            print("[OK] ECI form is available.", flush=True)
            return True
        except TimeoutError:
            print("[WARNING] Karnataka dropdown is not available yet.", flush=True)

        page.wait_for_timeout(2000)

    print("\n[WARNING] ECI form not immediately interactive. Waiting 10 seconds for recovery...", flush=True)
    page.wait_for_timeout(10000)

    try:
        find_select_with_option(page, "Karnataka", timeout=40)
        print("[OK] ECI form is now available.", flush=True)
        return True
    except TimeoutError:
        print("[FATAL] The Karnataka dropdown is still unavailable.", flush=True)
        return False


def select_exact_option(page, label, timeout=60):
    print(f"[SETUP] Selecting {label}...", flush=True)
    select = find_select_with_option(page, label, timeout)
    select.select_option(label=label, timeout=15000)
    page.wait_for_timeout(1000)
    print(f"[OK] {label} selected.", flush=True)


def get_ac_select(page, timeout=60):
    pattern = re.compile(r"^\s*(\d+)\s*[-–:]\s*(.+?)\s*$")
    deadline = time.time() + timeout

    while time.time() < deadline:
        candidates = []
        selects = page.locator("select")

        for i in range(selects.count()):
            select = selects.nth(i)

            try:
                if not select.is_visible():
                    continue

                options = select.locator("option").evaluate_all(
                    """opts => opts.map(o => ({
                        label: o.textContent.trim(),
                        value: o.value
                    }))"""
                )

                matches = [
                    option for option in options
                    if pattern.match(option["label"])
                ]

                if matches:
                    candidates.append((len(matches), select, matches))

            except Exception:
                pass

        if candidates:
            candidates.sort(key=lambda item: item[0], reverse=True)
            _, select, options = candidates[0]
            return select, options

        time.sleep(1)

    raise TimeoutError("Assembly Constituency dropdown not found.")


def parse_ac(label):
    match = re.match(r"^\s*(\d+)\s*[-–:]\s*(.+?)\s*$", label)
    if not match:
        return None
    return match.group(1), match.group(2).strip()


# ============================================================
# PART LIST RESPONSE
# ============================================================

def handle_part_list_response(response):
    if "get-publish-part-list" not in response.url:
        return

    try:
        data = response.json()
        payload = data.get("payload", [])

        if not isinstance(payload, list):
            return

        grouped = {}

        for item in payload:
            if not isinstance(item, dict):
                continue

            ac_number = str(item.get("acNumber", "")).strip()
            part_number = item.get("partNumber")

            if ac_number and part_number is not None:
                grouped.setdefault(ac_number, []).append(item)

        for ac_number, parts in grouped.items():
            if parts:
                parts_by_ac[ac_number] = parts
                print(
                    f"      [API] AC {ac_number}: "
                    f"{len(parts)} parts received.",
                    flush=True,
                )

    except Exception as exc:
        print(f"      [API WARNING] {exc}", flush=True)


# ============================================================
# HTTP SESSION AND PDF URL
# ============================================================

def sync_browser_cookies(context, session):
    session.cookies.clear()
    try:
        cookies = context.cookies([
            "https://voters.eci.gov.in",
            "https://gateway-voters.eci.gov.in",
        ])
    except Exception:
        cookies = context.cookies()

    for cookie in cookies:
        try:
            session.cookies.set(
                cookie["name"],
                cookie["value"],
                domain=cookie.get("domain"),
                path=cookie.get("path", "/"),
            )
        except Exception:
            pass


def make_pdf_url(ac_number, part_number):
    filename = (
        f"2026-EROLLGEN-S10-{ac_number}-"
        f"SIR-FinalRoll-Revision1-ENG-{part_number}-WI.pdf"
    )
    return f"{PDF_BASE}/{ac_number}/{filename}"


# ============================================================
# STREAMED PDF DOWNLOAD (PARALLEL WORKER)
# ============================================================

def download_pdf(session, url, destination, attempts=MAX_ATTEMPTS):
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)

    if valid_pdf(destination):
        print(f"      [SKIP] {destination.name}", flush=True)
        return True

    temp_path = destination.with_suffix(destination.suffix + ".part")

    headers = {
        "Accept": "application/pdf,*/*",
        "Referer": SITE_URL,
        "Connection": "keep-alive",
    }

    for attempt in range(1, attempts + 1):
        try:
            if temp_path.exists():
                temp_path.unlink()

            with session.get(
                url,
                headers=headers,
                stream=True,
                timeout=(CONNECT_TIMEOUT, READ_TIMEOUT),
            ) as response:
                response.raise_for_status()

                content_type = response.headers.get("Content-Type", "").lower()
                if "text/html" in content_type:
                    raise ValueError("Received HTML instead of a PDF.")

                first_bytes = b""
                bytes_written = 0

                with temp_path.open("wb") as file:
                    for chunk in response.iter_content(chunk_size=CHUNK_SIZE):
                        if not chunk:
                            continue

                        if len(first_bytes) < 5:
                            first_bytes += chunk[:5 - len(first_bytes)]

                        file.write(chunk)
                        bytes_written += len(chunk)

                    file.flush()
                    os.fsync(file.fileno())

                if not first_bytes.startswith(b"%PDF-") or bytes_written < 10_000:
                    raise ValueError("Invalid or small PDF file.")

                os.replace(temp_path, destination)
                print(f"      [OK] {destination.name} ({destination.stat().st_size / (1024 * 1024):.2f} MB)", flush=True)
                return True

        except Exception as exc:
            try:
                if temp_path.exists():
                    temp_path.unlink()
            except OSError:
                pass

            if attempt < attempts:
                time.sleep(2 * attempt)

    print(f"      [FAILED] {destination.name}", flush=True)
    return False


# ============================================================
# PROCESS ONE AC (WITH PARALLEL DOWNLOADS)
# ============================================================

def process_ac(
    page, context, session, district,
    district_folder, ac_number, ac_name,
    ac_select, option_label
):
    ac_folder = district_folder / safe_name(f"{ac_number}-{ac_name}")
    ac_folder.mkdir(parents=True, exist_ok=True)

    print("\n" + "-" * 68, flush=True)
    print(f"AC {ac_number}: {ac_name}", flush=True)
    print("-" * 68, flush=True)

    parts_by_ac.pop(str(ac_number), None)

    try:
        ac_select.select_option(label=option_label, timeout=15000)
        page.wait_for_timeout(1000)
    except Exception as exc:
        print(f"[ERROR] Could not select AC: {exc}", flush=True)
        failed_ac_lists.append({"district": district, "ac_number": ac_number, "ac_name": ac_name})
        write_failure_report()
        return

    deadline = time.time() + 60
    while time.time() < deadline and str(ac_number) not in parts_by_ac:
        page.wait_for_timeout(500)

    parts = parts_by_ac.get(str(ac_number))
    if not parts:
        print(f"[FAILED] No part list for AC {ac_number}.", flush=True)
        failed_ac_lists.append({"district": district, "ac_number": ac_number, "ac_name": ac_name})
        write_failure_report()
        return

    print(f"[OK] Found {len(parts)} parts. Starting parallel downloads...", flush=True)
    sync_browser_cookies(context, session)

    # Gather download tasks
    download_tasks = []
    for part in parts:
        part_number = part.get("partNumber")
        part_name = part.get("partName", f"Part {part_number}")
        if part_number is None:
            continue

        destination = ac_folder / (safe_name(f"Part_{part_number}_{part_name}") + ".pdf")
        url = make_pdf_url(ac_number, part_number)
        download_tasks.append((url, destination, part_number))

    successes = 0
    # Execute downloads concurrently using ThreadPoolExecutor
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        future_to_task = {
            executor.submit(download_pdf, session, url, dest): (url, dest, p_num)
            for url, dest, p_num in download_tasks
        }

        for future in as_completed(future_to_task):
            url, dest, p_num = future_to_task[future]
            try:
                if future.result():
                    successes += 1
                    failed_downloads[:] = [
                        item for item in failed_downloads
                        if not (item["district"] == district and str(item["ac_number"]) == str(ac_number) and str(item["part_number"]) == str(p_num))
                    ]
                else:
                    failed_downloads.append({
                        "district": district,
                        "ac_number": ac_number,
                        "part_number": p_num,
                        "path": str(dest),
                        "url": url,
                    })
                    write_failure_report()
            except Exception:
                pass

    print(f"[AC COMPLETE] {ac_number}: {successes}/{len(parts)} downloaded successfully.", flush=True)
    write_failure_report()


# ============================================================
# MAIN
# ============================================================

def main():
    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)

    print("=" * 68)
    print("ECI KARNATAKA HIGH-SPEED FINAL ROLL 2026 DOWNLOADER")
    print("=" * 68)

    session = requests.Session()
    session.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/149.0.0.0 Safari/537.36"
        )
    })

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=False)
        context = browser.new_context()
        page = context.new_page()
        page.set_default_navigation_timeout(60000)
        page.set_default_timeout(20000)
        page.on("response", handle_part_list_response)

        try:
            if not wait_for_eci_form(page):
                write_failure_report()
                return

            select_exact_option(page, "Karnataka")
            select_exact_option(page, "2026")
            select_exact_option(page, "SIR FinalRoll - 2026")

            for district_index, district in enumerate(TARGET_DISTRICTS, start=1):
                print(f"\nDISTRICT {district_index}/{len(TARGET_DISTRICTS)}: {district}", flush=True)

                try:
                    select_exact_option(page, district)
                except Exception as exc:
                    print(f"[DISTRICT ERROR] {district}: {exc}", flush=True)
                    continue

                district_folder = OUTPUT_ROOT / safe_name(district)
                district_folder.mkdir(parents=True, exist_ok=True)

                try:
                    ac_select, options = get_ac_select(page)
                except Exception as exc:
                    print(f"[ERROR] Could not find ACs: {exc}", flush=True)
                    continue

                ac_items = []
                seen = set()
                for option in options:
                    parsed = parse_ac(option["label"])
                    if parsed and parsed[0] not in seen:
                        seen.add(parsed[0])
                        ac_items.append((parsed[0], parsed[1], option["label"]))

                print(f"[OK] Found {len(ac_items)} constituencies.", flush=True)

                for index, (ac_number, ac_name, label) in enumerate(ac_items, start=1):
                    process_ac(
                        page, context, session, district,
                        district_folder, ac_number, ac_name,
                        ac_select, label,
                    )

            if failed_downloads:
                print("\n[FINAL RETRY] Retrying failed PDFs concurrently...", flush=True)
                pending = list(failed_downloads)
                failed_downloads.clear()

                with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
                    futures = {executor.submit(download_pdf, session, item["url"], item["path"], attempts=3): item for item in pending if not valid_pdf(item["path"])}
                    for future in as_completed(futures):
                        item = futures[future]
                        try:
                            if not future.result():
                                failed_downloads.append(item)
                        except Exception:
                            failed_downloads.append(item)
                write_failure_report()

            print("\n" + "=" * 68, flush=True)
            print("ALL TARGET DISTRICTS PROCESSED SUCCESSFULLY", flush=True)
            print("=" * 68, flush=True)

        except KeyboardInterrupt:
            print("\n[STOPPED] Saved PDFs have been preserved.", flush=True)
            write_failure_report()

        except Exception as exc:
            print(f"\n[FATAL ERROR] {exc}", flush=True)
            write_failure_report()
            raise

        finally:
            try:
                context.close()
                browser.close()
            except Exception:
                pass
            session.close()


if __name__ == "__main__":
    main()