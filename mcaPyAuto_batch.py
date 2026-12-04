import os
import time
import subprocess
import pandas as pd
import pyautogui

# ============================================================
# MCA MASTER DATA AUTOMATION - PyAutoGUI
# Keeps manual MCA login and manual CAPTCHA handling.
# Test with 2 Excel rows first.
# ============================================================

# ---------- FILES ----------
INPUT_FILE = "testPyData.xlsx"
OUTPUT_FILE = "MCA_Retrieved_Details.xlsx"

# These image files must be in the same folder as this script,
# or provide full paths below.
ENGLISH_IMAGE = "english_button.png"
MCA_SERVICES_IMAGE = "Mca_services1.png"
MCA_SERVICES_EXPORT_IMAGE = "mca_services_export.png"
SEARCH_ICON_IMAGE = "search_Icon1.png"
CIN_HEADING_IMAGE = "cin_column_heading.png"
EXPORT_BUTTON_IMAGE = "mca_export_button.png"       
EXPORT_ALL_IMAGE = "McaExportAllButton.png"

# ---------- YOUR CONFIRMED SCREEN SETTINGS ----------
LOGIN_REGISTER_X = 1709
LOGIN_REGISTER_Y = 260
SEARCH_X = 416
SEARCH_Y = 621

# You tested this offset on your current screen.
# Candidate click = heading center X, heading bottom + 35 Y.
CIN_X_OFFSET = 0
CIN_Y_OFFSET = 35

DOWNLOAD_FOLDER = r"C:\Users\lekha\Downloads"

PAGE_WAIT = 5
DOWNLOAD_TIMEOUT = 30

os.makedirs(DOWNLOAD_FOLDER, exist_ok=True)

print("Download folder:", DOWNLOAD_FOLDER)
print("Folder exists:", os.path.exists(DOWNLOAD_FOLDER))
pyautogui.FAILSAFE = True  # Move mouse to top-left to abort safely.


def locate_image(image_path, confidence=0.8):
    """Return a matching screen region, or None if not found."""
    try:
        return pyautogui.locateOnScreen(image_path, confidence=confidence)
    except pyautogui.ImageNotFoundException:
        return None
    except Exception as exc:
        print(f"Image lookup problem for {image_path}: {exc}")
        return None


def click_image(image_path, description, confidence=0.8, wait=2):
    match = locate_image(image_path, confidence)
    if not match:
        print(f"Could not find {description} ({image_path}).")
        pyautogui.screenshot().save("mca_image_not_found.png")
        return False
    pyautogui.click(pyautogui.center(match))
    print(f"Clicked: {description}")
    time.sleep(wait)
    return True


def click_english_if_visible():
    button = locate_image(ENGLISH_IMAGE, 0.8)
    if button:
        pyautogui.click(pyautogui.center(button))
        print("English button clicked.")
        time.sleep(5)
        return True
    print("English button not visible; continuing.")
    return False


def clean_cin(value):
    value = str(value).strip()
    if value.lower() in ("nan", "none", ""):
        return ""
    if value.endswith(".0"):
        value = value[:-2]
    return value


def save_result(results_df, record):
    results_df = pd.concat([results_df, pd.DataFrame([record])], ignore_index=True)
    results_df.to_excel(OUTPUT_FILE, index=False)
    return results_df


# # def wait_for_completed_download(before_files):
#     """Wait for a new, non-empty download whose size has stabilised."""
#     deadline = time.time() + DOWNLOAD_TIMEOUT
#     while time.time() < deadline:
#         current_files = set(os.listdir(DOWNLOAD_FOLDER))
#         new_names = current_files - before_files
#         partials = [n for n in new_names if n.lower().endswith(".crdownload")]
#         completed = [
#             n for n in new_names
#             if not n.lower().endswith(".crdownload")
#             and os.path.isfile(os.path.join(DOWNLOAD_FOLDER, n))
#         ]
#         if completed and not partials:
#             newest = max(
#                 completed,
#                 key=lambda n: os.path.getmtime(os.path.join(DOWNLOAD_FOLDER, n))
#             )
#             path = os.path.join(DOWNLOAD_FOLDER, newest)
#             try:
#                 size1 = os.path.getsize(path)
#                 time.sleep(2)
#                 size2 = os.path.getsize(path)
#                 if size1 > 0 and size1 == size2:
#                     return path
#             except OSError:
#                 pass
#         time.sleep(1)
#     return None


# # def wait_for_completed_download(before_files):
#     """
#     Detect a new completed download.
#     Checks every 0.5 seconds.
#     Maximum wait: 30 seconds.
#     """

#     deadline = time.time() + 30

#     print("Waiting for Excel download...", flush=True)

#     while time.time() < deadline:

#         try:
#             current_files = set(os.listdir(DOWNLOAD_FOLDER))

#             new_names = current_files - before_files

#             # Check whether Chrome is still downloading
#             partials = [
#                 n for n in new_names
#                 if n.lower().endswith(".crdownload")
#             ]

#             completed = [
#                 n for n in new_names
#                 if not n.lower().endswith((".crdownload", ".tmp"))
#                 and os.path.isfile(
#                     os.path.join(DOWNLOAD_FOLDER, n)
#                 )
#             ]

#             if completed and not partials:

#                 newest = max(
#                     completed,
#                     key=lambda n: os.path.getmtime(
#                         os.path.join(DOWNLOAD_FOLDER, n)
#                     )
#                 )

#                 path = os.path.join(DOWNLOAD_FOLDER, newest)

#                 size1 = os.path.getsize(path)
#                 time.sleep(1)
#                 size2 = os.path.getsize(path)

#                 if size1 > 0 and size1 == size2:

#                     print("Download detected:", path)
#                     return path

#         except OSError as exc:
#             print("Download checking error:", exc)

#         time.sleep(0.5)

#     print("Download timeout: 30 seconds.")

#     print("New files detected:", new_names if 'new_names' in locals() else [])

#     return None


def wait_for_completed_download(before_state, start_time, timeout=45):
    """
    Detect a new Excel download using file timestamps.
    Waits for the file to finish downloading and stabilise.
    """

    print("Monitoring Downloads folder...", flush=True)

    deadline = time.time() + timeout
    excel_extensions = (".xlsx", ".xls", ".xlsm", ".csv", ".zip")

    while time.time() < deadline:

        try:
            current_files = os.listdir(DOWNLOAD_FOLDER)

            # Detect new or recently modified files
            candidates = []

            for filename in current_files:

                path = os.path.join(DOWNLOAD_FOLDER, filename)

                if not os.path.isfile(path):
                    continue

                if filename.lower().endswith(".crdownload"):
                    continue

                if not filename.lower().endswith(excel_extensions):
                    continue

                modified = os.path.getmtime(path)
                old_modified = before_state.get(filename, 0)

                # New file OR an existing file modified after export
                if modified >= start_time and modified > old_modified:
                    candidates.append(path)

            if candidates:

                newest = max(candidates, key=os.path.getmtime)

                size1 = os.path.getsize(newest)
                time.sleep(1)
                size2 = os.path.getsize(newest)

                if size1 > 0 and size1 == size2:

                    print("Download detected:", newest)
                    return newest

        except OSError as exc:
            print("Download monitoring error:", exc)

        time.sleep(0.5)

    print("Download timeout reached.")
    print("Current folder contents:", os.listdir(DOWNLOAD_FOLDER))

    return None


# def unique_destination(cin, source_path):
    ext = os.path.splitext(source_path)[1] or ".xlsx"
    candidate = os.path.join(DOWNLOAD_FOLDER, f"{cin}{ext}")
    number = 2
    while os.path.exists(candidate):
        candidate = os.path.join(DOWNLOAD_FOLDER, f"{cin}_{number}{ext}")
        number += 1
    return candidate


def require_images():
    required = [
        ENGLISH_IMAGE,
        MCA_SERVICES_IMAGE,
        SEARCH_ICON_IMAGE,
        CIN_HEADING_IMAGE,
        EXPORT_BUTTON_IMAGE,
        EXPORT_ALL_IMAGE,
    ]
    missing = [name for name in required if not os.path.isfile(name)]
    if missing:
        raise FileNotFoundError(
            "Missing image file(s) in the script's working folder: " + ", ".join(missing)
        )


# ===================== START =====================
print("MCA automation starting.")
print("Keep Chrome visible and do not change zoom/window size while running.")

if not os.path.isfile(INPUT_FILE):
    raise FileNotFoundError(f"Input Excel file not found: {INPUT_FILE}")

companies = pd.read_excel(INPUT_FILE, dtype={"CIN": str})
required_cols = ["CIN", "COMPANY NAME"]
missing_cols = [c for c in required_cols if c not in companies.columns]
if missing_cols:
    raise ValueError(f"Missing Excel column(s): {missing_cols}")
companies = companies.dropna(subset=["CIN"]).reset_index(drop=True)
if companies.empty:
    raise ValueError("No CIN records found in the Excel file.")

os.makedirs(DOWNLOAD_FOLDER, exist_ok=True)
require_images()

log_columns = [
    "CIN", "COMPANY NAME", "Search Method", "Search Status",
    "Retrieved Details", "Error/Remarks", "Download File"
]
if os.path.exists(OUTPUT_FILE):
    log_df = pd.read_excel(OUTPUT_FILE, dtype=str)
    for col in log_columns:
        if col not in log_df.columns:
            log_df[col] = ""
    log_df = log_df[log_columns]
else:
    log_df = pd.DataFrame(columns=log_columns)
    log_df.to_excel(OUTPUT_FILE, index=False)

print(f"Loaded {len(companies)} company row(s).")
print(f"Download folder: {DOWNLOAD_FOLDER}")

# Open MCA in Chrome, as in your current script.
subprocess.Popen(["start", "chrome", "https://www.mca.gov.in/"], shell=True)
print("Chrome opened. Waiting for MCA to load...")
time.sleep(15)
click_english_if_visible()

pyautogui.click(LOGIN_REGISTER_X, LOGIN_REGISTER_Y)
print("Login/Register clicked. Log in manually in Chrome.")
time.sleep(5)
click_english_if_visible()
input("After you have logged in successfully, return here and press ENTER...")

# Locate and click MCA Services
print("Looking for MCA Services...")
input("Make sure the MCA homepage is visible, then press ENTER...")


button = None

# Try first MCA Services image
try:
    button = pyautogui.locateOnScreen(
        MCA_SERVICES_IMAGE,
        confidence=0.65
    )
except pyautogui.ImageNotFoundException:
    print("First MCA Services image not detected.")

# Try second image if the first fails
if not button:
    try:
        button = pyautogui.locateOnScreen(
            MCA_SERVICES_EXPORT_IMAGE,
            confidence=0.65
        )
    except pyautogui.ImageNotFoundException:
        print("Second MCA Services image not detected.")

if button:
    print("MCA Services detected:", button)
    pyautogui.click(pyautogui.center(button))
    time.sleep(5)

else:
    print("MCA Services image not detected.")
    raise SystemExit("Stopped safely. No click was attempted.")

time.sleep(7)
input(
    "Make sure the MCA Master Data Services V3 SEARCH page is visible "
    "and the search bar is at the expected position. Press ENTER to begin..."
)

# Process companies sequentially.
for idx, row in companies.iterrows():
    cin = clean_cin(row["CIN"])
    company_name = str(row["COMPANY NAME"]).strip()
    if not cin:
        continue

    print("\n" + "=" * 58)
    print(f"Company {idx + 1}/{len(companies)}: {company_name}")
    print(f"CIN: {cin}")

    record = {
        "CIN": cin,
        "COMPANY NAME": company_name,
        # "Search Method": "PyAutoGUI",
        "Search Method": "Company Name",
        "Search Status": "Started",
        "Retrieved Details": "",
        "Error/Remarks": "",
        "Download File": "",
    }

    # # Search the current CIN.
    # pyautogui.click(SEARCH_X, SEARCH_Y)
    # time.sleep(1)
    # pyautogui.hotkey("ctrl", "a")
    # pyautogui.press("backspace")
    # time.sleep(1)
    # pyautogui.write(cin, interval=0.1)
    # time.sleep(1)
        # Search using the Company Name from Excel.
    pyautogui.click(SEARCH_X, SEARCH_Y)
    time.sleep(1)

    pyautogui.hotkey("ctrl", "a")
    pyautogui.press("backspace")
    time.sleep(1)

    pyautogui.write(company_name, interval=0.1)
    time.sleep(1)

    print("Searching MCA using Company Name:", company_name)
    if not click_image(SEARCH_ICON_IMAGE, "Search icon", confidence=0.8, wait=PAGE_WAIT):
            record["Search Status"] = "Failed"
            record["Error/Remarks"] = "Search icon not detected."
            log_df = save_result(log_df, record)
            break

    # pyautogui.screenshot().save(f"mca_search_result_{idx + 1}.png")
    input(
        "If a CAPTCHA appears, complete it manually. Verify that the correct "
        "company result is visible, then press ENTER to continue..."
    )

    # Locate the stable heading and calculate the link location.
    
    # Locate the CIN column heading

  
    # Locate the CIN column heading
    print("Looking for CIN column heading...")

    heading = locate_image(CIN_HEADING_IMAGE, confidence=0.6)
    print("CIN heading match:", heading)

    if not heading:
        print("CIN heading image not detected.")
        print(f"Skipping company: {cin}")

        record["Search Status"] = "Failed"
        record["Error/Remarks"] = (
            "CIN column heading not detected. Company skipped."
        )

        log_df = save_result(log_df, record)

        continue


    # Calculate the CIN link position below the heading
    cin_x = heading.left + heading.width // 2 + CIN_X_OFFSET
    cin_y = heading.top + heading.height + CIN_Y_OFFSET

    print(f"Calculated CIN link position: ({cin_x}, {cin_y})")

    pyautogui.moveTo(cin_x, cin_y, duration=0.5)
    pyautogui.click()
    time.sleep(PAGE_WAIT)
    time.sleep(5)


    # Open Export dropdowns
    print("Looking for the main Export button...")

    if not click_image(
        EXPORT_BUTTON_IMAGE,
        "Export menu",
        confidence=0.7,
        wait=2
    ):
        record["Search Status"] = "Failed"
        record["Error/Remarks"] = "Export menu not detected."
        log_df = save_result(log_df, record)
        break

    # Verify that the dropdown has opened
    time.sleep(2)
    # pyautogui.screenshot().save(
    #     f"mca_export_dropdown_{idx + 1}.png"
    # )

    print("Looking for Export All Tabs option...")

    
    export_option = None


    # ============================================================
    # EXPORT ALL TABS - FULL SCREEN DETECTION   
    # ============================================================

    print("Waiting for Export dropdown...")
    time.sleep(3)

    # Capture the actual screen after clicking Export
    pyautogui.screenshot().save(
        "mca_export_dropdown_debug.png"
    )

    print("Screenshot saved: mca_export_dropdown_debug.png")
    print("Searching for:", EXPORT_ALL_IMAGE)
    print("Image exists:", os.path.isfile(EXPORT_ALL_IMAGE))
    print("Screen resolution:", pyautogui.size())

    export_option = None

    for attempt in range(1, 11):

        print(f"Export detection attempt {attempt}/10")

        try:
            export_option = pyautogui.locateOnScreen(
                EXPORT_ALL_IMAGE,
                confidence=0.65
            )

        except Exception as exc:
            print("Detection error:", exc)
            export_option = None

        if export_option is not None:
            print("Export All Tabs FOUND!")
            print("Detected position:", export_option)
            break

        time.sleep(1)

    if export_option is None:

        print("Export All Tabs NOT FOUND.")

        pyautogui.screenshot().save(
            "mca_export_not_found.png"
        )

        record["Search Status"] = "Failed"
        record["Error/Remarks"] = (
            "Export All Tabs image not detected on full screen."
        )

        log_df = save_result(log_df, record)

        input(
            "Check mca_export_dropdown_debug.png "
            "and mca_export_not_found.png. "
            "Press ENTER to stop."
        )

        break

    # # Click detected option
    # pyautogui.click(pyautogui.center(export_option))

    # print("Export All Tabs clicked successfully.")

    # time.sleep(5)

    # # # Search only where the dropdown appears in your screenshot.
    # # # Keep Chrome at the same size and zoom.
    # # dropdown_region = (800, 450, 300, 250)

    # # for attempt in range(20):
    # #     try:
    # #         export_option = pyautogui.locateOnScreen(
    # #             EXPORT_ALL_IMAGE,
    # #             confidence=0.80,
    # #             region=dropdown_region
    # #         )
    # #     except Exception:
    # #         export_option = None

    # #     if export_option is not None:
    # #         print(f"Export option candidate: {export_option}")

    # #         # Require the detected option to be in the expected area.
    # #         if (
    # #             export_option.top >= 450
    # #             and export_option.top < 700
    # #         ):
    # #             break

    # #         print("Match outside expected area; ignoring it.")
    # #         export_option = None

    # #     time.sleep(1)

    # # if export_option is None:
    # #     print("Export option not reliably detected.")
    # #     # pyautogui.screenshot().save(
    # #     #     f"mca_export_dropdown_not_found_{idx + 1}.png"
    # #     # )
    # #     record["Search Status"] = "Failed"
    # #     record["Error/Remarks"] = (
    # #         "Export option not detected in expected dropdown region."
    # #     )
    # #     log_df = save_result(log_df, record)
    # #     break

    # # Record existing downloads BEFORE clicking the option
    # before_files = set(os.listdir(DOWNLOAD_FOLDER))

    # # Click the option only once
    # pyautogui.click(pyautogui.center(export_option))
    # print("Export All Tabs clicked.")

    # time.sleep(3)


    # downloaded = wait_for_completed_download(before_files)
    # if not downloaded:
    #     record["Search Status"] = "Download not verified"
    #     record["Error/Remarks"] = f"No new completed download detected within {DOWNLOAD_TIMEOUT} seconds."
    #     log_df = save_result(log_df, record)
    #     # pyautogui.screenshot().save(f"mca_download_not_found_{idx + 1}.png")
    #     input(
    #         "Download was not detected. Check Chrome/Downloads. Press ENTER to "
    #         "try returning to the previous page, or Ctrl+C to stop..."
    #     )
    #     pyautogui.hotkey("alt", "left")
    #     time.sleep(PAGE_WAIT)
    #     # Do not blindly continue if we cannot verify the search page.
    #     if not locate_image(CIN_HEADING_IMAGE, 0.8):
    #         print("Search results page not verified; stopping.")
    #         break
    #     continue

    # destination = unique_destination(cin, downloaded)
    # try:
    #     os.rename(downloaded, destination)
    # except OSError as exc:
    #     record["Search Status"] = "Downloaded, rename failed"
    #     record["Download File"] = downloaded
    #     record["Error/Remarks"] = str(exc)
    #     log_df = save_result(log_df, record)
    #     print("Download completed but rename failed; stopping to avoid confusion.")
    #     break

    # print(f"Download verified and renamed: {destination}")
    # record["Search Status"] = "Downloaded"
    # record["Retrieved Details"] = "Export All Tabs (Excel)"
    # record["Download File"] = destination
    # log_df = save_result(log_df, record)

 
    # ============================================================
    # EXPORT, DOWNLOAD AND RENAME
    # ============================================================

    print("Preparing to download company file...")

    # STEP 1: Record existing files BEFORE clicking Export
    before_state = {}

    for filename in os.listdir(DOWNLOAD_FOLDER):

        filepath = os.path.join(DOWNLOAD_FOLDER, filename)

        if os.path.isfile(filepath):
            before_state[filename] = os.path.getmtime(filepath)

    # STEP 2: Record export start time
    export_start_time = time.time()

    # STEP 3: Click Export All Tabs ONLY ONCE
    pyautogui.click(pyautogui.center(export_option))

    print("Export All Tabs clicked successfully.")
    print("Waiting for Excel download...")

    # STEP 4: Detect completed download
    downloaded = wait_for_completed_download(
        before_state,
        export_start_time,
        timeout=45
    )

    if not downloaded:

        record["Search Status"] = "Download Failed"
        record["Error/Remarks"] = (
            "No new Excel file detected in Downloads folder."
        )

        log_df = save_result(log_df, record)

        print("Download not detected.")
        print("Check Chrome Downloads using Ctrl+J.")

        pyautogui.screenshot().save(
            f"mca_download_failed_{idx + 1}.png"
        )

        input("Check the download status and press ENTER to stop.")

        break

    # # STEP 5: Rename file using COMPANY NAME
    # extension = os.path.splitext(downloaded)[1] or ".xlsx"

    # safe_name = "".join(
    #     c for c in company_name
    #     if c not in '<>:"/\\|?*'
    # ).strip().rstrip(".")

    # destination = os.path.join(
    #     DOWNLOAD_FOLDER,
    #     safe_name + extension
    # )

    # # Avoid overwriting an existing company file
    # counter = 2

    # while os.path.exists(destination):

    #     destination = os.path.join(
    #         DOWNLOAD_FOLDER,
    #         f"{safe_name}_{counter}{extension}"
    #     )

    #     counter += 1

    # # STEP 6: Rename downloaded file
    # try:

    #     os.rename(downloaded, destination)

    # except OSError as exc:

    #     record["Search Status"] = "Downloaded, rename failed"
    #     record["Download File"] = downloaded
    #     record["Error/Remarks"] = str(exc)

    #     log_df = save_result(log_df, record)

    #     print("File rename failed:", exc)

    #     break

    # # STEP 7: Save result in output Excel
    # print("Download completed successfully:", destination)

    # record["Search Status"] = "Downloaded"
    # record["Retrieved Details"] = "Export All Tabs (Excel)"
    # record["Download File"] = destination

    # log_df = save_result(log_df, record)s

    # STEP 5: Prepare the company name for the filename
    extension = os.path.splitext(downloaded)[1] or ".xlsx"

    # Get the company name from the current Excel row
    safe_name = str(company_name).strip()

    # Remove characters not allowed in Windows filenames
    safe_name = "".join(
        c for c in safe_name
        if c not in '<>:"/\\|?*'
    ).strip().rstrip(".")

    if not safe_name or safe_name.lower() == "nan":
        safe_name = cin

    print("Company name for renaming:", safe_name)
    print("Original downloaded file:", downloaded)

    # STEP 6: Create the destination filename
    destination = os.path.join(
        DOWNLOAD_FOLDER,
        safe_name + extension
    )

    # Avoid overwriting an existing file
    counter = 2

    while os.path.exists(destination):
        destination = os.path.join(
            DOWNLOAD_FOLDER,
            f"{safe_name}_{counter}{extension}"
        )
        counter += 1

    # STEP 7: Rename the downloaded file
    try:
        os.rename(downloaded, destination)

        print("FILE RENAMED SUCCESSFULLY!")
        print("New filename:", os.path.basename(destination))
        print("Saved location:", destination)

    except OSError as exc:
        record["Search Status"] = "Downloaded, rename failed"
        record["Download File"] = downloaded
        record["Error/Remarks"] = str(exc)

        log_df = save_result(log_df, record)

        print("File rename failed:", exc)
        break

    # STEP 8: Save result in output Excel
    record["Search Status"] = "Downloaded"
    record["Retrieved Details"] = "Export All Tabs (Excel)"
    record["Download File"] = destination

    log_df = save_result(log_df, record)

    # print("Company download completed:", safe_name)

    print("Company download completed:", company_name)

    # ============================================================
    # DOWNLOAD SECTION COMPLETED
    # Continue with existing MCA navigation code below
    # ============================================================

        
   
    # Return to MCA Services after downloading the company file.
    print("Returning to MCA Services...")

    pyautogui.press("esc")
    time.sleep(2)

    print("Searching for MCA Services in navigation bar...")

    print("Searching for MCA Services...")

    mca_match = None

    # Try the first reference image
    try:
        mca_match = pyautogui.locateOnScreen(
            MCA_SERVICES_IMAGE,
            confidence=0.65
        )
    except Exception as exc:
        print(f"First image detection error: {exc}")

    # Try the second reference image if the first fails
    if not mca_match:
        print("First image not detected. Trying export image...")

        try:
            mca_match = pyautogui.locateOnScreen(
                MCA_SERVICES_EXPORT_IMAGE,
                confidence=0.65
            )
        except Exception as exc:
            print(f"Second image detection error: {exc}")

    # Click if either image is detected
    if mca_match:
        print(f"MCA Services detected: {mca_match}")
        pyautogui.click(pyautogui.center(mca_match))
        time.sleep(5)
        print("MCA Services clicked successfully.")

    else:
        print("Neither MCA Services image was detected.")
        record["Search Status"] = "Failed"
        record["Error/Remarks"] = (
            "MCA Services not detected using either image."
        )
        log_df = save_result(log_df, record)
        break

    print(f"Completed {cin}.")
