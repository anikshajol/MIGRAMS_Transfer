from datetime import datetime
import glob
import os
import re
import shutil
import time
import pandas as pd
from playwright.sync_api import sync_playwright

EXCEL_FILE = "passports.xlsx"
OUTPUT_FOLDER = r"C:\MIGRAMS_Auto\Assign_Transfer_Slips"
WINDOWS_DOWNLOADS = os.path.expanduser(r"~\Downloads")
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

ASSIGN_URL = "https://migrams.fwcms.com.my/ram/transfer-worker"
NEW_ASSIGN_URL = "https://migrams.fwcms.com.my/ram/transfer-worker/new"
DATE_TO = datetime.now().strftime("%d/%m/%Y")

df = pd.read_excel(EXCEL_FILE, dtype=str)
for col in ["Passport No", "Recruitment Agent", "Status"]:
    if col not in df.columns:
        df[col] = ""


def close_any_modal(page):
    targets = [page] + list(page.frames)
    for target in targets:
        try:
            btns = target.locator(
                ".modal.in button.close, .modal.show button.close, "
                "[role='dialog'] button:has-text('×'), [role='dialog'] button:has-text('Close'), "
                "[role='dialog'] button:has-text('OK')"
            )
            for i in range(btns.count()):
                b = btns.nth(i)
                if b.is_visible():
                    try:
                        b.click(force=True, timeout=1000)
                        page.wait_for_timeout(200)
                    except Exception:
                        pass
            target.evaluate("""
                () => {
                    document.querySelectorAll(".modal.in, .modal.show, .modal[style*='display: block'], #rptDialog, [role='dialog']").forEach(d => {
                        d.classList.remove("in", "show");
                        d.style.display = "none";
                        d.setAttribute("aria-hidden", "true");
                    });
                    document.querySelectorAll(".modal-backdrop").forEach(el => el.remove());
                    document.body.classList.remove("modal-open");
                }
            """)
        except Exception:
            pass


def handle_error_popup(page):
    try:
        err = page.locator(
            ".modal:has-text('Unable to process'), [role='dialog']:has-text('Unable to process'), "
            "div:has-text('Unable to process your request')"
        ).first
        if err.count() > 0 and err.is_visible():
            print("    [!] ERROR পপ-আপ এসেছে, বন্ধ করা হচ্ছে...")
            close_any_modal(page)
            page.wait_for_timeout(400)
            return True
    except Exception:
        pass
    return False


def click_visible_button(page, labels, timeout_sec=12):
    """পেজ বা যেকোনো frame-এ শুধুমাত্র স্ক্রিনে দৃশ্যমান (visible) বাটন খুঁজে ক্লিক করবে।"""
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        targets = [page] + list(page.frames)
        for label in labels:
            for target in targets:
                try:
                    loc = target.locator(
                        f"button:has-text('{label}'), a:has-text('{label}'), "
                        f"input[type='button'][value*='{label}' i], input[type='submit'][value*='{label}' i], "
                        f"[role='button']:has-text('{label}')"
                    )
                    for i in range(loc.count()):
                        btn = loc.nth(i)
                        if btn.is_visible():
                            try:
                                btn.scroll_into_view_if_needed(timeout=1000)
                                btn.click(force=True, timeout=2500)
                                page.wait_for_timeout(700)
                                return True
                            except Exception:
                                pass
                except Exception:
                    pass
        page.wait_for_timeout(400)
    return False


def go_to_new_assign(page):
    close_any_modal(page)
    page.goto(ASSIGN_URL, wait_until="domcontentloaded", timeout=30000)
    page.wait_for_timeout(1000)
    create_btn = page.locator(
        "a:has-text('Create Transfer Worker'), button:has-text('Create Transfer Worker')"
    ).first
    if create_btn.count() > 0 and create_btn.is_visible():
        create_btn.click(force=True)
        page.wait_for_url("**/transfer-worker/new**", timeout=15000)
    else:
        page.goto(NEW_ASSIGN_URL, wait_until="domcontentloaded", timeout=30000)
    page.wait_for_timeout(1000)


def select_agent_autocomplete(page, agent_name):
    agent_name = (agent_name or "").strip()
    if not agent_name or agent_name.lower() == "nan":
        return False

    box = page.locator(
        "div.panel:has-text('Select Recruitment Agent') input[type='text'], "
        "div:has-text('Select Recruitment Agent') >> input:not([placeholder='dd/MM/yyyy']):visible"
    ).first

    if box.count() == 0:
        box = page.locator(
            "input:not([placeholder='dd/MM/yyyy']):not([name*='passport' i]):not([id*='passport' i]):visible"
        ).first

    box.scroll_into_view_if_needed(timeout=2000)
    box.click(force=True)
    page.wait_for_timeout(200)
    box.press("Control+a")
    box.press("Backspace")

    search_text = agent_name[:-1] if len(agent_name) > 5 else agent_name
    box.type(search_text, delay=40)
    page.wait_for_timeout(900)

    opt = page.locator(
        f"ul li:visible:has-text('{agent_name}'), "
        f"div[role='option']:visible:has-text('{agent_name}'), "
        f".ui-menu-item:visible:has-text('{agent_name}'), "
        f".autocomplete-suggestion:visible:has-text('{agent_name}'), "
        f".dropdown-menu a:visible:has-text('{agent_name}'), "
        f".tt-suggestion:visible:has-text('{agent_name}')"
    ).first

    if opt.count() > 0:
        opt.click(force=True)
        page.wait_for_timeout(400)
        return True

    page.keyboard.press("ArrowDown")
    page.wait_for_timeout(200)
    page.keyboard.press("Enter")
    page.wait_for_timeout(400)
    return True


def check_worker_checkbox(page, passport_no):
    row = page.locator(f"table tbody tr:has-text('{passport_no}')").first
    if row.count() == 0:
        return False

    chk = row.locator("td input[type='checkbox']").first
    if chk.count() == 0:
        return False

    chk.scroll_into_view_if_needed(timeout=2000)
    if not chk.is_checked():
        try:
            box = chk.bounding_box()
            if box:
                page.mouse.move(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2, steps=4)
                page.mouse.click(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2)
                page.wait_for_timeout(300)
        except Exception:
            pass

    if not chk.is_checked():
        chk.click(force=True)
        page.wait_for_timeout(300)

    if not chk.is_checked():
        chk.evaluate("""
            el => {
                el.checked = true;
                el.dispatchEvent(new MouseEvent('click', { bubbles: true }));
                el.dispatchEvent(new Event('change', { bubbles: true }));
            }
        """)
        page.wait_for_timeout(300)

    return chk.is_checked()


def is_eligible_on_confirm_page(page, passport_no):
    page.wait_for_timeout(1000)
    body_text = (page.locator("body").inner_text() or "").lower()

    m_elig = re.search(r"total\s+no\.\s+of\s+eligible\s+workers\s*[:\s]*(\d+)", body_text)
    if m_elig:
        return int(m_elig.group(1)) > 0

    m_non = re.search(r"total\s+no\.\s+of\s+non-eligible\s+workers\s*[:\s]*(\d+)", body_text)
    if m_non and int(m_non.group(1)) > 0:
        return False

    if "list of non-eligible workers" in body_text:
        elig_part, non_elig_part = body_text.split("list of non-eligible workers", 1)
        if passport_no.lower() in non_elig_part and "no record found" not in non_elig_part:
            return False
        if passport_no.lower() in elig_part:
            return True

    return True


def click_pdf_download_button(page):
    targets = [page] + list(page.frames)
    for target in targets:
        try:
            # ১. Shadow DOM থেকে শুধু আসল Download (#save) বাটন খুঁজে ক্লিক (Drive বাটন সম্পূর্ণ বাদ)
            clicked = target.evaluate("""
                () => {
                    function findTrueDownload(root) {
                        if (!root) return null;
                        const candidates = root.querySelectorAll("cr-icon-button, button");
                        for (const el of candidates) {
                            if (el.disabled) continue;
                            const id = (el.id || '').toLowerCase();
                            const label = (el.getAttribute('aria-label') || el.getAttribute('title') || '').toLowerCase();
                            // Drive ও Print বাটন বাদ দেওয়া
                            if (id.includes('drive') || label.includes('drive') || id.includes('print')) continue;
                            // আসল Download বাটন
                            if (id === 'save' || id === 'download' || label === 'download' || label === 'save') {
                                return el;
                            }
                        }
                        for (const child of root.querySelectorAll("*")) {
                            if (child.shadowRoot) {
                                const found = findTrueDownload(child.shadowRoot);
                                if (found) return found;
                            }
                        }
                        return null;
                    }
                    const btn = findTrueDownload(document);
                    if (btn) {
                        btn.scrollIntoView({ block: 'center' });
                        btn.click();
                        return true;
                    }
                    return false;
                }
            """)
            if clicked:
                return True
        except Exception:
            pass

        try:
            # ২. ফলব্যাক: সরাসরি cr-icon-button#save ক্লিক
            btn = target.locator("cr-icon-button#save").last
            if btn.count() > 0:
                btn.scroll_into_view_if_needed(timeout=1500)
                btn.click(force=True, timeout=3000)
                return True
        except Exception:
            pass

    return False


def wait_for_downloaded_pdf(after_ts, timeout_sec=18):
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        temp_files = glob.glob(os.path.join(WINDOWS_DOWNLOADS, "*.crdownload")) + glob.glob(
            os.path.join(WINDOWS_DOWNLOADS, "*.tmp")
        )
        pdfs = [
            f for f in glob.glob(os.path.join(WINDOWS_DOWNLOADS, "*.pdf"))
            if os.path.getmtime(f) >= after_ts - 1
        ]
        if pdfs and not temp_files:
            pdfs.sort(key=os.path.getmtime, reverse=True)
            return pdfs[0]
        time.sleep(0.5)
    return None


with sync_playwright() as p:
    browser = p.chromium.connect_over_cdp("http://localhost:9222")
    context = browser.contexts[0]
    page = context.pages[0]

    for idx, row in df.iterrows():
        passport_no = str(row.get("Passport No", "")).strip()
        agent_name = str(row.get("Recruitment Agent", "")).strip()
        status = str(row.get("Status", "")).strip().upper()

        # শুধুমাত্র DONE (বা আগের TRANSFERRED) থাকলে স্কিপ করবে; বাকি সব আবার চেষ্টা করবে
        if not passport_no or passport_no.lower() == "nan" or status in ("DONE", "TRANSFERRED"):
            continue

        print(f"\n[{idx+1}] শুরু হচ্ছে: {passport_no} -> {agent_name}")

        try:
            # ১. Create Transfer Worker -> /ram/transfer-worker/new
            go_to_new_assign(page)
            print("    -> Step 1: /transfer-worker/new পেজ খোলা হয়েছে")

            # ২. Recruitment Agent অটোকমপ্লিট সিলেক্ট
            select_agent_autocomplete(page, agent_name)
            print(f"    -> Step 2: Agent সিলেক্ট করা হয়েছে ({agent_name})")

            # ৩. Registration Date To ও Passport No. দিয়ে Search
            date_inputs = page.locator("input[placeholder='dd/MM/yyyy']")
            if date_inputs.count() >= 2:
                date_to = date_inputs.nth(1)
                date_to.click(force=True)
                date_to.press("Control+a")
                date_to.type(DATE_TO, delay=30)

            pp_input = page.locator("input[placeholder*='Passport' i], input[name*='passport' i]").first
            pp_input.click(force=True)
            pp_input.press("Control+a")
            pp_input.fill(passport_no)

            page.get_by_role("button", name="Search").first.click(force=True)
            page.wait_for_timeout(1800)
            print("    -> Step 3: Search করা হয়েছে")

            if handle_error_popup(page):
                df.at[idx, "Status"] = "RETRY"
                df.to_excel(EXCEL_FILE, index=False)
                continue

            # ৪. রেজাল্ট রো না পেলে NOT ELIGIBLE
            if page.locator(f"table tbody tr:has-text('{passport_no}')").count() == 0:
                print(f"    -> [SKIP] Data Not Found / NOT ELIGIBLE: {passport_no}")
                df.at[idx, "Status"] = "NOT ELIGIBLE"
                df.to_excel(EXCEL_FILE, index=False)
                continue

            # ৫. চেকবক্সে টিক দিয়ে Submit
            if not check_worker_checkbox(page, passport_no):
                raise RuntimeError("Worker চেকবক্স টিক করা যায়নি")
            print("    -> Step 4: Checkbox টিক করা হয়েছে")

            page.get_by_role("button", name="Submit").first.click(force=True)
            page.wait_for_url("**/confirm-transfer**", timeout=15000)
            page.wait_for_load_state("domcontentloaded")
            print("    -> Step 5: confirm-transfer পেজে এসেছে")

            if handle_error_popup(page):
                df.at[idx, "Status"] = "RETRY"
                df.to_excel(EXCEL_FILE, index=False)
                continue

            # ৬. Eligible চেক করা
            if not is_eligible_on_confirm_page(page, passport_no):
                print(f"    -> [SKIP] NOT ELIGIBLE (Non-Eligible লিস্টে আছে): {passport_no}")
                df.at[idx, "Status"] = "NOT ELIGIBLE"
                df.to_excel(EXCEL_FILE, index=False)
                continue

            # ৭. Confirm -> Yes -> OK (শুধু visible বাটন)
            if not click_visible_button(page, ["Confirm"], timeout_sec=12):
                raise RuntimeError("Confirm বাটন খুঁজে পাওয়া যায়নি")
            print("    -> Step 6: Confirm ক্লিক হয়েছে")

            if handle_error_popup(page):
                df.at[idx, "Status"] = "RETRY"
                df.to_excel(EXCEL_FILE, index=False)
                continue

            if not click_visible_button(page, ["Yes"], timeout_sec=12):
                raise RuntimeError("Yes বাটন খুঁজে পাওয়া যায়নি")
            print("    -> Step 7: Yes ক্লিক হয়েছে")

            if handle_error_popup(page):
                df.at[idx, "Status"] = "RETRY"
                df.to_excel(EXCEL_FILE, index=False)
                continue

            if not click_visible_button(page, ["OK"], timeout_sec=15):
                raise RuntimeError("OK বাটন খুঁজে পাওয়া যায়নি")
            print("    -> Step 8: OK ক্লিক হয়েছে")
            page.wait_for_timeout(1200)

            # ৮. Generate Transfer Worker Slip ডাউনলোড
            before_ids = set(id(pg) for pg in context.pages)
            start_ts = time.time()

            if not click_visible_button(page, ["Generate Transfer Worker Slip"], timeout_sec=15):
                raise RuntimeError("Generate Transfer Worker Slip বাটন খুঁজে পাওয়া যায়নি")
            page.wait_for_timeout(3800)
            print("    -> Step 9: Generate Transfer Worker Slip খোলা হয়েছে")

            save_path = os.path.join(OUTPUT_FOLDER, f"{passport_no}.pdf")
            downloaded_ok = False

            all_pages = [pg for pg in context.pages if id(pg) not in before_ids] + [page]
            for pg in all_pages:
                try:
                    with pg.expect_download(timeout=6000) as dl_info:
                        if not click_pdf_download_button(pg):
                            raise RuntimeError("Download বাটন পাওয়া যায়নি")
                    dl_info.value.save_as(save_path)
                    downloaded_ok = True
                    break
                except Exception:
                    continue

            if not downloaded_ok:
                for pg in all_pages:
                    if click_pdf_download_button(pg):
                        break
                latest_pdf = wait_for_downloaded_pdf(start_ts, timeout_sec=18)
                if latest_pdf and os.path.getsize(latest_pdf) > 5000:
                    shutil.move(latest_pdf, save_path)
                    downloaded_ok = True

            for pg in list(context.pages):
                if id(pg) not in before_ids and pg != page:
                    try:
                        pg.close()
                    except Exception:
                        pass

            if not downloaded_ok or not os.path.exists(save_path) or os.path.getsize(save_path) < 5000:
                raise RuntimeError("Slip PDF ডাউনলোড করা যায়নি")

            print(f"    -> [DONE] সেভ হয়েছে: {save_path}")
            df.at[idx, "Status"] = "DONE"
            df.to_excel(EXCEL_FILE, index=False)

        except Exception as e:
            print(f"    -> [ERROR] ({passport_no}): {e}")
            close_any_modal(page)
            df.at[idx, "Status"] = "ERROR"
            df.to_excel(EXCEL_FILE, index=False)

print("\nসব Assign Transfer Worker ও Slip ডাউনলোড শেষ!")
