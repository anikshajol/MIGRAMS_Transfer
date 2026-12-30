from datetime import datetime
import glob
import os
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
DATE_FROM = ""  # প্রয়োজন হলে "dd/MM/yyyy" দিন
DATE_TO = datetime.now().strftime("%d/%m/%Y")

df = pd.read_excel(EXCEL_FILE, dtype=str)
for col in ["Passport No", "Recruitment Agent", "Status"]:
    if col not in df.columns:
        df[col] = ""


def set_date_input(locator, date_str):
    locator.click(force=True)
    locator.press("Control+a")
    locator.press("Backspace")
    locator.type(date_str, delay=35)


def close_any_modal(page):
    targets = [page] + list(page.frames)
    for target in targets:
        try:
            close_triggers = target.locator(
                ".modal.in button.close, .modal.show button.close, .modal .close, "
                "[role='dialog'] button:has-text('×'), [role='dialog'] button:has-text('Close'), "
                "[role='dialog'] button:has-text('OK'), .sweet-alert button.confirm, .swal2-confirm"
            )
            for i in range(close_triggers.count()):
                btn = close_triggers.nth(i)
                if btn.is_visible():
                    try:
                        btn.click(force=True, timeout=1200)
                        page.wait_for_timeout(250)
                    except Exception:
                        pass

            target.evaluate("""
                () => {
                    document.querySelectorAll(".modal.in, .modal.show, .modal[style*='display: block'], #rptDialog, [role='dialog']").forEach(dlg => {
                        dlg.classList.remove("in", "show");
                        dlg.style.display = "none";
                        dlg.setAttribute("aria-hidden", "true");
                    });
                    document.querySelectorAll(".modal-backdrop").forEach(el => el.remove());
                    document.body.classList.remove("modal-open");
                }
            """)
        except Exception:
            pass


def handle_error_popup(page):
    try:
        err_box = page.locator(
            ".modal:has-text('Unable to process'), [role='dialog']:has-text('Unable to process'), "
            "div:has-text('Unable to process your request')"
        ).first
        if err_box.count() > 0 and err_box.is_visible():
            print("    -> ERROR পপ-আপ এসেছে, অটো বন্ধ করা হচ্ছে...")
            close_any_modal(page)
            page.wait_for_timeout(400)
            return True
    except Exception:
        pass
    return False


def is_not_eligible_on_confirm_page(page, passport_no):
    """confirm-transfer পেজে Non-Eligible টেবিলে পাসপোর্ট থাকলে বা Eligible সংখ্যা 0 হলে True রিটার্ন করবে।"""
    try:
        body_text = (page.locator("body").inner_text() or "").lower()
        if "total no. of eligible workers" in body_text and "total no. of eligible workers\n0" in body_text:
            return True

        non_eligible_section = page.locator(
            "div:has-text('LIST OF NON-ELIGIBLE WORKERS'), section:has-text('LIST OF NON-ELIGIBLE WORKERS')"
        )
        for i in range(non_eligible_section.count()):
            sec_text = (non_eligible_section.nth(i).inner_text() or "").lower()
            if passport_no.lower() in sec_text and "no record found" not in sec_text:
                return True
    except Exception:
        pass
    return False


def go_back_to_new_assign(page):
    close_any_modal(page)
    try:
        page.goto(NEW_ASSIGN_URL, wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(1200)
    except Exception:
        pass


def open_new_assign_page(page):
    if NEW_ASSIGN_URL in page.url:
        return
    if ASSIGN_URL not in page.url:
        page.goto(ASSIGN_URL, wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(1200)

    create_btn = page.locator(
        "a:has-text('Create Transfer Worker'), button:has-text('Create Transfer Worker')"
    ).first
    if create_btn.count() > 0 and create_btn.is_visible():
        create_btn.click(force=True)
        page.wait_for_timeout(1300)
    else:
        page.goto(NEW_ASSIGN_URL, wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(1300)


def select_recruitment_agent(page, agent_name):
    agent_name = (agent_name or "").strip()
    if not agent_name or agent_name.lower() == "nan":
        return False

    queries = [agent_name]
    short_q = " ".join(agent_name.split()[:2])
    if short_q and short_q.lower() != agent_name.lower():
        queries.append(short_q)

    # ১. Select2 ড্রপডাউন হলে (MIGRAMS/FWCMS-এ সবচেয়ে বেশি থাকে)
    s2 = page.locator(".select2-selection:visible, span.select2-selection--single:visible").first
    if s2.count() > 0:
        try:
            s2.click(force=True)
            page.wait_for_timeout(400)
            s2_input = page.locator("input.select2-search__field:visible").first
            if s2_input.count() > 0:
                s2_input.fill(agent_name)
                page.wait_for_timeout(850)
            for q in queries:
                opt = page.locator(f".select2-results__option:visible:has-text('{q}')").first
                if opt.count() > 0:
                    opt.click(force=True)
                    page.wait_for_timeout(400)
                    return True
            page.keyboard.press("Enter")
            page.wait_for_timeout(400)
            return True
        except Exception:
            pass

    # ২. সাধারণ <select> হলে (visible বা hidden সহ)
    select_el = page.locator("select[name*='agent' i], select[id*='agent' i], select").first
    if select_el.count() > 0:
        try:
            options = select_el.locator("option")
            for i in range(options.count()):
                txt = (options.nth(i).inner_text() or "").strip()
                if agent_name.lower() in txt.lower():
                    val = options.nth(i).get_attribute("value")
                    if val is not None:
                        select_el.select_option(value=val, force=True)
                        select_el.evaluate("el => el.dispatchEvent(new Event('change', { bubbles: true }))")
                        page.wait_for_timeout(400)
                        return True
        except Exception:
            pass

    # ৩. কাস্টম সার্চ ইনপুট / combobox / Bootstrap Select হলে
    candidates = [
        page.locator("input[placeholder*='Agent' i]:visible"),
        page.locator("input[name*='agent' i]:visible"),
        page.locator("input[id*='agent' i]:visible"),
        page.locator("button.dropdown-toggle:visible"),
        page.locator("label:has-text('Select Recruitment Agent')").locator("..").locator("input:visible, [role='combobox']:visible, .chosen-single:visible"),
    ]

    target_box = None
    for loc in candidates:
        if loc.count() > 0 and loc.first.is_visible():
            target_box = loc.first
            break

    if target_box is None:
        return False

    target_box.click(force=True)
    page.wait_for_timeout(300)

    search_box = page.locator("input[type='search']:visible, .bs-searchbox input:visible, .chosen-search input:visible").first
    if search_box.count() > 0:
        search_box.fill(agent_name)
    else:
        try:
            target_box.fill(agent_name)
        except Exception:
            page.keyboard.type(agent_name, delay=30)

    page.wait_for_timeout(850)

    for q in queries:
        option = page.locator(
            f"li:visible:has-text('{q}'), div[role='option']:visible:has-text('{q}'), "
            f".ng-option:visible:has-text('{q}'), .select2-results__option:visible:has-text('{q}')"
        ).first
        if option.count() > 0:
            option.click(force=True, timeout=3000)
            page.wait_for_timeout(450)
            return True

    page.keyboard.press("ArrowDown")
    page.wait_for_timeout(200)
    page.keyboard.press("Enter")
    page.wait_for_timeout(400)
    return True


def check_worker_row(page, passport_no):
    row = page.locator(f"table tbody tr:has-text('{passport_no}')").first
    if row.count() == 0:
        return False

    chk = row.locator("td input[type='checkbox']").first
    if chk.count() == 0:
        row.click(force=True)
        return True

    try:
        chk.evaluate("el => { el.disabled = false; el.removeAttribute('disabled'); }")
    except Exception:
        pass

    chk.scroll_into_view_if_needed(timeout=2000)
    page.wait_for_timeout(200)

    try:
        box = chk.bounding_box()
        if box and box["width"] > 0 and box["height"] > 0:
            cx = box["x"] + box["width"] / 2
            cy = box["y"] + box["height"] / 2
            page.mouse.move(cx, cy, steps=4)
            page.mouse.click(cx, cy)
            page.wait_for_timeout(350)
    except Exception:
        pass

    if not chk.is_checked():
        try:
            chk.check(force=True, timeout=2000)
            page.wait_for_timeout(300)
        except Exception:
            pass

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


def click_popup_button(page, labels):
    targets = [page] + list(page.frames)
    for label in labels:
        for target in targets:
            try:
                loc = target.locator(
                    f"button:has-text('{label}'), a:has-text('{label}'), "
                    f"[role='button']:has-text('{label}'), input[value='{label}']"
                )
                for i in range(loc.count()):
                    btn = loc.nth(i)
                    if btn.is_visible():
                        btn.scroll_into_view_if_needed(timeout=1500)
                        btn.click(force=True, timeout=3000)
                        page.wait_for_timeout(700)
                        return True
            except Exception:
                pass
    return False


def click_viewer_download(target_page):
    targets = [target_page] + list(target_page.frames)
    for target in targets:
        try:
            btn = target.locator(
                "cr-icon-button#save[aria-label='Download'], cr-icon-button#save, [iron-icon='cr:download']"
            ).last
            if btn.count() > 0:
                btn.scroll_into_view_if_needed(timeout=2500)
                btn.click(force=True, timeout=4000)
                return True
        except Exception:
            pass

        try:
            clicked = target.evaluate("""
                () => {
                    function findSave(root) {
                        if (!root) return null;
                        const btn = root.querySelector("cr-icon-button#save[aria-label='Download'], cr-icon-button#save");
                        if (btn && !btn.disabled) return btn;
                        for (const el of root.querySelectorAll("*")) {
                            if (el.shadowRoot) {
                                const found = findSave(el.shadowRoot);
                                if (found) return found;
                            }
                        }
                        return null;
                    }
                    const btn = findSave(document);
                    if (btn) {
                        btn.scrollIntoView({block: 'center'});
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
    return False


def get_latest_pdf_in_downloads(after_timestamp, timeout_sec=18):
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        in_progress = glob.glob(os.path.join(WINDOWS_DOWNLOADS, "*.crdownload")) + glob.glob(
            os.path.join(WINDOWS_DOWNLOADS, "*.tmp")
        )
        pdfs = [
            f for f in glob.glob(os.path.join(WINDOWS_DOWNLOADS, "*.pdf"))
            if os.path.getmtime(f) >= after_timestamp - 1
        ]
        if pdfs and not in_progress:
            pdfs.sort(key=os.path.getmtime, reverse=True)
            return pdfs[0]
        time.sleep(0.5)
    return None


def download_slip_pdf(context, main_page, before_page_ids, save_path, start_ts):
    all_pages = [pg for pg in context.pages if id(pg) not in before_page_ids] + [main_page]

    for pg in all_pages:
        try:
            with pg.expect_download(timeout=6000) as dl_info:
                if not click_viewer_download(pg):
                    raise RuntimeError("#save বাটন পাওয়া যায়নি")
            dl = dl_info.value
            dl.save_as(save_path)
            return True
        except Exception:
            continue

    for pg in all_pages:
        if click_viewer_download(pg):
            break

    latest_pdf = get_latest_pdf_in_downloads(start_ts, timeout_sec=18)
    if latest_pdf and os.path.getsize(latest_pdf) > 5000:
        shutil.move(latest_pdf, save_path)
        return True

    return False


with sync_playwright() as p:
    browser = p.chromium.connect_over_cdp("http://localhost:9222")
    context = browser.contexts[0]
    page = context.pages[0]

    for idx, row in df.iterrows():
        passport_no = str(row.get("Passport No", "")).strip()
        agent_name = str(row.get("Recruitment Agent", "")).strip()
        status = str(row.get("Status", "")).strip()

        if not passport_no or passport_no.lower() == "nan" or status in ("TRANSFERRED", "NOT ELIGIBLE"):
            continue

        print(f"[{idx+1}] প্রসেস হচ্ছে: {passport_no} -> Agent: {agent_name} ...")

        try:
            close_any_modal(page)
            open_new_assign_page(page)

            # ১. Recruitment Agent সিলেক্ট
            agent_ok = select_recruitment_agent(page, agent_name)
            if agent_name and not agent_ok:
                print(f"    -> সতর্কতা: Agent সিলেক্ট করা যায়নি ({agent_name})")

            # ২. তারিখ ও Passport No. বসিয়ে Search
            date_inputs = page.locator("input[placeholder='dd/MM/yyyy']")
            if date_inputs.count() >= 2:
                if DATE_FROM.strip():
                    set_date_input(date_inputs.nth(0), DATE_FROM.strip())
                if DATE_TO.strip():
                    set_date_input(date_inputs.nth(1), DATE_TO.strip())

            passport_input = page.locator("input[placeholder*='Passport' i], input[name*='passport' i]").first
            passport_input.click(force=True)
            passport_input.press("Control+a")
            passport_input.fill(passport_no)

            page.get_by_role("button", name="Search").first.click(force=True)
            page.wait_for_timeout(1600)

            if handle_error_popup(page):
                df.at[idx, "Status"] = "RETRY"
                df.to_excel(EXCEL_FILE, index=False)
                go_back_to_new_assign(page)
                continue

            # ৩. সার্চে না পেলে (Data Not Found) NOT ELIGIBLE লিখে পরের পাসপোর্টে যাওয়া
            row_check = page.locator(f"table tbody tr:has-text('{passport_no}')").first
            if row_check.count() == 0:
                print(f" -> Data Not Found / NOT ELIGIBLE: {passport_no}")
                close_any_modal(page)
                df.at[idx, "Status"] = "NOT ELIGIBLE"
                df.to_excel(EXCEL_FILE, index=False)
                go_back_to_new_assign(page)
                continue

            if not check_worker_row(page, passport_no):
                raise RuntimeError("Worker চেকবক্স টিক করা যায়নি")

            page.get_by_role("button", name="Submit").first.click(force=True)
            page.wait_for_timeout(1500)

            if handle_error_popup(page):
                df.at[idx, "Status"] = "RETRY"
                df.to_excel(EXCEL_FILE, index=False)
                go_back_to_new_assign(page)
                continue

            # ৪. confirm-transfer পেজে গিয়ে Non-Eligible হলে NOT ELIGIBLE লিখে ফিরে যাওয়া
            if is_not_eligible_on_confirm_page(page, passport_no):
                print(f" -> NOT ELIGIBLE (Non-Eligible লিস্টে আছে): {passport_no}")
                df.at[idx, "Status"] = "NOT ELIGIBLE"
                df.to_excel(EXCEL_FILE, index=False)
                go_back_to_new_assign(page)
                continue

            # ৫. Confirm -> Yes -> OK
            click_popup_button(page, ["Confirm"])
            page.wait_for_timeout(900)

            if handle_error_popup(page):
                df.at[idx, "Status"] = "RETRY"
                df.to_excel(EXCEL_FILE, index=False)
                go_back_to_new_assign(page)
                continue

            click_popup_button(page, ["Yes", "Confirm"])
            page.wait_for_timeout(1200)

            if handle_error_popup(page):
                df.at[idx, "Status"] = "RETRY"
                df.to_excel(EXCEL_FILE, index=False)
                go_back_to_new_assign(page)
                continue

            for _ in range(3):
                if click_popup_button(page, ["OK"]):
                    break
                page.wait_for_timeout(500)

            # ৬. Generate Transfer Worker Slip ডাউনলোড
            before_page_ids = set(id(pg) for pg in context.pages)
            start_ts = time.time()

            slip_btn = page.locator(
                "button:has-text('Generate Transfer Worker Slip'), a:has-text('Generate Transfer Worker Slip')"
            ).first
            slip_btn.wait_for(state="visible", timeout=15000)
            slip_btn.click(force=True)
            page.wait_for_timeout(2800)

            save_path = os.path.join(OUTPUT_FOLDER, f"{passport_no}.pdf")
            downloaded_ok = download_slip_pdf(context, page, before_page_ids, save_path, start_ts)

            for pg in list(context.pages):
                if id(pg) not in before_page_ids and pg != page:
                    try:
                        pg.close()
                    except Exception:
                        pass

            if not downloaded_ok or not os.path.exists(save_path) or os.path.getsize(save_path) < 5000:
                raise RuntimeError("Transfer Worker Slip PDF ডাউনলোড করা যায়নি")

            print(f" -> সেভ হয়েছে: {save_path} ({os.path.getsize(save_path)} bytes)")
            df.at[idx, "Status"] = "TRANSFERRED"
            df.to_excel(EXCEL_FILE, index=False)

            go_back_to_new_assign(page)

        except Exception as e:
            print(f" -> এরর ({passport_no}): {e}")
            close_any_modal(page)
            df.at[idx, "Status"] = "ERROR"
            df.to_excel(EXCEL_FILE, index=False)
            go_back_to_new_assign(page)

print("সব Assign Transfer Worker ও Slip ডাউনলোড শেষ!")
