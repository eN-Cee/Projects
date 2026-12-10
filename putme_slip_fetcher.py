import queue
import re
import threading
import time
import tkinter as tk
from collections import defaultdict
from tkinter import filedialog, messagebox, scrolledtext

from docx import Document

try:
    from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
except ImportError:
    sync_playwright = None
    PlaywrightTimeoutError = Exception


LOGIN_URL = "https://unnportal.unn.edu.ng/putme_login"
SLEEP_BETWEEN = 1.0

REG_REGEX = re.compile(r"\d{12}[A-Za-z]{2}")
PHONE_REGEX = re.compile(r"(?<!\d)(?:\+?234|0)?[789][01]\d{8}(?!\d)")
SLIP_MARKERS = re.compile(r"PUTME APPLICATION SLIP|Fullname", re.I)


def click_when_ready(page, pattern, what, timeout=20):
    deadline = time.time() + timeout
    target = None
    while time.time() < deadline and target is None:
        candidates = [
            page.get_by_role("button", name=pattern),
            page.get_by_role("link", name=pattern),
            page.get_by_text(pattern),
        ]
        for cand in candidates:
            try:
                if cand.count() and cand.first.is_visible():
                    target = cand.first
                    break
            except Exception:
                pass
        if target is None:
            page.wait_for_timeout(400)

    if target is None:
        raise PlaywrightTimeoutError(f"Could not find the '{what}' button")

    try:
        target.scroll_into_view_if_needed(timeout=3000)
    except Exception:
        pass
    try:
        target.click(timeout=5000)
    except Exception:
        try:
            target.click(force=True, timeout=5000)
        except Exception:
            target.evaluate("el => el.click()")


def wait_for_slip_text(context, page, timeout=30):
    deadline = time.time() + timeout
    while time.time() < deadline:
        for pg in list(context.pages):
            try:
                for frame in pg.frames:
                    try:
                        text = frame.inner_text("body", timeout=1500)
                    except Exception:
                        continue
                    if SLIP_MARKERS.search(text):
                        return text
            except Exception:
                pass
        page.wait_for_timeout(500)
    return None


def fetch_one_slip(context, page, reg_number):
    page.goto(LOGIN_URL, wait_until="domcontentloaded")

    box = page.get_by_placeholder(re.compile("registration number", re.I))
    box.fill(reg_number)

    click_when_ready(page, re.compile(r"^\s*log\s*in\s*$|sign\s*in", re.I), "Login")
    page.wait_for_selector("text=/Application has been Received/i", timeout=20000)
    after_login_text = page.inner_text("body")

    click_when_ready(page, re.compile(r"print\s*putme\s*slip", re.I), "Print PUTME Slip")

    text = wait_for_slip_text(context, page)
    if text is None:
        raise PlaywrightTimeoutError("Slip did not appear after clicking the button")

    return parse_slip_text(after_login_text + "\n" + text)


def save_debug(page, reg_number, log):
    try:
        page.screenshot(path=f"debug_{reg_number}.png", full_page=True)
        with open(f"debug_{reg_number}.txt", "w", encoding="utf-8") as file:
            file.write(page.inner_text("body"))
        log(f"    (saved debug_{reg_number}.png / .txt for inspection)")
    except Exception:
        pass


def clean_phone(raw):
    digits = re.sub(r"[^\d+]", "", raw)
    if digits.startswith("+234"):
        digits = "0" + digits[4:]
    elif digits.startswith("234") and len(digits) == 13:
        digits = "0" + digits[3:]
    elif len(digits) == 10 and digits[0] in "789":
        digits = "0" + digits
    return digits


def parse_slip_text(text):
    def grab(label, pattern=r"([^\n]+)"):
        match = re.search(rf"{label}\s*:?\s*\n?\s*{pattern}", text, re.I)
        return match.group(1).strip() if match else ""

    name = grab("Fullname")
    if not name:
        match = re.search(r"Dear\s+(.+?),", text)
        name = match.group(1).strip() if match else ""

    department = grab("Department")

    phone = ""
    labelled = grab(r"Mobile\s*phone")
    match = PHONE_REGEX.search(labelled.replace(" ", "")) if labelled else None
    if not match:
        match = PHONE_REGEX.search(text)
    if match:
        phone = match.group(0)

    return {
        "name": name or "NOT FOUND",
        "department": (department or "NOT FOUND").title(),
        "phone": clean_phone(phone) if phone else "NOT FOUND",
    }


def run_pipeline(reg_numbers, headless, log, result_holder):
    if sync_playwright is None:
        log("ERROR: playwright is not installed. Run: pip install playwright && playwright install chromium")
        return

    records = []
    failed = []
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=headless)
        for i, reg_number in enumerate(reg_numbers, 1):
            log(f"[{i}/{len(reg_numbers)}] Fetching slip for {reg_number} ...")
            context = browser.new_context()
            context.add_init_script("window.print = () => {};")
            page = context.new_page()
            try:
                record = fetch_one_slip(context, page, reg_number)
                record["reg_number"] = reg_number
                log(f"    -> {record['name']} | {record['department']} | {record['phone']}")
                records.append(record)
            except PlaywrightTimeoutError:
                log(f"    !! Timed out for {reg_number}. Check the number or site wording.")
                save_debug(page, reg_number, log)
                failed.append(reg_number)
            except Exception as error:
                log(f"    !! Error for {reg_number}: {error}")
                save_debug(page, reg_number, log)
                failed.append(reg_number)
            finally:
                context.close()
            time.sleep(SLEEP_BETWEEN)
        browser.close()

    result_holder["records"] = records
    result_holder["failed"] = failed
    log(f"Done. {len(records)} of {len(reg_numbers)} slips fetched successfully.")


def read_reg_numbers_from_docx(path):
    doc = Document(path)
    chunks = [paragraph.text for paragraph in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                chunks.append(cell.text)

    seen = set()
    out = []
    for chunk in chunks:
        for number in REG_REGEX.findall(chunk.replace(" ", "")):
            number = number.upper()
            if number not in seen:
                seen.add(number)
                out.append(number)
    return out


def save_records_to_docx(records, failed, path):
    by_department = defaultdict(list)
    for record in records:
        by_department[record["department"]].append(record)

    doc = Document()
    doc.add_heading("PUTME Candidates by Department", level=1)
    doc.add_paragraph(
        f"Total candidates: {len(records)}   |   Departments: {len(by_department)}"
    )

    for department in sorted(by_department):
        people = sorted(by_department[department], key=lambda record: record["name"].lower())
        doc.add_heading(f"{department} ({len(people)})", level=2)

        table = doc.add_table(rows=1, cols=3)
        table.style = "Table Grid"
        header = table.rows[0].cells
        header[0].text, header[1].text, header[2].text = "S/N", "Name", "Phone"
        for cell in header:
            for run in cell.paragraphs[0].runs:
                run.bold = True

        for number, record in enumerate(people, 1):
            row = table.add_row().cells
            row[0].text = str(number)
            row[1].text = record["name"]
            row[2].text = record["phone"]

    if failed:
        doc.add_heading("Registration numbers that could not be fetched", level=2)
        for reg_number in failed:
            doc.add_paragraph(reg_number, style="List Bullet")

    doc.save(path)


class App:
    def __init__(self, root):
        self.root = root
        root.title("UNN PUTME Slip Fetcher")
        root.geometry("640x560")

        tk.Label(root, text="Paste registration numbers (one per line):").pack(
            anchor="w", padx=10, pady=(10, 0)
        )
        self.text_box = scrolledtext.ScrolledText(root, height=8)
        self.text_box.pack(fill="x", padx=10, pady=5)

        btn_frame = tk.Frame(root)
        btn_frame.pack(fill="x", padx=10)
        tk.Button(
            btn_frame,
            text="Load numbers from Word file...",
            command=self.load_docx,
        ).pack(side="left")

        self.headless_var = tk.BooleanVar(value=False)
        tk.Checkbutton(
            root,
            text="Hide browser window while running (uncheck to watch it work the first time)",
            variable=self.headless_var,
        ).pack(anchor="w", padx=10, pady=(5, 0))

        self.run_btn = tk.Button(
            root,
            text="Run",
            command=self.on_run,
            bg="#1a7f37",
            fg="white",
        )
        self.run_btn.pack(pady=10)

        tk.Label(root, text="Log:").pack(anchor="w", padx=10)
        self.log_box = scrolledtext.ScrolledText(root, height=16, state="disabled")
        self.log_box.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        self.queue = queue.Queue()
        self.root.after(100, self.poll_queue)

    def log(self, message):
        self.queue.put(message)

    def poll_queue(self):
        while not self.queue.empty():
            message = self.queue.get_nowait()
            if message == "__ASK_SAVE__":
                self.ask_save()
                continue
            self.log_box.config(state="normal")
            self.log_box.insert("end", message + "\n")
            self.log_box.see("end")
            self.log_box.config(state="disabled")
        self.root.after(100, self.poll_queue)

    def load_docx(self):
        path = filedialog.askopenfilename(filetypes=[("Word documents", "*.docx")])
        if not path:
            return
        numbers = read_reg_numbers_from_docx(path)
        if numbers:
            current = self.text_box.get("1.0", "end").strip()
            combined = (current + "\n" + "\n".join(numbers)).strip() if current else "\n".join(numbers)
            self.text_box.delete("1.0", "end")
            self.text_box.insert("1.0", combined)
            self.log(f"Loaded {len(numbers)} entries from {path}")
        else:
            messagebox.showinfo("No numbers found", "Couldn't find any text in that Word file.")

    def on_run(self):
        raw = self.text_box.get("1.0", "end").strip()
        reg_numbers = []
        for line in raw.splitlines():
            line = line.replace(" ", "").upper()
            if not line:
                continue
            if not re.fullmatch(r"\d{12}[A-Z]{2}", line):
                self.log(f"Skipped (doesn't look like a reg number): {line}")
                continue
            if line not in reg_numbers:
                reg_numbers.append(line)

        if not reg_numbers:
            messagebox.showwarning(
                "Nothing to do",
                "Paste or load at least one registration number first.",
            )
            return

        self.run_btn.config(state="disabled")
        self.result_holder = {}

        def worker():
            run_pipeline(
                reg_numbers,
                self.headless_var.get(),
                self.log,
                self.result_holder,
            )
            self.queue.put("__ASK_SAVE__")

        threading.Thread(target=worker, daemon=True).start()

    def ask_save(self):
        records = self.result_holder.get("records", [])
        failed = self.result_holder.get("failed", [])
        self.run_btn.config(state="normal")
        if not records:
            self.log("Nothing to save.")
            return

        save_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word document", "*.docx")],
            initialfile="putme_by_department.docx",
        )
        if save_path:
            save_records_to_docx(records, failed, save_path)
            self.log(f"Saved: {save_path}")


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
