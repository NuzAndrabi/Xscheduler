#!/usr/bin/env python3
"""
📌 X Post Scheduler, created by ZZZ
GUI version – fixed for non-BMP characters
"""

import os, io, sys, time, random, datetime, pickle, threading, re
from pathlib import Path
from docx import Document

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import tkinter.scrolledtext as st

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import TimeoutException, InvalidSessionIdException, NoSuchElementException
from webdriver_manager.chrome import ChromeDriverManager

# --------------------------------------------------
# CONSTANTSDDD
# --------------------------------------------------
COOKIE_FILE   = Path("x_cookies.pkl")
TMP_IMAGE     = Path(os.getenv("TEMP", ".")) / "tmp_x_sched.jpg"
X_LOGIN_URL   = "https://x.com/login"
X_COMPOSE_URL = "https://x.com/compose/post"

# --------------------------------------------------
# Helper – strip non-BMP characters
# --------------------------------------------------
BMP_RE = re.compile(r'[^\u0000-\uFFFF]')  # anything outside Basic Multilingual Plane

def sanitize_for_driver(text: str) -> str:
    """Return text that only contains BMP code points."""
    return BMP_RE.sub('', text)

# --------------------------------------------------
# GUI
# --------------------------------------------------
class SchedulerGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("📌 X Post Scheduler, created by  ZZZ")
        self.geometry("660x480")
        self.resizable(False, False)
        self.protocol("WM_DELETE_WINDOW", self.on_close)

        # File
        ttk.Label(self, text="Word file:").grid(row=0, column=0, padx=10, pady=10, sticky="w")
        self.file_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.file_var, width=55, state="readonly").grid(row=0, column=1, padx=5)
        ttk.Button(self, text="Browse…", command=self.choose_file).grid(row=0, column=2, padx=5)

        # Delays
        ttk.Label(self, text="Min delay (s):").grid(row=1, column=0, padx=10, pady=5, sticky="w")
        self.min_combo = ttk.Combobox(self, values=[5, 10, 20, 30, 40], width=5, state="readonly")
        self.min_combo.set(5)
        self.min_combo.grid(row=1, column=1, sticky="w")

        ttk.Label(self, text="Max delay (s):").grid(row=2, column=0, padx=10, pady=5, sticky="w")
        self.max_combo = ttk.Combobox(self, values=[15, 20, 30, 40, 60, 90, 120, 180], width=5, state="readonly")
        self.max_combo.set(15)
        self.max_combo.grid(row=2, column=1, sticky="w")

        # Run / Stop
        self.run_btn = ttk.Button(self, text="▶ Run", command=self.start_thread)
        self.run_btn.grid(row=3, column=0, padx=10, pady=10)
        self.stop_btn = ttk.Button(self, text="⏹ Stop", command=self.stop_run, state="disabled")
        self.stop_btn.grid(row=3, column=1, sticky="w")

        # Progress
        self.progress = ttk.Progressbar(self, orient="horizontal", mode="determinate", length=550)
        self.progress.grid(row=4, column=0, columnspan=3, padx=10, pady=5)

        # Log
        ttk.Label(self, text="Log:").grid(row=5, column=0, padx=10, sticky="nw")
        self.log_box = st.ScrolledText(self, width=80, height=14, state="disabled")
        self.log_box.grid(row=6, column=0, columnspan=3, padx=10, pady=5)

        self.worker = None
        self.posts = []

    # --------------------------------------------------
    # HELPERS
    # --------------------------------------------------
    def log(self, text):
        self.log_box.configure(state="normal")
        self.log_box.insert(tk.END, f"{text}\n")
        self.log_box.see(tk.END)
        self.log_box.configure(state="disabled")
        self.update_idletasks()

    def choose_file(self):
        path = filedialog.askopenfilename(
            title="Choose DOC/DOCX file with post schedule",
            filetypes=[("Word files", "*.docx *.doc")]
        )
        if path:
            self.file_var.set(path)
            self.posts = load_docx_table(path)
            self.log(f"✓ Loaded {len(self.posts)} posts from {Path(path).name}")

    def start_thread(self):
        if not self.posts:
            messagebox.showwarning("No data", "Choose a valid docx file first.")
            return
        self.progress["value"] = 0
        self.run_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.worker = threading.Thread(target=self.run_scheduler, daemon=True)
        self.worker.start()

    def stop_run(self):
        if self.worker and self.worker.is_alive():
            self.log("⏹ Stop requested – will finish current post and exit.")
            self.abort = True

    def on_close(self):
        if self.worker and self.worker.is_alive():
            messagebox.showinfo("Wait", "Scheduler still running – stop or let it finish.")
            return
        self.destroy()

    # --------------------------------------------------
    # CORE
    # --------------------------------------------------
    def run_scheduler(self):
        driver = None
        try:
            min_d = int(self.min_combo.get())
            max_d = int(self.max_combo.get())
            if min_d >= max_d:
                self.log("Min delay must be < max delay.")
                return

            driver = start_driver()
            ensure_login(driver, self.log)

            total = len(self.posts)
            for idx, post in enumerate(self.posts, 1):
                if getattr(self, "abort", False):
                    self.log("Aborted by user.")
                    break
                while True:
                    try:
                        schedule_post(driver, post, min_d, max_d)
                        break
                    except InvalidSessionIdException:
                        self.log("[RETRY] Session lost – restarting browser …")
                        driver.quit()
                        driver = start_driver()
                        ensure_login(driver, self.log)
                        continue
                    except Exception as e:
                        self.log(f"Fatal: {e}")
                        raise

                self.progress["value"] = (idx / total) * 100
                self.log(f"[{idx}/{total}] Scheduled post #{post['sr']}")

            if not getattr(self, "abort", False):
                self.log("🎉 All posts scheduled!")
                messagebox.showinfo("Done", "All posts are scheduled successfully!")
        finally:
            if driver:
                driver.quit()
            self.run_btn.configure(state="normal")
            self.stop_btn.configure(state="disabled")
            self.progress["value"] = 0

# --------------------------------------------------
# BACKEND
# --------------------------------------------------
def load_docx_table(path):
    doc   = Document(path)
    if not doc.tables:
        raise ValueError("Document has no tables.")
    table = doc.tables[0]
    rows  = table.rows[1:]  # skip header
    posts = []
    for r in rows:
        cells = [c.text.strip() for c in r.cells]
        if len(cells) < 4:
            continue  # skip malformed rows
        sr, date_str, time_str, text = cells[:4]

        # flexible date parsing
        for fmt in ("%B %d, %Y", "%b %d, %Y", "%m/%d/%Y", "%d/%m/%Y"):
            try:
                date_obj = datetime.datetime.strptime(date_str, fmt).date()
                break
            except ValueError:
                continue
        else:
            raise ValueError(f"Unrecognized date format: {date_str}")

        # flexible time parsing
        time_obj = datetime.datetime.strptime(time_str, "%I:%M %p").time()

        img_bytes = None
        try:
            for rel in r.cells[4]._element.xpath('.//a:blip/@r:embed'):
                img_bytes = doc.part.related_parts[rel].blob
                break
        except Exception:
            pass

        posts.append({"sr": sr, "date": date_obj, "time": time_obj, "text": text, "img": img_bytes})
    return posts

def start_driver(headless=False):
    opts = webdriver.ChromeOptions()
    if headless:
        opts.add_argument("--headless=new")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_argument("--log-level=3")
    opts.add_experimental_option("excludeSwitches", ["enable-logging"])
    return webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=opts)

def save_cookies(driver):
    pickle.dump(driver.get_cookies(), open(COOKIE_FILE, "wb"))

def load_cookies(driver):
    if not COOKIE_FILE.exists():
        return False
    cookies = pickle.load(open(COOKIE_FILE, "rb"))
    driver.get("https://x.com")
    for c in cookies:
        driver.add_cookie(c)
    return True

def ensure_login(driver, log):
    if load_cookies(driver):
        driver.refresh()
        try:
            WebDriverWait(driver, 12).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, '[data-testid="SideNav_AccountSwitcher_Button"]'))
            )
            log("✓ Logged-in via cookies")
            return
        except TimeoutException:
            log("⚠ Cookie login failed – manual needed")

    driver.get(X_LOGIN_URL)
    root = tk.Tk()
    root.withdraw()
    messagebox.showinfo("Manual login", "Log in inside the opened Chrome window, then press OK here.")
    root.destroy()
    save_cookies(driver)
    log("✓ Cookies saved")

def safe_img_bytes(raw: bytes) -> bytes | None:
    try:
        from PIL import Image
        with Image.open(io.BytesIO(raw)) as im:
            if im.mode not in ("RGB", "RGBA"):
                im = im.convert("RGBA")
            im.thumbnail((1920, 1920), Image.LANCZOS)
            out = io.BytesIO()
            im.save(out, format="JPEG", quality=85, optimize=True)
            data = out.getvalue()
            if len(data) > 2_000_000:
                out = io.BytesIO()
                im.save(out, format="JPEG", quality=65, optimize=True)
                data = out.getvalue()
            return data if len(data) < 5_000_000 else None
    except Exception:
        return None

def schedule_post(driver, post, min_d, max_d):
    driver.get(X_COMPOSE_URL)
    time.sleep(random.randint(min_d, max_d))

    # Text – sanitised!
    txt = WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, '[data-testid="tweetTextarea_0"]'))
    )
    txt.send_keys(sanitize_for_driver(post["text"]))
    time.sleep(random.randint(min_d, max_d))

    # Media
    if post.get("img"):
        safe = safe_img_bytes(post["img"])
        if safe:
            TMP_IMAGE.write_bytes(safe)
            driver.find_element(By.CSS_SELECTOR, 'input[data-testid="fileInput"]').send_keys(str(TMP_IMAGE.resolve()))
            time.sleep(random.randint(min_d, max_d))
            TMP_IMAGE.unlink(missing_ok=True)

    # Schedule button
    driver.execute_script('arguments[0].click();',
        WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, '[data-testid="scheduleOption"]'))
        )
    )
    time.sleep(random.randint(min_d, max_d))

    # Fill date/time
    dt = datetime.datetime.combine(post["date"], post["time"])
    selects = WebDriverWait(driver, 10).until(lambda d: d.find_elements(By.CSS_SELECTOR, 'select[id^="SELECTOR"]'))
    Select(selects[0]).select_by_visible_text(dt.strftime("%B"))
    Select(selects[1]).select_by_visible_text(str(dt.day))
    Select(selects[2]).select_by_visible_text(str(dt.year))
    Select(selects[3]).select_by_visible_text(dt.strftime("%I").lstrip("0"))
    Select(selects[4]).select_by_visible_text(dt.strftime("%M"))
    Select(selects[5]).select_by_visible_text(dt.strftime("%p").upper())

    # Confirm
    driver.execute_script('arguments[0].click();',
        WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, '[data-testid="scheduledConfirmationPrimaryAction"]'))
        )
    )
    time.sleep(random.randint(min_d, max_d))

    # Final Schedule
    for css in ('[data-testid="tweetButton"]', 'button[aria-label*="Schedule"]'):
        try:
            btn = WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.CSS_SELECTOR, css)))
            driver.execute_script("arguments[0].click();", btn)
            break
        except TimeoutException:
            continue
    else:
        driver.switch_to.active_element.send_keys(Keys.RETURN)

    time.sleep(random.randint(min_d, max_d))

# --------------------------------------------------
# RUN
# --------------------------------------------------
if __name__ == "__main__":
    SchedulerGUI().mainloop()
