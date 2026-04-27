import pandas as pd
import os
import sys
import re
import math
import logging
import shutil
from datetime import datetime
import threading
import subprocess

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

os.chdir(os.path.dirname(os.path.abspath(sys.argv[0])))

MAX_ROWS = 500


# ================= CORE =================

def clean_value(text):
    text = str(text).strip()
    text = re.sub(r'[^a-zA-Z0-9\-_ ]', '', text)
    text = re.sub(r'\s+', ' ', text)
    return text.strip()


def extract_unique_values(series):
    unique = {}
    for cell in series.dropna():
        for item in str(cell).split(","):
            val = clean_value(item)
            if val:
                key = val.lower()
                if key not in unique:
                    unique[key] = val
    return unique


def read_file(path):
    ext = path.lower().split(".")[-1]

    try:
        if ext == "xlsx":
            return pd.read_excel(path, engine="openpyxl")
        elif ext == "xls":
            return pd.read_excel(path, engine="xlrd")
        elif ext == "csv":
            return pd.read_csv(path)
    except Exception:
        return None

    return None


# ================= GOOGLE SHEET =================

def read_google_sheet_tab(url):
    try:
        if "/d/" not in url:
            return None

        sheet_id = url.split("/d/")[1].split("/")[0]

        gid = "0"
        if "gid=" in url:
            gid = url.split("gid=")[1].split("#")[0]

        csv_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"

        df = pd.read_csv(csv_url)
        df.columns = df.columns.str.strip().str.lower()

        return df

    except Exception:
        return None


# ================= PROCESS =================

def process_files(files, log, progress):
    combined = {"genre": {}, "mood": {}, "tags": {}}

    mapping = {
        "genre": "genre",
        "series genre": "genre",
        "mood": "mood",
        "series mood": "mood",
        "tags": "tags",
        "series tags": "tags"
    }

    file_summary = []

    total = len(files)

    for i, file in enumerate(files):
        try:
            df = read_file(file)
            if df is None:
                log(f"⚠️ Skipped (not readable): {file}")
                continue

            df.columns = df.columns.str.strip().str.lower()

            counts = {"genre": 0, "mood": 0, "tags": 0}

            for col in df.columns:
                if col in mapping:
                    label = mapping[col]
                    extracted = extract_unique_values(df[col])

                    counts[label] += len(extracted)

                    for k, v in extracted.items():
                        if k not in combined[label]:
                            combined[label][k] = v

            file_summary.append({
                "file": os.path.basename(file),
                "genre": counts["genre"],
                "mood": counts["mood"],
                "tags": counts["tags"]
            })

            log(f"{os.path.basename(file)} → G:{counts['genre']} M:{counts['mood']} T:{counts['tags']}")

        except Exception as e:
            log(f"❌ Error {file}: {e}")

        progress((i + 1) / total * 100)

    final = []
    for label, vals in combined.items():
        for v in vals.values():
            final.append({"name": v, "labelType": label})

    df = pd.DataFrame(final)

    if not df.empty:
        df = df.sort_values(by=["labelType", "name"])

    # ================= SUMMARY =================

    total_raw = {"genre": 0, "mood": 0, "tags": 0}

    for f in file_summary:
        total_raw["genre"] += f["genre"]
        total_raw["mood"] += f["mood"]
        total_raw["tags"] += f["tags"]

    log("\n================ FILE LEVEL SUMMARY ================")

    for f in file_summary:
        log(f"{f['file']} → Genre:{f['genre']} Mood:{f['mood']} Tags:{f['tags']}")

    log("\n================ CONSOLIDATED SUMMARY ================")
    log(f"TOTAL RAW → Genre:{total_raw['genre']} Mood:{total_raw['mood']} Tags:{total_raw['tags']}")
    log(f"UNIQUE → Genre:{len(combined['genre'])} Mood:{len(combined['mood'])} Tags:{len(combined['tags'])}")

    return df


# ================= SAVE =================

def save_outputs(df, folder, log):
    total = len(df)
    parts = math.ceil(total / MAX_ROWS)

    for i in range(parts):
        chunk = df.iloc[i * MAX_ROWS:(i + 1) * MAX_ROWS]

        chunk.to_excel(f"{folder}/output_{i+1}.xlsx", index=False)
        chunk.to_csv(f"{folder}/output_{i+1}.csv", index=False)

    # ================= ZIP CREATION (DISABLED) =================
    # Uncomment this block in future if ZIP output is required

    # zip_path = shutil.make_archive(folder, 'zip', folder)
    # log(f"\n📦 ZIP created: {zip_path}")

    # return zip_path

    return folder

# ================= GUI =================

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Label Processing Tool")
        self.root.geometry("780x550")

        self.items = []
        self.gsheet_items = []

        frame = tk.Frame(root)
        frame.pack(pady=10)

        tk.Button(frame, text="📁 Add Folder", command=self.add_folder).pack(side="left", padx=5)
        tk.Button(frame, text="📄 Add Files", command=self.add_files).pack(side="left", padx=5)
        tk.Button(frame, text="🌐 + Add Google Sheet Tab", command=self.add_gsheet).pack(side="left", padx=5)
        tk.Button(frame, text="🧹 Clear", command=self.clear).pack(side="left", padx=5)
        tk.Button(frame, text="🚀 RUN", command=self.run).pack(side="left", padx=5)

        self.listbox = tk.Listbox(root, height=10)
        self.listbox.pack(fill="x", padx=10)

        self.progress = ttk.Progressbar(root, length=700)
        self.progress.pack(pady=10)

        self.log_box = tk.Text(root)
        self.log_box.pack(fill="both", expand=True)

    # ---------------- UI ----------------

    def log(self, msg):
        self.log_box.insert(tk.END, msg + "\n")
        self.log_box.see(tk.END)

    def refresh(self):
        self.listbox.delete(0, tk.END)

        for i in self.items:
            self.listbox.insert(tk.END, i)

        for s in self.gsheet_items:
            self.listbox.insert(tk.END, "🌐 " + s)

    # ---------------- INPUT ----------------

    def add_folder(self):
        f = filedialog.askdirectory()
        if f:
            self.items.append(f)
            self.refresh()

    def add_files(self):
        files = filedialog.askopenfilenames(
            filetypes=[("Files", "*.xls *.xlsx *.csv")]
        )
        self.items.extend(files)
        self.refresh()

    def add_gsheet(self):
        url = simpledialog.askstring("Google Sheet", "Paste Google Sheet TAB URL")
        if url:
            self.gsheet_items.append(url)
            self.refresh()

    def clear(self):
        self.items = []
        self.gsheet_items = []
        self.refresh()

    # ---------------- RUN ----------------

    def run(self):
        if not self.items and not self.gsheet_items:
            messagebox.showerror("Error", "No input selected")
            return

        threading.Thread(target=self.process, daemon=True).start()

    def process(self):
        try:
            self.log("🚀 Started...")

            # timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            # timestamp = datetime.now().strftime("%B_%d_%I-%M-%S_%p").lower()
            timestamp = datetime.now().strftime("%d-%b-%Y_%H-%M")
            # out_folder = f"output_{timestamp}"
            out_folder = f"{timestamp}"
            os.makedirs(out_folder, exist_ok=True)

            log_path = os.path.join(out_folder, "process.log")

            logger = logging.getLogger("tool")
            logger.setLevel(logging.INFO)

            fh = logging.FileHandler(log_path)
            fmt = logging.Formatter("%(asctime)s - %(message)s")
            fh.setFormatter(fmt)

            if logger.hasHandlers():
                logger.handlers.clear()

            logger.addHandler(fh)

            def log(msg):
                self.log(msg)
                logger.info(msg)

            files = []

            # ================= GOOGLE SHEETS =================
            for url in self.gsheet_items:
                df = read_google_sheet_tab(url)

                if df is not None and not df.empty:
                    temp = os.path.join(out_folder, f"gsheet_{datetime.now().strftime('%H%M%S')}.csv")
                    df.to_csv(temp, index=False)
                    files.append(temp)

            # ================= FILES + FOLDERS =================
            for i in self.items:
                if os.path.isdir(i):
                    for root, dirs, filenames in os.walk(i):
                        for f in filenames:
                            full = os.path.join(root, f)
                            if full.lower().endswith((".xls", ".xlsx", ".csv")):
                                files.append(full)

                elif i.lower().endswith((".xls", ".xlsx", ".csv")):
                    files.append(i)

            log(f"📂 Total files found: {len(files)}")

            df = process_files(files, log, self.update_progress)

            if df.empty:
                log("❌ No valid data found")
                return

            save_outputs(df, out_folder, log)

            log("✅ Completed")

            subprocess.Popen(["xdg-open", os.path.abspath(out_folder)])

        except Exception as e:
            self.log(f"🔥 ERROR: {e}")

    def update_progress(self, v):
        self.progress["value"] = v
        self.root.update_idletasks()


# ================= RUN =================

if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
