import os
import subprocess
import threading
import tkinter as tk
from tkinter import filedialog, scrolledtext
import pandas as pd
import pdfplumber

# ── 颜色主题 ──────────────────────────────────────────
BG        = "#1a1a2e"
PANEL     = "#16213e"
ACCENT    = "#0f3460"
HIGHLIGHT = "#e94560"
TEXT      = "#eaeaea"
MUTED     = "#7a7a9a"
SUCCESS   = "#4caf82"
ERROR     = "#e94560"
WARNING   = "#f0a500"

# ── 转换逻辑 ──────────────────────────────────────────
def convert_word(path, out):
    subprocess.run(["pandoc", path, "-o", out], check=True, capture_output=True)

def convert_excel(path, out):
    xl = pd.ExcelFile(path)
    parts = []
    for sheet in xl.sheet_names:
        df = xl.parse(sheet)
        if df.empty:
            continue
        parts.append(f"## {sheet}\n")
        parts.append(df.to_markdown(index=False))
        parts.append("\n")
    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(parts))

def convert_pdf(path, out):
    lines = []
    with pdfplumber.open(path) as pdf:
        for i, page in enumerate(pdf.pages):
            text = page.extract_text()
            if text:
                lines.append(f"## 第 {i+1} 页\n")
                lines.append(text.strip())
                lines.append("\n")
            tables = page.extract_tables()
            for table in tables:
                if not table:
                    continue
                header = table[0]
                rows = table[1:]
                md_table = "| " + " | ".join(str(c) for c in header) + " |\n"
                md_table += "| " + " | ".join("---" for _ in header) + " |\n"
                for row in rows:
                    md_table += "| " + " | ".join(str(c) if c else "" for c in row) + " |\n"
                lines.append(md_table)
                lines.append("\n")

    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

# ── 主应用 ────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Doc → Markdown 转换工具")
        self.geometry("720x580")
        self.resizable(False, False)
        self.configure(bg=BG)

        self.input_dir  = tk.StringVar()
        self.output_dir = tk.StringVar()

        self._build_ui()

    def _build_ui(self):
        header = tk.Frame(self, bg=HIGHLIGHT, height=4)
        header.pack(fill="x")

        title_frame = tk.Frame(self, bg=BG, pady=20)
        title_frame.pack(fill="x", padx=30)

        tk.Label(title_frame, text="⚡ Doc → Markdown", font=("Courier New", 22, "bold"),
                 bg=BG, fg=TEXT).pack(side="left")
        tk.Label(title_frame, text="知识库文档转换工具", font=("Microsoft YaHei", 10),
                 bg=BG, fg=MUTED).pack(side="left", padx=14, pady=6)

        path_frame = tk.Frame(self, bg=PANEL, pady=20, padx=30)
        path_frame.pack(fill="x", padx=30, pady=(0, 10))

        self._path_row(path_frame, "📂  输入文件夹", self.input_dir,  self._pick_input,  row=0)
        self._path_row(path_frame, "💾  输出文件夹", self.output_dir, self._pick_output, row=1)

        badge_frame = tk.Frame(self, bg=BG)
        badge_frame.pack(pady=(0, 10))
        for fmt, color in [(".docx", "#4fc3f7"), (".xlsx", "#81c784"), (".pdf", "#ff8a65")]:
            tk.Label(badge_frame, text=fmt, font=("Courier New", 9, "bold"),
                     bg=color, fg="#111", padx=8, pady=3).pack(side="left", padx=4)

        self.btn = tk.Button(self, text="开始转换",
                             font=("Microsoft YaHei", 12, "bold"),
                             bg=HIGHLIGHT, fg=TEXT, relief="flat",
                             activebackground="#c73652", activeforeground=TEXT,
                             cursor="hand2", padx=40, pady=10,
                             command=self._start)
        self.btn.pack(pady=10)

        log_label = tk.Frame(self, bg=BG)
        log_label.pack(fill="x", padx=30)
        tk.Label(log_label, text="转换日志", font=("Microsoft YaHei", 9),
                 bg=BG, fg=MUTED).pack(side="left")

        self.log = scrolledtext.ScrolledText(self, height=12,
                                             font=("Courier New", 9),
                                             bg=ACCENT, fg=TEXT,
                                             insertbackground=TEXT,
                                             relief="flat", padx=10, pady=10,
                                             state="disabled")
        self.log.pack(fill="x", padx=30, pady=(4, 0))
        self.log.tag_config("ok",   foreground=SUCCESS)
        self.log.tag_config("err",  foreground=ERROR)
        self.log.tag_config("warn", foreground=WARNING)
        self.log.tag_config("info", foreground=MUTED)

        self.status = tk.Label(self, text="就绪", font=("Microsoft YaHei", 9),
                                bg=BG, fg=MUTED, anchor="w")
        self.status.pack(fill="x", padx=30, pady=8)

    def _path_row(self, parent, label, var, cmd, row):
        tk.Label(parent, text=label, font=("Microsoft YaHei", 9),
                 bg=PANEL, fg=MUTED, width=14, anchor="w").grid(
                 row=row, column=0, sticky="w", pady=6)

        entry = tk.Entry(parent, textvariable=var, font=("Courier New", 9),
                         bg=ACCENT, fg=TEXT, insertbackground=TEXT,
                         relief="flat", width=52)
        entry.grid(row=row, column=1, padx=8, pady=6)

        tk.Button(parent, text="浏览", font=("Microsoft YaHei", 8),
                  bg=HIGHLIGHT, fg=TEXT, relief="flat",
                  activebackground="#c73652", cursor="hand2",
                  padx=10, command=cmd).grid(row=row, column=2, pady=6)

    def _pick_input(self):
        d = filedialog.askdirectory(title="选择输入文件夹")
        if d:
            self.input_dir.set(d)
            if not self.output_dir.get():
                self.output_dir.set(os.path.join(d, "markdown"))

    def _pick_output(self):
        d = filedialog.askdirectory(title="选择输出文件夹")
        if d:
            self.output_dir.set(d)

    def _log(self, msg, tag="info"):
        self.log.config(state="normal")
        self.log.insert("end", msg + "\n", tag)
        self.log.see("end")
        self.log.config(state="disabled")

    def _start(self):
        inp = self.input_dir.get().strip()
        out = self.output_dir.get().strip()

        if not inp:
            self._log("⚠️  请先选择输入文件夹", "warn"); return
        if not os.path.isdir(inp):
            self._log("❌  输入文件夹不存在", "err"); return
        if not out:
            self._log("⚠️  请先选择输出文件夹", "warn"); return

        self.btn.config(state="disabled", text="转换中...")
        self.status.config(text="转换中，请稍候...")
        threading.Thread(target=self._run, args=(inp, out), daemon=True).start()

    def _run(self, inp, out):
        os.makedirs(out, exist_ok=True)
        files = [f for f in os.listdir(inp)
                 if os.path.splitext(f)[1].lower() in (".docx", ".xlsx", ".xls", ".pdf")]

        if not files:
            self._log("⚠️  文件夹中没有支持的文档（.docx / .xlsx / .pdf）", "warn")
            self._done(0, 0)
            return

        self._log(f"📂  发现 {len(files)} 个文件，开始转换...\n", "info")
        success, failed = 0, 0

        for file in files:
            name, ext = os.path.splitext(file)
            ext = ext.lower()
            path = os.path.join(inp, file)
            outf = os.path.join(out, f"{name}.md")
            try:
                if ext == ".docx":
                    convert_word(path, outf)
                    self._log(f"✅  Word  → {name}.md", "ok")
                elif ext in (".xlsx", ".xls"):
                    convert_excel(path, outf)
                    self._log(f"✅  Excel → {name}.md", "ok")
                elif ext == ".pdf":
                    convert_pdf(path, outf)
                    self._log(f"✅  PDF   → {name}.md", "ok")
                success += 1
            except Exception as e:
                self._log(f"❌  失败: {file}\n    {e}", "err")
                failed += 1

        self._log(f"\n{'─'*48}", "info")
        self._log(f"✅  成功 {success} 个   ❌  失败 {failed} 个", "ok" if not failed else "warn")
        self._log(f"📁  输出目录: {out}", "info")
        self._done(success, failed)

    def _done(self, success, failed):
        self.btn.config(state="normal", text="开始转换")
        self.status.config(
            text=f"完成！成功 {success} 个，失败 {failed} 个",
            fg=SUCCESS if not failed else WARNING
        )

if __name__ == "__main__":
    app = App()
    app.mainloop()
