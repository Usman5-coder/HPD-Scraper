"""
HPD Registration Scraper — Desktop GUI
=======================================
A simple, dark-themed tkinter interface for scraper_v2.py.
Run:  python scraper_gui.py
"""

import os
import sys
import queue
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from datetime import datetime

# Import the scraper engine from the same directory
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from scraper_v2 import ScraperEngine, DEFAULT_INPUT


# ──────────────────────────────────────────────────────────
# Color Palette  (dark theme)
# ──────────────────────────────────────────────────────────
BG           = "#1e1e2e"    # main background
BG_CARD      = "#282840"    # card / panel background
BG_INPUT     = "#33334d"    # input fields
FG           = "#cdd6f4"    # main text
FG_DIM       = "#7f849c"    # dimmed text
ACCENT       = "#89b4fa"    # blue accent
GREEN        = "#a6e3a1"    # success green
RED          = "#f38ba8"    # error red
YELLOW       = "#f9e2af"    # warning yellow
BORDER       = "#45475a"    # borders
BTN_START_BG = "#2d6a2e"    # start button background
BTN_START_FG = "#a6e3a1"    # start button text
BTN_STOP_BG  = "#6a2d2d"    # stop button background
BTN_STOP_FG  = "#f38ba8"    # stop button text


class HPDScraperApp:
    """Main application window."""

    def __init__(self, root: tk.Tk):
        self.root = root
        self.engine = None
        self.worker_thread = None
        self.msg_queue = queue.Queue()

        # Stats
        self.successes = 0
        self.failures = 0
        self.skipped = 0
        self.total = 0
        self.current = 0

        self._configure_window()
        self._build_ui()
        self._poll_queue()

    # ── Window setup ─────────────────────────────────────
    def _configure_window(self):
        self.root.title("HPD Registration Scraper")
        self.root.configure(bg=BG)
        self.root.resizable(True, True)

        # Center the window
        w, h = 750, 620
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.root.geometry(f"{w}x{h}+{x}+{y}")
        self.root.minsize(600, 500)

    # ── Build all widgets ────────────────────────────────
    def _build_ui(self):
        # ── Title bar ──
        title_frame = tk.Frame(self.root, bg=BG)
        title_frame.pack(fill="x", padx=20, pady=(18, 4))

        tk.Label(
            title_frame, text="🏢  HPD Registration Scraper",
            font=("Segoe UI", 16, "bold"), fg=ACCENT, bg=BG
        ).pack(side="left")

        tk.Label(
            title_frame, text="v5.0",
            font=("Segoe UI", 9), fg=FG_DIM, bg=BG
        ).pack(side="left", padx=(8, 0), pady=(6, 0))

        # ── Separator ──
        sep = tk.Frame(self.root, bg=BORDER, height=1)
        sep.pack(fill="x", padx=20, pady=(8, 12))

        # ── File picker card ──
        file_card = tk.Frame(self.root, bg=BG_CARD, highlightbackground=BORDER,
                             highlightthickness=1)
        file_card.pack(fill="x", padx=20, pady=(0, 8))

        tk.Label(
            file_card, text="📂  Excel File", font=("Segoe UI", 10, "bold"),
            fg=FG, bg=BG_CARD
        ).pack(anchor="w", padx=12, pady=(10, 4))

        file_row = tk.Frame(file_card, bg=BG_CARD)
        file_row.pack(fill="x", padx=12, pady=(0, 10))

        self.file_var = tk.StringVar(value=DEFAULT_INPUT)
        file_entry = tk.Entry(
            file_row, textvariable=self.file_var,
            font=("Consolas", 10), bg=BG_INPUT, fg=FG,
            insertbackground=FG, relief="flat", highlightthickness=1,
            highlightbackground=BORDER, highlightcolor=ACCENT
        )
        file_entry.pack(side="left", fill="x", expand=True, ipady=4)

        browse_btn = tk.Button(
            file_row, text="Browse…", font=("Segoe UI", 9),
            bg=BG_INPUT, fg=ACCENT, activebackground=BORDER,
            activeforeground=ACCENT, relief="flat", cursor="hand2",
            command=self._browse_file, padx=12
        )
        browse_btn.pack(side="right", padx=(8, 0))

        # ── Options row ──
        opt_frame = tk.Frame(self.root, bg=BG)
        opt_frame.pack(fill="x", padx=20, pady=(0, 8))

        self.headless_var = tk.BooleanVar(value=True)
        cb = tk.Checkbutton(
            opt_frame, text="  Run headless (hide browser window)",
            variable=self.headless_var, font=("Segoe UI", 10),
            fg=FG, bg=BG, selectcolor=BG_INPUT,
            activebackground=BG, activeforeground=FG, anchor="w"
        )
        cb.pack(side="left")

        # ── Progress card ──
        prog_card = tk.Frame(self.root, bg=BG_CARD, highlightbackground=BORDER,
                             highlightthickness=1)
        prog_card.pack(fill="x", padx=20, pady=(0, 8))

        tk.Label(
            prog_card, text="📊  Progress", font=("Segoe UI", 10, "bold"),
            fg=FG, bg=BG_CARD
        ).pack(anchor="w", padx=12, pady=(10, 4))

        # Progress bar
        style = ttk.Style()
        style.theme_use("default")
        style.configure(
            "Custom.Horizontal.TProgressbar",
            troughcolor=BG_INPUT, background=ACCENT,
            borderwidth=0, lightcolor=ACCENT, darkcolor=ACCENT
        )

        self.progress_bar = ttk.Progressbar(
            prog_card, style="Custom.Horizontal.TProgressbar",
            orient="horizontal", mode="determinate", maximum=100
        )
        self.progress_bar.pack(fill="x", padx=12, pady=(0, 6))

        # Stats row
        stats_frame = tk.Frame(prog_card, bg=BG_CARD)
        stats_frame.pack(fill="x", padx=12, pady=(0, 10))

        self.progress_label = tk.Label(
            stats_frame, text="0 / 0", font=("Segoe UI", 10),
            fg=FG_DIM, bg=BG_CARD
        )
        self.progress_label.pack(side="left")

        self.stats_label = tk.Label(
            stats_frame, text="", font=("Segoe UI", 9),
            fg=FG_DIM, bg=BG_CARD
        )
        self.stats_label.pack(side="right")

        # ── Log output card ──
        log_card = tk.Frame(self.root, bg=BG_CARD, highlightbackground=BORDER,
                            highlightthickness=1)
        log_card.pack(fill="both", expand=True, padx=20, pady=(0, 8))

        tk.Label(
            log_card, text="📋  Log Output", font=("Segoe UI", 10, "bold"),
            fg=FG, bg=BG_CARD
        ).pack(anchor="w", padx=12, pady=(10, 4))

        self.log_text = scrolledtext.ScrolledText(
            log_card, font=("Consolas", 9), bg=BG_INPUT, fg=FG,
            insertbackground=FG, relief="flat", height=10, wrap="word",
            state="disabled", highlightthickness=0
        )
        self.log_text.pack(fill="both", expand=True, padx=12, pady=(0, 10))

        # Configure log text tags for colored output
        self.log_text.tag_configure("success", foreground=GREEN)
        self.log_text.tag_configure("error", foreground=RED)
        self.log_text.tag_configure("warning", foreground=YELLOW)
        self.log_text.tag_configure("info", foreground=FG_DIM)
        self.log_text.tag_configure("timestamp", foreground=FG_DIM)

        # ── Button bar ──
        btn_frame = tk.Frame(self.root, bg=BG)
        btn_frame.pack(fill="x", padx=20, pady=(0, 16))

        self.start_btn = tk.Button(
            btn_frame, text="▶  Start Scraping", font=("Segoe UI", 11, "bold"),
            bg=BTN_START_BG, fg=BTN_START_FG, activebackground="#3d8a3e",
            activeforeground=BTN_START_FG, relief="flat", cursor="hand2",
            command=self._start_scraping, padx=20, pady=6
        )
        self.start_btn.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.stop_btn = tk.Button(
            btn_frame, text="■  Stop", font=("Segoe UI", 11, "bold"),
            bg=BTN_STOP_BG, fg=BTN_STOP_FG, activebackground="#8a3d3d",
            activeforeground=BTN_STOP_FG, relief="flat", cursor="hand2",
            command=self._stop_scraping, padx=20, pady=6, state="disabled"
        )
        self.stop_btn.pack(side="right", fill="x", expand=True, padx=(6, 0))

    # ── File browser ─────────────────────────────────────
    def _browse_file(self):
        path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
            initialdir=os.path.dirname(os.path.abspath(__file__))
        )
        if path:
            self.file_var.set(path)

    # ── Start scraping ───────────────────────────────────
    def _start_scraping(self):
        filepath = self.file_var.get().strip()
        if not filepath:
            messagebox.showwarning("No file", "Please select an Excel file first.")
            return
        if not os.path.exists(filepath):
            messagebox.showerror("File not found", f"Cannot find:\n{filepath}")
            return

        # Reset stats
        self.successes = self.failures = self.skipped = self.current = 0
        self.total = 0

        # Clear log
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

        # Reset progress
        self.progress_bar["value"] = 0
        self.progress_label.config(text="0 / 0")
        self.stats_label.config(text="")

        # Toggle buttons
        self.start_btn.config(state="disabled")
        self.stop_btn.config(state="normal")

        # Create engine
        self.engine = ScraperEngine(
            input_path=filepath,
            headless=self.headless_var.get(),
            on_progress=self._on_progress,
            on_log=self._on_log,
            on_complete=self._on_complete,
        )

        # Start worker thread
        self.worker_thread = threading.Thread(target=self._run_engine, daemon=True)
        self.worker_thread.start()

        self._append_log("Scraper started…\n")

    def _run_engine(self):
        """Runs in background thread."""
        try:
            self.engine.run()
        except Exception as e:
            self.msg_queue.put(("log", f"FATAL ERROR: {e}"))
            self.msg_queue.put(("complete", (0, 0, 0, 0)))

    # ── Stop scraping ────────────────────────────────────
    def _stop_scraping(self):
        if self.engine:
            self.engine.cancel()
            self._append_log("⏳ Stopping after current row…\n")
            self.stop_btn.config(state="disabled")

    # ── Callbacks (called from worker thread → queue) ────
    def _on_progress(self, current, total, reg_id, status):
        self.msg_queue.put(("progress", (current, total, reg_id, status)))

    def _on_log(self, message):
        self.msg_queue.put(("log", message))

    def _on_complete(self, successes, failures, skipped, total):
        self.msg_queue.put(("complete", (successes, failures, skipped, total)))

    # ── Queue polling (main thread) ──────────────────────
    def _poll_queue(self):
        """Process messages from the worker thread every 100ms."""
        try:
            while True:
                msg_type, data = self.msg_queue.get_nowait()

                if msg_type == "log":
                    self._append_log(data + "\n")

                elif msg_type == "progress":
                    current, total, reg_id, status = data
                    self.total = total
                    self.current = current

                    if status == "success":
                        self.successes += 1
                    elif status == "failed":
                        self.failures += 1
                    elif status == "skipped":
                        self.skipped += 1

                    # Update progress bar
                    pct = (current / total * 100) if total else 0
                    self.progress_bar["value"] = pct
                    self.progress_label.config(text=f"{current} / {total}")

                    # Update stats label
                    self.stats_label.config(
                        text=f"✓ {self.successes}  ✗ {self.failures}  ⟳ {self.skipped}"
                    )

                elif msg_type == "complete":
                    successes, failures, skipped, total = data
                    self.start_btn.config(state="normal")
                    self.stop_btn.config(state="disabled")
                    if total > 0:
                        self._append_log(
                            f"\n{'='*50}\n"
                            f"COMPLETE — ✓ {successes}  ✗ {failures}  ⟳ {skipped}  "
                            f"(total {total})\n",
                            tag="success" if failures == 0 else "warning"
                        )

        except queue.Empty:
            pass

        self.root.after(100, self._poll_queue)

    # ── Log helpers ──────────────────────────────────────
    def _append_log(self, text: str, tag: str = None):
        """Append a line to the log output (thread-safe — call from main thread only)."""
        self.log_text.configure(state="normal")

        # Auto-detect tag from content
        if tag is None:
            if "✓" in text or "succeeded" in text.lower():
                tag = "success"
            elif "FAILED" in text or "ERROR" in text or "✗" in text:
                tag = "error"
            elif "Retrying" in text or "timeout" in text.lower() or "⏳" in text:
                tag = "warning"
            elif text.startswith("["):
                tag = "info"

        # Add timestamp for non-empty, non-separator lines
        line = text
        if text.strip() and not text.startswith("="):
            now = datetime.now().strftime("%H:%M:%S")
            line = f"[{now}] {text}"

        if tag:
            self.log_text.insert("end", line, tag)
        else:
            self.log_text.insert("end", line)

        self.log_text.see("end")
        self.log_text.configure(state="disabled")


# ──────────────────────────────────────────────────────────
# Entry point
# ──────────────────────────────────────────────────────────
def main():
    root = tk.Tk()
    app = HPDScraperApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
