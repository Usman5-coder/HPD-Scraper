# -*- mode: python ; coding: utf-8 -*-
# HPD_Scraper.spec  (v2 — bundles Chromium correctly)
# ─────────────────────────────────────────────────────────────────────────────
# HOW TO BUILD
#   1. Put these files in the same folder:
#        scraper_gui.py, scraper_v2.py, requirements.txt,
#        hook_playwright.py, HPD_Scraper.spec
#   2. Make sure you already ran:  playwright install chromium
#   3. Run:  pyinstaller HPD_Scraper.spec --clean --noconfirm
# ─────────────────────────────────────────────────────────────────────────────

import sys
import os
from pathlib import Path
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

# ── Locate the Playwright package ─────────────────────────────────────────────
import playwright as _pw
PLAYWRIGHT_PKG    = Path(_pw.__file__).parent       # …/site-packages/playwright
PLAYWRIGHT_DRIVER = PLAYWRIGHT_PKG / "driver"       # contains node.exe + package/

# ── Locate the downloaded Chromium browser ────────────────────────────────────
#
# 'playwright install chromium' can put the browser in TWO places:
#   A) Inside the package itself:
#        playwright/driver/package/.local-browsers/
#   B) In the user's local app data (Windows default):
#        %LOCALAPPDATA%\ms-playwright\
#
# We check both and use whichever exists.

def find_local_browsers():
    # Location A — inside the package
    pkg_browsers = PLAYWRIGHT_DRIVER / "package" / ".local-browsers"
    if pkg_browsers.exists() and any(pkg_browsers.iterdir()):
        return pkg_browsers

    # Location B — Windows ms-playwright folder
    candidates = []
    local_app    = os.environ.get("LOCALAPPDATA", "")
    user_profile = os.environ.get("USERPROFILE", "")
    if local_app:
        candidates.append(Path(local_app) / "ms-playwright")
    if user_profile:
        candidates.append(Path(user_profile) / "AppData" / "Local" / "ms-playwright")
    env_path = os.environ.get("PLAYWRIGHT_BROWSERS_PATH", "")
    if env_path:
        candidates.append(Path(env_path))

    for c in candidates:
        if c.exists() and any(c.iterdir()):
            return c

    return None


LOCAL_BROWSERS = find_local_browsers()

if LOCAL_BROWSERS is None:
    raise SystemExit(
        "\n"
        "ERROR: Chromium browser not found.\n"
        "Run this first:  playwright install chromium\n"
        "Then rebuild.\n"
    )

print(f"[spec] Found browsers at: {LOCAL_BROWSERS}")

# ── Build the datas list ───────────────────────────────────────────────────────
#
# Everything is placed so that at runtime sys._MEIPASS contains:
#   playwright/driver/package/.local-browsers/<browser>/
#
# The runtime hook (hook_playwright.py) sets PLAYWRIGHT_BROWSERS_PATH
# to that path before any playwright code runs.

datas = []

# 1. playwright Python package data files
datas += collect_data_files(
    "playwright",
    excludes=["**/test*", "**/__pycache__/*"],
)

# 2. openpyxl template files
datas += collect_data_files("openpyxl")

# 3. The scraper engine sits next to the exe
datas += [("scraper_v2.py", ".")]

# 4. Chromium browser — copy into the expected location inside the bundle
#    Source:      LOCAL_BROWSERS/<chromium-folder>/
#    Destination: playwright/driver/package/.local-browsers/<chromium-folder>/

browser_dest = "playwright/driver/package/.local-browsers"

for entry in LOCAL_BROWSERS.iterdir():
    if entry.is_dir() and "chromium" in entry.name.lower():
        print(f"[spec] Bundling browser: {entry.name}")
        datas.append((str(entry), f"{browser_dest}/{entry.name}"))

# ── Analysis ──────────────────────────────────────────────────────────────────
a = Analysis(
    ["scraper_gui.py"],
    pathex=["."],
    binaries=[],
    datas=datas,
    hiddenimports=[
        "tkinter",
        "tkinter.ttk",
        "tkinter.filedialog",
        "tkinter.messagebox",
        "tkinter.scrolledtext",
        "queue",
        "threading",
        "openpyxl",
        "openpyxl.styles",
        "openpyxl.utils",
        "openpyxl.workbook",
        "openpyxl.worksheet",
        "playwright",
        "playwright.sync_api",
        "playwright._impl._sync_base",
        "playwright._impl._browser",
        "playwright._impl._browser_context",
        "playwright._impl._page",
        *collect_submodules("playwright"),
        "greenlet",
        "pyee",
        "pyee.base",
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=["hook_playwright.py"],   # fixes browser path at startup
    excludes=[
        "matplotlib", "numpy", "pandas", "PIL", "scipy",
        "PyQt5", "PyQt6", "PySide2", "PySide6",
    ],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="HPD_Scraper",
    debug=False,
    strip=False,
    upx=False,      # Keep off — UPX can corrupt browser binaries
    console=False,  # No black console window
    runtime_tmpdir=None,
    # icon="icon.ico",  # Uncomment if you have an icon file
)
