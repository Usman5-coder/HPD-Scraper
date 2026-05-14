# hook_playwright.py
# ─────────────────────────────────────────────────────────────────────────────
# PyInstaller runtime hook for Playwright.
#
# Problem: When frozen, Playwright looks for its browser at a hard-coded path
# inside its package directory. Inside a PyInstaller --onefile bundle the
# package is extracted to a temp folder (_MEIXXXXXX), but the .local-browsers
# folder was placed under playwright/driver/package/.local-browsers at bundle
# time. Playwright's internal path logic doesn't know about the temp folder.
#
# Fix: Point the PLAYWRIGHT_BROWSERS_PATH env var to the correct location
# inside the extracted temp bundle before any playwright code runs.
# ─────────────────────────────────────────────────────────────────────────────
import os
import sys

if getattr(sys, "frozen", False):
    # sys._MEIPASS is the temp folder where PyInstaller extracts everything
    bundle_dir = sys._MEIPASS

    # Our spec file copies browsers to:
    #   playwright/driver/package/.local-browsers/
    # inside the bundle.
    browsers_path = os.path.join(
        bundle_dir,
        "playwright",
        "driver",
        "package",
        ".local-browsers",
    )

    os.environ["PLAYWRIGHT_BROWSERS_PATH"] = browsers_path
