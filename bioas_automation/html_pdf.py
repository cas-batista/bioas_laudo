from __future__ import annotations

import os
import subprocess
import tempfile
from pathlib import Path


def export_pdf_from_html(html_path: str | Path, pdf_path: str | Path, timeout: int = 90) -> bool:
    """Print the generated HTML with a local Chromium/Edge browser when available."""
    html = Path(html_path).resolve()
    pdf = Path(pdf_path).resolve()
    browser = _find_browser()
    if not browser or not html.exists():
        return False

    pdf.parent.mkdir(parents=True, exist_ok=True)
    if pdf.exists():
        try:
            pdf.unlink()
        except OSError:
            return False

    with tempfile.TemporaryDirectory(prefix="bioas-browser-") as user_data_dir:
        command = [
            str(browser),
            "--headless=new",
            "--no-sandbox",
            "--disable-gpu",
            "--disable-extensions",
            "--disable-background-networking",
            "--no-first-run",
            f"--user-data-dir={user_data_dir}",
            "--print-to-pdf-no-header",
            f"--print-to-pdf={pdf}",
            html.as_uri(),
        ]
        try:
            subprocess.run(command, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout)
        except (OSError, subprocess.CalledProcessError, subprocess.TimeoutExpired):
            command[1] = "--headless"
            try:
                subprocess.run(command, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout)
            except (OSError, subprocess.CalledProcessError, subprocess.TimeoutExpired):
                return False
    return pdf.exists() and pdf.stat().st_size > 1024


def _find_browser() -> Path | None:
    env_path = os.environ.get("BIOAS_BROWSER_PATH")
    if env_path and Path(env_path).exists():
        return Path(env_path)

    edge_candidates: list[Path] = []
    chrome_candidates: list[Path] = []
    for env_key in ("ProgramFiles", "ProgramFiles(x86)", "LocalAppData"):
        base = os.environ.get(env_key)
        if not base:
            continue
        edge_candidates.append(Path(base) / "Microsoft" / "Edge" / "Application" / "msedge.exe")
        chrome_candidates.append(Path(base) / "Google" / "Chrome" / "Application" / "chrome.exe")

    candidates = [*edge_candidates, *chrome_candidates]
    candidates.extend(Path(name) for name in ("msedge", "chrome", "chromium", "google-chrome"))
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return None
