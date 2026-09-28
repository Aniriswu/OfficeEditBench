"""Render all six PPT variants and contact sheets for visual verification."""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw


ROOT = Path(__file__).resolve().parents[1]
FONTS = os.environ.get("OFFICEEDITBENCH_FONTCONFIG") or os.environ.get("FONTCONFIG_FILE") or (
    str(ROOT.parent.parent / "pilot/build/fonts.conf") if sys.platform == "darwin" else None
)
SOFFICE = os.environ.get("OFFICEEDITBENCH_SOFFICE") or shutil.which("soffice") or shutil.which("libreoffice")
PDFTOPPM = os.environ.get("OFFICEEDITBENCH_PDFTOPPM") or shutil.which("pdftoppm")
NAMES = {51: "training.pptx", 52: "renewal_committee.pptx", 53: "flight_quality.pptx"}


def render(number, variant):
    if not SOFFICE or not PDFTOPPM:
        raise RuntimeError("Install LibreOffice and pdftoppm, or set OFFICEEDITBENCH_SOFFICE and OFFICEEDITBENCH_PDFTOPPM.")
    task_id = f"OBM-{number:03d}"
    source = ROOT / ("tasks" if variant == "input" else "private/reference") / task_id
    if variant == "input":
        source /= "input"
    source /= NAMES[number]
    output = ROOT / "qa/previews" / task_id / variant
    output.mkdir(parents=True, exist_ok=True)
    environment = os.environ.copy()
    if FONTS:
        environment["FONTCONFIG_FILE"] = FONTS
    with tempfile.TemporaryDirectory(prefix="obm-sector-ppt-") as profile:
        subprocess.run([str(SOFFICE), "--headless", f"-env:UserInstallation={Path(profile).as_uri()}",
                        "--convert-to", "pdf", "--outdir", str(output), str(source)],
                       capture_output=True, text=True, check=True, timeout=120, env=environment)
    pdf = output / f"{source.stem}.pdf"
    subprocess.run([str(PDFTOPPM), "-png", "-r", "90", str(pdf), str(output / "slide")],
                   capture_output=True, text=True, check=True, timeout=120)
    pages = sorted(output.glob("slide-*.png"))
    expected = 13 if number == 52 else 15
    if len(pages) != expected:
        raise AssertionError(f"{task_id} {variant}: expected {expected}, got {len(pages)} slides")
    tiles = []
    for page_index, page in enumerate(pages, 1):
        with Image.open(page) as image:
            thumbnail = image.convert("RGB")
            thumbnail.thumbnail((512, 290))
            tile = Image.new("RGB", (536, 325), "white")
            tile.paste(thumbnail, ((536 - thumbnail.width) // 2, 10))
            ImageDraw.Draw(tile).text((16, 300), f"{task_id} {variant} · {page_index}", fill="#263746")
            tiles.append(tile)
    contact = Image.new("RGB", (1072, ((len(tiles) + 1) // 2) * 325), "#D9E0E4")
    for index, tile in enumerate(tiles):
        contact.paste(tile, ((index % 2) * 536, (index // 2) * 325))
    contact.save(output / "contact.jpg", quality=88)
    print(task_id, variant, len(pages), "slides", flush=True)


if __name__ == "__main__":
    for number in NAMES:
        for variant in ("input", "reference"):
            render(number, variant)
