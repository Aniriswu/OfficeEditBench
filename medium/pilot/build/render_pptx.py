#!/usr/bin/env python3
"""Render each pilot deck for visual QA; no changes to the benchmark inputs."""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw


ROOT = Path(__file__).resolve().parents[1]
SOFFICE = os.environ.get('OFFICEEDITBENCH_SOFFICE') or shutil.which('soffice') or shutil.which('libreoffice')
PDFTOPPM = os.environ.get('OFFICEEDITBENCH_PDFTOPPM') or shutil.which('pdftoppm')


def render(task_id: str, variant: str, name: str) -> None:
    if not SOFFICE or not PDFTOPPM:
        raise RuntimeError('Install LibreOffice and pdftoppm, or set OFFICEEDITBENCH_SOFFICE and OFFICEEDITBENCH_PDFTOPPM.')
    original = (ROOT / 'tasks' / task_id / 'input' / name if variant == 'input'
                else ROOT / 'private' / 'reference' / task_id / name)
    destination = ROOT / 'build' / '.visual' / 'ppt' / task_id / variant
    destination.mkdir(parents=True, exist_ok=True)
    pdf = destination / f'{original.stem}.pdf'
    env = os.environ.copy()
    fontconfig = os.environ.get('OFFICEEDITBENCH_FONTCONFIG') or os.environ.get('FONTCONFIG_FILE') or (
        str(ROOT / 'build' / 'fonts.conf') if sys.platform == 'darwin' else None
    )
    if fontconfig:
        env['FONTCONFIG_FILE'] = fontconfig
    with tempfile.TemporaryDirectory(prefix='obm-ppt-profile-') as profile:
        subprocess.run([str(SOFFICE), '--headless',
                        f'-env:UserInstallation={Path(profile).as_uri()}',
                        '--convert-to', 'pdf', '--outdir', str(destination), str(original)],
                       check=True, env=env, capture_output=True, text=True)
    subprocess.run([str(PDFTOPPM), '-png', '-r', '80', str(pdf),
                    str(destination / 'slide')], check=True, capture_output=True)
    page_paths = sorted(destination.glob('slide-*.png'))
    thumbnails = []
    for index, page_path in enumerate(page_paths, 1):
        with Image.open(page_path) as source:
            thumb = source.convert('RGB')
            thumb.thumbnail((512, 290))
            tile = Image.new('RGB', (536, 328), 'white')
            tile.paste(thumb, ((536-thumb.width)//2, 12))
            ImageDraw.Draw(tile).text((16, 302), f'{task_id} {variant} · slide {index}', fill='#263746')
            thumbnails.append(tile)
    columns = 2
    rows = (len(thumbnails) + columns - 1) // columns
    contact = Image.new('RGB', (columns * 536, rows * 328), '#D9E0E4')
    for index, thumb in enumerate(thumbnails):
        contact.paste(thumb, ((index % columns)*536, (index // columns)*328))
    contact.save(destination / 'contact.jpg', quality=86)
    print(f'{task_id} {variant}: {len(page_paths)} slides, {destination / "contact.jpg"}')


if __name__ == '__main__':
    decks = {'OBM-005': 'service_review.pptx',
             'OBM-006': 'training.pptx',
             'OBM-007': 'funding_request.pptx'}
    for task, filename in decks.items():
        for version in ('input', 'reference'):
            render(task, version, filename)
