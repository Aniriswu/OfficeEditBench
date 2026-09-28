#!/usr/bin/env python3
"""Render all slide/document fixtures into ignored visual-QA previews."""
from __future__ import annotations
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from PIL import Image,ImageDraw

ROOT=Path(__file__).resolve().parents[1]
SOFFICE=os.environ.get('OFFICEEDITBENCH_SOFFICE') or shutil.which('soffice') or shutil.which('libreoffice')
PDFTOPPM=os.environ.get('OFFICEEDITBENCH_PDFTOPPM') or shutil.which('pdftoppm')
DOCRENDER=os.environ.get('OFFICEEDITBENCH_DOCX_RENDERER')
FONTCONFIG=os.environ.get('OFFICEEDITBENCH_FONTCONFIG') or os.environ.get('FONTCONFIG_FILE') or (str(ROOT/'build'/'fonts.conf') if sys.platform=='darwin' else None)

def render_env():
    env=dict(os.environ,TMPDIR=tempfile.gettempdir())
    if FONTCONFIG: env['FONTCONFIG_FILE']=FONTCONFIG
    return env

def montage(pages,dest,label):
    tiles=[]
    for i,file in enumerate(pages,1):
        with Image.open(file) as im:
            thumb=im.convert('RGB');thumb.thumbnail((296,170))
            tile=Image.new('RGB',(320,200),'white')
            tile.paste(thumb,((320-thumb.width)//2,8))
            ImageDraw.Draw(tile).text((10,178),f'{label} · {i}',fill='#18334A')
            tiles.append(tile)
    columns=4;rows=(len(tiles)+columns-1)//columns
    sheet=Image.new('RGB',(columns*320,rows*200),'#DCE5EA')
    for i,tile in enumerate(tiles):sheet.paste(tile,((i%columns)*320,(i//columns)*200))
    sheet.save(dest,quality=88)

def slides(task,variant):
    if not SOFFICE or not PDFTOPPM:
        raise RuntimeError('Install LibreOffice and pdftoppm, or set OFFICEEDITBENCH_SOFFICE and OFFICEEDITBENCH_PDFTOPPM.')
    folder=ROOT/'tasks'/task/'input' if variant=='input' else ROOT/'private'/'reference'/task
    file=next(folder.glob('*.pptx'))
    out=ROOT/'build'/'.visual'/'pptx'/task/variant;out.mkdir(parents=True,exist_ok=True)
    env=render_env()
    with tempfile.TemporaryDirectory(prefix='obm-cross-ppt-') as profile:
        subprocess.run([SOFFICE,'--headless',f'-env:UserInstallation={Path(profile).as_uri()}',
                        '--convert-to','pdf','--outdir',str(out),str(file)],check=True,env=env,capture_output=True,text=True)
    pdf=out/f'{file.stem}.pdf'
    subprocess.run([PDFTOPPM,'-png','-r','74',str(pdf),str(out/'slide')],check=True,capture_output=True)
    pages=sorted(out.glob('slide-*.png'))
    montage(pages,out/'contact.jpg',f'{task} {variant}')
    print(f'{task} {variant}: {len(pages)} slides',flush=True)

def document(task,variant):
    if not DOCRENDER:
        raise RuntimeError('Set OFFICEEDITBENCH_DOCX_RENDERER to a DOCX rendering script.')
    folder=ROOT/'tasks'/task/'input' if variant=='input' else ROOT/'private'/'reference'/task
    file=next(folder.glob('*.docx'))
    out=ROOT/'build'/'.visual'/'docx'/task/variant;out.mkdir(parents=True,exist_ok=True)
    env=render_env()
    subprocess.run([sys.executable,DOCRENDER,str(file),'--output_dir',str(out),'--emit_pdf'],check=True,env=env,capture_output=True,text=True)
    pages=sorted(out.glob('page-*.png'))
    if not pages:pages=sorted(out.glob('*.png'))
    montage(pages,out/'contact.jpg',f'{task} {variant}')
    print(f'{task} {variant}: {len(pages)} pages',flush=True)

if __name__=='__main__':
    only_documents=os.environ.get('OBM_RENDER_ONLY_DOCS')=='1'
    only_slides=os.environ.get('OBM_RENDER_ONLY_SLIDES')=='1'
    only_task=os.environ.get('OBM_RENDER_ONLY_TASK')
    for task in [f'OBM-{n:03d}' for n in range(31,51)]:
        if only_task and task!=only_task:continue
        for variant in ['input','reference']:
            folder=ROOT/'tasks'/task/'input' if variant=='input' else ROOT/'private'/'reference'/task
            if not only_documents and list(folder.glob('*.pptx')):slides(task,variant)
            if not only_slides and list(folder.glob('*.docx')):document(task,variant)
