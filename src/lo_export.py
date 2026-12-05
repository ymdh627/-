"""LibreOffice(UNO)로 PDF를 내보낸다.

LibreOffice는 한글과 숫자·로마자 사이에 자동으로 간격을 넣는다('2 부', '( 일 )').
PowerPoint에는 없는 동작이라, 모든 문단에서 이 간격(ParaIsCharacterDistance)을 끄고 내보낸다.
UNO를 쓸 수 없으면 일반 변환으로 돌아간다.
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

SCRIPT = r'''
import sys, time, uno
from com.sun.star.beans import PropertyValue

def prop(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p

src, dst, port = sys.argv[1], sys.argv[2], sys.argv[3]
local = uno.getComponentContext()
resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
ctx = None
for _ in range(60):
    try:
        ctx = resolver.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext"); break
    except Exception:
        time.sleep(0.5)
smgr = ctx.ServiceManager
desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(src), "_blank", 0, (prop("Hidden", True),))

def fix_text(shape):
    try:
        if shape.supportsService("com.sun.star.drawing.GroupShape"):
            for i in range(shape.getCount()):
                fix_text(shape.getByIndex(i))
            return
    except Exception:
        pass
    try:
        text = shape.getText()
    except Exception:
        return
    try:
        en = text.createEnumeration()
        while en.hasMoreElements():
            para = en.nextElement()
            try:
                para.setPropertyValue("ParaIsCharacterDistance", False)
            except Exception:
                pass
    except Exception:
        pass

pages = doc.getDrawPages()
for i in range(pages.getCount()):
    page = pages.getByIndex(i)
    for j in range(page.getCount()):
        fix_text(page.getByIndex(j))
doc.storeToURL(uno.systemPathToFileUrl(dst), (prop("FilterName", "impress_pdf_Export"),))
doc.close(True)
try:
    desktop.terminate()
except Exception:
    pass
'''


def export_pdf(pptx: Path, pdf: Path) -> bool:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return False
    port = str(2002 + os.getpid() % 1000)
    profile = Path("/tmp") / f"sermon-ppt-uno-{port}"
    proc = subprocess.Popen([soffice, f"-env:UserInstallation=file://{profile}", "--headless", "--invisible",
                             "--nologo", "--norestore", f"--accept=socket,host=127.0.0.1,port={port};urp;"],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        r = subprocess.run([sys.executable, "-c", SCRIPT, str(pptx.resolve()), str(pdf.resolve()), port],
                           capture_output=True, text=True, timeout=600)
        return r.returncode == 0 and pdf.exists()
    except Exception:
        return False
    finally:
        try:
            proc.wait(timeout=20)
        except subprocess.TimeoutExpired:
            proc.kill()
