"""미리보기: LibreOffice(headless) → PDF → PNG, 프로젝터 밝기 시뮬레이션, 한눈에 보기(contact sheet)."""
from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

from .images import brightness_sim
from .textfit import _find


def to_pdf(pptx: Path, outdir: Path) -> Path:
    outdir.mkdir(parents=True, exist_ok=True)
    from .lo_export import export_pdf
    pdf = outdir / (pptx.stem + ".pdf")
    if export_pdf(pptx, pdf):  # 한글·숫자 사이 자동 간격을 끈 PDF
        return pdf
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice(soffice)가 없어 PDF를 만들 수 없음")
    profile = Path("/tmp") / "sermon-ppt-lo-profile"
    subprocess.run([soffice, f"-env:UserInstallation=file://{profile}", "--headless", "--convert-to", "pdf",
                    "--outdir", str(outdir), str(pptx)], check=True, capture_output=True, timeout=600)
    pdf = outdir / (pptx.stem + ".pdf")
    if not pdf.exists():
        raise RuntimeError("PDF 변환 실패")
    return pdf


def to_pngs(pdf: Path, outdir: Path, dpi: int = 96) -> list[Path]:
    if outdir.exists():
        for f in outdir.glob("slide-*.png"):
            f.unlink()
    outdir.mkdir(parents=True, exist_ok=True)
    subprocess.run(["pdftoppm", "-png", "-r", str(dpi), str(pdf), str(outdir / "slide")], check=True, timeout=600)
    files = sorted(outdir.glob("slide-*.png"))
    # slide-01.png 식으로 이름을 맞춘다
    out = []
    for i, f in enumerate(files, 1):
        dest = outdir / f"slide-{i:02d}.png"
        if f != dest:
            f.rename(dest)
        out.append(dest)
    return out


def projector_sims(pngs: list[Path], outdir: Path) -> list[Path]:
    outdir.mkdir(parents=True, exist_ok=True)
    return [brightness_sim(p, outdir / p.name) for p in pngs]


def contact_sheet(pngs: list[Path], dest: Path, labels: list[str] | None = None, cols: int = 3, thumb_w: int = 600) -> Path:
    if not pngs:
        return dest
    ims = [Image.open(p).convert("RGB") for p in pngs]
    tw = thumb_w
    th = int(ims[0].height * tw / ims[0].width)
    pad, lab = 24, 36
    rows = -(-len(ims) // cols)
    sheet = Image.new("RGB", (cols * tw + (cols + 1) * pad, rows * (th + lab) + (rows + 1) * pad), (24, 26, 30))
    d = ImageDraw.Draw(sheet)
    fp = _find("Pretendard-Medium.otf")
    font = ImageFont.truetype(str(fp), 20) if fp else ImageFont.load_default()
    for i, im in enumerate(ims):
        r, c = divmod(i, cols)
        x = pad + c * (tw + pad)
        y = pad + r * (th + lab + pad)
        sheet.paste(im.resize((tw, th), Image.LANCZOS), (x, y))
        text = f"{i + 1}" + (f"  {labels[i]}" if labels and i < len(labels) else "")
        d.text((x, y + th + 8), text, font=font, fill=(200, 200, 200))
    dest.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(dest)
    return dest
