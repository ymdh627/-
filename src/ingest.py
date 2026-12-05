"""설교 원고 읽기 (§1): .docx .md .txt .pdf .hwp → 문단 목록 + 원고 속 성경 장절 후보.

    python3 -m src.ingest input/원고.docx          # analysis/manuscript.txt, analysis/refs_found.txt 생성
"""
from __future__ import annotations

import re
import shutil
import subprocess
import sys
from pathlib import Path

from .bible import _NAME2NUM, parse_ref
from .keywords import scan_myths

ROOT = Path(__file__).resolve().parent.parent


def read_text(path: Path) -> str:
    ext = path.suffix.lower()
    if ext in (".txt", ".md"):
        return path.read_text(encoding="utf-8", errors="replace")
    if ext == ".docx":
        import docx
        return "\n".join(p.text for p in docx.Document(str(path)).paragraphs)
    if ext == ".pdf":
        from pypdf import PdfReader
        return "\n".join((pg.extract_text() or "") for pg in PdfReader(str(path)).pages)
    if ext == ".hwp":
        exe = shutil.which("hwp5txt")
        if not exe:
            raise SystemExit("HWP를 읽으려면 pyhwp가 필요합니다 (pip install pyhwp). "
                             "변환이 어려우면 한글에서 docx나 PDF로 저장해 주세요.")
        r = subprocess.run([exe, str(path)], capture_output=True, text=True)
        if r.returncode != 0 or not r.stdout.strip():
            raise SystemExit("HWP 변환에 실패했습니다. 한글에서 docx나 PDF로 저장해 주세요.")
        return r.stdout
    raise SystemExit(f"지원하지 않는 형식: {ext}")


def paragraphs(text: str) -> list[str]:
    paras = [re.sub(r"\s+", " ", p).strip() for p in re.split(r"\n\s*\n|\n(?=\s*[0-9가-힣①-⑩Ⅰ-Ⅹ]\.?\s)", text)]
    return [p for p in paras if p]


_BOOKS = sorted(_NAME2NUM, key=len, reverse=True)
_BOOK_RE = "|".join(re.escape(b) for b in _BOOKS if re.match(r"[가-힣]", b))
REF_IN_TEXT = re.compile(rf"(?<![가-힣])({_BOOK_RE})\s*(\d+)\s*[:장]\s*(\d+(?:\s*[-~–]\s*\d+)?(?:\s*,\s*\d+)*)\s*절?")


def find_refs(paras: list[str]) -> list[tuple[int, str]]:
    """(문단 번호, 장절) — 원고에 언급된 모든 구절 후보. 사람이 확인해야 한다(예: '시 1편' 같은 표기)."""
    out = []
    for i, p in enumerate(paras, 1):
        for m in REF_IN_TEXT.finditer(p):
            s = f"{m.group(1)} {m.group(2)}:{m.group(3).replace(' ', '')}"
            try:
                out.append((i, parse_ref(s).label()))
            except ValueError:
                pass
    return out


def main(argv=None) -> int:
    args = argv or sys.argv[1:]
    if not args:
        print(__doc__)
        return 1
    src = Path(args[0])
    paras = paragraphs(read_text(src))
    out = ROOT / "analysis"
    out.mkdir(exist_ok=True)
    (out / "manuscript.txt").write_text("\n\n".join(f"[{i}] {p}" for i, p in enumerate(paras, 1)), encoding="utf-8")
    refs = find_refs(paras)
    (out / "refs_found.txt").write_text("\n".join(f"문단 {i}: {r}" for i, r in refs), encoding="utf-8")
    print(f"문단 {len(paras)}개, 장절 {len(refs)}개 → analysis/manuscript.txt, analysis/refs_found.txt")
    for msg in scan_myths("\n".join(paras)):
        print("[원어 설명 확인 필요]", msg)
    return 0


if __name__ == "__main__":
    sys.exit(main())
