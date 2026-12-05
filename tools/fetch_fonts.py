#!/usr/bin/env python3
"""설교 PPT에 쓰는 글꼴을 fonts/ 폴더로 내려받는다.

모두 SIL Open Font License(OFL) 글꼴이다. 이미 받은 파일은 건너뛴다.

    python3 tools/fetch_fonts.py            # 내려받기
    python3 tools/fetch_fonts.py --install  # 내려받은 뒤 ~/.fonts 에 설치하고 fc-cache 실행
"""
from __future__ import annotations

import argparse
import io
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent.parent
FONT_DIR = ROOT / "fonts"

# Google Fonts css2 API는 오래된 User-Agent에 대해 웨이트별 정적 TTF 주소를 돌려준다.
GOOGLE_FAMILIES = {
    # family: [(css2 축 표기, 저장 파일명)]
    "Noto Serif KR": [
        ("wght@400", "NotoSerifKR-Regular.ttf"),
        ("wght@600", "NotoSerifKR-SemiBold.ttf"),
        ("wght@700", "NotoSerifKR-Bold.ttf"),
        ("wght@900", "NotoSerifKR-Black.ttf"),
    ],
    "Cormorant Garamond": [
        ("ital,wght@1,500", "CormorantGaramond-MediumItalic.ttf"),
        ("ital,wght@1,600", "CormorantGaramond-SemiBoldItalic.ttf"),
        ("wght@500", "CormorantGaramond-Medium.ttf"),
    ],
    "Gentium Plus": [
        ("wght@400", "GentiumPlus-Regular.ttf"),
        ("ital,wght@1,400", "GentiumPlus-Italic.ttf"),
    ],
    "Noto Serif Hebrew": [
        ("wght@500", "NotoSerifHebrew-Medium.ttf"),
    ],
}

PRETENDARD_VERSION = "1.3.9"
PRETENDARD_WEIGHTS = ["Regular", "Medium", "SemiBold", "Bold", "ExtraBold"]
PRETENDARD_URL = "https://cdn.jsdelivr.net/npm/pretendard@{v}/dist/public/static/Pretendard-{w}.otf"

EZRA_URL = "https://software.sil.org/downloads/r/ezra/EzraSIL-2.51.zip"

UA_OLD = "Mozilla/4.0"  # 오래된 UA → 정적 TTF 주소를 받는다 (MSIE를 넣으면 EOT가 온다)


def _get(url: str, **kw) -> requests.Response:
    r = requests.get(url, timeout=120, **kw)
    r.raise_for_status()
    return r


def fetch_google() -> None:
    for family, variants in GOOGLE_FAMILIES.items():
        for axis, fname in variants:
            dest = FONT_DIR / fname
            if dest.exists():
                continue
            css_url = f"https://fonts.googleapis.com/css2?family={family.replace(' ', '+')}:{axis}"
            css = _get(css_url, headers={"User-Agent": UA_OLD}).text
            urls = re.findall(r"url\((https://[^)]+\.ttf)\)", css)
            if not urls:
                print(f"  [건너뜀] {family} {axis}: TTF 주소를 찾지 못함", file=sys.stderr)
                continue
            dest.write_bytes(_get(urls[0]).content)
            print(f"  받음 {fname}")


def fetch_pretendard() -> None:
    for w in PRETENDARD_WEIGHTS:
        dest = FONT_DIR / f"Pretendard-{w}.otf"
        if dest.exists():
            continue
        dest.write_bytes(_get(PRETENDARD_URL.format(v=PRETENDARD_VERSION, w=w)).content)
        print(f"  받음 {dest.name}")


def fetch_ezra() -> None:
    dest = FONT_DIR / "SILEOT.ttf"
    if dest.exists():
        return
    z = zipfile.ZipFile(io.BytesIO(_get(EZRA_URL).content))
    for name in z.namelist():
        if name.endswith("SILEOT.ttf"):
            dest.write_bytes(z.read(name))
            print("  받음 SILEOT.ttf (Ezra SIL)")


def install() -> None:
    target = Path.home() / ".fonts"
    target.mkdir(exist_ok=True)
    for f in FONT_DIR.iterdir():
        if f.suffix.lower() in {".ttf", ".otf"}:
            shutil.copy2(f, target / f.name)
    if shutil.which("fc-cache"):
        subprocess.run(["fc-cache", "-f"], check=False, stdout=subprocess.DEVNULL)
    print(f"  설치함 → {target}")


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--install", action="store_true", help="~/.fonts 에 복사하고 fc-cache 실행")
    args = ap.parse_args()
    FONT_DIR.mkdir(exist_ok=True)
    print("글꼴 내려받기…")
    failed = []
    for step in (fetch_google, fetch_pretendard, fetch_ezra):
        try:
            step()
        except Exception as e:  # 네트워크 실패가 전체를 멈추지 않게 한다
            failed.append(f"{step.__name__}: {e}")
    if args.install:
        install()
    for f in failed:
        print(f"  [실패] {f}", file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
