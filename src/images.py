"""이미지 수집·가공 (§6).

- 배경: 네이비 비네팅 + 아주 옅은 필름 그레인 (그라데이션 띠 현상도 함께 막는다)
- 사진: 비율 맞춤 자르기 → 채도 낮추기 → 네이비 듀오톤 → 텍스트 쪽으로 배경색 페이드 → 그레인
- 수집: Wikimedia Commons API (라이선스 메타데이터를 credits.json에 기록)
"""
from __future__ import annotations

import hashlib
import json
import re
import sys
import time
from datetime import date
from pathlib import Path

import numpy as np
import requests
from PIL import Image, ImageEnhance, ImageFilter, ImageOps

from .theme import Theme

ROOT = Path(__file__).resolve().parent.parent
UA = "sermon-ppt/0.1 (church worship slides; python-requests)"


def _hex(h: str) -> np.ndarray:
    h = h.lstrip("#")
    return np.array([int(h[i:i + 2], 16) for i in (0, 2, 4)], dtype=np.float32)


def _grain(h: int, w: int, amount: float, seed: int = 7) -> np.ndarray:
    rng = np.random.default_rng(seed)
    g = rng.normal(0, 1, (h, w)).astype(np.float32)
    # 아주 살짝 뭉개서 디지털 노이즈보다 필름 입자처럼
    gi = Image.fromarray(((g * 40) + 128).clip(0, 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(0.6))
    g = (np.asarray(gi, dtype=np.float32) - 128) / 40
    return g[..., None] * amount


# ─── 배경 ─────────────────────────────────────────────────────────────────────

def make_background(theme: Theme, dest: Path, size=(1920, 1080), grain: float = 2.2) -> Path:
    if dest.exists():
        return dest
    w, h = size
    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    # 중심을 약간 왼쪽 위로 (텍스트가 놓이는 자리가 살짝 밝게)
    cx, cy = w * 0.42, h * 0.45
    d = np.sqrt(((xx - cx) / (w * 0.75)) ** 2 + ((yy - cy) / (h * 0.85)) ** 2)
    t = np.clip(d, 0, 1) ** 1.6
    center, base, edge = _hex(theme.palette.bg_center), _hex(theme.palette.bg), _hex(theme.palette.bg_edge)
    # center → base → edge 두 구간 보간
    t3 = t[..., None]
    img = np.where(t3 < 0.5, center + (base - center) * (t3 / 0.5), base + (edge - base) * ((t3 - 0.5) / 0.5))
    img = img + _grain(h, w, grain)
    dest.parent.mkdir(parents=True, exist_ok=True)
    Image.fromarray(img.clip(0, 255).astype(np.uint8)).save(dest, quality=93, subsampling=0)
    return dest


# ─── 사진 가공 ────────────────────────────────────────────────────────────────

def cover_crop(im: Image.Image, w: int, h: int, focus=(0.5, 0.5)) -> Image.Image:
    """비율을 지키며 상자를 꽉 채우도록 자른다(늘이거나 찌그러뜨리지 않는다)."""
    sw, sh = im.size
    scale = max(w / sw, h / sh)
    nw, nh = int(round(sw * scale)), int(round(sh * scale))
    im = im.resize((nw, nh), Image.LANCZOS)
    fx, fy = focus
    left = int(np.clip(fx * nw - w / 2, 0, nw - w))
    top = int(np.clip(fy * nh - h / 2, 0, nh - h))
    return im.crop((left, top, left + w, top + h))


def treat_photo(
    src: Path,
    dest: Path,
    theme: Theme,
    size: tuple[int, int],
    focus=(0.5, 0.5),
    saturation: float = 0.18,
    duotone: float = 0.55,
    brightness: float = 0.9,
    fade: str | None = "left",        # 텍스트가 놓이는 쪽: left/right/bottom/None
    fade_extent: float = 0.45,
    grain: float = 3.0,
    overlay: float = 0.4,             # 네이비 오버레이 (0.4~0.6)
) -> Path:
    """사진을 테마에 맞게 가공한다.

    네이비 오버레이는 그림에 구워 넣고, 글자 쪽 가장자리는 투명하게(PNG 알파) 사라지게 해서
    배경의 비네팅과 이음매 없이 섞이게 한다. fade가 없으면 JPEG로 저장한다.
    """
    im = Image.open(src)
    im = ImageOps.exif_transpose(im).convert("RGB")
    w, h = size
    im = cover_crop(im, w, h, focus)
    im = ImageEnhance.Color(im).enhance(saturation)
    arr = np.asarray(im, dtype=np.float32)
    # 네이비 듀오톤: 어두운 곳은 배경 남색, 밝은 곳은 아이보리
    lum = (arr @ np.array([0.299, 0.587, 0.114], dtype=np.float32))[..., None] / 255.0
    dark, light = _hex(theme.palette.bg_edge), _hex("#D8D0C0")
    duo = dark + (light - dark) * lum
    arr = arr * (1 - duotone) + duo * duotone
    arr *= brightness
    bg = _hex(theme.palette.bg)
    arr = arr * (1 - overlay) + bg * overlay
    arr = arr + _grain(h, w, grain, seed=int(hashlib.md5(str(src).encode()).hexdigest()[:6], 16))
    rgb_ = arr.clip(0, 255).astype(np.uint8)
    dest.parent.mkdir(parents=True, exist_ok=True)
    if not fade:
        Image.fromarray(rgb_).save(dest.with_suffix(".jpg"), quality=92, subsampling=0)
        return dest.with_suffix(".jpg")
    if fade in ("left", "right"):
        x = np.linspace(0, 1, w, dtype=np.float32)
        if fade == "right":
            x = x[::-1]
        a = np.clip(x / fade_extent, 0, 1)
        a = np.broadcast_to((a * a * (3 - 2 * a))[None, :], (h, w))
    else:
        y = np.linspace(1, 0, h, dtype=np.float32)
        a = np.clip(y / fade_extent, 0, 1)
        a = np.broadcast_to((a * a * (3 - 2 * a))[:, None], (h, w))
    alpha = (a * 255).astype(np.uint8)
    out = dest.with_suffix(".png")
    Image.fromarray(np.dstack([rgb_, alpha]), "RGBA").save(out, optimize=True)
    return out


def brightness_sim(src: Path, dest: Path, gain: float = 1.15, lift: float = 18) -> Path:
    """프로젝터 시뮬레이션: 밝기 +15%와 검정 들뜸(black lift). 어두운 남색이 회색으로 뜨는 현상을 흉내 낸다."""
    arr = np.asarray(Image.open(src).convert("RGB"), dtype=np.float32)
    arr = arr * gain + lift * (1 - arr / 255.0)
    Image.fromarray(arr.clip(0, 255).astype(np.uint8)).save(dest)
    return dest


# ─── 수집: Wikimedia Commons ─────────────────────────────────────────────────

_S = requests.Session()
_S.headers["User-Agent"] = UA


def _get_retry(url: str, params: dict | None = None, timeout=60, tries: int = 8) -> requests.Response:
    """429(요청 제한)이면 retry-after 만큼 기다렸다가 다시 시도한다."""
    for attempt in range(tries):
        r = _S.get(url, params=params, timeout=timeout)
        if r.status_code == 429:
            wait = min(int(r.headers.get("retry-after", 5)) + attempt * 2, 30)
            print(f"  Wikimedia 요청 제한 — {wait}초 뒤 다시 시도 ({attempt + 1}/{tries})", file=sys.stderr)
            time.sleep(wait)
            continue
        r.raise_for_status()
        return r
    raise RuntimeError("Wikimedia 요청 제한(429)이 계속됨. 잠시 뒤 다시 실행하세요.")


def _api(params: dict) -> dict:
    return _get_retry("https://commons.wikimedia.org/w/api.php", {"format": "json", **params}, timeout=30).json()


def _strip_html(s: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", s or "")).strip()


def commons_info(title: str) -> dict:
    if not title.startswith("File:"):
        title = "File:" + title
    d = _api({"action": "query", "titles": title, "prop": "imageinfo",
              "iiprop": "url|size|extmetadata|mime", "iiurlwidth": 2400,
              "iiextmetadatafilter": "LicenseShortName|LicenseUrl|Artist|Credit|DateTimeOriginal|ObjectName|UsageTerms"})
    page = next(iter(d["query"]["pages"].values()))
    if "imageinfo" not in page:
        raise FileNotFoundError(title)
    ii = page["imageinfo"][0]
    m = ii.get("extmetadata", {})
    g = lambda k: _strip_html(m.get(k, {}).get("value", ""))
    return {
        "title": page["title"], "url": ii["url"].split("?")[0], "page": ii.get("descriptionurl", ""),
        # 원본 대신 서버가 만든 썸네일(가로 최대 2400px)을 받는다 — Wikimedia가 자동 수집에 권하는 방식
        "thumb": (ii.get("thumburl") or ii["url"]).split("?")[0],
        "width": ii["width"], "height": ii["height"], "mime": ii.get("mime"),
        "license": g("LicenseShortName"), "license_url": g("LicenseUrl"),
        "author": g("Artist"), "credit": g("Credit"), "date": g("DateTimeOriginal"), "name": g("ObjectName"),
    }


SAFE_LICENSES = re.compile(r"^(public domain|pd|cc0|cc[- ]by(-sa)?[- ]\d|cc by(-sa)? \d)", re.I)


def fetch_commons(title: str, credits_path: Path, raw_dir: Path, review_dir: Path, used_on: str = "") -> tuple[Path, dict]:
    """Commons 파일을 내려받고 credits.json에 기록한다. 라이선스가 불확실하면 _review/로 보낸다."""
    cache = raw_dir / ".commons_meta.json"
    meta = json.loads(cache.read_text(encoding="utf-8")) if cache.exists() else {}
    key = title if title.startswith("File:") else "File:" + title
    if key not in meta:
        meta[key] = commons_info(title)
        raw_dir.mkdir(parents=True, exist_ok=True)
        cache.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    info = meta[key]
    ok = bool(SAFE_LICENSES.match(info["license"] or ""))
    folder = raw_dir if ok else review_dir
    folder.mkdir(parents=True, exist_ok=True)
    ext = Path(info["url"]).suffix.lower() or ".jpg"
    fname = re.sub(r"[^\w.-]+", "_", info["title"].removeprefix("File:"))
    fname = Path(fname).stem[:80] + ext
    dest = folder / fname
    if not dest.exists():
        dest.write_bytes(_get_retry(info.get("thumb") or info["url"], timeout=120).content)
    record = {
        "file": str(dest.resolve().relative_to(ROOT)), "source": "Wikimedia Commons", "source_url": info["page"] or info["url"],
        "author": info["author"], "license": info["license"], "license_url": info["license_url"],
        "title": info["name"] or info["title"], "date": info["date"], "collected": date.today().isoformat(),
        "width": info["width"], "height": info["height"], "used_on": used_on, "status": "ok" if ok else "review",
    }
    add_credit(credits_path, record)
    return dest, record


def add_credit(credits_path: Path, record: dict) -> None:
    data = json.loads(credits_path.read_text(encoding="utf-8")) if credits_path.exists() else []
    data = [d for d in data if d.get("file") != record["file"]] + [record]
    credits_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def credit_line(rec: dict) -> str:
    """사진 아래 14pt 크레딧 한 줄: 저작자, 제목 · 출처 (라이선스)"""
    who = rec.get("author") or "작자 미상"
    title = re.sub(r"\s*\([^)]*\)\s*$", "", rec.get("title") or "").removeprefix("File:")
    title = re.sub(r"\.(jpe?g|png|tiff?)$", "", title, flags=re.I)
    src = {"The Metropolitan Museum of Art (Open Access)": "The Met"}.get(rec.get("source", ""), rec.get("source", ""))
    lic = rec.get("license") or ""
    lic = "CC0" if lic.startswith("CC0") else lic
    head = f"{who}, {title}" if title else who
    tail = " ".join(b for b in (src, f"({lic})" if lic else "") if b)
    return f"{head} · {tail}" if tail else head


# ─── 수집: 메트로폴리탄 미술관 Open Access (CC0) ─────────────────────────────

def fetch_met(object_id: int, credits_path: Path, raw_dir: Path, review_dir: Path, used_on: str = "") -> tuple[Path, dict]:
    """Met Collection API. isPublicDomain=True 인 작품만 쓴다(Open Access, CC0)."""
    meta = _S.get(f"https://collectionapi.metmuseum.org/public/collection/v1/objects/{object_id}", timeout=30)
    meta.raise_for_status()
    d = meta.json()
    ok = bool(d.get("isPublicDomain")) and bool(d.get("primaryImage"))
    folder = raw_dir if ok else review_dir
    folder.mkdir(parents=True, exist_ok=True)
    dest = folder / f"met_{object_id}{Path(d.get('primaryImage') or '.jpg').suffix or '.jpg'}"
    if ok and not dest.exists():
        r = _S.get(d["primaryImage"], timeout=120)
        r.raise_for_status()
        dest.write_bytes(r.content)
    w = h = None
    if dest.exists():
        with Image.open(dest) as im:
            w, h = im.size
    who = d.get("artistDisplayName") or "작자 미상"
    record = {
        "file": str(dest.resolve().relative_to(ROOT)), "source": "The Metropolitan Museum of Art (Open Access)",
        "source_url": d.get("objectURL", ""), "author": who, "license": "CC0 (Public Domain)" if ok else "확인 필요",
        "license_url": "https://www.metmuseum.org/policies/image-resources",
        "title": f"{d.get('title', '')} ({d.get('objectDate', '')})".strip(), "date": d.get("objectDate", ""),
        "collected": date.today().isoformat(), "width": w, "height": h, "used_on": used_on,
        "status": "ok" if ok else "review",
    }
    add_credit(credits_path, record)
    return dest, record
