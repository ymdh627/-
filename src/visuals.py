"""코드로 그리는 시각 자료: 지도 (§8).

지도: Natural Earth(퍼블릭 도메인) 육지·호수·강 + OpenBible.info 고대 지명 좌표(CC BY 4.0).
색은 테마 팔레트 안에서만, 선은 가늘게. 사람·동물은 그리지 않는다.
차트·표·타임라인은 PowerPoint 네이티브 개체로 만든다(layouts/data.py).
"""
from __future__ import annotations

import json
import math
from pathlib import Path

import numpy as np
import requests
from PIL import Image, ImageDraw, ImageFilter, ImageFont

from .textfit import _find
from .theme import Theme

ROOT = Path(__file__).resolve().parent.parent
CACHE = ROOT / ".cache" / "geo"
NE = "https://raw.githubusercontent.com/nvkelso/natural-earth-vector/master/geojson/ne_{res}_{layer}.geojson"
OPENBIBLE = "https://raw.githubusercontent.com/openbibleinfo/Bible-Geocoding-Data/main/data/ancient.jsonl"


def _get(url: str, dest: Path) -> Path:
    if not dest.exists():
        dest.parent.mkdir(parents=True, exist_ok=True)
        r = requests.get(url, timeout=180, headers={"User-Agent": "sermon-ppt/0.1"})
        r.raise_for_status()
        dest.write_bytes(r.content)
    return dest


def _layer(layer: str, res: str) -> dict:
    p = _get(NE.format(res=res, layer=layer), CACHE / f"ne_{res}_{layer}.geojson")
    return json.loads(p.read_text(encoding="utf-8"))


def openbible_place(name: str) -> tuple[float, float] | None:
    """OpenBible.info ancient.jsonl 에서 영어 지명으로 (위도, 경도)를 찾는다."""
    p = _get(OPENBIBLE, CACHE / "openbible_ancient.jsonl")
    want = name.lower()
    for line in p.read_text(encoding="utf-8").splitlines():
        d = json.loads(line)
        if d.get("friendly_id", "").lower() == want:
            for ident in d.get("identifications", []):
                for res in ident.get("resolutions", []):
                    ll = res.get("lonlat")
                    if ll:
                        lon, lat = map(float, ll.split(","))
                        return lat, lon
    return None


def _hex(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def render_map(spec: dict, dest: Path, theme: Theme, size=(1190, 1080)) -> Path:
    """spec: {bbox: [서경, 남위, 동경, 북위], places: [{name, label, lat?, lon?, main?}], route: [name,...], res: '10m'}"""
    w, h = size
    lon0, lat0, lon1, lat1 = spec.get("bbox", [34.0, 29.5, 37.0, 33.6])
    k = math.cos(math.radians((lat0 + lat1) / 2))

    def proj(lon, lat):
        # 등장방형 + 위도 보정, 상자에 맞춰 가운데
        sx = w / ((lon1 - lon0) * k)
        sy = h / (lat1 - lat0)
        s = min(sx, sy)
        ox = (w - (lon1 - lon0) * k * s) / 2
        oy = (h - (lat1 - lat0) * s) / 2
        return ox + (lon - lon0) * k * s, oy + (lat1 - lat) * s

    p = theme.palette
    sea = tuple(int(c * 0.85) for c in _hex(p.bg_edge))
    land = _hex("#1A2B44")
    im = Image.new("RGB", (w, h), sea)
    d = ImageDraw.Draw(im)
    res = spec.get("res", "10m")

    def polys(geom):
        if geom["type"] == "Polygon":
            yield geom["coordinates"]
        elif geom["type"] == "MultiPolygon":
            yield from geom["coordinates"]

    def lines(geom):
        if geom["type"] == "LineString":
            yield geom["coordinates"]
        elif geom["type"] == "MultiLineString":
            yield from geom["coordinates"]

    for f in _layer("land", res)["features"]:
        for poly in polys(f["geometry"]):
            ring = [proj(x, y) for x, y in poly[0]]
            if len(ring) > 2:
                d.polygon(ring, fill=land)
    for f in _layer("lakes", res)["features"]:
        for poly in polys(f["geometry"]):
            d.polygon([proj(x, y) for x, y in poly[0]], fill=sea)
    for f in _layer("rivers_lake_centerlines", res)["features"]:
        for ln in lines(f["geometry"]):
            d.line([proj(x, y) for x, y in ln], fill=_hex("#2C4260"), width=3)
    # 해안선을 가늘게
    edge = im.filter(ImageFilter.FIND_EDGES).convert("L").point(lambda v: 255 if v > 10 else 0)
    im.paste(_hex("#3A5272"), mask=edge)
    d = ImageDraw.Draw(im)

    fpath = _find("Pretendard-Medium.otf")
    fbold = _find("NotoSerifKR-SemiBold.ttf")
    f_small = ImageFont.truetype(str(fpath), 44) if fpath else ImageFont.load_default()
    f_main = ImageFont.truetype(str(fbold), 52) if fbold else f_small

    pts = {}
    for pl in spec.get("places", []):
        lat, lon = pl.get("lat"), pl.get("lon")
        if lat is None:
            got = openbible_place(pl["name"])
            if not got:
                continue
            lat, lon = got
        pts[pl["name"]] = (proj(lon, lat), pl)
    route = [pts[n][0] for n in spec.get("route", []) if n in pts]
    if len(route) > 1:
        d.line(route, fill=_hex(p.gold), width=4, joint="curve")
    for name, ((x, y), pl) in pts.items():
        main = pl.get("main", False)
        r = 11 if main else 7
        d.ellipse([x - r, y - r, x + r, y + r], fill=_hex(p.gold if main else p.text))
        label = pl.get("label", name)
        font = f_main if main else f_small
        dx = pl.get("dx", 18)
        anchor = "lm" if dx >= 0 else "rm"
        d.text((x + dx, y + pl.get("dy", 0)), label, font=font, fill=_hex(p.text if main else p.sub), anchor=anchor)
    # 아주 옅은 그레인
    arr = np.asarray(im, dtype=np.float32) + np.random.default_rng(3).normal(0, 2.0, (h, w, 1))
    dest.parent.mkdir(parents=True, exist_ok=True)
    Image.fromarray(arr.clip(0, 255).astype(np.uint8)).save(dest)
    return dest
