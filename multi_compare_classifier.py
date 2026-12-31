"""
Multi-Acuan Compare + Polygon Classifier
- 1 file target (KML/KMZ): sumur yang mau dicek.
- 1-10 acuan, tiap acuan 1-8 file KML/KMZ, judul kolom bisa diatur.
- Output per acuan: Nama terdekat | File sumber | (Info dari nama) | Jarak (m) | Status Overlap
- Polygon classifier opsional (1-5 polygon, rule Dalam/Luar/Info).
- Download Excel (format seperti rekap) + KMZ (target & sumur acuan terdekat).
"""
import io
import os
import zipfile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from shapely.geometry import Point, Polygon
from shapely.ops import unary_union

MAX_ACUAN = 10
MAX_FILE_PER_ACUAN = 8
MAX_POLYGON = 5

# ── PARSING ──────────────────────────────────────────────────────────────────


def _local(tag):
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def _child(el, name):
    for c in el:
        if _local(c.tag) == name:
            return c
    return None


def _iter(el, name):
    for c in el.iter():
        if _local(c.tag) == name:
            yield c


def file_label(name):
    base = os.path.splitext(os.path.basename(name))[0]
    return base.replace("_", " ").strip()


def read_kml_bytes(name, raw):
    """Ambil isi .kml dari file KML atau KMZ."""
    if name.lower().endswith(".kmz"):
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            kmls = [n for n in z.namelist() if n.lower().endswith(".kml")]
            if not kmls:
                raise ValueError(f"Tidak ada .kml di dalam {name}")
            kmls.sort(key=lambda n: (n.count("/"), n != "doc.kml"))
            return z.read(kmls[0])
    return raw


def parse_points(kml_bytes):
    """Semua Placemark titik → list dict {name, lat, lon, lat_str, lon_str}."""
    root = ET.fromstring(kml_bytes)
    out = []
    for pm in _iter(root, "Placemark"):
        name_el = _child(pm, "name")
        name = (name_el.text or "").strip() if name_el is not None else ""
        if not name:  # cadangan dari ExtendedData
            for sd in list(_iter(pm, "SimpleData")) + list(_iter(pm, "Data")):
                key = (sd.get("name") or "").lower()
                val = sd.text if _local(sd.tag) == "SimpleData" else (
                    _child(sd, "value").text if _child(sd, "value") is not None else "")
                if key in ("no_sumur", "name", "name_1", "nama", "nama_sumur") and val:
                    name = val.strip()
                    break
        pt = None
        for p in _iter(pm, "Point"):
            pt = _child(p, "coordinates")
            break
        if pt is None or not (pt.text or "").strip():
            continue
        parts = pt.text.strip().split()[0].split(",")
        if len(parts) < 2:
            continue
        try:
            lon, lat = float(parts[0]), float(parts[1])
        except ValueError:
            continue
        out.append({"name": name, "lat": lat, "lon": lon,
                    "lat_str": parts[1].strip(), "lon_str": parts[0].strip()})
    return out


def parse_polygons(kml_bytes):
    """Semua Polygon (termasuk lubang/innerBoundary) → shapely geometry gabungan."""
    root = ET.fromstring(kml_bytes)

    def ring(el):
        c = next(_iter(el, "coordinates"), None)
        pts = []
        for tok in (c.text or "").split() if c is not None else []:
            p = tok.split(",")
            if len(p) >= 2:
                try:
                    pts.append((float(p[0]), float(p[1])))
                except ValueError:
                    pass
        return pts

    polys = []
    for pg in _iter(root, "Polygon"):
        outer = _child(pg, "outerBoundaryIs")
        if outer is None:
            continue
        shell = ring(outer)
        if len(shell) < 3:
            continue
        holes = [ring(h) for h in pg if _local(h.tag) == "innerBoundaryIs"]
        holes = [h for h in holes if len(h) >= 4]
        polys.append(Polygon(shell, holes).buffer(0))
    if not polys:
        return None
    return unary_union(polys)


# ── HITUNG JARAK ─────────────────────────────────────────────────────────────


def haversine_vec(lat, lon, lats, lons):
    R = 6_371_000.0
    p1, p2 = np.radians(lat), np.radians(lats)
    dphi = p2 - p1
    dl = np.radians(lons - lon)
    a = np.sin(dphi / 2) ** 2 + np.cos(p1) * np.cos(p2) * np.sin(dl / 2) ** 2
    return 2 * R * np.arcsin(np.sqrt(np.clip(a, 0, 1)))


def split_name(name, delim, cut=""):
    """
    'BJ-829/BJE/BKU/0182 / Pompa Air', delim='/', cut=' / ' → ('BJ-829', 'BJE/BKU/0182').
    Bagian sebelum `delim` = nama sumur; sisanya = info (dipotong di `cut` kalau diisi).
    """
    if not delim or delim not in name:
        return name.strip(), ""
    head, rest = name.split(delim, 1)
    if cut and cut in rest:
        rest = rest.split(cut, 1)[0]
    return head.strip(), rest.strip()


def status_label(dist, ov_m, dekat_m):
    if dist <= ov_m:
        return "OVERLAP"
    if dekat_m and dist <= dekat_m:
        return f"DEKAT ({ov_m:g}-{dekat_m:g} m)"
    return "Tidak Overlap"


def nearest_for_acuan(targets, acuan):
    """
    acuan = {'title', 'points' (list dict + 'file'), 'ov_m', 'dekat_m', 'delim', 'info_title'}
    Return list hasil per target.
    """
    pts = acuan["points"]
    lats = np.array([p["lat"] for p in pts])
    lons = np.array([p["lon"] for p in pts])
    res = []
    for t in targets:
        d = haversine_vec(t["lat"], t["lon"], lats, lons)
        i = int(np.argmin(d))
        dmin = float(d[i])
        # titik lain di koordinat yang sama (≤ 0,5 m dari titik terdekat) → gabung file & nama
        same = np.where(haversine_vec(pts[i]["lat"], pts[i]["lon"], lats, lons) <= 0.5)[0]
        names, infos, files = [], [], []
        for k in same:
            nm, info = split_name(pts[k]["name"], acuan["delim"], acuan.get("cut", ""))
            for lst, v in ((names, nm), (infos, info), (files, pts[k]["file"])):
                if v and v not in lst:
                    lst.append(v)
        res.append({
            "name": ", ".join(names), "info": ", ".join(infos), "file": " / ".join(files),
            "dist": round(dmin, 1), "status": status_label(dmin, acuan["ov_m"], acuan["dekat_m"]),
            "lat": pts[i]["lat"], "lon": pts[i]["lon"],
        })
    return res


def build_result(targets, acuans, polygons):
    """DataFrame hasil + info kolom (untuk pewarnaan Excel)."""
    df = pd.DataFrame({
        "No": range(1, len(targets) + 1),
        "Nama Sumur": [t["name"] for t in targets],
        "Latitude": [t["lat"] for t in targets],
        "Longitude": [t["lon"] for t in targets],
    })
    status_cols, poly_cols, nearest_all = [], [], []
    for a in acuans:
        r = nearest_for_acuan(targets, a)
        nearest_all.append(r)
        T = a["title"]
        df[T] = [x["name"] for x in r]
        df[f"File {T}"] = [x["file"] for x in r]
        if a["delim"]:
            df[a["info_title"]] = [x["info"] for x in r]
        df[f"Jarak {T} (m)"] = [x["dist"] for x in r]
        df[f"Status Overlap {T}"] = [x["status"] for x in r]
        status_cols.append(f"Status Overlap {T}")

    # ringkasan overlap
    def ringkas(i):
        ov = [a["title"] for a, r in zip(acuans, nearest_all) if r[i]["status"] == "OVERLAP"]
        dk = [a["title"] for a, r in zip(acuans, nearest_all) if r[i]["status"].startswith("DEKAT")]
        if ov:
            return "Overlap: " + ", ".join(ov)
        if dk:
            return "Dekat: " + ", ".join(dk)
        return "Tidak Overlap"
    df["Kesimpulan Overlap"] = [ringkas(i) for i in range(len(targets))]

    if polygons:
        for p in polygons:
            col = p["name"]
            df[col] = ["Di dalam" if p["geom"].covers(Point(t["lon"], t["lat"])) else "Di luar"
                       for t in targets]
            poly_cols.append(col)

        def lolos(row):
            gagal = []
            for p in polygons:
                v = row[p["name"]]
                if p["rule"] == "Lolos jika Dalam" and v != "Di dalam":
                    gagal.append(f"di luar {p['name']}")
                elif p["rule"] == "Lolos jika Luar" and v != "Di luar":
                    gagal.append(f"di dalam {p['name']}")
            return ("LOLOS", "Memenuhi semua syarat") if not gagal else (
                "TIDAK LOLOS", "Gagal: " + ", ".join(gagal))
        lr = df.apply(lolos, axis=1)
        df["Status Spasial"] = [x[0] for x in lr]
        df["Keterangan Spasial"] = [x[1] for x in lr]
    return df, status_cols, poly_cols, nearest_all


# ── EXPORT EXCEL ─────────────────────────────────────────────────────────────

HDR = "1F4E78"
GREEN, YELLOW, RED = "C6EFCE", "FFEB9C", "FFC7CE"


def build_excel(df, status_cols, poly_cols, polygons, acuans, target_label, target_n):
    wb = Workbook()
    ws = wb.active
    ws.title = "Hasil"
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    rule_of = {p["name"]: p["rule"] for p in polygons or []}

    for j, col in enumerate(df.columns, 1):
        c = ws.cell(1, j, col)
        c.font = Font(bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor=HDR)
        c.alignment = center
        c.border = border
    ws.row_dimensions[1].height = 45

    for i, row in enumerate(df.itertuples(index=False), 2):
        for j, v in enumerate(row, 1):
            col = df.columns[j - 1]
            c = ws.cell(i, j, v)
            c.alignment = center
            c.border = border
            c.font = Font(size=10)
            if col in ("Latitude", "Longitude"):
                c.number_format = "0.0000000"
            fill = None
            if col in status_cols:
                fill = RED if v == "OVERLAP" else YELLOW if str(v).startswith("DEKAT") else GREEN
            elif col in poly_cols:
                rule = rule_of.get(col)
                if rule == "Lolos jika Dalam":
                    fill = GREEN if v == "Di dalam" else RED
                elif rule == "Lolos jika Luar":
                    fill = GREEN if v == "Di luar" else RED
            elif col == "Status Spasial":
                fill = GREEN if v == "LOLOS" else RED
                c.font = Font(size=10, bold=True)
            elif col == "Kesimpulan Overlap":
                fill = RED if str(v).startswith("Overlap") else YELLOW if str(v).startswith("Dekat") else GREEN
            if fill:
                c.fill = PatternFill("solid", fgColor=fill)

    for j, col in enumerate(df.columns, 1):
        longest = max([len(str(col)) // 2] + [len(str(v)) for v in df[col].tolist()])
        ws.column_dimensions[get_column_letter(j)].width = max(9, min(30, longest + 2))
    ws.column_dimensions["A"].width = 5
    ws.freeze_panes = "C2"

    # sheet pengaturan & statistik
    ws2 = wb.create_sheet("Pengaturan")
    rows = [("File Target", target_label), ("Jumlah Sumur Target", target_n), ("", "")]
    for a in acuans:
        rows.append((f"ACUAN: {a['title']}", ""))
        for f, n in a["files"]:
            rows.append(("   File", f"{f} ({n} titik)"))
        rows.append(("   Total titik acuan", len(a["points"])))
        rows.append(("   Batas Overlap (m)", f"≤ {a['ov_m']:g}"))
        rows.append(("   Batas Dekat (m)", f"{a['ov_m']:g} - {a['dekat_m']:g}" if a["dekat_m"] else "Tidak dipakai"))
        col = f"Status Overlap {a['title']}"
        for s, n in df[col].value_counts().items():
            rows.append((f"   Hasil: {s}", n))
        rows.append(("", ""))
    if polygons:
        rows.append(("POLYGON CLASSIFIER", ""))
        for p in polygons:
            rows.append((f"   {p['name']}", p["rule"]))
        for s, n in df["Status Spasial"].value_counts().items():
            rows.append((f"   Hasil: {s}", n))
    for r in rows:
        ws2.append(list(r))
        if r[0] and not r[0].startswith(" "):
            ws2.cell(ws2.max_row, 1).font = Font(bold=True)
    ws2.column_dimensions["A"].width = 32
    ws2.column_dimensions["B"].width = 60

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── EXPORT KMZ ───────────────────────────────────────────────────────────────

PIN_COLORS = ["ylw", "blu", "grn", "purple", "orange", "ltblu", "pink", "wht", "ylw", "blu"]
LINE_COLORS = ["ff00ffff", "ffff0000", "ff00ff00", "ffff00aa", "ff0080ff",
               "ffffff00", "ffff80ff", "ffffffff", "ff00ffff", "ffff0000"]


def build_kmz(targets, acuans, nearest_all):
    E = lambda s: escape(str(s))
    styles = ['<Style id="tgt"><IconStyle><Icon><href>http://maps.google.com/mapfiles/kml/paddle/red-circle.png</href></Icon></IconStyle></Style>']
    for k in range(len(acuans)):
        styles.append(f'<Style id="a{k}"><IconStyle><Icon><href>http://maps.google.com/mapfiles/kml/paddle/{PIN_COLORS[k]}-circle.png</href></Icon></IconStyle></Style>')
        styles.append(f'<Style id="l{k}"><LineStyle><color>{LINE_COLORS[k]}</color><width>2</width></LineStyle></Style>')
    body = ["<Folder><name>Sumur Target</name>"]
    for t in targets:
        body.append(f'<Placemark><name>{E(t["name"])}</name><styleUrl>#tgt</styleUrl>'
                    f'<Point><coordinates>{t["lon_str"]},{t["lat_str"]},0</coordinates></Point></Placemark>')
    body.append("</Folder>")
    for k, (a, res) in enumerate(zip(acuans, nearest_all)):
        body.append(f"<Folder><name>{E(a['title'])}</name>")
        seen = {}
        for t, r in zip(targets, res):
            key = (r["lat"], r["lon"])
            seen.setdefault(key, [r, []])[1].append(f"{t['name']} ({r['dist']} m, {r['status']})")
        for r, lst in seen.values():
            desc = f"File: {r['file']}\n" + (f"Info: {r['info']}\n" if r["info"] else "") + "Terdekat dari: " + "; ".join(lst)
            body.append(f'<Placemark><name>{E(r["name"])}</name><description>{E(desc)}</description>'
                        f'<styleUrl>#a{k}</styleUrl><Point><coordinates>{r["lon"]},{r["lat"]},0</coordinates></Point></Placemark>')
        body.append("<Folder><name>Garis jarak</name><visibility>0</visibility>")
        for t, r in zip(targets, res):
            body.append(f'<Placemark><visibility>0</visibility><name>{E(t["name"])} → {E(r["name"])} ({r["dist"]} m)</name>'
                        f'<styleUrl>#l{k}</styleUrl><LineString><tessellate>1</tessellate>'
                        f'<coordinates>{t["lon"]},{t["lat"]},0 {r["lon"]},{r["lat"]},0</coordinates></LineString></Placemark>')
        body.append("</Folder></Folder>")
    kml = ('<?xml version="1.0" encoding="UTF-8"?><kml xmlns="http://www.opengis.net/kml/2.2"><Document>'
           '<name>Hasil Compare Multi Acuan</name>' + "".join(styles) + "".join(body) + "</Document></kml>")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("doc.kml", kml)
    return buf.getvalue()


# ── RENDER PETA ──────────────────────────────────────────────────────────────

import math
from concurrent.futures import ThreadPoolExecutor
from functools import lru_cache

R_MERC = 6378137.0
HALF = math.pi * R_MERC
BASEMAPS = {
    # blankTile=false → Esri balas 404 (bukan gambar "Map data not yet available") kalau citra belum ada
    "Satelit (Esri World Imagery)": ("https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}?blankTile=false",
                                     "Basemap: Esri World Imagery", 19),
    "Satelit + Label Jalan (Esri)": ("https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}?blankTile=false",
                                     "Basemap: Esri World Imagery, Esri Reference", 19),
    "Topografi (Esri World Topo)": ("https://server.arcgisonline.com/ArcGIS/rest/services/World_Topo_Map/MapServer/tile/{z}/{y}/{x}?blankTile=false",
                                    "Basemap: Esri World Topographic", 19),
    "OpenStreetMap": ("https://tile.openstreetmap.org/{z}/{x}/{y}.png", "Basemap: © OpenStreetMap contributors", 19),
    "Tanpa basemap": (None, "", 0),
}
ESRI_LABELS = ("https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Transportation/MapServer/tile/{z}/{y}/{x}?blankTile=false",
               "https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile/{z}/{y}/{x}?blankTile=false")


def to_merc(lon, lat):
    x = np.radians(np.asarray(lon, float)) * R_MERC
    y = np.log(np.tan(np.pi / 4 + np.radians(np.asarray(lat, float)) / 2)) * R_MERC
    return x, y


def from_merc(x, y):
    lon = np.degrees(np.asarray(x, float) / R_MERC)
    lat = np.degrees(2 * np.arctan(np.exp(np.asarray(y, float) / R_MERC)) - np.pi / 2)
    return lon, lat


def _span_m(targets):
    lats = [t["lat"] for t in targets]
    lons = [t["lon"] for t in targets]
    return max(float(haversine_vec(min(lats), min(lons), np.array([max(lats)]), np.array([max(lons)]))[0]), 1.0)


def _is_placeholder(arr):
    """Tile 'Map data not yet available' / kosong: hampir tanpa warna dan seragam."""
    sat = (arr.max(axis=2).astype(int) - arr.min(axis=2)).mean()
    return sat < 4 and arr.mean() > 150


@lru_cache(maxsize=4096)
def _tile(url, z, x, y, rgba=False):
    """Satu tile → numpy array (256x256), atau None kalau citra belum tersedia."""
    import requests
    from PIL import Image
    r = requests.get(url.format(z=z, x=x, y=y), timeout=20,
                     headers={"User-Agent": "rekap-sumas-map/1.0 (streamlit)"})
    if r.status_code in (404, 204) or not r.content:
        return None
    r.raise_for_status()
    im = Image.open(io.BytesIO(r.content)).convert("RGBA" if rgba else "RGB").resize((256, 256))
    arr = np.asarray(im)
    if not rgba and _is_placeholder(arr):
        return None
    return arr


def _tile_range(z, x0, x1, y0, y1):
    n = 2 ** z
    tx0, tx1 = int((x0 + HALF) / (2 * HALF) * n), int((x1 + HALF) / (2 * HALF) * n)
    ty0, ty1 = int((HALF - y1) / (2 * HALF) * n), int((HALF - y0) / (2 * HALF) * n)
    return tx0, tx1, ty0, ty1


def auto_zoom(key, x0, x1, px_target):
    zmax = BASEMAPS[key][2]
    return int(np.clip(math.ceil(math.log2(2 * HALF * px_target / (256 * (x1 - x0)))), 1, zmax))


def fetch_basemap(key, x0, x1, y0, y1, px_target=1800, zoom=None):
    """
    Ambil & gabung tile XYZ untuk extent Web Mercator.
    zoom=None → otomatis (sesuai resolusi output). Kalau citra di zoom itu belum tersedia,
    turun 1 level sampai semua tile ada (maks 6 level).
    Return (img, extent, z_dipakai) atau (None, None, None).
    """
    url, _, zmax = BASEMAPS[key]
    if not url:
        return None, None, None
    z = int(zoom) if zoom else auto_zoom(key, x0, x1, px_target)
    while z > 1:  # batasi jumlah tile
        tx0, tx1, ty0, ty1 = _tile_range(z, x0, x1, y0, y1)
        if (tx1 - tx0 + 1) * (ty1 - ty0 + 1) <= 100:
            break
        z -= 1
    best = None
    for zt in range(z, max(z - 6, 1) - 1, -1):
        tx0, tx1, ty0, ty1 = _tile_range(zt, x0, x1, y0, y1)
        coords = [(x, y) for y in range(ty0, ty1 + 1) for x in range(tx0, tx1 + 1)]
        with ThreadPoolExecutor(8) as ex:
            tiles = list(ex.map(lambda c: _tile(url, zt, c[0], c[1]), coords))
        n_ok = sum(t is not None for t in tiles)
        if best is None or n_ok / len(tiles) > best[0]:
            best = (n_ok / len(tiles), zt, (tx0, tx1, ty0, ty1), coords, tiles)
        if n_ok == len(tiles):
            break
    if best[0] == 0:
        return None, None, None
    _, zt, (tx0, tx1, ty0, ty1), coords, tiles = best
    mosaic = np.full(((ty1 - ty0 + 1) * 256, (tx1 - tx0 + 1) * 256, 3), 230, np.uint8)
    for (x, y), t in zip(coords, tiles):
        if t is not None:
            mosaic[(y - ty0) * 256:(y - ty0 + 1) * 256, (x - tx0) * 256:(x - tx0 + 1) * 256] = t
    if key.startswith("Satelit + Label"):  # tumpuk label jalan & nama tempat
        mosaic = mosaic.astype(float)
        for lurl in ESRI_LABELS:
            with ThreadPoolExecutor(8) as ex:
                lt = list(ex.map(lambda c: _tile(lurl, zt, c[0], c[1], True), coords))
            for (x, y), t in zip(coords, lt):
                if t is None:
                    continue
                sl = (slice((y - ty0) * 256, (y - ty0 + 1) * 256), slice((x - tx0) * 256, (x - tx0 + 1) * 256))
                a_ = t[..., 3:4] / 255.0
                mosaic[sl] = mosaic[sl] * (1 - a_) + t[..., :3] * a_
        mosaic = mosaic.clip(0, 255).astype(np.uint8)
    n = 2 ** zt
    ext = (tx0 / n * 2 * HALF - HALF, (tx1 + 1) / n * 2 * HALF - HALF,
           HALF - (ty1 + 1) / n * 2 * HALF, HALF - ty0 / n * 2 * HALF)
    return mosaic, ext, zt


def _dms(v, pos_lbl, neg_lbl):
    a = abs(v)
    d = int(a)
    m = int((a - d) * 60)
    s = (a - d - m / 60) * 3600
    return f"{d}°{m:02d}'{s:04.1f}\" {pos_lbl if v >= 0 else neg_lbl}"


def _nice(v):
    for n in [5, 10, 20, 25, 50, 100, 200, 250, 500, 1000, 2000, 2500, 5000, 10000, 20000, 25000, 50000]:
        if n >= v:
            return n
    return 100000


def _poly_paths(geom):
    from matplotlib.path import Path
    polys = [geom] if geom.geom_type == "Polygon" else [g for g in getattr(geom, "geoms", []) if g.geom_type == "Polygon"]
    for pg in polys:
        verts, codes = [], []
        for ring in [pg.exterior] + list(pg.interiors):
            x, y = to_merc(*np.array(ring.coords).T[:2])
            pts = list(zip(x, y))
            verts += pts
            codes += [Path.MOVETO] + [Path.LINETO] * (len(pts) - 2) + [Path.CLOSEPOLY]
        yield Path(verts, codes)


LAYOUTS = ["Peta besar + strip info di bawah", "Panel info di samping", "Peta saja (judul di atas)"]


def _draw_strip(fig, rect, fw, fh, o, handles):
    """Strip info tipis di bawah peta: [judul] | [legenda] | [keterangan & sumber]."""
    import math as _m
    import textwrap
    from matplotlib.patches import Rectangle

    hdr = o.get("hdr_color", "#1F4E78")
    sa = fig.add_axes(rect)
    sa.set_xticks([])
    sa.set_yticks([])
    sa.set_xlim(0, 1)
    sa.set_ylim(0, 1)
    for sp in sa.spines.values():
        sp.set_linewidth(1.2)
    T = sa.transAxes
    w_in, h_in = rect[2] * fw, rect[3] * fh
    u = 1 / (h_in * 72)  # 1 pt (vertikal)

    has_leg = o["legend"] and handles
    info = []
    if o["notes"]:
        info.append(("notes", o["notes"]))
    meta = [f"Sumber data: {o['source']}" if o["source"] else "", "Sistem koordinat: WGS 84 (EPSG:4326)",
            f"Dibuat oleh: {o['author']}" if o["author"] else "", f"Tanggal: {o['date']}" if o["date"] else ""]
    meta = [m for m in meta if m]

    # lebar kolom
    c_title = 0.27
    c_info = 0.27 if (o["notes"] or meta) else 0
    c_leg = 1 - c_title - c_info

    # ── kolom judul (blok warna) ──
    sa.add_patch(Rectangle((0, 0), c_title, 1, transform=T, fc=hdr, ec="none"))
    cw = c_title * w_in
    parts = []
    if o["org"]:
        parts.append((o["org"], 7.5, "normal", "normal"))
    for l in textwrap.wrap(o["title"], max(14, int(cw * 8.5))) or [" "]:
        parts.append((l, 12, "bold", "normal"))
    if o["subtitle"]:
        for l in textwrap.wrap(o["subtitle"], max(18, int(cw * 15))):
            parts.append((l, 7.5, "normal", "italic"))
    total = sum(sz * 1.3 for _, sz, _, _ in parts) * u
    y = 0.5 + total / 2
    for txt, sz, wt, stl in parts:
        sa.text(c_title / 2, y, txt, ha="center", va="top", fontsize=sz, fontweight=wt, style=stl,
                color="white", transform=T)
        y -= sz * 1.3 * u

    # ── kolom legenda ──
    if has_leg:
        x = c_title + 0.012
        sa.text(x, 1 - 7 * u, "LEGENDA", ha="left", va="top", fontsize=8, fontweight="bold", color=hdr,
                transform=T)
        rows = max(1, int((1 - 24 * u) / (13 * u)))
        ncol = max(1, _m.ceil(len(handles) / rows))
        leg = sa.legend(handles=handles, loc="upper left", bbox_to_anchor=(x - 0.004, 1 - 20 * u),
                        frameon=False, fontsize=7, handlelength=1.6, labelspacing=0.45, borderaxespad=0,
                        ncol=ncol, columnspacing=1.2, handletextpad=0.5)
        fig.canvas.draw()
        bb = leg.get_window_extent().transformed(T.inverted())
        if bb.x1 > c_title + c_leg - 0.005:  # terlalu lebar → kecilkan font
            for t in leg.get_texts():
                t.set_fontsize(6)

    # ── kolom info ──
    if c_info:
        x0 = 1 - c_info
        sa.plot([x0, x0], [0.06, 0.94], color="#999999", lw=0.6, transform=T)
        x = x0 + 0.012
        y = 1 - 7 * u
        wrap = int(c_info * w_in * 19)
        if o["notes"]:
            sa.text(x, y, "KETERANGAN", ha="left", va="top", fontsize=8, fontweight="bold", color=hdr, transform=T)
            y -= 13 * u
            nt = "\n".join(sum((textwrap.wrap(l, wrap) or [""] for l in o["notes"].splitlines()), []))
            t = sa.text(x, y, nt, ha="left", va="top", fontsize=6.5, transform=T, linespacing=1.3)
            fig.canvas.draw()
            y = t.get_window_extent().transformed(T.inverted()).y0 - 4 * u
        mt = "\n".join(sum((textwrap.wrap(m, int(wrap * 1.1)) for m in meta), []))
        sa.text(x, 5 * u, mt, ha="left", va="bottom", fontsize=5.6, color="#444444", transform=T, linespacing=1.3)


def _draw_inset(fig, ia, o, view, k, targets, side_in):
    """Peta inset: area lebih luas + kotak merah = area peta utama."""
    import matplotlib.patheffects as pe
    from matplotlib.patches import Rectangle
    x0, x1, y0, y1 = view
    side = side_in
    cxm, cym = (x0 + x1) / 2, (y0 + y1) / 2
    half = max((x1 - x0), (y1 - y0)) * o.get("inset_scale", 6) / 2
    half = max(half, 1500 * k)
    ix0, ix1, iy0, iy1 = cxm - half, cxm + half, cym - half, cym + half
    ia.set_xlim(ix0, ix1)
    ia.set_ylim(iy0, iy1)
    ia.set_facecolor("#EEEEEE")
    try:
        if BASEMAPS[o["basemap"]][0]:
            img, ext, _ = fetch_basemap(o["basemap"], ix0, ix1, iy0, iy1, side * 220)
            if img is not None:
                ia.imshow(img, extent=ext, interpolation="lanczos", zorder=0)
    except Exception:  # noqa: BLE001
        pass
    from shapely.geometry import box as sbox
    lo0, la0 = from_merc(ix0, iy0)
    lo1, la1 = from_merc(ix1, iy1)
    vbox = sbox(float(lo0), float(la0), float(lo1), float(la1))
    from matplotlib.patches import PathPatch
    for p in o["polys"]:
        if not p["show"]:
            continue
        g = p["geom"].intersection(vbox.buffer(0.05))
        if g.is_empty:
            continue
        for path in _poly_paths(g):
            ia.add_patch(PathPatch(path, fc="none", ec=p["color"], lw=0.9, zorder=2))
    ia.set_xlim(ix0, ix1)
    ia.set_ylim(iy0, iy1)
    ia.add_patch(Rectangle((x0, y0), x1 - x0, y1 - y0, fc="none", ec="red", lw=1.6, zorder=4))
    tx_, ty_ = to_merc([t["lon"] for t in targets], [t["lat"] for t in targets])
    ia.scatter(tx_, ty_, s=6, c=o["target"]["color"], zorder=5)
    ia.set_xticks([])
    ia.set_yticks([])
    for sp in ia.spines.values():
        sp.set_linewidth(1)
    km = (ix1 - ix0) / k / 1000
    ia.text(0.03, 0.03, f"± {km:.1f} km", transform=ia.transAxes, fontsize=5.5, color="white",
            path_effects=[pe.withStroke(linewidth=1.5, foreground="black")])
    ia.text(0.97, 0.03, "□ area peta", transform=ia.transAxes, fontsize=5.5, color="white", ha="right",
            path_effects=[pe.withStroke(linewidth=1.5, foreground="red")])


def _draw_panel(fig, ax, pan_rect, fw, fh, land, o, res, handles, view, k):
    """Panel info gaya layout GIS: header, legenda, tabel koordinat, peta inset, keterangan, footer."""
    import textwrap
    import matplotlib.patheffects as pe
    from matplotlib.patches import Rectangle

    hdr = o.get("hdr_color", "#1F4E78")
    pa = fig.add_axes(pan_rect)
    pa.set_xticks([])
    pa.set_yticks([])
    pa.set_xlim(0, 1)
    pa.set_ylim(0, 1)
    for sp in pa.spines.values():
        sp.set_linewidth(1.2)
    T = pa.transAxes
    ph_in = pan_rect[3] * fh           # tinggi panel (inci)
    u = 1 / (ph_in * 72)                # 1 pt dalam satuan panel
    pw_in = pan_rect[2] * fw

    def section(x, y, w, text):
        pa.add_patch(Rectangle((x, y - 15 * u), w, 15 * u, transform=T, fc=hdr, ec="none", alpha=0.12))
        pa.text(x + 0.015, y - 7.5 * u, text, ha="left", va="center", fontsize=8.5, fontweight="bold",
                color=hdr, transform=T)
        return y - 20 * u

    def measure(artist):
        fig.canvas.draw()
        return artist.get_window_extent().transformed(T.inverted())

    # ── header ──
    wrap_t = int(pw_in * 15)
    lines = []
    if o["org"]:
        lines.append((o["org"], 8, "normal"))
    lines += [(l, 12.5, "bold") for l in textwrap.wrap(o["title"], max(18, int(pw_in * 8.5)))] or [(" ", 12, "bold")]
    h_hdr = sum(sz * 1.35 for _, sz, _ in lines) * u + 16 * u
    pa.add_patch(Rectangle((0, 1 - h_hdr), 1, h_hdr, transform=T, fc=hdr, ec="none"))
    y = 1 - 8 * u
    for txt, sz, wt in lines:
        pa.text(0.5, y, txt, ha="center", va="top", fontsize=sz, fontweight=wt, color="white", transform=T)
        y -= sz * 1.35 * u
    y = 1 - h_hdr - 6 * u
    if o["subtitle"]:
        stt = pa.text(0.5, y, "\n".join(textwrap.wrap(o["subtitle"], wrap_t)), ha="center", va="top",
                      fontsize=8, style="italic", color="#333333", transform=T)
        y = measure(stt).y0 - 6 * u
    top_content = y

    # ── footer (diukur dulu supaya tahu batas bawah) ──
    foot = []
    if o["source"]:
        foot.append("Sumber data: " + o["source"])
    foot.append("Sistem koordinat: WGS 84 (EPSG:4326)")
    if o["author"]:
        foot.append("Dibuat oleh: " + o["author"])
    if o["date"]:
        foot.append("Tanggal: " + o["date"])
    fwrap = int(pw_in * 20)
    ftxt = pa.text(0.03, 6 * u, "\n".join(sum((textwrap.wrap(f, fwrap) for f in foot), [])), ha="left",
                   va="bottom", fontsize=6.3, color="#333333", transform=T, linespacing=1.35)
    foot_top = measure(ftxt).y1 + 5 * u
    pa.plot([0, 1], [foot_top, foot_top], color="black", lw=0.8, transform=T)

    # kolom: landscape = 1 kolom bertumpuk; portrait = 3 kolom
    cols = [(0.0, 1.0)] if land else [(0.0, 0.31), (0.31, 0.71), (0.71, 1.0)]
    if not land:
        for xs in (0.31, 0.71):
            pa.plot([xs, xs], [foot_top, top_content + 2 * u], color="#999999", lw=0.6, transform=T)
    ci = 0
    cx0, cx1 = cols[0]
    y = top_content

    def next_col():
        nonlocal ci, cx0, cx1, y
        if land:
            return
        ci = min(ci + 1, len(cols) - 1)
        cx0, cx1 = cols[ci]
        y = top_content

    pa.plot([0, 1], [top_content + 2 * u] * 2, color="black", lw=0.8, transform=T)

    # ── legenda ──
    if o["legend"] and handles:
        y = section(cx0 + 0.02, y - 4 * u, cx1 - cx0 - 0.04, "LEGENDA")
        ncol = 2 if (land and len(handles) > 7 and pw_in > 3) else 1
        leg = pa.legend(handles=handles, loc="upper left", bbox_to_anchor=(cx0 + 0.02, y), frameon=False,
                        fontsize=7.3, handlelength=1.8, labelspacing=0.55, borderaxespad=0, ncol=ncol,
                        columnspacing=1.0)
        y = measure(leg).y0 - 6 * u

    # ── keterangan ──
    if o["notes"]:
        y = section(cx0 + 0.02, y - 2 * u, cx1 - cx0 - 0.04, "KETERANGAN")
        cw = int((cx1 - cx0 - 0.05) * pw_in * 18)
        nt = "\n".join(sum((textwrap.wrap(l, cw) or [""] for l in o["notes"].splitlines()), []))
        tx = pa.text(cx0 + 0.03, y, nt, ha="left", va="top", fontsize=7, transform=T, linespacing=1.35)
        y = measure(tx).y0 - 6 * u
    next_col()

    # ── tabel koordinat sumur usulan ──
    targets = res["targets"]
    if o.get("table") and len(targets) <= 25:
        y = section(cx0 + 0.02, y - 2 * u, cx1 - cx0 - 0.04, f"KOORDINAT {o['target']['name'].upper()}")
        df = res.get("df")
        stat_col = "Status Spasial" if df is not None and "Status Spasial" in df.columns else (
            "Kesimpulan Overlap" if df is not None and "Kesimpulan Overlap" in df.columns else None)
        rows = []
        for i, t in enumerate(targets):
            r = [str(i + 1), t["name"], f"{t['lat']:.6f}", f"{t['lon']:.6f}"]
            if stat_col:
                r.append(str(df[stat_col].iloc[i]).replace("Overlap: ", "OV: "))
            rows.append(r)
        labels = ["No", "Nama", "Lat", "Long"] + (["Status"] if stat_col else [])
        row_h = 10.5 * u
        h_tab = row_h * (len(rows) + 1)
        tb = pa.table(cellText=rows, colLabels=labels, cellLoc="center", transform=T,
                      bbox=[cx0 + 0.02, y - h_tab, cx1 - cx0 - 0.04, h_tab])
        tb.auto_set_font_size(False)
        tb.set_fontsize(5.6 if land else 5.4)
        widths = [0.07, 0.25, 0.22, 0.24] + ([0.22] if stat_col else [])
        sw = sum(widths)
        for (r, c), cell in tb.get_celld().items():
            cell.set_width(widths[c] / sw * (cx1 - cx0 - 0.04))
            cell.set_linewidth(0.4)
            cell.set_edgecolor("#999999")
            if r == 0:
                cell.set_facecolor(hdr)
                cell.get_text().set_color("white")
                cell.get_text().set_fontweight("bold")
            else:
                cell.set_facecolor("#F2F2F2" if r % 2 else "white")
                if stat_col and c == len(labels) - 1:
                    v = rows[r - 1][-1]
                    cell.set_facecolor("#C6EFCE" if v in ("LOLOS", "Tidak Overlap") else "#FFC7CE")
        y = y - h_tab - 8 * u
    next_col()

    # ── peta inset (lokasi) mengisi sisa ruang ──
    avail = y - foot_top - 22 * u
    if o.get("inset") and avail > 0.12:
        y = section(cx0 + 0.02, y - 2 * u, cx1 - cx0 - 0.04, "PETA LOKASI")
        x0, x1, y0, y1 = view
        box_w = (cx1 - cx0 - 0.06) * pan_rect[2]
        box_h = (y - foot_top - 8 * u) * pan_rect[3]
        side = min(box_w * fw, box_h * fh)        # kotak persegi (inci)
        iw, ih = side / fw, side / fh
        ix = pan_rect[0] + (cx0 + (cx1 - cx0) / 2) * pan_rect[2] - iw / 2
        iy = pan_rect[1] + (y - 2 * u) * pan_rect[3] - ih
        ia = fig.add_axes([ix, iy, iw, ih])
        _draw_inset(fig, ia, o, view, k, targets, side)


def render_map(res, o):
    import textwrap
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.patheffects as pe
    import matplotlib.pyplot as plt
    from matplotlib.lines import Line2D
    from matplotlib.patches import Patch, PathPatch, Polygon as MPoly, Rectangle
    from matplotlib.ticker import FuncFormatter
    from shapely.geometry import box

    targets = res["targets"]
    warn = ""
    tx, ty = to_merc([t["lon"] for t in targets], [t["lat"] for t in targets])
    lat0 = float(np.mean([t["lat"] for t in targets]))
    k = 1 / math.cos(math.radians(lat0))  # skala Mercator
    b = o["buf_m"] * k
    x0, x1, y0, y1 = tx.min() - b, tx.max() + b, ty.min() - b, ty.max() + b

    land = o["orient"] == "Landscape"
    fw, fh = (11.69, 8.27) if land else (8.27, 11.69)
    layout = o.get("layout", LAYOUTS[0])
    strip_rect = None
    if layout == LAYOUTS[0]:   # peta besar + strip info di bawah
        map_rect = [0.025, 0.195, 0.95, 0.785] if land else [0.05, 0.17, 0.90, 0.81]
        strip_rect = [0.025, 0.025, 0.95, 0.15] if land else [0.05, 0.025, 0.90, 0.125]
        pan_rect = None
    elif layout == LAYOUTS[1]:  # panel samping
        map_rect = [0.03, 0.06, 0.66, 0.88] if land else [0.06, 0.40, 0.88, 0.57]
        pan_rect = [0.71, 0.06, 0.27, 0.88] if land else [0.06, 0.03, 0.88, 0.34]
    else:
        map_rect, pan_rect = [0.05, 0.06, 0.9, 0.86], None
    # samakan rasio extent dengan kotak peta
    box_ratio = (map_rect[2] * fw) / (map_rect[3] * fh)
    cx, cy, w, h = (x0 + x1) / 2, (y0 + y1) / 2, x1 - x0, y1 - y0
    if w / h < box_ratio:
        w = h * box_ratio
    else:
        h = w / box_ratio
    x0, x1, y0, y1 = cx - w / 2, cx + w / 2, cy - h / 2, cy + h / 2

    fig = plt.figure(figsize=(fw, fh), dpi=o["dpi"])
    fig.patch.set_facecolor("white")
    ax = fig.add_axes(map_rect)
    ax.set_xlim(x0, x1)
    ax.set_ylim(y0, y1)
    ax.set_facecolor("#F4F4F0")

    attrib = BASEMAPS[o["basemap"]][1]
    zinfo = None
    if BASEMAPS[o["basemap"]][0]:
        try:
            # zoom dihitung dari DPI file akhir → preview & hasil download sama tajamnya
            px = map_rect[2] * fw * o.get("final_dpi", o["dpi"])
            img, ext, zinfo = fetch_basemap(o["basemap"], x0, x1, y0, y1, px, o.get("zoom"))
            if img is not None:
                ax.imshow(img, extent=ext, interpolation="lanczos", zorder=0)
            else:
                warn = "Citra basemap belum tersedia di area ini. Coba basemap lain atau kecilkan zoom."
                attrib = ""
        except Exception as e:  # noqa: BLE001
            warn = f"Basemap gagal dimuat ({e}). Peta dibuat tanpa basemap."
            attrib = ""
    ax.set_xlim(x0, x1)
    ax.set_ylim(y0, y1)

    halo = [pe.withStroke(linewidth=2.5, foreground="white")]
    handles = []
    lon_min, lat_min = from_merc(x0, y0)
    lon_max, lat_max = from_merc(x1, y1)
    view = box(float(lon_min), float(lat_min), float(lon_max), float(lat_max))

    # polygon
    for p in o["polys"]:
        if not p["show"]:
            continue
        g = p["geom"].intersection(view.buffer(0.01))
        if g.is_empty:
            continue
        fc = p["color"] if p["fill"] != "Border saja" else "none"
        alpha_f = {"Border saja": 0, "Isi transparan": p["alpha"], "Isi penuh": 0.85}[p["fill"]]
        for path in _poly_paths(g):
            if fc != "none":
                ax.add_patch(PathPatch(path, facecolor=fc, edgecolor="none", alpha=alpha_f, zorder=2))
            ax.add_patch(PathPatch(path, facecolor="none", edgecolor=p["color"], lw=p["lw"], zorder=3))
        handles.append(Patch(facecolor=fc if fc != "none" else "none", edgecolor=p["color"],
                             alpha=None, linewidth=p["lw"], label=p["name"]))
        if fc != "none":
            handles[-1].set_facecolor(matplotlib.colors.to_rgba(p["color"], alpha_f))

    # garis ke terdekat
    for lay, a, near in zip(o["layers"], res["acuans"], res["nearest_all"]):
        if o["lines"] and lay["show"]:
            for t, r, x, y in zip(targets, near, tx, ty):
                nx, ny = to_merc(r["lon"], r["lat"])
                ax.plot([x, nx], [y, ny], color=lay["color"], lw=1, ls="--", zorder=4)

    # titik acuan
    for lay, a, near in zip(o["layers"], res["acuans"], res["nearest_all"]):
        if not lay["show"]:
            continue
        if lay["mode"] == "Semua dalam area peta":
            pts = [(p["name"], p["lon"], p["lat"]) for p in a["points"]
                   if lon_min <= p["lon"] <= lon_max and lat_min <= p["lat"] <= lat_max]
        else:
            seen = {}
            for r in near:
                seen[(r["lon"], r["lat"])] = (r["name"], r["lon"], r["lat"])
            pts = list(seen.values())
        if not pts:
            continue
        px, py = to_merc([p[1] for p in pts], [p[2] for p in pts])
        ax.scatter(px, py, s=45, marker=lay["marker"], c=lay["color"], edgecolors="black",
                   linewidths=0.7, zorder=5)
        if lay["label"]:
            near_keys = {(r["lon"], r["lat"]) for r in near}
            for (nm, lo, la), x, y in zip(pts, px, py):
                if lay["mode"] == "Hanya terdekat" or (lo, la) in near_keys:
                    nm = split_name(nm, a.get("delim", ""), a.get("cut", ""))[0] if a.get("delim") else nm
                    ax.annotate(nm, (x, y), xytext=(5, -9), textcoords="offset points",
                                fontsize=o["label_size"] - 1, color="black", path_effects=halo, zorder=6)
        handles.append(Line2D([], [], marker=lay["marker"], ls="none", markerfacecolor=lay["color"],
                              markeredgecolor="black", markersize=7, label=lay["name"]))
        if o["lines"]:
            handles.append(Line2D([], [], color=lay["color"], ls="--", lw=1, label=f"Jarak ke {lay['name']}"))

    # sumur target
    tg = o["target"]
    if tg["show"]:
        ax.scatter(tx, ty, s=70, marker="o", c=tg["color"], edgecolors="white", linewidths=1.2, zorder=7)
        if tg["label"]:
            for t, x, y in zip(targets, tx, ty):
                ax.annotate(t["name"], (x, y), xytext=(6, 4), textcoords="offset points",
                            fontsize=o["label_size"], fontweight="bold", color="black",
                            path_effects=halo, zorder=8)
        handles.insert(0, Line2D([], [], marker="o", ls="none", markerfacecolor=tg["color"],
                                 markeredgecolor="white", markersize=8, label=tg["name"]))

    # grid koordinat
    if o["grid"]:
        ax.grid(True, ls="--", lw=0.5, color="white", alpha=0.7, zorder=1)
        ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: _dms(float(from_merc(v, 0)[0]), "BT", "BB")))
        ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: _dms(float(from_merc(0, v)[1]), "LU", "LS")))
        ax.tick_params(labelsize=6, direction="in", top=True, right=True)
        ax.locator_params(nbins=5)
        for lab in ax.get_yticklabels():
            lab.set_rotation(90)
            lab.set_va("center")
    else:
        ax.set_xticks([])
        ax.set_yticks([])
    for sp in ax.spines.values():
        sp.set_linewidth(1.2)

    # arah utara
    if o["north"]:
        nx_, ny_, sz = 0.93, 0.86, 0.045
        ax.add_patch(MPoly([[nx_, ny_ + sz], [nx_ - sz * 0.45, ny_ - sz * 0.6], [nx_, ny_ - sz * 0.25]],
                           closed=True, transform=ax.transAxes, fc="black", ec="black", zorder=9))
        ax.add_patch(MPoly([[nx_, ny_ + sz], [nx_ + sz * 0.45, ny_ - sz * 0.6], [nx_, ny_ - sz * 0.25]],
                           closed=True, transform=ax.transAxes, fc="white", ec="black", zorder=9))
        ax.text(nx_, ny_ + sz + 0.015, "U", transform=ax.transAxes, ha="center", va="bottom",
                fontsize=12, fontweight="bold", path_effects=halo, zorder=9)

    # skala
    if o["scale"]:
        real_w = (x1 - x0) / k
        L = _nice(real_w / 5)
        seg = L / 2 * k
        sx, sy = x0 + (x1 - x0) * 0.04, y0 + (y1 - y0) * 0.05
        hh = (y1 - y0) * 0.012
        ax.add_patch(Rectangle((sx - seg * 0.12, sy - hh * 0.8), seg * 2.3, hh * 3.6, fc="white",
                               ec="none", alpha=0.85, zorder=9))
        for i in range(2):
            ax.add_patch(Rectangle((sx + i * seg, sy), seg, hh, fc="black" if i == 0 else "white",
                                   ec="black", lw=0.8, zorder=10))
        unit = (lambda v: f"{v / 1000:g} km") if L >= 1000 else (lambda v: f"{v:g} m")
        for i, v in enumerate([0, L / 2, L]):
            ax.text(sx + i * seg, sy + hh * 1.4, unit(v) if i == 2 else f"{v:g}" if L < 1000 else f"{v / 1000:g}",
                    ha="center", va="bottom", fontsize=6.5, zorder=10)
    if attrib:
        ax.text(0.004, 0.996, attrib, transform=ax.transAxes, ha="left", va="top", fontsize=5,
                color="white", path_effects=[pe.withStroke(linewidth=1.5, foreground="black")], zorder=10)

    # strip bawah
    if strip_rect:
        _draw_strip(fig, strip_rect, fw, fh, o, handles)
        if o.get("inset"):
            side = min(map_rect[2] * fw, map_rect[3] * fh) * 0.24
            iw, ih = side / fw, side / fh
            pad = 0.08 / fw
            ia = fig.add_axes([map_rect[0] + map_rect[2] - iw - pad, map_rect[1] + 0.08 / fh, iw, ih])
            _draw_inset(fig, ia, o, (x0, x1, y0, y1), k, targets, side)
    # panel info
    elif pan_rect:
        _draw_panel(fig, ax, pan_rect, fw, fh, land, o, res, handles, (x0, x1, y0, y1), k)
    elif not strip_rect:
        fig.text(0.5, 0.965, o["title"], ha="center", va="top", fontsize=14, fontweight="bold")
        if o["legend"] and handles:
            ax.legend(handles=handles, loc="lower right", fontsize=7, framealpha=0.9)

    out_png, out_pdf = io.BytesIO(), io.BytesIO()
    fig.savefig(out_png, format="png", dpi=o["dpi"])
    if o.get("pdf", True):
        fig.savefig(out_pdf, format="pdf", dpi=o["dpi"])
    plt.close(fig)
    if zinfo and o.get("zoom") and zinfo < int(o["zoom"]):
        warn = (warn + " " if warn else "") + f"Citra zoom {o['zoom']} belum tersedia, dipakai zoom {zinfo}."
    return out_png.getvalue(), out_pdf.getvalue(), warn, zinfo


# ── UI ───────────────────────────────────────────────────────────────────────


def unique_title(title, used):
    t, n = title.strip() or "Acuan", 2
    while t in used:
        t = f"{title.strip()} ({n})"
        n += 1
    used.add(t)
    return t


def main():
    st.set_page_config(page_title="Multi Acuan Compare", page_icon="🗺️", layout="wide")
    st.title("🗺️ Compare Sumur ke Multi Acuan + Polygon Classifier")
    st.caption("1 file target dibandingkan ke 1–10 acuan (tiap acuan maks 8 file). "
               "Hasil: sumur acuan terdekat, file sumber, jarak, status overlap, dan (opsional) status spasial.")

    with st.sidebar:
        st.header("⚙️ Pengaturan Default")
        def_ov = st.number_input("Batas OVERLAP (m)", 0.0, 10_000.0, 10.0, 1.0,
                                 help="Jarak ≤ nilai ini = OVERLAP.")
        def_dekat = st.number_input("Batas DEKAT (m), 0 = tidak dipakai", 0.0, 10_000.0, 30.0, 1.0,
                                    help="Jarak di atas batas overlap s.d. nilai ini = DEKAT.")
        n_acuan = st.number_input("Jumlah acuan", 1, MAX_ACUAN, 1, 1)
        st.markdown("---")
        use_poly = st.checkbox("🗺️ Pakai Polygon Classifier", value=False)

    st.subheader("📍 File Target (sumur yang dicek)")
    f_target = st.file_uploader("Upload KML/KMZ target", type=["kml", "kmz"], key="target")

    st.subheader("📚 Acuan Pembanding")
    acuan_inputs = []
    for k in range(int(n_acuan)):
        with st.expander(f"Acuan {k + 1}", expanded=(k == 0)):
            c1, c2 = st.columns([2, 1])
            title = c1.text_input("Judul kolom", value=f"Acuan {k + 1} Terdekat", key=f"t{k}",
                                  help="Contoh: Sumur BA Terdekat, Sumur Pertamina Terdekat")
            files = c1.file_uploader(f"File KML/KMZ (maks {MAX_FILE_PER_ACUAN})", type=["kml", "kmz"],
                                     accept_multiple_files=True, key=f"f{k}")
            custom = c2.checkbox("Batas jarak khusus", key=f"c{k}")
            ov = c2.number_input("Overlap ≤ (m)", 0.0, 10_000.0, def_ov, 1.0, key=f"o{k}", disabled=not custom)
            dk = c2.number_input("Dekat ≤ (m)", 0.0, 10_000.0, def_dekat, 1.0, key=f"d{k}", disabled=not custom)
            sp = c2.checkbox("Pisah nama sumur", key=f"s{k}",
                             help="Kalau nama berisi info tambahan, mis. 'BJ-829/BJE/BKU/0182'. "
                                  "Bagian sebelum pemisah = nama sumur, sisanya masuk kolom info.")
            delim = c2.text_input("Pemisah", value="/", key=f"dl{k}", disabled=not sp)
            cut = c2.text_input("Potong info di (opsional)", value=" / ", key=f"ct{k}", disabled=not sp,
                                help="Info diambil sampai teks ini. Kosongkan untuk ambil semua sisa nama.")
            info_t = c2.text_input("Judul kolom info", value=f"Info {title}", key=f"it{k}", disabled=not sp)
            acuan_inputs.append({"title": title, "files": files or [],
                                 "ov_m": ov if custom else def_ov, "dekat_m": dk if custom else def_dekat,
                                 "delim": delim if sp else "", "cut": cut if sp else "", "info_title": info_t})

    poly_inputs = []
    if use_poly:
        st.subheader("🗺️ Polygon Classifier")
        rules = ["Lolos jika Dalam", "Lolos jika Luar", "Hanya Info"]
        for i in range(MAX_POLYGON):
            with st.expander(f"Polygon {i + 1}{' (wajib)' if i == 0 else ' (opsional)'}", expanded=(i == 0)):
                pf = st.file_uploader("File polygon KML/KMZ", type=["kml", "kmz"], key=f"p{i}")
                if pf:
                    c1, c2 = st.columns(2)
                    pn = c1.text_input("Nama kolom", value=file_label(pf.name), key=f"pn{i}")
                    pr = c2.selectbox("Rule", rules, key=f"pr{i}")
                    poly_inputs.append({"file": pf, "name": pn, "rule": pr})

    if st.button("🚀 PROSES", type="primary", width="stretch"):
        res = run_process(f_target, acuan_inputs, poly_inputs, use_poly)
        if res:
            st.session_state["res"] = res
            st.session_state.pop("map_prev", None)
            st.session_state.pop("map_file", None)

    res = st.session_state.get("res")
    if res:
        show_results(res)
        map_section(res)


def run_process(f_target, acuan_inputs, poly_inputs, use_poly):
    if not f_target:
        st.error("Upload file target dulu.")
        return None
    for k, a in enumerate(acuan_inputs, 1):
        if not a["files"]:
            st.error(f"Acuan {k} belum ada file.")
            return None
        if len(a["files"]) > MAX_FILE_PER_ACUAN:
            st.error(f"Acuan {k}: maksimal {MAX_FILE_PER_ACUAN} file.")
            return None
        if a["dekat_m"] and a["dekat_m"] <= a["ov_m"]:
            st.error(f"Acuan {k}: batas Dekat harus lebih besar dari batas Overlap (atau isi 0).")
            return None
    if use_poly and not poly_inputs:
        st.error("Polygon Classifier aktif, upload minimal 1 polygon.")
        return None

    with st.spinner("Memproses..."):
        try:
            targets = parse_points(read_kml_bytes(f_target.name, f_target.getvalue()))
            if not targets:
                st.error("Tidak ada titik di file target.")
                return None
            for i, t in enumerate(targets, 1):
                t["name"] = t["name"] or f"Titik {i}"

            used = {"No", "Nama Sumur", "Latitude", "Longitude"}
            acuans = []
            for a in acuan_inputs:
                pts, flist = [], []
                for f in a["files"]:
                    p = parse_points(read_kml_bytes(f.name, f.getvalue()))
                    lab = file_label(f.name)
                    for x in p:
                        x["file"] = lab
                    pts += p
                    flist.append((lab, len(p)))
                if not pts:
                    st.error(f"Acuan '{a['title']}' tidak punya titik.")
                    return None
                title = unique_title(a["title"], used)
                acuans.append({**{k: v for k, v in a.items() if k != "files"}, "title": title,
                               "points": pts, "files": flist,
                               "info_title": unique_title(a["info_title"], used) if a["delim"] else ""})

            polygons = []
            pused = set(used)
            if use_poly:
                for p in poly_inputs:
                    g = parse_polygons(read_kml_bytes(p["file"].name, p["file"].getvalue()))
                    if g is None:
                        st.warning(f"Tidak ada polygon di {p['file'].name}, dilewati.")
                        continue
                    polygons.append({"name": unique_title(p["name"], pused), "rule": p["rule"], "geom": g})

            df, status_cols, poly_cols, nearest_all = build_result(targets, acuans, polygons)
            tl = file_label(f_target.name)
            return {"df": df, "status_cols": status_cols, "poly_cols": poly_cols,
                    "nearest_all": nearest_all, "targets": targets, "acuans": acuans,
                    "polygons": polygons, "tl": tl,
                    "xls": build_excel(df, status_cols, poly_cols, polygons, acuans, tl, len(targets)),
                    "kmz": build_kmz(targets, acuans, nearest_all)}
        except Exception as e:  # noqa: BLE001
            st.error(f"Error: {e}")
            import traceback
            st.code(traceback.format_exc())
            return None


def show_results(res):
    df, acuans, polygons, tl = res["df"], res["acuans"], res["polygons"], res["tl"]
    st.markdown("---")
    st.success(f"{len(res['targets'])} sumur target dicek ke {len(acuans)} acuan"
               + (f" dan {len(polygons)} polygon." if polygons else "."))
    metrics = []
    for a in acuans:
        n_ov = int((df[f"Status Overlap {a['title']}"] == "OVERLAP").sum())
        metrics.append((a["title"], f"{n_ov} overlap"))
    if polygons:
        metrics.append(("Lolos Spasial", f"{int((df['Status Spasial'] == 'LOLOS').sum())} / {len(df)}"))
    for start in range(0, len(metrics), 5):
        row = metrics[start:start + 5]
        for col, (lab, val) in zip(st.columns(len(row)), row):
            col.metric(lab, val)

    st.dataframe(df, width="stretch", height=420)
    c1, c2 = st.columns(2)
    c1.download_button("📥 Download Excel", res["xls"], f"Cek_Overlap_{tl}.xlsx".replace(" ", "_"),
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       width="stretch", type="primary")
    c2.download_button("📥 Download KMZ (sumur terdekat)", res["kmz"], f"Terdekat_{tl}.kmz".replace(" ", "_"),
                       "application/vnd.google-earth.kmz", width="stretch")


# ── PETA (OPSIONAL) ──────────────────────────────────────────────────────────

DEF_COLORS = ["#FFD400", "#1E90FF", "#00C853", "#AA00FF", "#FF8C00",
              "#00E5FF", "#FF4FA3", "#FFFFFF", "#8D6E63", "#B0BEC5"]
POLY_COLORS = ["#FFFF00", "#FF0000", "#00FFFF", "#FF00FF", "#FFA500"]
MARKERS = ["s", "^", "D", "v", "P", "X", "h", "*", "p", "o"]


def map_section(res):
    st.markdown("---")
    if not st.checkbox("🗺️ Buat gambar peta (opsional)", key="mk_map"):
        return
    targets, acuans, polygons = res["targets"], res["acuans"], res["polygons"]

    t1, t2, t3, t4 = st.tabs(["📝 Teks", "🧭 Elemen Peta", "📍 Layer Titik", "🟨 Layer Polygon"])
    with t1:
        c1, c2 = st.columns(2)
        title = c1.text_input("Judul peta", "PETA LOKASI SUMUR USULAN", key="m_title")
        subtitle = c1.text_input("Sub judul", f"Hasil Cek Overlap & Spasial – {res['tl']}", key="m_sub")
        notes = c1.text_area("Keterangan", "", key="m_notes", height=110,
                             placeholder="Contoh: Sumur 1–7 tidak lolos spasial karena berada di dalam Tahura.")
        source = c2.text_input("Sumber data", ", ".join(a["title"] for a in acuans), key="m_src")
        author = c2.text_input("Dibuat oleh", "", key="m_author")
        date = c2.text_input("Tanggal", pd.Timestamp.now(tz="Asia/Jakarta").strftime("%d %B %Y"), key="m_date")
        instansi = c2.text_input("Instansi / kop (opsional)", "", key="m_org")
        tgt_name = c1.text_input("Nama sumur target di legenda", "Sumur Usulan", key="lt_name",
                                 help="Contoh: Sumur Usulan PT BSE, Titik Bor Baru, dll.")
        hdr_color = c2.color_picker("Warna header panel", "#1F4E78", key="m_hdr")
    with t2:
        c1, c2, c3 = st.columns(3)
        basemap = c1.selectbox("Basemap", list(BASEMAPS.keys()), key="m_base")
        orient = c1.radio("Orientasi kertas", ["Landscape", "Portrait"], horizontal=True, key="m_orient")
        zoom_opt = c1.selectbox("Zoom basemap", ["Otomatis", 14, 15, 16, 17, 18, 19], key="m_zoom",
                                help="Otomatis = setajam mungkin sesuai resolusi file. Kalau citra belum ada "
                                     "di zoom itu, app turun zoom sendiri.")
        dpi = c1.select_slider("Resolusi file download (DPI)", [150, 200, 300], value=300, key="m_dpi")
        show_legend = c2.checkbox("Legenda", True, key="m_leg")
        show_north = c2.checkbox("Arah utara", True, key="m_north")
        show_scale = c2.checkbox("Skala", True, key="m_scale")
        show_grid = c2.checkbox("Grid koordinat", True, key="m_grid")
        show_lines = c2.checkbox("Garis ke sumur terdekat", False, key="m_lines")
        layout = c1.selectbox("Tata letak", LAYOUTS, key="m_layout",
                              help="Strip bawah = peta paling besar, judul & legenda ringkas di bawah.")
        show_inset = c2.checkbox("Peta inset lokasi", True, key="m_inset")
        show_table = c2.checkbox("Tabel koordinat (khusus panel samping)", True, key="m_table")
        auto_buf = max(150.0, _span_m(targets) * 0.6)
        buf_m = c3.number_input("Jarak tepi peta dari sumur target (m)", 20.0, 20000.0,
                                float(round(auto_buf, -1)), 10.0, key="m_buf")
        label_size = c3.slider("Ukuran label", 5, 14, 8, key="m_lsize")
        inset_scale = c3.slider("Skala peta inset (x lebar peta utama)", 3, 30, 8, key="m_iscale")
    with t3:
        st.markdown("**Sumur target**")
        c1, c2, c3 = st.columns(3)
        tgt = {"show": c1.checkbox("Tampilkan", True, key="lt_show"),
               "label": c2.checkbox("Label nama", True, key="lt_lab"),
               "color": c3.color_picker("Warna", "#FF1744", key="lt_col"),
               "name": tgt_name}
        layers = []
        for k, a in enumerate(acuans):
            st.markdown(f"**{a['title']}**")
            c1, c2, c3, c4 = st.columns([1, 2, 1, 1])
            layers.append({
                "show": c1.checkbox("Tampilkan", True, key=f"la_show{k}"),
                "mode": c2.radio("Titik", ["Hanya terdekat", "Semua dalam area peta"], key=f"la_mode{k}",
                                 horizontal=True),
                "label": c3.checkbox("Label", True, key=f"la_lab{k}"),
                "color": c4.color_picker("Warna", DEF_COLORS[k % 10], key=f"la_col{k}"),
                "name": a["title"], "marker": MARKERS[k % 10]})
    with t4:
        pstyles = []
        if not polygons:
            st.info("Tidak ada polygon (Polygon Classifier tidak dipakai).")
        for i, p in enumerate(polygons):
            st.markdown(f"**{p['name']}**")
            c1, c2, c3, c4, c5 = st.columns([1, 1, 2, 1, 1])
            pstyles.append({
                "show": c1.checkbox("Tampilkan", True, key=f"lp_show{i}"),
                "color": c2.color_picker("Warna", POLY_COLORS[i % 5], key=f"lp_col{i}"),
                "fill": c3.radio("Gaya", ["Border saja", "Isi transparan", "Isi penuh"], key=f"lp_fill{i}",
                                 horizontal=True),
                "alpha": c4.slider("Transparansi isi", 0.05, 0.9, 0.3, 0.05, key=f"lp_a{i}"),
                "lw": c5.slider("Tebal garis", 0.5, 5.0, 1.5, 0.5, key=f"lp_lw{i}"),
                "name": p["name"], "geom": p["geom"]})

    opts = dict(title=title, subtitle=subtitle, notes=notes, source=source, author=author, date=date,
                org=instansi, basemap=basemap, orient=orient, dpi=dpi, legend=show_legend,
                north=show_north, scale=show_scale, grid=show_grid, lines=show_lines, panel=layout != LAYOUTS[2], layout=layout,
                buf_m=buf_m, label_size=label_size, target=tgt, layers=layers, polys=pstyles,
                zoom=None if zoom_opt == "Otomatis" else int(zoom_opt), final_dpi=dpi,
                table=show_table, inset=show_inset, inset_scale=inset_scale, hdr_color=hdr_color)
    key = _opts_key(opts)

    st.markdown("#### 👁️ Preview")
    c1, c2 = st.columns([1, 3])
    live = c1.toggle("Preview otomatis", True, key="m_live",
                     help="Peta langsung digambar ulang setiap pengaturan berubah (resolusi preview lebih rendah).")
    if not live:
        c2.button("🔄 Perbarui preview", key="m_refresh")
    prev = st.session_state.get("map_prev")
    want = live or st.session_state.get("m_refresh") or prev is None
    if want and (prev is None or prev[0] != key):
        with st.spinner("Menggambar peta..."):
            png, _, warn, z = render_map(res, {**opts, "dpi": 110, "pdf": False})
        st.session_state["map_prev"] = prev = (key, png, warn, z)
    if prev:
        if prev[0] != key:
            st.info("Pengaturan berubah. Klik 🔄 Perbarui preview untuk melihat hasilnya.")
        if prev[2]:
            st.warning(prev[2])
        st.image(prev[1], width="stretch",
                 caption=f"Preview (zoom basemap {prev[3]})" if prev[3] else "Preview")

    st.markdown("#### 💾 Simpan")
    if st.button(f"📦 Siapkan file download ({dpi} DPI)", type="primary", width="stretch"):
        with st.spinner(f"Membuat PNG & PDF {dpi} DPI..."):
            png, pdf, warn, _ = render_map(res, opts)
        st.session_state["map_file"] = (key, png, pdf)
    mf = st.session_state.get("map_file")
    if mf:
        if mf[0] != key:
            st.caption("⚠️ File di bawah dibuat dari pengaturan sebelumnya. Klik tombol di atas untuk membuat ulang.")
        c1, c2 = st.columns(2)
        fn = f"Peta_{res['tl']}".replace(" ", "_")
        c1.download_button("📥 Download PNG", mf[1], f"{fn}.png", "image/png", width="stretch", type="primary")
        c2.download_button("📥 Download PDF", mf[2], f"{fn}.pdf", "application/pdf", width="stretch")


def _opts_key(o):
    """Sidik jari pengaturan peta (tanpa geometri) untuk tahu kapan harus gambar ulang."""
    import hashlib
    import json
    slim = {k: v for k, v in o.items() if k != "polys"}
    slim["polys"] = [{k: v for k, v in p.items() if k != "geom"} for p in o["polys"]]
    return hashlib.md5(json.dumps(slim, sort_keys=True, default=str).encode()).hexdigest()

if __name__ == "__main__":
    main()
