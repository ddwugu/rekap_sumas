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

    if not st.button("🚀 PROSES", type="primary", use_container_width=True):
        return

    # validasi
    if not f_target:
        st.error("Upload file target dulu.")
        return
    for k, a in enumerate(acuan_inputs, 1):
        if not a["files"]:
            st.error(f"Acuan {k} belum ada file.")
            return
        if len(a["files"]) > MAX_FILE_PER_ACUAN:
            st.error(f"Acuan {k}: maksimal {MAX_FILE_PER_ACUAN} file.")
            return
        if a["dekat_m"] and a["dekat_m"] <= a["ov_m"]:
            st.error(f"Acuan {k}: batas Dekat harus lebih besar dari batas Overlap (atau isi 0).")
            return
    if use_poly and not poly_inputs:
        st.error("Polygon Classifier aktif, upload minimal 1 polygon.")
        return

    with st.spinner("Memproses..."):
        try:
            targets = parse_points(read_kml_bytes(f_target.name, f_target.getvalue()))
            if not targets:
                st.error("Tidak ada titik di file target.")
                return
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
                    return
                title = unique_title(a["title"], used)
                acuans.append({**a, "title": title, "points": pts, "files": flist,
                               "info_title": unique_title(a["info_title"], used) if a["delim"] else ""})

            polygons = []
            pused = set(used)
            for p in poly_inputs:
                g = parse_polygons(read_kml_bytes(p["file"].name, p["file"].getvalue()))
                if g is None:
                    st.warning(f"Tidak ada polygon di {p['file'].name}, dilewati.")
                    continue
                polygons.append({"name": unique_title(p["name"], pused), "rule": p["rule"], "geom": g})

            df, status_cols, poly_cols, nearest_all = build_result(targets, acuans, polygons)
        except Exception as e:  # noqa: BLE001
            st.error(f"Error: {e}")
            import traceback
            st.code(traceback.format_exc())
            return

    tl = file_label(f_target.name)
    st.success(f"{len(targets)} sumur target dicek ke {len(acuans)} acuan"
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

    st.dataframe(df, use_container_width=True, height=420)

    xls = build_excel(df, status_cols, poly_cols, polygons, acuans, tl, len(targets))
    kmz = build_kmz(targets, acuans, nearest_all)
    c1, c2 = st.columns(2)
    c1.download_button("📥 Download Excel", xls, f"Cek_Overlap_{tl}.xlsx".replace(" ", "_"),
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       use_container_width=True, type="primary")
    c2.download_button("📥 Download KMZ (sumur terdekat)", kmz, f"Terdekat_{tl}.kmz".replace(" ", "_"),
                       "application/vnd.google-earth.kmz", use_container_width=True)


if __name__ == "__main__":
    main()
