"""
SPK Prioritas Pengadaan Obat (metode SAW) - aplikasi web lokal
Klinik Pratama Jasa Tirta Medika

Cara menjalankan
----------------
1. Pasang pustaka (sekali saja):   pip install flask pandas numpy openpyxl
2. Jalankan:                       python app_spk_obat.py
3. Buka di browser:                http://127.0.0.1:5000

File yang diunggah (semuanya hasil ekspor eClinic, format .xlsx)
-----------------------------------------------------------------
- Stok Obat                           (wajib, 1 file)
- Laporan - Pengeluaran Obat Pasien   (wajib, 1 file, jumlah obat keluar per kode obat)
- Laporan Harian Pengeluaran Obat     (wajib, 1 file per bulan; jumlah file = jumlah bulan periode)

Catatan metode
--------------
C2 (pemakaian) dan C3 (harga) dinormalisasi per kelompok sediaan karena satuan tablet, botol, ampul, dan tube tidak sebanding.
Peringkat tidak mempertimbangkan kegawatan medis obat; petugas farmasi tetap perlu menilai hasilnya.

Privasi
-------
Berkas diproses di memori dan tidak disimpan ke disk. Laporan harian memuat data pasien,
tetapi aplikasi hanya membaca kolom nama obat; data pasien tidak dibaca, ditampilkan, maupun disimpan.
Server hanya mendengarkan 127.0.0.1 (komputer ini saja).
"""
import io
import re
import uuid
from collections import Counter

import numpy as np
import openpyxl
import pandas as pd
from flask import Flask, abort, render_template_string, request, send_file

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 60 * 1024 * 1024  # batas unggahan 60 MB
HASIL = {}  # token -> (nama_file, bytes excel); hanya di memori

# ----------------------------------------------------------------------------
# Konfigurasi model
# ----------------------------------------------------------------------------
SATUAN_STD = {"BIJI": "Pcs", "CAP": "Kapsul", "FLS": "Botol"}
SKOR_STATUS = {
    "DIBAWAH_MINIMAL": 3, "DIBAWAH MINIMAL": 3,
    "MENDEKATI_MINIMAL": 2, "MENDEKATI MINIMAL": 2,
    "AMAN": 1,
}
SKOR_STOK_HABIS = 4
# Satuan pemakaian (tablet, botol, ampul, tube) tidak sebanding. Kriteria C2 (pemakaian) dan C3 (harga)
# karena itu dinormalisasi di dalam kelompok sediaan yang sama.
KELOMPOK = {"Tablet": "Padat oral", "Kapsul": "Padat oral", "Pcs": "Padat oral", "Botol": "Cair oral",
            "Ampul": "Injeksi", "Cream": "Topikal/lain", "Tube": "Topikal/lain", "Suppositoria": "Topikal/lain"}
KRITERIA_PER_KELOMPOK = ("C2", "C3")
KRITERIA = {  # kode: (nama, atribut)
    "C1": ("Urgensi stok", "benefit"),
    "C2": ("Pemakaian per bulan", "benefit"),
    "C3": ("Harga obat", "cost"),
    "C4": ("Frekuensi peresepan per bulan", "benefit"),
}
BOBOT_DEFAULT = {"C1": 0.4, "C2": 0.3, "C3": 0.1, "C4": 0.2}  # Rank Sum: C1 > C2 > C4 > C3


class DataError(Exception):
    """Kesalahan yang ditampilkan ke pengguna (format berkas tidak sesuai)."""


# ----------------------------------------------------------------------------
# Pembacaan dan pembersihan data
# ----------------------------------------------------------------------------
def angka(v):
    """'1,200' -> 1200.0 ; 5856 -> 5856.0 ; kosong -> NaN (koma = pemisah ribuan)."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return np.nan
    if isinstance(v, (int, float, np.number)):
        return float(v)
    try:
        return float(str(v).strip().replace(",", ""))
    except ValueError:
        return np.nan


def norm_nama(x):
    """Huruf besar, rapikan spasi, buang akhiran '- APBD - 2026'."""
    s = re.sub(r"\s*-\s*APBD.*$", "", str(x).upper().strip())
    return re.sub(r"\s+", " ", s)


def _buka(file):
    if hasattr(file, "read"):
        data = file.read()
        if hasattr(file, "seek"):
            file.seek(0)
        file = io.BytesIO(data)
    return openpyxl.load_workbook(file, read_only=True, data_only=True).active


def baca_tabel(file, kolom_kunci, nama_berkas):
    """Cari baris header yang memuat `kolom_kunci`, lalu kembalikan tabel di bawahnya."""
    try:
        rows = list(_buka(file).iter_rows(values_only=True))
    except Exception as e:  # berkas rusak / bukan xlsx
        raise DataError(f"{nama_berkas}: berkas tidak dapat dibaca sebagai .xlsx ({e}).")
    for i, r in enumerate(rows):
        sel = [str(c).strip() if c is not None else "" for c in r]
        if kolom_kunci in sel:
            hdr = [c if c else f"kolom_{j}" for j, c in enumerate(sel)]
            return pd.DataFrame(rows[i + 1:], columns=hdr).dropna(axis=1, how='all')
    raise DataError(f"{nama_berkas}: kolom '{kolom_kunci}' tidak ditemukan. Pastikan berkas yang diunggah benar.")


def _wajib(df, kolom, nama_berkas):
    hilang = [k for k in kolom if k not in df.columns]
    if hilang:
        raise DataError(f"{nama_berkas}: kolom {', '.join(hilang)} tidak ditemukan.")


def muat_stok(file):
    df = baca_tabel(file, "ID Barang", "Stok Obat")
    _wajib(df, ["ID Barang", "Nama Barang", "Kategori", "Satuan Kecil",
                "Harga Beli Tertinggi", "Jumlah Stok", "Status Stok"], "Stok Obat")
    df = df[df["ID Barang"].notna()].copy()
    df["ID Barang"] = df["ID Barang"].astype(str).str.strip()
    df["Kategori"] = df["Kategori"].astype(str).str.upper().str.strip()
    df["Satuan"] = df["Satuan Kecil"].astype(str).str.strip().map(lambda s: SATUAN_STD.get(s.upper(), s))
    df["Stok"] = df["Jumlah Stok"].map(angka)
    df["Harga_beli"] = df["Harga Beli Tertinggi"].map(angka)
    df["Status"] = df["Status Stok"].fillna("-").astype(str).str.strip().str.upper()
    df["key"] = df["Nama Barang"].map(norm_nama)
    return df


def muat_pengeluaran(file):
    df = baca_tabel(file, "Kode Obat", "Pengeluaran Obat Pasien")
    _wajib(df, ["Kode Obat", "Jumlah Obat"], "Pengeluaran Obat Pasien")
    df = df[df["Kode Obat"].notna()].copy()
    df["Kode Obat"] = df["Kode Obat"].astype(str).str.strip()
    df["qty"] = df["Jumlah Obat"].map(angka)
    return df.groupby("Kode Obat")["qty"].sum().rename("Pemakaian_total")  # baris APBD ikut dijumlahkan


def muat_harian(file, nama_berkas):
    """Hitung jumlah resep yang memuat tiap obat. Hanya kolom 'Daftar Obat' dan 'No.' yang dibaca."""
    try:
        rows = list(_buka(file).iter_rows(values_only=True))
    except Exception as e:
        raise DataError(f"{nama_berkas}: berkas tidak dapat dibaca sebagai .xlsx ({e}).")
    for i, r in enumerate(rows):
        sel = [str(c).strip() if c is not None else "" for c in r]
        if "Daftar Obat" in sel:
            c_obat = sel.index("Daftar Obat")
            c_no = 0
            break
    else:
        raise DataError(f"{nama_berkas}: kolom 'Daftar Obat' tidak ditemukan (laporan harian pengeluaran obat).")
    frek, n_resep = Counter(), 0
    for r in rows[i + 1:]:
        if r[c_no] is not None and str(r[c_no]).strip().replace(".", "").isdigit():
            n_resep += 1
        if len(r) > c_obat and r[c_obat]:
            frek[norm_nama(r[c_obat])] += 1
    return frek, n_resep


# ----------------------------------------------------------------------------
# Inti SPK: alternatif -> matriks keputusan -> normalisasi -> SAW
# ----------------------------------------------------------------------------
def hitung(stok, pemakaian, harian, bobot):
    """
    stok      : DataFrame hasil muat_stok
    pemakaian : Series (index Kode Obat) hasil muat_pengeluaran
    harian    : list of (nama_berkas, Counter, n_resep)
    bobot     : dict {'C1':..,'C2':..,'C3':..,'C4':..}  (tidak harus berjumlah 1)
    """
    catatan = []
    n_bulan = len(harian)

    # 1) Alternatif = obat (bukan alkes) yang punya pemakaian
    obat = stok[stok["Kategori"] == "OBAT"].copy()
    obat["Pemakaian_total"] = obat["ID Barang"].map(pemakaian)
    n_alkes = int((stok["Kategori"] != "OBAT").sum())
    n_tanpa_pakai = int(obat["Pemakaian_total"].isna().sum())
    alt = obat[obat["Pemakaian_total"].notna() & (obat["Pemakaian_total"] > 0)].copy()
    if alt.empty:
        raise DataError("Tidak ada obat yang cocok antara data stok dan data pengeluaran (cek kolom kode obat).")
    catatan.append(f"Alternatif dinilai: {len(alt)} obat. Dikeluarkan: {n_alkes} alat kesehatan dan {n_tanpa_pakai} obat tanpa pemakaian.")

    # 2) Frekuensi peresepan per bulan (dicocokkan lewat nama obat)
    # Nama ganda pada data stok (mis. dua kode untuk obat yang sama): pilih kode yang memiliki pemakaian terbesar
    key2id, n_ganda = {}, 0
    for k, grup in stok.groupby("key"):
        kode = list(grup["ID Barang"])
        if len(kode) > 1:
            n_ganda += 1
            kode.sort(key=lambda i: -(pemakaian.get(i, -1.0)))
        key2id[k] = kode[0]
    if n_ganda:
        catatan.append(f"{n_ganda} nama obat memiliki lebih dari satu kode pada data stok; frekuensi resep dikaitkan ke kode yang memiliki pemakaian terbesar.")
    frek_total = Counter()
    tak_cocok = Counter()
    for _, fr, _n in harian:
        for nama, n in fr.items():
            if nama in key2id:
                frek_total[key2id[nama]] += n
            else:
                tak_cocok[nama] += n
    if tak_cocok:
        catatan.append(f"{len(tak_cocok)} nama obat pada laporan harian tidak ditemukan di data stok dan diabaikan.")
    alt["Resep_total"] = alt["ID Barang"].map(frek_total).fillna(0.0)

    # 3) Harga: nilai 0/kosong diganti median harga sesatuan (min. 5 obat), selain itu median seluruh obat
    pos = alt[alt["Harga_beli"] > 0]
    if pos.empty:
        raise DataError("Tidak ada harga beli bernilai positif pada data stok.")
    med_global = float(pos["Harga_beli"].median())
    g = pos.groupby("Satuan")["Harga_beli"].agg(["median", "count"])

    def harga_saw(row):
        if row["Harga_beli"] > 0:
            return row["Harga_beli"], ""
        if row["Satuan"] in g.index and g.loc[row["Satuan"], "count"] >= 5:
            return float(g.loc[row["Satuan"], "median"]), "harga diimputasi"
        return med_global, "harga diimputasi"

    hs = alt.apply(lambda r: harga_saw(r), axis=1, result_type="expand")
    alt["Harga_SAW"], alt["Ket_harga"] = hs[0], hs[1]
    n_imp = int((alt["Ket_harga"] != "").sum())
    if n_imp:
        catatan.append(f"{n_imp} obat berharga 0/kosong diisi median harga sesatuan (asumsi; mohon diverifikasi).")

    alt["Kelompok"] = alt["Satuan"].map(KELOMPOK).fillna("Lain-lain")

    # 4) Matriks keputusan X (C1..C4)
    def skor_c1(r):
        if r["Stok"] == 0:
            return SKOR_STOK_HABIS  # status "-" pada obat berstok 0 = stok habis
        return SKOR_STATUS.get(r["Status"], np.nan)

    alt["C1"] = alt.apply(skor_c1, axis=1)
    n_tak_dikenal = int(alt["C1"].isna().sum())
    if n_tak_dikenal:
        catatan.append(f"{n_tak_dikenal} obat berstatus tidak dikenal dengan stok > 0; skor urgensi diisi 0. Mohon dicek.")
        alt["C1"] = alt["C1"].fillna(0)
    alt["C2"] = alt["Pemakaian_total"] / n_bulan
    alt["C3"] = alt["Harga_SAW"]
    alt["C4"] = alt["Resep_total"] / n_bulan
    alt = alt.sort_values("Nama Barang").reset_index(drop=True)
    X = alt[["C1", "C2", "C3", "C4"]].astype(float)

    # 5) Normalisasi: benefit = x/max ; cost = min/x. C2 dan C3 dihitung di dalam kelompok sediaan; C1 dan C4 pada seluruh obat.
    R = pd.DataFrame(index=X.index)
    for c, (_, atribut) in KRITERIA.items():
        acuan = X[c].groupby(alt["Kelompok"]) if c in KRITERIA_PER_KELOMPOK else None
        if atribut == "cost":
            pembilang = acuan.transform("min") if acuan is not None else X[c].min()
            R[c] = pembilang / X[c]
        else:
            penyebut = acuan.transform("max") if acuan is not None else X[c].max()
            R[c] = (X[c] / penyebut.replace(0, np.nan)).fillna(0.0) if acuan is not None else (X[c] / penyebut if penyebut > 0 else 0.0)
    catatan.append("Pemakaian (C2) dan harga (C3) dinormalisasi per kelompok sediaan (padat oral, cair oral, injeksi, topikal/lain). Peringkat tidak mempertimbangkan kegawatan medis obat.")

    # 6) Bobot (dinormalisasi agar berjumlah 1) dan nilai preferensi V
    total = sum(bobot.values())
    if total <= 0:
        raise DataError("Jumlah bobot harus lebih dari 0.")
    w = {k: v / total for k, v in bobot.items()}
    alt["V"] = sum(w[c] * R[c] for c in KRITERIA)
    alt["Peringkat"] = alt["V"].rank(ascending=False, method="first").astype(int)

    # 7) Keterangan untuk petugas
    cover = alt["Stok"] / alt["C2"].replace(0, np.nan)

    def ket(i):
        t = []
        if alt.loc[i, "Stok"] == 0:
            t.append("STOK HABIS")
        elif cover[i] < 1:
            t.append("stok < 1 bulan pemakaian")
        if alt.loc[i, "Ket_harga"]:
            t.append(alt.loc[i, "Ket_harga"])
        return "; ".join(t)

    alt["Keterangan"] = [ket(i) for i in alt.index]
    alt["Cakupan_stok_bulan"] = cover

    hasil = alt.sort_values("Peringkat")[
        ["Peringkat", "ID Barang", "Nama Barang", "Satuan", "Kelompok", "Stok", "Status", "C2", "C4", "Harga_SAW", "V", "Keterangan"]
    ].rename(columns={"ID Barang": "Kode", "Nama Barang": "Obat", "C2": "Pemakaian_per_bulan",
                      "C4": "Resep_per_bulan", "Harga_SAW": "Harga", "V": "Nilai_V"})
    matriks = pd.concat([alt[["ID Barang", "Nama Barang", "Kelompok"]], X], axis=1)
    norm = pd.concat([alt[["ID Barang", "Nama Barang", "Kelompok"]], R], axis=1)
    ringkas = {
        "n_alt": len(alt), "n_bulan": n_bulan, "n_resep": [(nm, n) for nm, _, n in harian],
        "n_habis": int((alt["Stok"] == 0).sum()), "bobot": w,
    }
    return hasil, matriks, norm, catatan, ringkas


def buat_excel(hasil, matriks, norm, catatan, ringkas):
    buf = io.BytesIO()
    kriteria = pd.DataFrame(
        [(c, n, a, ringkas["bobot"][c]) for c, (n, a) in KRITERIA.items()],
        columns=["Kode", "Kriteria", "Atribut", "Bobot"])
    cat = pd.DataFrame({"Catatan": catatan + [
        f"Periode: {ringkas['n_bulan']} bulan (jumlah laporan harian yang diunggah).",
        "Skor urgensi: stok habis = 4; DIBAWAH_MINIMAL = 3; MENDEKATI_MINIMAL = 2; AMAN = 1.",
        "Hasil adalah rekomendasi untuk membantu petugas farmasi; keputusan akhir tetap pada petugas dan manajemen."]})
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        hasil.to_excel(xw, sheet_name="Peringkat", index=False)
        matriks.to_excel(xw, sheet_name="Matriks_Keputusan", index=False)
        norm.to_excel(xw, sheet_name="Normalisasi", index=False)
        kriteria.to_excel(xw, sheet_name="Kriteria_Bobot", index=False)
        cat.to_excel(xw, sheet_name="Catatan", index=False)
        for ws in xw.book.worksheets:
            for col in ws.columns:
                lebar = max(len(str(c.value)) if c.value is not None else 0 for c in col[:200])
                ws.column_dimensions[col[0].column_letter].width = min(max(10, lebar + 2), 60)
            ws.freeze_panes = "A2"
    return buf.getvalue()


# ----------------------------------------------------------------------------
# Tampilan web (minimalis)
# ----------------------------------------------------------------------------
CSS = """
:root{--bg:#fafafa;--fg:#1c1c1c;--mut:#6b6b6b;--line:#e2e2e2;--acc:#1f3864;--warn:#fff4d6}
@media (prefers-color-scheme:dark){:root{--bg:#161616;--fg:#eee;--mut:#9a9a9a;--line:#333;--acc:#8fb0ff;--warn:#3a3217}}
*{box-sizing:border-box}body{font:15px/1.5 system-ui,sans-serif;background:var(--bg);color:var(--fg);margin:0}
main{max-width:1100px;margin:0 auto;padding:24px 16px 60px}h1{font-size:20px;margin:0 0 4px}
p.sub{color:var(--mut);margin:0 0 20px}fieldset{border:1px solid var(--line);border-radius:8px;margin:0 0 16px;padding:12px 16px}
legend{padding:0 6px;color:var(--mut)}label{display:block;margin:10px 0 4px}input[type=file]{width:100%}
.bobot{display:grid;grid-template-columns:repeat(4,1fr);gap:10px}.bobot input{width:100%;padding:6px}
button,a.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:9px 18px;font:inherit;cursor:pointer;text-decoration:none;display:inline-block}
@media (prefers-color-scheme:dark){button,a.btn{color:#111}}
.err{background:#fde7e7;color:#7a1212;padding:10px 14px;border-radius:6px;margin-bottom:16px}
.note{background:var(--warn);padding:10px 14px;border-radius:6px;margin:0 0 12px;font-size:14px}
.wrap{overflow-x:auto;border:1px solid var(--line);border-radius:8px}table{border-collapse:collapse;width:100%;font-size:14px}
th,td{padding:7px 10px;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap}th{position:sticky;top:0;background:var(--bg)}
td.n{text-align:right}.tag{color:#b00020;font-weight:600}.muted{color:var(--mut);font-size:13px}
.bar{display:flex;gap:12px;align-items:center;margin:12px 0}.bar input{flex:1;padding:7px}
"""

FORM = """<!doctype html><html lang="id"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>SPK Prioritas Pengadaan Obat</title><style>{{css}}</style><main>
<h1>SPK Prioritas Pengadaan Obat</h1>
<p class="sub">Unggah hasil ekspor eClinic (.xlsx) untuk mendapatkan urutan prioritas pengadaan obat (metode SAW).</p>
{% if error %}<div class="err">{{error}}</div>{% endif %}
<form method="post" action="/hasil" enctype="multipart/form-data">
<fieldset><legend>Berkas</legend>
<label>1. Stok Obat</label><input type="file" name="stok" accept=".xlsx" required>
<label>2. Laporan - Pengeluaran Obat Pasien (jumlah obat keluar)</label><input type="file" name="pengeluaran" accept=".xlsx" required>
<label>3. Laporan Harian Pengeluaran Obat (satu berkas per bulan; pilih semua bulan sekaligus)</label>
<input type="file" name="harian" accept=".xlsx" multiple required>
<p class="muted">Jumlah berkas laporan harian dianggap sebagai jumlah bulan periode data (mis. 3 berkas = 3 bulan).</p></fieldset>
<fieldset><legend>Bobot kriteria (otomatis dinormalisasi; isi 0 untuk tidak memakai kriteria)</legend>
<div class="bobot">
<div><label>C1 Urgensi stok</label><input type="number" step="0.01" min="0" name="w1" value="{{w['C1']}}"></div>
<div><label>C2 Pemakaian/bulan</label><input type="number" step="0.01" min="0" name="w2" value="{{w['C2']}}"></div>
<div><label>C3 Harga (cost)</label><input type="number" step="0.01" min="0" name="w3" value="{{w['C3']}}"></div>
<div><label>C4 Resep/bulan</label><input type="number" step="0.01" min="0" name="w4" value="{{w['C4']}}"></div>
</div></fieldset>
<button type="submit">Hitung prioritas</button></form></main></html>"""

HASIL_HTML = """<!doctype html><html lang="id"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Hasil Prioritas Pengadaan Obat</title><style>{{css}}</style><main>
<h1>Hasil prioritas pengadaan obat</h1>
<p class="sub">{{r.n_alt}} obat dinilai &middot; periode {{r.n_bulan}} bulan &middot; {{r.n_habis}} obat stok habis &middot;
bobot C1 {{bw.C1}}, C2 {{bw.C2}}, C3 {{bw.C3}}, C4 {{bw.C4}}</p>
{% for c in catatan %}<div class="note">{{c}}</div>{% endfor %}
<div class="bar"><a class="btn" href="/unduh/{{token}}">Unduh Excel</a><a href="/">Hitung ulang</a>
<input id="cari" placeholder="Cari nama obat..." oninput="saring()"></div>
<div class="wrap"><table id="tb"><thead><tr><th>#</th><th>Obat</th><th>Satuan</th><th>Kelompok</th><th>Stok</th><th>Status</th>
<th>Pemakaian/bln</th><th>Resep/bln</th><th>Harga</th><th>Nilai V</th><th>Keterangan</th></tr></thead><tbody>
{% for x in baris %}<tr><td>{{x.p}}</td><td>{{x.o}}</td><td>{{x.s}}</td><td>{{x.kl}}</td><td class="n">{{x.st}}</td><td>{{x.stt}}</td>
<td class="n">{{x.c2}}</td><td class="n">{{x.c4}}</td><td class="n">{{x.h}}</td><td class="n">{{x.v}}</td>
<td>{% if x.k.startswith('STOK HABIS') %}<span class="tag">{{x.k}}</span>{% else %}{{x.k}}{% endif %}</td></tr>{% endfor %}
</tbody></table></div>
<p class="muted">Hasil adalah rekomendasi untuk membantu petugas farmasi. Jumlah pembelian, batas anggaran (RAB), dan pertimbangan obat substitusi tetap diputuskan oleh petugas dan manajemen.</p>
</main>
<script>function saring(){const q=document.getElementById('cari').value.toLowerCase();
document.querySelectorAll('#tb tbody tr').forEach(r=>{r.style.display=r.children[1].textContent.toLowerCase().includes(q)?'':'none'})}</script></html>"""


def fmt(x, d=0):
    s = f"{x:,.{d}f}"
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


@app.get("/")
def index():
    return render_template_string(FORM, css=CSS, w=BOBOT_DEFAULT, error=None)


@app.post("/hasil")
def hasil_view():
    try:
        f_stok, f_peng = request.files.get("stok"), request.files.get("pengeluaran")
        f_har = [f for f in request.files.getlist("harian") if f and f.filename]
        if not f_stok or not f_stok.filename or not f_peng or not f_peng.filename or not f_har:
            raise DataError("Lengkapi ketiga jenis berkas: Stok Obat, Pengeluaran Obat Pasien, dan Laporan Harian.")
        try:
            bobot = {c: float(request.form.get(f"w{i}", BOBOT_DEFAULT[c]) or 0)
                     for i, c in enumerate(KRITERIA, 1)}
        except ValueError:
            raise DataError("Bobot harus berupa angka.")
        if any(v < 0 for v in bobot.values()):
            raise DataError("Bobot tidak boleh negatif.")
        stok = muat_stok(f_stok)
        pemakaian = muat_pengeluaran(f_peng)
        harian = []
        for f in f_har:
            fr, n = muat_harian(f, f.filename)
            harian.append((f.filename, fr, n))
        hasil, matriks, norm, catatan, ringkas = hitung(stok, pemakaian, harian, bobot)
    except DataError as e:
        return render_template_string(FORM, css=CSS, w=BOBOT_DEFAULT, error=str(e)), 400

    token = uuid.uuid4().hex
    HASIL[token] = ("Prioritas_Pengadaan_Obat.xlsx", buat_excel(hasil, matriks, norm, catatan, ringkas))
    if len(HASIL) > 20:  # jaga memori
        HASIL.pop(next(iter(HASIL)))
    baris = [dict(p=r.Peringkat, o=r.Obat, s=r.Satuan, kl=r.Kelompok, st=fmt(r.Stok), stt=r.Status if r.Stok > 0 else "stok habis",
                  c2=fmt(r.Pemakaian_per_bulan, 1), c4=fmt(r.Resep_per_bulan, 1), h=fmt(r.Harga),
                  v=fmt(r.Nilai_V, 4), k=r.Keterangan) for r in hasil.itertuples()]
    bw = {k: fmt(v, 2) for k, v in ringkas["bobot"].items()}
    return render_template_string(HASIL_HTML, css=CSS, r=type("R", (), ringkas), bw=type("B", (), bw),
                                  catatan=catatan, baris=baris, token=token)


@app.get("/unduh/<token>")
def unduh(token):
    if token not in HASIL:
        abort(404)
    nama, data = HASIL[token]
    return send_file(io.BytesIO(data), as_attachment=True, download_name=nama,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    print("Buka http://127.0.0.1:5000 di browser (Ctrl+C untuk berhenti)")
    app.run(host="127.0.0.1", port=5000, debug=False)
