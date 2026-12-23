"""
DASHBOARD MONITORING SNT: KESIAPAN LAHAN + JARAK KE KECAMATAN TERJAUH
=====================================================================
Persiapan sekali saja :  pip install openpyxl
Menjalankan           :  python buat_dashboard_snt.py

Yang dibaca:
  1. data_peta (sudah ada di paket)      -> batas & nama kecamatan (BIG 2026)
  2. Koordinat Lokasi SNT (.xlsx)         -> daftar lokasi SNT dan titik koordinatnya
  3. Rekap Monitoring Lahan SNT (.xlsx)   -> jawaban GForm tim teknis
Hasilnya:
  dashboard_snt.html      -> klik dua kali untuk membuka
  rekap_jarak_snt.csv     -> jarak tiap SNT ke semua kecamatan di kabupatennya
  cek_data_snt.csv        -> koordinat dan jawaban yang perlu dicek

Nomor HP, NIP, dan nama PIC di jawaban GForm sengaja TIDAK dimasukkan ke dashboard.
"""
import base64, csv, difflib, io, json, math, os, re, statistics, sys, urllib.request
from datetime import datetime
from pathlib import Path

# ============ PENGATURAN (bagian yang boleh diubah) ============
SINI = Path(__file__).resolve().parent
FOLDER_PETA = SINI / "data_peta"
# Cukup potongan nama filenya (spasi atau garis bawah sama saja). Boleh juga diganti link CSV Google Sheets.
# Kalau dijalankan otomatis di GitHub, link CSV GForm diambil dari secret SNT_CSV_GFORM (lihat README_ONLINE.md).
FILE_LOKASI = os.environ.get("SNT_CSV_LOKASI") or "Koordinat Lokasi SNT"
FILE_MONITORING = os.environ.get("SNT_CSV_GFORM") or "Rekap Monitoring Lahan SNT"
FILE_SITEPLAN = "Siteplan SNT"   # opsional: daftar link site plan per lokasi (Kabupaten/Kota, Nama file, Link site plan, Halaman)
HASIL_HTML = SINI / "dashboard_snt.html"
HASIL_JARAK = SINI / "rekap_jarak_snt.csv"
HASIL_CEK = SINI / "cek_data_snt.csv"

SUDAH_ADA_BANGUNAN = ["Bogor", "Ibu Kota Nusantara"]   # tampil di peta, tidak ikut hitungan survei
TIDAK_DITAMPILKAN = ["Dumai"]                          # tidak jadi dibangun
NAMA_LAIN = {"Otorita Ibu Kota Nusantara": "Kabupaten Penajam Paser Utara"}   # wilayah batas yang dipakai

# Butir instrumen yang dinilai. Kiri: potongan judul kolom di GForm, kanan: nama singkat di dashboard.
INSTRUMEN = {
    "Legalitas": {"Dokumen Pelepasan Hak": "Pelepasan hak", "Sertifikasi Lahan": "Sertifikat lahan", "Status Sengketa": "Bebas sengketa"},
    "Perizinan": {"KKPR": "KKPR / ITR", "Persetujuan Lingkungan": "UKL-UPL / SPPL", "Pertek Lingkungan": "Pertek lingkungan",
                  "Andalalin": "Andalalin", "PBG": "PBG"},
    "Fisik dan utilitas": {"Tutupan Lahan": "Tutupan lahan", "Topografi": "Kontur tanah", "Kerawanan Bencana": "Aman bencana",
                           "Aksesibilitas": "Jalan masuk", "Jaringan Listrik": "Listrik", "Air Bersih": "Air bersih",
                           "Telekomunikasi": "Internet"},
    "Dokumentasi": {"Kelengkapan Foto Lahan": "Foto 4 arah", "Kelengkapan Foto Akses": "Foto akses jalan",
                    "Kelengkapan Foto Patok": "Foto patok", "Kelengkapan Video Drone": "Video drone",
                    "Kelengkapan Scan": "Scan dokumen"},
}
LINK = {"File Foto Lahan": "Foto 4 arah", "File Foto Akses": "Foto akses jalan", "File Foto Patok": "Foto patok",
        "File Video Drone": "Video drone", "File Scan": "Scan dokumen"}
# Aturan warna jawaban, dicek dari atas ke bawah (kata yang cocok duluan yang dipakai)
ATURAN = [("beres", r"^bebas|^aman"),
          ("belum", r"belum|sulit|sempit|>\s*500|tidak|rawan|ditolak|sengketa"),
          ("proses", r"proses|sidang|sebagian|perlu|makadam|<\s*500|lemah|rekomendasi|mediasi"),
          ("beres", r"terbit|siap|aspal|tersedia|layak|kuat|lengkap|sudah")]
# ===============================================================


# ---------- LANGKAH 1: alat bantu baca data peta ----------
def baca_js(path):
    """Berkas .js di data_peta isinya: window.NAMA={...}. Ambil bagian {...} saja."""
    teks = Path(path).read_text(encoding="utf-8")
    awal = teks.index('={"') + 1
    return json.loads(teks[awal:].strip().rstrip(";"))


def uraikan_arcs(topo):
    """TopoJSON menyimpan garis batas sebagai selisih angka; kembalikan jadi bujur/lintang."""
    if "transform" not in topo:
        return [[tuple(p) for p in a] for a in topo["arcs"]]
    (sx, sy), (tx, ty) = topo["transform"]["scale"], topo["transform"]["translate"]
    hasil = []
    for arc in topo["arcs"]:
        x = y = 0
        garis = []
        for dx, dy in arc:
            x += dx
            y += dy
            garis.append((x * sx + tx, y * sy + ty))
        hasil.append(garis)
    return hasil


def poligon_wilayah(topo, arcs):
    """-> {kode: [(cincin, nomor_arc), ...]}; satu elemen = satu daratan/pulau dari wilayah itu."""
    hasil = {}
    for g in topo["objects"]["w"]["geometries"]:
        bagian = [g["arcs"]] if g["type"] == "Polygon" else g.get("arcs", [])
        daftar = []
        for poli in bagian:
            cincin = []
            for ring in poli:
                titik = []
                for a in ring:
                    garis = arcs[a] if a >= 0 else arcs[~a][::-1]
                    titik += garis[1:] if titik else garis
                cincin.append(titik)
            daftar.append((cincin, {a if a >= 0 else ~a for ring in poli for a in ring}))
        hasil[g["properties"]["kode"]] = daftar
    return hasil


def di_dalam(lon, lat, cincin):
    """Apakah titik berada di dalam poligon? (metode ray casting)"""
    dalam = False
    for ring in cincin:
        for (x1, y1), (x2, y2) in zip(ring, ring[1:]):
            if (y1 > lat) != (y2 > lat) and lon < (x2 - x1) * (lat - y1) / (y2 - y1) + x1:
                dalam = not dalam
    return dalam


def sederhanakan(titik, tol):
    """Kurangi jumlah titik garis (Douglas-Peucker) supaya berkas HTML ringan."""
    if len(titik) < 3:
        return titik
    simpan, tumpukan = {0, len(titik) - 1}, [(0, len(titik) - 1)]
    while tumpukan:
        a, b = tumpukan.pop()
        (x1, y1), (x2, y2) = titik[a], titik[b]
        dx, dy = x2 - x1, y2 - y1
        pj = dx * dx + dy * dy
        jauh, idx = 0, None
        for i in range(a + 1, b):
            px, py = titik[i]
            t = max(0, min(1, ((px - x1) * dx + (py - y1) * dy) / pj)) if pj else 0
            d = math.hypot(px - x1 - t * dx, py - y1 - t * dy)
            if d > jauh:
                jauh, idx = d, i
        if jauh > tol:
            simpan.add(idx)
            tumpukan += [(a, idx), (idx, b)]
    return [titik[i] for i in sorted(simpan)]


# ---------- LANGKAH 2: rumus jarak ----------
def jarak_km(lat1, lon1, lat2, lon2):
    """Jarak GARIS LURUS di permukaan bumi (haversine), bukan jarak lewat jalan."""
    r = math.pi / 180
    a = (math.sin((lat2 - lat1) * r / 2) ** 2
         + math.cos(lat1 * r) * math.cos(lat2 * r) * math.sin((lon2 - lon1) * r / 2) ** 2)
    return 2 * 6371 * math.asin(math.sqrt(a))


# ---------- LANGKAH 3: baca Excel / CSV ----------
def cari_file(nama):
    """Cari file Excel/CSV di folder script yang namanya mengandung `nama`; ambil yang paling baru."""
    if nama.startswith("http"):
        return nama
    polos = lambda t: re.sub(r"[^a-z0-9]", "", t.lower())
    cocok = [f for f in SINI.iterdir() if f.suffix.lower() in (".xlsx", ".csv") and not f.name.startswith("~$")
             and polos(nama) in polos(f.stem)]
    if not cocok:
        sys.exit(f"File '{nama}' (.xlsx/.csv) tidak ketemu di {SINI}")
    return str(max(cocok, key=lambda f: f.stat().st_mtime))


def baca_tabel(sumber, judul_wajib):
    """Cari sheet yang punya kolom `judul_wajib`; sheet lain tidak disentuh. -> daftar baris (dict)"""
    if sumber.startswith("http") or sumber.lower().endswith(".csv"):
        if sumber.startswith("http"):
            with urllib.request.urlopen(sumber, timeout=60) as r:
                teks = r.read().decode("utf-8-sig")
        else:
            teks = Path(sumber).read_text(encoding="utf-8-sig")
        pemisah = ";" if teks.splitlines()[0].count(";") > teks.splitlines()[0].count(",") else ","
        lembar = [list(csv.reader(io.StringIO(teks), delimiter=pemisah))]
    else:
        try:
            import openpyxl
        except ImportError:
            sys.exit("Pasang dulu pembaca Excel:  pip install openpyxl")
        lembar = [ws.iter_rows(values_only=True) for ws in openpyxl.load_workbook(sumber, data_only=True).worksheets
                  if ws.sheet_state == "visible"]
    for baris in lembar:
        baris = iter(baris)
        judul = [str(h or "").strip() for h in next(baris, [])]
        if any(judul_wajib in h for h in judul):
            return [dict(zip(judul, r)) for r in baris if sum(v not in (None, "") for v in r) >= 3]
    sys.exit(f"Tidak ada sheet dengan kolom '{judul_wajib}' di {sumber}")


def kolom(baris, potongan):
    """Ambil isi kolom yang judulnya mengandung `potongan`."""
    for h, v in baris.items():
        if potongan.lower() in h.lower():
            return v
    sys.exit(f"Kolom '{potongan}' tidak ketemu di jawaban GForm. Judul pertanyaannya mungkin berubah.")


def rapi(v):
    t = re.sub(r"[ \t]+", " ", str(v if v is not None else "")).strip()
    return "" if t in ("-", "–") else t


def tanggal(v):
    if isinstance(v, datetime):
        return v
    for pola in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H.%M.%S", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(v).strip(), pola)
        except ValueError:
            pass
    return None


BULAN = "Jan Feb Mar Apr Mei Jun Jul Agu Sep Okt Nov Des".split()
km_teks = lambda x: "kurang dari 0,1 km" if x < 0.1 else f"{x:.1f} km".replace(".", ",")
tgl_teks = lambda d: f"{d.day} {BULAN[d.month - 1]} {d.year}" if d else ""


def kunci(nama):
    """Samakan ejaan: 'Kab. Gowa (UPT ...)' -> 'kabupatengowa'"""
    n = re.sub(r"\(.*?\)", " ", str(nama).lower())
    n = re.sub(r"[^a-z ]", " ", n)
    n = re.sub(r"^\s*(kec|kecamatan)\s+", "", n)
    n = re.sub(r"^\s*(kab|kabupaten)\s+", "kabupaten ", n)
    return re.sub(r"\s+", "", n)


def mirip(nama, pilihan):
    """Cari nama paling mirip (menoleransi beda ejaan, mis. Gunung Teluh = Gunung Tuleh)."""
    peta = {kunci(p): p for p in pilihan}
    cocok = difflib.get_close_matches(kunci(nama), list(peta), 1, 0.75)
    return peta[cocok[0]] if cocok else None


# ---------- LANGKAH 4: betulkan koordinat ----------
def kemungkinan(teks, jenis, derajat_kab):
    """Semua cara masuk akal untuk membaca satu angka koordinat -> [(nilai, cara baca, biaya)]"""
    s = re.sub(r"\.0$", "", str(teks).strip()).replace(",", ".")
    if not re.fullmatch(r"-?\d+(\.\d+)?", s):
        return []
    lat, hasil = jenis == "lat", [(float(s), "", 0)]
    if "." not in s:
        d = s.lstrip("-")
        for n in ((1, 2) if lat else (2, 3)):
            sisa = d[n:]
            if sisa:
                hasil.append((float(d[:n] + "." + sisa), "titik desimal hilang", 2))
            if len(sisa) >= 4 and int(sisa[:2]) < 60 and int(sisa[2:4]) < 60:
                nilai = int(d[:n]) + int(sisa[:2]) / 60 + float(sisa[2:4] + "." + (sisa[4:] or "0")) / 3600
                hasil.append((nilai, "derajat-menit-detik tanpa tanda pemisah", 2))
    elif not lat and abs(hasil[0][0]) > 141.5:
        hasil.append((derajat_kab + float("0." + s.split(".")[1]), "angka derajat salah ketik", 4))
    if lat:
        hasil += [(-x, (c + ", " if c else "") + "tanda minus hilang", b + 1) for x, c, b in hasil if x > 0]
    return [h for h in hasil if (-11.5 <= h[0] <= 6.5 if lat else 94.5 <= h[0] <= 141.5)]


def betulkan(a, b, kec_di, kec_tulis, derajat_kab):
    """Pilih cara baca yang titiknya jatuh di kecamatan tertulis; kalau tidak ada, di kabupatennya."""
    calon = []
    for x, y, tukar in ((a, b, 0), (b, a, 1)):
        for lat, c1, b1 in kemungkinan(x, "lat", derajat_kab):
            for lon, c2, b2 in kemungkinan(y, "lon", derajat_kab):
                kec = kec_di(lat, lon)
                if kec:
                    beda = b1 >= 2 and b2 >= 2 and c1.split(", ")[0] != c2     # lat & lon dibaca dengan cara berbeda
                    cara = list(dict.fromkeys(t for t in (c1 + ", " + c2).split(", ") if t))
                    calon.append(((kec[1] != kec_tulis, b1 + b2 + tukar + beda), lat, lon, kec,
                                  (["lintang dan bujur tertukar"] if tukar else []) + cara, beda))
    if not calon:
        return None
    calon.sort(key=lambda c: c[0])
    p = calon[0]
    lain = next((c for c in calon[1:] if not c[5] and c[0][1] <= p[0][1] and jarak_km(p[1], p[2], c[1], c[2]) > 5), None)
    return p[1], p[2], p[3], p[4], lain


def pecah_koordinat(teks):
    """Jawaban GForm: '-7.41,109.37' atau '-7,48 ; 109,29' -> dua angka"""
    t = str(teks or "").strip()
    bagian = t.split(";") if ";" in t else re.split(r",\s*(?=\d{2,3}\.)|\s+", t)
    bagian = [x.strip() for x in bagian if x.strip()]
    return bagian if len(bagian) == 2 else None


def jarak_ke_batas(lat, lon, potongan):
    """Jarak titik ke garis batas terdekat suatu kecamatan (km)."""
    kx, terdekat = math.cos(lat * math.pi / 180), 9e9
    for cincin, _ in potongan:
        for ring in cincin:
            for (x1, y1), (x2, y2) in zip(ring, ring[1:]):
                ax, ay, dx, dy = (x1 - lon) * kx, y1 - lat, (x2 - x1) * kx, y2 - y1
                pj = dx * dx + dy * dy
                t = max(0, min(1, -(ax * dx + ay * dy) / pj)) if pj else 0
                terdekat = min(terdekat, math.hypot(ax + t * dx, ay + t * dy))
    return terdekat * 111.2


# ---------- LANGKAH 5: olah jawaban GForm ----------
def nilai_jawaban(teks):
    for hasil, pola in ATURAN:
        if re.search(pola, teks.lower()):
            return hasil
    return "lain"


def luas_ha(teks):
    t = str(teks or "").lower()
    ha = re.search(r"([\d.,]+)\s*ha", t)
    if ha:
        return float(ha[1].replace(".", "").replace(",", ".")) if "," in ha[1] else float(ha[1])
    m2 = re.search(r"([\d.,]+)\s*m", t)
    return round(int(re.sub(r"\D", "", m2[1])) / 10000, 2) if m2 else None


def olah_jawaban(r):
    akhir = rapi(kolom(r, "Status Akhir Kesiapan"))
    a = akhir.lower()
    kode = "siap" if a.startswith("siap dibangun") else "catatan" if a.startswith("siap") else "belum_siap"
    butir = []
    for aspek, daftar in INSTRUMEN.items():
        for judul, singkat in daftar.items():
            jawab = rapi(kolom(r, judul))
            butir.append({"aspek": aspek, "nama": singkat, "jawab": jawab or "Belum dijawab",
                          "nilai": nilai_jawaban(jawab) if jawab else "lain"})
    link = [{"nama": n, "url": rapi(kolom(r, j))} for j, n in LINK.items()]
    petugas = re.sub(r"petugas\s*\d\s*:|\d+\s*\.|\+?\d[\d -]{7,}", "|", rapi(kolom(r, "Nama Surveyor")), flags=re.I)
    return {"kode": kode, "akhir": akhir, "tgl": tgl_teks(tanggal(kolom(r, "Tanggal Survei"))),
            "waktu": tanggal(kolom(r, "Cap waktu")) or tanggal(kolom(r, "Tanggal Survei")) or datetime.min,
            "id": rapi(kolom(r, "Kode Lokasi SNT")), "alamat": rapi(kolom(r, "Kecamatan & Desa")),
            "koordinat": rapi(kolom(r, "Titik Koordinat")),
            "luas": luas_ha(kolom(r, "Luas Lahan")), "luasAsli": rapi(kolom(r, "Luas Lahan")),
            "petugas": ", ".join(p.strip(" ,\n") for p in petugas.split("|") if p.strip(" ,\n")),
            "awal": rapi(kolom(r, "Status Awal Kepemilikan")), "peralihan": rapi(kolom(r, "Mekanisme Peralihan")),
            "butir": butir, "link": [x for x in link if x["url"].startswith("https://")],
            "teks": [{"judul": j, "isi": i} for j, i in (
                ("Rekomendasi tindak lanjut", rapi(kolom(r, "Rekomendasi Tindak Lanjut"))),
                ("Kendala legalitas", rapi(kolom(r, "Aspek Legalitas"))),
                ("Kendala perizinan", rapi(kolom(r, "Aspek Perizinan"))),
                ("Catatan fisik lahan", rapi(kolom(r, "Catatan Fisik Lahan")))) if i]}


def cek_jawaban(d, s, nama_kec):
    """Cari jawaban yang saling bertentangan."""
    temuan = []
    if s["kode"] == "siap":
        sisa = [f"{b['nama']} ({b['jawab']})" for b in s["butir"]
                if b["aspek"] in ("Legalitas", "Perizinan") and b["nilai"] != "beres"]
        if sisa:
            temuan.append("Status akhir SIAP DIBANGUN, padahal belum beres: " + ", ".join(sisa))
    gabung = " ".join(t["isi"] for t in s["teks"]).lower()
    if "minor" in s["akhir"].lower() and re.search(r"\bmayor\b", gabung):
        temuan.append("Status akhir menyebut tindak lanjut minor, tapi rekomendasinya menyebut ada isu mayor")
    kode = re.match(r"(\d\d\.\d\d)\.\d\d", s["id"])
    if kode and kode[1] != d["kodeKab"]:
        temuan.append(f"ID lokasi {s['id']} bukan kode {d['kab']} (seharusnya diawali {d['kodeKab']})")
    elif kode and kode[0] in nama_kec and nama_kec[kode[0]] != d["kec"]:
        temuan.append(f"ID lokasi {s['id']} menunjuk Kec. {nama_kec[kode[0]]}, titik SNT ada di Kec. {d['kec']}")
    return temuan


# ---------- LANGKAH 6: gabungkan lokasi + jarak + monitoring ----------
def cari_kab(nama, daftar_kab):
    k = kunci(nama)
    for calon in (k, "kabupaten" + k, "kota" + k):
        if calon in daftar_kab:
            return daftar_kab[calon]
    return None


def kelompok_daratan(poli):
    """Kelompokkan potongan wilayah yang batasnya menempel -> satu kelompok = satu daratan."""
    induk = {}

    def akar(x):
        while induk.setdefault(x, x) != x:
            x = induk[x]
        return x
    for kode, daftar in poli.items():
        for n, (_, nomor) in enumerate(daftar):
            for a in nomor:
                induk[akar(("w", kode, n))] = akar(("arc", a))
    return lambda kode, n: akar(("w", kode, n))


def daratan_titik(lat, lon, kode, poli, akar):
    for n, (cincin, _) in enumerate(poli[kode]):
        if di_dalam(lon, lat, cincin):
            return akar(kode, n)
    return None


def titik_tengah(cincin):
    """Titik di dalam satu poligon: titik beratnya, atau tengah irisan terlebar kalau titik berat jatuh di luar."""
    luar = cincin[0]
    luas = cx = cy = 0
    for (x1, y1), (x2, y2) in zip(luar, luar[1:]):
        s = x1 * y2 - x2 * y1
        luas, cx, cy = luas + s, cx + (x1 + x2) * s, cy + (y1 + y2) * s
    cx, cy = cx / (3 * luas), cy / (3 * luas)
    if di_dalam(cx, cy, cincin):
        return cy, cx
    potong = sorted(x1 + (cy - y1) * (x2 - x1) / (y2 - y1) for r in cincin
                    for (x1, y1), (x2, y2) in zip(r, r[1:]) if (y1 > cy) != (y2 > cy))
    a, b = max(zip(potong[::2], potong[1::2]), key=lambda p: p[1] - p[0])
    return cy, (a + b) / 2


def luas_cincin(r):
    return abs(sum(x1 * y2 - x2 * y1 for (x1, y1), (x2, y2) in zip(r, r[1:]))) / 2


def olah(lokasi, jawaban, inti):
    kec_semua = inti["wil"]["kec"]
    nama_kec = {k[0]: k[1] for k in kec_semua}
    daftar_kab = {kunci(r[1]): r for r in inti["wil"]["kab"]}
    prov = {r[0]: r[1] for r in inti["wil"]["prov"]}

    # 6a. pasangkan jawaban GForm ke lokasi SNT lewat nama kabupaten
    inti_nama = lambda t: re.sub(r"^(kabupaten|kota)", "", kunci(t))
    kab_lokasi = {inti_nama(r["Kabupaten/Kota"]): r["Kabupaten/Kota"] for r in lokasi}
    per_lokasi = {}
    for r in jawaban:
        tulis = rapi(kolom(r, "Kabupaten / Kota"))
        cocok = difflib.get_close_matches(inti_nama(tulis), list(kab_lokasi), 1, 0.8)
        if not cocok:
            print(f"  ! Jawaban GForm untuk '{tulis}' tidak ada di daftar lokasi, DILEWATI")
            continue
        per_lokasi.setdefault(kab_lokasi[cocok[0]], []).append(olah_jawaban(r))

    cache, hasil, geo = {}, [], {}
    for r in lokasi:
        tulis = rapi(r["Kabupaten/Kota"])
        if any(x.lower() in tulis.lower() for x in TIDAK_DITAMPILKAN):
            continue
        kab = cari_kab(NAMA_LAIN.get(tulis, tulis), daftar_kab)
        if not kab:
            print(f"  ! '{tulis}' tidak dikenali, DILEWATI")
            continue
        kode, kp = kab[0], kab[0][:2]
        if kp not in cache:
            topo = baca_js(FOLDER_PETA / "kec" / f"kec_{kp}.js")
            poli = poligon_wilayah(topo, uraikan_arcs(topo))
            cache[kp] = (poli, kelompok_daratan(poli))
        poli, akar = cache[kp]
        anak = [k for k in kec_semua if k[0].startswith(kode + ".")]
        kec_tulis = mirip(r["Kecamatan"], [k[1] for k in anak])

        def kec_di(lat, lon):
            for k in anak:
                if any(di_dalam(lon, lat, c) for c, _ in poli.get(k[0], [])):
                    return k
            return None

        # 6b. koordinat: file lokasi -> kalau tak terbaca, koordinat GForm -> kalau tidak ada, titik tengah kecamatan
        riwayat = sorted(per_lokasi.get(r["Kabupaten/Kota"], []), key=lambda s: s["waktu"])
        survei = riwayat[-1] if riwayat else None
        sumber = " | ".join(re.sub(r"\.0$", "", str(r[k])) for k in ("Lintang", "Bujur"))
        titik = betulkan(r["Lintang"], r["Bujur"], kec_di, kec_tulis, int(kab[3][1]))
        gform = pecah_koordinat(survei["koordinat"]) if survei else None
        gform = betulkan(gform[0], gform[1], kec_di, kec_tulis, int(kab[3][1])) if gform else None
        mutu, cek = "ok", []
        if titik:
            lat, lon, k_titik, cara, lain = titik
            if cara:
                mutu = "dikoreksi"
                cek.append(f"Koordinat di file ({sumber}) dibaca {lat:.5f}, {lon:.5f}: {', '.join(cara)}")
            if lain:
                mutu = "ragu"
                cek.append(f"Bisa juga dibaca {lain[1]:.5f}, {lain[2]:.5f} ({', '.join(lain[4])}), jatuh di Kec. {lain[3][1]}, "
                           f"{jarak_km(lat, lon, lain[1], lain[2]):.0f} km dari titik ini")
        elif gform:
            lat, lon, k_titik, _, _ = gform
            mutu = "gform"
            cek.append(f"Koordinat di file ({sumber}) tidak terbaca, dipakai koordinat GForm {lat:.5f}, {lon:.5f}")
        else:
            k_titik = next((k for k in anak if k[1] == kec_tulis), None)
            if not k_titik:
                print(f"  ! {tulis}: koordinat {sumber} tidak terbaca, DILEWATI")
                continue
            lat, lon = k_titik[3]
            mutu = "perkiraan"
            cek.append(f"Koordinat di file ({sumber}) tidak terbaca, sementara dipakai titik tengah Kec. {k_titik[1]}")
        if not kec_tulis:
            cek.append(f"{rapi(r['Kecamatan'])} tidak ada di data batas BIG, titiknya jatuh di Kec. {k_titik[1]}")
        elif k_titik[1] != kec_tulis:
            kt = next(k[0] for k in anak if k[1] == kec_tulis)
            cek.append(f"Tertulis Kec. {kec_tulis}, tapi titiknya di Kec. {k_titik[1]} "
                       f"({km_teks(jarak_ke_batas(lat, lon, poli[kt]))} dari batas Kec. {kec_tulis})")
        if titik and gform:
            beda = jarak_km(lat, lon, gform[0], gform[1])
            if gform[3]:
                cek.append(f"Koordinat GForm ({survei['koordinat']}): {', '.join(gform[3])}")
            if beda > 1:
                cek.append(f"Titik GForm berjarak {km_teks(beda)} dari titik di file lokasi")

        # 6c. jarak ke titik tengah semua kecamatan + ke ujung terluarnya
        darat = next((akar(k_titik[0], n) for n, (c, _) in enumerate(poli.get(k_titik[0], [])) if di_dalam(lon, lat, c)), None)
        jarak = []
        for k in anak:
            la, lo = k[3]
            potongan = poli.get(k[0], [])
            ujung = max((jarak_km(lat, lon, y, x) for c, _ in potongan for x, y in c[0]), default=None)
            daratan_kec = {akar(k[0], n) for n in range(len(potongan))}
            # Kalau titik tengah kecamatan ada di pulau lain padahal kecamatannya juga punya wilayah sedaratan
            # (mis. Kec. Sumur, Pandeglang: titiknya di Pulau Panaitan), ukur ke bagian yang sedaratan.
            geser = False
            if darat and darat in daratan_kec and not any(akar(k[0], n) == darat and di_dalam(lo, la, c)
                                                          for n, (c, _) in enumerate(potongan)):
                sedarat = [c for n, (c, _) in enumerate(potongan) if akar(k[0], n) == darat]
                la, lo = titik_tengah(max(sedarat, key=lambda c: luas_cincin(c[0])))
                geser = True
            jarak.append({"kode": k[0], "nama": k[1], "lat": la, "lon": lo, "km": round(jarak_km(lat, lon, la, lo), 1),
                          "ujung": round(ujung, 1) if ujung else None,
                          "laut": bool(darat and daratan_kec and darat not in daratan_kec), "geser": geser})
        jarak.sort(key=lambda x: -x["km"])

        d = {"nama": "SNT " + re.sub(r"\s*\(.*?\)", "", tulis).replace("Otorita ", ""), "kab": kab[1], "kodeKab": kode,
             "prov": prov[kp], "kec": k_titik[1], "lat": round(lat, 6), "lon": round(lon, 6), "mutu": mutu,
             "operasional": rapi(r.get("Status")).lower() == "operasional",
             "status": "bangunan" if any(x.lower() in tulis.lower() for x in SUDAH_ADA_BANGUNAN) else survei["kode"] if survei else "belum",
             "survei": None, "riwayat": [{"tgl": s["tgl"], "akhir": s["akhir"]} for s in riwayat[:-1]], "jarak": jarak}
        if survei:
            cek += cek_jawaban(d, survei, nama_kec)
            d["survei"] = {k: v for k, v in survei.items() if k not in ("waktu", "koordinat")}
        d["cek"] = cek
        for c in cek:
            print(f"  ! {d['nama']}: {c}")
        hasil.append(d)
        geo[kode] = {k[0]: [[[[round(x, 4), round(y, 4)] for x, y in ring] for ring in c]
                            for c, _ in poli[k[0]]] for k in anak if k[0] in poli}
    return hasil, geo


def peta_dasar():
    """Garis pantai & provinsi se-Indonesia versi ringan untuk latar."""
    topo = baca_js(FOLDER_PETA / "geo_prov.js")
    arcs = [sederhanakan(a, 0.005) for a in uraikan_arcs(topo)]
    hasil = []
    for daftar in poligon_wilayah(topo, arcs).values():
        potong = []
        for cincin, _ in daftar:
            luar = cincin[0]
            lebar = max(p[0] for p in luar) - min(p[0] for p in luar)
            tinggi = max(p[1] for p in luar) - min(p[1] for p in luar)
            if len(luar) > 3 and max(lebar, tinggi) > 0.03:
                potong.append([[[round(x, 3), round(y, 3)] for x, y in ring] for ring in cincin if len(ring) > 3])
        hasil.append(potong)
    return hasil


# ---------- LANGKAH 7: tulis hasil ----------
def tulis_csv(path, judul, baris):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(judul)
        w.writerows(baris)


def unduh_drive(url, coba=3):
    """Unduh dari Google Drive; diulang kalau Google sedang membatasi permintaan (429)."""
    import time
    for i in range(coba):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"}), timeout=180) as r:
                return r.read()
        except Exception:
            if i == coba - 1:
                raise
            time.sleep(4 * (i + 1))


def webp(png_atau_jpg, sisi, mutu):
    """Kecilkan gambar (sisi terpanjang = `sisi` px) dan simpan sebagai WebP (jauh lebih ringan dari JPEG/PNG)."""
    from PIL import Image
    im = Image.open(io.BytesIO(png_atau_jpg))
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        latar = Image.new("RGB", im.size, "white")
        latar.paste(im, mask=im.getchannel("A"))
        im = latar
    im = im.convert("RGB")
    im.thumbnail((sisi, sisi), Image.LANCZOS)
    keluar = io.BytesIO()
    im.save(keluar, "WEBP", quality=mutu, method=6)
    return keluar.getvalue()


def gambar_siteplan(fid, halaman):
    """-> (kecil, besar) sebagai data URI WebP, atau None kalau gagal. Disimpan di folder cache_siteplan
    supaya tidak diunduh ulang tiap kali dashboard dibuat. Halaman 1 cukup diambil dari pratinjau Google Drive;
    halaman lain harus dari PDF-nya (butuh pymupdf). `besar` hanya dibuat untuk halaman selain 1."""
    cache = SINI / "cache_siteplan"
    cache.mkdir(exist_ok=True)
    f_kecil, f_besar = cache / f"{fid}_h{halaman}_kecil.webp", cache / f"{fid}_h{halaman}_besar.webp"
    uri = lambda f: "data:image/webp;base64," + base64.b64encode(f.read_bytes()).decode() if f.exists() else None
    try:
        if halaman == 1 and not f_kecil.exists():
            f_kecil.write_bytes(webp(unduh_drive(f"https://drive.google.com/thumbnail?id={fid}&sz=w1400"), 800, 50))
        elif halaman > 1 and not f_besar.exists():
            import pymupdf
            isi = unduh_drive(f"https://drive.google.com/uc?export=download&id={fid}")
            if not isi.startswith(b"%PDF"):
                raise ValueError("yang terunduh bukan PDF")
            hal = pymupdf.open(stream=isi, filetype="pdf")[halaman - 1]
            png = hal.get_pixmap(matrix=pymupdf.Matrix(*[2000 / max(hal.rect.width, hal.rect.height)] * 2)).tobytes("png")
            f_besar.write_bytes(webp(png, 1800, 60))
            f_kecil.write_bytes(webp(png, 800, 50))
    except ImportError as e:
        print(f"  ! Gambar site plan butuh:  pip install pillow pymupdf  ({e})")
    except Exception as e:
        print(f"  ! Gambar site plan {fid} halaman {halaman} gagal diunduh ({e}); di dashboard diambil langsung dari Drive")
    return uri(f_kecil), uri(f_besar)


def baca_siteplan():
    """Baca 'Siteplan SNT.csv' (opsional) -> {kunci(kab/kota): {"id", "nama", "kecil", "besar"}}"""
    polos = lambda t: re.sub(r"[^a-z0-9]", "", t.lower())
    cocok = [f for f in SINI.iterdir() if f.suffix.lower() == ".csv" and polos(FILE_SITEPLAN) in polos(f.stem)]
    if not cocok:
        return {}
    hasil = {}
    for r in baca_tabel(str(cocok[0]), "Link site plan"):
        m = re.search(r"/d/([\w-]+)|[?&]id=([\w-]+)", str(kolom(r, "Link site plan")))
        if not m:
            continue
        fid, halaman = m[1] or m[2], int(float(r.get("Halaman") or 1))
        kecil, besar = gambar_siteplan(fid, halaman)
        hasil[kunci(kolom(r, "Kabupaten/Kota"))] = {"id": fid, "nama": rapi(kolom(r, "Nama file")), "hal": halaman,
                                                    "kecil": kecil, "besar": besar}
    return hasil


def kunci_dashboard(html, pengguna, sandi, logo, ulang=600_000):
    """Enkripsi seluruh dashboard (AES-256-GCM, kunci dari PBKDF2-SHA256). Yang terbit hanya halaman login
    + data acak; isinya baru terbaca di browser kalau nama pengguna dan sandinya benar."""
    try:
        from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    except ImportError:
        sys.exit("Pasang dulu:  pip install cryptography")
    import gzip, hashlib, secrets
    pengguna = pengguna.strip().lower()
    garam = hashlib.sha256(("dashboard-snt|" + pengguna).encode()).digest()[:16]
    k = hashlib.pbkdf2_hmac("sha256", (pengguna + "\n" + sandi).encode(), garam, ulang)
    iv = secrets.token_bytes(12)
    sandiacak = AESGCM(k).encrypt(iv, gzip.compress(html.encode("utf-8"), 9), None)
    b64 = lambda b: base64.b64encode(b).decode()
    data = json.dumps({"g": b64(garam), "iv": b64(iv), "n": ulang, "d": b64(sandiacak)})
    halaman = (SINI / "template_kunci.html").read_text(encoding="utf-8")
    return halaman.replace("/*LOGO*/", logo).replace("/*KUNCI*/null", data)


def main():
    if not (FOLDER_PETA / "inti.js").exists():
        sys.exit(f"Folder peta tidak ketemu: {FOLDER_PETA}\nFolder 'data_peta' dari paket harus ada di sebelah script ini.")
    inti = baca_js(FOLDER_PETA / "inti.js")
    print("Mengolah lokasi dan jawaban GForm. Yang perlu dicek:")
    data, geo = olah(baca_tabel(cari_file(FILE_LOKASI), "Lintang"), baca_tabel(cari_file(FILE_MONITORING), "Status Akhir Kesiapan"), inti)
    if not data:
        sys.exit("Tidak ada lokasi yang bisa diolah.")

    siteplan = baca_siteplan()
    for d in data:
        d["siteplan"] = siteplan.get(kunci(d["kab"]))
    if siteplan:
        print(f"  Site plan: {sum(bool(d['siteplan']) for d in data)} dari {len(data)} lokasi punya gambar")

    koma = lambda x: "" if x is None else str(x).replace(".", ",")
    tulis_csv(HASIL_JARAK, ["SNT", "Kab/Kota", "Provinsi", "Urutan terjauh", "Kecamatan", "Jarak garis lurus (km)",
                            "Jarak ke ujung wilayah (km)", "Beda daratan"],
              [[d["nama"], d["kab"], d["prov"], n, j["nama"], koma(j["km"]), koma(j["ujung"]), "ya" if j["laut"] else ""]
               for d in data for n, j in enumerate(d["jarak"], 1)])
    tulis_csv(HASIL_CEK, ["SNT", "Yang perlu dicek"], [[d["nama"], c] for d in data for c in d["cek"]])

    isi = json.dumps({"snt": data, "geo": geo, "dasar": peta_dasar(), "dibuat": tgl_teks(datetime.now()) + datetime.now().strftime(", %H.%M WIB")},
                     ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")
    logo = "data:image/png;base64," + base64.b64encode((SINI / "lib/logo_snt_kecil.png").read_bytes()).decode()
    html = (SINI / "template_dashboard.html").read_text(encoding="utf-8")
    for tanda, ganti in (("/*LEAFLET_CSS*/", (SINI / "lib/leaflet.css").read_text(encoding="utf-8")),
                         ("/*LEAFLET_JS*/", (SINI / "lib/leaflet.js").read_text(encoding="utf-8")),
                         ("/*LOGO*/", logo),
                         ("/*DATA*/null", isi)):
        html = html.replace(tanda, ganti)
    if os.environ.get("SNT_SANDI"):
        html = kunci_dashboard(html, os.environ.get("SNT_PENGGUNA", ""), os.environ["SNT_SANDI"], logo)
        print("Dashboard dikunci dengan nama pengguna dan sandi.")
    HASIL_HTML.write_text(html, encoding="utf-8")

    pantau = [d for d in data if d["status"] != "bangunan"]
    print(f"\nSelesai: {len(pantau)} lokasi dipantau, {sum(bool(d['survei']) for d in pantau)} sudah disurvei")
    for d in sorted(data, key=lambda d: -d["jarak"][0]["km"]):
        j = d["jarak"][0]
        print(f"  {d['nama']:<32} {j['nama']:<20} {j['km']:>6.1f} km{'  (beda daratan)' if j['laut'] else ''}")
    print(f"\nBuka: {HASIL_HTML}")


if __name__ == "__main__":
    main()
