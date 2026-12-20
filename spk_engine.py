"""
spk_engine.py - Mesin SPK APOTEK NURANI FARMA (AHP + SAW).

Murni Python (tanpa Flask/SQLAlchemy) supaya mudah diuji dan selaras 1:1
dengan 'Perhitungan AHP SAW Revisiii.xlsx':

  Sheet 'Stok Obat'         -> hitung_turunan()
  Sheet 'Matriks Keputusan' -> nilai_kriteria(), matriks_keputusan()
  Sheet 'AHP'               -> ahp_hitung()
  Sheet 'SAW'               -> saw_hitung()
  Sheet 'Hasil Ranking'     -> jalankan_spk()['ranking']
"""
from __future__ import annotations

import math
from decimal import Decimal, ROUND_HALF_UP

# --------------------------------------------------------------------------
# Konstanta
# --------------------------------------------------------------------------
CR_LIMIT = 0.10
DEFAULT_MARKUP = 0.125
MIN_KRITERIA = 5
MIN_ALTERNATIF = 30

# Indeks Acak (Random Index) Saaty. n=5 -> 1.12 (sesuai Excel).
RI_TABLE = {1: 0.0, 2: 0.0, 3: 0.58, 4: 0.90, 5: 1.12, 6: 1.24,
            7: 1.32, 8: 1.41, 9: 1.45, 10: 1.49}

SAATY_SKALA = [
    (1, "Sama penting", "Dua kriteria punya pengaruh yang sama terhadap tujuan."),
    (2, "Antara 1 dan 3", "Nilai tengah (kompromi)."),
    (3, "Sedikit lebih penting", "Penilaian sedikit mendukung satu kriteria dibanding yang lain."),
    (4, "Antara 3 dan 5", "Nilai tengah (kompromi)."),
    (5, "Lebih penting", "Satu kriteria jelas lebih kuat dibanding yang lain."),
    (6, "Antara 5 dan 7", "Nilai tengah (kompromi)."),
    (7, "Sangat lebih penting", "Satu kriteria sangat dominan dalam praktik."),
    (8, "Antara 7 dan 9", "Nilai tengah (kompromi)."),
    (9, "Mutlak lebih penting", "Bukti yang mendukung satu kriteria berada pada tingkat tertinggi."),
]

# Atribut turunan yang dapat dipakai sebagai sumber nilai kriteria.
ATRIBUT_LABEL = {
    "keluar_tahun": "Keluar/Tahun",
    "laba_tahun": "Estimasi Laba/Tahun (Rp)",
    "sisa_stok": "Sisa Stok (Order - Keluar)",
    "harga_beli": "Harga Beli (Rp)",
    "untung_unit": "Keuntungan/Unit (Rp)",
}

TIPE_BENEFIT = "Benefit"
TIPE_COST = "Cost"

KRITERIA_DEFAULT = [
    {"kode": "C1", "nama": "Tingkat Penjualan (Keluar/Tahun)",
     "sumber": "Kolom J 'Stok Obat' (Keluar/Tahun)", "tipe": TIPE_BENEFIT,
     "atribut": "keluar_tahun",
     "alasan": "Semakin banyak obat keluar per tahun, semakin tinggi permintaannya."},
    {"kode": "C2", "nama": "Estimasi Laba/Tahun (Rp)",
     "sumber": "Keuntungan/Unit × Keluar/Tahun", "tipe": TIPE_BENEFIT,
     "atribut": "laba_tahun",
     "alasan": "Semakin besar laba tahunan, semakin besar kontribusi keuntungan obat."},
    {"kode": "C3", "nama": "Sisa Stok (Order − Keluar)",
     "sumber": "Kolom K 'Stok Obat' (Order/Tahun − Keluar/Tahun)", "tipe": TIPE_COST,
     "atribut": "sisa_stok",
     "alasan": "Semakin sedikit stok tersisa, semakin tinggi prioritas pembelian kembali."},
    {"kode": "C4", "nama": "Harga Beli (Rp)",
     "sumber": "Kolom D 'Stok Obat' (Harga Beli)", "tipe": TIPE_COST,
     "atribut": "harga_beli",
     "alasan": "Semakin murah harga beli, semakin ringan modal yang dikeluarkan."},
    {"kode": "C5", "nama": "Keuntungan/Unit (Rp)",
     "sumber": "Harga Jual Digenapkan (F) − Harga Beli (D)", "tipe": TIPE_BENEFIT,
     "atribut": "untung_unit",
     "alasan": "Semakin besar untung per unit, semakin menguntungkan tiap penjualan."},
]

# (kriteria A baris, kriteria B kolom, nilai Saaty, alasan) - urutan sama dengan sheet AHP.
PERBANDINGAN_DEFAULT = [
    ("C1", "C2", 1 / 2, "Estimasi laba/tahun sedikit lebih penting dari tingkat penjualan karena laba sudah memuat volume sekaligus margin. Maka C1 dinilai 1/2 terhadap C2."),
    ("C1", "C3", 3, "Tingkat penjualan sedikit lebih penting dari sisa stok."),
    ("C1", "C4", 5, "Tingkat penjualan jelas lebih penting dari harga beli; obat laku diutamakan walau harganya mahal."),
    ("C1", "C5", 2, "Tingkat penjualan sedikit di atas keuntungan/unit (nilai tengah 2)."),
    ("C2", "C3", 5, "Laba tahunan jelas lebih penting dari sisa stok."),
    ("C2", "C4", 7, "Laba tahunan sangat dominan dibanding harga beli: laba adalah hasil akhir, harga beli hanya sebagian dari biaya."),
    ("C2", "C5", 3, "Laba tahunan sedikit lebih penting dari keuntungan/unit karena sudah memuat volume penjualan."),
    ("C3", "C4", 2, "Sisa stok sedikit di atas harga beli (nilai tengah 2)."),
    ("C3", "C5", 1 / 3, "Sisa stok kurang penting dibanding keuntungan/unit. Maka C3 dinilai 1/3 terhadap C5."),
    ("C4", "C5", 1 / 5, "Harga beli jauh kurang penting dibanding keuntungan/unit. Maka C4 dinilai 1/5 terhadap C5."),
]

KATEGORI_PRIORITAS = [
    ("Prioritas Tinggi", "Utamakan pengadaan / restock."),
    ("Prioritas Sedang", "Pantau dan pesan sesuai kebutuhan."),
    ("Prioritas Rendah", "Tunda atau kurangi pengadaan; evaluasi perputaran stok."),
]


# --------------------------------------------------------------------------
# Utilitas umum
# --------------------------------------------------------------------------
def round_excel(x, digits: int = 0):
    """ROUND ala Excel (setengah dibulatkan menjauhi nol), bukan banker's rounding.
    digits negatif = pembulatan ke puluhan/ratusan/ribuan (mis. -3 = ribuan)."""
    d = Decimal(format(float(x), ".15g"))
    q = Decimal(1).scaleb(-digits)
    hasil = d.quantize(q, rounding=ROUND_HALF_UP)
    return int(hasil) if digits <= 0 else float(hasil)


def _num(v, default=0.0) -> float:
    try:
        if v is None or v == "":
            return float(default)
        return float(v)
    except (TypeError, ValueError):
        return float(default)


def pecahan_label(x: float) -> str:
    """Bentuk pecahan seperti kolom 'Bentuk pecahan' di sheet AHP (3 -> '3', 1/3 -> '1/3')."""
    x = float(x)
    if x >= 1:
        r = round(x)
        return str(int(r)) if abs(x - r) < 1e-9 else f"{x:.4f}"
    inv = 1 / x
    r = round(inv)
    return f"1/{int(r)}" if abs(inv - r) < 1e-9 else f"{x:.4f}"


def label_saaty(x: float) -> str:
    k = round(x if x >= 1 else 1 / x)
    k = max(1, min(9, int(k)))
    return SAATY_SKALA[k - 1][1]


# --------------------------------------------------------------------------
# 1. Kolom turunan 'Stok Obat'
# --------------------------------------------------------------------------
def hitung_turunan(harga_beli, order_bulan, keluar_bulan,
                   markup: float = DEFAULT_MARKUP) -> dict:
    """Menghitung kolom E, F, I, J, K, L, M sheet 'Stok Obat' (+ untung/unit & laba/tahun)."""
    hb = _num(harga_beli)
    ob = _num(order_bulan)
    kb = _num(keluar_bulan)
    mk = _num(markup, DEFAULT_MARKUP)

    harga_jual = round_excel(hb * (1 + mk), 0)          # E = ROUND(D*(1+markup),0)
    harga_jual_genap = round_excel(harga_jual, -3)      # F = ROUND(E,-3)
    order_tahun = ob * 12                               # I = G*12
    keluar_tahun = kb * 12                              # J = H*12
    sisa_stok = order_tahun - keluar_tahun              # K = I-J
    omset_bulan = kb * harga_jual_genap                 # L = H*F
    omset_tahun = keluar_tahun * harga_jual_genap       # M = J*F
    untung_unit = harga_jual_genap - hb                 # Matriks Keputusan kol. G
    return {
        "harga_jual": harga_jual,
        "harga_jual_genap": harga_jual_genap,
        "order_tahun": order_tahun,
        "keluar_tahun": keluar_tahun,
        "sisa_stok": sisa_stok,
        "omset_bulan": omset_bulan,
        "omset_tahun": omset_tahun,
        "untung_unit": untung_unit,
        "laba_tahun": untung_unit * keluar_tahun,       # Matriks Keputusan kol. D = G*C
    }


# --------------------------------------------------------------------------
# 2. Matriks keputusan
# --------------------------------------------------------------------------
def nilai_kriteria(obat: dict) -> dict:
    """Nilai atribut obat (dict) untuk dipetakan ke kriteria. Bila atribut turunan belum
    ada di dict, dihitung dari harga_beli/order_bulan/keluar_bulan."""
    if "untung_unit" not in obat or "laba_tahun" not in obat:
        obat = {**obat, **hitung_turunan(obat.get("harga_beli"), obat.get("order_bulan"),
                                          obat.get("keluar_bulan"),
                                          obat.get("markup", DEFAULT_MARKUP))}
    return {a: _num(obat.get(a)) for a in ATRIBUT_LABEL}


def matriks_keputusan(obat_list: list[dict], kriteria: list[dict]) -> list[list[float]]:
    """Matriks X (alternatif x kriteria) mengikuti urutan 'kriteria' (key: atribut)."""
    hasil = []
    for o in obat_list:
        nk = nilai_kriteria(o)
        hasil.append([nk[k["atribut"]] for k in kriteria])
    return hasil


# --------------------------------------------------------------------------
# 3. AHP
# --------------------------------------------------------------------------
def bangun_matriks(kodes: list[str], perbandingan: dict) -> list[list[float]]:
    """Matriks berpasangan n x n dari dict {(kodeA, kodeB): nilai}.
    Sisi kebalikan (j,i) = 1/nilai otomatis. Pasangan yang kurang -> ValueError."""
    n = len(kodes)
    idx = {k: i for i, k in enumerate(kodes)}
    A = [[None] * n for _ in range(n)]
    for i in range(n):
        A[i][i] = 1.0
    for (a, b), v in perbandingan.items():
        if a not in idx or b not in idx or a == b:
            continue
        v = float(v)
        if v <= 0:
            raise ValueError(f"Nilai perbandingan {a} vs {b} harus > 0.")
        i, j = idx[a], idx[b]
        A[i][j] = v
        A[j][i] = 1 / v
    kurang = [f"{kodes[i]} vs {kodes[j]}" for i in range(n) for j in range(i + 1, n)
              if A[i][j] is None]
    if kurang:
        raise ValueError("Pasangan perbandingan belum lengkap: " + ", ".join(kurang))
    return A


def ahp_hitung(kodes: list[str], perbandingan: dict, nama: dict | None = None) -> dict:
    """AHP lengkap (Langkah 1-6 sheet 'AHP'). Hasil berisi tipe data JSON-aman."""
    n = len(kodes)
    if n < 2:
        raise ValueError("AHP memerlukan minimal 2 kriteria.")
    A = bangun_matriks(kodes, perbandingan)

    jumlah_kolom = [sum(A[i][j] for i in range(n)) for j in range(n)]          # baris 46
    normal = [[A[i][j] / jumlah_kolom[j] for j in range(n)] for i in range(n)]  # B50:F54
    jumlah_baris = [sum(r) for r in normal]                                    # kolom G
    bobot = [s / n for s in jumlah_baris]                                      # kolom H

    aw = [sum(A[i][j] * bobot[j] for j in range(n)) for i in range(n)]         # kolom B59:B63
    rasio = [aw[i] / bobot[i] for i in range(n)]                               # kolom C59:C63
    lambda_max = sum(rasio) / n
    ci = (lambda_max - n) / (n - 1)
    ri = RI_TABLE.get(n, RI_TABLE[10])
    cr = ci / ri if ri > 0 else 0.0
    konsisten = cr <= CR_LIMIT + 1e-12
    kesimpulan = ("KONSISTEN (CR ≤ 0,1): bobot layak dipakai" if konsisten
                  else "TIDAK KONSISTEN (CR > 0,1): revisi penilaian")

    pasangan = []
    for i in range(n):
        for j in range(i + 1, n):
            v = A[i][j]
            pasangan.append({
                "pasangan": f"{kodes[i]} vs {kodes[j]}",
                "a": kodes[i], "b": kodes[j], "nilai": v,
                "pecahan": pecahan_label(v),
                "kebalikan": pecahan_label(1 / v),
                "tingkat": label_saaty(v),
                "interpretasi": ("Kedua kriteria sama penting" if abs(v - 1) < 1e-12 else
                                 (f"{(nama or {}).get(kodes[i], kodes[i])} lebih penting dari "
                                  f"{(nama or {}).get(kodes[j], kodes[j])}" if v > 1 else
                                  f"{(nama or {}).get(kodes[j], kodes[j])} lebih penting dari "
                                  f"{(nama or {}).get(kodes[i], kodes[i])}")),
            })
    return {
        "kodes": list(kodes), "n": n, "pasangan": pasangan,
        "matriks": A, "jumlah_kolom": jumlah_kolom, "normal": normal,
        "jumlah_baris": jumlah_baris, "bobot": bobot,
        "bobot_persen": [b * 100 for b in bobot], "total_bobot": sum(bobot),
        "aw": aw, "rasio": rasio, "lambda_max": lambda_max,
        "ci": ci, "ri": ri, "cr": cr, "cr_limit": CR_LIMIT,
        "konsisten": konsisten, "kesimpulan": kesimpulan,
    }


# --------------------------------------------------------------------------
# 4. SAW
# --------------------------------------------------------------------------
def beri_peringkat(skor: list[float]) -> list[int]:
    """Peringkat 1..N (skor tertinggi = 1). Skor sama -> baris lebih awal di atas,
    identik dengan =RANK(...)+COUNTIF($M$7:M7,M7)-1 di Excel."""
    urut = sorted(range(len(skor)), key=lambda i: (-round(skor[i], 12), i))
    rank = [0] * len(skor)
    for pos, i in enumerate(urut, start=1):
        rank[i] = pos
    return rank


def _tipe_norm(t: str) -> str:
    t = str(t).strip().lower()
    if t == "benefit":
        return TIPE_BENEFIT
    if t == "cost":
        return TIPE_COST
    raise ValueError(f"Tipe kriteria tidak dikenal: '{t}' (gunakan Benefit/Cost).")


def saw_hitung(X: list[list[float]], tipe: list[str], bobot: list[float]) -> dict:
    """
    Benefit : r = x / x_maks              (x_maks <= 0 -> 0)
    Cost    : r = x_min_positif / x       (x <= 0 -> r = 1)
    Skor    : V = sum(w_j * r_ij)
    """
    m = len(X)
    n = len(tipe)
    tipe = [_tipe_norm(t) for t in tipe]
    if len(bobot) != n:
        raise ValueError("Jumlah bobot tidak sama dengan jumlah kriteria.")
    maks = [max(X[i][j] for i in range(m)) if m else 0.0 for j in range(n)]
    min_pos = []
    for j in range(n):
        positif = [X[i][j] for i in range(m) if X[i][j] > 0]
        min_pos.append(min(positif) if positif else None)

    R = []
    for i in range(m):
        baris = []
        for j in range(n):
            x = X[i][j]
            if tipe[j] == TIPE_BENEFIT:
                baris.append(x / maks[j] if maks[j] > 0 else 0.0)
            else:
                baris.append(1.0 if (x <= 0 or min_pos[j] is None) else min_pos[j] / x)
        R.append(baris)
    terbobot = [[R[i][j] * bobot[j] for j in range(n)] for i in range(m)]
    skor = [sum(r) for r in terbobot]
    return {"maks": maks, "min_positif": min_pos, "r": R, "terbobot": terbobot,
            "skor": skor, "peringkat": beri_peringkat(skor), "tipe": tipe,
            "bobot": list(bobot)}


# --------------------------------------------------------------------------
# 5. Pipeline AHP -> SAW -> Ranking
# --------------------------------------------------------------------------
def kategori_prioritas(peringkat: int, total: int) -> str:
    """Bagi ranking menjadi 3 kelompok sama besar (atas/tengah/bawah)."""
    if total <= 0:
        return KATEGORI_PRIORITAS[1][0]
    sepertiga = math.ceil(total / 3)
    if peringkat <= sepertiga:
        return KATEGORI_PRIORITAS[0][0]
    if peringkat <= 2 * sepertiga:
        return KATEGORI_PRIORITAS[1][0]
    return KATEGORI_PRIORITAS[2][0]


def rekomendasi_prioritas(kategori: str) -> str:
    return dict(KATEGORI_PRIORITAS).get(kategori, "")


def jalankan_spk(obat_list: list[dict], kriteria: list[dict], perbandingan: dict) -> dict:
    """
    obat_list   : list dict {id, no, nama, harga_beli, order_bulan, keluar_bulan, ...turunan}
    kriteria    : list dict {kode, nama, tipe, atribut} (urutan = urutan matriks)
    perbandingan: {(kodeA, kodeB): nilai}
    """
    if not obat_list:
        raise ValueError("Belum ada data obat pada periode ini.")
    kodes = [k["kode"] for k in kriteria]
    nama = {k["kode"]: k["nama"] for k in kriteria}
    ahp = ahp_hitung(kodes, perbandingan, nama)
    X = matriks_keputusan(obat_list, kriteria)
    saw = saw_hitung(X, [k["tipe"] for k in kriteria], ahp["bobot"])

    total = len(obat_list)
    ranking = []
    for i, o in enumerate(obat_list):
        kontrib = saw["terbobot"][i]
        j_max = max(range(len(kodes)), key=lambda j: kontrib[j])
        j_min = min(range(len(kodes)), key=lambda j: kontrib[j])
        kat = kategori_prioritas(saw["peringkat"][i], total)
        ranking.append({
            "id": o.get("id"), "no": o.get("no"), "nama": o.get("nama"),
            "satuan": o.get("satuan"),
            "nilai": X[i], "r": saw["r"][i], "terbobot": kontrib,
            "skor": saw["skor"][i], "peringkat": saw["peringkat"][i],
            "kategori": kat, "rekomendasi": rekomendasi_prioritas(kat),
            "faktor_kuat": kodes[j_max], "faktor_lemah": kodes[j_min],
        })
    ranking.sort(key=lambda r: r["peringkat"])
    return {"kriteria": kriteria, "kodes": kodes, "ahp": ahp, "X": X, "saw": saw,
            "alternatif": [{"id": o.get("id"), "no": o.get("no"), "nama": o.get("nama")}
                           for o in obat_list],
            "ranking": ranking}


def evaluasi_peringkat(hasil: dict, n: int = 5) -> dict:
    """Ringkasan evaluasi: n peringkat teratas & terbawah + statistik skor."""
    rk = hasil["ranking"]
    n = max(1, min(n, len(rk)))
    skor = [r["skor"] for r in rk]
    return {
        "atas": rk[:n],
        "bawah": rk[-n:],
        "skor_maks": max(skor), "skor_min": min(skor), "skor_rata2": sum(skor) / len(skor),
        "jumlah": len(rk),
        "per_kategori": {k: sum(1 for r in rk if r["kategori"] == k) for k, _ in KATEGORI_PRIORITAS},
        "konsisten": hasil["ahp"]["konsisten"], "cr": hasil["ahp"]["cr"],
    }


# --------------------------------------------------------------------------
# 6. Simulasi sensitivitas bobot (total bobot tetap = 1)
# --------------------------------------------------------------------------
def normalisasi_bobot(bobot: list[float]) -> list[float]:
    """Skala ulang agar total = 1 (bobot negatif dianggap 0)."""
    b = [max(0.0, float(x)) for x in bobot]
    s = sum(b)
    if s <= 0:
        return [1 / len(b)] * len(b)
    return [x / s for x in b]


def sesuaikan_bobot(bobot: list[float], indeks: int, nilai_baru: float) -> list[float]:
    """Ubah bobot satu kriteria; sisa (1 - nilai_baru) dibagi ke kriteria lain
    secara proporsional terhadap bobot awalnya. Total selalu 1."""
    n = len(bobot)
    nilai_baru = min(1.0, max(0.0, float(nilai_baru)))
    lain = [j for j in range(n) if j != indeks]
    total_lain = sum(bobot[j] for j in lain)
    hasil = list(bobot)
    hasil[indeks] = nilai_baru
    sisa = 1 - nilai_baru
    for j in lain:
        hasil[j] = sisa * (bobot[j] / total_lain) if total_lain > 0 else sisa / len(lain)
    return hasil


def _skor_dari_r(R: list[list[float]], bobot: list[float]) -> list[float]:
    return [sum(r * w for r, w in zip(baris, bobot)) for baris in R]


def simulasi_bobot(hasil: dict, bobot_baru: list[float], normalisasi: bool = True) -> dict:
    """Bandingkan peringkat dasar vs peringkat dengan bobot baru (nilai r tetap)."""
    kodes = hasil["kodes"]
    if len(bobot_baru) != len(kodes):
        raise ValueError("Jumlah bobot simulasi tidak sama dengan jumlah kriteria.")
    bw = normalisasi_bobot(bobot_baru) if normalisasi else list(bobot_baru)
    R = hasil["saw"]["r"]
    skor_baru = _skor_dari_r(R, bw)
    rank_baru = beri_peringkat(skor_baru)
    skor_dasar = hasil["saw"]["skor"]
    rank_dasar = hasil["saw"]["peringkat"]
    baris = []
    for i, alt in enumerate(hasil["alternatif"]):
        baris.append({
            **alt,
            "skor_dasar": skor_dasar[i], "peringkat_dasar": rank_dasar[i],
            "skor_baru": skor_baru[i], "peringkat_baru": rank_baru[i],
            "selisih_peringkat": rank_dasar[i] - rank_baru[i],   # >0 = naik
        })
    baris.sort(key=lambda r: r["peringkat_baru"])
    return {"bobot_dasar": hasil["saw"]["bobot"], "bobot_baru": bw, "kodes": kodes,
            "total_bobot": sum(bw), "baris": baris,
            "berubah": sum(1 for b in baris if b["selisih_peringkat"] != 0)}


def sapuan_sensitivitas(hasil: dict, indeks: int, langkah: int = 10, top_n: int = 5) -> dict:
    """Data grafik garis: skor top-N alternatif saat bobot satu kriteria disapu 0..100%
    (bobot lain disesuaikan proporsional, total tetap 1)."""
    bobot = hasil["saw"]["bobot"]
    R = hasil["saw"]["r"]
    titik = [k / langkah for k in range(langkah + 1)]
    top_idx = [i for i, p in sorted(enumerate(hasil["saw"]["peringkat"]), key=lambda t: t[1])][:top_n]
    seri = {i: {"skor": [], "peringkat": []} for i in top_idx}
    for w in titik:
        bw = sesuaikan_bobot(bobot, indeks, w)
        skor = _skor_dari_r(R, bw)
        rank = beri_peringkat(skor)
        for i in top_idx:
            seri[i]["skor"].append(skor[i])
            seri[i]["peringkat"].append(rank[i])
    return {
        "kriteria": hasil["kodes"][indeks], "x": titik, "bobot_dasar_x": bobot[indeks],
        "seri": [{"id": hasil["alternatif"][i]["id"], "nama": hasil["alternatif"][i]["nama"],
                  **seri[i]} for i in top_idx],
    }


# --------------------------------------------------------------------------
# 7. Validasi (dipakai saat upload & simpan form)
# --------------------------------------------------------------------------
def validasi_kriteria(kriteria: list[dict]) -> dict:
    err, warn = [], []
    if len(kriteria) < MIN_KRITERIA:
        warn.append(f"Jumlah kriteria {len(kriteria)} < minimal {MIN_KRITERIA}.")
    if len(kriteria) < 2:
        err.append("Minimal 2 kriteria diperlukan untuk AHP.")
    kode_set = set()
    for k in kriteria:
        kode = str(k.get("kode", "")).strip()
        if not kode:
            err.append("Ada kriteria tanpa kode.")
        elif kode in kode_set:
            err.append(f"Kode kriteria ganda: {kode}.")
        kode_set.add(kode)
        try:
            _tipe_norm(k.get("tipe", ""))
        except ValueError as e:
            err.append(f"{kode}: {e}")
        if k.get("atribut") not in ATRIBUT_LABEL:
            err.append(f"{kode}: atribut sumber '{k.get('atribut')}' tidak dikenal.")
    if len(kriteria) > 10:
        err.append("Maksimal 10 kriteria (tabel RI Saaty tersedia sampai n = 10).")
    return {"errors": err, "warnings": warn}


def validasi_perbandingan(kodes: list[str], perbandingan: dict) -> dict:
    err = []
    n = len(kodes)
    ada = set()
    for (a, b), v in perbandingan.items():
        if a in kodes and b in kodes and a != b:
            ada.add(frozenset((a, b)))
            try:
                v = float(v)
            except (TypeError, ValueError):
                err.append(f"{a} vs {b}: nilai bukan angka.")
                continue
            if not (1 / 9 - 1e-9 <= v <= 9 + 1e-9):
                err.append(f"{a} vs {b}: nilai {v:.4g} di luar skala Saaty (1/9 s.d. 9).")
    for i in range(n):
        for j in range(i + 1, n):
            if frozenset((kodes[i], kodes[j])) not in ada:
                err.append(f"Pasangan {kodes[i]} vs {kodes[j]} belum diisi.")
    return {"errors": err, "warnings": []}


def validasi_alternatif(obat_list: list[dict]) -> dict:
    err, warn = [], []
    if len(obat_list) < 2:
        err.append("Minimal 2 alternatif obat diperlukan.")
    elif len(obat_list) < MIN_ALTERNATIF:
        warn.append(f"Jumlah alternatif {len(obat_list)} < minimal {MIN_ALTERNATIF}.")
    nama_set = set()
    for o in obat_list:
        nm = str(o.get("nama") or "").strip()
        if not nm:
            err.append(f"No {o.get('no')}: nama obat kosong.")
            continue
        if nm.lower() in nama_set:
            warn.append(f"Nama obat ganda: {nm}.")
        nama_set.add(nm.lower())
        t = hitung_turunan(o.get("harga_beli"), o.get("order_bulan"), o.get("keluar_bulan"),
                           o.get("markup", DEFAULT_MARKUP))
        if _num(o.get("harga_beli")) <= 0:
            warn.append(f"{nm}: harga beli ≤ 0.")
        if t["sisa_stok"] < 0:
            warn.append(f"{nm}: keluar/tahun melebihi order/tahun (sisa stok negatif).")
        if t["untung_unit"] < 0:
            warn.append(f"{nm}: keuntungan/unit negatif setelah pembulatan harga jual.")
    return {"errors": err, "warnings": warn}


# --------------------------------------------------------------------------
# 8. Drill Down dashboard (Tahap 7) - fungsi murni, hanya-baca
#    Semua fungsi menerima dict hasil dari jalankan_spk() dan tidak mengubahnya.
# --------------------------------------------------------------------------
def _peta_indeks(hasil: dict) -> dict:
    """{id obat: indeks alternatif} sesuai urutan matriks keputusan."""
    return {alt["id"]: i for i, alt in enumerate(hasil["alternatif"])}


def _baris_ranking(hasil: dict, indeks: int) -> dict:
    """Baris 'ranking' milik alternatif ke-indeks. Peringkat 1..N unik, jadi baris
    ranking (terurut menurut peringkat) dapat dicari langsung tanpa bergantung pada id."""
    return hasil["ranking"][hasil["saw"]["peringkat"][indeks] - 1]


def rincian_kriteria(hasil: dict, kode: str) -> dict:
    """Level menengah: rincian satu kriteria (bobot, aturan normalisasi, statistik nilai,
    dan kontribusi tiap obat terhadap skor). KeyError bila kode tidak dikenal."""
    kodes = hasil["kodes"]
    if kode not in kodes:
        raise KeyError(kode)
    j = kodes.index(kode)
    kr, saw = hasil["kriteria"][j], hasil["saw"]
    tipe = saw["tipe"][j]
    bobot = saw["bobot"][j]
    m = len(hasil["alternatif"])
    kolom = [hasil["X"][i][j] for i in range(m)]
    kontrib = [saw["terbobot"][i][j] for i in range(m)]
    rank_k = beri_peringkat(kontrib)
    obat = []
    for i, alt in enumerate(hasil["alternatif"]):
        rk = _baris_ranking(hasil, i)
        skor = saw["skor"][i]
        obat.append({
            "id": alt["id"], "no": alt.get("no"), "nama": alt.get("nama"), "satuan": rk.get("satuan"),
            "nilai": kolom[i], "r": saw["r"][i][j], "kontribusi": kontrib[i],
            "porsi": kontrib[i] / skor if skor > 0 else 0.0,
            "peringkat_kriteria": rank_k[i],
            "skor": skor, "peringkat": saw["peringkat"][i], "kategori": rk["kategori"],
        })
    obat.sort(key=lambda o: o["peringkat_kriteria"])
    total_skor = sum(saw["skor"])
    total_kontrib = sum(kontrib)
    return {
        "kode": kode, "nama": kr.get("nama"), "tipe": tipe, "atribut": kr.get("atribut"),
        "atribut_label": ATRIBUT_LABEL.get(kr.get("atribut"), kr.get("atribut")),
        "sumber": kr.get("sumber", ""), "alasan": kr.get("alasan", ""),
        "bobot": bobot, "bobot_persen": bobot * 100,
        "aturan": ATURAN_NORMALISASI[tipe],
        "acuan": {"maks": saw["maks"][j], "min_positif": saw["min_positif"][j]},
        "statistik": {
            "jumlah": m, "maks": max(kolom) if m else 0.0, "min": min(kolom) if m else 0.0,
            "rata2": sum(kolom) / m if m else 0.0,
            "total_kontribusi": total_kontrib,
            "porsi_skor_total": total_kontrib / total_skor if total_skor > 0 else 0.0,
        },
        "obat": obat,
    }


def rincian_kategori(hasil: dict, kategori: str) -> dict:
    """Level menengah: obat dalam satu kelompok prioritas + kontribusi rata-rata tiap kriteria.
    KeyError bila nama kategori tidak dikenal."""
    nama_kat = [k for k, _ in KATEGORI_PRIORITAS]
    if kategori not in nama_kat:
        raise KeyError(kategori)
    rows = [r for r in hasil["ranking"] if r["kategori"] == kategori]   # sudah urut peringkat
    kodes, saw = hasil["kodes"], hasil["saw"]
    jml = len(rows)
    rata = [sum(r["terbobot"][j] for r in rows) / jml if jml else 0.0 for j in range(len(kodes))]
    jumlah_rata = sum(rata)
    komponen = [{
        "kode": kodes[j], "nama": hasil["kriteria"][j].get("nama"), "tipe": saw["tipe"][j],
        "bobot_persen": saw["bobot"][j] * 100, "rata_kontribusi": rata[j],
        "porsi": rata[j] / jumlah_rata if jumlah_rata > 0 else 0.0,
    } for j in range(len(kodes))]
    skor = [r["skor"] for r in rows]
    return {
        "kategori": kategori, "rekomendasi": rekomendasi_prioritas(kategori),
        "jumlah": jml, "total": len(hasil["ranking"]),
        "persen_dari_total": jml / len(hasil["ranking"]) * 100 if hasil["ranking"] else 0.0,
        "skor_maks": max(skor) if skor else 0.0, "skor_min": min(skor) if skor else 0.0,
        "skor_rata2": sum(skor) / jml if jml else 0.0,
        "peringkat_awal": rows[0]["peringkat"] if rows else None,
        "peringkat_akhir": rows[-1]["peringkat"] if rows else None,
        "komponen": komponen,
        "obat": [{"id": r["id"], "no": r["no"], "nama": r["nama"], "satuan": r.get("satuan"),
                  "skor": r["skor"], "peringkat": r["peringkat"], "kategori": r["kategori"],
                  "faktor_kuat": r["faktor_kuat"], "faktor_lemah": r["faktor_lemah"],
                  "terbobot": r["terbobot"]} for r in rows],
    }


def rincian_skor_obat(hasil: dict, obat_id) -> dict:
    """Level detail: rincian perhitungan skor SAW satu obat. KeyError bila id tidak ada."""
    idx = _peta_indeks(hasil).get(obat_id)
    if idx is None:
        raise KeyError(obat_id)
    saw, rk = hasil["saw"], hasil["ranking"]
    total = len(rk)
    peringkat = saw["peringkat"][idx]
    skor = saw["skor"][idx]
    baris = _baris_ranking(hasil, idx)
    komponen = []
    for j, kr in enumerate(hasil["kriteria"]):
        tipe = saw["tipe"][j]
        x = hasil["X"][idx][j]
        if tipe == TIPE_BENEFIT:
            acuan, aturan = saw["maks"][j], "x ÷ x maks"
        else:
            acuan = saw["min_positif"][j]
            aturan = "x min ÷ x" if (x > 0 and acuan is not None) else "x ≤ 0 → r = 1"
        kontrib = saw["terbobot"][idx][j]
        peringkat_kontrib = 1 + sum(1 for i in range(total) if saw["terbobot"][i][j] > kontrib + 1e-12)
        komponen.append({
            "kode": kr["kode"], "nama": kr.get("nama"), "tipe": tipe,
            "atribut_label": ATRIBUT_LABEL.get(kr.get("atribut"), kr.get("atribut")),
            "x": x, "acuan": acuan, "aturan": aturan, "r": saw["r"][idx][j],
            "bobot": saw["bobot"][j], "bobot_persen": saw["bobot"][j] * 100,
            "kontribusi": kontrib, "porsi": kontrib / skor if skor > 0 else 0.0,
            "peringkat_kontribusi": peringkat_kontrib,
        })

    def tetangga(r):
        if r is None:
            return None
        return {"id": r["id"], "nama": r["nama"], "peringkat": r["peringkat"], "skor": r["skor"],
                "selisih_skor": abs(r["skor"] - skor)}

    return {
        "id": obat_id, "no": hasil["alternatif"][idx].get("no"), "nama": hasil["alternatif"][idx].get("nama"),
        "satuan": baris.get("satuan"), "skor": skor, "peringkat": peringkat, "total": total,
        "kategori": baris["kategori"], "rekomendasi": baris["rekomendasi"],
        "faktor_kuat": baris["faktor_kuat"], "faktor_lemah": baris["faktor_lemah"],
        "komponen": komponen,
        "atas": tetangga(rk[peringkat - 2] if peringkat > 1 else None),
        "bawah": tetangga(rk[peringkat] if peringkat < total else None),
    }


# --------------------------------------------------------------------------
# 9. What-If Analysis (Tahap 7) - eksploratif, TIDAK menyimpan apa pun
# --------------------------------------------------------------------------
MAKS_UBAH_NILAI = 25            # batas jumlah perubahan nilai obat per simulasi
TOL_TOTAL_BOBOT = 5e-4          # toleransi total bobot 100% bila normalisasi otomatis mati (±0,05%)
FAKTOR_EFISIENSI = 3.0          # pengali bobot kriteria Cost pada skenario 'Fokus Efisiensi/Biaya'
FAKTOR_PRIORITAS = 1.5          # pengali dua bobot terbesar pada skenario 'Fokus Kualitas/Prioritas Utama'
ATURAN_NORMALISASI = {TIPE_BENEFIT: "r = x ÷ x maks", TIPE_COST: "r = x min ÷ x (x ≤ 0 → r = 1)"}


def _fmt_koma(x: float, desimal: int = 2) -> str:
    return f"{x:.{desimal}f}".replace(".", ",")


def preset_bobot(hasil: dict) -> list[dict]:
    """Skenario bobot cepat. 'bobot_persen' sudah ternormalisasi (total 100). Skenario yang
    tidak berlaku pada kriteria periode ini ditandai tersedia=False beserta alasannya."""
    kodes, saw = hasil["kodes"], hasil["saw"]
    dasar, tipe, n = list(saw["bobot"]), saw["tipe"], len(hasil["kodes"])

    def persen(mentah):
        return [w * 100 for w in normalisasi_bobot(mentah)]

    aktual = persen(dasar)
    out = [{"kunci": "aktual", "tombol": "Reset ke Bobot Aktual", "nama": "Bobot Aktual",
            "deskripsi": "Bobot hasil AHP periode ini (kondisi aktual).",
            "bobot_persen": aktual, "tersedia": True, "alasan": ""}]

    cost = [j for j in range(n) if tipe[j] == TIPE_COST]
    if cost and len(cost) < n:
        out.append({"kunci": "efisiensi", "tombol": "Fokus Efisiensi/Biaya", "nama": "Fokus Efisiensi/Biaya",
                    "deskripsi": f"Kriteria Cost ({', '.join(kodes[j] for j in cost)}) diperkuat "
                                 f"{_fmt_koma(FAKTOR_EFISIENSI, 0)}× lalu dinormalkan.",
                    "bobot_persen": persen([w * FAKTOR_EFISIENSI if j in cost else w for j, w in enumerate(dasar)]),
                    "tersedia": True, "alasan": ""})
    else:
        out.append({"kunci": "efisiensi", "tombol": "Fokus Efisiensi/Biaya", "nama": "Fokus Efisiensi/Biaya",
                    "deskripsi": "Memperkuat kriteria bertipe Cost (makin kecil makin baik).",
                    "bobot_persen": aktual, "tersedia": False,
                    "alasan": ("Tidak ada kriteria bertipe Cost pada periode ini." if not cost
                               else "Semua kriteria bertipe Cost, sehingga skenario tidak membedakan.")})

    if n >= 3:
        atas = sorted(range(n), key=lambda j: (-dasar[j], j))[:2]
        out.append({"kunci": "prioritas", "tombol": "Fokus Kualitas/Prioritas Utama",
                    "nama": "Fokus Kualitas/Prioritas Utama",
                    "deskripsi": f"Dua kriteria berbobot AHP terbesar ({', '.join(kodes[j] for j in atas)}) "
                                 f"diperkuat {_fmt_koma(FAKTOR_PRIORITAS, 1)}× lalu dinormalkan.",
                    "bobot_persen": persen([w * FAKTOR_PRIORITAS if j in atas else w for j, w in enumerate(dasar)]),
                    "tersedia": True, "alasan": ""})
    else:
        out.append({"kunci": "prioritas", "tombol": "Fokus Kualitas/Prioritas Utama",
                    "nama": "Fokus Kualitas/Prioritas Utama",
                    "deskripsi": "Memperkuat dua kriteria berbobot terbesar.",
                    "bobot_persen": aktual, "tersedia": False,
                    "alasan": "Perlu minimal 3 kriteria agar ada kriteria yang tidak diperkuat."})

    out.append({"kunci": "seimbang", "tombol": "Seimbang", "nama": "Seimbang",
                "deskripsi": "Semua kriteria diberi bobot sama besar.",
                "bobot_persen": [100 / n] * n, "tersedia": True, "alasan": ""})
    return out


def _terapkan_ubah_nilai(hasil: dict, ubah: list[dict]):
    """Salinan matriks keputusan dengan perubahan nilai kriteria pada obat tertentu.
    Setiap item: {obat_id, kode, mode: 'persen'|'nilai', nilai}. Data asli tidak disentuh."""
    kodes, peta = hasil["kodes"], _peta_indeks(hasil)
    X = [list(baris) for baris in hasil["X"]]
    if len(ubah) > MAKS_UBAH_NILAI:
        raise ValueError(f"Maksimal {MAKS_UBAH_NILAI} perubahan nilai obat per simulasi.")
    terpakai, rincian = set(), []
    for u in ubah:
        oid, kode, mode = u.get("obat_id"), u.get("kode"), u.get("mode")
        if oid not in peta:
            raise ValueError("Obat yang diubah tidak ditemukan pada periode ini.")
        if kode not in kodes:
            raise ValueError(f"Kriteria '{kode}' tidak dikenal.")
        if mode not in ("persen", "nilai"):
            raise ValueError("Mode perubahan harus 'persen' atau 'nilai'.")
        try:
            v = float(u.get("nilai"))
        except (TypeError, ValueError):
            raise ValueError("Nilai perubahan harus berupa angka.") from None
        if not math.isfinite(v):
            raise ValueError("Nilai perubahan harus berupa angka yang wajar.")
        if (oid, kode) in terpakai:
            raise ValueError(f"Perubahan ganda untuk kriteria {kode} pada obat yang sama.")
        terpakai.add((oid, kode))
        i, j = peta[oid], kodes.index(kode)
        lama = X[i][j]
        if mode == "persen":
            if v < -100 or v > 1000:
                raise ValueError("Perubahan persen harus antara −100% dan +1.000%.")
            baru = lama * (1 + v / 100)
        else:
            if v < 0:
                raise ValueError("Nilai baru tidak boleh negatif.")
            baru = v
        X[i][j] = baru
        rincian.append({"obat_id": oid, "nama": hasil["alternatif"][i].get("nama"), "kode": kode,
                        "mode": mode, "nilai": v, "nilai_lama": lama, "nilai_baru": baru})
    return X, rincian, {peta[r["obat_id"]] for r in rincian}


def simulasi_whatif(hasil: dict, bobot_baru: list[float] | None = None,
                    ubah: list[dict] | None = None, normalisasi: bool = True) -> dict:
    """
    Simulasi What-If: hitung ulang SAW penuh (normalisasi r ikut dihitung ulang bila nilai obat
    diubah) dengan bobot dan/atau nilai kriteria baru, lalu bandingkan dengan kondisi aktual.

    bobot_baru  : bobot (pecahan) per kriteria searah hasil['kodes']; None = bobot aktual.
    ubah        : daftar perubahan nilai obat (lihat _terapkan_ubah_nilai).
    normalisasi : True  -> bobot diskalakan agar total tepat 1.
                  False -> total bobot wajib 100% (toleransi TOL_TOTAL_BOBOT), bila tidak ValueError.
    Fungsi ini murni: tidak mengubah 'hasil' dan tidak menyimpan apa pun.
    """
    kodes, saw = hasil["kodes"], hasil["saw"]
    n = len(kodes)
    dasar = list(saw["bobot"])
    if bobot_baru is None:
        mentah = list(dasar)
    else:
        if len(bobot_baru) != n:
            raise ValueError("Jumlah bobot simulasi tidak sama dengan jumlah kriteria.")
        mentah = []
        for k, w in zip(kodes, bobot_baru):
            try:
                w = float(w)
            except (TypeError, ValueError):
                raise ValueError(f"Bobot {k} harus berupa angka.") from None
            if not math.isfinite(w) or w < 0:
                raise ValueError(f"Bobot {k} harus berupa angka ≥ 0.")
            mentah.append(w)
    total_mentah = sum(mentah)
    if total_mentah <= 0:
        raise ValueError("Total bobot harus lebih dari 0.")
    if not normalisasi and abs(total_mentah - 1.0) > TOL_TOTAL_BOBOT:
        raise ValueError(f"Normalisasi otomatis nonaktif: total bobot {_fmt_koma(total_mentah * 100)}% "
                         "harus 100% (toleransi ±0,05%).")
    bw = normalisasi_bobot(mentah)

    ubah = list(ubah or [])
    X, rincian_ubah, indeks_diubah = _terapkan_ubah_nilai(hasil, ubah)
    saw_baru = saw_hitung(X, saw["tipe"], bw)
    skor_baru, rank_baru = saw_baru["skor"], saw_baru["peringkat"]
    total = len(hasil["alternatif"])

    baris = []
    for i, alt in enumerate(hasil["alternatif"]):
        rk_dasar = saw["peringkat"][i]
        kat_dasar = hasil["ranking"][rk_dasar - 1]["kategori"]
        kat_baru = kategori_prioritas(rank_baru[i], total)
        selisih = rk_dasar - rank_baru[i]                     # > 0 = naik
        d_skor = round(skor_baru[i] - saw["skor"][i], 12) + 0.0   # + 0.0 membuang -0.0
        baris.append({
            "id": alt["id"], "no": alt.get("no"), "nama": alt.get("nama"),
            "satuan": hasil["ranking"][rk_dasar - 1].get("satuan"),
            "skor_dasar": saw["skor"][i], "peringkat_dasar": rk_dasar, "kategori_dasar": kat_dasar,
            "skor_baru": skor_baru[i], "peringkat_baru": rank_baru[i], "kategori_baru": kat_baru,
            "selisih_peringkat": selisih, "selisih_skor": d_skor,
            "arah": "naik" if selisih > 0 else ("turun" if selisih < 0 else "tetap"),
            "diubah": i in indeks_diubah, "kategori_berubah": kat_dasar != kat_baru,
        })
    baris.sort(key=lambda b: b["peringkat_baru"])

    naik = [b for b in baris if b["arah"] == "naik"]
    turun = [b for b in baris if b["arah"] == "turun"]
    puncak_dasar = hasil["ranking"][0]["nama"] if hasil["ranking"] else None
    puncak_baru = baris[0]["nama"] if baris else None
    ringkasan = {
        "jumlah": total, "naik": len(naik), "turun": len(turun), "tetap": total - len(naik) - len(turun),
        "kategori_berubah": sum(1 for b in baris if b["kategori_berubah"]),
        "puncak_dasar": puncak_dasar, "puncak_baru": puncak_baru,
        "puncak_berubah": puncak_dasar != puncak_baru,
        "naik_terbesar": max(naik, key=lambda b: b["selisih_peringkat"])["nama"] if naik else None,
        "naik_terbesar_selisih": max((b["selisih_peringkat"] for b in naik), default=0),
        "turun_terbesar": min(turun, key=lambda b: b["selisih_peringkat"])["nama"] if turun else None,
        "turun_terbesar_selisih": -min((b["selisih_peringkat"] for b in turun), default=0),
    }
    identik = (not ubah) and all(abs(a - b) < 1e-9 for a, b in zip(bw, dasar))
    return {
        "kodes": list(kodes), "normalisasi": bool(normalisasi), "identik": identik,
        "bobot_dasar": dasar, "bobot_dasar_persen": [w * 100 for w in dasar],
        "bobot_baru": bw, "bobot_baru_persen": [w * 100 for w in bw],
        "total_input_persen": total_mentah * 100, "total_bobot": sum(bw),
        "ubah": rincian_ubah, "baris": baris, "ringkasan": ringkasan,
        "berubah": sum(1 for b in baris if b["selisih_peringkat"] != 0),
    }


# --------------------------------------------------------------------------
# 10. Insight: kesimpulan tertulis per peringkat (murni, hanya-baca)
#     Semua kalimat dibentuk dari angka hasil perhitungan (skor V, kontribusi w x r,
#     nilai r, jarak antarperingkat) sehingga selalu sesuai dengan data periode.
# --------------------------------------------------------------------------
AMBANG_PENAHAN = 0.2     # (1 - r) minimal agar sebuah kriteria disebut penahan skor
AMBANG_PENDUKUNG = 0.2   # porsi minimal kriteria kedua untuk disebut sebagai penopang
AMBANG_TIPIS = 0.005     # selisih skor di bawah ini dianggap tipis (peringkat mudah bergeser)


def _nama_pendek(nama) -> str:
    """'Sisa Stok (Order − Keluar)' -> 'Sisa Stok' (satuan dibuang agar kalimat ringkas)."""
    return str(nama or "").split(" (")[0].strip()


def _kali(x: float) -> str:
    return _fmt_koma(x, 0) if x >= 10 else _fmt_koma(x, 1)


def insight_peringkat(hasil: dict, info: dict | None = None) -> list[dict]:
    """
    Kesimpulan tertulis untuk setiap peringkat, urut sesuai hasil['ranking'].

    info (opsional): {id obat: {'sisa_stok': float, 'untung_unit': float, 'kedaluwarsa_hari': int}}
    dipakai untuk catatan 'perhatian' (stok habis, margin negatif, mendekati kedaluwarsa).
    Tiap elemen: id, peringkat, nama, skor, kategori, ringkas, kalimat[], kesimpulan, tindakan,
    perhatian[], pendorong{}, penahan{} atau None.
    """
    info = info or {}
    kodes, saw, kr = hasil["kodes"], hasil["saw"], hasil["kriteria"]
    bobot, rk = saw["bobot"], hasil["ranking"]
    n, m = len(rk), len(kodes)

    def ref(j: int) -> str:
        return f"{_nama_pendek(kr[j].get('nama'))} ({kodes[j]})"

    hasil_insight = []
    for idx, rec in enumerate(rk):
        k, skor, nama, kat = rec["peringkat"], rec["skor"], rec["nama"], rec["kategori"]
        kontrib, r = rec["terbobot"], rec["r"]
        porsi = [(kontrib[j] / skor if skor > 0 else 0.0) for j in range(m)]
        urut = sorted(range(m), key=lambda j: (-kontrib[j], j))
        j1 = urut[0]
        j2 = urut[1] if m > 1 and porsi[urut[1]] >= AMBANG_PENDUKUNG else None

        # 1) posisi
        if k == 1:
            posisi = f"{nama} menempati peringkat pertama dari {n} obat dengan skor V {_fmt_koma(skor, 4)} dan masuk {kat}."
        elif k == n:
            posisi = f"{nama} berada di peringkat terakhir ({k} dari {n}) dengan skor V {_fmt_koma(skor, 4)} dan masuk {kat}."
        else:
            posisi = f"{nama} berada di peringkat {k} dari {n} dengan skor V {_fmt_koma(skor, 4)} dan masuk {kat}."

        # 2) penopang skor
        kondisi1 = ("nilainya terbaik di antara seluruh obat" if r[j1] >= 0.999
                    else f"nilainya mencapai {_fmt_koma(r[j1] * 100, 0)}% dari kondisi terbaik")
        penopang = (f"Skor ini terutama ditopang oleh {ref(j1)} dengan sumbangan {_fmt_koma(kontrib[j1], 4)} poin "
                    f"atau {_fmt_koma(porsi[j1] * 100, 0)}% dari skor, {kondisi1}.")
        if j2 is not None:
            penopang += f" Penopang berikutnya adalah {ref(j2)} dengan sumbangan {_fmt_koma(porsi[j2] * 100, 0)}% dari skor."

        # 3) penahan skor: kriteria dengan kehilangan poin (w x (1 - r)) terbesar
        rugi = [bobot[j] * (1 - r[j]) for j in range(m)]
        jt = max(range(m), key=lambda j: (rugi[j], -j))
        penahan = None
        if (1 - r[jt]) >= AMBANG_PENAHAN and rugi[jt] > 0:
            if kr[jt].get("tipe") == TIPE_COST and r[jt] > 0:
                kondisi = f"nilainya sekitar {_kali(1 / r[jt])} kali lebih besar dari nilai terkecil"
            else:
                kondisi = f"nilainya baru mencapai {_fmt_koma(r[jt] * 100, 0)}% dari nilai tertinggi"
            kalimat_tahan = (f"Faktor yang paling menahan skor adalah {ref(jt)} karena {kondisi}, sehingga skor "
                             f"kehilangan sekitar {_fmt_koma(rugi[jt], 4)} poin dari bobotnya ({_fmt_koma(bobot[jt], 4)}).")
            penahan = {"kode": kodes[jt], "nama": _nama_pendek(kr[jt].get("nama")), "kehilangan": rugi[jt], "r": r[jt]}
        else:
            kalimat_tahan = "Tidak ada kriteria yang menahan skor secara berarti karena seluruh nilainya sudah mendekati kondisi terbaik."

        # 4) jarak dengan peringkat tetangga
        atas = rk[idx - 1] if idx > 0 else None
        bawah = rk[idx + 1] if idx < n - 1 else None
        if atas is None and bawah is not None:
            d = skor - bawah["skor"]
            jarak = f"Skor ini unggul {_fmt_koma(d, 4)} poin dari peringkat {bawah['peringkat']} ({bawah['nama']})"
            tipis = d < AMBANG_TIPIS
        elif bawah is None and atas is not None:
            d = atas["skor"] - skor
            jarak = f"Skor ini tertinggal {_fmt_koma(d, 4)} poin dari peringkat {atas['peringkat']} ({atas['nama']})"
            tipis = d < AMBANG_TIPIS
        elif atas is not None and bawah is not None:
            da, db = atas["skor"] - skor, skor - bawah["skor"]
            jarak = (f"Selisih skor dengan peringkat {atas['peringkat']} ({atas['nama']}) sebesar {_fmt_koma(da, 4)} poin "
                     f"dan dengan peringkat {bawah['peringkat']} ({bawah['nama']}) sebesar {_fmt_koma(db, 4)} poin")
            tipis = min(da, db) < AMBANG_TIPIS
        else:
            jarak, tipis = "", False
        if jarak:
            jarak += (", sehingga posisinya mudah bergeser bila data atau bobot berubah." if tipis else ".")

        # 5) tindakan
        tindakan = rekomendasi_prioritas(kat)

        # catatan perhatian dari data obat (opsional)
        perhatian = []
        x = info.get(rec.get("id"), {})
        if x.get("sisa_stok") is not None and x["sisa_stok"] <= 0:
            perhatian.append(f"Sisa stok {_fmt_koma(x['sisa_stok'], 0)}: stok habis atau minus, periksa data order atau lakukan restock bila dibutuhkan.")
        if x.get("untung_unit") is not None and x["untung_unit"] < 0:
            perhatian.append("Keuntungan per unit negatif, tinjau kembali harga jual.")
        h = x.get("kedaluwarsa_hari")
        if h is not None:
            if h < 0:
                perhatian.append(f"Sudah melewati masa kedaluwarsa ({_fmt_koma(-h, 0)} hari lalu), tarik dari rak.")
            elif h <= 90:
                perhatian.append(f"Kedaluwarsa {_fmt_koma(h, 0)} hari lagi, jangan menambah stok besar sebelum stok lama terjual.")
            elif h <= 180:
                perhatian.append(f"Kedaluwarsa dalam {_fmt_koma(h, 0)} hari, perhatikan perputaran stok.")

        kalimat = [s for s in (posisi, penopang, kalimat_tahan, jarak, f"Rekomendasi: {tindakan}") if s]
        ringkas = f"Ditopang {ref(j1)}" + (f", ditahan {ref(jt)}" if penahan else "")
        hasil_insight.append({
            "id": rec.get("id"), "peringkat": k, "nama": nama, "skor": skor, "kategori": kat,
            "ringkas": ringkas, "kalimat": kalimat, "kesimpulan": " ".join(kalimat), "tindakan": tindakan,
            "perhatian": perhatian,
            "pendorong": {"kode": kodes[j1], "nama": _nama_pendek(kr[j1].get("nama")), "kontribusi": kontrib[j1], "porsi": porsi[j1]},
            "penahan": penahan,
        })
    return hasil_insight


# --------------------------------------------------------------------------
# 11. Insight periode: ringkasan tertulis dari seluruh hasil perhitungan (murni, hanya-baca)
# --------------------------------------------------------------------------
BATAS_KEDALUWARSA_HARI = 180     # obat dengan sisa umur <= batas ini dicatat pada temuan


def _daftar_nama(nama: list, maks: int = 3, lainnya: bool = True) -> str:
    """['A','B','C','D'] -> 'A, B, C, dan 1 obat lainnya' (lainnya=False: 'A, B, dan C')."""
    nama = list(nama)
    tampil, sisa = nama[:maks], (len(nama) - maks if lainnya else 0)
    if len(tampil) == 1:
        s = tampil[0]
    elif len(tampil) == 2 and sisa <= 0:
        s = f"{tampil[0]} dan {tampil[1]}"
    elif sisa <= 0:
        s = ", ".join(tampil[:-1]) + f", dan {tampil[-1]}"
    else:
        s = ", ".join(tampil)
    return s + (f", dan {sisa} obat lainnya" if sisa > 0 else "")


def insight_periode(hasil: dict, info: dict | None = None, nama_periode: str = "") -> dict:
    """
    Ringkasan insight satu periode dari hasil jalankan_spk().

    info (opsional): {id obat: {'sisa_stok','untung_unit','kedaluwarsa_hari'}} untuk temuan operasional.
    Mengembalikan: judul, paragraf[] (dasar penilaian, hasil), temuan[{jenis: info|waspada|ok, teks}],
    saran[], statistik{}.
    """
    info = info or {}
    kodes, saw, kr, ahp = hasil["kodes"], hasil["saw"], hasil["kriteria"], hasil["ahp"]
    rk, bobot = hasil["ranking"], saw["bobot"]
    n, m = len(rk), len(kodes)

    def ref(j: int) -> str:
        return f"{_nama_pendek(kr[j].get('nama'))} ({kodes[j]})"

    def pct(x: float, d: int = 2) -> str:
        return _fmt_koma(x * 100, d) + "%"

    # ---- paragraf 1: dasar penilaian
    awal = f"Pada {nama_periode}" if nama_periode else "Pada periode ini"
    konsisten, cr, batas = ahp["konsisten"], ahp["cr"], ahp["cr_limit"]
    k1 = (f"{awal}, sistem menilai {n} obat dengan {m} kriteria. Penilaian AHP "
          f"{'konsisten' if konsisten else 'tidak konsisten'} (CR {_fmt_koma(cr, 4)} dengan batas {_fmt_koma(batas, 1)}), "
          + ("sehingga bobot kriteria layak dipakai." if konsisten
             else "sehingga bobot kriteria sebaiknya direvisi sebelum hasil dipakai sebagai acuan."))
    urut_w = sorted(range(m), key=lambda j: (-bobot[j], j))
    if m >= 2:
        a, b = urut_w[0], urut_w[1]
        k2 = (f"Kriteria paling berpengaruh adalah {ref(a)} dengan bobot {pct(bobot[a])}, disusul {ref(b)} sebesar "
              f"{pct(bobot[b])}. Keduanya bersama-sama memegang {pct(bobot[a] + bobot[b])} dari total bobot.")
    else:
        k2 = f"Satu-satunya kriteria adalah {ref(urut_w[0])} dengan bobot {pct(bobot[urut_w[0]])}."

    # ---- paragraf 2: hasil peringkat
    skor = [r["skor"] for r in rk]
    top = rk[:min(3, n)]
    if len(top) == 1:
        k3 = f"Satu-satunya obat yang dinilai adalah {top[0]['nama']} dengan skor V {_fmt_koma(top[0]['skor'], 4)}."
    else:
        item = [f"{r['nama']} ({_fmt_koma(r['skor'], 4)})" for r in top]
        daftar = item[0] + f" dan {item[1]}" if len(item) == 2 else ", ".join(item[:-1]) + f", dan {item[-1]}"
        k3 = f"Obat dengan prioritas pengadaan tertinggi adalah {daftar}."
        k3 += f" Peringkat pertama unggul {_fmt_koma(rk[0]['skor'] - rk[1]['skor'], 4)} poin dari peringkat kedua."
    if n >= 2:
        k3 += f" Prioritas terendah ada pada {rk[-1]['nama']} dengan skor {_fmt_koma(rk[-1]['skor'], 4)}."
    jumlah = {nm: sum(1 for r in rk if r["kategori"] == nm) for nm, _ in KATEGORI_PRIORITAS}
    nm_t, nm_s, nm_r = [nm for nm, _ in KATEGORI_PRIORITAS][:3]
    rata = sum(skor) / n if n else 0.0
    k4 = (f"Sebarannya {jumlah[nm_t]} obat {nm_t}, {jumlah[nm_s]} obat {nm_s}, dan {jumlah[nm_r]} obat {nm_r}. "
          f"Skor V berkisar dari {_fmt_koma(min(skor), 4)} sampai {_fmt_koma(max(skor), 4)} dengan rata-rata {_fmt_koma(rata, 4)}.")

    # ---- temuan
    per_rank = insight_peringkat(hasil, info)
    temuan = []
    tinggi = [r for r in rk if r["kategori"] == nm_t]
    if tinggi:
        hit = {}
        for r in tinggi: hit[r["faktor_kuat"]] = hit.get(r["faktor_kuat"], 0) + 1
        kode, c = max(hit.items(), key=lambda kv: (kv[1], -kodes.index(kv[0])))
        temuan.append({"jenis": "info", "teks": f"Pada kelompok {nm_t}, {ref(kodes.index(kode))} paling sering menjadi faktor terkuat ({c} dari {len(tinggi)} obat)."})
    rendah = [i for i in per_rank if i["kategori"] == nm_r and i["penahan"]]
    if rendah:
        hit = {}
        for i in rendah: hit[i["penahan"]["kode"]] = hit.get(i["penahan"]["kode"], 0) + 1
        kode, c = max(hit.items(), key=lambda kv: (kv[1], -kodes.index(kv[0])))
        temuan.append({"jenis": "info", "teks": f"Pada kelompok {nm_r}, penyebab utamanya adalah nilai {ref(kodes.index(kode))} yang jauh dari kondisi terbaik ({c} dari {len([i for i in per_rank if i['kategori'] == nm_r])} obat)."})
    tipis = set()
    for i in range(n - 1):
        if rk[i]["skor"] - rk[i + 1]["skor"] < AMBANG_TIPIS:
            tipis.update((i, i + 1))
    if tipis:
        awal_r, akhir_r = min(tipis) + 1, max(tipis) + 1
        if len(tipis) >= max(3, 0.3 * n):
            teks = (f"Skor {len(tipis)} dari {n} obat berselisih kurang dari {_fmt_koma(AMBANG_TIPIS, 4)} dengan peringkat di sebelahnya, "
                    f"terutama pada peringkat {awal_r} sampai {akhir_r}. Perbedaan peringkat di area ini kecil dan mudah bergeser bila data atau bobot berubah, "
                    "jadi jangan dibaca sebagai perbedaan prioritas yang tegas.")
        else:
            teks = (f"{len(tipis)} obat memiliki selisih skor kurang dari {_fmt_koma(AMBANG_TIPIS, 4)} dengan peringkat di sebelahnya, "
                    "sehingga posisinya mudah bergeser bila data atau bobot berubah.")
        temuan.append({"jenis": "waspada", "teks": teks})

    nama_id = {r["id"]: r for r in rk}
    habis = [r for r in rk if info.get(r["id"], {}).get("sisa_stok") is not None and info[r["id"]]["sisa_stok"] <= 0]
    if habis:
        penting = [r["nama"] for r in habis if r["kategori"] in (nm_t, nm_s)]
        teks = f"{len(habis)} obat berstok habis atau minus ({_daftar_nama([r['nama'] for r in habis])})."
        if penting:
            teks += f" Di antaranya {len(penting)} obat berkategori {nm_t} atau {nm_s.replace('Prioritas ', '')} yang perlu segera direstock: {_daftar_nama(penting)}."
        temuan.append({"jenis": "waspada", "teks": teks})
    exp = [(r, info[r["id"]]["kedaluwarsa_hari"]) for r in rk
           if info.get(r["id"], {}).get("kedaluwarsa_hari") is not None and info[r["id"]]["kedaluwarsa_hari"] <= BATAS_KEDALUWARSA_HARI]
    if exp:
        lewat = [r["nama"] for r, h in exp if h < 0]
        teks = f"{len(exp)} obat sudah atau hampir kedaluwarsa (sisa umur {BATAS_KEDALUWARSA_HARI} hari atau kurang): {_daftar_nama([r['nama'] for r, _ in exp])}."
        if lewat:
            teks += f" Sebanyak {len(lewat)} di antaranya sudah lewat masa kedaluwarsa."
        temuan.append({"jenis": "waspada", "teks": teks})
    rugi = [r["nama"] for r in rk if info.get(r["id"], {}).get("untung_unit") is not None and info[r["id"]]["untung_unit"] < 0]
    if rugi:
        temuan.append({"jenis": "waspada", "teks": f"{len(rugi)} obat memiliki keuntungan per unit negatif ({_daftar_nama(rugi)}), tinjau harga jualnya."})
    if info and not (habis or exp or rugi):
        temuan.append({"jenis": "ok", "teks": "Tidak ada obat dengan stok habis, margin negatif, atau masa kedaluwarsa yang dekat."})

    # ---- saran
    saran = []
    if not konsisten:
        saran.append("Revisi nilai perbandingan berpasangan terlebih dahulu karena CR melebihi batas konsistensi.")
    if jumlah[nm_t]:
        saran.append(f"Utamakan pengadaan untuk {jumlah[nm_t]} obat {nm_t}, dimulai dari {_daftar_nama([r['nama'] for r in tinggi], 3, lainnya=False)}.")
    if jumlah[nm_s]:
        saran.append(f"Pesan sesuai kebutuhan untuk {jumlah[nm_s]} obat {nm_s} dan pantau perputarannya.")
    if jumlah[nm_r]:
        saran.append(f"Tunda atau kurangi pengadaan {jumlah[nm_r]} obat {nm_r} dan evaluasi perputaran stoknya.")
    if habis and [r for r in habis if r["kategori"] in (nm_t, nm_s)]:
        saran.append("Periksa data order lalu restock obat berstok habis yang berprioritas tinggi atau sedang.")
    if exp:
        saran.append("Habiskan stok yang mendekati kedaluwarsa sebelum menambah pembelian obat yang sama.")

    return {
        "judul": f"Insight {nama_periode}" if nama_periode else "Insight periode",
        "paragraf": [f"{k1} {k2}", f"{k3} {k4}"],
        "temuan": temuan, "saran": saran,
        "statistik": {"jumlah_obat": n, "jumlah_kriteria": m, "cr": cr, "konsisten": konsisten, "kategori": jumlah,
                      "skor_maks": max(skor), "skor_min": min(skor), "skor_rata2": rata, "obat_selisih_tipis": len(tipis)},
    }
