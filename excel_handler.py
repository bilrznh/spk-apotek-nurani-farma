"""
excel_handler.py - Baca/buat file .xlsx (OpenPyXL) untuk SPK APOTEK NURANI FARMA.

  baca_excel()          : membaca & memvalidasi file upload (sheet 'Stok Obat', 'Kriteria', 'AHP')
  terapkan_upload()     : menyimpan hasil baca ke database per periode + hitung ulang AHP->SAW->Ranking
  buat_template()       : template .xlsx 6 sheet berformula (download-template)
  buat_laporan()        : laporan .xlsx periode (sheet Ringkasan + 6 sheet berformula + simulasi)
  simpan_bytes()        : arsip file upload ke folder uploads/

Tata letak sheet identik dengan 'Perhitungan AHP SAW Revisiii.xlsx'
(Stok Obat: D1 = markup, header baris 3, data mulai baris 4).
"""
from __future__ import annotations

import os
import math
import re
import uuid
from datetime import date, datetime
from io import BytesIO

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

import spk_engine as eng

BARIS_HEADER = 3
BARIS_MULAI = 4
KRITERIA_BARIS_MULAI = 6
AHP_BARIS_MULAI = 6

# ---- gaya ---------------------------------------------------------------
FN = "Arial"
F_NORMAL = Font(name=FN, size=10)
F_BOLD = Font(name=FN, size=10, bold=True)
F_TITLE = Font(name=FN, size=13, bold=True, color="1E3A5F")
F_NOTE = Font(name=FN, size=9, italic=True, color="5B6B7F")
F_INPUT = Font(name=FN, size=10, color="0000FF")
F_HEAD = Font(name=FN, size=10, bold=True, color="FFFFFF")
F_LINK = Font(name=FN, size=10, color="008000")
FILL_HEAD = PatternFill("solid", fgColor="5B9BD5")
FILL_SUB = PatternFill("solid", fgColor="EBF3FA")
FILL_KEY = PatternFill("solid", fgColor="FFFF00")
FILL_OK = PatternFill("solid", fgColor="D1FAE5")
THIN = Side(style="thin", color="D6E4F0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRAP = Alignment(vertical="top", wrap_text=True)

FMT_INT = '#,##0;[Red]-#,##0;0'
FMT_RP = '#,##0;[Red]-#,##0;0'
FMT_4 = "0.0000"


# ==========================================================================
# A. MEMBACA FILE UPLOAD
# ==========================================================================
_RE_PASANGAN = re.compile(r"^\s*(C\d+)\s*vs\s*(C\d+)\s*$", re.I)
_RE_KODE = re.compile(r"^\s*C\d+\s*$", re.I)
_RE_FORMULA = re.compile(r"^=\s*\(?\s*(\d+(?:\.\d+)?)\s*\)?\s*(?:/\s*\(?\s*(\d+(?:\.\d+)?)\s*\)?)?\s*$")


def _angka(sel_f, sel_v=None):
    """Nilai numerik sel. Mengerti angka, '=1/3', teks '4.600' / '0,125', dan nilai cache."""
    v = sel_f.value if hasattr(sel_f, "value") else sel_f
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip()
        if s.startswith("="):
            m = _RE_FORMULA.match(s.replace(",", "."))
            if m:
                a = float(m.group(1))
                b = float(m.group(2)) if m.group(2) else 1.0
                return a / b if b else None
            cache = sel_v.value if sel_v is not None and hasattr(sel_v, "value") else None
            return float(cache) if isinstance(cache, (int, float)) and not isinstance(cache, bool) else None
        s = re.sub(r"(?i)rp\.?|\s", "", s)
        if "." in s and "," in s:
            # dua pemisah sekaligus: yang paling akhir adalah desimal, yang lain ribuan
            if s.rfind(",") > s.rfind("."):
                s = s.replace(".", "").replace(",", ".")   # 12.500,50 (format Indonesia)
            else:
                s = s.replace(",", "")                     # 12,500.50 (format Inggris)
        elif re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
            s = s.replace(".", "")
        s = s.replace(",", ".")
        try:
            hasil = float(s)
        except ValueError:
            return None
        return hasil if math.isfinite(hasil) else None   # tolak nan / inf
    return None


def _teks(v) -> str:
    return "" if v is None else str(v).strip()


def _cari_sheet(wb, nama: str):
    for ws in wb.worksheets:
        if ws.title.strip().lower() == nama.lower():
            return ws
    return None


def _tgl_teks(v) -> str:
    if isinstance(v, (datetime, date)):
        return f"{v.month}/{v.year}"
    return _teks(v)


def _infer_atribut(kode: str, nama: str, sumber: str) -> str | None:
    n = nama.lower()
    if "laba" in n:
        return "laba_tahun"
    if "untung" in n or "keuntungan" in n:
        return "untung_unit"
    if "sisa" in n or "stok" in n:
        return "sisa_stok"
    if "harga beli" in n or "harga" in n:
        return "harga_beli"
    if "keluar" in n or "penjualan" in n or "terjual" in n:
        return "keluar_tahun"
    for k in eng.KRITERIA_DEFAULT:
        if k["kode"].lower() == kode.lower():
            return k["atribut"]
    return None


def baca_excel(sumber, markup_default: float = eng.DEFAULT_MARKUP) -> dict:
    """
    sumber: path file atau bytes. Mengembalikan dict:
      fatal, markup, obat[], dilewati[], jumlah_baris, kriteria|None,
      perbandingan|None, perbandingan_alasan, sheet, validasi{errors,warnings}
    """
    hasil = {"fatal": None, "markup": markup_default, "markup_dari_file": False,
             "obat": [], "dilewati": [], "jumlah_baris": 0, "kriteria": None,
             "perbandingan": None, "perbandingan_alasan": {}, "sheet": [],
             "validasi": {"errors": [], "warnings": []}}
    warn, err = hasil["validasi"]["warnings"], hasil["validasi"]["errors"]
    try:
        if isinstance(sumber, (bytes, bytearray)):
            data = sumber
        else:
            with open(sumber, "rb") as fh:
                data = fh.read()
        wb = load_workbook(BytesIO(data), data_only=False)
        wv = load_workbook(BytesIO(data), data_only=True)
    except Exception as e:  # file rusak / bukan xlsx
        hasil["fatal"] = f"File tidak dapat dibaca sebagai .xlsx: {e}"
        return hasil
    hasil["sheet"] = [ws.title for ws in wb.worksheets]

    # ---------- Stok Obat ----------
    ws = _cari_sheet(wb, "Stok Obat")
    if ws is None:
        hasil["fatal"] = "Sheet 'Stok Obat' tidak ditemukan."
        return hasil
    wsv = wv[ws.title]

    m = _angka(ws["D1"], wsv["D1"])
    if m is None:
        warn.append(f"Markup D1 kosong/tidak valid; dipakai nilai bawaan {markup_default:g}.")
    elif 1 < m <= 100:
        hasil["markup"], hasil["markup_dari_file"] = m / 100, True
        warn.append(f"Markup D1 = {m:g} dianggap persen, dikonversi menjadi {m/100:g}.")
    elif 0 <= m <= 1:
        hasil["markup"], hasil["markup_dari_file"] = m, True
    else:
        warn.append(f"Markup D1 = {m:g} di luar rentang 0-1; dipakai nilai bawaan {markup_default:g}.")

    head = {c: _teks(ws.cell(BARIS_HEADER, c).value).lower() for c in (2, 4, 7, 8)}
    harapan = {2: "nama", 4: "harga beli", 7: "order", 8: "keluar"}
    for c, kata in harapan.items():
        if kata not in head[c]:
            warn.append(f"Header {L(c)}{BARIS_HEADER} tidak sesuai template (diharapkan memuat '{kata}').")

    kosong = 0
    urut = 0
    for r in range(BARIS_MULAI, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and a.strip().upper().startswith(("TOTAL", "CATATAN")):
            break
        nama = _teks(ws.cell(r, 2).value)
        if not nama:
            kosong += 1
            if kosong >= 3:
                break
            continue
        kosong = 0
        hasil["jumlah_baris"] += 1
        urut += 1
        hb = _angka(ws.cell(r, 4), wsv.cell(r, 4))
        ob = _angka(ws.cell(r, 7), wsv.cell(r, 7))
        kb = _angka(ws.cell(r, 8), wsv.cell(r, 8))
        alasan = None
        for lbl, val in (("Harga Beli (D)", hb), ("Order/Bulan (G)", ob), ("Keluar/Bulan (H)", kb)):
            if val is None:
                alasan = f"{lbl} bukan angka"
                break
            if val < 0:
                alasan = f"{lbl} bernilai negatif"
                break
        if alasan:
            hasil["dilewati"].append({"baris": r, "nama": nama, "alasan": alasan})
            continue
        no = a if isinstance(a, (int, float)) and not isinstance(a, bool) else urut
        hasil["obat"].append({
            "no": int(no), "nama": nama, "satuan": _teks(ws.cell(r, 3).value),
            "harga_beli": hb, "order_bulan": ob, "keluar_bulan": kb,
            "tgl_kedaluwarsa": _tgl_teks(ws.cell(r, 14).value), "baris": r,
        })

    if not hasil["obat"]:
        hasil["fatal"] = "Tidak ada baris obat valid pada sheet 'Stok Obat' (data dimulai baris 4)."
        return hasil
    nomor = [o["no"] for o in hasil["obat"]]
    if len(set(nomor)) != len(nomor):
        warn.append("Nomor urut (kolom A) ada yang ganda; nomor akan disusun ulang.")
        for i, o in enumerate(hasil["obat"], start=1):
            o["no"] = i
    if hasil["dilewati"]:
        warn.append(f"{len(hasil['dilewati'])} baris dilewati karena data tidak valid.")
    va = eng.validasi_alternatif([{**o, "markup": hasil["markup"]} for o in hasil["obat"]])
    err += va["errors"]
    warn += va["warnings"]

    # ---------- Kriteria (opsional) ----------
    wk = _cari_sheet(wb, "Kriteria")
    if wk is not None:
        daftar = []
        r = KRITERIA_BARIS_MULAI
        while r <= wk.max_row and _RE_KODE.match(_teks(wk.cell(r, 1).value)):
            kode = _teks(wk.cell(r, 1).value).upper()
            nama = _teks(wk.cell(r, 2).value)
            sumber_t = _teks(wk.cell(r, 3).value)
            tipe = _teks(wk.cell(r, 4).value).capitalize()
            daftar.append({"kode": kode, "nama": nama, "sumber": sumber_t, "tipe": tipe,
                           "atribut": _infer_atribut(kode, nama, sumber_t),
                           "alasan": _teks(wk.cell(r, 5).value)})
            r += 1
        if daftar:
            hasil["kriteria"] = daftar
            vk = eng.validasi_kriteria(daftar)
            err += [f"[Kriteria] {e}" for e in vk["errors"]]
            warn += [f"[Kriteria] {w}" for w in vk["warnings"]]
        else:
            warn.append("Sheet 'Kriteria' ada tetapi tidak berisi kode kriteria (C1, C2, ...) mulai baris 6; diabaikan.")

    # ---------- AHP (opsional) ----------
    wa = _cari_sheet(wb, "AHP")
    if wa is not None:
        wav = wv[wa.title]
        pas, alasan_map = {}, {}
        r = AHP_BARIS_MULAI
        while r <= wa.max_row:
            mm = _RE_PASANGAN.match(_teks(wa.cell(r, 1).value))
            if not mm:
                break
            a_, b_ = mm.group(1).upper(), mm.group(2).upper()
            v = _angka(wa.cell(r, 4), wav.cell(r, 4))
            if v is None or v <= 0:
                err.append(f"[AHP] {a_} vs {b_}: nilai Saaty (kolom D baris {r}) bukan angka positif.")
            else:
                pas[(a_, b_)] = v
                alasan_map[(a_, b_)] = _teks(wa.cell(r, 8).value)
            r += 1
        if pas:
            hasil["perbandingan"] = pas
            hasil["perbandingan_alasan"] = alasan_map
            kodes = [k["kode"] for k in hasil["kriteria"]] if hasil["kriteria"] else sorted(
                {x for p in pas for x in p}, key=lambda s: int(s[1:]))
            vp = eng.validasi_perbandingan(kodes, pas)
            err += [f"[AHP] {e}" for e in vp["errors"]]
        else:
            warn.append("Sheet 'AHP' ada tetapi tidak berisi pasangan 'C1 vs C2' mulai baris 6; diabaikan.")
    return hasil


# ==========================================================================
# B. MENERAPKAN UPLOAD KE DATABASE
# ==========================================================================
def simpan_bytes(data: bytes, nama_asli: str, folder: str) -> str:
    """Arsipkan file upload; mengembalikan nama file tersimpan."""
    os.makedirs(folder, exist_ok=True)
    aman = re.sub(r"[^A-Za-z0-9._-]+", "_", nama_asli) or "upload.xlsx"
    nama = f"{datetime.now():%Y%m%d_%H%M%S}_{uuid.uuid4().hex[:6]}_{aman}"
    with open(os.path.join(folder, nama), "wb") as f:
        f.write(data)
    return nama


def terapkan_upload(periode, bacaan: dict, mode: str, nama_file: str, nama_tersimpan: str = "",
                    user: str = ""):
    """
    Simpan hasil baca_excel() ke `periode` lalu jalankan ulang AHP -> SAW -> Ranking.
      mode 'dasar'    : mengganti seluruh data dasar periode; markup D1 menjadi markup periode;
                        Kriteria/AHP dari file (bila valid) menggantikan konfigurasi periode.
      mode 'tambahan' : menambah obat baru (data dasar tetap); Kriteria/AHP file diabaikan.
      mode 'simulasi' : menambah obat simulasi; Kriteria/AHP file (bila valid) diterapkan.
    Mengembalikan RiwayatUpload (status Berhasil/Peringatan/Gagal).
    """
    import models as M  # impor di sini agar baca/buat xlsx tetap bisa dipakai tanpa database
    db = M.db
    if mode not in (M.SUMBER_DASAR, M.SUMBER_TAMBAHAN, M.SUMBER_SIMULASI):
        raise ValueError("Mode upload tidak dikenal.")

    v = bacaan["validasi"]
    rw = M.RiwayatUpload(periode_id=periode.id, nama_file=nama_file, nama_tersimpan=nama_tersimpan,
                         mode=mode, markup=bacaan.get("markup"), baris_mulai=BARIS_MULAI,
                         jumlah_baris=bacaan.get("jumlah_baris", 0), diunggah_oleh=user)
    ring = {"errors": list(v["errors"]), "warnings": list(v["warnings"]),
            "dilewati": bacaan.get("dilewati", [])[:100],
            "markup_file": bacaan.get("markup"), "kriteria_diterapkan": False,
            "ahp_diterapkan": False, "pesan_hitung": ""}

    if bacaan.get("fatal") or v["errors"]:
        rw.status = "Gagal"
        ring["errors"] = ([bacaan["fatal"]] if bacaan.get("fatal") else []) + ring["errors"]
        rw.ringkasan = ring
        db.session.add(rw)
        db.session.commit()
        return rw

    db.session.add(rw)
    db.session.flush()

    # --- markup ---
    if mode == M.SUMBER_DASAR and bacaan.get("markup_dari_file"):
        periode.markup = bacaan["markup"]
    elif abs((bacaan.get("markup") or periode.markup) - periode.markup) > 1e-9:
        ring["warnings"].append(
            f"Markup file ({bacaan['markup']:g}) berbeda dari markup periode ({periode.markup:g}); "
            "markup periode tetap dipakai.")
    rw.markup = periode.markup

    # --- kriteria & AHP dari file ---
    if mode != M.SUMBER_TAMBAHAN and (bacaan.get("kriteria") or bacaan.get("perbandingan")):
        kriteria_baru = bacaan.get("kriteria")
        kodes = ([k["kode"] for k in kriteria_baru] if kriteria_baru
                 else [k.kode for k in M.kriteria_periode(periode.id)])
        pas = bacaan.get("perbandingan")
        if kriteria_baru and not pas:
            ring["warnings"].append("Kriteria baru tanpa sheet AHP: AHP lama dipertahankan bila kodenya cocok.")
        if pas and eng.validasi_perbandingan(kodes, pas)["errors"]:
            ring["warnings"].append("Sheet AHP tidak cocok dengan daftar kriteria; konfigurasi lama dipertahankan.")
        else:
            if kriteria_baru:
                M.Kriteria.query.filter_by(periode_id=periode.id).delete()
                for i, k in enumerate(kriteria_baru, start=1):
                    db.session.add(M.Kriteria(periode_id=periode.id, urutan=i, **k))
                ring["kriteria_diterapkan"] = True
            if pas:
                M.PerbandinganAHP.query.filter_by(periode_id=periode.id).delete()
                urutan = [(a, b) for i, a in enumerate(kodes) for b in kodes[i + 1:]]
                for i, (a, b) in enumerate(urutan, start=1):
                    if (a, b) in pas:
                        val, als = pas[(a, b)], bacaan["perbandingan_alasan"].get((a, b), "")
                    else:
                        val, als = 1 / pas[(b, a)], bacaan["perbandingan_alasan"].get((b, a), "")
                    db.session.add(M.PerbandinganAHP(periode_id=periode.id, urutan=i, kode_a=a,
                                                     kode_b=b, nilai=val, alasan=als))
                ring["ahp_diterapkan"] = True
            db.session.flush()
    elif mode == M.SUMBER_TAMBAHAN and (bacaan.get("kriteria") or bacaan.get("perbandingan")):
        ring["warnings"].append("Mode 'tambahan': sheet Kriteria/AHP pada file diabaikan.")

    # --- data obat ---
    if mode == M.SUMBER_DASAR:
        M.HasilSAW.query.filter_by(periode_id=periode.id).delete()
        M.Obat.query.filter_by(periode_id=periode.id, sumber=M.SUMBER_DASAR).delete()
        db.session.flush()
        nomor_awal = 0
    else:
        maks = db.session.query(db.func.max(M.Obat.no)).filter_by(periode_id=periode.id).scalar()
        nomor_awal = maks or 0
    for i, o in enumerate(bacaan["obat"], start=1):
        ob = M.Obat(periode_id=periode.id, sumber=mode, upload_id=rw.id,
                    no=(o["no"] if mode == M.SUMBER_DASAR else nomor_awal + i),
                    nama=o["nama"], satuan=o["satuan"], harga_beli=o["harga_beli"],
                    order_bulan=o["order_bulan"], keluar_bulan=o["keluar_bulan"],
                    tgl_kedaluwarsa=o["tgl_kedaluwarsa"])
        ob.hitung_ulang(periode.markup)
        db.session.add(ob)
    rw.jumlah_valid = len(bacaan["obat"])
    rw.jumlah_dilewati = len(bacaan.get("dilewati", []))
    db.session.flush()
    db.session.refresh(periode)

    # --- AHP -> SAW -> Ranking ---
    try:
        hasil = M.hitung_ulang_periode(periode, pemicu="upload", commit=False)
        rw.cr = hasil["ahp"]["cr"]
        rw.konsisten = hasil["ahp"]["konsisten"]
        rw.jumlah_kriteria = len(hasil["kodes"])
        ring["top5"] = [{"peringkat": r["peringkat"], "nama": r["nama"], "skor": r["skor"]}
                        for r in hasil["ranking"][:5]]
        ring["bobot"] = dict(zip(hasil["kodes"], hasil["ahp"]["bobot"]))
        if not hasil["ahp"]["konsisten"]:
            ring["warnings"].append(f"CR = {hasil['ahp']['cr']:.4f} > {eng.CR_LIMIT}: penilaian AHP TIDAK KONSISTEN.")
    except ValueError as e:
        ring["pesan_hitung"] = str(e)
        ring["warnings"].append(f"Perhitungan otomatis gagal: {e}")

    rw.status = "Peringatan" if (ring["warnings"] or ring["dilewati"]) else "Berhasil"
    rw.ringkasan = ring
    db.session.commit()
    return rw


# ==========================================================================
# C. PEMBANGUN WORKBOOK BERFORMULA (template & laporan)
# ==========================================================================
def _head(ws, row, labels, col=1, fill=FILL_HEAD, font=F_HEAD, height=32):
    for i, t in enumerate(labels):
        c = ws.cell(row, col + i, t)
        c.font, c.fill, c.alignment, c.border = font, fill, CENTER, BORDER
    ws.row_dimensions[row].height = height


def _cell(ws, ref, value, font=F_NORMAL, fmt=None, fill=None, align=None, border=True):
    c = ws[ref] if isinstance(ref, str) else ws.cell(*ref)
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if align:
        c.alignment = align
    if border:
        c.border = BORDER
    return c


def _sel_nilai(v: float):
    """Tulis 0.5 -> '=1/2', 0.3333 -> '=1/3', 3.0 -> 3 (seperti input di Excel acuan)."""
    if v >= 1:
        return int(round(v)) if abs(v - round(v)) < 1e-9 else float(v)
    inv = 1 / v
    return f"=1/{int(round(inv))}" if abs(inv - round(inv)) < 1e-9 else float(v)


def _contoh_obat(n: int = 30) -> list[dict]:
    satuan = ["fl", "tube", "botol", "dus", "strip", "pcs"]
    out = []
    for i in range(1, n + 1):
        out.append({"no": i, "nama": f"Obat Contoh {i}", "satuan": satuan[i % len(satuan)],
                    "harga_beli": 5000 + (i * 3700) % 60000, "order_bulan": 4 + (i * 7) % 26,
                    "keluar_bulan": 2 + (i * 5) % 22, "tgl_kedaluwarsa": f"{1 + i % 12}/{2028 + i % 3}"})
        out[-1]["keluar_bulan"] = min(out[-1]["keluar_bulan"], out[-1]["order_bulan"])
    return out


_FORMULA_ATRIBUT = {
    "keluar_tahun": "='Stok Obat'!J{s}",
    "sisa_stok": "='Stok Obat'!K{s}",
    "harga_beli": "='Stok Obat'!D{s}",
    "untung_unit": "='Stok Obat'!F{s}-'Stok Obat'!D{s}",
    "laba_tahun": "=('Stok Obat'!F{s}-'Stok Obat'!D{s})*'Stok Obat'!J{s}",
}


def bangun_workbook(obat: list[dict], kriteria: list[dict], perbandingan, markup: float,
                    judul_periode: str = "") -> Workbook:
    """
    Workbook 6 sheet berformula: Stok Obat, Kriteria, Matriks Keputusan, AHP, SAW, Hasil Ranking.
    obat: dict {no,nama,satuan,harga_beli,order_bulan,keluar_bulan,tgl_kedaluwarsa}
    perbandingan: dict {(a,b): nilai} atau list [(a,b,nilai,alasan)]
    """
    n, N = len(kriteria), len(obat)
    kodes = [k["kode"] for k in kriteria]
    if isinstance(perbandingan, dict):
        pas = {k: (v, "") for k, v in perbandingan.items()}
    else:
        pas = {(a, b): (v, als) for a, b, v, als in perbandingan}
    pairs = []
    for i in range(n):
        for j in range(i + 1, n):
            a, b = kodes[i], kodes[j]
            if (a, b) in pas:
                v, als = pas[(a, b)]
            elif (b, a) in pas:
                v, als = 1 / pas[(b, a)][0], pas[(b, a)][1]
            else:
                v, als = 1.0, ""
            pairs.append((i, j, v, als))
    P = len(pairs)
    wb = Workbook()

    # ------------------------------------------------------------ Stok Obat
    ws = wb.active
    ws.title = "Stok Obat"
    _cell(ws, "A1", "Markup harga jual (asumsi)", F_BOLD, border=False)
    _cell(ws, "D1", markup, F_INPUT, "0.0%", FILL_KEY)
    _cell(ws, "E1", "← Harga Jual = Harga Beli × (1 + markup). Contoh 0.125 = 12,5%. Ubah di sini jika berbeda.",
          F_NOTE, border=False)
    _cell(ws, "A2", "Legenda: teks biru = input (boleh diubah), hitam = rumus. Isi data obat mulai baris 4.",
          F_NOTE, border=False)
    heads = ["No", "Nama Obat", "Satuan", "Harga Beli (Rp)", "Harga Jual (Rp)",
             "Harga Jual Setelah Digenapkan (Rp)", "Order/Bulan", "Keluar/Bulan", "Order/Tahun",
             "Keluar/Tahun", "Sisa Stok", "Estimasi Omset/Bulan (Rp)", "Estimasi Omset/Tahun (Rp)",
             "Tanggal Kedaluarsa"]
    _head(ws, BARIS_HEADER, heads, height=44)
    for idx, o in enumerate(obat):
        r = BARIS_MULAI + idx
        _cell(ws, (r, 1), o.get("no", idx + 1), F_INPUT, align=Alignment(horizontal="center"))
        _cell(ws, (r, 2), o["nama"], F_INPUT)
        _cell(ws, (r, 3), o.get("satuan", ""), F_INPUT, align=Alignment(horizontal="center"))
        _cell(ws, (r, 4), o["harga_beli"], F_INPUT, FMT_RP)
        _cell(ws, (r, 5), f"=ROUND(D{r}*(1+$D$1),0)", fmt=FMT_RP)
        _cell(ws, (r, 6), f"=ROUND(E{r},-3)", fmt=FMT_RP)
        _cell(ws, (r, 7), o["order_bulan"], F_INPUT, FMT_INT)
        _cell(ws, (r, 8), o["keluar_bulan"], F_INPUT, FMT_INT)
        _cell(ws, (r, 9), f"=G{r}*12", fmt=FMT_INT)
        _cell(ws, (r, 10), f"=H{r}*12", fmt=FMT_INT)
        _cell(ws, (r, 11), f"=I{r}-J{r}", fmt=FMT_INT)
        _cell(ws, (r, 12), f"=H{r}*F{r}", fmt=FMT_RP)
        _cell(ws, (r, 13), f"=J{r}*F{r}", fmt=FMT_RP)
        _cell(ws, (r, 14), o.get("tgl_kedaluwarsa", ""), F_INPUT, align=Alignment(horizontal="center"))
    rt = BARIS_MULAI + N
    _cell(ws, (rt, 1), "TOTAL", F_BOLD, fill=FILL_SUB)
    for c in range(2, 15):
        _cell(ws, (rt, c), None, fill=FILL_SUB)
    _cell(ws, (rt, 12), f"=SUM(L{BARIS_MULAI}:L{rt-1})", F_BOLD, FMT_RP, FILL_SUB)
    _cell(ws, (rt, 13), f"=SUM(M{BARIS_MULAI}:M{rt-1})", F_BOLD, FMT_RP, FILL_SUB)
    notes = ["Catatan rumus:",
             "Harga Jual Digenapkan = pembulatan ke ribuan terdekat. Order/Tahun = Order/Bulan × 12. Keluar/Tahun = Keluar/Bulan × 12.",
             "Sisa Stok = Order/Tahun − Keluar/Tahun. Omset/Bulan = Keluar/Bulan × Harga Jual Digenapkan. Omset/Tahun = Keluar/Tahun × Harga Jual Digenapkan.",
             "Baris TOTAL boleh dihapus/ditimpa saat menambah obat; unggahan berhenti di baris 'TOTAL' atau setelah 3 baris kosong."]
    for i, t in enumerate(notes):
        _cell(ws, (rt + 2 + i, 1), t, F_BOLD if i == 0 else F_NOTE, border=False)
    for col, w in zip("ABCDEFGHIJKLMN", [6, 30, 9, 15, 15, 20, 11, 11, 11, 11, 10, 18, 19, 15]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = ws.cell(BARIS_MULAI, 3)

    # -------------------------------------------------------------- Kriteria
    wk = wb.create_sheet("Kriteria")
    _cell(wk, "A1", "Kriteria, Tipe, dan Skala Saaty", F_TITLE, border=False)
    _cell(wk, "A2", "Tipe kriteria: Benefit (makin besar makin baik) atau Cost (makin kecil makin baik).",
          F_NOTE, border=False)
    _head(wk, 5, ["Kode", "Kriteria", "Sumber data", "Tipe", "Alasan dipilih"])
    for j, k in enumerate(kriteria):
        r = KRITERIA_BARIS_MULAI + j
        _cell(wk, (r, 1), k["kode"], F_BOLD, align=Alignment(horizontal="center"))
        _cell(wk, (r, 2), k["nama"], F_INPUT, align=WRAP)
        _cell(wk, (r, 3), k.get("sumber", ""), align=WRAP)
        _cell(wk, (r, 4), k["tipe"], F_INPUT, fill=FILL_KEY, align=Alignment(horizontal="center"))
        _cell(wk, (r, 5), k.get("alasan", ""), align=WRAP)
    dv = DataValidation(type="list", formula1='"Benefit,Cost"', allow_blank=False)
    wk.add_data_validation(dv)
    dv.add(f"D{KRITERIA_BARIS_MULAI}:D{KRITERIA_BARIS_MULAI + n - 1}")
    r_sk = KRITERIA_BARIS_MULAI + n + 1                     # judul skala
    _cell(wk, (r_sk, 1), "Skala perbandingan Saaty (dasar nilai 1 sampai 9 pada matriks berpasangan)",
          F_BOLD, border=False)
    _head(wk, r_sk + 1, ["Nilai", "Definisi", "Penjelasan"])
    sk0 = r_sk + 2
    for i, (nilai, d, p) in enumerate(eng.SAATY_SKALA):
        _cell(wk, (sk0 + i, 1), nilai, align=Alignment(horizontal="center"))
        _cell(wk, (sk0 + i, 2), d)
        _cell(wk, (sk0 + i, 3), p, align=WRAP)
    for col, w in zip("ABCDE", [8, 34, 44, 11, 60]):
        wk.column_dimensions[col].width = w
    skala_rng = f"Kriteria!$B${sk0}:$B${sk0 + 8}"

    # ----------------------------------------------------- Matriks Keputusan
    wm = wb.create_sheet("Matriks Keputusan")
    mk0 = 6
    mk1 = mk0 + N - 1
    r_max, r_min = mk1 + 1, mk1 + 2
    _cell(wm, "A1", f"Matriks Keputusan (X) - {N} Alternatif Obat x {n} Kriteria", F_TITLE, border=False)
    _cell(wm, "A2", "Nilai dihitung dari sheet 'Stok Obat'.", F_NOTE, border=False)
    _cell(wm, "B4", "Tipe kriteria", F_BOLD, fill=FILL_SUB)
    _head(wm, 5, ["No", "Nama Obat"] + [f"{k['kode']} {k['nama']}" for k in kriteria], height=44)
    for j in range(n):
        _cell(wm, (4, 3 + j), f"=Kriteria!D{KRITERIA_BARIS_MULAI + j}", F_LINK, fill=FILL_SUB,
              align=Alignment(horizontal="center"))
    for idx in range(N):
        r, s = mk0 + idx, BARIS_MULAI + idx
        _cell(wm, (r, 1), f"='Stok Obat'!A{s}", F_LINK, align=Alignment(horizontal="center"))
        _cell(wm, (r, 2), f"='Stok Obat'!B{s}", F_LINK)
        for j, k in enumerate(kriteria):
            _cell(wm, (r, 3 + j), _FORMULA_ATRIBUT[k["atribut"]].format(s=s), F_LINK, FMT_INT)
    _cell(wm, (r_max, 2), "Maksimum (untuk Benefit)", F_BOLD, fill=FILL_SUB)
    _cell(wm, (r_min, 2), "Minimum positif (untuk Cost)", F_BOLD, fill=FILL_SUB)
    for j in range(n):
        c = L(3 + j)
        rng = f"{c}{mk0}:{c}{mk1}"
        _cell(wm, (r_max, 3 + j), f"=MAX({rng})", F_BOLD, FMT_INT, FILL_SUB)
        _cell(wm, (r_min, 3 + j), f"=SMALL({rng},COUNTIF({rng},\"<=0\")+1)", F_BOLD, FMT_INT, FILL_SUB)
    wm.column_dimensions["A"].width = 6
    wm.column_dimensions["B"].width = 30
    for j in range(n):
        wm.column_dimensions[L(3 + j)].width = 19
    wm.freeze_panes = "C6"

    # ------------------------------------------------------------------- AHP
    wa = wb.create_sheet("AHP")
    r1 = AHP_BARIS_MULAI                 # langkah 1 data
    r2t = r1 + P + 1                     # judul langkah 2
    r2 = r2t + 2
    r3t = r2 + P + 1
    r3h, r3 = r3t + 1, r3t + 2
    r3sum = r3 + n
    r4t = r3sum + 2
    r4h, r4 = r4t + 1, r4t + 2
    r4sum = r4 + n
    r5t = r4sum + 2
    r5h, r5 = r5t + 1, r5t + 2
    r5sum = r5 + n
    r6t = r5sum + 2
    r6h, r6 = r6t + 1, r6t + 2
    rl = r6 + n                          # baris lambda
    cJ, cW, cP = 2 + n, 3 + n, 4 + n     # kolom jumlah baris, bobot, bobot %
    wl, pl = L(cW), L(cP)

    _cell(wa, "A1", f"Perhitungan AHP (Analytic Hierarchy Process) - Bobot {n} Kriteria", F_TITLE, border=False)
    _cell(wa, "A2", "Edit hanya nilai biru di Langkah 1 (bilangan bulat 1-9 atau pecahan seperti =1/3). "
                    "Langkah 2-6 terhitung otomatis.", F_NOTE, border=False)
    _cell(wa, "A4", "LANGKAH 1 - Penilaian perbandingan berpasangan (kriteria baris vs kriteria kolom)",
          F_BOLD, border=False)
    _head(wa, 5, ["Pasangan", "Kriteria A (baris)", "Kriteria B (kolom)", "Nilai Saaty (input)",
                  "Bentuk pecahan", "Tingkat kepentingan", "Interpretasi", "Alasan penilaian"], height=34)
    for k, (i, j, v, als) in enumerate(pairs):
        r = r1 + k
        _cell(wa, (r, 1), f"{kodes[i]} vs {kodes[j]}", F_BOLD)
        _cell(wa, (r, 2), f"=Kriteria!B{KRITERIA_BARIS_MULAI + i}", F_LINK, align=WRAP)
        _cell(wa, (r, 3), f"=Kriteria!B{KRITERIA_BARIS_MULAI + j}", F_LINK, align=WRAP)
        _cell(wa, (r, 4), _sel_nilai(v), F_INPUT, "0.0000", FILL_KEY, Alignment(horizontal="center"))
        _cell(wa, (r, 5), f'=IF(D{r}>=1,TEXT(D{r},"0"),"1/"&TEXT(1/D{r},"0"))', align=Alignment(horizontal="center"))
        _cell(wa, (r, 6), f"=INDEX({skala_rng},ROUND(IF(D{r}>=1,D{r},1/D{r}),0))")
        _cell(wa, (r, 7), f'=IF(D{r}=1,"Kedua kriteria sama penting",IF(D{r}>1,B{r}&" lebih penting dari "&C{r},'
                          f'C{r}&" lebih penting dari "&B{r}))', align=WRAP)
        _cell(wa, (r, 8), als, F_INPUT, align=WRAP)

    _cell(wa, (r2t, 1), "LANGKAH 2 - Konversi pecahan ke desimal (sebelum dimasukkan ke matriks)", F_BOLD, border=False)
    _head(wa, r2t + 1, ["Pasangan", "a(i,j) pecahan", "Perhitungan a(i,j)", "a(i,j) desimal",
                        "a(j,i) = kebalikan, pecahan", "Perhitungan a(j,i)", "a(j,i) desimal"], height=34)
    for k in range(P):
        r, s = r2 + k, r1 + k
        _cell(wa, (r, 1), f"=A{s}")
        _cell(wa, (r, 2), f"=E{s}", align=Alignment(horizontal="center"))
        _cell(wa, (r, 3), f'=IF(D{s}>=1,TEXT(D{s},"0")&" ÷ 1 = "&TEXT(D{s},"0.0000"),"1 ÷ "&TEXT(1/D{s},"0")&" = "&TEXT(D{s},"0.0000"))')
        _cell(wa, (r, 4), f"=D{s}", fmt=FMT_4)
        _cell(wa, (r, 5), f'=IF(D{s}>=1,"1/"&TEXT(D{s},"0"),TEXT(1/D{s},"0"))', align=Alignment(horizontal="center"))
        _cell(wa, (r, 6), f'=IF(D{s}>=1,"1 ÷ "&TEXT(D{s},"0")&" = "&TEXT(1/D{s},"0.0000"),TEXT(1/D{s},"0")&" ÷ 1 = "&TEXT(1/D{s},"0.0000"))')
        _cell(wa, (r, 7), f"=1/D{s}", fmt=FMT_4)

    def _matrix_head(row, extra=()):
        _head(wa, row, [""] + kodes + list(extra), height=22)

    # Langkah 4 (desimal) diletakkan dulu agar langkah 3 bisa merujuknya
    _cell(wa, (r4t, 1), "LANGKAH 4 - Matriks perbandingan berpasangan (bentuk desimal)", F_BOLD, border=False)
    _matrix_head(r4h)
    pair_row = {(i, j): r1 + k for k, (i, j, _, _) in enumerate(pairs)}
    for i in range(n):
        _cell(wa, (r4 + i, 1), kodes[i], F_HEAD, fill=FILL_HEAD, align=CENTER)
        for j in range(n):
            if i == j:
                v = 1
            elif i < j:
                v = f"=D{pair_row[(i, j)]}"
            else:
                v = f"=1/{L(2 + i)}{r4 + j}"
            _cell(wa, (r4 + i, 2 + j), v, fmt=FMT_4, align=Alignment(horizontal="center"))
    _cell(wa, (r4sum, 1), "Jumlah", F_BOLD, fill=FILL_SUB)
    for j in range(n):
        c = L(2 + j)
        _cell(wa, (r4sum, 2 + j), f"=SUM({c}{r4}:{c}{r4 + n - 1})", F_BOLD, FMT_4, FILL_SUB,
              Alignment(horizontal="center"))

    _cell(wa, (r3t, 1), "LANGKAH 3 - Matriks perbandingan berpasangan (bentuk pecahan)", F_BOLD, border=False)
    _matrix_head(r3h)
    for i in range(n):
        _cell(wa, (r3 + i, 1), kodes[i], F_HEAD, fill=FILL_HEAD, align=CENTER)
        for j in range(n):
            m = f"{L(2 + j)}{r4 + i}"
            _cell(wa, (r3 + i, 2 + j), f'=IF({m}>=1,TEXT({m},"0"),"1/"&TEXT(1/{m},"0"))',
                  align=Alignment(horizontal="center"))
    _cell(wa, (r3sum, 1), "Jumlah", F_BOLD, fill=FILL_SUB)
    for j in range(n):
        c = L(2 + j)
        parts = '&" + "&'.join(f"{c}{r3 + i}" for i in range(n))
        _cell(wa, (r3sum, 2 + j), f'={parts}&" = "&TEXT({c}{r4sum},"0.0000")', F_BOLD, fill=FILL_SUB,
              align=Alignment(horizontal="center", wrap_text=True))

    _cell(wa, (r5t, 1), "LANGKAH 5 - Normalisasi (tiap elemen ÷ jumlah kolomnya) dan bobot prioritas",
          F_BOLD, border=False)
    _head(wa, r5h, [""] + kodes + ["Jumlah baris", "Bobot (rata-rata baris)", "Bobot (%)"], height=34)
    for i in range(n):
        _cell(wa, (r5 + i, 1), kodes[i], F_HEAD, fill=FILL_HEAD, align=CENTER)
        for j in range(n):
            c = L(2 + j)
            _cell(wa, (r5 + i, 2 + j), f"={c}{r4 + i}/{c}${r4sum}", fmt=FMT_4, align=Alignment(horizontal="center"))
        _cell(wa, (r5 + i, cJ), f"=SUM(B{r5 + i}:{L(1 + n)}{r5 + i})", fmt=FMT_4)
        _cell(wa, (r5 + i, cW), f"={L(cJ)}{r5 + i}/{n}", F_BOLD, "0.000000", FILL_OK)
        _cell(wa, (r5 + i, cP), f"={wl}{r5 + i}", fmt="0.00%")
    _cell(wa, (r5sum, 1), "Jumlah", F_BOLD, fill=FILL_SUB)
    for c in list(range(2, 2 + n)) + [cJ, cW, cP]:
        col = L(c)
        _cell(wa, (r5sum, c), f"=SUM({col}{r5}:{col}{r5 + n - 1})", F_BOLD,
              "0.00%" if c == cP else FMT_4, FILL_SUB)

    _cell(wa, (r6t, 1), "LANGKAH 6 - Uji konsistensi", F_BOLD, border=False)
    _head(wa, r6h, ["", "A × w (jumlah baris matriks × bobot)", "(A × w) ÷ w"], height=34)
    for i in range(n):
        _cell(wa, (r6 + i, 1), kodes[i], F_HEAD, fill=FILL_HEAD, align=CENTER)
        terms = "+".join(f"{L(2 + j)}{r4 + i}*${wl}${r5 + j}" for j in range(n))
        _cell(wa, (r6 + i, 2), f"={terms}", fmt="0.000000")
        _cell(wa, (r6 + i, 3), f"=B{r6 + i}/{wl}{r5 + i}", fmt="0.000000")
    rows_ = [("λ maks (rata-rata kolom di atas)", f"=AVERAGE(C{r6}:C{r6 + n - 1})", "0.000000"),
             ("n (jumlah kriteria)", f"=ROWS(B{r4}:B{r4 + n - 1})", "0"),
             ("CI = (λ maks - n) ÷ (n - 1)", f"=(C{rl}-C{rl + 1})/(C{rl + 1}-1)", "0.000000"),
             (f"RI (indeks acak Saaty, n = {n})", eng.RI_TABLE.get(n, 1.49), "0.00"),
             ("CR = CI ÷ RI", f"=IF(C{rl + 3}>0,C{rl + 2}/C{rl + 3},0)", "0.000000"),
             ("Kesimpulan", f'=IF(C{rl + 4}<={eng.CR_LIMIT},"KONSISTEN (CR ≤ 0,1): bobot layak dipakai",'
                            f'"TIDAK KONSISTEN (CR > 0,1): revisi penilaian")', None)]
    for k, (lbl, f, fmt) in enumerate(rows_):
        _cell(wa, (rl + k, 2), lbl, F_BOLD, fill=FILL_SUB)
        _cell(wa, (rl + k, 3), f, F_INPUT if lbl.startswith("RI") else F_BOLD, fmt,
              FILL_KEY if lbl.startswith("RI") else None)
    _cell(wa, (rl + 6, 2), "RI Saaty: n=3 → 0,58; n=4 → 0,90; n=5 → 1,12; n=6 → 1,24. Ganti bila jumlah kriteria berubah.",
          F_NOTE, border=False)
    for col, w in zip("ABCDEFGH", [14, 34, 34, 18, 18, 24, 40, 60]):
        wa.column_dimensions[col].width = w
    bobot_ref = [f"AHP!{wl}{r5 + j}" for j in range(n)]

    # ------------------------------------------------------------------- SAW
    wsw = wb.create_sheet("SAW")
    s0 = 7
    s1 = s0 + N - 1
    cR0, cWt0, cSk, cRk = 3, 3 + n, 3 + 2 * n, 4 + 2 * n
    _cell(wsw, "A1", "Perhitungan SAW (Simple Additive Weighting)", F_TITLE, border=False)
    _cell(wsw, "A2", "Benefit: r = x ÷ x maks.  Cost: r = x min positif ÷ x (jika x ≤ 0 maka r = 1).  "
                     "Skor V = Σ (bobot AHP × r).", F_NOTE, border=False)
    _cell(wsw, "B3", "Bobot (w) dari AHP", F_BOLD, fill=FILL_SUB)
    _cell(wsw, "B4", "Tipe kriteria", F_BOLD, fill=FILL_SUB)
    for j in range(n):
        _cell(wsw, (3, cR0 + j), f"={bobot_ref[j]}", F_LINK, "0.000000", FILL_SUB, Alignment(horizontal="center"))
        _cell(wsw, (4, cR0 + j), f"='Matriks Keputusan'!{L(3 + j)}4", F_LINK, fill=FILL_SUB,
              align=Alignment(horizontal="center"))
    _cell(wsw, (3, cWt0), f"=SUM({L(cR0)}3:{L(cR0 + n - 1)}3)", F_BOLD, "0.000000", FILL_SUB)
    _cell(wsw, (3, cWt0 + 1), "← total bobot (harus 1)", F_NOTE, border=False)
    _head(wsw, 6, ["No", "Nama Obat"] + [f"r{j + 1} ({kriteria[j]['nama'].split('(')[0].strip()})" for j in range(n)]
          + [f"w×r{j + 1}" for j in range(n)] + ["Skor V", "Peringkat"], height=44)
    for idx in range(N):
        r, m = s0 + idx, mk0 + idx
        _cell(wsw, (r, 1), f"='Matriks Keputusan'!A{m}", F_LINK, align=Alignment(horizontal="center"))
        _cell(wsw, (r, 2), f"='Matriks Keputusan'!B{m}", F_LINK)
        for j in range(n):
            cj = L(3 + j)
            x = f"'Matriks Keputusan'!{cj}{m}"
            mx = f"'Matriks Keputusan'!{cj}${r_max}"
            mn = f"'Matriks Keputusan'!{cj}${r_min}"
            _cell(wsw, (r, cR0 + j),
                  f'=IF({cj}$4="Benefit",IF({mx}>0,{x}/{mx},0),IF({x}<=0,1,{mn}/{x}))', fmt=FMT_4)
            _cell(wsw, (r, cWt0 + j), f"={L(cR0 + j)}{r}*{cj}$3", fmt="0.000000")
        _cell(wsw, (r, cSk), f"=SUM({L(cWt0)}{r}:{L(cWt0 + n - 1)}{r})", F_BOLD, "0.000000", FILL_OK)
        sk = L(cSk)
        _cell(wsw, (r, cRk), f"=RANK({sk}{r},${sk}${s0}:${sk}${s1},0)+COUNTIF(${sk}${s0}:{sk}{r},{sk}{r})-1",
              F_BOLD, "0", align=Alignment(horizontal="center"))
    wsw.column_dimensions["A"].width = 6
    wsw.column_dimensions["B"].width = 30
    for c in range(3, cRk + 1):
        wsw.column_dimensions[L(c)].width = 14
    wsw.freeze_panes = "C7"

    # --------------------------------------------------------- Hasil Ranking
    wh = wb.create_sheet("Hasil Ranking")
    _cell(wh, "A1", "Hasil Akhir Peringkat Prioritas Obat (SAW dengan bobot AHP)", F_TITLE, border=False)
    _cell(wh, "A2", "Diurutkan dari skor V tertinggi. Urutan ikut berubah bila bobot/penilaian diubah. "
                    "Kategori = sepertiga atas / tengah / bawah.", F_NOTE, border=False)
    _head(wh, 4, ["Peringkat", "Nama Obat", "Skor V"] + [f"{k['kode']} {k['nama']}" for k in kriteria]
          + ["Kategori Prioritas"], height=44)
    rk_rng = f"SAW!${L(cRk)}${s0}:${L(cRk)}${s1}"
    third = f"ROUNDUP({N}/3,0)"
    for idx in range(N):
        r = 5 + idx
        mt = f"MATCH($A{r},{rk_rng},0)"
        _cell(wh, (r, 1), idx + 1, F_BOLD, align=Alignment(horizontal="center"))
        _cell(wh, (r, 2), f"=INDEX(SAW!$B${s0}:$B${s1},{mt})")
        _cell(wh, (r, 3), f"=INDEX(SAW!${L(cSk)}${s0}:${L(cSk)}${s1},{mt})", F_BOLD, "0.000000", FILL_OK)
        for j in range(n):
            cj = L(3 + j)
            _cell(wh, (r, 4 + j), f"=INDEX('Matriks Keputusan'!${cj}${mk0}:${cj}${mk1},{mt})", fmt=FMT_INT)
        _cell(wh, (r, 4 + n), f'=IF(A{r}<={third},"Prioritas Tinggi",IF(A{r}<=2*{third},"Prioritas Sedang","Prioritas Rendah"))')
    wh.column_dimensions["A"].width = 10
    wh.column_dimensions["B"].width = 30
    wh.column_dimensions["C"].width = 12
    for j in range(n):
        wh.column_dimensions[L(4 + j)].width = 18
    wh.column_dimensions[L(4 + n)].width = 20
    wh.freeze_panes = "C5"
    return wb


def _teks_pengguna(obat=(), kriteria=(), perbandingan=None, alasan_ahp=None) -> set:
    """Kumpulan teks bebas dari pengguna (nama obat, satuan, kriteria, alasan) untuk dinetralkan."""
    out = set()
    for o in obat:
        out.update(str(o.get(k) or "") for k in ("nama", "satuan", "tgl_kedaluwarsa"))
    for k in kriteria:
        out.update(str(k.get(x) or "") for x in ("nama", "alasan"))
    if isinstance(perbandingan, (list, tuple)):
        out.update(str(p[3] or "") for p in perbandingan if len(p) > 3)
    if alasan_ahp:
        out.update(str(v or "") for v in alasan_ahp.values())
    return {t for t in out if t.startswith("=")}


def _simpan(wb: Workbook, teks_berbahaya: set | None = None) -> BytesIO:
    """Simpan workbook. Teks pengguna yang berawalan '=' dipaksa menjadi teks biasa (cegah injeksi rumus)."""
    if teks_berbahaya:
        for ws in wb.worksheets:
            for baris in ws.iter_rows():
                for c in baris:
                    if c.data_type == "f" and c.value in teks_berbahaya:
                        c.data_type = "s"
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ==========================================================================
# D. TEMPLATE
# ==========================================================================
def buat_template(obat_contoh: list[dict] | None = None, kriteria: list[dict] | None = None,
                  perbandingan=None, markup: float = eng.DEFAULT_MARKUP) -> BytesIO:
    """Template .xlsx 6 sheet. Tanpa argumen -> 30 obat contoh + kriteria/AHP bawaan."""
    obat = obat_contoh or _contoh_obat(eng.MIN_ALTERNATIF)
    kr = kriteria or eng.KRITERIA_DEFAULT
    pb = perbandingan or eng.PERBANDINGAN_DEFAULT
    return _simpan(bangun_workbook(obat, kr, pb, markup), _teks_pengguna(obat, kr, pb))


# ==========================================================================
# E. LAPORAN
# ==========================================================================
def buat_laporan(nama_periode: str, obat: list[dict], kriteria: list[dict], perbandingan: dict,
                 markup: float, dicetak_oleh: str = "", simulasi: dict | None = None,
                 alasan_ahp: dict | None = None, info_insight: dict | None = None) -> BytesIO:
    """
    Laporan .xlsx: sheet 'Ringkasan' (nilai statis hasil mesin SPK) + 6 sheet berformula
    + 'Simulasi Bobot' bila `simulasi` (hasil eng.simulasi_bobot) diberikan.
    obat: dict dasar {no,nama,satuan,harga_beli,order_bulan,keluar_bulan,tgl_kedaluwarsa}
    """
    obat_calc = [{**o, **eng.hitung_turunan(o["harga_beli"], o["order_bulan"], o["keluar_bulan"], markup)}
                 for o in obat]
    for i, o in enumerate(obat_calc):
        o["id"] = o.get("id", i + 1)
    hasil = eng.jalankan_spk(obat_calc, kriteria, perbandingan)
    ev = eng.evaluasi_peringkat(hasil, 5)
    ahp = hasil["ahp"]
    alasan_ahp = alasan_ahp or {}
    pas_list = [(a, b, v, alasan_ahp.get((a, b), "")) for (a, b), v in perbandingan.items()]
    wb = bangun_workbook(obat, kriteria, pas_list, markup, nama_periode)

    ws = wb.create_sheet("Ringkasan", 0)
    _cell(ws, "A1", "APOTEK NURANI FARMA - Laporan SPK Pengadaan & Evaluasi Stok Obat (AHP & SAW)",
          F_TITLE, border=False)
    _cell(ws, "A2", f"Periode: {nama_periode}   |   Dicetak: {datetime.now():%d-%m-%Y %H:%M}"
                    f"   |   Oleh: {dicetak_oleh or '-'}   |   Markup: {markup:.1%}", F_NOTE, border=False)
    r = 4
    _cell(ws, (r, 1), "1. Bobot Kriteria (AHP)", F_BOLD, border=False)
    r += 1
    _head(ws, r, ["Kode", "Kriteria", "Tipe", "Bobot", "Bobot (%)"], height=22)
    for j, k in enumerate(kriteria):
        r += 1
        _cell(ws, (r, 1), k["kode"], F_BOLD, align=Alignment(horizontal="center"))
        _cell(ws, (r, 2), k["nama"])
        _cell(ws, (r, 3), k["tipe"], align=Alignment(horizontal="center"))
        _cell(ws, (r, 4), ahp["bobot"][j], fmt="0.0000")
        _cell(ws, (r, 5), ahp["bobot"][j], fmt="0.00%")
    r += 2
    _cell(ws, (r, 1), "2. Uji Konsistensi", F_BOLD, border=False)
    for lbl, val, fmt in [("λ maks", ahp["lambda_max"], "0.0000"), ("CI", ahp["ci"], "0.0000"),
                          ("RI", ahp["ri"], "0.00"), ("CR", ahp["cr"], "0.0000"),
                          ("Kesimpulan", ahp["kesimpulan"], None)]:
        r += 1
        _cell(ws, (r, 2), lbl, F_BOLD, fill=FILL_SUB)
        _cell(ws, (r, 3), val, F_BOLD if lbl == "Kesimpulan" else F_NORMAL, fmt,
              FILL_OK if (lbl == "Kesimpulan" and ahp["konsisten"]) else None)
    r += 2
    _cell(ws, (r, 1), "3. Evaluasi Peringkat", F_BOLD, border=False)
    r += 1
    _head(ws, r, ["Peringkat", "Nama Obat", "Skor V", "Kategori", "Rekomendasi", "Faktor terkuat", "Faktor terlemah",
                  "Kesimpulan peringkat"], height=22)
    insight = {i["peringkat"]: i for i in eng.insight_peringkat(hasil, info_insight)}

    def _baris(rec, r):
        _cell(ws, (r, 1), rec["peringkat"], align=Alignment(horizontal="center"))
        _cell(ws, (r, 2), rec["nama"])
        _cell(ws, (r, 3), rec["skor"], fmt="0.0000")
        _cell(ws, (r, 4), rec["kategori"])
        _cell(ws, (r, 5), rec["rekomendasi"])
        _cell(ws, (r, 6), rec["faktor_kuat"], align=Alignment(horizontal="center"))
        _cell(ws, (r, 7), rec["faktor_lemah"], align=Alignment(horizontal="center"))
        ins = insight.get(rec["peringkat"])
        if ins:
            teks = ins["kesimpulan"] + ("  PERHATIAN: " + " ".join(ins["perhatian"]) if ins["perhatian"] else "")
            _cell(ws, (r, 8), teks, align=Alignment(wrap_text=True, vertical="top"))
            ws.row_dimensions[r].height = max(20, 13.5 * math.ceil(len(teks) / 135) + 4)
            for kol in range(1, 8):   # semua sel pada baris ini rata atas agar sejajar dengan kesimpulan
                sel = ws.cell(row=r, column=kol)
                sel.alignment = Alignment(horizontal=sel.alignment.horizontal, vertical="top", wrap_text=sel.alignment.wrap_text)

    r += 1
    _cell(ws, (r, 1), "Peringkat atas", F_BOLD, fill=FILL_SUB)
    for rec in ev["atas"]:
        r += 1
        _baris(rec, r)
    r += 1
    _cell(ws, (r, 1), "Peringkat bawah", F_BOLD, fill=FILL_SUB)
    for rec in ev["bawah"]:
        r += 1
        _baris(rec, r)
    r += 2
    _cell(ws, (r, 1), "4. Peringkat Lengkap (nilai statis)", F_BOLD, border=False)
    r += 1
    _head(ws, r, ["Peringkat", "Nama Obat", "Skor V", "Kategori", "Rekomendasi", "Faktor terkuat", "Faktor terlemah",
                  "Kesimpulan peringkat"], height=22)
    for rec in hasil["ranking"]:
        r += 1
        _baris(rec, r)
    # 5. Insight periode: ringkasan tertulis dari seluruh hasil perhitungan
    ip = eng.insight_periode(hasil, info_insight, nama_periode)
    r += 2
    _cell(ws, (r, 1), "5. Insight Periode", F_BOLD, border=False)

    def _teks_penuh(r, teks, tebal=False):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        _cell(ws, (r, 1), teks, F_BOLD if tebal else F_NORMAL, border=False, align=Alignment(wrap_text=True, vertical="top"))
        ws.row_dimensions[r].height = max(18, 14 * math.ceil(len(teks) / 230) + 3)
    for par in ip["paragraf"]:
        r += 1; _teks_penuh(r, par)
    if ip["temuan"]:
        r += 1; _teks_penuh(r, "Temuan penting", True)
        for t in ip["temuan"]:
            r += 1; _teks_penuh(r, ("• " if t["jenis"] != "waspada" else "! ") + t["teks"])
    if ip["saran"]:
        r += 1; _teks_penuh(r, "Saran tindakan", True)
        for t in ip["saran"]:
            r += 1; _teks_penuh(r, "• " + t)
    for col, w in zip("ABCDEFGH", [11, 34, 14, 20, 52, 14, 14, 105]):
        ws.column_dimensions[col].width = w
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    if simulasi:
        wsim = wb.create_sheet("Simulasi Bobot")
        _cell(wsim, "A1", "Simulasi Sensitivitas Bobot (total bobot = 1)", F_TITLE, border=False)
        _head(wsim, 3, ["Kriteria", "Bobot dasar", "Bobot simulasi"], height=22)
        for j, kd in enumerate(simulasi["kodes"]):
            _cell(wsim, (4 + j, 1), kd, F_BOLD)
            _cell(wsim, (4 + j, 2), simulasi["bobot_dasar"][j], fmt="0.0000")
            _cell(wsim, (4 + j, 3), simulasi["bobot_baru"][j], fmt="0.0000")
        rr = 4 + len(simulasi["kodes"]) + 1
        _head(wsim, rr, ["Nama Obat", "Peringkat dasar", "Skor dasar", "Peringkat simulasi",
                         "Skor simulasi", "Perubahan (+ naik)"], height=34)
        for b in simulasi["baris"]:
            rr += 1
            vals = [b["nama"], b["peringkat_dasar"], b["skor_dasar"], b["peringkat_baru"],
                    b["skor_baru"], b["selisih_peringkat"]]
            for c, val in enumerate(vals, start=1):
                _cell(wsim, (rr, c), val, fmt="0.0000" if c in (3, 5) else None)
        for col, w in zip("ABCDEF", [30, 16, 14, 18, 14, 18]):
            wsim.column_dimensions[col].width = w
    return _simpan(wb, _teks_pengguna(obat, kriteria, pas_list, alasan_ahp))
