"""
app.py - SPK Pengadaan & Evaluasi Stok Obat APOTEK NURANI FARMA (AHP & SAW).

Jalankan:   python app.py          (http://127.0.0.1:5000)
Akun awal:  admin123 / apotek123 (Admin)   |   owner123 / owner123 (Owner, hanya-baca)
"""
from __future__ import annotations

import calendar
import math
import os
import re
import secrets
from datetime import date, datetime, timedelta
from functools import wraps
from io import BytesIO
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

from flask import (Flask, abort, flash, g, jsonify, redirect, render_template, request,
                   send_file, session, url_for)

import excel_handler as X
import models as M
import spk_engine as eng

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
INSTANCE_DIR = os.path.join(BASE_DIR, "instance")
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
FILE_ACUAN = os.path.join(BASE_DIR, "data", "Perhitungan_AHP_SAW_Revisiii.xlsx")
os.makedirs(INSTANCE_DIR, exist_ok=True)
os.makedirs(UPLOAD_DIR, exist_ok=True)


def _secret_key() -> str:
    env = os.environ.get("APOTEK_SECRET_KEY")
    if env:
        return env
    path = os.path.join(INSTANCE_DIR, "secret.key")
    if not os.path.exists(path):
        with open(path, "w") as f:
            f.write(secrets.token_hex(32))
    return open(path).read().strip()


app = Flask(__name__, instance_path=INSTANCE_DIR)
app.config.update(
    SECRET_KEY=_secret_key(),
    SQLALCHEMY_DATABASE_URI=os.environ.get("APOTEK_DB_URI",
                                           "sqlite:///" + os.path.join(INSTANCE_DIR, "apotek.db")),
    SQLALCHEMY_TRACK_MODIFICATIONS=False,
    MAX_CONTENT_LENGTH=10 * 1024 * 1024,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    PERMANENT_SESSION_LIFETIME=timedelta(hours=8),
    JSON_AS_ASCII=False,
)
M.db.init_app(app)
db = M.db

NAMA_APOTEK = "APOTEK NURANI FARMA"
SUBJUDUL_APOTEK = "Sistem Pendukung Keputusan (AHP & SAW)"

MENU = [  # urutan sesuai spesifikasi; (endpoint, label, ikon, hanya_admin)
    ("dashboard", "Dashboard", "grid", False),
    ("periode", "Periode", "calendar", False),
    ("data_obat", "Data Obat", "pill", False),
    ("kriteria", "Kriteria", "sliders", False),
    ("perhitungan_total", "Perhitungan Total", "calculator", False),
    ("perhitungan_ahp", "Perhitungan AHP", "layers", False),
    ("perhitungan_saw", "Perhitungan SAW", "bar", False),
    ("perangkingan", "Perangkingan", "trophy", False),
    ("report", "Report", "file", False),
    ("users", "Users", "users", True),
]


# ==========================================================================
# Filter & util tampilan (format Indonesia)
# ==========================================================================
def _angka_id(x, desimal=0):
    try:
        s = f"{float(x):,.{desimal}f}"
    except (TypeError, ValueError):
        return "-"
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


@app.template_filter("angka")
def f_angka(x):
    return _angka_id(x, 0)


@app.template_filter("rp")
def f_rp(x):
    return "Rp " + _angka_id(x, 0)


@app.template_filter("dec")
def f_dec(x, n=4):
    return _angka_id(x, n)


@app.template_filter("persen")
def f_persen(x, n=2):
    try:
        return _angka_id(float(x) * 100, n) + "%"
    except (TypeError, ValueError):
        return "-"


@app.template_filter("tgl")
def f_tgl(x, fmt="%d-%m-%Y %H:%M"):
    if isinstance(x, (datetime, date)):
        return x.strftime(fmt)
    return x or "-"


@app.template_filter("pecahan")
def f_pecahan(x):
    return eng.pecahan_label(x)


def parse_angka(teks):
    return X._angka(teks if teks is not None else "")


def parse_saaty(teks):
    """'3', '1/3', '0,5' -> float; None bila tidak valid / di luar 1/9..9."""
    s = str(teks or "").strip().replace(",", ".")
    try:
        if "/" in s:
            a, b = s.split("/", 1)
            v = float(a) / float(b)
        else:
            v = float(s)
    except (ValueError, ZeroDivisionError):
        return None
    return v if (1 / 9 - 1e-9) <= v <= 9 + 1e-9 else None


def parse_markup(teks, default=None):
    """'0.125', '0,125', '12,5' atau '12.5%' -> pecahan 0..1 (tanpa heuristik pemisah ribuan)."""
    s = str(teks or "").strip()
    persen = s.endswith("%")
    try:
        v = float(s.rstrip("%").strip().replace(",", "."))
    except ValueError:
        return default
    if persen or 1 < v <= 100:
        v /= 100
    return v if 0 <= v <= 1 else default


def tgl_form(teks):
    try:
        return datetime.strptime(teks, "%Y-%m-%d").date() if teks else None
    except ValueError:
        return None


def parse_kedaluwarsa(teks):
    """'8/2028' atau '9/28' -> tanggal akhir bulan; None bila tidak terbaca."""
    m = re.match(r"^\s*(\d{1,2})\s*/\s*(\d{2}|\d{4})\s*$", teks or "")
    if not m:
        return None
    bln, thn = int(m.group(1)), int(m.group(2))
    thn += 2000 if thn < 100 else 0
    if not 1 <= bln <= 12:
        return None
    return date(thn, bln, calendar.monthrange(thn, bln)[1])


# ==========================================================================
# CSRF, sesi, hak akses
# ==========================================================================
def csrf_token() -> str:
    if "_csrf" not in session:
        session["_csrf"] = secrets.token_hex(16)
    return session["_csrf"]


def next_aman(n):
    return n if n and n.startswith("/") and not n.startswith("//") else None


@app.before_request
def _muat_pengguna_dan_csrf():
    g.user = None
    uid = session.get("user_id")
    if uid:
        u = db.session.get(M.User, uid)
        if u and u.aktif:
            g.user = u
        else:
            session.pop("user_id", None)
    if request.method in ("POST", "PUT", "PATCH", "DELETE"):
        kirim = request.form.get("_csrf") or request.headers.get("X-CSRF-Token") or ""
        if not secrets.compare_digest(kirim, session.get("_csrf", "")):
            abort(400, "Token keamanan tidak valid atau kedaluwarsa. Muat ulang halaman lalu coba lagi.")


def login_required(f):
    @wraps(f)
    def w(*a, **k):
        if g.user is None:
            nxt = request.full_path.rstrip("?") if request.method == "GET" else None
            return redirect(url_for("login", next=nxt) if nxt else url_for("login"))
        return f(*a, **k)
    return w


def admin_required(f):
    @wraps(f)
    @login_required
    def w(*a, **k):
        if not g.user.is_admin:
            abort(403, "Fitur ini hanya untuk Administrator. Akun Owner bersifat hanya-baca.")
        return f(*a, **k)
    return w


# ==========================================================================
# Periode aktif & perhitungan
# ==========================================================================
def periode_aktif() -> M.Periode:
    if "periode" in g:
        return g.periode
    pid = session.get("periode_id")
    p = db.session.get(M.Periode, pid) if pid else None
    if p is None:
        p = M.Periode.query.order_by(M.Periode.id).first()
        if p is not None:
            session["periode_id"] = p.id
    g.periode = p
    return p


def periode_tampil() -> M.Periode:
    """Periode yang ditampilkan dashboard: ?periode=<id> (hanya-lihat, sesi TIDAK berubah)
    atau periode aktif bila parameter kosong / tidak dikenal."""
    pid = request.args.get("periode", type=int)
    if pid:
        p = db.session.get(M.Periode, pid)
        if p is not None:
            return p
    return periode_aktif()


def _periode_dari(pid) -> M.Periode:
    """Periode untuk endpoint API: kosong = periode aktif; id tidak valid = 400; tidak ada = 404."""
    if pid in (None, ""):
        return periode_aktif()
    try:
        pid = int(pid)
    except (TypeError, ValueError):
        abort(400, "Parameter periode tidak valid.")
    p = db.session.get(M.Periode, pid)
    if p is None:
        abort(404, "Periode tidak ditemukan.")
    return p


def _tanpa_param_periode(nxt):
    """Buang ?periode= dari tautan 'next' agar memilih periode aktif tidak tertimpa mode hanya-lihat."""
    if not nxt:
        return nxt
    b = urlsplit(nxt)
    q = [(k, v) for k, v in parse_qsl(b.query, keep_blank_values=True) if k != "periode"]
    return urlunsplit(("", "", b.path, urlencode(q), b.fragment))


def hitung_live(p: M.Periode):
    """(hasil, galat) AHP -> SAW -> Ranking dari data periode saat ini (di-cache per request)."""
    cache = g.setdefault("_hasil", {})
    if p.id in cache:
        return cache[p.id]
    try:
        obat = [o.ke_dict_engine() for o in M.obat_periode(p.id)]
        kr = [k.ke_dict() for k in M.kriteria_periode(p.id)]
        hasil = eng.jalankan_spk(obat, kr, M.perbandingan_periode(p.id))
        out = (hasil, None)
    except ValueError as e:
        out = (None, str(e))
    cache[p.id] = out
    return out


def info_insight(p: M.Periode) -> dict:
    """Data operasional per obat untuk catatan 'perhatian' pada insight (stok, margin, kedaluwarsa)."""
    hari_ini = date.today()
    info = {}
    for o in M.obat_periode(p.id):
        d = parse_kedaluwarsa(o.tgl_kedaluwarsa)
        info[o.id] = {"sisa_stok": o.sisa_stok, "untung_unit": o.untung_unit,
                      "kedaluwarsa_hari": (d - hari_ini).days if d else None}
    return info


def insight_periode(p: M.Periode, hasil: dict) -> list:
    """Kesimpulan tertulis per peringkat (urut peringkat) untuk periode p."""
    return eng.insight_peringkat(hasil, info_insight(p))


def ringkasan_insight(p: M.Periode, hasil: dict) -> dict:
    """Insight tingkat periode: ringkasan tertulis, temuan penting, dan saran tindakan."""
    return eng.insight_periode(hasil, info_insight(p), p.nama)


def ahp_cepat(p: M.Periode):
    """Hanya AHP (tidak butuh data obat) - untuk pill CR di topbar."""
    if "_ahp" in g and g._ahp[0] == p.id:
        return g._ahp[1]
    kr = M.kriteria_periode(p.id)
    try:
        r = eng.ahp_hitung([k.kode for k in kr], M.perbandingan_periode(p.id),
                           {k.kode: k.nama for k in kr})
    except ValueError:
        r = None
    g._ahp = (p.id, r)
    return r


def proses_hitung(p: M.Periode, pemicu: str) -> bool:
    """Persist ulang hasil setelah ada perubahan data; beri flash bila gagal."""
    try:
        M.hitung_ulang_periode(p, pemicu=pemicu)
        g.pop("_hasil", None)
        return True
    except ValueError as e:
        db.session.commit()
        g.pop("_hasil", None)
        flash(f"Data tersimpan, namun perhitungan belum dapat dijalankan: {e}", "warning")
        return False


def baris_tabel(hasil: dict) -> list[dict]:
    """Baris per alternatif dalam urutan data asli (untuk tabel Matriks/SAW)."""
    saw, rk = hasil["saw"], {r["id"]: r for r in hasil["ranking"]}
    out = []
    for i, alt in enumerate(hasil["alternatif"]):
        out.append({**alt, "x": hasil["X"][i], "r": saw["r"][i], "terbobot": saw["terbobot"][i],
                    "skor": saw["skor"][i], "peringkat": saw["peringkat"][i],
                    "kategori": rk[alt["id"]]["kategori"]})
    return out


def render(tpl, judul, sub="", crumbs=None, **ctx):
    return render_template(tpl, halaman={"judul": judul, "subjudul": sub,
                                         "crumbs": crumbs or [("Beranda", url_for("dashboard")), (judul, None)]},
                           **ctx)


@app.context_processor
def _konteks_global():
    ctx = {"nama_apotek": NAMA_APOTEK, "subjudul_apotek": SUBJUDUL_APOTEK,
           "csrf_token": csrf_token, "SUMBER_LABEL": M.SUMBER_LABEL, "CR_LIMIT": eng.CR_LIMIT,
           "user": g.get("user"), "menu": [], "periode_aktif": None, "daftar_periode": [], "cr_info": None}
    if g.get("user"):
        ctx["menu"] = [{"endpoint": e, "label": l, "ikon": i, "url": url_for(e),
                        "aktif": request.endpoint == e}
                       for e, l, i, adm in MENU if not adm or g.user.is_admin]
        p = periode_aktif()
        ctx["periode_aktif"] = p
        ctx["daftar_periode"] = M.Periode.query.order_by(M.Periode.id).all()
        if p is not None:
            a = ahp_cepat(p)
            if a:
                ctx["cr_info"] = {"cr": a["cr"], "konsisten": a["konsisten"],
                                  "label": "KONSISTEN" if a["konsisten"] else "TIDAK KONSISTEN"}
    return ctx


# ==========================================================================
# Auth
# ==========================================================================
@app.route("/")
def index():
    return redirect(url_for("dashboard" if g.user else "login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if g.user:
        return redirect(url_for("dashboard"))
    nxt = next_aman(request.values.get("next"))
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        u = M.User.query.filter_by(username=username).first()
        if u and u.aktif and u.check_password(password):
            session.clear()
            session.permanent = True
            session["user_id"] = u.id
            csrf_token()
            return redirect(nxt or url_for("dashboard"))
        flash("Username atau password salah.", "error")
    return render_template("login.html", next=nxt, username=request.form.get("username", ""))


@app.route("/logout", methods=["GET", "POST"])
def logout():
    if request.method == "POST":
        session.clear()
        flash("Anda telah keluar.", "success")
        return redirect(url_for("login"))
    return redirect(url_for("dashboard" if g.user else "login"))


# ==========================================================================
# Dashboard
# ==========================================================================
def _data_analisis(p: M.Periode, hasil: dict) -> dict:
    """Konteks awal untuk skrip Drill Down & What-If (dibaca dari <script type=application/json>)."""
    kodes, saw = hasil["kodes"], hasil["saw"]
    return {
        "periode_id": p.id, "periode_nama": p.nama, "kodes": kodes,
        "kriteria": [{"kode": k["kode"], "nama": k["nama"], "tipe": k["tipe"],
                      "bobot_persen": saw["bobot"][j] * 100} for j, k in enumerate(hasil["kriteria"])],
        "preset": eng.preset_bobot(hasil),
        "obat": [{"id": alt["id"], "nama": alt["nama"], "peringkat": saw["peringkat"][i],
                  "nilai": {kd: hasil["X"][i][j] for j, kd in enumerate(kodes)}}
                 for i, alt in enumerate(hasil["alternatif"])],
        "maks_ubah": eng.MAKS_UBAH_NILAI,
        "toleransi_total": eng.TOL_TOTAL_BOBOT * 100,
    }


@app.route("/dashboard")
@login_required
def dashboard():
    p = periode_tampil()
    hasil, galat = hitung_live(p)
    obat = M.obat_periode(p.id)
    per_sumber = {s: sum(1 for o in obat if o.sumber == s) for s in M.SUMBER_LABEL}
    hari_ini = date.today()
    batas = hari_ini + timedelta(days=180)
    kedaluwarsa = []
    for o in obat:
        d = parse_kedaluwarsa(o.tgl_kedaluwarsa)
        if d and d <= batas:
            kedaluwarsa.append({"nama": o.nama, "tgl": o.tgl_kedaluwarsa, "sisa_hari": (d - hari_ini).days,
                                "lewat": d < hari_ini})
    kedaluwarsa.sort(key=lambda r: r["sisa_hari"])
    stat = {"jumlah_obat": len(obat), "per_sumber": per_sumber,
            "omset_tahun": sum(o.omset_tahun or 0 for o in obat),
            "laba_tahun": sum(o.laba_tahun for o in obat),
            "jumlah_kriteria": len(M.kriteria_periode(p.id)),
            "stok_menipis": sum(1 for o in obat if (o.sisa_stok or 0) <= 0)}
    ev = eng.evaluasi_peringkat(hasil, 5) if hasil else None
    chart = analisis = None
    if hasil:
        chart = {"bobot": {"label": hasil["kodes"], "nilai": hasil["ahp"]["bobot"]},
                 "top": {"label": [r["nama"] for r in hasil["ranking"][:10]],
                         "nilai": [r["skor"] for r in hasil["ranking"][:10]],
                         "kunci": [r["id"] for r in hasil["ranking"][:10]]},
                 "kategori": ev["per_kategori"]}
        analisis = _data_analisis(p, hasil)
    aktif = periode_aktif()
    return render("dashboard.html", "Dashboard", f"Ringkasan periode {p.nama}", crumbs=[("Beranda", None)],
                  hasil=hasil, galat=galat, stat=stat, evaluasi=ev, chart=chart, analisis=analisis,
                  insight_ringkas=ringkasan_insight(p, hasil) if hasil else None,
                  periode_lihat=p, lihat_lain=(p.id != aktif.id),
                  kedaluwarsa=kedaluwarsa[:8], riwayat=p.riwayat_upload[:5])


# ==========================================================================
# Dashboard - Drill Down (hanya-baca) & What-If Analysis (eksploratif, tidak menyimpan)
# ==========================================================================
KPI_DRILL = {  # kunci -> (judul, subjudul, label metrik, tipe metrik)
    "obat": ("Jumlah obat", "Seluruh obat pada periode ini beserta asal datanya.", "Asal data", "teks"),
    "omset": ("Estimasi omset/tahun", "Keluar/tahun × harga jual; diurutkan dari kontribusi terbesar.",
              "Omset/tahun", "rp"),
    "laba": ("Estimasi laba/tahun", "Untung/unit × keluar/tahun; diurutkan dari kontribusi terbesar.",
             "Laba/tahun", "rp"),
    "stok": ("Stok habis / minus", "Obat dengan sisa stok ≤ 0 (order/tahun − keluar/tahun).",
             "Sisa stok", "angka"),
}


def _angka_json(v):
    """Angka dari JSON: int/float (bukan bool) atau teks format Indonesia/Inggris; None bila tidak valid."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        try:
            x = float(v)
        except OverflowError:
            return None
        return x if math.isfinite(x) else None
    if isinstance(v, str):
        return parse_angka(v)
    return None


def _drill_kpi(p: M.Periode, hasil, kunci: str) -> dict:
    if kunci not in KPI_DRILL:
        abort(400, "Kartu ringkasan tidak dikenal.")
    judul, sub, label_metrik, tipe = KPI_DRILL[kunci]
    obat = M.obat_periode(p.id)
    rk = {r["id"]: r for r in hasil["ranking"]} if hasil else {}

    def metrik(o):
        return {"obat": None, "omset": o.omset_tahun or 0, "laba": o.laba_tahun,
                "stok": o.sisa_stok or 0}[kunci]

    daftar = [o for o in obat if kunci != "stok" or (o.sisa_stok or 0) <= 0]
    if kunci in ("omset", "laba"):
        daftar.sort(key=lambda o: -(metrik(o) or 0))
    elif kunci == "stok":
        daftar.sort(key=lambda o: (o.sisa_stok or 0))
    total = sum(metrik(o) or 0 for o in daftar) if kunci in ("omset", "laba") else None
    baris = []
    for o in daftar:
        r = rk.get(o.id)
        m = metrik(o)
        baris.append({"id": o.id, "no": o.no, "nama": o.nama, "satuan": o.satuan, "metrik": m,
                      "metrik_teks": o.sumber_label if kunci == "obat" else None,
                      "porsi": (m / total) if (total and m is not None) else None,
                      "peringkat": r["peringkat"] if r else None, "skor": r["skor"] if r else None,
                      "kategori": r["kategori"] if r else None})
    ringkas = []
    if kunci == "obat":
        ringkas = [{"label": lbl, "jumlah": sum(1 for o in obat if o.sumber == k)}
                   for k, lbl in M.SUMBER_LABEL.items()]
    return {"jenis": "kpi", "kunci": kunci, "judul": judul, "sub": sub, "metrik_label": label_metrik,
            "metrik_tipe": tipe, "total": total, "jumlah": len(baris), "ringkas": ringkas, "obat": baris,
            "ada_peringkat": bool(hasil)}


def _drill_obat(p: M.Periode, hasil, galat, oid) -> dict:
    try:
        oid = int(oid)
    except (TypeError, ValueError):
        abort(400, "ID obat tidak valid.")
    o = M.Obat.query.filter_by(id=oid, periode_id=p.id).first()
    if o is None:
        abort(404, "Obat tidak ditemukan pada periode ini.")
    skor = None
    if hasil:
        try:
            skor = eng.rincian_skor_obat(hasil, o.id)
        except KeyError:
            skor = None

    atribut = [
        {"label": "Harga beli", "nilai": o.harga_beli, "tipe": "rp"},
        {"label": "Harga jual (markup %s%%)" % _angka_id((p.markup or 0) * 100, 1), "nilai": o.harga_jual, "tipe": "rp"},
        {"label": "Harga jual digenapkan", "nilai": o.harga_jual_genap, "tipe": "rp"},
        {"label": "Untung per unit", "nilai": o.untung_unit, "tipe": "rp"},
        {"label": "Order per bulan", "nilai": o.order_bulan, "tipe": "angka"},
        {"label": "Keluar per bulan", "nilai": o.keluar_bulan, "tipe": "angka"},
        {"label": "Order per tahun", "nilai": o.order_tahun, "tipe": "angka"},
        {"label": "Keluar per tahun", "nilai": o.keluar_tahun, "tipe": "angka"},
        {"label": "Sisa stok (order − keluar)", "nilai": o.sisa_stok, "tipe": "angka"},
        {"label": "Omset per tahun", "nilai": o.omset_tahun, "tipe": "rp"},
        {"label": "Laba per tahun", "nilai": o.laba_tahun, "tipe": "rp"},
        {"label": "Kedaluwarsa", "nilai": o.tgl_kedaluwarsa or "-", "tipe": "teks"},
    ]

    catatan = []

    def tambah(tingkat, teks):
        catatan.append({"tingkat": tingkat, "teks": teks})

    if (o.harga_beli or 0) <= 0:
        tambah("warn", "Harga beli ≤ 0: kriteria bertipe Cost memakai aturan khusus (r = 1).")
    sisa = o.sisa_stok or 0
    if sisa < 0:
        tambah("warn", f"Keluar/tahun melebihi order/tahun (sisa stok {_angka_id(sisa)}). "
                       "Periksa data order atau pertimbangkan restock.")
    elif sisa == 0:
        tambah("warn", "Sisa stok 0: stok habis, pertimbangkan restock.")
    if o.untung_unit < 0:
        tambah("bad", "Keuntungan per unit negatif setelah pembulatan harga jual.")
    d_exp = parse_kedaluwarsa(o.tgl_kedaluwarsa)
    if d_exp:
        sisa_hari = (d_exp - date.today()).days
        if sisa_hari < 0:
            tambah("bad", f"Sudah kedaluwarsa {_angka_id(-sisa_hari)} hari lalu ({o.tgl_kedaluwarsa}).")
        elif sisa_hari <= 90:
            tambah("warn", f"Kedaluwarsa {_angka_id(sisa_hari)} hari lagi ({o.tgl_kedaluwarsa}).")
        elif sisa_hari <= 180:
            tambah("info", f"Mendekati kedaluwarsa: {_angka_id(sisa_hari)} hari lagi ({o.tgl_kedaluwarsa}).")
    elif o.tgl_kedaluwarsa:
        tambah("info", f"Format tanggal kedaluwarsa '{o.tgl_kedaluwarsa}' tidak terbaca (gunakan bulan/tahun, mis. 8/2028).")
    if o.sumber == M.SUMBER_SIMULASI:
        tambah("info", "Data uji coba (Data Simulasi); tetap ikut dihitung dalam peringkat periode ini.")
    elif o.sumber == M.SUMBER_TAMBAHAN:
        tambah("info", "Data tambahan di luar data dasar periode ini.")
    if skor:
        tambah("info", f"Faktor terkuat {skor['faktor_kuat']}, faktor terlemah {skor['faktor_lemah']}.")
    if not catatan:
        tambah("ok", "Tidak ada catatan khusus pada data obat ini.")

    asal = {"sumber": o.sumber, "sumber_label": o.sumber_label, "dibuat_pada": f_tgl(o.dibuat_pada), "upload": None}
    if o.upload:
        u = o.upload
        asal["upload"] = {"id": u.id, "nama_file": u.nama_file, "mode_label": M.SUMBER_LABEL.get(u.mode, u.mode),
                          "diunggah_oleh": u.diunggah_oleh, "diunggah_pada": f_tgl(u.diunggah_pada),
                          "status": u.status}
    periode_lain = []
    kembar = (M.Obat.query.filter(db.func.lower(M.Obat.nama) == (o.nama or "").lower())
              .order_by(M.Obat.periode_id, M.Obat.id).all())
    for k in kembar:
        if k.id == o.id and skor:
            periode_lain.append({"periode_id": p.id, "periode": p.nama, "peringkat": skor["peringkat"],
                                 "total": skor["total"], "skor": skor["skor"], "kategori": skor["kategori"],
                                 "ini": True})
        elif k.hasil_saw:
            periode_lain.append({"periode_id": k.periode_id, "periode": k.periode.nama,
                                 "peringkat": k.hasil_saw.peringkat,
                                 "total": M.HasilSAW.query.filter_by(periode_id=k.periode_id).count(),
                                 "skor": k.hasil_saw.skor, "kategori": k.hasil_saw.kategori, "ini": k.id == o.id})
    return {"jenis": "obat", "id": o.id, "no": o.no, "nama": o.nama, "satuan": o.satuan,
            "sumber": o.sumber, "sumber_label": o.sumber_label, "skor": skor,
            "insight": next((i for i in insight_periode(p, hasil) if i["id"] == o.id), None) if hasil else None,
            "galat_skor": None if skor else (galat or "Perhitungan skor belum tersedia."),
            "atribut": atribut, "catatan": catatan, "riwayat": {"asal": asal, "periode": periode_lain}}


@app.route("/api/dashboard/drill")
@login_required
def api_dashboard_drill():
    """GET ?jenis=kpi|kategori|kriteria|obat &kunci=... [&periode=<id>] - semua hanya-baca."""
    p = _periode_dari(request.args.get("periode"))
    jenis, kunci = request.args.get("jenis", ""), request.args.get("kunci", "")
    hasil, galat = hitung_live(p)
    if jenis == "kpi":
        data = _drill_kpi(p, hasil, kunci)
    elif jenis == "obat":
        data = _drill_obat(p, hasil, galat, kunci)
    elif jenis in ("kategori", "kriteria"):
        if not hasil:
            return jsonify({"error": galat or "Perhitungan periode ini belum tersedia."}), 400
        try:
            if jenis == "kategori":
                data = {"jenis": "kategori", "judul": kunci, **eng.rincian_kategori(hasil, kunci)}
            else:
                d = eng.rincian_kriteria(hasil, kunci)
                data = {"jenis": "kriteria", "judul": f"{d['kode']} · {d['nama']}", **d}
        except KeyError:
            abort(404, "Kategori atau kriteria tidak ditemukan pada periode ini.")
    else:
        abort(400, "Jenis drill down tidak dikenal.")
    data["periode"] = {"id": p.id, "nama": p.nama}
    return jsonify(data)


@app.route("/api/dashboard/whatif", methods=["POST"])
@login_required
def api_dashboard_whatif():
    """
    Simulasi What-If; TIDAK menulis ke database (boleh dipakai Admin maupun Owner).
    Body JSON: {"periode": id?, "normalisasi": true,
                "bobot": {"C1": 30, ...}            # persen; kriteria yang tidak ada = bobot aktual
                "ubah": [{"obat_id": 12, "kode": "C2", "mode": "persen"|"nilai", "nilai": 10}]}
    """
    body = request.get_json(silent=True)
    if not isinstance(body, dict):
        body = {}
    p = _periode_dari(body.get("periode"))
    hasil, galat = hitung_live(p)
    if not hasil:
        return jsonify({"error": galat or "Perhitungan periode ini belum tersedia."}), 400
    kodes, dasar = hasil["kodes"], hasil["saw"]["bobot"]

    bobot_in = body.get("bobot")
    if bobot_in is None:
        bobot = list(dasar)
    elif isinstance(bobot_in, dict):
        bobot = []
        for k, w0 in zip(kodes, dasar):
            if k not in bobot_in:
                bobot.append(w0)
                continue
            v = _angka_json(bobot_in[k])
            if v is None or v < 0:
                return jsonify({"error": f"Bobot {k} tidak valid (harus angka ≥ 0)."}), 400
            bobot.append(v / 100)
    else:
        return jsonify({"error": "Format bobot tidak valid."}), 400

    ubah_in = body.get("ubah") or []
    if not isinstance(ubah_in, list):
        return jsonify({"error": "Format perubahan nilai tidak valid."}), 400
    if len(ubah_in) > eng.MAKS_UBAH_NILAI:
        return jsonify({"error": f"Maksimal {eng.MAKS_UBAH_NILAI} perubahan nilai obat per simulasi."}), 400
    ubah = []
    for u in ubah_in:
        if not isinstance(u, dict):
            return jsonify({"error": "Format perubahan nilai tidak valid."}), 400
        oid = u.get("obat_id")
        if isinstance(oid, bool) or not isinstance(oid, (int, str)):
            return jsonify({"error": "ID obat pada perubahan nilai tidak valid."}), 400
        try:
            oid = int(oid)
        except ValueError:
            return jsonify({"error": "ID obat pada perubahan nilai tidak valid."}), 400
        v = _angka_json(u.get("nilai"))
        if v is None:
            return jsonify({"error": "Nilai perubahan harus berupa angka."}), 400
        ubah.append({"obat_id": oid, "kode": u.get("kode"), "mode": u.get("mode"), "nilai": v})

    try:
        sim = eng.simulasi_whatif(hasil, bobot, ubah, normalisasi=body.get("normalisasi", True) is not False)
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    sim["periode"] = {"id": p.id, "nama": p.nama}
    return jsonify(sim)


# ==========================================================================
# Periode
# ==========================================================================
def _salin_konfigurasi(sumber: M.Periode, tujuan: M.Periode, salin_obat: bool):
    for k in M.kriteria_periode(sumber.id):
        db.session.add(M.Kriteria(periode_id=tujuan.id, urutan=k.urutan, kode=k.kode, nama=k.nama,
                                  sumber=k.sumber, tipe=k.tipe, atribut=k.atribut, alasan=k.alasan))
    for pb in sumber.perbandingan:
        db.session.add(M.PerbandinganAHP(periode_id=tujuan.id, urutan=pb.urutan, kode_a=pb.kode_a,
                                         kode_b=pb.kode_b, nilai=pb.nilai, alasan=pb.alasan))
    if salin_obat:
        for o in M.obat_periode(sumber.id):
            db.session.add(M.Obat(periode_id=tujuan.id, no=o.no, nama=o.nama, satuan=o.satuan,
                                  harga_beli=o.harga_beli, order_bulan=o.order_bulan,
                                  keluar_bulan=o.keluar_bulan, tgl_kedaluwarsa=o.tgl_kedaluwarsa,
                                  sumber=o.sumber))


@app.route("/periode")
@login_required
def periode():
    daftar = M.Periode.query.order_by(M.Periode.id).all()
    ringkas = []
    for p in daftar:
        ringkas.append({"p": p, "jumlah_obat": p.jumlah_obat,
                        "dasar": sum(1 for o in p.obat if o.sumber == M.SUMBER_DASAR),
                        "tambahan": sum(1 for o in p.obat if o.sumber == M.SUMBER_TAMBAHAN),
                        "simulasi": sum(1 for o in p.obat if o.sumber == M.SUMBER_SIMULASI),
                        "cr": p.hasil.cr if p.hasil else None,
                        "konsisten": p.hasil.konsisten if p.hasil else None,
                        "dihitung": p.hasil.dihitung_pada if p.hasil else None,
                        "aktif": p.id == periode_aktif().id})
    return render("periode.html", "Periode", "Kelola periode data & perhitungan", ringkas=ringkas)


@app.route("/periode/aktif", methods=["POST"])
@login_required
def periode_pilih():
    p = db.session.get(M.Periode, request.form.get("periode_id", type=int) or 0)
    if p is None:
        flash("Periode tidak ditemukan.", "error")
    else:
        session["periode_id"] = p.id
    return redirect(_tanpa_param_periode(next_aman(request.form.get("next"))) or url_for("dashboard"))


@app.route("/periode/tambah", methods=["POST"])
@admin_required
def periode_tambah():
    nama = request.form.get("nama", "").strip()
    if not nama:
        flash("Nama periode wajib diisi.", "error")
        return redirect(url_for("periode"))
    if M.Periode.query.filter(db.func.lower(M.Periode.nama) == nama.lower()).first():
        flash(f"Periode '{nama}' sudah ada.", "error")
        return redirect(url_for("periode"))
    mk = parse_markup(request.form.get("markup"), eng.DEFAULT_MARKUP)
    p = M.Periode(nama=nama, keterangan=request.form.get("keterangan", "").strip(), markup=mk,
                  tanggal_mulai=tgl_form(request.form.get("tanggal_mulai")),
                  tanggal_selesai=tgl_form(request.form.get("tanggal_selesai")))
    db.session.add(p)
    db.session.commit()
    sumber = db.session.get(M.Periode, request.form.get("salin_dari", type=int) or 0)
    if sumber:
        _salin_konfigurasi(sumber, p, bool(request.form.get("salin_obat")))
        db.session.commit()
        if p.obat:
            proses_hitung(p, "salin-periode")
    else:
        M.seed_konfigurasi_periode(p)
    session["periode_id"] = p.id
    flash(f"Periode '{nama}' dibuat dan dijadikan periode aktif.", "success")
    return redirect(url_for("periode"))


@app.route("/periode/<int:pid>/edit", methods=["POST"])
@admin_required
def periode_edit(pid):
    p = db.session.get(M.Periode, pid) or abort(404)
    nama = request.form.get("nama", "").strip()
    dup = M.Periode.query.filter(db.func.lower(M.Periode.nama) == nama.lower(), M.Periode.id != pid).first()
    if not nama or dup:
        flash("Nama periode kosong atau sudah dipakai.", "error")
        return redirect(url_for("periode"))
    mk_lama = p.markup
    p.nama = nama
    p.keterangan = request.form.get("keterangan", "").strip()
    p.tanggal_mulai = tgl_form(request.form.get("tanggal_mulai"))
    p.tanggal_selesai = tgl_form(request.form.get("tanggal_selesai"))
    p.markup = parse_markup(request.form.get("markup"), p.markup)
    db.session.commit()
    if abs(p.markup - mk_lama) > 1e-12 and p.obat:
        proses_hitung(p, "ubah-markup")
        flash(f"Markup berubah menjadi {p.markup:g}; harga jual & peringkat dihitung ulang.", "success")
    else:
        flash("Periode diperbarui.", "success")
    return redirect(url_for("periode"))


@app.route("/periode/<int:pid>/hapus", methods=["POST"])
@admin_required
def periode_hapus(pid):
    p = db.session.get(M.Periode, pid) or abort(404)
    if M.Periode.query.count() <= 1:
        flash("Periode terakhir tidak dapat dihapus.", "error")
        return redirect(url_for("periode"))
    nama = p.nama
    db.session.delete(p)
    db.session.commit()
    if session.get("periode_id") == pid:
        session.pop("periode_id", None)
    flash(f"Periode '{nama}' beserta seluruh datanya dihapus.", "success")
    return redirect(url_for("periode"))


@app.route("/periode/<int:pid>/hitung-ulang", methods=["POST"])
@admin_required
def periode_hitung_ulang(pid):
    p = db.session.get(M.Periode, pid) or abort(404)
    if proses_hitung(p, "manual"):
        flash(f"Perhitungan periode '{p.nama}' dijalankan ulang.", "success")
    return redirect(request.referrer or url_for("periode"))


# ==========================================================================
# Data obat & upload
# ==========================================================================
def _baca_form_obat(form):
    err = []
    nama = form.get("nama", "").strip()
    if not nama:
        err.append("Nama obat wajib diisi.")
    nilai = {}
    for f, lbl in (("harga_beli", "Harga beli"), ("order_bulan", "Order/bulan"), ("keluar_bulan", "Keluar/bulan")):
        v = parse_angka(form.get(f))
        if v is None or v < 0:
            err.append(f"{lbl} harus berupa angka ≥ 0.")
        nilai[f] = v
    sumber = form.get("sumber", M.SUMBER_TAMBAHAN)
    if sumber not in M.SUMBER_LABEL:
        err.append("Jenis data tidak valid.")
    return {"nama": nama, "satuan": form.get("satuan", "").strip(), "sumber": sumber,
            "tgl_kedaluwarsa": form.get("tgl_kedaluwarsa", "").strip(), **nilai}, err


@app.route("/data-obat")
@login_required
def data_obat():
    p = periode_aktif()
    q = request.args.get("q", "").strip()
    sumber = request.args.get("sumber", "")
    daftar = M.obat_periode(p.id)
    tampil = [o for o in daftar
              if (not q or q.lower() in o.nama.lower()) and (not sumber or o.sumber == sumber)]
    peringkat = {h.obat_id: (h.peringkat, h.kategori) for h in M.HasilSAW.query.filter_by(periode_id=p.id)}
    return render("data_obat.html", "Data Obat", f"Stok obat periode {p.nama}", obat=tampil,
                  total=len(daftar), q=q, sumber=sumber, peringkat=peringkat,
                  riwayat=p.riwayat_upload[:20], markup=p.markup,
                  jumlah_sumber={s: sum(1 for o in daftar if o.sumber == s) for s in M.SUMBER_LABEL})


@app.route("/data-obat/tambah", methods=["POST"])
@admin_required
def obat_tambah():
    p = db.session.get(M.Periode, request.form.get("periode_id", type=int) or 0) or periode_aktif()
    data, err = _baca_form_obat(request.form)
    if err:
        flash(" ".join(err), "error")
        return redirect(url_for("data_obat"))
    maks = db.session.query(db.func.max(M.Obat.no)).filter_by(periode_id=p.id).scalar() or 0
    o = M.Obat(periode_id=p.id, no=maks + 1, **data)
    o.hitung_ulang(p.markup)
    db.session.add(o)
    db.session.commit()
    if proses_hitung(p, "tambah-obat"):
        flash(f"Obat '{o.nama}' ditambahkan; peringkat dihitung ulang.", "success")
    return redirect(url_for("data_obat"))


@app.route("/data-obat/<int:oid>/edit", methods=["POST"])
@admin_required
def obat_edit(oid):
    o = db.session.get(M.Obat, oid) or abort(404)
    data, err = _baca_form_obat(request.form)
    if err:
        flash(" ".join(err), "error")
        return redirect(url_for("data_obat"))
    for k, v in data.items():
        setattr(o, k, v)
    o.hitung_ulang(o.periode.markup)
    db.session.commit()
    if proses_hitung(o.periode, "edit-obat"):
        flash(f"Obat '{o.nama}' diperbarui; peringkat dihitung ulang.", "success")
    return redirect(url_for("data_obat"))


@app.route("/data-obat/<int:oid>/hapus", methods=["POST"])
@admin_required
def obat_hapus(oid):
    o = db.session.get(M.Obat, oid) or abort(404)
    p, nama = o.periode, o.nama
    db.session.delete(o)
    db.session.commit()
    if p.obat:
        if proses_hitung(p, "hapus-obat"):
            flash(f"Obat '{nama}' dihapus; peringkat dihitung ulang.", "success")
    else:
        M.HasilSAW.query.filter_by(periode_id=p.id).delete()
        db.session.commit()
        flash(f"Obat '{nama}' dihapus. Periode ini sekarang tidak memiliki data obat.", "success")
    return redirect(url_for("data_obat"))


@app.route("/upload-excel", methods=["POST"])
@admin_required
def upload_excel():
    p = db.session.get(M.Periode, request.form.get("periode_id", type=int) or 0) or periode_aktif()
    mode = request.form.get("mode", M.SUMBER_DASAR)
    f = request.files.get("file")
    if mode not in M.SUMBER_LABEL:
        flash("Jenis data upload tidak valid.", "error")
    elif not f or not f.filename:
        flash("Pilih file .xlsx terlebih dahulu.", "error")
    elif not f.filename.lower().endswith(".xlsx"):
        flash("Format file harus .xlsx.", "error")
    else:
        data = f.read()
        tersimpan = X.simpan_bytes(data, f.filename, UPLOAD_DIR)
        rw = X.terapkan_upload(p, X.baca_excel(data, p.markup), mode, f.filename, tersimpan,
                               user=g.user.nama_lengkap)
        session["periode_id"] = p.id
        g.pop("_hasil", None)
        if rw.status == "Gagal":
            flash("Upload gagal: " + " ".join(rw.ringkasan.get("errors", [])[:3]), "error")
        else:
            ringkas = f"{rw.jumlah_valid} baris obat diimpor ke periode '{p.nama}' ({M.SUMBER_LABEL[mode]})"
            if rw.cr is not None:
                ringkas += f"; CR = {rw.cr:.4f} ({'konsisten' if rw.konsisten else 'TIDAK konsisten'})"
            if rw.jumlah_dilewati:
                ringkas += f"; {rw.jumlah_dilewati} baris dilewati"
            flash(ringkas + ".", "success" if rw.status == "Berhasil" else "warning")
    return redirect(url_for("data_obat"))


@app.route("/upload/<int:rid>/ringkasan")
@login_required
def upload_ringkasan(rid):
    rw = db.session.get(M.RiwayatUpload, rid) or abort(404)
    return jsonify({"id": rw.id, "nama_file": rw.nama_file, "mode": M.SUMBER_LABEL.get(rw.mode, rw.mode),
                    "periode": rw.periode.nama, "status": rw.status, "markup": rw.markup,
                    "jumlah_baris": rw.jumlah_baris, "jumlah_valid": rw.jumlah_valid,
                    "jumlah_dilewati": rw.jumlah_dilewati, "cr": rw.cr, "konsisten": rw.konsisten,
                    "diunggah_oleh": rw.diunggah_oleh,
                    "diunggah_pada": rw.diunggah_pada.strftime("%d-%m-%Y %H:%M") if rw.diunggah_pada else "",
                    "ringkasan": rw.ringkasan})


@app.route("/upload/<int:rid>/hapus", methods=["POST"])
@admin_required
def upload_hapus(rid):
    """Batalkan upload: hapus obat hasil impor tsb + catatan riwayatnya."""
    rw = db.session.get(M.RiwayatUpload, rid) or abort(404)
    p = rw.periode
    M.HasilSAW.query.filter(M.HasilSAW.obat_id.in_(
        [o.id for o in M.Obat.query.filter_by(upload_id=rid)])).delete(synchronize_session=False)
    n = M.Obat.query.filter_by(upload_id=rid).delete()
    db.session.delete(rw)
    db.session.commit()
    if p.obat:
        proses_hitung(p, "hapus-upload")
    flash(f"Upload dibatalkan: {n} obat dihapus dari periode '{p.nama}'.", "success")
    return redirect(url_for("data_obat"))


@app.route("/download-template")
@login_required
def download_template():
    p = periode_aktif()
    if request.args.get("isi") == "data" and p.obat:
        obat = [{"no": o.no, "nama": o.nama, "satuan": o.satuan, "harga_beli": o.harga_beli,
                 "order_bulan": o.order_bulan, "keluar_bulan": o.keluar_bulan,
                 "tgl_kedaluwarsa": o.tgl_kedaluwarsa} for o in p.obat]
        kr = [k.ke_dict() for k in M.kriteria_periode(p.id)]
        pas = [(b.kode_a, b.kode_b, b.nilai, b.alasan) for b in p.perbandingan]
        buf = X.buat_template(obat, kr, pas, p.markup)
        nama = f"Data_{re.sub(r'[^A-Za-z0-9]+', '_', p.nama)}.xlsx"
    else:
        buf = X.buat_template()
        nama = "Template_SPK_Apotek_Nurani_Farma.xlsx"
    return send_file(buf, as_attachment=True, download_name=nama,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ==========================================================================
# Kriteria & AHP input
# ==========================================================================
@app.route("/kriteria")
@login_required
def kriteria():
    p = periode_aktif()
    kr = M.kriteria_periode(p.id)
    return render("kriteria.html", "Kriteria", f"Kriteria & penilaian AHP periode {p.nama}",
                  kriteria=kr, perbandingan=p.perbandingan, nama_kriteria={k.kode: k.nama for k in kr},
                  ahp=ahp_cepat(p), skala=eng.SAATY_SKALA, atribut_label=eng.ATRIBUT_LABEL,
                  validasi=eng.validasi_kriteria([k.ke_dict() for k in kr]))


@app.route("/kriteria/simpan", methods=["POST"])
@admin_required
def kriteria_simpan():
    p = periode_aktif()
    err = []
    for k in M.kriteria_periode(p.id):
        nama = request.form.get(f"nama_{k.id}", k.nama).strip()
        tipe = request.form.get(f"tipe_{k.id}", k.tipe).strip().capitalize()
        atribut = request.form.get(f"atribut_{k.id}", k.atribut)
        if not nama:
            err.append(f"Nama {k.kode} kosong.")
        if tipe not in (eng.TIPE_BENEFIT, eng.TIPE_COST):
            err.append(f"Tipe {k.kode} harus Benefit/Cost.")
        if atribut not in eng.ATRIBUT_LABEL:
            err.append(f"Atribut {k.kode} tidak dikenal.")
        if not err:
            k.nama, k.tipe, k.atribut = nama, tipe, atribut
            k.alasan = request.form.get(f"alasan_{k.id}", "").strip()
    for pb in p.perbandingan:
        v = parse_saaty(request.form.get(f"nilai_{pb.id}"))
        if v is None:
            err.append(f"Nilai {pb.kode_a} vs {pb.kode_b} harus 1/9 s.d. 9 (contoh 3 atau 1/3).")
        else:
            pb.nilai = v
            pb.alasan = request.form.get(f"alasanp_{pb.id}", "").strip()
    if err:
        db.session.rollback()
        flash(" ".join(err), "error")
        return redirect(url_for("kriteria"))
    db.session.commit()
    g.pop("_ahp", None)
    a = ahp_cepat(p)
    if p.obat:
        proses_hitung(p, "ubah-kriteria")
    if a and not a["konsisten"]:
        flash(f"Tersimpan, tetapi CR = {a['cr']:.4f} > {eng.CR_LIMIT}: penilaian TIDAK KONSISTEN, "
              "sebaiknya direvisi.", "warning")
    else:
        flash("Kriteria & penilaian AHP disimpan; bobot dan peringkat dihitung ulang.", "success")
    return redirect(url_for("kriteria"))


@app.route("/kriteria/reset", methods=["POST"])
@admin_required
def kriteria_reset():
    p = periode_aktif()
    M.seed_konfigurasi_periode(p, timpa=True)
    g.pop("_ahp", None)
    if p.obat:
        proses_hitung(p, "reset-kriteria")
    flash("Kriteria & penilaian AHP dikembalikan ke nilai bawaan (sesuai file acuan).", "success")
    return redirect(url_for("kriteria"))


# ==========================================================================
# Halaman perhitungan
# ==========================================================================
@app.route("/perhitungan-total")
@login_required
def perhitungan_total():
    p = periode_aktif()
    hasil, galat = hitung_live(p)
    return render("perhitungan_total.html", "Perhitungan Total", f"Alur lengkap AHP → SAW — {p.nama}",
                  hasil=hasil, galat=galat, baris=baris_tabel(hasil) if hasil else [])


@app.route("/perhitungan-ahp")
@login_required
def perhitungan_ahp():
    p = periode_aktif()
    kr = M.kriteria_periode(p.id)
    alasan = {(b.kode_a, b.kode_b): b.alasan for b in p.perbandingan}
    return render("perhitungan_ahp.html", "Perhitungan AHP", f"Bobot kriteria & uji konsistensi — {p.nama}",
                  ahp=ahp_cepat(p), kriteria=kr, alasan=alasan)


@app.route("/perhitungan-saw")
@login_required
def perhitungan_saw():
    p = periode_aktif()
    hasil, galat = hitung_live(p)
    return render("perhitungan_saw.html", "Perhitungan SAW", f"Normalisasi, bobot, dan skor preferensi — {p.nama}",
                  hasil=hasil, galat=galat, baris=baris_tabel(hasil) if hasil else [])


# ==========================================================================
# Perangkingan, evaluasi & simulasi sensitivitas
# ==========================================================================
def _bobot_simulasi(hasil, sumber):
    """Bobot simulasi (pecahan, total 1) dari parameter w_<kode> dalam persen; None bila tidak ada."""
    kodes, dasar = hasil["kodes"], hasil["saw"]["bobot"]
    if not any(f"w_{k}" in sumber for k in kodes):
        return None
    mentah = []
    for k, w0 in zip(kodes, dasar):
        v = parse_angka(sumber.get(f"w_{k}"))
        mentah.append(max(0.0, v) / 100 if v is not None else w0)
    return eng.normalisasi_bobot(mentah)


@app.route("/perangkingan")
@login_required
def perangkingan():
    p = periode_aktif()
    hasil, galat = hitung_live(p)
    ctx = {"hasil": hasil, "galat": galat, "evaluasi": None, "sim": None, "sapuan": None, "chart": None}
    if hasil:
        n = max(1, min(request.args.get("n", 5, type=int), 10))
        kodes, bobot = hasil["kodes"], hasil["saw"]["bobot"]
        fokus = request.args.get("fokus") if request.args.get("fokus") in kodes else kodes[bobot.index(max(bobot))]
        bw = _bobot_simulasi(hasil, request.args)
        ctx.update(
            n=n, evaluasi=eng.evaluasi_peringkat(hasil, n), fokus=fokus,
            sim=eng.simulasi_bobot(hasil, bw) if bw else None,
            sapuan=eng.sapuan_sensitivitas(hasil, kodes.index(fokus), langkah=10, top_n=5),
            bobot_persen={k: w * 100 for k, w in zip(kodes, bobot)},
            insight={i["id"]: i for i in insight_periode(p, hasil)},
            insight_ringkas=ringkasan_insight(p, hasil),
            chart={"label": [r["nama"] for r in hasil["ranking"][:15]],
                   "skor": [r["skor"] for r in hasil["ranking"][:15]]})
    return render("perangkingan.html", "Perangkingan", f"Peringkat prioritas pengadaan obat — {p.nama}", **ctx)


@app.route("/api/simulasi", methods=["POST"])
@login_required
def api_simulasi():
    """Body JSON: {"mode":"bebas","bobot":{"C1":30,...}} atau {"mode":"fokus","fokus":"C2","nilai":50}"""
    hasil, galat = hitung_live(periode_aktif())
    if not hasil:
        return jsonify({"error": galat}), 400
    body = request.get_json(silent=True) or {}
    kodes, dasar = hasil["kodes"], hasil["saw"]["bobot"]
    if body.get("mode") == "fokus" and body.get("fokus") in kodes:
        v = parse_angka(body.get("nilai"))
        if v is None:
            return jsonify({"error": "Nilai bobot tidak valid."}), 400
        bw = eng.sesuaikan_bobot(dasar, kodes.index(body["fokus"]), v / 100)
    else:
        mentah = []
        for k, w0 in zip(kodes, dasar):
            v = parse_angka((body.get("bobot") or {}).get(k))
            mentah.append(max(0.0, v) / 100 if v is not None else w0)
        bw = eng.normalisasi_bobot(mentah)
    sim = eng.simulasi_bobot(hasil, bw, normalisasi=False)
    return jsonify({"kodes": kodes, "bobot_baru": bw, "bobot_persen": [b * 100 for b in bw],
                    "total_bobot": sum(bw), "berubah": sim["berubah"], "baris": sim["baris"]})


# ==========================================================================
# Report
# ==========================================================================
@app.route("/report")
@login_required
def report():
    p = periode_aktif()
    hasil, galat = hitung_live(p)
    bw = _bobot_simulasi(hasil, request.args) if hasil else None
    return render("report.html", "Report", f"Laporan SPK — {p.nama}", hasil=hasil, galat=galat,
                  insight=insight_periode(p, hasil) if hasil else [],
                  insight_ringkas=ringkasan_insight(p, hasil) if hasil else None,
                  evaluasi=eng.evaluasi_peringkat(hasil, 10) if hasil else None,
                  sim=eng.simulasi_bobot(hasil, bw) if bw else None, periode=p,
                  dicetak=datetime.now(), alasan={(b.kode_a, b.kode_b): b.alasan for b in p.perbandingan})


@app.route("/report/unduh")
@login_required
def report_unduh():
    p = periode_aktif()
    hasil, galat = hitung_live(p)
    if not hasil:
        flash(f"Laporan belum dapat dibuat: {galat}", "error")
        return redirect(url_for("report"))
    obat = [{"id": o.id, "no": o.no, "nama": o.nama, "satuan": o.satuan, "harga_beli": o.harga_beli,
             "order_bulan": o.order_bulan, "keluar_bulan": o.keluar_bulan,
             "tgl_kedaluwarsa": o.tgl_kedaluwarsa} for o in M.obat_periode(p.id)]
    bw = _bobot_simulasi(hasil, request.args)
    buf = X.buat_laporan(p.nama, obat, [k.ke_dict() for k in M.kriteria_periode(p.id)],
                         M.perbandingan_periode(p.id), p.markup, dicetak_oleh=g.user.nama_lengkap,
                         simulasi=eng.simulasi_bobot(hasil, bw) if bw else None,
                         alasan_ahp={(b.kode_a, b.kode_b): b.alasan for b in p.perbandingan},
                         info_insight=info_insight(p))
    nama = f"Laporan_SPK_{re.sub(r'[^A-Za-z0-9]+', '_', p.nama)}_{date.today():%Y%m%d}.xlsx"
    return send_file(buf, as_attachment=True, download_name=nama,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ==========================================================================
# Users (Admin)
# ==========================================================================
@app.route("/users")
@admin_required
def users():
    return render("users.html", "Users", "Kelola akun pengguna",
                  daftar=M.User.query.order_by(M.User.id).all(), roles=[M.ROLE_ADMIN, M.ROLE_OWNER])


def _jumlah_admin_aktif(kecuali=None):
    q = M.User.query.filter_by(role=M.ROLE_ADMIN, aktif=True)
    if kecuali:
        q = q.filter(M.User.id != kecuali)
    return q.count()


@app.route("/users/tambah", methods=["POST"])
@admin_required
def user_tambah():
    username = request.form.get("username", "").strip()
    nama = request.form.get("nama_lengkap", "").strip()
    role = request.form.get("role", M.ROLE_OWNER)
    pw = request.form.get("password", "")
    if not re.fullmatch(r"[A-Za-z0-9_.-]{3,50}", username):
        flash("Username 3-50 karakter (huruf, angka, _ . -).", "error")
    elif not nama or role not in (M.ROLE_ADMIN, M.ROLE_OWNER) or len(pw) < 6:
        flash("Nama wajib diisi, role valid, dan password minimal 6 karakter.", "error")
    elif M.User.query.filter(db.func.lower(M.User.username) == username.lower()).first():
        flash(f"Username '{username}' sudah dipakai.", "error")
    else:
        u = M.User(username=username, nama_lengkap=nama, role=role)
        u.set_password(pw)
        db.session.add(u)
        db.session.commit()
        flash(f"Pengguna '{username}' ditambahkan.", "success")
    return redirect(url_for("users"))


@app.route("/users/<int:uid>/edit", methods=["POST"])
@admin_required
def user_edit(uid):
    u = db.session.get(M.User, uid) or abort(404)
    nama = request.form.get("nama_lengkap", "").strip()
    role = request.form.get("role", u.role)
    aktif = bool(request.form.get("aktif"))
    pw = request.form.get("password", "")
    if not nama or role not in (M.ROLE_ADMIN, M.ROLE_OWNER) or (pw and len(pw) < 6):
        flash("Nama wajib diisi, role valid, dan password baru minimal 6 karakter.", "error")
    elif u.is_admin and (role != M.ROLE_ADMIN or not aktif) and _jumlah_admin_aktif(kecuali=u.id) == 0:
        flash("Minimal harus ada satu Administrator aktif.", "error")
    elif u.id == g.user.id and not aktif:
        flash("Anda tidak dapat menonaktifkan akun sendiri.", "error")
    else:
        u.nama_lengkap, u.role, u.aktif = nama, role, aktif
        if pw:
            u.set_password(pw)
        db.session.commit()
        flash(f"Pengguna '{u.username}' diperbarui.", "success")
    return redirect(url_for("users"))


@app.route("/users/<int:uid>/hapus", methods=["POST"])
@admin_required
def user_hapus(uid):
    u = db.session.get(M.User, uid) or abort(404)
    if u.id == g.user.id:
        flash("Anda tidak dapat menghapus akun sendiri.", "error")
    elif u.is_admin and _jumlah_admin_aktif(kecuali=u.id) == 0:
        flash("Minimal harus ada satu Administrator aktif.", "error")
    else:
        db.session.delete(u)
        db.session.commit()
        flash(f"Pengguna '{u.username}' dihapus.", "success")
    return redirect(url_for("users"))


# ==========================================================================
# Error handler
# ==========================================================================
def _galat(kode, judul):
    def h(e):
        pesan = getattr(e, "description", "") or judul
        if request.path.startswith("/api/") or request.accept_mimetypes.best == "application/json":
            return jsonify({"error": pesan}), kode
        return render_template("error.html", kode=kode, judul=judul, pesan=pesan), kode
    return h


for _k, _j in ((400, "Permintaan tidak valid"), (403, "Akses ditolak"), (404, "Halaman tidak ditemukan"),
               (500, "Terjadi kesalahan pada server")):
    app.register_error_handler(_k, _galat(_k, _j))


@app.errorhandler(413)
def _terlalu_besar(e):
    flash("Ukuran file melebihi batas 10 MB.", "error")
    return redirect(url_for("data_obat"))


# ==========================================================================
# Inisialisasi
# ==========================================================================
def impor_awal_acuan() -> None:
    """Bila belum ada data obat, impor file acuan sebagai Data Dasar pada periode pertama."""
    p = M.Periode.query.order_by(M.Periode.id).first()
    if p and not p.obat and os.path.exists(FILE_ACUAN):
        X.terapkan_upload(p, X.baca_excel(FILE_ACUAN, p.markup), M.SUMBER_DASAR,
                          os.path.basename(FILE_ACUAN), user="Sistem (data awal)")


def siapkan_database() -> None:
    M.init_db(app)
    with app.app_context():
        impor_awal_acuan()


siapkan_database()

if __name__ == "__main__":
    app.run(debug=os.environ.get("FLASK_DEBUG") == "1", host="127.0.0.1", port=5000)
