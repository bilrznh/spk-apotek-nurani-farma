"""
models.py - Model database (Flask-SQLAlchemy / SQLite) APOTEK NURANI FARMA.

Prinsip:
  * Semua data obat, kriteria, bobot AHP, hasil, dan riwayat upload TERIKAT ke Periode.
  * Data obat dibedakan oleh kolom `sumber`: 'dasar' (acuan), 'tambahan', 'simulasi'.
  * Rumus tidak diduplikasi di sini; seluruhnya memakai spk_engine.
"""
from __future__ import annotations

import json
from datetime import datetime, timedelta, timezone

from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import check_password_hash, generate_password_hash

import spk_engine as eng

db = SQLAlchemy()

WIB = timezone(timedelta(hours=7))


def sekarang() -> datetime:
    """Waktu lokal WIB (naive) untuk disimpan di SQLite."""
    return datetime.now(WIB).replace(tzinfo=None)


ROLE_ADMIN = "Admin"
ROLE_OWNER = "Owner"

SUMBER_DASAR = "dasar"
SUMBER_TAMBAHAN = "tambahan"
SUMBER_SIMULASI = "simulasi"
SUMBER_LABEL = {SUMBER_DASAR: "Data Dasar (Acuan)",
                SUMBER_TAMBAHAN: "Data Tambahan",
                SUMBER_SIMULASI: "Data Simulasi"}


# ==========================================================================
# Pengguna
# ==========================================================================
class User(db.Model):
    __tablename__ = "users"

    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), unique=True, nullable=False, index=True)
    password_hash = db.Column(db.String(255), nullable=False)
    nama_lengkap = db.Column(db.String(100), nullable=False)
    role = db.Column(db.String(20), nullable=False, default=ROLE_ADMIN)
    aktif = db.Column(db.Boolean, nullable=False, default=True)
    dibuat_pada = db.Column(db.DateTime, default=sekarang)

    def set_password(self, password: str) -> None:
        self.password_hash = generate_password_hash(password)

    def check_password(self, password: str) -> bool:
        return check_password_hash(self.password_hash, password)

    @property
    def is_admin(self) -> bool:
        return self.role == ROLE_ADMIN

    @property
    def inisial(self) -> str:
        bagian = (self.nama_lengkap or self.username).split()
        return "".join(b[0] for b in bagian[:2]).upper()

    def __repr__(self) -> str:
        return f"<User {self.username} ({self.role})>"


# ==========================================================================
# Periode
# ==========================================================================
class Periode(db.Model):
    __tablename__ = "periode"

    id = db.Column(db.Integer, primary_key=True)
    nama = db.Column(db.String(80), unique=True, nullable=False)
    tanggal_mulai = db.Column(db.Date)
    tanggal_selesai = db.Column(db.Date)
    keterangan = db.Column(db.Text, default="")
    markup = db.Column(db.Float, nullable=False, default=eng.DEFAULT_MARKUP)
    dibuat_pada = db.Column(db.DateTime, default=sekarang)

    obat = db.relationship("Obat", back_populates="periode", cascade="all, delete-orphan",
                           order_by="Obat.no")
    kriteria = db.relationship("Kriteria", back_populates="periode",
                               cascade="all, delete-orphan", order_by="Kriteria.urutan")
    perbandingan = db.relationship("PerbandinganAHP", back_populates="periode",
                                   cascade="all, delete-orphan", order_by="PerbandinganAHP.urutan")
    hasil = db.relationship("HasilPeriode", back_populates="periode", uselist=False,
                            cascade="all, delete-orphan")
    hasil_saw = db.relationship("HasilSAW", back_populates="periode",
                                cascade="all, delete-orphan")
    riwayat_upload = db.relationship("RiwayatUpload", back_populates="periode",
                                     cascade="all, delete-orphan",
                                     order_by="RiwayatUpload.diunggah_pada.desc()")

    @property
    def jumlah_obat(self) -> int:
        return len(self.obat)

    def __repr__(self) -> str:
        return f"<Periode {self.nama}>"


# ==========================================================================
# Data obat (sheet 'Stok Obat')
# ==========================================================================
class Obat(db.Model):
    __tablename__ = "obat"

    id = db.Column(db.Integer, primary_key=True)
    periode_id = db.Column(db.Integer, db.ForeignKey("periode.id"), nullable=False, index=True)
    no = db.Column(db.Integer, nullable=False, default=0)
    nama = db.Column(db.String(150), nullable=False)
    satuan = db.Column(db.String(30), default="")
    # --- input (teks biru di Excel) ---
    harga_beli = db.Column(db.Float, nullable=False, default=0)
    order_bulan = db.Column(db.Float, nullable=False, default=0)
    keluar_bulan = db.Column(db.Float, nullable=False, default=0)
    tgl_kedaluwarsa = db.Column(db.String(20), default="")
    # --- turunan (dihitung ulang via spk_engine.hitung_turunan) ---
    harga_jual = db.Column(db.Float, default=0)
    harga_jual_genap = db.Column(db.Float, default=0)
    order_tahun = db.Column(db.Float, default=0)
    keluar_tahun = db.Column(db.Float, default=0)
    sisa_stok = db.Column(db.Float, default=0)
    omset_bulan = db.Column(db.Float, default=0)
    omset_tahun = db.Column(db.Float, default=0)
    # --- asal data ---
    sumber = db.Column(db.String(12), nullable=False, default=SUMBER_DASAR, index=True)
    upload_id = db.Column(db.Integer, db.ForeignKey("riwayat_upload.id"), nullable=True)
    dibuat_pada = db.Column(db.DateTime, default=sekarang)

    periode = db.relationship("Periode", back_populates="obat")
    upload = db.relationship("RiwayatUpload", back_populates="obat")
    hasil_saw = db.relationship("HasilSAW", back_populates="obat", uselist=False,
                                cascade="all, delete-orphan")

    # -- turunan tambahan (tidak disimpan) --
    @property
    def untung_unit(self) -> float:
        return (self.harga_jual_genap or 0) - (self.harga_beli or 0)

    @property
    def laba_tahun(self) -> float:
        return self.untung_unit * (self.keluar_tahun or 0)

    @property
    def sumber_label(self) -> str:
        return SUMBER_LABEL.get(self.sumber, self.sumber)

    def hitung_ulang(self, markup: float | None = None) -> None:
        """Isi kolom turunan memakai markup periode (atau markup yang diberikan)."""
        mk = markup if markup is not None else (self.periode.markup if self.periode else eng.DEFAULT_MARKUP)
        t = eng.hitung_turunan(self.harga_beli, self.order_bulan, self.keluar_bulan, mk)
        self.harga_jual = t["harga_jual"]
        self.harga_jual_genap = t["harga_jual_genap"]
        self.order_tahun = t["order_tahun"]
        self.keluar_tahun = t["keluar_tahun"]
        self.sisa_stok = t["sisa_stok"]
        self.omset_bulan = t["omset_bulan"]
        self.omset_tahun = t["omset_tahun"]

    def ke_dict_engine(self) -> dict:
        """Format dict yang dikonsumsi spk_engine."""
        return {
            "id": self.id, "no": self.no, "nama": self.nama, "satuan": self.satuan,
            "harga_beli": self.harga_beli, "order_bulan": self.order_bulan,
            "keluar_bulan": self.keluar_bulan,
            "harga_jual": self.harga_jual, "harga_jual_genap": self.harga_jual_genap,
            "order_tahun": self.order_tahun, "keluar_tahun": self.keluar_tahun,
            "sisa_stok": self.sisa_stok, "omset_bulan": self.omset_bulan,
            "omset_tahun": self.omset_tahun,
            "untung_unit": self.untung_unit, "laba_tahun": self.laba_tahun,
        }

    def __repr__(self) -> str:
        return f"<Obat {self.no}. {self.nama}>"


# ==========================================================================
# Kriteria & perbandingan AHP (per periode)
# ==========================================================================
class Kriteria(db.Model):
    __tablename__ = "kriteria"
    __table_args__ = (db.UniqueConstraint("periode_id", "kode", name="uq_kriteria_periode_kode"),)

    id = db.Column(db.Integer, primary_key=True)
    periode_id = db.Column(db.Integer, db.ForeignKey("periode.id"), nullable=False, index=True)
    urutan = db.Column(db.Integer, nullable=False, default=0)
    kode = db.Column(db.String(10), nullable=False)
    nama = db.Column(db.String(120), nullable=False)
    sumber = db.Column(db.String(200), default="")
    tipe = db.Column(db.String(10), nullable=False, default=eng.TIPE_BENEFIT)  # Benefit / Cost
    atribut = db.Column(db.String(30), nullable=False)   # kunci di eng.ATRIBUT_LABEL
    alasan = db.Column(db.Text, default="")

    periode = db.relationship("Periode", back_populates="kriteria")

    def ke_dict(self) -> dict:
        return {"id": self.id, "kode": self.kode, "nama": self.nama, "sumber": self.sumber,
                "tipe": self.tipe, "atribut": self.atribut, "alasan": self.alasan}


class PerbandinganAHP(db.Model):
    __tablename__ = "perbandingan_ahp"
    __table_args__ = (db.UniqueConstraint("periode_id", "kode_a", "kode_b",
                                          name="uq_perbandingan_periode_pasangan"),)

    id = db.Column(db.Integer, primary_key=True)
    periode_id = db.Column(db.Integer, db.ForeignKey("periode.id"), nullable=False, index=True)
    urutan = db.Column(db.Integer, nullable=False, default=0)
    kode_a = db.Column(db.String(10), nullable=False)   # kriteria baris
    kode_b = db.Column(db.String(10), nullable=False)   # kriteria kolom
    nilai = db.Column(db.Float, nullable=False, default=1.0)  # skala Saaty (boleh pecahan)
    alasan = db.Column(db.Text, default="")

    periode = db.relationship("Periode", back_populates="perbandingan")


# ==========================================================================
# Hasil perhitungan (cache per periode)
# ==========================================================================
class HasilPeriode(db.Model):
    """Ringkasan AHP terakhir untuk sebuah periode (satu baris per periode)."""
    __tablename__ = "hasil_periode"

    id = db.Column(db.Integer, primary_key=True)
    periode_id = db.Column(db.Integer, db.ForeignKey("periode.id"), unique=True, nullable=False)
    ahp_json = db.Column(db.Text, nullable=False)        # seluruh langkah AHP
    saw_json = db.Column(db.Text, default="")            # maks, min_positif, bobot, tipe
    cr = db.Column(db.Float, default=0)
    konsisten = db.Column(db.Boolean, default=True)
    jumlah_alternatif = db.Column(db.Integer, default=0)
    pemicu = db.Column(db.String(30), default="manual")  # manual | upload | edit-data | ...
    dihitung_pada = db.Column(db.DateTime, default=sekarang)

    periode = db.relationship("Periode", back_populates="hasil")

    @property
    def ahp(self) -> dict:
        return json.loads(self.ahp_json) if self.ahp_json else {}

    @property
    def saw(self) -> dict:
        return json.loads(self.saw_json) if self.saw_json else {}


class HasilSAW(db.Model):
    __tablename__ = "hasil_saw"
    __table_args__ = (db.UniqueConstraint("periode_id", "obat_id", name="uq_hasilsaw_periode_obat"),)

    id = db.Column(db.Integer, primary_key=True)
    periode_id = db.Column(db.Integer, db.ForeignKey("periode.id"), nullable=False, index=True)
    obat_id = db.Column(db.Integer, db.ForeignKey("obat.id"), nullable=False)
    nilai_json = db.Column(db.Text, default="[]")       # x_ij  (matriks keputusan)
    r_json = db.Column(db.Text, default="[]")           # r_ij  (normalisasi)
    terbobot_json = db.Column(db.Text, default="[]")    # w_j * r_ij
    skor = db.Column(db.Float, nullable=False, default=0)
    peringkat = db.Column(db.Integer, nullable=False, default=0, index=True)
    kategori = db.Column(db.String(30), default="")
    faktor_kuat = db.Column(db.String(10), default="")
    faktor_lemah = db.Column(db.String(10), default="")

    periode = db.relationship("Periode", back_populates="hasil_saw")
    obat = db.relationship("Obat", back_populates="hasil_saw")

    @property
    def nilai(self) -> list:
        return json.loads(self.nilai_json or "[]")

    @property
    def r(self) -> list:
        return json.loads(self.r_json or "[]")

    @property
    def terbobot(self) -> list:
        return json.loads(self.terbobot_json or "[]")


# ==========================================================================
# Riwayat upload
# ==========================================================================
class RiwayatUpload(db.Model):
    __tablename__ = "riwayat_upload"

    id = db.Column(db.Integer, primary_key=True)
    periode_id = db.Column(db.Integer, db.ForeignKey("periode.id"), nullable=False, index=True)
    nama_file = db.Column(db.String(255), nullable=False)
    nama_tersimpan = db.Column(db.String(255), default="")
    mode = db.Column(db.String(12), nullable=False, default=SUMBER_DASAR)  # dasar|tambahan|simulasi
    markup = db.Column(db.Float, default=eng.DEFAULT_MARKUP)
    baris_mulai = db.Column(db.Integer, default=4)
    jumlah_baris = db.Column(db.Integer, default=0)       # baris terbaca
    jumlah_valid = db.Column(db.Integer, default=0)       # baris tersimpan
    jumlah_dilewati = db.Column(db.Integer, default=0)
    jumlah_kriteria = db.Column(db.Integer, default=0)
    cr = db.Column(db.Float, nullable=True)
    konsisten = db.Column(db.Boolean, nullable=True)
    status = db.Column(db.String(20), default="Berhasil")  # Berhasil | Peringatan | Gagal
    ringkasan_json = db.Column(db.Text, default="{}")      # peringatan, galat, validasi K/AHP
    diunggah_oleh = db.Column(db.String(100), default="")
    diunggah_pada = db.Column(db.DateTime, default=sekarang)

    periode = db.relationship("Periode", back_populates="riwayat_upload")
    obat = db.relationship("Obat", back_populates="upload")

    @property
    def ringkasan(self) -> dict:
        return json.loads(self.ringkasan_json or "{}")

    @ringkasan.setter
    def ringkasan(self, nilai: dict) -> None:
        self.ringkasan_json = json.dumps(nilai, ensure_ascii=False)


# ==========================================================================
# Helper akses data per periode
# ==========================================================================
def kriteria_periode(periode_id: int) -> list[Kriteria]:
    return (Kriteria.query.filter_by(periode_id=periode_id)
            .order_by(Kriteria.urutan, Kriteria.id).all())


def perbandingan_periode(periode_id: int) -> dict:
    """{(kode_a, kode_b): nilai} untuk dipakai spk_engine."""
    rows = PerbandinganAHP.query.filter_by(periode_id=periode_id).all()
    return {(r.kode_a, r.kode_b): r.nilai for r in rows}


def obat_periode(periode_id: int, sumber: str | None = None) -> list[Obat]:
    q = Obat.query.filter_by(periode_id=periode_id)
    if sumber:
        q = q.filter_by(sumber=sumber)
    return q.order_by(Obat.no, Obat.id).all()


# ==========================================================================
# Seed
# ==========================================================================
def seed_pengguna() -> None:
    """Dua akun bawaan (password di-hash)."""
    akun = [
        ("admin123", "apotek123", "Administrator", ROLE_ADMIN),
        ("owner123", "owner123", "Pemilik Apotek", ROLE_OWNER),
    ]
    for username, password, nama, role in akun:
        if not User.query.filter_by(username=username).first():
            u = User(username=username, nama_lengkap=nama, role=role)
            u.set_password(password)
            db.session.add(u)
    db.session.commit()


def seed_konfigurasi_periode(periode: Periode, timpa: bool = False) -> None:
    """Isi 5 kriteria default (C1-C5) + 10 perbandingan AHP sesuai Excel."""
    if timpa:
        Kriteria.query.filter_by(periode_id=periode.id).delete()
        PerbandinganAHP.query.filter_by(periode_id=periode.id).delete()
        db.session.flush()
    if not Kriteria.query.filter_by(periode_id=periode.id).first():
        for i, k in enumerate(eng.KRITERIA_DEFAULT, start=1):
            db.session.add(Kriteria(periode_id=periode.id, urutan=i, **k))
    if not PerbandinganAHP.query.filter_by(periode_id=periode.id).first():
        for i, (a, b, v, alasan) in enumerate(eng.PERBANDINGAN_DEFAULT, start=1):
            db.session.add(PerbandinganAHP(periode_id=periode.id, urutan=i,
                                           kode_a=a, kode_b=b, nilai=v, alasan=alasan))
    db.session.commit()


def buat_periode_default() -> Periode:
    """Periode acuan awal bila database masih kosong."""
    p = Periode.query.first()
    if p is None:
        p = Periode(nama="Periode Dasar (Acuan)", markup=eng.DEFAULT_MARKUP,
                    keterangan="Periode acuan sesuai Perhitungan AHP SAW Revisiii.xlsx")
        db.session.add(p)
        db.session.commit()
    seed_konfigurasi_periode(p)
    return p


def init_db(app) -> None:
    """Dipanggil dari app.py: buat tabel, seed pengguna & periode default."""
    with app.app_context():
        db.create_all()
        seed_pengguna()
        buat_periode_default()


# ==========================================================================
# Persistensi hasil: AHP -> SAW -> Ranking
# ==========================================================================
def hitung_ulang_periode(periode: Periode, pemicu: str = "manual", commit: bool = True) -> dict:
    """
    Jalankan ulang AHP -> SAW -> Ranking untuk satu periode dan simpan hasilnya.
    Seluruh data obat periode (dasar + tambahan + simulasi) ikut dihitung.
    Mengembalikan dict hasil spk_engine.jalankan_spk(); ValueError bila data belum layak.
    """
    daftar_obat = obat_periode(periode.id)
    kriteria = [k.ke_dict() for k in kriteria_periode(periode.id)]
    perbandingan = perbandingan_periode(periode.id)

    # validasi sebelum hitung
    v = eng.validasi_kriteria(kriteria)
    if v["errors"]:
        raise ValueError(" ".join(v["errors"]))
    vp = eng.validasi_perbandingan([k["kode"] for k in kriteria], perbandingan)
    if vp["errors"]:
        raise ValueError(" ".join(vp["errors"]))

    for o in daftar_obat:            # pastikan kolom turunan mengikuti markup periode
        o.hitung_ulang(periode.markup)
    hasil = eng.jalankan_spk([o.ke_dict_engine() for o in daftar_obat], kriteria, perbandingan)

    # simpan ringkasan AHP
    ahp = hasil["ahp"]
    saw = hasil["saw"]
    saw_ringkas = {"maks": saw["maks"], "min_positif": saw["min_positif"],
                   "bobot": saw["bobot"], "tipe": saw["tipe"], "kodes": hasil["kodes"]}
    hp = periode.hasil or HasilPeriode(periode_id=periode.id)
    hp.ahp_json = json.dumps(ahp)
    hp.saw_json = json.dumps(saw_ringkas)
    hp.cr = ahp["cr"]
    hp.konsisten = ahp["konsisten"]
    hp.jumlah_alternatif = len(daftar_obat)
    hp.pemicu = pemicu
    hp.dihitung_pada = sekarang()
    db.session.add(hp)

    # simpan hasil per obat (ganti seluruhnya)
    HasilSAW.query.filter_by(periode_id=periode.id).delete()
    db.session.flush()
    for r in hasil["ranking"]:
        db.session.add(HasilSAW(
            periode_id=periode.id, obat_id=r["id"],
            nilai_json=json.dumps(r["nilai"]), r_json=json.dumps(r["r"]),
            terbobot_json=json.dumps(r["terbobot"]),
            skor=r["skor"], peringkat=r["peringkat"], kategori=r["kategori"],
            faktor_kuat=r["faktor_kuat"], faktor_lemah=r["faktor_lemah"],
        ))
    if commit:
        db.session.commit()
    else:
        db.session.flush()
    return hasil
