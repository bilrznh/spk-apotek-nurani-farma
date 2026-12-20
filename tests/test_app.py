"""
Uji otomatis SPK Apotek Nurani Farma (database SQLite SEMENTARA, data asli tidak tersentuh).

Jalankan dari folder proyek:
    python -m unittest discover -s tests -v
atau (bila pytest terpasang):
    python -m pytest tests -v
"""
import io
import os
import sys
import tempfile
import unittest

# --- Database & folder sementara harus diset SEBELUM app diimpor -------------
_TMP = tempfile.mkdtemp(prefix="apotek_uji_")
os.environ["APOTEK_DB_URI"] = "sqlite:///" + os.path.join(_TMP, "uji.db")
os.environ["APOTEK_SECRET_KEY"] = "kunci-uji"
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

import openpyxl  # noqa: E402

import app as A  # noqa: E402
import models as M  # noqa: E402

HALAMAN = ["/dashboard", "/periode", "/data-obat", "/kriteria", "/perhitungan-total",
           "/perhitungan-ahp", "/perhitungan-saw", "/perangkingan", "/report"]


class Dasar(unittest.TestCase):
    """Setiap kelas uji mendapat klien baru; data dikembalikan ke kondisi awal pada setUpClass."""

    @classmethod
    def setUpClass(cls):
        A.app.config.update(TESTING=True)
        with A.app.app_context():
            M.db.drop_all()
            M.db.create_all()
            M.init_db(A.app)
            A.impor_awal_acuan()

    def setUp(self):
        self.c = A.app.test_client()

    # -- util --
    def login(self, user="admin123", pw="apotek123", c=None):
        c = c or self.c
        c.get("/login")
        with c.session_transaction() as s:
            s["_csrf"] = "tok"
        r = c.post("/login", data={"username": user, "password": pw, "_csrf": "tok"})
        if c is self.c:  # token klien utama saja yang disimpan; klien kedua tidak menimpanya
            with c.session_transaction() as s:
                self.tok = s.get("_csrf", "")
        return r

    def post(self, url, data=None, c=None, **kw):
        c = c or self.c
        d = dict(data or {})
        d["_csrf"] = self.tok
        return c.post(url, data=d, **kw)

    def pesan(self, r):
        """Ikuti redirect dan kembalikan teks halaman (berisi flash)."""
        if r.status_code in (301, 302, 303):
            r = self.c.get(r.headers["Location"])
        return r.get_data(as_text=True)

    @staticmethod
    def periode_pertama():
        return M.Periode.query.order_by(M.Periode.id).first()


# ============================================================================
class TestAuth(Dasar):
    def test_halaman_butuh_login(self):
        for u in HALAMAN + ["/users"]:
            r = self.c.get(u)
            self.assertEqual(r.status_code, 302, u)
            self.assertIn("/login", r.headers["Location"], u)

    def test_login_salah_dan_benar(self):
        r = self.login("admin123", "salah")
        self.assertEqual(r.status_code, 200)
        self.assertIn("salah", r.get_data(as_text=True).lower())
        r = self.login()
        self.assertEqual(r.status_code, 302)
        self.assertEqual(self.c.get("/dashboard").status_code, 200)

    def test_logout(self):
        self.login()
        self.post("/logout")
        self.assertEqual(self.c.get("/dashboard").status_code, 302)

    def test_open_redirect_ditolak(self):
        self.c.get("/login")
        with self.c.session_transaction() as s:
            s["_csrf"] = "tok"
        r = self.c.post("/login", data={"username": "admin123", "password": "apotek123",
                                        "_csrf": "tok", "next": "//evil.example"})
        self.assertNotIn("evil.example", r.headers["Location"])

    def test_csrf_wajib(self):
        self.login()
        r = self.c.post("/periode/tambah", data={"nama": "Tanpa CSRF"})
        self.assertEqual(r.status_code, 400)
        with A.app.app_context():
            self.assertIsNone(M.Periode.query.filter_by(nama="Tanpa CSRF").first())

    def test_semua_halaman_admin(self):
        self.login()
        for u in HALAMAN + ["/users"]:
            self.assertEqual(self.c.get(u).status_code, 200, u)


# ============================================================================
class TestOwner(Dasar):
    def setUp(self):
        super().setUp()
        self.login("owner123", "owner123")

    def test_owner_bisa_baca(self):
        for u in HALAMAN:
            self.assertEqual(self.c.get(u).status_code, 200, u)
        r = self.c.get("/report/unduh")
        self.assertEqual(r.status_code, 200)
        self.assertIn("spreadsheetml", r.mimetype)

    def test_owner_tidak_bisa_users_dan_menu_tersembunyi(self):
        self.assertEqual(self.c.get("/users").status_code, 403)
        self.assertNotIn('href="/users"', self.c.get("/dashboard").get_data(as_text=True))

    def test_owner_tidak_bisa_mengubah_data(self):
        aksi = [("/periode/tambah", {"nama": "X"}),
                ("/data-obat/tambah", {"nama": "X", "harga_beli": "1", "order_bulan": "1", "keluar_bulan": "1"}),
                ("/data-obat/1/hapus", {}), ("/kriteria/reset", {}),
                ("/users/tambah", {"username": "abc", "nama_lengkap": "A", "password": "123456"}),
                ("/periode/1/hitung-ulang", {})]
        for url, d in aksi:
            self.assertEqual(self.post(url, d).status_code, 403, url)


# ============================================================================
class TestPerhitungan(Dasar):
    def test_data_awal_dan_konsistensi_ahp(self):
        with A.app.app_context():
            p = self.periode_pertama()
            self.assertEqual(len(p.obat), 50)
            hasil, galat = _hitung(p)
            self.assertIsNone(galat)
            self.assertAlmostEqual(sum(hasil["saw"]["bobot"]), 1.0, places=9)
            ahp = hasil["ahp"]
            self.assertLess(ahp["cr"], 0.1)
            self.assertAlmostEqual(ahp["cr"], 0.0211, places=3)  # nilai file acuan
            r = hasil["ranking"]
            self.assertEqual([x["peringkat"] for x in r], sorted(x["peringkat"] for x in r))
            self.assertEqual(r[0]["peringkat"], 1)

    def test_ranking_tersimpan_di_database(self):
        with A.app.app_context():
            p = self.periode_pertama()
            self.assertEqual(M.HasilSAW.query.filter_by(periode_id=p.id).count(), 50)


def _hitung(p):
    with A.app.test_request_context():
        return A.hitung_live(p)


# ============================================================================
class TestObat(Dasar):
    def setUp(self):
        super().setUp()
        self.login()

    def _jumlah(self):
        with A.app.app_context():
            return M.Obat.query.filter_by(periode_id=self.periode_pertama().id).count()

    def test_crud_obat(self):
        n0 = self._jumlah()
        r = self.post("/data-obat/tambah", {"nama": "Obat Uji Alfa", "satuan": "Strip", "harga_beli": "12.500",
                                            "order_bulan": "40", "keluar_bulan": "35", "sumber": "tambahan"})
        self.assertEqual(r.status_code, 302)
        self.assertEqual(self._jumlah(), n0 + 1)
        with A.app.app_context():
            o = M.Obat.query.filter_by(nama="Obat Uji Alfa").one()
            oid = o.id
            self.assertGreater(o.harga_jual, o.harga_beli)  # markup terpakai
            self.assertTrue(M.HasilSAW.query.filter_by(obat_id=oid).count() == 1)
        r = self.post(f"/data-obat/{oid}/edit", {"nama": "Obat Uji Beta", "satuan": "Box", "harga_beli": "20000",
                                                "order_bulan": "10", "keluar_bulan": "9", "sumber": "tambahan"})
        self.assertEqual(r.status_code, 302)
        with A.app.app_context():
            o = M.db.session.get(M.Obat, oid)
            self.assertEqual((o.nama, o.harga_beli), ("Obat Uji Beta", 20000))
        self.post(f"/data-obat/{oid}/hapus")
        self.assertEqual(self._jumlah(), n0)

    def test_validasi_obat(self):
        n0 = self._jumlah()
        for d in ({"nama": "", "harga_beli": "1", "order_bulan": "1", "keluar_bulan": "1"},
                  {"nama": "A", "harga_beli": "abc", "order_bulan": "1", "keluar_bulan": "1"},
                  {"nama": "A", "harga_beli": "-5", "order_bulan": "1", "keluar_bulan": "1"},
                  {"nama": "A", "harga_beli": "1", "order_bulan": "1", "keluar_bulan": "1", "sumber": "ngawur"}):
            self.post("/data-obat/tambah", d)
        self.assertEqual(self._jumlah(), n0)

    def test_nama_html_di_escape(self):
        self.post("/data-obat/tambah", {"nama": "<script>alert(1)</script>", "satuan": "Strip", "harga_beli": "1000",
                                        "order_bulan": "5", "keluar_bulan": "5", "sumber": "tambahan"})
        html = self.c.get("/data-obat").get_data(as_text=True)
        self.assertNotIn("<script>alert(1)</script>", html)
        with A.app.app_context():
            o = M.Obat.query.filter_by(nama="<script>alert(1)</script>").first()
            if o:
                self.post(f"/data-obat/{o.id}/hapus")

    def test_format_angka_indonesia(self):
        self.assertEqual(A.parse_angka("12.500,50"), 12500.5)
        self.assertEqual(A.parse_angka("12.500"), 12500)
        self.assertEqual(A.parse_angka("1500"), 1500)
        self.assertEqual(A.parse_angka("12,500.50"), 12500.5)
        self.assertEqual(A.parse_angka("Rp 12.500"), 12500)
        self.assertIsNone(A.parse_angka("abc"))

    def test_nan_dan_inf_ditolak(self):
        for v in ("nan", "inf", "-inf", "1e999"):
            self.assertIsNone(A.parse_angka(v), v)
        with A.app.app_context():
            n0 = M.Obat.query.count()
        self.post("/data-obat/tambah", {"nama": "Obat NaN", "harga_beli": "nan", "order_bulan": "1", "keluar_bulan": "1"})
        self.post("/data-obat/tambah", {"nama": "Obat Inf", "harga_beli": "1", "order_bulan": "inf", "keluar_bulan": "1"})
        with A.app.app_context():
            self.assertEqual(M.Obat.query.count(), n0)

    def test_tanggal_kedaluwarsa_bukan_tanggal_nyata_tidak_merusak(self):
        self.post("/data-obat/tambah", {"nama": "Obat Tgl", "satuan": "Strip", "harga_beli": "1000",
                                        "order_bulan": "5", "keluar_bulan": "5", "tgl_kedaluwarsa": "bukan-tanggal"})
        self.assertEqual(self.c.get("/data-obat").status_code, 200)
        self.assertEqual(self.c.get("/perangkingan").status_code, 200)
        with A.app.app_context():
            for o in M.Obat.query.filter_by(nama="Obat Tgl").all():
                self.post(f"/data-obat/{o.id}/hapus")


# ============================================================================
class TestPeriode(Dasar):
    def setUp(self):
        super().setUp()
        self.login()

    def test_tambah_duplikat_edit_hapus(self):
        self.post("/periode/tambah", {"nama": "Uji Q1", "markup": "20"})
        with A.app.app_context():
            p = M.Periode.query.filter_by(nama="Uji Q1").one()
            pid = p.id
            self.assertEqual(len(M.kriteria_periode(pid)), 5)  # konfigurasi bawaan ter-seed
        self.post("/periode/tambah", {"nama": "uji q1"})  # duplikat (tak peka huruf)
        with A.app.app_context():
            self.assertEqual(M.Periode.query.filter(M.Periode.nama.ilike("uji q1")).count(), 1)
        self.post(f"/periode/{pid}/edit", {"nama": "Uji Q1b", "markup": "25"})
        with A.app.app_context():
            self.assertEqual(M.db.session.get(M.Periode, pid).nama, "Uji Q1b")
        self.post(f"/periode/{pid}/hapus")
        with A.app.app_context():
            self.assertIsNone(M.db.session.get(M.Periode, pid))

    def test_salin_periode_beserta_obat(self):
        with A.app.app_context():
            src = self.periode_pertama().id
        self.post("/periode/tambah", {"nama": "Uji Salin", "salin_dari": str(src), "salin_obat": "1"})
        with A.app.app_context():
            p = M.Periode.query.filter_by(nama="Uji Salin").one()
            self.assertEqual(len(p.obat), 50)
            self.assertEqual(M.HasilSAW.query.filter_by(periode_id=p.id).count(), 50)
            pid = p.id
        self.post(f"/periode/{pid}/hapus")

    def test_ubah_markup_menghitung_ulang_harga_jual(self):
        with A.app.app_context():
            p = self.periode_pertama()
            pid, mk = p.id, p.markup
            o = p.obat[0]
            jual0, beli = o.harga_jual, o.harga_beli
        self.post(f"/periode/{pid}/edit", {"nama": _nama(pid), "markup": str(mk + 0.1)})
        with A.app.app_context():
            o = M.Obat.query.filter_by(periode_id=pid).order_by(M.Obat.id).first()
            self.assertNotAlmostEqual(o.harga_jual, jual0)
        self.post(f"/periode/{pid}/edit", {"nama": _nama(pid), "markup": str(mk)})  # kembalikan
        with A.app.app_context():
            o = M.Obat.query.filter_by(periode_id=pid).order_by(M.Obat.id).first()
            self.assertAlmostEqual(o.harga_jual, jual0, places=2)

    def test_periode_terakhir_tidak_boleh_dihapus(self):
        with A.app.app_context():
            ids = [p.id for p in M.Periode.query.all()]
        if len(ids) == 1:
            self.post(f"/periode/{ids[0]}/hapus")
            with A.app.app_context():
                self.assertEqual(M.Periode.query.count(), 1)

    def test_pilih_periode_aktif(self):
        with A.app.app_context():
            pid = self.periode_pertama().id
        r = self.post("/periode/aktif", {"periode_id": str(pid)})
        self.assertEqual(r.status_code, 302)
        with self.c.session_transaction() as s:
            self.assertEqual(s["periode_id"], pid)


def _nama(pid):
    with A.app.app_context():
        return M.db.session.get(M.Periode, pid).nama


# ============================================================================
class TestExcel(Dasar):
    def setUp(self):
        super().setUp()
        self.login()

    def test_unduh_template_kosong_dan_berisi_data(self):
        r = self.c.get("/download-template")
        self.assertEqual(r.status_code, 200)
        wb = openpyxl.load_workbook(io.BytesIO(r.data))
        self.assertTrue(wb.sheetnames)
        r = self.c.get("/download-template?isi=data")
        self.assertEqual(r.status_code, 200)
        openpyxl.load_workbook(io.BytesIO(r.data))

    def test_upload_roundtrip_ke_periode_baru(self):
        self.post("/periode/tambah", {"nama": "Uji Upload", "markup": "20"})
        with A.app.app_context():
            pid = M.Periode.query.filter_by(nama="Uji Upload").one().id
        data = self.c.get("/download-template?isi=data").data  # data periode aktif = periode baru (kosong) -> template
        # gunakan file acuan sebagai sumber upload yang pasti valid
        with open(A.FILE_ACUAN, "rb") as f:
            isi = f.read()
        r = self.post("/upload-excel", {"periode_id": str(pid), "mode": "dasar",
                                        "file": (io.BytesIO(isi), "acuan.xlsx")},
                      content_type="multipart/form-data")
        self.assertEqual(r.status_code, 302)
        with A.app.app_context():
            p = M.db.session.get(M.Periode, pid)
            self.assertEqual(len(p.obat), 50)
            self.assertEqual(M.HasilSAW.query.filter_by(periode_id=pid).count(), 50)
            rw = M.RiwayatUpload.query.filter_by(periode_id=pid).one()
            self.assertIn(rw.status, ("Berhasil", "Sebagian"))
            rid = rw.id
        j = self.c.get(f"/upload/{rid}/ringkasan").get_json()
        self.assertEqual(j["jumlah_valid"], 50)
        # batalkan upload
        self.post(f"/upload/{rid}/hapus")
        with A.app.app_context():
            self.assertEqual(M.Obat.query.filter_by(periode_id=pid).count(), 0)
        self.post(f"/periode/{pid}/hapus")

    def test_upload_menolak_format_salah_dan_tanpa_file(self):
        with A.app.app_context():
            pid = self.periode_pertama().id
        r = self.post("/upload-excel", {"periode_id": str(pid), "mode": "dasar",
                                        "file": (io.BytesIO(b"bukan excel"), "data.txt")},
                      content_type="multipart/form-data")
        self.assertIn("xlsx", self.pesan(r))
        r = self.post("/upload-excel", {"periode_id": str(pid), "mode": "dasar"},
                      content_type="multipart/form-data")
        self.assertIn("Pilih file", self.pesan(r))

    def test_upload_xlsx_rusak_tidak_membuat_500(self):
        with A.app.app_context():
            pid = self.periode_pertama().id
            n0 = M.Obat.query.filter_by(periode_id=pid).count()
        r = self.post("/upload-excel", {"periode_id": str(pid), "mode": "tambahan",
                                        "file": (io.BytesIO(b"PK-bukan-zip-asli"), "rusak.xlsx")},
                      content_type="multipart/form-data")
        self.assertLess(r.status_code, 500)
        with A.app.app_context():
            self.assertEqual(M.Obat.query.filter_by(periode_id=pid).count(), n0)
            for rw in M.RiwayatUpload.query.filter_by(nama_file="rusak.xlsx").all():
                M.db.session.delete(rw)
            M.db.session.commit()

    def test_injeksi_rumus_dinetralkan_dan_nama_tetap_utuh(self):
        bahaya = '=HYPERLINK("http://evil.example","klik")'
        self.post("/data-obat/tambah", {"nama": bahaya, "satuan": "=1+1", "harga_beli": "1000",
                                        "order_bulan": "5", "keluar_bulan": "5", "sumber": "tambahan"})
        try:
            for url in ("/report/unduh", "/download-template?isi=data"):
                wb = openpyxl.load_workbook(io.BytesIO(self.c.get(url).data))
                rumus = [(ws.title, c.coordinate) for ws in wb for row in ws.iter_rows() for c in row
                         if c.data_type == "f" and isinstance(c.value, str)
                         and ("evil" in c.value or c.value == "=1+1")]
                self.assertEqual(rumus, [], url)
                teks = {c.value for ws in wb for row in ws.iter_rows() for c in row if c.data_type == "s"}
                self.assertIn(bahaya, teks, url)  # teks asli tetap ada, hanya bukan rumus
            # impor ulang berkas hasil ekspor: nama tetap sama persis
            import excel_handler as X
            data = self.c.get("/download-template?isi=data").data
            bacaan = X.baca_excel(data, 0.2)
            self.assertIn(bahaya, [o["nama"] for o in bacaan["obat"]])
        finally:
            with A.app.app_context():
                for o in M.Obat.query.filter_by(nama=bahaya).all():
                    self.post(f"/data-obat/{o.id}/hapus")

    def test_unduh_laporan_excel(self):
        r = self.c.get("/report/unduh")
        self.assertEqual(r.status_code, 200)
        wb = openpyxl.load_workbook(io.BytesIO(r.data))
        self.assertGreaterEqual(len(wb.sheetnames), 3)
        r = self.c.get("/report/unduh?w_C1=60&w_C2=10&w_C3=10&w_C4=10&w_C5=10")
        self.assertEqual(r.status_code, 200)


# ============================================================================
class TestKriteria(Dasar):
    def setUp(self):
        super().setUp()
        self.login()

    def _form_saat_ini(self):
        with A.app.app_context():
            p = self.periode_pertama()
            f = {}
            for k in M.kriteria_periode(p.id):
                f.update({f"nama_{k.id}": k.nama, f"tipe_{k.id}": k.tipe, f"atribut_{k.id}": k.atribut,
                          f"alasan_{k.id}": k.alasan or ""})
            for b in p.perbandingan:
                f.update({f"nilai_{b.id}": str(b.nilai), f"alasanp_{b.id}": b.alasan or ""})
            return f

    def test_simpan_tanpa_perubahan_dan_reset(self):
        f = self._form_saat_ini()
        r = self.post("/kriteria/simpan", f)
        self.assertIn("disimpan", self.pesan(r))
        r = self.post("/kriteria/reset")
        self.assertIn("bawaan", self.pesan(r))

    def test_nilai_saaty_tidak_valid_ditolak(self):
        f = self._form_saat_ini()
        kunci = next(k for k in f if k.startswith("nilai_"))
        f[kunci] = "11"
        r = self.post("/kriteria/simpan", f)
        self.assertIn("1/9", self.pesan(r))

    def test_penilaian_tidak_konsisten_diberi_peringatan(self):
        f = self._form_saat_ini()
        ks = [k for k in f if k.startswith("nilai_")]
        # buat penilaian acak-acakan: selang-seling 9 dan 1/9
        for i, k in enumerate(ks):
            f[k] = "9" if i % 2 == 0 else "1/9"
        r = self.post("/kriteria/simpan", f)
        self.assertIn("TIDAK KONSISTEN", self.pesan(r))
        self.post("/kriteria/reset")  # pulihkan

    def test_tipe_kriteria_tidak_valid_ditolak(self):
        f = self._form_saat_ini()
        kunci = next(k for k in f if k.startswith("tipe_"))
        f[kunci] = "Ngawur"
        r = self.post("/kriteria/simpan", f)
        self.assertIn("Benefit/Cost", self.pesan(r))


# ============================================================================
class TestSimulasi(Dasar):
    def setUp(self):
        super().setUp()
        self.login()

    def api(self, body, token=True):
        h = {"X-CSRF-Token": self.tok} if token else {}
        return self.c.post("/api/simulasi", json=body, headers=h)

    def test_mode_bebas_total_bobot_satu(self):
        r = self.api({"mode": "bebas", "bobot": {"C1": 50, "C2": 20, "C3": 10, "C4": 10, "C5": 10}})
        self.assertEqual(r.status_code, 200)
        j = r.get_json()
        self.assertAlmostEqual(j["total_bobot"], 1.0, places=9)
        self.assertEqual(len(j["baris"]), 50)

    def test_bobot_tidak_berjumlah_100_dinormalisasi(self):
        j = self.api({"mode": "bebas", "bobot": {"C1": 1, "C2": 1, "C3": 1, "C4": 1, "C5": 1}}).get_json()
        self.assertAlmostEqual(j["total_bobot"], 1.0, places=9)
        for w in j["bobot_persen"]:
            self.assertAlmostEqual(w, 20.0, places=6)

    def test_mode_fokus(self):
        j = self.api({"mode": "fokus", "fokus": "C2", "nilai": 50}).get_json()
        self.assertAlmostEqual(j["bobot_persen"][1], 50.0, places=6)
        self.assertAlmostEqual(j["total_bobot"], 1.0, places=9)

    def test_input_tidak_valid_ditolak(self):
        r = self.api({"mode": "fokus", "fokus": "C2", "nilai": "abc"})
        self.assertEqual(r.status_code, 400)

    def test_tanpa_csrf_ditolak(self):
        self.assertEqual(self.api({"mode": "bebas", "bobot": {}}, token=False).status_code, 400)

    def test_bobot_dasar_tidak_mengubah_peringkat(self):
        with A.app.app_context():
            hasil, _ = _hitung(self.periode_pertama())
            dasar = {k: w * 100 for k, w in zip(hasil["kodes"], hasil["saw"]["bobot"])}
        j = self.api({"mode": "bebas", "bobot": dasar}).get_json()
        self.assertFalse(j["berubah"])

    def test_halaman_perangkingan_dengan_parameter_simulasi(self):
        r = self.c.get("/perangkingan?w_C1=40&w_C2=20&w_C3=20&w_C4=10&w_C5=10&n=7&fokus=C3")
        self.assertEqual(r.status_code, 200)
        self.assertEqual(self.c.get("/report?w_C1=40&w_C2=20&w_C3=20&w_C4=10&w_C5=10").status_code, 200)
        self.assertEqual(self.c.get("/perangkingan?n=999&fokus=ZZZ&w_C1=abc").status_code, 200)


# ============================================================================
class TestUsers(Dasar):
    def setUp(self):
        super().setUp()
        self.login()

    def _id(self, username):
        with A.app.app_context():
            return M.User.query.filter_by(username=username).one().id

    def test_tambah_validasi_edit_hapus(self):
        self.post("/users/tambah", {"username": "uji.user", "nama_lengkap": "Uji", "role": "Owner",
                                    "password": "rahasia1"})
        uid = self._id("uji.user")
        # username ganda (tak peka huruf), username buruk, password pendek
        n = lambda: M.User.query.count()
        with A.app.app_context():
            n0 = n()
        self.post("/users/tambah", {"username": "UJI.USER", "nama_lengkap": "X", "role": "Owner", "password": "123456"})
        self.post("/users/tambah", {"username": "a b", "nama_lengkap": "X", "role": "Owner", "password": "123456"})
        self.post("/users/tambah", {"username": "pendek", "nama_lengkap": "X", "role": "Owner", "password": "123"})
        self.post("/users/tambah", {"username": "rolebuk", "nama_lengkap": "X", "role": "Root", "password": "123456"})
        with A.app.app_context():
            self.assertEqual(n(), n0)
        # login akun baru
        c2 = A.app.test_client()
        self.login("uji.user", "rahasia1", c=c2)
        self.assertEqual(c2.get("/dashboard").status_code, 200)
        # edit: ganti password & nonaktifkan
        self.post(f"/users/{uid}/edit", {"nama_lengkap": "Uji 2", "role": "Owner", "password": "",
                                        })  # tanpa 'aktif' = nonaktif
        c3 = A.app.test_client()
        r = self.login("uji.user", "rahasia1", c=c3)
        self.assertEqual(r.status_code, 200)  # ditolak (tetap di halaman login)
        self.post(f"/users/{uid}/hapus")
        with A.app.app_context():
            self.assertIsNone(M.db.session.get(M.User, uid))

    def test_sesi_pengguna_yang_dinonaktifkan_langsung_tidak_berlaku(self):
        self.post("/users/tambah", {"username": "sesi.uji", "nama_lengkap": "S", "role": "Owner",
                                    "password": "rahasia1"})
        uid = self._id("sesi.uji")
        c2 = A.app.test_client()
        self.login("sesi.uji", "rahasia1", c=c2)
        self.assertEqual(c2.get("/dashboard").status_code, 200)
        self.post(f"/users/{uid}/edit", {"nama_lengkap": "S", "role": "Owner"})
        self.assertEqual(c2.get("/dashboard").status_code, 302)
        self.post(f"/users/{uid}/hapus")

    def test_proteksi_admin_terakhir_dan_akun_sendiri(self):
        aid = self._id("admin123")
        self.post(f"/users/{aid}/hapus")
        self.post(f"/users/{aid}/edit", {"nama_lengkap": "Administrator", "role": "Owner", "aktif": "1"})
        self.post(f"/users/{aid}/edit", {"nama_lengkap": "Administrator", "role": "Admin"})  # nonaktifkan diri
        with A.app.app_context():
            u = M.db.session.get(M.User, aid)
            self.assertIsNotNone(u)
            self.assertTrue(u.aktif)
            self.assertEqual(u.role, "Admin")

    def test_password_di_hash(self):
        with A.app.app_context():
            u = M.User.query.filter_by(username="admin123").one()
            self.assertNotIn("apotek123", u.password_hash)
            self.assertTrue(u.check_password("apotek123"))
            self.assertFalse(u.check_password("lain"))


# ============================================================================
class TestEdgeCase(Dasar):
    def setUp(self):
        super().setUp()
        self.login()

    def test_periode_tanpa_obat_tidak_membuat_500(self):
        self.post("/periode/tambah", {"nama": "Uji Kosong"})  # otomatis jadi periode aktif
        for u in HALAMAN:
            self.assertEqual(self.c.get(u).status_code, 200, u)
        self.assertEqual(self.c.post("/api/simulasi", json={"mode": "bebas", "bobot": {}},
                                     headers={"X-CSRF-Token": self.tok}).status_code, 400)
        r = self.c.get("/report/unduh")
        self.assertIn(r.status_code, (200, 302))
        with A.app.app_context():
            pid = M.Periode.query.filter_by(nama="Uji Kosong").one().id
        self.post(f"/periode/{pid}/hapus")

    def test_satu_obat_saja(self):
        self.post("/periode/tambah", {"nama": "Uji Satu"})
        with A.app.app_context():
            pid = M.Periode.query.filter_by(nama="Uji Satu").one().id
        self.post("/data-obat/tambah", {"periode_id": str(pid), "nama": "Sendirian", "satuan": "Strip",
                                        "harga_beli": "1000", "order_bulan": "10", "keluar_bulan": "5"})
        for u in HALAMAN:
            self.assertLess(self.c.get(u).status_code, 500, u)
        self.post(f"/periode/{pid}/hapus")

    def test_halaman_404_dan_id_tidak_ada(self):
        self.assertEqual(self.c.get("/tidak-ada").status_code, 404)
        self.assertEqual(self.post("/data-obat/999999/hapus").status_code, 404)
        self.assertEqual(self.post("/periode/999999/edit", {"nama": "x"}).status_code, 404)
        self.assertEqual(self.c.get("/upload/999999/ringkasan").status_code, 404)


# ============================================================================
class TestDrillDown(Dasar):
    """Dashboard Tahap 7: Drill Down bertingkat (hanya-baca)."""

    def setUp(self):
        super().setUp()
        self.login()

    def drill(self, jenis, kunci, periode=None, c=None):
        u = f"/api/dashboard/drill?jenis={jenis}&kunci={kunci}"
        if periode:
            u += f"&periode={periode}"
        return (c or self.c).get(u)

    def data_periode(self):
        with A.app.app_context():
            p = self.periode_pertama()
            return p.id, [o.id for o in M.obat_periode(p.id)]

    def test_butuh_login(self):
        anon = A.app.test_client()
        r = anon.get("/api/dashboard/drill?jenis=kpi&kunci=obat")
        self.assertEqual(r.status_code, 302)
        self.assertIn("/login", r.headers["Location"])

    def test_dashboard_memuat_elemen_drill_dan_whatif(self):
        h = self.c.get("/dashboard").get_data(as_text=True)
        for frag in ('data-drill="kpi"', 'data-drill="kategori"', 'data-drill="obat"', 'id="dlg-drill"',
                     'id="whatif"', 'id="data-analisis"', "dashboard_drill.js", "dashboard_whatif.js"):
            self.assertIn(frag, h, frag)

    def test_kpi_semua_jenis(self):
        for kunci in ("obat", "omset", "laba", "stok"):
            r = self.drill("kpi", kunci)
            self.assertEqual(r.status_code, 200, kunci)
            j = r.get_json()
            self.assertEqual(j["jenis"], "kpi")
            self.assertEqual(j["jumlah"], len(j["obat"]))
        self.assertEqual(self.drill("kpi", "obat").get_json()["jumlah"], 50)

    def test_kpi_omset_terurut_dan_porsi_satu(self):
        j = self.drill("kpi", "omset").get_json()
        nilai = [o["metrik"] for o in j["obat"]]
        self.assertEqual(nilai, sorted(nilai, reverse=True))
        self.assertAlmostEqual(sum(o["porsi"] for o in j["obat"]), 1.0, places=6)
        self.assertAlmostEqual(j["total"], sum(nilai), places=3)
        self.assertTrue(all(o["peringkat"] for o in j["obat"]))

    def test_kpi_stok_hanya_yang_habis_atau_minus(self):
        j = self.drill("kpi", "stok").get_json()
        self.assertTrue(all(o["metrik"] <= 0 for o in j["obat"]))
        with A.app.app_context():
            habis = sum(1 for o in M.obat_periode(self.periode_pertama().id) if (o.sisa_stok or 0) <= 0)
        self.assertEqual(j["jumlah"], habis)

    def test_kategori_dan_kriteria(self):
        total = 0
        for k in ("Prioritas Tinggi", "Prioritas Sedang", "Prioritas Rendah"):
            r = self.drill("kategori", k.replace(" ", "%20"))
            self.assertEqual(r.status_code, 200, k)
            j = r.get_json()
            total += j["jumlah"]
            self.assertTrue(all(o["kategori"] == k for o in j["obat"]))
        self.assertEqual(total, 50)
        j = self.drill("kriteria", "C2").get_json()
        self.assertEqual(j["kode"], "C2")
        self.assertEqual(len(j["obat"]), 50)
        kontrib = [o["kontribusi"] for o in j["obat"]]
        self.assertEqual(kontrib, sorted(kontrib, reverse=True))
        self.assertAlmostEqual(sum(o["bobot_persen"] for o in
                                   [self.drill("kriteria", f"C{i}").get_json() for i in range(1, 6)]), 100.0, places=6)

    def test_detail_obat_rincian_dan_riwayat(self):
        _, ids = self.data_periode()
        j = self.drill("obat", ids[0]).get_json()
        s = j["skor"]
        self.assertEqual(len(s["komponen"]), 5)
        self.assertAlmostEqual(sum(k["kontribusi"] for k in s["komponen"]), s["skor"], places=9)
        self.assertGreaterEqual(len(j["catatan"]), 1)
        self.assertEqual(j["riwayat"]["asal"]["sumber"], "dasar")
        self.assertTrue(any(r["ini"] for r in j["riwayat"]["periode"]))
        self.assertIn("atribut", j)
        # skor konsisten dengan peringkat yang tersimpan di database
        with A.app.app_context():
            tersimpan = M.db.session.get(M.Obat, ids[0]).hasil_saw
            self.assertEqual(s["peringkat"], tersimpan.peringkat)
            self.assertAlmostEqual(s["skor"], tersimpan.skor, places=9)

    def test_detail_obat_milik_periode_lain_ditolak(self):
        pid, ids = self.data_periode()
        self.post("/periode/tambah", {"nama": "Uji Drill Lain"})
        with A.app.app_context():
            baru = M.Periode.query.filter_by(nama="Uji Drill Lain").one().id
        try:
            self.assertEqual(self.drill("obat", ids[0], periode=baru).status_code, 404)
            self.assertEqual(self.drill("obat", ids[0], periode=pid).status_code, 200)
        finally:
            self.post(f"/periode/{baru}/hapus")

    def test_parameter_tidak_valid(self):
        kasus = [("zzz", "1", 400), ("kpi", "zzz", 400), ("kategori", "Nope", 404), ("kriteria", "C99", 404),
                 ("obat", "abc", 400), ("obat", "999999", 404)]
        for jenis, kunci, kode in kasus:
            r = self.drill(jenis, kunci)
            self.assertEqual(r.status_code, kode, (jenis, kunci))
            self.assertIn("error", r.get_json())
        self.assertEqual(self.drill("kpi", "obat", periode="zz").status_code, 400)
        self.assertEqual(self.drill("kpi", "obat", periode="999999").status_code, 404)

    def test_periode_terpilih_hanya_lihat_dan_sesi_tidak_berubah(self):
        self.post("/periode/tambah", {"nama": "Uji Lihat"})   # otomatis menjadi periode aktif
        with A.app.app_context():
            baru = M.Periode.query.filter_by(nama="Uji Lihat").one().id
            pertama = self.periode_pertama().id
        try:
            h = self.c.get(f"/dashboard?periode={pertama}").get_data(as_text=True)
            self.assertIn("hanya-lihat", h)
            self.assertIn(f'data-periode="{pertama}"', h)
            with self.c.session_transaction() as sesi:
                self.assertEqual(sesi.get("periode_id"), baru)       # periode aktif tidak berubah
            j = self.drill("kpi", "obat", periode=pertama).get_json()
            self.assertEqual(j["jumlah"], 50)
            self.assertEqual(j["periode"]["id"], pertama)
            self.assertEqual(self.drill("kpi", "obat").get_json()["jumlah"], 0)   # tanpa param = periode aktif
            self.assertEqual(self.drill("kategori", "Prioritas%20Tinggi").status_code, 400)  # periode kosong
            self.assertEqual(self.c.get("/dashboard?periode=999999").status_code, 200)       # id ngawur -> aktif
        finally:
            self.post(f"/periode/{baru}/hapus")

    def test_pilih_periode_aktif_membuang_param_periode(self):
        with A.app.app_context():
            pid = self.periode_pertama().id
        r = self.post("/periode/aktif", {"periode_id": str(pid), "next": "/dashboard?periode=999&x=1"})
        self.assertEqual(r.status_code, 302)
        self.assertEqual(r.headers["Location"], "/dashboard?x=1")

    def test_owner_boleh_membaca(self):
        o = A.app.test_client()
        self.login("owner123", "owner123", c=o)
        self.assertEqual(self.drill("kpi", "laba", c=o).status_code, 200)
        self.assertEqual(self.drill("kriteria", "C1", c=o).status_code, 200)


# ============================================================================
class TestWhatIf(Dasar):
    """Dashboard Tahap 7: What-If Analysis (eksploratif; tidak boleh mengubah data)."""
    URL = "/api/dashboard/whatif"

    def setUp(self):
        super().setUp()
        self.login()

    def sim(self, body, token=True, c=None):
        h = {"X-CSRF-Token": self.tok} if token else {}
        return (c or self.c).post(self.URL, json=body, headers=h)

    def snapshot(self):
        with A.app.app_context():
            pid = self.periode_pertama().id
            obat = [(o.id, o.harga_beli, o.order_bulan, o.keluar_bulan) for o in M.obat_periode(pid)]
            hasil = sorted((h.obat_id, h.peringkat, round(h.skor, 12)) for h in M.HasilSAW.query.filter_by(periode_id=pid))
            return obat, hasil

    def test_baseline_identik_dan_cocok_dengan_hasil_tersimpan(self):
        j = self.sim({}).get_json()
        self.assertTrue(j["identik"])
        self.assertEqual(j["berubah"], 0)
        self.assertEqual(len(j["baris"]), 50)
        with A.app.app_context():
            tersimpan = {h.obat_id: h.peringkat for h in M.HasilSAW.query.filter_by(periode_id=self.periode_pertama().id)}
        for b in j["baris"]:
            self.assertEqual(b["peringkat_dasar"], tersimpan[b["id"]])
            self.assertEqual(b["arah"], "tetap")

    def test_ubah_bobot_menghitung_ulang_dan_tidak_menyimpan(self):
        sebelum = self.snapshot()
        j = self.sim({"bobot": {"C1": 10, "C2": 10, "C3": 40, "C4": 30, "C5": 10}}).get_json()
        self.assertFalse(j["identik"])
        self.assertGreater(j["berubah"], 0)
        self.assertAlmostEqual(j["total_bobot"], 1.0, places=9)
        r = j["ringkasan"]
        self.assertEqual(r["naik"] + r["turun"] + r["tetap"], 50)
        self.assertEqual([b["peringkat_baru"] for b in j["baris"]], list(range(1, 51)))
        for b in j["baris"]:
            self.assertEqual(b["selisih_peringkat"], b["peringkat_dasar"] - b["peringkat_baru"])
            self.assertAlmostEqual(b["selisih_skor"], b["skor_baru"] - b["skor_dasar"], places=9)
        self.assertEqual(self.snapshot(), sebelum)   # data obat & hasil tersimpan tidak berubah

    def test_konsisten_dengan_api_simulasi_lama(self):
        bobot = {"C1": 30, "C2": 30, "C3": 10, "C4": 10, "C5": 20}
        baru = self.sim({"bobot": bobot}).get_json()
        lama = self.c.post("/api/simulasi", json={"mode": "bebas", "bobot": bobot},
                           headers={"X-CSRF-Token": self.tok}).get_json()
        a = {b["id"]: b["peringkat_baru"] for b in baru["baris"]}
        b = {x["id"]: x["peringkat_baru"] for x in lama["baris"]}
        self.assertEqual(a, b)

    def test_ubah_nilai_obat_hanya_di_simulasi(self):
        sebelum = self.snapshot()
        obat_id = sebelum[0][5][0]
        j = self.sim({"ubah": [{"obat_id": obat_id, "kode": "C2", "mode": "persen", "nilai": "50,5"}]}).get_json()
        u = j["ubah"][0]
        self.assertAlmostEqual(u["nilai_baru"], u["nilai_lama"] * 1.505, places=6)
        self.assertTrue(next(b for b in j["baris"] if b["id"] == obat_id)["diubah"])
        j2 = self.sim({"ubah": [{"obat_id": obat_id, "kode": "C1", "mode": "nilai", "nilai": 12345}]}).get_json()
        self.assertEqual(j2["ubah"][0]["nilai_baru"], 12345)
        self.assertEqual(self.snapshot(), sebelum)

    def test_normalisasi_nonaktif_total_harus_100(self):
        r = self.sim({"normalisasi": False, "bobot": {"C1": 50, "C2": 50, "C3": 50, "C4": 0, "C5": 0}})
        self.assertEqual(r.status_code, 400)
        self.assertIn("100%", r.get_json()["error"])
        ok = self.sim({"normalisasi": False, "bobot": {"C1": 40, "C2": 30, "C3": 10, "C4": 10, "C5": 10}})
        self.assertEqual(ok.status_code, 200)

    def test_input_tidak_valid_ditolak(self):
        dasar = {"obat_id": 1, "kode": "C1", "mode": "persen", "nilai": 10}
        kasus = [{"bobot": "x"}, {"bobot": {"C1": "abc"}}, {"bobot": {"C1": -5}}, {"bobot": {"C1": True}},
                 {"bobot": {"C1": 0, "C2": 0, "C3": 0, "C4": 0, "C5": 0}},
                 {"ubah": "x"}, {"ubah": [1]}, {"ubah": [{**dasar, "obat_id": "zz"}]},
                 {"ubah": [{**dasar, "obat_id": 999999}]}, {"ubah": [{**dasar, "kode": "C99"}]},
                 {"ubah": [{**dasar, "mode": "kali"}]}, {"ubah": [{**dasar, "nilai": None}]},
                 {"ubah": [{**dasar, "nilai": 5000}]}, {"ubah": [{**dasar, "nilai": -101}]},
                 {"ubah": [{**dasar, "mode": "nilai", "nilai": -1}]}, {"ubah": [dasar, dasar]},
                 {"ubah": [dasar] * 26}]
        for body in kasus:
            r = self.sim(body)
            self.assertEqual(r.status_code, 400, body)
            self.assertIn("error", r.get_json())
        self.assertEqual(self.sim({"periode": "zz"}).status_code, 400)
        self.assertEqual(self.sim({"periode": 999999}).status_code, 404)

    def test_csrf_dan_login_wajib(self):
        self.assertEqual(self.sim({}, token=False).status_code, 400)
        anon = A.app.test_client()
        r = anon.post(self.URL, json={})
        self.assertIn(r.status_code, (302, 400))
        self.assertNotEqual(r.status_code, 200)

    def test_owner_boleh_simulasi_tanpa_efek_samping(self):
        sebelum = self.snapshot()
        o = A.app.test_client()
        self.login("owner123", "owner123", c=o)
        with o.session_transaction() as s:
            tok = s["_csrf"]
        r = o.post(self.URL, json={"bobot": {"C1": 60}}, headers={"X-CSRF-Token": tok})
        self.assertEqual(r.status_code, 200)
        self.assertEqual(self.snapshot(), sebelum)

    def test_periode_tanpa_data_memberi_400(self):
        self.post("/periode/tambah", {"nama": "Uji WI Kosong"})
        with A.app.app_context():
            pid = M.Periode.query.filter_by(nama="Uji WI Kosong").one().id
        try:
            r = self.sim({"periode": pid})
            self.assertEqual(r.status_code, 400)
            self.assertIn("error", r.get_json())
            self.assertEqual(self.c.get("/dashboard").status_code, 200)
        finally:
            self.post(f"/periode/{pid}/hapus")

    def test_periode_terpilih_dipakai_untuk_simulasi(self):
        with A.app.app_context():
            pid = self.periode_pertama().id
        j = self.sim({"periode": pid}).get_json()
        self.assertEqual(j["periode"]["id"], pid)
        self.assertEqual(len(j["baris"]), 50)


class TestInsight(Dasar):
    """Kesimpulan tertulis per peringkat pada Perangkingan, panel drill, Report, dan Excel."""

    def setUp(self):
        super().setUp()
        self.login()

    def test_insight_periode_di_dashboard_perangkingan_dan_report(self):
        for url in ("/dashboard", "/perangkingan", "/report"):
            h = self.c.get(url).get_data(as_text=True)
            self.assertIn("Temuan penting", h, url)
            self.assertIn("Saran tindakan", h, url)
            self.assertIn("Utamakan pengadaan untuk 17 obat Prioritas Tinggi", h, url)
        for url in ("/dashboard", "/perangkingan"):
            h = self.c.get(url).get_data(as_text=True)
            self.assertIn('id="insight-periode"', h, url)
            self.assertIn("sistem menilai 50 obat dengan 5 kriteria", h, url)
            self.assertIn("konsisten (CR 0,0211 dengan batas 0,1)", h, url)
            self.assertIn("17 obat Prioritas Tinggi, 17 obat Prioritas Sedang, dan 16 obat Prioritas Rendah", h, url)

    def test_insight_periode_mengikuti_periode_yang_dilihat(self):
        self.post("/periode/tambah", {"nama": "Uji Insight Lain"})
        with A.app.app_context():
            baru = M.Periode.query.filter_by(nama="Uji Insight Lain").one().id
            pertama = self.periode_pertama().id
        try:
            h = self.c.get(f"/dashboard?periode={pertama}").get_data(as_text=True)
            self.assertIn("Pada Periode Dasar (Acuan), sistem menilai 50 obat", h)
            self.assertNotIn("Uji Insight Lain, sistem menilai", h)
        finally:
            self.post(f"/periode/{baru}/hapus")

    def test_periode_kosong_tanpa_blok_insight(self):
        self.post("/periode/tambah", {"nama": "Uji Insight Kosong"})
        with A.app.app_context():
            baru = M.Periode.query.filter_by(nama="Uji Insight Kosong").one().id
        try:
            for url in ("/dashboard", "/report"):
                r = self.c.get(url)
                self.assertEqual(r.status_code, 200, url)
                self.assertNotIn('id="insight-periode"', r.get_data(as_text=True), url)
        finally:
            self.post(f"/periode/{baru}/hapus")

    def test_excel_memuat_bagian_insight_periode(self):
        from io import BytesIO
        import openpyxl
        ws = openpyxl.load_workbook(BytesIO(self.c.get("/report/unduh").data))["Ringkasan"]
        teks = [c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)]
        self.assertIn("5. Insight Periode", teks)
        self.assertIn("Temuan penting", teks)
        self.assertIn("Saran tindakan", teks)
        self.assertTrue(any("sistem menilai 50 obat dengan 5 kriteria" in t for t in teks))

    def test_perangkingan_memuat_kesimpulan_tiap_peringkat(self):
        h = self.c.get("/perangkingan").get_data(as_text=True)
        self.assertIn("Kesimpulan peringkat", h)
        self.assertEqual(h.count('class="baris-insight"'), 50)
        self.assertEqual(h.count('class="insight-toggle"'), 50)
        self.assertIn("Vit C LPI menempati peringkat pertama dari 50 obat dengan skor V 0,7344", h)
        self.assertIn("Rekomendasi:", h)
        self.assertIn('id="insight-buka"', h)

    def test_pencarian_tabel_tidak_tercampur_isi_kesimpulan(self):
        h = self.c.get("/perangkingan").get_data(as_text=True)
        self.assertIn('data-teks="1 Vit C LPI', h)   # pencarian memakai data-teks, bukan teks kesimpulan

    def test_nama_obat_html_di_kesimpulan_ter_escape(self):
        nama = "<b>Uji</b> Insight"
        self.post("/data-obat/tambah", {"nama": nama, "satuan": "dus", "harga_beli": "10000",
                                        "order_bulan": "5", "keluar_bulan": "4", "sumber": "tambahan"})
        with A.app.app_context():
            oid = M.Obat.query.filter_by(nama=nama).one().id
        try:
            h = self.c.get("/perangkingan").get_data(as_text=True)
            self.assertNotIn(nama, h)
            self.assertIn("&lt;b&gt;Uji&lt;/b&gt; Insight", h)
        finally:
            self.post(f"/data-obat/{oid}/hapus")

    def test_drill_obat_menyertakan_insight(self):
        with A.app.app_context():
            oid = M.obat_periode(self.periode_pertama().id)[0].id
        j = self.c.get(f"/api/dashboard/drill?jenis=obat&kunci={oid}").get_json()
        ins = j["insight"]
        self.assertIsNotNone(ins)
        self.assertEqual(ins["peringkat"], j["skor"]["peringkat"])
        self.assertAlmostEqual(ins["skor"], j["skor"]["skor"], places=9)
        self.assertGreaterEqual(len(ins["kalimat"]), 4)
        self.assertEqual(ins["tindakan"], j["skor"]["rekomendasi"])

    def test_report_memuat_bagian_kesimpulan(self):
        h = self.c.get("/report").get_data(as_text=True)
        self.assertIn("Kesimpulan per peringkat", h)
        self.assertEqual(h.count('class="kesimpulan-item"'), 50)
        self.assertIn("Catatan metode", h)

    def test_excel_memuat_kolom_kesimpulan(self):
        from io import BytesIO
        import openpyxl
        r = self.c.get("/report/unduh")
        self.assertEqual(r.status_code, 200)
        ws = openpyxl.load_workbook(BytesIO(r.data))["Ringkasan"]
        teks = [c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)]
        self.assertIn("Kesimpulan peringkat", teks)
        self.assertTrue(any("menempati peringkat pertama dari 50 obat" in t for t in teks))
        berisi = [t for t in teks if " dari 50 obat dengan skor V " in t or " dari 50 dengan skor V " in t
                  or "peringkat terakhir (50 dari 50)" in t]
        self.assertGreaterEqual(len(berisi), 50)


if __name__ == "__main__":
    unittest.main(verbosity=2)
