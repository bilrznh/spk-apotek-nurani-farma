"""
Uji mesin Drill Down & What-If (spk_engine) - murni Python, TANPA database/Flask.

Jalankan dari folder proyek:
    python -m unittest tests.test_spk_engine -v
"""
import copy
import math
import os
import sys
import unittest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

import excel_handler as X  # noqa: E402
import spk_engine as eng  # noqa: E402

FILE_ACUAN = os.path.join(os.path.dirname(__file__), "..", "data", "Perhitungan_AHP_SAW_Revisiii.xlsx")


def _hasil_acuan() -> dict:
    d = X.baca_excel(FILE_ACUAN)
    assert not d["fatal"]
    obat = []
    for i, o in enumerate(d["obat"], start=1):
        t = eng.hitung_turunan(o["harga_beli"], o["order_bulan"], o["keluar_bulan"], d["markup"])
        obat.append({"id": 100 + i, "no": i, "nama": o["nama"], "satuan": o.get("satuan"),
                     "harga_beli": o["harga_beli"], "order_bulan": o["order_bulan"],
                     "keluar_bulan": o["keluar_bulan"], **t})
    kr = [{k: v for k, v in x.items() if k in ("kode", "nama", "tipe", "atribut", "sumber", "alasan")}
          for x in (d["kriteria"] or eng.KRITERIA_DEFAULT)]
    pb = d["perbandingan"] or {(a, b): v for a, b, v, _ in eng.PERBANDINGAN_DEFAULT}
    return eng.jalankan_spk(obat, kr, pb)


class Dasar(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.hasil = _hasil_acuan()
        cls.kodes = cls.hasil["kodes"]
        cls.dasar_persen = [w * 100 for w in cls.hasil["saw"]["bobot"]]

    def setUp(self):
        self._salinan = copy.deepcopy(self.hasil)

    def tearDown(self):
        # fungsi drill/what-if tidak boleh mengubah hasil perhitungan aktual
        self.assertEqual(self.hasil, self._salinan)


# ============================================================================
class TestDrillKriteria(Dasar):
    def test_semua_kriteria(self):
        for j, kode in enumerate(self.kodes):
            d = eng.rincian_kriteria(self.hasil, kode)
            self.assertEqual(d["kode"], kode)
            self.assertAlmostEqual(d["bobot"], self.hasil["saw"]["bobot"][j], places=12)
            self.assertEqual(len(d["obat"]), 50)
            # urut menurut kontribusi terbesar
            kontrib = [o["kontribusi"] for o in d["obat"]]
            self.assertEqual(kontrib, sorted(kontrib, reverse=True))
            self.assertEqual([o["peringkat_kriteria"] for o in d["obat"]], list(range(1, 51)))
            # kontribusi = bobot x r
            for o in d["obat"]:
                self.assertAlmostEqual(o["kontribusi"], d["bobot"] * o["r"], places=12)

    def test_statistik_dan_aturan(self):
        d = eng.rincian_kriteria(self.hasil, "C3")          # Cost
        self.assertEqual(d["tipe"], "Cost")
        self.assertIn("x min", d["aturan"])
        self.assertGreaterEqual(d["statistik"]["maks"], d["statistik"]["min"])
        dc1 = eng.rincian_kriteria(self.hasil, "C1")        # Benefit
        self.assertIn("x maks", dc1["aturan"])
        self.assertAlmostEqual(dc1["acuan"]["maks"], dc1["statistik"]["maks"], places=9)

    def test_jumlah_kontribusi_semua_kriteria_sama_dengan_total_skor(self):
        total = sum(eng.rincian_kriteria(self.hasil, k)["statistik"]["total_kontribusi"] for k in self.kodes)
        self.assertAlmostEqual(total, sum(self.hasil["saw"]["skor"]), places=9)
        porsi = sum(eng.rincian_kriteria(self.hasil, k)["statistik"]["porsi_skor_total"] for k in self.kodes)
        self.assertAlmostEqual(porsi, 1.0, places=9)

    def test_kode_tidak_dikenal(self):
        with self.assertRaises(KeyError):
            eng.rincian_kriteria(self.hasil, "C99")


class TestDrillKategori(Dasar):
    def test_jumlah_dan_urutan(self):
        total = 0
        for nama, _ in eng.KATEGORI_PRIORITAS:
            d = eng.rincian_kategori(self.hasil, nama)
            total += d["jumlah"]
            self.assertEqual(d["total"], 50)
            self.assertEqual(len(d["obat"]), d["jumlah"])
            self.assertTrue(all(o["kategori"] == nama for o in d["obat"]))
            ranks = [o["peringkat"] for o in d["obat"]]
            self.assertEqual(ranks, sorted(ranks))
            self.assertAlmostEqual(sum(k["porsi"] for k in d["komponen"]), 1.0, places=9)
        self.assertEqual(total, 50)

    def test_prioritas_tinggi_memuat_peringkat_teratas(self):
        d = eng.rincian_kategori(self.hasil, "Prioritas Tinggi")
        self.assertEqual(d["peringkat_awal"], 1)
        self.assertGreater(d["skor_maks"], d["skor_min"])

    def test_kategori_tidak_dikenal(self):
        with self.assertRaises(KeyError):
            eng.rincian_kategori(self.hasil, "Prioritas Super")


class TestDrillObat(Dasar):
    def test_komponen_menjumlah_ke_skor(self):
        for alt in self.hasil["alternatif"]:
            d = eng.rincian_skor_obat(self.hasil, alt["id"])
            self.assertAlmostEqual(sum(k["kontribusi"] for k in d["komponen"]), d["skor"], places=12)
            self.assertAlmostEqual(sum(k["porsi"] for k in d["komponen"]), 1.0, places=9)
            self.assertEqual(len(d["komponen"]), len(self.kodes))

    def test_cocok_dengan_ranking(self):
        r = self.hasil["ranking"][7]
        d = eng.rincian_skor_obat(self.hasil, r["id"])
        self.assertEqual(d["peringkat"], r["peringkat"])
        self.assertAlmostEqual(d["skor"], r["skor"], places=12)
        self.assertEqual(d["kategori"], r["kategori"])
        self.assertEqual(d["nama"], r["nama"])

    def test_tetangga_peringkat(self):
        puncak = eng.rincian_skor_obat(self.hasil, self.hasil["ranking"][0]["id"])
        self.assertIsNone(puncak["atas"])
        self.assertEqual(puncak["bawah"]["peringkat"], 2)
        dasar = eng.rincian_skor_obat(self.hasil, self.hasil["ranking"][-1]["id"])
        self.assertIsNone(dasar["bawah"])
        self.assertEqual(dasar["atas"]["peringkat"], 49)
        tengah = eng.rincian_skor_obat(self.hasil, self.hasil["ranking"][9]["id"])
        self.assertEqual((tengah["atas"]["peringkat"], tengah["bawah"]["peringkat"]), (9, 11))
        self.assertGreaterEqual(tengah["atas"]["selisih_skor"], 0)

    def test_aturan_normalisasi_per_tipe(self):
        d = eng.rincian_skor_obat(self.hasil, self.hasil["alternatif"][0]["id"])
        for k in d["komponen"]:
            if k["tipe"] == "Benefit":
                self.assertEqual(k["aturan"], "x ÷ x maks")
            else:
                self.assertIn(k["aturan"], ("x min ÷ x", "x ≤ 0 → r = 1"))

    def test_id_tidak_ada(self):
        with self.assertRaises(KeyError):
            eng.rincian_skor_obat(self.hasil, 424242)


# ============================================================================
class TestPreset(Dasar):
    def test_preset_total_100_dan_kunci(self):
        ps = eng.preset_bobot(self.hasil)
        self.assertEqual([p["kunci"] for p in ps], ["aktual", "efisiensi", "prioritas", "seimbang"])
        for p in ps:
            self.assertAlmostEqual(sum(p["bobot_persen"]), 100.0, places=9)
            self.assertEqual(len(p["bobot_persen"]), len(self.kodes))
            self.assertTrue(p["tersedia"], p["kunci"])

    def test_preset_aktual_sama_dengan_bobot_ahp(self):
        aktual = eng.preset_bobot(self.hasil)[0]["bobot_persen"]
        for a, b in zip(aktual, self.dasar_persen):
            self.assertAlmostEqual(a, b, places=9)
        sim = eng.simulasi_whatif(self.hasil, [x / 100 for x in aktual])
        self.assertEqual(sim["berubah"], 0)
        self.assertTrue(sim["identik"])

    def test_efisiensi_menaikkan_bobot_cost(self):
        ps = {p["kunci"]: p for p in eng.preset_bobot(self.hasil)}
        tipe = self.hasil["saw"]["tipe"]
        for j, t in enumerate(tipe):
            if t == "Cost":
                self.assertGreater(ps["efisiensi"]["bobot_persen"][j], self.dasar_persen[j])
            else:
                self.assertLess(ps["efisiensi"]["bobot_persen"][j], self.dasar_persen[j])

    def test_prioritas_menaikkan_dua_bobot_terbesar(self):
        ps = {p["kunci"]: p for p in eng.preset_bobot(self.hasil)}
        atas = sorted(range(len(self.kodes)), key=lambda j: -self.dasar_persen[j])[:2]
        for j in atas:
            self.assertGreater(ps["prioritas"]["bobot_persen"][j], self.dasar_persen[j])

    def test_seimbang_sama_rata(self):
        seimbang = eng.preset_bobot(self.hasil)[-1]["bobot_persen"]
        self.assertTrue(all(abs(x - 20.0) < 1e-9 for x in seimbang))

    def test_preset_tidak_tersedia_bila_semua_benefit(self):
        h = copy.deepcopy(self.hasil)
        h["saw"]["tipe"] = ["Benefit"] * len(self.kodes)
        efisiensi = {p["kunci"]: p for p in eng.preset_bobot(h)}["efisiensi"]
        self.assertFalse(efisiensi["tersedia"])
        self.assertIn("Cost", efisiensi["alasan"])


# ============================================================================
class TestWhatIfBobot(Dasar):
    def test_bobot_dasar_tidak_mengubah_apa_pun(self):
        sim = eng.simulasi_whatif(self.hasil)
        self.assertTrue(sim["identik"])
        self.assertEqual(sim["berubah"], 0)
        for b in sim["baris"]:
            self.assertEqual(b["arah"], "tetap")
            self.assertEqual(b["selisih_peringkat"], 0)
            self.assertAlmostEqual(b["selisih_skor"], 0.0, places=9)
            self.assertFalse(b["kategori_berubah"])
        self.assertFalse(sim["ringkasan"]["puncak_berubah"])

    def test_konsisten_dengan_simulasi_bobot_lama(self):
        """Tanpa ubah nilai, hasilnya harus identik dengan simulasi_bobot() yang sudah ada."""
        mentah = [30, 30, 10, 10, 20]
        lama = eng.simulasi_bobot(self.hasil, [x / 100 for x in mentah])
        baru = eng.simulasi_whatif(self.hasil, [x / 100 for x in mentah])
        a = {b["id"]: (b["peringkat_baru"], round(b["skor_baru"], 12)) for b in lama["baris"]}
        b = {x["id"]: (x["peringkat_baru"], round(x["skor_baru"], 12)) for x in baru["baris"]}
        self.assertEqual(a, b)
        self.assertEqual(lama["berubah"], baru["berubah"])

    def test_skenario_efisiensi_mengubah_peringkat(self):
        p = {x["kunci"]: x for x in eng.preset_bobot(self.hasil)}["efisiensi"]
        sim = eng.simulasi_whatif(self.hasil, [x / 100 for x in p["bobot_persen"]])
        self.assertGreater(sim["berubah"], 0)
        r = sim["ringkasan"]
        self.assertEqual(r["naik"] + r["turun"] + r["tetap"], 50)
        self.assertEqual(r["naik"] + r["turun"], sim["berubah"])
        # peringkat simulasi adalah permutasi 1..N dan baris terurut
        ranks = [b["peringkat_baru"] for b in sim["baris"]]
        self.assertEqual(ranks, list(range(1, 51)))

    def test_arah_dan_selisih_konsisten(self):
        sim = eng.simulasi_whatif(self.hasil, [0.1, 0.1, 0.4, 0.3, 0.1])
        for b in sim["baris"]:
            self.assertEqual(b["selisih_peringkat"], b["peringkat_dasar"] - b["peringkat_baru"])
            self.assertEqual(b["arah"], "naik" if b["selisih_peringkat"] > 0 else
                             ("turun" if b["selisih_peringkat"] < 0 else "tetap"))
            self.assertAlmostEqual(b["selisih_skor"], b["skor_baru"] - b["skor_dasar"], places=9)

    def test_normalisasi_otomatis(self):
        sim = eng.simulasi_whatif(self.hasil, [1, 1, 1, 1, 1], normalisasi=True)
        self.assertAlmostEqual(sim["total_bobot"], 1.0, places=12)
        self.assertAlmostEqual(sim["total_input_persen"], 500.0, places=9)
        for w in sim["bobot_baru_persen"]:
            self.assertAlmostEqual(w, 20.0, places=9)

    def test_tanpa_normalisasi_total_harus_100(self):
        with self.assertRaises(ValueError) as cm:
            eng.simulasi_whatif(self.hasil, [0.3, 0.3, 0.3, 0.3, 0.3], normalisasi=False)
        self.assertIn("100%", str(cm.exception))
        ok = eng.simulasi_whatif(self.hasil, [0.4, 0.2, 0.2, 0.1, 0.1], normalisasi=False)
        self.assertAlmostEqual(ok["total_bobot"], 1.0, places=12)
        # toleransi pembulatan +-0,05%
        eng.simulasi_whatif(self.hasil, [0.3333, 0.3333, 0.3333, 0.0, 0.0], normalisasi=False)

    def test_bobot_tidak_valid(self):
        for bad in ([1, 1, 1], [1, 1, 1, 1, -1], [0, 0, 0, 0, 0], [1, 1, 1, 1, float("nan")],
                    [1, 1, 1, 1, float("inf")], [1, 1, 1, 1, "abc"]):
            with self.assertRaises(ValueError, msg=str(bad)):
                eng.simulasi_whatif(self.hasil, bad)


class TestWhatIfNilaiObat(Dasar):
    def _obat_tengah(self):
        return self.hasil["ranking"][24]

    def test_naik_persen_menaikkan_skor_benefit(self):
        o = self._obat_tengah()
        sim = eng.simulasi_whatif(self.hasil, None, [{"obat_id": o["id"], "kode": "C2", "mode": "persen", "nilai": 300}])
        b = next(x for x in sim["baris"] if x["id"] == o["id"])
        self.assertTrue(b["diubah"])
        self.assertGreater(b["skor_baru"], b["skor_dasar"])
        self.assertGreaterEqual(b["selisih_peringkat"], 0)
        self.assertEqual(len(sim["ubah"]), 1)
        self.assertAlmostEqual(sim["ubah"][0]["nilai_baru"], sim["ubah"][0]["nilai_lama"] * 4, places=6)
        self.assertFalse(sim["identik"])

    def test_cost_lebih_murah_menaikkan_skor(self):
        o = self._obat_tengah()
        sim = eng.simulasi_whatif(self.hasil, None, [{"obat_id": o["id"], "kode": "C4", "mode": "persen", "nilai": -50}])
        b = next(x for x in sim["baris"] if x["id"] == o["id"])
        self.assertGreater(b["skor_baru"], b["skor_dasar"])

    def test_mode_nilai_absolut(self):
        o = self._obat_tengah()
        sim = eng.simulasi_whatif(self.hasil, None, [{"obat_id": o["id"], "kode": "C1", "mode": "nilai", "nilai": 99999}])
        self.assertEqual(sim["ubah"][0]["nilai_baru"], 99999)
        b = next(x for x in sim["baris"] if x["id"] == o["id"])
        self.assertLessEqual(b["peringkat_baru"], b["peringkat_dasar"])
        # obat lain ikut terpengaruh karena x_maks berubah -> skor mereka turun / tidak naik
        lain = [x for x in sim["baris"] if x["id"] != o["id"]]
        self.assertTrue(all(x["skor_baru"] <= x["skor_dasar"] + 1e-12 for x in lain))

    def test_perubahan_nol_persen_tidak_mengubah(self):
        o = self._obat_tengah()
        sim = eng.simulasi_whatif(self.hasil, None, [{"obat_id": o["id"], "kode": "C3", "mode": "persen", "nilai": 0}])
        self.assertEqual(sim["berubah"], 0)

    def test_validasi_ubah(self):
        o = self._obat_tengah()["id"]
        dasar = {"obat_id": o, "kode": "C1", "mode": "persen", "nilai": 10}
        gagal = [
            {**dasar, "obat_id": 424242},
            {**dasar, "kode": "C99"},
            {**dasar, "mode": "kali"},
            {**dasar, "nilai": "abc"},
            {**dasar, "nilai": float("nan")},
            {**dasar, "nilai": -101},
            {**dasar, "nilai": 1001},
            {**dasar, "mode": "nilai", "nilai": -1},
        ]
        for item in gagal:
            with self.assertRaises(ValueError, msg=str(item)):
                eng.simulasi_whatif(self.hasil, None, [item])
        with self.assertRaises(ValueError):                      # ganda
            eng.simulasi_whatif(self.hasil, None, [dasar, dasar])
        banyak = [{**dasar, "obat_id": a["id"]} for a in self.hasil["alternatif"][:eng.MAKS_UBAH_NILAI + 1]]
        with self.assertRaises(ValueError):
            eng.simulasi_whatif(self.hasil, None, banyak)

    def test_kombinasi_bobot_dan_nilai(self):
        o = self._obat_tengah()
        p = {x["kunci"]: x for x in eng.preset_bobot(self.hasil)}["efisiensi"]
        sim = eng.simulasi_whatif(self.hasil, [x / 100 for x in p["bobot_persen"]],
                                  [{"obat_id": o["id"], "kode": "C2", "mode": "persen", "nilai": 50}])
        self.assertGreater(sim["berubah"], 0)
        self.assertTrue(all(b["skor_baru"] > 0 for b in sim["baris"]))
        self.assertEqual([b["peringkat_baru"] for b in sim["baris"]], list(range(1, 51)))

    def test_kategori_dihitung_ulang(self):
        o = self.hasil["ranking"][-1]                    # peringkat terakhir
        sim = eng.simulasi_whatif(self.hasil, None, [
            {"obat_id": o["id"], "kode": "C1", "mode": "nilai", "nilai": 10 ** 6},
            {"obat_id": o["id"], "kode": "C2", "mode": "nilai", "nilai": 10 ** 9}])
        b = next(x for x in sim["baris"] if x["id"] == o["id"])
        self.assertEqual(b["kategori_dasar"], "Prioritas Rendah")
        self.assertNotEqual(b["kategori_baru"], "Prioritas Rendah")
        self.assertTrue(b["kategori_berubah"])
        self.assertGreaterEqual(sim["ringkasan"]["kategori_berubah"], 1)


# ============================================================================
class TestInsight(Dasar):
    """Kesimpulan tertulis per peringkat (eng.insight_peringkat)."""

    def test_satu_insight_per_peringkat_terurut(self):
        ins = eng.insight_peringkat(self.hasil)
        self.assertEqual(len(ins), 50)
        self.assertEqual([i["peringkat"] for i in ins], list(range(1, 51)))
        for i, rec in zip(ins, self.hasil["ranking"]):
            self.assertEqual((i["id"], i["nama"], i["kategori"]), (rec["id"], rec["nama"], rec["kategori"]))
            self.assertAlmostEqual(i["skor"], rec["skor"], places=12)

    def test_angka_pada_kalimat_sesuai_hasil(self):
        ins = eng.insight_peringkat(self.hasil)
        top = ins[0]
        self.assertIn("menempati peringkat pertama dari 50 obat", top["kesimpulan"])
        self.assertIn("skor V 0,7344", top["kesimpulan"])
        self.assertIn(top["kategori"], top["kesimpulan"])
        self.assertTrue(top["kesimpulan"].rstrip().endswith(top["tindakan"]))
        terakhir = ins[-1]
        self.assertIn("peringkat terakhir (50 dari 50)", terakhir["kesimpulan"])
        self.assertIn("tertinggal", terakhir["kesimpulan"])
        tengah = ins[24]
        self.assertIn("peringkat 25 dari 50", tengah["kesimpulan"])

    def test_penopang_adalah_kontribusi_terbesar(self):
        ins = eng.insight_peringkat(self.hasil)
        for i, rec in zip(ins, self.hasil["ranking"]):
            self.assertEqual(i["pendorong"]["kode"], rec["faktor_kuat"])
            self.assertAlmostEqual(i["pendorong"]["porsi"], rec["terbobot"][self.kodes.index(rec["faktor_kuat"])] / rec["skor"], places=12)
            self.assertIn(f"({rec['faktor_kuat']})", i["kesimpulan"])
            self.assertTrue(i["ringkas"].startswith("Ditopang "))

    def test_penahan_adalah_kehilangan_poin_terbesar(self):
        ins = eng.insight_peringkat(self.hasil)
        bobot = self.hasil["saw"]["bobot"]
        for i, rec in zip(ins, self.hasil["ranking"]):
            rugi = [bobot[j] * (1 - rec["r"][j]) for j in range(5)]
            j = max(range(5), key=lambda x: (rugi[x], -x))
            if i["penahan"]:
                self.assertEqual(i["penahan"]["kode"], self.kodes[j])
                self.assertAlmostEqual(i["penahan"]["kehilangan"], rugi[j], places=12)

    def test_tetangga_dan_selisih_skor(self):
        ins = eng.insight_peringkat(self.hasil)
        rk = self.hasil["ranking"]
        i = ins[9]
        self.assertIn(f"peringkat 9 ({rk[8]['nama']})", i["kesimpulan"])
        self.assertIn(f"peringkat 11 ({rk[10]['nama']})", i["kesimpulan"])
        self.assertIn(("%.4f" % (rk[8]["skor"] - rk[9]["skor"])).replace(".", ","), i["kesimpulan"])
        self.assertIn("unggul", ins[0]["kesimpulan"])

    def test_selisih_tipis_diberi_peringatan_posisi(self):
        ins = eng.insight_peringkat(self.hasil)
        rk = self.hasil["ranking"]
        for idx in range(1, 49):
            tipis = min(rk[idx - 1]["skor"] - rk[idx]["skor"], rk[idx]["skor"] - rk[idx + 1]["skor"]) < eng.AMBANG_TIPIS
            self.assertEqual("mudah bergeser" in ins[idx]["kesimpulan"], tipis, idx + 1)

    def test_perhatian_dari_data_obat(self):
        rid = self.hasil["ranking"][0]["id"]
        kasus = {
            "stok": ({"sisa_stok": 0}, "stok habis atau minus"),
            "margin": ({"untung_unit": -100}, "Keuntungan per unit negatif"),
            "lewat": ({"kedaluwarsa_hari": -5}, "melewati masa kedaluwarsa"),
            "dekat": ({"kedaluwarsa_hari": 60}, "Kedaluwarsa 60 hari lagi"),
            "waspada": ({"kedaluwarsa_hari": 150}, "Kedaluwarsa dalam 150 hari"),
        }
        for nama, (info, frag) in kasus.items():
            p = eng.insight_peringkat(self.hasil, {rid: info})[0]["perhatian"]
            self.assertEqual(len(p), 1, nama)
            self.assertIn(frag, p[0], nama)
        aman = eng.insight_peringkat(self.hasil, {rid: {"sisa_stok": 12, "untung_unit": 500, "kedaluwarsa_hari": 400}})[0]
        self.assertEqual(aman["perhatian"], [])
        self.assertEqual(eng.insight_peringkat(self.hasil)[0]["perhatian"], [])

    def test_tanpa_penahan_bila_semua_nilai_mendekati_terbaik(self):
        h = copy.deepcopy(self.hasil)
        for rec in h["ranking"]:
            rec["r"] = [1.0] * 5
        i = eng.insight_peringkat(h)[0]
        self.assertIsNone(i["penahan"])
        self.assertIn("Tidak ada kriteria yang menahan skor", i["kesimpulan"])
        self.assertNotIn("ditahan", i["ringkas"])

    def test_kalimat_penahan_untuk_kriteria_cost(self):
        h = copy.deepcopy(self.hasil)
        for rec in h["ranking"]:
            rec["r"] = [1.0, 1.0, 1.0, 0.05, 1.0]      # C4 bertipe Cost, nilainya 20x terkecil
        i = eng.insight_peringkat(h)[0]
        self.assertEqual(i["penahan"]["kode"], "C4")
        self.assertIn("sekitar 20 kali lebih besar dari nilai terkecil", i["kesimpulan"])

    def test_gaya_bahasa_dan_tidak_mengubah_hasil(self):
        ins = eng.insight_peringkat(self.hasil)
        for i in ins:
            for kal in i["kalimat"]:
                self.assertNotIn("—", kal)
                self.assertNotIn("?", kal)
                self.assertTrue(kal.endswith("."), kal)
        # tearDown memastikan 'hasil' tidak berubah


# ============================================================================
class TestInsightPeriode(Dasar):
    """Ringkasan insight tingkat periode (eng.insight_periode)."""

    def _info(self):
        nama = {r["nama"]: r["id"] for r in self.hasil["ranking"]}
        info = {r["id"]: {"sisa_stok": 12, "untung_unit": 500, "kedaluwarsa_hari": 800} for r in self.hasil["ranking"]}
        info[nama["Glucosamin"]]["sisa_stok"] = 0
        info[nama["Acitral syr"]]["sisa_stok"] = -3
        info[nama["Proris Syr"]]["kedaluwarsa_hari"] = 100
        info[nama["Oxycan"]]["kedaluwarsa_hari"] = -10
        info[nama["Betadine Cream"]]["untung_unit"] = -50
        return info

    def test_angka_sesuai_hasil_perhitungan(self):
        d = eng.insight_periode(self.hasil, None, "Periode Uji")
        teks = " ".join(d["paragraf"])
        self.assertIn("Pada Periode Uji, sistem menilai 50 obat dengan 5 kriteria", teks)
        self.assertIn("konsisten (CR 0,0211 dengan batas 0,1)", teks)
        self.assertIn("Estimasi Laba/Tahun (C2) dengan bobot 43,29%", teks)
        self.assertIn("disusul Tingkat Penjualan (C1) sebesar 25,48%", teks)
        self.assertIn("Keduanya bersama-sama memegang 68,77% dari total bobot", teks)
        rk = self.hasil["ranking"]
        self.assertIn(f"{rk[0]['nama']} (0,7344)", teks)
        self.assertIn(f"Prioritas terendah ada pada {rk[-1]['nama']} dengan skor 0,0961", teks)
        self.assertIn("17 obat Prioritas Tinggi, 17 obat Prioritas Sedang, dan 16 obat Prioritas Rendah", teks)
        st = d["statistik"]
        self.assertEqual(sum(st["kategori"].values()), 50)
        self.assertAlmostEqual(st["skor_rata2"], sum(r["skor"] for r in rk) / 50, places=12)
        self.assertEqual((st["jumlah_obat"], st["jumlah_kriteria"]), (50, 5))

    def test_temuan_dari_data_obat(self):
        d = eng.insight_periode(self.hasil, self._info(), "Periode Uji")
        semua = " ".join(t["teks"] for t in d["temuan"])
        self.assertIn("2 obat berstok habis atau minus (Glucosamin dan Acitral syr)", semua)
        self.assertIn("perlu segera direstock", semua)
        self.assertIn("2 obat sudah atau hampir kedaluwarsa", semua)
        self.assertIn("1 di antaranya sudah lewat masa kedaluwarsa".replace("1 di antaranya", "Sebanyak 1 di antaranya"), semua)
        self.assertIn("1 obat memiliki keuntungan per unit negatif (Betadine Cream)", semua)
        self.assertEqual({t["jenis"] for t in d["temuan"] if "stok" in t["teks"]}, {"waspada"})
        self.assertTrue(any("Restock" in s or "restock" in s for s in d["saran"]))
        self.assertTrue(any("kedaluwarsa" in s for s in d["saran"]))

    def test_tanpa_info_tidak_ada_temuan_operasional(self):
        d = eng.insight_periode(self.hasil)
        self.assertFalse(any(("stok" in t["teks"] or "kedaluwarsa" in t["teks"]) and "obat" in t["teks"] and t["jenis"] == "waspada" for t in d["temuan"]))
        aman = eng.insight_periode(self.hasil, {r["id"]: {"sisa_stok": 10, "untung_unit": 1, "kedaluwarsa_hari": 900} for r in self.hasil["ranking"]})
        self.assertTrue(any(t["jenis"] == "ok" for t in aman["temuan"]))

    def test_kelompok_tinggi_dan_rendah(self):
        d = eng.insight_periode(self.hasil)
        semua = " ".join(t["teks"] for t in d["temuan"])
        tinggi = [r for r in self.hasil["ranking"] if r["kategori"] == "Prioritas Tinggi"]
        from collections import Counter
        kode, c = Counter(r["faktor_kuat"] for r in tinggi).most_common(1)[0]
        self.assertIn(f"({kode}) paling sering menjadi faktor terkuat ({c} dari 17 obat)", semua)
        self.assertIn("Pada kelompok Prioritas Rendah, penyebab utamanya adalah nilai", semua)

    def test_penilaian_tidak_konsisten(self):
        h = copy.deepcopy(self.hasil)
        h["ahp"]["konsisten"] = False
        h["ahp"]["cr"] = 0.2345
        d = eng.insight_periode(h)
        self.assertIn("tidak konsisten (CR 0,2345", d["paragraf"][0])
        self.assertIn("sebaiknya direvisi", d["paragraf"][0])
        self.assertTrue(d["saran"][0].startswith("Revisi nilai perbandingan"))

    def test_selisih_tipis_banyak_dan_sedikit(self):
        h = copy.deepcopy(self.hasil)                     # skor sama semua -> semua tipis
        for r in h["ranking"]: r["skor"] = 0.5
        banyak = " ".join(t["teks"] for t in eng.insight_periode(h)["temuan"])
        self.assertIn("Skor 50 dari 50 obat berselisih kurang dari 0,0050", banyak)
        self.assertIn("jangan dibaca sebagai perbedaan prioritas yang tegas", banyak)
        h2 = copy.deepcopy(self.hasil)                    # hanya dua obat berdekatan
        for i, r in enumerate(h2["ranking"]): r["skor"] = 1.0 - i * 0.02
        h2["ranking"][1]["skor"] = h2["ranking"][0]["skor"] - 0.001
        sedikit = " ".join(t["teks"] for t in eng.insight_periode(h2)["temuan"])
        self.assertIn("2 obat memiliki selisih skor kurang dari 0,0050", sedikit)

    def test_hanya_satu_obat(self):
        h = copy.deepcopy(self.hasil); h["ranking"] = h["ranking"][:1]
        d = eng.insight_periode(h)
        self.assertIn("Satu-satunya obat yang dinilai adalah", " ".join(d["paragraf"]))

    def test_gaya_bahasa_dan_tidak_mengubah_hasil(self):
        d = eng.insight_periode(self.hasil, self._info(), "Periode Uji")
        for kal in d["paragraf"] + [t["teks"] for t in d["temuan"]] + d["saran"]:
            self.assertNotIn("—", kal)
            self.assertNotIn("?", kal)
            self.assertNotIn(";", kal)
            self.assertTrue(kal.endswith("."), kal)


if __name__ == "__main__":
    unittest.main(verbosity=2)
