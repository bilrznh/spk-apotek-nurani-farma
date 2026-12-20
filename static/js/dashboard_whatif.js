/* Dashboard - Simulasi What-If (eksploratif, TIDAK menyimpan apa pun).

   Kontrol : slider/isian bobot kriteria, skenario preset, ubah nilai kriteria obat tertentu.
   Hitung  : POST /api/dashboard/whatif  -> spk_engine.simulasi_whatif (AHP-SAW identik dengan perhitungan aktual).
   Tampil  : peringkat & skor aktual (baseline) vs simulasi, panah perubahan, selisih skor, perubahan kategori.
   Semua teks lewat textContent (SPK.el). Bergantung pada app.js (window.SPK). */
(function () {
  "use strict";

  var panel = document.getElementById("whatif");
  var dataEl = document.getElementById("data-analisis");
  if (!panel || !dataEl || !window.SPK) return;

  var A;
  try { A = JSON.parse(dataEl.textContent); } catch (err) { return; }
  var E = SPK.el;
  var URL_API = panel.getAttribute("data-url");
  var PERIODE = panel.getAttribute("data-periode");
  var TOL = A.toleransi_total;                       // dalam poin persen (0,05)

  function $(id) { return document.getElementById(id); }
  var elStatus = $("wi-status"), elTotal = $("wi-total"), elNorm = $("wi-norm"), btnNormalkan = $("wi-normalkan");
  var elPresetKet = $("wi-preset-ket");
  var elObat = $("wi-obat"), elDaftarObat = $("wi-daftar-obat"), elKr = $("wi-kriteria"), elMode = $("wi-mode");
  var elNilai = $("wi-nilai"), elNilaiLabel = $("wi-nilai-label"), elNilaiBantu = $("wi-nilai-bantu");
  var btnTambah = $("wi-tambah"), elPesan = $("wi-ubah-pesan"), elChip = $("wi-ubah-daftar");
  var elHasil = $("wi-hasil"), elRingkas = $("wi-ringkas"), elIsi = $("wi-isi");
  var elCari = $("wi-cari"), elUrut = $("wi-urut"), elBerubah = $("wi-berubah"), elHitung = $("wi-hitung");
  var btnReset = $("wi-reset"), tautPeringkat = $("wi-ke-peringkat"), tautReport = $("wi-ke-report");
  var tombolPreset = [].slice.call(panel.querySelectorAll("[data-wi-preset]"));

  var kodes = A.kodes;
  var aktual = {};                                   // bobot aktual (persen, presisi penuh)
  A.kriteria.forEach(function (k) { aktual[k.kode] = k.bobot_persen; });

  var st = { bobot: copy(aktual), ubah: [], norm: true, preset: "aktual", hasil: null };
  var nomor = 0;

  /* obat: peta nama -> id untuk datalist; nama ganda diberi akhiran peringkat */
  var obatPerNama = {}, obatPerId = {};
  (function () {
    var hitung = {};
    A.obat.forEach(function (o) { hitung[o.nama] = (hitung[o.nama] || 0) + 1; });
    A.obat.slice().sort(function (a, b) { return String(a.nama).localeCompare(String(b.nama), "id"); }).forEach(function (o) {
      var teks = hitung[o.nama] > 1 ? o.nama + " (#" + o.peringkat + ")" : o.nama;
      obatPerNama[teks.toLowerCase()] = o;
      obatPerId[o.id] = o;
      elDaftarObat.appendChild(E("option", { value: teks, label: "Peringkat " + o.peringkat }));
    });
  })();

  /* ------------------------------------------------------------------
     Util
     ------------------------------------------------------------------ */
  function copy(o) { var r = {}; for (var k in o) if (Object.prototype.hasOwnProperty.call(o, k)) r[k] = o[k]; return r; }
  function ang(x, d) { return SPK.angka(x, d == null ? 0 : d); }
  function nilai(x) { return Number.isInteger(Number(x)) ? ang(x, 0) : ang(x, 2); }
  function baca(teks) {
    var s = String(teks == null ? "" : teks).trim().replace(",", ".");
    if (s === "") return null;
    var v = Number(s);
    return isFinite(v) ? v : null;
  }
  function total() { return kodes.reduce(function (a, k) { return a + st.bobot[k]; }, 0); }
  function efektif() {
    var t = total(), n = kodes.length, out = {};
    kodes.forEach(function (k) { out[k] = st.norm ? (t > 0 ? st.bobot[k] / t * 100 : 100 / n) : st.bobot[k]; });
    return out;
  }
  function totalValid() { return Math.abs(total() - 100) <= TOL; }
  function modifikasi() {
    return st.ubah.length > 0 || kodes.some(function (k) { return Math.abs(st.bobot[k] - aktual[k]) > 1e-9; }) || !st.norm;
  }

  /* ------------------------------------------------------------------
     Bobot: tampilan input, indikator total, preset
     ------------------------------------------------------------------ */
  function tulisInput(kecuali) {
    kodes.forEach(function (k) {
      var r = $("wi-r-" + k), n = $("wi-n-" + k);
      var v = st.bobot[k];
      if (kecuali !== "r:" + k) r.value = Math.max(0, Math.min(100, v));
      if (kecuali !== "n:" + k) n.value = String(Math.round(v * 100) / 100).replace(".", ",");
    });
  }

  function perbaruiIndikator() {
    var t = total(), valid = totalValid();
    var kelas = "pill ", teks;
    if (valid) { kelas += "pill-ok"; teks = "Total bobot 100%"; }
    else if (st.norm) { kelas += "pill-warn"; teks = "Total " + ang(t, 2) + "% → dinormalkan ke 100%"; }
    else { kelas += "pill-bad"; teks = "Total " + ang(t, 2) + "% — harus 100%"; }
    elTotal.className = kelas;
    elTotal.textContent = teks;
    btnNormalkan.classList.toggle("hidden", valid);
    var ef = efektif();
    kodes.forEach(function (k) {
      var el = panel.querySelector('[data-wi-pakai="' + k + '"]');
      if (!el) return;
      var d = ef[k] - aktual[k], bagian = [];
      if (st.norm && !valid) bagian.push("dipakai " + ang(ef[k], 2) + "%");
      if (Math.abs(d) >= 0.005) bagian.push((d > 0 ? "+" : "−") + ang(Math.abs(d), 2) + " poin");
      el.className = "wi-delta" + (Math.abs(d) >= 0.005 ? (d > 0 ? " delta-naik" : " delta-turun") : "");
      el.textContent = bagian.join(" · ");
    });
    // tandai preset yang cocok dengan bobot efektif saat ini
    var cocok = null;
    A.preset.forEach(function (p) {
      if (!p.tersedia || cocok) return;
      var sama = kodes.every(function (k, j) { return Math.abs(ef[k] - p.bobot_persen[j]) < 0.01; });
      if (sama && (st.norm || valid)) cocok = p;
    });
    st.preset = cocok ? cocok.kunci : "kustom";
    tombolPreset.forEach(function (b) { b.setAttribute("aria-pressed", b.getAttribute("data-wi-preset") === st.preset ? "true" : "false"); });
    elPresetKet.textContent = cocok ? cocok.deskripsi : "Skenario kustom.";
    perbaruiTautan();
  }

  function setBobot(daftarPersen) {
    kodes.forEach(function (k, j) { st.bobot[k] = daftarPersen[j]; });
    tulisInput();
    perbaruiIndikator();
    hitung();
  }

  /* Tautan ke Perangkingan/Report membawa bobot (bukan perubahan nilai obat) hanya untuk dilihat. */
  function perbaruiTautan() {
    var ef = efektif(), q = kodes.map(function (k) { return "w_" + k + "=" + encodeURIComponent(ang(ef[k], 2)); }).join("&");
    var adaUbah = st.ubah.length > 0;
    [[tautPeringkat, panel.getAttribute("data-url-perangkingan"), "#simulasi"],
     [tautReport, panel.getAttribute("data-url-report"), ""]].forEach(function (t) {
      t[0].setAttribute("href", t[1] + "?" + q + t[2]);
      if (adaUbah) {
        t[0].setAttribute("data-konfirmasi", "Perubahan nilai obat pada skenario ini tidak ikut terbawa; hanya bobot kriteria yang dikirim. Lanjutkan?");
        t[0].setAttribute("data-konfirmasi-judul", "Buka halaman lain");
        t[0].setAttribute("data-konfirmasi-tombol", "Lanjutkan");
      } else {
        t[0].removeAttribute("data-konfirmasi"); t[0].removeAttribute("data-konfirmasi-judul"); t[0].removeAttribute("data-konfirmasi-tombol");
      }
    });
  }

  panel.addEventListener("input", function (e) {
    var t = e.target;
    var kr = t.getAttribute && (t.getAttribute("data-wi-r") || t.getAttribute("data-wi-n"));
    if (!kr) return;
    if (t.hasAttribute("data-wi-r")) {
      st.bobot[kr] = Number(t.value);
      tulisInput("r:" + kr);
    } else {
      var v = baca(t.value);
      t.setAttribute("aria-invalid", v == null || v < 0 ? "true" : "false");
      if (v == null || v < 0) return;           // tunggu input valid
      st.bobot[kr] = v;
      tulisInput("n:" + kr);
    }
    perbaruiIndikator();
    hitung();
  });
  panel.addEventListener("change", function (e) {   // rapikan isian setelah selesai mengetik
    if (e.target.getAttribute && e.target.hasAttribute("data-wi-n")) { tulisInput(); }
  });

  tombolPreset.forEach(function (b) {
    b.addEventListener("click", function () {
      var p = A.preset.filter(function (x) { return x.kunci === b.getAttribute("data-wi-preset"); })[0];
      if (p && p.tersedia) setBobot(p.bobot_persen);
    });
  });

  elNorm.addEventListener("change", function () { st.norm = elNorm.checked; perbaruiIndikator(); hitung(); });
  btnNormalkan.addEventListener("click", function () {
    var ef = efektif(), t = total();
    setBobot(kodes.map(function (k) { return t > 0 ? st.bobot[k] / t * 100 : 100 / kodes.length; }));
  });

  /* ------------------------------------------------------------------
     Ubah nilai obat
     ------------------------------------------------------------------ */
  function obatTerpilih() { return obatPerNama[String(elObat.value || "").trim().toLowerCase()] || null; }

  function bantuNilai() {
    var o = obatTerpilih(), k = elKr.value;
    elNilaiBantu.textContent = o ? "Nilai aktual " + k + ": " + nilai(o.nilai[k]) : "";
    var persen = elMode.value === "persen";
    elNilaiLabel.textContent = persen ? "Perubahan (%)" : "Nilai baru";
    elNilai.placeholder = persen ? "mis. -10 atau 25" : "mis. 4500";
  }
  [elObat, elKr, elMode].forEach(function (el) { el.addEventListener("input", bantuNilai); el.addEventListener("change", bantuNilai); });

  function pesan(teks, ok) { elPesan.textContent = teks || ""; elPesan.classList.toggle("ok", !!ok); }

  function tambahUbah() {
    var o = obatTerpilih(), v = baca(elNilai.value), mode = elMode.value, k = elKr.value;
    if (!o) { pesan("Pilih obat dari daftar terlebih dahulu."); elObat.focus(); return; }
    if (v == null) { pesan("Isi nilai perubahan dengan angka."); elNilai.focus(); return; }
    if (mode === "persen" && (v < -100 || v > 1000)) { pesan("Perubahan persen harus antara −100% dan +1.000%."); elNilai.focus(); return; }
    if (mode === "nilai" && v < 0) { pesan("Nilai baru tidak boleh negatif."); elNilai.focus(); return; }
    var ada = st.ubah.filter(function (u) { return u.obat_id === o.id && u.kode === k; })[0];
    if (!ada && st.ubah.length >= A.maks_ubah) { pesan("Maksimal " + A.maks_ubah + " perubahan nilai per simulasi."); return; }
    if (ada) { ada.mode = mode; ada.nilai = v; }
    else st.ubah.push({ obat_id: o.id, kode: k, mode: mode, nilai: v });
    pesan(ada ? "Perubahan diperbarui." : "Perubahan ditambahkan ke skenario.", true);
    elNilai.value = "";
    gambarChip();
    perbaruiTautan();
    hitung();
  }
  btnTambah.addEventListener("click", tambahUbah);
  elNilai.addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); tambahUbah(); } });

  function deskripsiUbah(u) {
    var o = obatPerId[u.obat_id];
    var d = u.mode === "persen" ? bertanda(u.nilai) + "%" : "= " + nilai(u.nilai);
    return (o ? o.nama : "Obat") + " · " + u.kode + " " + d;
  }
  function bertanda(x) { return (Number(x) > 0 ? "+" : "") + ang(x, 2); }

  function gambarChip() {
    SPK.kosongkan(elChip);
    var hasilUbah = st.hasil && st.hasil.ubah ? st.hasil.ubah : [];
    st.ubah.forEach(function (u, i) {
      var h = hasilUbah.filter(function (x) { return x.obat_id === u.obat_id && x.kode === u.kode; })[0];
      var teks = deskripsiUbah(u) + (h ? " (" + nilai(h.nilai_lama) + " → " + nilai(h.nilai_baru) + ")" : "");
      var hapus = E("button", { type: "button", "aria-label": "Hapus perubahan: " + deskripsiUbah(u), "data-wi-hapus": i, teks: "×" });
      elChip.appendChild(E("li", { "class": "wi-chip" }, [E("span", { teks: teks }), hapus]));
    });
  }
  elChip.addEventListener("click", function (e) {
    var b = e.target.closest("[data-wi-hapus]");
    if (!b) return;
    st.ubah.splice(Number(b.getAttribute("data-wi-hapus")), 1);
    pesan("");
    gambarChip(); perbaruiTautan(); hitung();
  });

  /* ------------------------------------------------------------------
     Hitung & tampilkan hasil
     ------------------------------------------------------------------ */
  var hitungTunda = SPK.tunda(function () { kirim(); }, 250);
  function hitung() {
    if (!st.norm && !totalValid()) {          // bobot belum valid: jangan hitung, minta perbaikan
      elStatus.className = "pill pill-bad tanpa-titik";
      elStatus.textContent = "Total bobot harus 100%";
      return;
    }
    elHasil.setAttribute("aria-busy", "true");
    hitungTunda();
  }

  function kirim() {
    var id = ++nomor;
    var body = { periode: PERIODE, normalisasi: st.norm, bobot: copy(st.bobot), ubah: st.ubah };
    SPK.kirimJson(URL_API, body).then(function (d) {
      if (id !== nomor) return;
      st.hasil = d;
      elHasil.setAttribute("aria-busy", "false");
      gambarRingkas();
      gambarTabel();
      gambarChip();
    }).catch(function (err) {
      if (id !== nomor) return;
      if (window.console && console.error) console.error("What-If:", err);
      elHasil.setAttribute("aria-busy", "false");
      elStatus.className = "pill pill-bad tanpa-titik";
      elStatus.textContent = err.message || "Simulasi gagal";
      SPK.kosongkan(elRingkas);
      elRingkas.appendChild(E("span", { "class": "pill pill-bad tanpa-titik", teks: err.message || "Simulasi gagal." }));
    });
  }

  function pill(teks, kelas) { return E("span", { "class": "pill tanpa-titik " + (kelas || "pill-abu"), teks: teks }); }

  function gambarRingkas() {
    var d = st.hasil, r = d.ringkasan;
    SPK.kosongkan(elRingkas);
    var baris = E("div", { "class": "wi-ringkas-baris" });
    if (d.identik) {
      elStatus.className = "pill pill-ok tanpa-titik";
      elStatus.textContent = "Sama dengan kondisi aktual";
      baris.appendChild(pill("Skenario sama dengan kondisi aktual: tidak ada perubahan peringkat.", "pill-ok"));
      elRingkas.appendChild(baris);
      return;
    }
    elStatus.className = "pill tanpa-titik " + (d.berubah ? "pill-warn" : "pill-ok");
    elStatus.textContent = d.berubah + " dari " + r.jumlah + " obat berubah peringkat";
    baris.appendChild(pill("↑ " + r.naik + " naik", r.naik ? "pill-ok" : "pill-abu"));
    baris.appendChild(pill("↓ " + r.turun + " turun", r.turun ? "pill-bad" : "pill-abu"));
    baris.appendChild(pill("= " + r.tetap + " tetap"));
    baris.appendChild(pill("Kategori berubah: " + r.kategori_berubah, r.kategori_berubah ? "pill-warn" : "pill-abu"));
    baris.appendChild(r.puncak_berubah ? pill("Peringkat 1: " + r.puncak_dasar + " → " + r.puncak_baru, "pill-warn")
                                       : pill("Peringkat 1 tetap: " + r.puncak_baru));
    elRingkas.appendChild(baris);
    var ket = [];
    if (r.naik_terbesar) ket.push("Naik terbesar: " + r.naik_terbesar + " (↑ " + r.naik_terbesar_selisih + ")");
    if (r.turun_terbesar) ket.push("Turun terbesar: " + r.turun_terbesar + " (↓ " + r.turun_terbesar_selisih + ")");
    if (ket.length) elRingkas.appendChild(E("p", { "class": "kecil mb-0", teks: ket.join("   ·   ") }));
  }

  function td(isi, kelas) {
    var c = E("td", { "class": kelas || null });
    [].concat(isi == null ? [] : isi).forEach(function (a) {
      if (a == null || a === false) return;
      c.appendChild(typeof a === "object" ? a : document.createTextNode(String(a)));
    });
    return c;
  }

  function lencanaArah(b) {
    if (b.arah === "naik") return E("span", { "class": "badge badge-ok", title: "Naik " + b.selisih_peringkat + " peringkat", teks: "↑ " + b.selisih_peringkat }, [E("span", { "class": "sr-only", teks: " naik" })]);
    if (b.arah === "turun") return E("span", { "class": "badge badge-bad", title: "Turun " + (-b.selisih_peringkat) + " peringkat", teks: "↓ " + (-b.selisih_peringkat) }, [E("span", { "class": "sr-only", teks: " turun" })]);
    return E("span", { "class": "badge badge-abu", title: "Peringkat tetap", teks: "= tetap" });
  }
  function ringkasKat(k) { return String(k).replace("Prioritas ", ""); }

  function gambarTabel() {
    var d = st.hasil;
    if (!d) return;
    var q = elCari.value.trim().toLowerCase(), hanya = elBerubah.checked, urut = elUrut.value;
    var baris = d.baris.filter(function (b) {
      return (!q || String(b.nama).toLowerCase().indexOf(q) >= 0) && (!hanya || b.selisih_peringkat !== 0 || b.diubah || b.kategori_berubah);
    });
    var kunciUrut = {
      baru: function (b) { return b.peringkat_baru; },
      dasar: function (b) { return b.peringkat_dasar; },
      ubah: function (b) { return -Math.abs(b.selisih_peringkat); },
      skor: function (b) { return -Math.abs(b.selisih_skor); }
    }[urut];
    baris.sort(function (a, b) { return (kunciUrut(a) - kunciUrut(b)) || (a.peringkat_baru - b.peringkat_baru); });

    SPK.kosongkan(elIsi);
    baris.forEach(function (b) {
      var tr = E("tr", { "class": "klik" + (b.diubah ? " wi-diubah" : ""), tabindex: "0", "data-drill": "obat", "data-kunci": b.id,
                         "aria-label": "Telusuri " + b.nama });
      tr.appendChild(td([b.nama, b.satuan ? E("span", { "class": "sub", teks: b.satuan }) : null, b.diubah ? E("span", { "class": "badge", teks: "nilai diubah" }) : null], "nama-sel"));
      tr.appendChild(td("#" + b.peringkat_dasar, "tengah"));
      tr.appendChild(td(ang(b.skor_dasar, 4), "angka"));
      tr.appendChild(td(E("strong", { teks: "#" + b.peringkat_baru }), "tengah sim-awal"));
      tr.appendChild(td(ang(b.skor_baru, 4), "angka"));
      tr.appendChild(td(lencanaArah(b), "tengah"));
      var ds = b.selisih_skor;
      var kelasDs = Math.abs(ds) < 5e-5 ? "delta-tetap" : (ds > 0 ? "delta-naik" : "delta-turun");
      tr.appendChild(td((ds > 0 && Math.abs(ds) >= 5e-5 ? "+" : "") + ang(ds, 4), "angka " + kelasDs));
      tr.appendChild(td(b.kategori_berubah
        ? E("span", { "class": "kat-ubah", teks: ringkasKat(b.kategori_dasar) + " → " + ringkasKat(b.kategori_baru) })
        : E("span", { "class": "kecil muted", teks: ringkasKat(b.kategori_baru) })));
      elIsi.appendChild(tr);
    });
    if (!baris.length) {
      elIsi.appendChild(E("tr", {}, [E("td", { colspan: 8, "class": "tengah muted", style: "padding:22px",
        teks: hanya ? "Tidak ada obat yang berubah pada skenario ini." : "Tidak ada obat yang cocok dengan pencarian." })]));
    }
    elHitung.textContent = "Menampilkan " + ang(baris.length) + " dari " + ang(d.baris.length) + " obat";
  }
  [elCari, elUrut, elBerubah].forEach(function (el) { el.addEventListener("input", gambarTabel); el.addEventListener("change", gambarTabel); });

  /* ------------------------------------------------------------------
     Reset & integrasi dengan Drill Down
     ------------------------------------------------------------------ */
  function resetSemua() {
    st.ubah = [];
    st.norm = true; elNorm.checked = true;
    pesan("");
    gambarChip();
    setBobot(kodes.map(function (k) { return aktual[k]; }));
  }
  btnReset.addEventListener("click", function () {
    if (!modifikasi()) { resetSemua(); return; }
    SPK.konfirmasi({ judul: "Reset skenario", tombol: "Reset skenario", bahaya: true,
                     pesan: "Semua perubahan bobot dan nilai obat pada simulasi ini akan dibuang. Data aktual tidak terpengaruh." }, resetSemua);
  });

  document.addEventListener("whatif:pilih-obat", function (e) {
    var o = obatPerId[e.detail && e.detail.id];
    if (!o) return;
    elObat.value = o.nama;
    bantuNilai();
    panel.scrollIntoView({ behavior: "smooth", block: "start" });
    elNilai.focus({ preventScroll: true });
  });

  /* Mulai: tampilkan kondisi aktual sebagai baseline (simulasi identik). */
  tulisInput();
  perbaruiIndikator();
  bantuNilai();
  kirim();
})();
