/* Halaman Perangkingan: simulasi bobot langsung lewat POST /api/simulasi.
   Tanpa JavaScript, formulir tetap berfungsi (GET ?w_C1=...) dan dihitung di server. */
(function () {
  "use strict";

  var panel = document.getElementById("simulasi");
  var form = document.getElementById("form-sim");
  if (!panel || !form || !window.SPK) return;

  var kodes = JSON.parse(panel.getAttribute("data-kodes") || "[]");
  var dasar = JSON.parse(panel.getAttribute("data-dasar") || "[]");
  var inputs = {};
  kodes.forEach(function (k) { inputs[k] = document.getElementById("w-" + k); });

  var isi = document.getElementById("sim-isi");
  var elRingkas = document.getElementById("sim-ringkas");
  var elTotal = document.getElementById("sim-total");
  var elBobotBaru = document.getElementById("sim-bobot-baru");
  var cekBerubah = document.getElementById("sim-berubah");
  var pilihKode = document.getElementById("sim-geser-kode");
  var geser = document.getElementById("sim-geser");
  var geserNilai = document.getElementById("sim-geser-nilai");
  var tautan = Array.prototype.slice.call(document.querySelectorAll("[data-tautan-sim]"));

  var nomor = 0;       // penanda permintaan terakhir (abaikan balasan usang)
  var terakhir = null; // balasan API terakhir

  function baca(teks) {
    var s = String(teks == null ? "" : teks).trim().replace(",", ".");
    if (s === "") return null;
    var v = Number(s);
    return isFinite(v) && v >= 0 ? v : null;
  }
  function fmt(v) { return SPK.angka(v, 2); }

  function bobotInput() {
    var out = {};
    kodes.forEach(function (k) {
      var v = baca(inputs[k].value);
      if (v != null) out[k] = v;
    });
    return out;
  }

  function perbaruiTotal() {
    var total = 0, ada = false;
    kodes.forEach(function (k, i) {
      var v = baca(inputs[k].value);
      total += v != null ? v : dasar[i];
      ada = ada || v != null;
    });
    elTotal.textContent = ada ? fmt(total) + "%" : "-";
  }

  function perbaruiTautan() {
    var q = [];
    var b = bobotInput();
    kodes.forEach(function (k) { if (b[k] != null) q.push("w_" + k + "=" + encodeURIComponent(fmt(b[k]))); });
    tautan.forEach(function (a) {
      var dasarUrl = a.getAttribute("data-tautan-sim");
      a.setAttribute("href", dasarUrl + (q.length ? "?" + q.join("&") : ""));
    });
  }

  function sel(teks, kelas) {
    var td = document.createElement("td");
    if (kelas) td.className = kelas;
    if (teks != null) td.textContent = teks;
    return td;
  }

  function gambar() {
    if (!terakhir) return;
    var d = terakhir, hanya = cekBerubah.checked;
    isi.textContent = "";
    d.baris.forEach(function (b) {
      if (hanya && b.selisih_peringkat === 0) return;
      var tr = document.createElement("tr");
      tr.setAttribute("data-selisih", b.selisih_peringkat);
      var c1 = sel(null, "tengah"), kuat = document.createElement("strong");
      kuat.textContent = b.peringkat_baru; c1.appendChild(kuat);
      tr.appendChild(c1);
      tr.appendChild(sel(b.nama));
      tr.appendChild(sel(SPK.angka(b.skor_baru, 4), "angka"));
      tr.appendChild(sel(b.peringkat_dasar, "tengah"));
      tr.appendChild(sel(SPK.angka(b.skor_dasar, 4), "angka"));
      var c6 = sel(null, "tengah");
      if (b.selisih_peringkat === 0) {
        var m = document.createElement("span"); m.className = "muted"; m.textContent = "–"; c6.appendChild(m);
      } else {
        var bd = document.createElement("span");
        bd.className = "badge " + (b.selisih_peringkat > 0 ? "badge-ok" : "badge-bad");
        bd.textContent = (b.selisih_peringkat > 0 ? "▲ " : "▼ ") + Math.abs(b.selisih_peringkat);
        c6.appendChild(bd);
      }
      tr.appendChild(c6);
      isi.appendChild(tr);
    });
    if (!isi.children.length) {
      var kosong = document.createElement("tr"), td = sel("Tidak ada obat yang peringkatnya berubah.", "tengah muted");
      td.colSpan = 6; td.style.padding = "22px"; kosong.appendChild(td); isi.appendChild(kosong);
    }
    elRingkas.textContent = d.berubah + " dari " + d.baris.length + " obat berubah peringkat";
    elRingkas.className = "pill tanpa-titik " + (d.berubah ? "pill-warn" : "pill-ok");
    kodes.forEach(function (k, i) {
      var el = panel.querySelector('[data-norm="' + k + '"]');
      if (el) el.textContent = "→ dipakai " + fmt(d.bobot_persen[i]) + "%";
    });
    elBobotBaru.textContent = "Total bobot dipakai: " + fmt(d.bobot_persen.reduce(function (a, b) { return a + b; }, 0)) + "%";
  }

  function minta(body) {
    var id = ++nomor;
    return SPK.kirimJson("/api/simulasi", body).then(function (d) {
      if (id !== nomor) return null;
      terakhir = d;
      gambar();
      return d;
    }).catch(function (err) {
      if (id !== nomor) return null;
      elRingkas.className = "pill tanpa-titik pill-bad";
      elRingkas.textContent = err.message || "Simulasi gagal";
      return null;
    });
  }

  var simulasiBebas = SPK.tunda(function () {
    perbaruiTautan();
    minta({ mode: "bebas", bobot: bobotInput() });
  }, 250);

  form.addEventListener("input", function (e) {
    if (!e.target || !e.target.getAttribute || !e.target.getAttribute("data-kode")) return;
    perbaruiTotal();
    simulasiBebas();
  });

  /* Geser satu kriteria: bobot lain menyesuaikan, isian diperbarui dari balasan server. */
  var geserKirim = SPK.tunda(function () {
    minta({ mode: "fokus", fokus: pilihKode.value, nilai: Number(geser.value) }).then(function (d) {
      if (!d) return;
      kodes.forEach(function (k, i) { inputs[k].value = fmt(d.bobot_persen[i]); });
      perbaruiTotal();
      perbaruiTautan();
    });
  }, 150);

  geser.addEventListener("input", function () {
    geserNilai.textContent = geser.value + "%";
    geserKirim();
  });
  pilihKode.addEventListener("change", function () {
    var i = kodes.indexOf(pilihKode.value);
    var v = baca(inputs[pilihKode.value].value);
    var nilai = Math.round(v != null ? v : dasar[i]);
    geser.value = Math.max(0, Math.min(100, nilai));
    geserNilai.textContent = geser.value + "%";
  });

  cekBerubah.addEventListener("change", gambar);

  perbaruiTotal();
  perbaruiTautan();
  /* Bila halaman dibuka dengan simulasi dari server, minta data yang sama agar filter "hanya berubah" bisa dipakai. */
  if (isi.querySelector("tr[data-selisih]")) minta({ mode: "bebas", bobot: bobotInput() });
})();
