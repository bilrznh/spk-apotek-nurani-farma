/* Halaman Data Obat: ringkasan unggahan (modal) dan konfirmasi jenis unggahan. */
(function () {
  "use strict";

  function el(tag, kelas, teks) {
    var e = document.createElement(tag);
    if (kelas) e.className = kelas;
    if (teks != null) e.textContent = teks;
    return e;
  }

  function daftar(judul, butir, kelasJudul) {
    var kotak = document.createDocumentFragment();
    if (!butir || !butir.length) return kotak;
    kotak.appendChild(el("div", "sub-judul", judul));
    var ul = el("ul", "rapi");
    butir.forEach(function (t) { ul.appendChild(el("li", "", t)); });
    kotak.appendChild(ul);
    return kotak;
  }

  function tabel(kolom, baris) {
    var bungkus = el("div", "tabel-bungkus");
    var t = el("table", "tabel-padat");
    var kepala = el("tr");
    kolom.forEach(function (k) { kepala.appendChild(el("th", k.kelas || "", k.judul)); });
    var th = el("thead"); th.appendChild(kepala); t.appendChild(th);
    var tb = el("tbody");
    baris.forEach(function (b) {
      var tr = el("tr");
      b.forEach(function (sel, i) { tr.appendChild(el("td", kolom[i].kelas || "", sel)); });
      tb.appendChild(tr);
    });
    t.appendChild(tb);
    bungkus.appendChild(t);
    return bungkus;
  }

  function dl(pasangan) {
    var d = el("dl", "dl");
    pasangan.forEach(function (p) {
      d.appendChild(el("dt", "", p[0]));
      var dd = el("dd");
      if (p[1] instanceof Node) dd.appendChild(p[1]); else dd.textContent = p[1];
      d.appendChild(dd);
    });
    return d;
  }

  function lencana(teks, kelas) { return el("span", "badge " + (kelas || ""), teks); }

  function tampilkan(wadah, d) {
    wadah.textContent = "";
    var r = d.ringkasan || {};
    var statusKelas = d.status === "Berhasil" ? "badge-ok" : (d.status === "Peringatan" ? "badge-warn" : "badge-bad");
    var cr = "-";
    if (d.cr != null) cr = SPK.angka(d.cr, 4) + (d.konsisten ? " (konsisten)" : " (TIDAK konsisten)");

    wadah.appendChild(dl([
      ["Berkas", d.nama_file],
      ["Jenis data", d.mode],
      ["Periode", d.periode],
      ["Status", lencana(d.status, statusKelas)],
      ["Markup dipakai", d.markup != null ? SPK.angka(d.markup * 100, 2) + "%" : "-"],
      ["Baris terbaca", SPK.angka(d.jumlah_baris)],
      ["Baris sah / dilewati", SPK.angka(d.jumlah_valid) + " / " + SPK.angka(d.jumlah_dilewati)],
      ["Consistency Ratio", cr],
      ["Kriteria dari file", r.kriteria_diterapkan ? "Diterapkan" : "Tidak diterapkan"],
      ["Penilaian AHP dari file", r.ahp_diterapkan ? "Diterapkan" : "Tidak diterapkan"],
      ["Diunggah oleh", (d.diunggah_oleh || "-") + (d.diunggah_pada ? " · " + d.diunggah_pada : "")]
    ]));

    wadah.appendChild(daftar("Kesalahan", r.errors));
    wadah.appendChild(daftar("Peringatan", r.warnings));
    if (r.pesan_hitung) wadah.appendChild(daftar("Perhitungan otomatis", [r.pesan_hitung]));

    if (r.dilewati && r.dilewati.length) {
      wadah.appendChild(el("div", "sub-judul", "Baris dilewati (" + r.dilewati.length + ")"));
      wadah.appendChild(tabel(
        [{ judul: "Baris Excel", kelas: "tengah" }, { judul: "Nama obat" }, { judul: "Alasan" }],
        r.dilewati.map(function (x) { return [String(x.baris), x.nama, x.alasan]; })));
    }
    if (r.top5 && r.top5.length) {
      wadah.appendChild(el("div", "sub-judul", "Lima peringkat teratas setelah unggahan"));
      wadah.appendChild(tabel(
        [{ judul: "#", kelas: "tengah" }, { judul: "Nama obat" }, { judul: "Skor V", kelas: "angka" }],
        r.top5.map(function (x) { return [String(x.peringkat), x.nama, SPK.angka(x.skor, 4)]; })));
    }
    if (r.bobot) {
      var teks = Object.keys(r.bobot).map(function (k) { return k + " " + SPK.angka(r.bobot[k] * 100, 2) + "%"; });
      if (teks.length) wadah.appendChild(daftar("Bobot kriteria saat itu", [teks.join(" · ")]));
    }
  }

  var wadah = document.getElementById("ringkasan-isi");
  var judul = document.getElementById("dlg-ringkasan-judul");

  document.addEventListener("click", function (e) {
    var tombol = e.target.closest("[data-ringkasan]");
    if (!tombol || !wadah) return;
    var url = tombol.getAttribute("data-ringkasan");
    wadah.textContent = "Memuat…";
    fetch(url, { credentials: "same-origin", headers: { "Accept": "application/json" } })
      .then(function (r) {
        return r.json().then(function (d) {
          if (!r.ok) throw new Error(d.error || ("Permintaan gagal (" + r.status + ")"));
          return d;
        });
      })
      .then(function (d) { if (judul) judul.textContent = "Ringkasan unggahan"; tampilkan(wadah, d); })
      .catch(function (err) {
        wadah.textContent = "";
        wadah.appendChild(el("div", "catatan bad", "Ringkasan tidak dapat dimuat: " + err.message));
      });
  });

  /* Konfirmasi hanya bila jenis 'dasar' (menggantikan data dasar lama). */
  var form = document.getElementById("form-upload");
  if (form) {
    var pesan = form.getAttribute("data-konfirmasi");
    var sinkron = function () {
      var pilih = form.querySelector('input[name="mode"]:checked');
      if (pilih && pilih.value === "dasar") form.setAttribute("data-konfirmasi", pesan);
      else form.removeAttribute("data-konfirmasi");
    };
    form.addEventListener("change", function (e) {
      if (e.target && e.target.name === "mode") sinkron();
    });
    sinkron();
  }
})();
