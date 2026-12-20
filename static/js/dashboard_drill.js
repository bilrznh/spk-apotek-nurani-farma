/* Dashboard - Drill Down bertingkat (hanya-baca).

   Level 1  Ringkasan : kartu KPI, batang grafik, baris peringkat, kelompok prioritas  -> elemen [data-drill]
   Level 2  Menengah  : kpi | kategori | kriteria  (daftar obat + rincian kriteria & skor AHP-SAW)
   Level 3  Detail    : obat (atribut, rincian skor, status/catatan, riwayat)

   Data diambil dari GET /api/dashboard/drill?jenis=...&kunci=...&periode=...
   Semua teks dari server disisipkan lewat textContent (SPK.el), tidak pernah innerHTML.
   Bergantung pada app.js (window.SPK). Tanpa JavaScript, halaman dashboard tetap utuh. */
(function () {
  "use strict";

  var dlg = document.getElementById("dlg-drill");
  if (!dlg || !window.SPK) return;

  var E = SPK.el;
  var URL_API = dlg.getAttribute("data-url");
  var URL_DATA_OBAT = dlg.getAttribute("data-url-data-obat");
  var PERIODE = dlg.getAttribute("data-periode");

  var elJejak = document.getElementById("drill-jejak");
  var elJudul = document.getElementById("drill-judul");
  var elSub = document.getElementById("drill-sub");
  var elIsi = document.getElementById("drill-isi");
  var elSaring = document.getElementById("drill-saring");
  var elCari = document.getElementById("drill-cari");
  var elKat = document.getElementById("drill-kat");
  var elHitung = document.getElementById("drill-hitung");
  var elPeriode = document.getElementById("drill-periode");
  var elAksi = document.getElementById("drill-aksi");
  var btnKembali = document.getElementById("drill-kembali");
  var btnReset = document.getElementById("drill-reset");

  var JENIS_DAFTAR = { kpi: 1, kategori: 1, kriteria: 1 };   // level yang berisi daftar obat (bisa disaring)
  var LABEL_KPI = { obat: "Jumlah obat", omset: "Omset/tahun", laba: "Laba/tahun", stok: "Stok habis/minus" };

  var tumpukan = [];   // langkah: {jenis, kunci, label, data, galat, memuat, filter:{q, kat}}

  /* ------------------------------------------------------------------
     Format & pembuat sel
     ------------------------------------------------------------------ */
  function ang(x, d) { return SPK.angka(x, d == null ? 0 : d); }
  function rp(x) { return "Rp " + ang(x, 0); }
  function pct(fraksi, d) { return ang(Number(fraksi) * 100, d == null ? 2 : d) + "%"; }
  function nilai(x) { return Number.isInteger(Number(x)) ? ang(x, 0) : ang(x, 2); }
  function bertanda(x, d) { var n = Number(x); return (n > 0 ? "+" : "") + ang(n, d); }

  function sel(isi, kelas, nilaiUrut) {
    var td = E("td", { "class": kelas || null, "data-nilai": nilaiUrut != null ? nilaiUrut : null });
    [].concat(isi == null ? [] : isi).forEach(function (a) {
      if (a == null || a === false) return;
      td.appendChild(typeof a === "object" ? a : document.createTextNode(String(a)));
    });
    return td;
  }
  function kepala(teks, kelas, urut) {
    var th = E("th", { "class": ((kelas || "") + (urut ? " urut" : "")).trim() || null, teks: teks,
                       "data-urut": urut || null, tabindex: urut ? "0" : null });
    return th;
  }
  function lencanaKategori(k) {
    if (!k) return E("span", { "class": "muted", teks: "–" });
    var kelas = k === "Prioritas Tinggi" ? "badge badge-ok" : (k === "Prioritas Rendah" ? "badge badge-abu" : "badge");
    return E("span", { "class": kelas, teks: String(k).replace("Prioritas ", "") });
  }
  function lencanaTipe(t) {
    return E("span", { "class": "badge " + (t === "Benefit" ? "badge-ok" : "badge-warn"), teks: t });
  }
  function tautanDrill(teks, jenis, kunci, kelas) {
    return E("button", { type: "button", "class": "crumb-btn " + (kelas || ""), "data-drill": jenis,
                         "data-kunci": kunci, teks: teks });
  }
  function bungkusTabel(tabel) { return E("div", { "class": "drill-tabel" }, [tabel]); }
  function seksi(judul, isi) { return E("section", { "class": "drill-seksi" }, [judul ? E("h3", { teks: judul }) : null].concat(isi)); }
  function blokMetrik(pasang) {   // [label, nilai, catatan?]
    return E("div", { "class": "drill-metrik" }, pasang.map(function (p) {
      return E("div", {}, [E("span", { teks: p[0] }), E("b", { teks: p[1] }), p[2] ? E("small", { teks: p[2] }) : null]);
    }));
  }
  function namaSingkat(n) { return String(n || "").split(" (")[0]; }
  function barisKosong(teks, tombol) {
    return E("div", { "class": "drill-kosong" }, [E("p", { "class": "mb-0", teks: teks }), tombol || null]);
  }

  /* ------------------------------------------------------------------
     Pengambilan data
     ------------------------------------------------------------------ */
  function labelAwal(jenis, kunci) {
    if (jenis === "kpi") return LABEL_KPI[kunci] || "Ringkasan";
    if (jenis === "obat") return "Detail obat";
    return String(kunci);
  }

  function muat(langkah) {
    langkah.memuat = true;
    langkah.galat = null;
    var url = URL_API + "?jenis=" + encodeURIComponent(langkah.jenis) + "&kunci=" + encodeURIComponent(langkah.kunci) +
              "&periode=" + encodeURIComponent(PERIODE);
    SPK.ambilJson(url).then(function (d) {
      langkah.data = d;
      langkah.label = d.judul || d.nama || langkah.label;
      langkah.memuat = false;
    }).catch(function (err) {
      langkah.memuat = false;
      langkah.galat = (err && err.message) || "Data tidak dapat dimuat.";
    }).then(function () {
      if (atas() === langkah) render(true);     // hanya gambar ulang bila langkah ini masih yang teratas
    });
  }

  function atas() { return tumpukan.length ? tumpukan[tumpukan.length - 1] : null; }

  function buka(jenis, kunci, dariPanel) {
    if (!jenis || kunci == null || kunci === "") return;
    if (!dariPanel) tumpukan = [];
    var a = atas();
    if (a && a.jenis === jenis && String(a.kunci) === String(kunci)) return;   // sudah di level ini
    var langkah = { jenis: jenis, kunci: String(kunci), label: labelAwal(jenis, kunci), data: null,
                    galat: null, memuat: false, filter: { q: "", kat: "" } };
    tumpukan.push(langkah);
    muat(langkah);
    render(true);
    if (!dlg.open) dlg.showModal();
  }

  /* ------------------------------------------------------------------
     Kerangka panel: jejak, judul, tombol, penyaring
     ------------------------------------------------------------------ */
  function gambarJejak() {
    SPK.kosongkan(elJejak);
    var akar = E("li", {}, [E("button", { type: "button", "class": "crumb-btn", "data-drill-tutup": "1", teks: "Dashboard" })]);
    elJejak.appendChild(akar);
    tumpukan.forEach(function (l, i) {
      var terakhir = i === tumpukan.length - 1;
      var li = E("li", {});
      if (terakhir) li.appendChild(E("span", { "aria-current": "page", teks: l.label }));
      else li.appendChild(E("button", { type: "button", "class": "crumb-btn", "data-drill-ke": i, teks: l.label }));
      elJejak.appendChild(li);
    });
  }

  function render(fokus) {
    var l = atas();
    if (!l) return;
    gambarJejak();
    elAksi.classList.toggle("hidden", tumpukan.length < 2);   // di level pertama cukup tombol ×
    elJudul.textContent = l.data ? (l.data.judul || l.data.nama || l.label) : l.label;
    elSub.textContent = "";
    elPeriode.textContent = l.data && l.data.periode ? "Periode " + l.data.periode.nama : "";
    elIsi.setAttribute("aria-busy", l.memuat ? "true" : "false");
    SPK.kosongkan(elIsi);
    elSaring.classList.add("hidden");

    if (l.memuat || (!l.data && !l.galat)) {
      elIsi.appendChild(E("div", { "class": "drill-muat", role: "status" }, [E("span", { "class": "putar" }), "Memuat rincian…"]));
    } else if (l.galat) {
      var ulang = E("button", { type: "button", "class": "btn btn-s btn-sekunder", id: "drill-ulang", teks: "Coba lagi" });
      elIsi.appendChild(E("div", { "class": "catatan bad", role: "alert" }, [E("strong", { teks: "Rincian belum dapat ditampilkan. " }), l.galat]));
      elIsi.appendChild(E("p", { "class": "mt-2" }, [ulang]));
    } else {
      var d = l.data;
      var view = { kpi: viewKpi, kategori: viewKategori, kriteria: viewKriteria, obat: viewObat }[l.jenis];
      if (view) elIsi.appendChild(view(d, l));
      if (JENIS_DAFTAR[l.jenis] && d.obat && d.obat.length) {
        elSaring.classList.remove("hidden");
        elKat.classList.toggle("hidden", l.jenis === "kategori" || (l.jenis === "kpi" && !d.ada_peringkat));
        elCari.value = l.filter.q;
        elKat.value = l.filter.kat;
        terapkanFilter();
      }
    }
    elIsi.scrollTop = 0;
    if (fokus && !l.memuat) { elJudul.setAttribute("tabindex", "-1"); elJudul.focus({ preventScroll: true }); }
  }

  function terapkanFilter() {
    var l = atas();
    var tbody = elIsi.querySelector("tbody[data-filter]");
    if (!l || !tbody) { elHitung.textContent = ""; return; }
    var q = l.filter.q.trim().toLowerCase(), kat = l.filter.kat;
    var baris = [].slice.call(tbody.children), tampil = 0;
    baris.forEach(function (tr) {
      var ok = (!q || (tr.getAttribute("data-nama") || "").indexOf(q) >= 0) &&
               (!kat || tr.getAttribute("data-kat") === kat);
      tr.hidden = !ok;
      if (ok) tampil++;
    });
    var kosong = elIsi.querySelector("[data-filter-kosong]");
    if (kosong) kosong.hidden = tampil > 0;
    elHitung.textContent = (q || kat) ? "Menampilkan " + ang(tampil) + " dari " + ang(baris.length) + " obat"
                                      : ang(baris.length) + " obat";
  }

  function kosongFilter() {
    return E("div", { "class": "drill-kosong", "data-filter-kosong": "1", hidden: true }, [
      E("p", { "class": "mb-0", teks: "Tidak ada obat yang cocok dengan pencarian atau filter." }),
      E("button", { type: "button", "class": "btn btn-s btn-sekunder", "data-drill-hapus-filter": "1", teks: "Hapus filter" })
    ]);
  }

  /* ------------------------------------------------------------------
     Level menengah: KPI
     ------------------------------------------------------------------ */
  function viewKpi(d) {
    var f = document.createDocumentFragment();
    elSub.textContent = d.sub || "";
    var m = [["Jumlah obat", ang(d.jumlah)]];
    if (d.total != null) m.push(["Total " + d.metrik_label.toLowerCase(), rp(d.total)]);
    (d.ringkas || []).forEach(function (r) { m.push([r.label, ang(r.jumlah)]); });
    f.appendChild(seksi(null, [blokMetrik(m)]));
    if (!d.obat.length) {
      f.appendChild(seksi(null, [barisKosong(d.kunci === "stok" ? "Tidak ada obat dengan stok habis atau minus."
                                                                  : "Belum ada data obat pada periode ini.")]));
      return f;
    }
    var punyaPorsi = d.obat.some(function (o) { return o.porsi != null; });
    var punyaPeringkat = d.ada_peringkat;
    var tr = E("tr", {}, [kepala("No", "tengah", "angka"), kepala("Nama obat", null, "teks"), kepala(d.metrik_label, d.metrik_tipe === "teks" ? null : "angka", d.metrik_tipe === "teks" ? "teks" : "angka")]);
    if (punyaPorsi) tr.appendChild(kepala("Porsi", "angka", "angka"));
    if (punyaPeringkat) { tr.appendChild(kepala("Peringkat", "tengah", "angka")); tr.appendChild(kepala("Kategori")); }
    var tbody = E("tbody", { "data-filter": "1" });
    d.obat.forEach(function (o) {
      var baris = E("tr", { "class": "klik", tabindex: "0", "data-drill": "obat", "data-kunci": o.id,
                            "data-nama": String(o.nama || "").toLowerCase(), "data-kat": o.kategori || "",
                            "aria-label": "Telusuri " + o.nama });
      baris.appendChild(sel(o.no, "tengah", o.no));
      baris.appendChild(sel([o.nama, o.satuan ? E("span", { "class": "sub", teks: o.satuan }) : null], "nama-sel", String(o.nama || "").toLowerCase()));
      if (d.metrik_tipe === "teks") baris.appendChild(sel(o.metrik_teks || "–"));
      else baris.appendChild(sel(d.metrik_tipe === "rp" ? rp(o.metrik) : nilai(o.metrik), "angka", o.metrik));
      if (punyaPorsi) baris.appendChild(sel(o.porsi != null ? pct(o.porsi, 1) : "–", "angka", o.porsi != null ? o.porsi : -1));
      if (punyaPeringkat) {
        baris.appendChild(sel(o.peringkat != null ? o.peringkat : "–", "tengah", o.peringkat != null ? o.peringkat : 1e9));
        baris.appendChild(sel(lencanaKategori(o.kategori)));
      }
      tbody.appendChild(baris);
    });
    f.appendChild(seksi("Daftar obat", [bungkusTabel(E("table", {}, [E("thead", {}, [tr]), tbody])), kosongFilter()]));
    return f;
  }

  /* ------------------------------------------------------------------
     Level menengah: kategori prioritas
     ------------------------------------------------------------------ */
  function viewKategori(d) {
    var f = document.createDocumentFragment();
    elSub.textContent = d.rekomendasi || "";
    f.appendChild(seksi(null, [blokMetrik([
      ["Jumlah obat", ang(d.jumlah) + " obat", ang(d.persen_dari_total, 1) + "% dari " + ang(d.total) + " obat"],
      ["Rentang peringkat", d.jumlah ? "#" + d.peringkat_awal + " – #" + d.peringkat_akhir : "–"],
      ["Skor V rata-rata", ang(d.skor_rata2, 4)],
      ["Skor V maks / min", ang(d.skor_maks, 4) + " / " + ang(d.skor_min, 4)]
    ])]));
    if (!d.jumlah) {
      f.appendChild(seksi(null, [barisKosong("Belum ada obat pada kelompok ini.")]));
      return f;
    }
    var grafik = E("div", { "class": "grafik" });
    f.appendChild(seksi("Kontribusi rata-rata tiap kriteria terhadap skor", [
      E("p", { "class": "kecil", teks: "Rata-rata bobot × nilai ternormalisasi (w × r) pada kelompok ini. Klik batang untuk menelusuri kriteria." }),
      grafik
    ]));
    SPK.grafik.batangH(grafik, {
      label: d.komponen.map(function (k) { return k.kode + " · " + namaSingkat(k.nama) + " · " + ang(k.bobot_persen, 1) + "%"; }),
      nilai: d.komponen.map(function (k) { return k.rata_kontribusi; }),
      kunci: d.komponen.map(function (k) { return k.kode; })
    }, { desimal: 4, lebar: 700, kiri: 250, potong: 36, tinggiBaris: 32, klik: "kriteria", judul: "Kontribusi rata-rata per kriteria" });

    var tr = E("tr", {}, [kepala("#", "tengah", "angka"), kepala("Nama obat", null, "teks"), kepala("Skor V", "angka", "angka")]);
    d.komponen.forEach(function (k) { tr.appendChild(E("th", { "class": "angka", title: k.nama, teks: k.kode })); });
    tr.appendChild(kepala("Kuat / lemah", "tengah"));
    var tbody = E("tbody", { "data-filter": "1" });
    d.obat.forEach(function (o) {
      var b = E("tr", { "class": "klik", tabindex: "0", "data-drill": "obat", "data-kunci": o.id,
                        "data-nama": String(o.nama || "").toLowerCase(), "data-kat": o.kategori, "aria-label": "Telusuri " + o.nama });
      b.appendChild(sel(E("strong", { teks: o.peringkat }), "tengah", o.peringkat));
      b.appendChild(sel([o.nama, o.satuan ? E("span", { "class": "sub", teks: o.satuan }) : null], "nama-sel", String(o.nama || "").toLowerCase()));
      b.appendChild(sel(ang(o.skor, 4), "angka", o.skor));
      o.terbobot.forEach(function (v) { b.appendChild(sel(ang(v, 4), "angka")); });
      b.appendChild(sel([E("span", { "class": "badge badge-ok", teks: o.faktor_kuat }), " ", E("span", { "class": "badge badge-warn", teks: o.faktor_lemah })], "tengah nowrap"));
      tbody.appendChild(b);
    });
    f.appendChild(seksi("Obat pada kelompok ini", [bungkusTabel(E("table", {}, [E("thead", {}, [tr]), tbody])), kosongFilter()]));
    return f;
  }

  /* ------------------------------------------------------------------
     Level menengah: kriteria
     ------------------------------------------------------------------ */
  function viewKriteria(d) {
    var f = document.createDocumentFragment();
    var st = d.statistik;
    elSub.textContent = d.atribut_label ? "Atribut: " + d.atribut_label : "";
    f.appendChild(E("div", { "class": "drill-lencana" }, [
      lencanaTipe(d.tipe), E("span", { "class": "pill tanpa-titik", teks: "Bobot AHP " + ang(d.bobot_persen, 2) + "%" })
    ]));
    f.appendChild(seksi(null, [blokMetrik([
      ["Nilai maksimum", nilai(st.maks)], ["Nilai minimum", nilai(st.min)], ["Rata-rata nilai", nilai(st.rata2)],
      ["Total kontribusi", ang(st.total_kontribusi, 4), ang(st.porsi_skor_total * 100, 1) + "% dari seluruh skor"]
    ])]));
    var acuan = d.tipe === "Benefit"
      ? "x maks = " + nilai(d.acuan.maks)
      : "x min (positif) = " + (d.acuan.min_positif == null ? "–" : nilai(d.acuan.min_positif));
    f.appendChild(seksi("Aturan normalisasi SAW", [E("p", { "class": "drill-rumus mb-0" }, [
      E("code", { teks: d.aturan }), "  ·  " + acuan + "  ·  kontribusi = bobot × r"
    ])]));
    if (d.alasan) f.appendChild(seksi("Alasan penilaian AHP", [E("p", { "class": "interpretasi mb-0", teks: d.alasan })]));
    if (d.sumber) f.appendChild(seksi("Sumber kriteria", [E("p", { "class": "kecil mb-0", teks: d.sumber })]));

    var tr = E("tr", {}, [kepala("#", "tengah", "angka"), kepala("Nama obat", null, "teks"), kepala("Nilai x", "angka", "angka"),
                          kepala("r", "angka", "angka"), kepala("Kontribusi", "angka", "angka"),
                          kepala("Skor V", "angka", "angka"), kepala("Peringkat", "tengah", "angka"), kepala("Kategori")]);
    var tbody = E("tbody", { "data-filter": "1" });
    d.obat.forEach(function (o) {
      var b = E("tr", { "class": "klik", tabindex: "0", "data-drill": "obat", "data-kunci": o.id,
                        "data-nama": String(o.nama || "").toLowerCase(), "data-kat": o.kategori, "aria-label": "Telusuri " + o.nama });
      b.appendChild(sel(o.peringkat_kriteria, "tengah", o.peringkat_kriteria));
      b.appendChild(sel([o.nama, o.satuan ? E("span", { "class": "sub", teks: o.satuan }) : null], "nama-sel", String(o.nama || "").toLowerCase()));
      b.appendChild(sel(nilai(o.nilai), "angka", o.nilai));
      b.appendChild(sel(ang(o.r, 4), "angka", o.r));
      b.appendChild(sel(ang(o.kontribusi, 4), "angka", o.kontribusi));
      b.appendChild(sel(ang(o.skor, 4), "angka", o.skor));
      b.appendChild(sel(o.peringkat, "tengah", o.peringkat));
      b.appendChild(sel(lencanaKategori(o.kategori)));
      tbody.appendChild(b);
    });
    f.appendChild(seksi("Kontribusi tiap obat (urut dari terbesar)", [bungkusTabel(E("table", {}, [E("thead", {}, [tr]), tbody])), kosongFilter()]));
    return f;
  }

  /* ------------------------------------------------------------------
     Level detail: obat
     ------------------------------------------------------------------ */
  function nilaiAtribut(a) {
    if (a.tipe === "rp") return rp(a.nilai);
    if (a.tipe === "angka") return nilai(a.nilai);
    return String(a.nilai);
  }

  function viewObat(d) {
    var f = document.createDocumentFragment();
    var s = d.skor;
    elSub.textContent = (d.satuan ? d.satuan + " · " : "") + "No. " + d.no + " · " + d.sumber_label;

    if (s) {
      f.appendChild(E("div", { "class": "drill-lencana" }, [
        lencanaKategori(s.kategori), E("span", { "class": "pill tanpa-titik", teks: "Peringkat " + s.peringkat + " dari " + s.total }),
        E("span", { "class": "badge", teks: d.sumber_label })
      ]));
      f.appendChild(seksi(null, [blokMetrik([
        ["Skor preferensi V", ang(s.skor, 4)], ["Peringkat", "#" + s.peringkat + " / " + s.total],
        ["Kategori", s.kategori], ["Faktor kuat / lemah", s.faktor_kuat + " / " + s.faktor_lemah]
      ])]));
      var ins = d.insight;
      if (ins) {   // kesimpulan tertulis: kalimat terakhir (rekomendasi) ditampilkan terpisah
        var isi = [E("p", { "class": "insight-teks", teks: ins.kalimat.slice(0, -1).join(" ") }),
                   E("p", { "class": "insight-rekomendasi mb-0" }, [E("b", { teks: "Rekomendasi: " }), ins.tindakan])];
        if (ins.perhatian && ins.perhatian.length) {
          isi.push(E("ul", { "class": "catatan-daftar mt-1" }, ins.perhatian.map(function (t) { return E("li", { "class": "warn", teks: t }); })));
        }
        f.appendChild(seksi("Kesimpulan peringkat", isi));
      } else {
        f.appendChild(seksi(null, [E("p", { "class": "interpretasi mb-0" }, [E("b", { teks: "Rekomendasi: " }), s.rekomendasi])]));
      }

      // komposisi skor
      var bar = E("div", { "class": "komposisi", role: "img",
                           "aria-label": "Komposisi skor: " + s.komponen.map(function (k) { return k.kode + " " + pct(k.porsi, 1); }).join(", ") });
      var legenda = E("div", { "class": "komposisi-legenda" });
      s.komponen.forEach(function (k, j) {
        var kelas = "seri-" + ((j % 6) + 1);
        bar.appendChild(E("i", { "class": kelas, style: "width:" + (k.porsi * 100).toFixed(3) + "%", title: k.kode + ": " + pct(k.porsi, 1) }));
        legenda.appendChild(E("span", { "class": kelas }, [E("i"), k.kode + " " + pct(k.porsi, 1)]));
      });
      f.appendChild(seksi("Komposisi skor", [bar, legenda]));

      // rincian perhitungan
      var tr = E("tr", {}, [kepala("Kriteria"), kepala("Nilai x", "angka"), kepala("Aturan r"), kepala("r", "angka"),
                            kepala("Bobot w", "angka"), kepala("w × r", "angka"), kepala("Porsi", "angka"), kepala("Urutan", "tengah")]);
      var tbody = E("tbody");
      s.komponen.forEach(function (k) {
        var b = E("tr", { "class": "klik", tabindex: "0", "data-drill": "kriteria", "data-kunci": k.kode, "aria-label": "Telusuri kriteria " + k.kode });
        b.appendChild(sel([E("strong", { teks: k.kode }), " · " + k.nama + " ", lencanaTipe(k.tipe)]));
        b.appendChild(sel(nilai(k.x), "angka"));
        b.appendChild(sel(E("span", { "class": "kecil nowrap", title: k.acuan == null ? "" : "Acuan: " + nilai(k.acuan), teks: k.aturan })));
        b.appendChild(sel(ang(k.r, 4), "angka"));
        b.appendChild(sel(ang(k.bobot, 4), "angka"));
        b.appendChild(sel(ang(k.kontribusi, 4), "angka"));
        b.appendChild(sel(pct(k.porsi, 1), "angka"));
        b.appendChild(sel("#" + k.peringkat_kontribusi, "tengah"));
        tbody.appendChild(b);
      });
      var tfoot = E("tfoot", {}, [E("tr", {}, [E("td", { colspan: 5, teks: "Skor preferensi V = Σ (w × r)" }),
                                                E("td", { "class": "angka", teks: ang(s.skor, 4) }), E("td", { "class": "angka", teks: "100%" }), E("td")])]);
      f.appendChild(seksi("Rincian perhitungan AHP–SAW", [
        E("p", { "class": "kecil", teks: "Klik baris untuk menelusuri kriteria. “Urutan” = posisi kontribusi obat ini di antara semua obat pada kriteria tersebut." }),
        bungkusTabel(E("table", {}, [E("thead", {}, [tr]), tbody, tfoot]))
      ]));

      // posisi peringkat
      var tetangga = [];
      if (s.atas) tetangga.push(["Satu peringkat di atas", s.atas]);
      if (s.bawah) tetangga.push(["Satu peringkat di bawah", s.bawah]);
      if (tetangga.length) {
        f.appendChild(seksi("Posisi peringkat", [E("ul", { "class": "daftar", style: "border:1px solid var(--line);border-radius:var(--radius)" },
          tetangga.map(function (t) {
            return E("li", {}, [
              E("div", { "class": "teks" }, [E("span", { "class": "kecil", teks: t[0] }),
                                             tautanDrill("#" + t[1].peringkat + " " + t[1].nama, "obat", t[1].id)]),
              E("span", { "class": "kecil nowrap", teks: "selisih skor " + ang(t[1].selisih_skor, 4) })
            ]);
          }))]));
      }
    } else {
      f.appendChild(E("div", { "class": "catatan warn mb-2", role: "status" }, [
        E("strong", { teks: "Rincian skor belum tersedia. " }), d.galat_skor || ""
      ]));
    }

    // data obat
    var dl = E("dl", { "class": "dl drill-dl" });
    d.atribut.forEach(function (a) { dl.appendChild(E("dt", { teks: a.label })); dl.appendChild(E("dd", { teks: nilaiAtribut(a) })); });
    f.appendChild(seksi("Data obat", [dl]));

    // status & catatan
    f.appendChild(seksi("Status & catatan", [E("ul", { "class": "catatan-daftar" },
      d.catatan.map(function (c) { return E("li", { "class": c.tingkat, teks: c.teks }); }))]));

    // riwayat
    var asal = d.riwayat.asal;
    var dlAsal = E("dl", { "class": "dl drill-dl" });
    function baris(k, v) { dlAsal.appendChild(E("dt", { teks: k })); dlAsal.appendChild(E("dd", { teks: v })); }
    baris("Sumber data", asal.sumber_label);
    baris("Dicatat pada", asal.dibuat_pada || "–");
    if (asal.upload) {
      baris("File unggahan", asal.upload.nama_file);
      baris("Jenis unggahan", asal.upload.mode_label + " · " + asal.upload.status);
      baris("Diunggah", (asal.upload.diunggah_oleh || "–") + " · " + (asal.upload.diunggah_pada || "–"));
    } else {
      baris("File unggahan", "Diinput manual / tidak terkait unggahan");
    }
    var isiRiwayat = [dlAsal];
    var pl = d.riwayat.periode;
    if (pl.length > 1) {
      var trp = E("tr", {}, [kepala("Periode"), kepala("Peringkat", "tengah"), kepala("Skor V", "angka"), kepala("Kategori")]);
      var tbp = E("tbody");
      pl.forEach(function (r) {
        tbp.appendChild(E("tr", { "class": r.ini ? "baris-ini" : null }, [
          sel(r.periode + (r.ini ? " (dilihat)" : "")), sel("#" + r.peringkat + " / " + r.total, "tengah"),
          sel(ang(r.skor, 4), "angka"), sel(lencanaKategori(r.kategori))]));
      });
      isiRiwayat.push(E("h3", { "class": "sub-judul", teks: "Peringkat antar periode" }));
      isiRiwayat.push(bungkusTabel(E("table", {}, [E("thead", {}, [trp]), tbp])));
    } else {
      isiRiwayat.push(E("p", { "class": "kecil mb-0", teks: "Obat dengan nama ini belum tercatat pada periode lain, sehingga belum ada perbandingan peringkat antar periode." }));
    }
    f.appendChild(seksi("Riwayat", isiRiwayat));

    // aksi lanjutan
    var aksi = E("div", { "class": "flex gap-1 wrap" });
    if (s && document.getElementById("whatif")) {
      aksi.appendChild(E("button", { type: "button", "class": "btn btn-sekunder", "data-drill-whatif": d.id, teks: "Uji di What-If" }));
    }
    if (URL_DATA_OBAT) aksi.appendChild(E("a", { "class": "btn btn-sekunder", href: URL_DATA_OBAT, teks: "Buka Data Obat" }));
    if (aksi.children.length) f.appendChild(seksi(null, [aksi]));
    return f;
  }

  /* ------------------------------------------------------------------
     Interaksi
     ------------------------------------------------------------------ */
  function dariElemen(t) {
    buka(t.getAttribute("data-drill"), t.getAttribute("data-kunci"), dlg.contains(t));
  }

  document.addEventListener("click", function (e) {
    var t = e.target.closest ? e.target.closest("[data-drill]") : null;
    if (t) { e.preventDefault(); dariElemen(t); return; }
    if (!dlg.contains(e.target)) return;
    var k;
    if ((k = e.target.closest("[data-drill-ke]"))) {
      tumpukan.length = Number(k.getAttribute("data-drill-ke")) + 1;
      render(true);
    } else if (e.target.closest("[data-drill-tutup]")) {
      dlg.close();
    } else if (e.target.closest("[data-drill-hapus-filter]")) {
      var l = atas(); if (l) { l.filter = { q: "", kat: "" }; elCari.value = ""; elKat.value = ""; terapkanFilter(); }
    } else if ((k = e.target.closest("[data-drill-whatif]"))) {
      var id = Number(k.getAttribute("data-drill-whatif"));
      dlg.close();
      document.dispatchEvent(new CustomEvent("whatif:pilih-obat", { detail: { id: id } }));
    } else if (e.target.closest("#drill-ulang")) {
      var la = atas(); if (la) { muat(la); render(false); }
    }
  });

  document.addEventListener("keydown", function (e) {
    if (e.key !== "Enter" && e.key !== " ") return;
    var t = e.target;
    if (t && t.matches && t.matches("[data-drill]")) { e.preventDefault(); dariElemen(t); }
  });

  btnKembali.addEventListener("click", function () {
    if (tumpukan.length > 1) { tumpukan.pop(); render(true); } else { dlg.close(); }
  });
  btnReset.addEventListener("click", function () { dlg.close(); });
  dlg.addEventListener("close", function () {
    if (dlg.open) return;                         // sudah dibuka lagi sebelum event close diproses
    tumpukan = []; elCari.value = ""; elKat.value = "";
  });

  elCari.addEventListener("input", function () { var l = atas(); if (l) { l.filter.q = elCari.value; terapkanFilter(); } });
  elKat.addEventListener("change", function () { var l = atas(); if (l) { l.filter.kat = elKat.value; terapkanFilter(); } });

  /* API kecil untuk skrip lain (mis. What-If): SPK.drill.buka("obat", 12) */
  window.SPK.drill = { buka: function (jenis, kunci) { buka(jenis, kunci, false); } };
})();
