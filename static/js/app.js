/* APOTEK NURANI FARMA - JS ringan (tanpa dependensi).
   Isi: menu seluler, pesan, dialog konfirmasi, modal umum, pembantu fetch + CSRF, grafik SVG. */
(function () {
  "use strict";

  var $ = function (sel, root) { return (root || document).querySelector(sel); };
  var $$ = function (sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); };

  /* ------------------------------------------------------------------
     Format angka Indonesia (1.234,56)
     ------------------------------------------------------------------ */
  function angka(x, desimal) {
    var n = Number(x);
    if (!isFinite(n)) return "-";
    return n.toLocaleString("id-ID", {
      minimumFractionDigits: desimal || 0,
      maximumFractionDigits: desimal || 0
    });
  }

  /* ------------------------------------------------------------------
     fetch + token CSRF
     ------------------------------------------------------------------ */
  function csrf() { return document.body.getAttribute("data-csrf") || ""; }

  function kirimJson(url, body) {
    return fetch(url, {
      method: "POST",
      credentials: "same-origin",
      headers: { "Content-Type": "application/json", "Accept": "application/json", "X-CSRF-Token": csrf() },
      body: JSON.stringify(body || {})
    }).then(function (r) {
      return r.json().catch(function () { return {}; }).then(function (data) {
        if (!r.ok) throw new Error(data.error || ("Permintaan gagal (" + r.status + ")"));
        return data;
      });
    });
  }

  function ambilJson(url) {
    return fetch(url, {
      method: "GET",
      credentials: "same-origin",
      headers: { "Accept": "application/json" }
    }).then(function (r) {
      return r.json().catch(function () { return {}; }).then(function (data) {
        if (!r.ok) throw new Error(data.error || ("Permintaan gagal (" + r.status + ")"));
        return data;
      });
    });
  }

  /* Pembuat elemen DOM yang aman (teks selalu lewat textContent, tidak pernah innerHTML).
     el("div", {class: "x", "data-a": 1}, ["teks", elemenAnak, null]) */
  function el(tag, attrs, anak) {
    var e = document.createElement(tag);
    for (var k in (attrs || {})) {
      if (!Object.prototype.hasOwnProperty.call(attrs, k) || attrs[k] == null || attrs[k] === false) continue;
      if (k === "class") e.className = attrs[k];
      else if (k === "teks") e.textContent = attrs[k];
      else e.setAttribute(k, attrs[k] === true ? "" : attrs[k]);
    }
    [].concat(anak == null ? [] : anak).forEach(function (a) {
      if (a == null || a === false) return;
      e.appendChild(typeof a === "object" ? a : document.createTextNode(String(a)));
    });
    return e;
  }

  function tunda(fn, ms) {
    var t;
    return function () {
      var a = arguments, self = this;
      clearTimeout(t);
      t = setTimeout(function () { fn.apply(self, a); }, ms || 250);
    };
  }

  /* ------------------------------------------------------------------
     Menu seluler
     ------------------------------------------------------------------ */
  function setMenu(buka) {
    document.body.classList.toggle("menu-terbuka", buka);
    var tombol = $("[data-menu-buka]");
    if (tombol) {
      tombol.setAttribute("aria-expanded", buka ? "true" : "false");
      tombol.setAttribute("aria-label", buka ? "Tutup menu" : "Buka menu");
    }
  }
  document.addEventListener("click", function (e) {
    if (e.target.closest("[data-menu-buka]")) {
      setMenu(!document.body.classList.contains("menu-terbuka"));
    } else if (e.target.closest("[data-menu-tutup]")) {
      setMenu(false);
    }
  });
  document.addEventListener("keydown", function (e) {
    if (e.key === "Escape" && document.body.classList.contains("menu-terbuka")) setMenu(false);
  });

  /* ------------------------------------------------------------------
     Pesan (flash) dan kirim otomatis pada <select>
     ------------------------------------------------------------------ */
  document.addEventListener("click", function (e) {
    var t = e.target.closest("[data-flash-tutup]");
    if (t) {
      var kotak = t.closest(".flash");
      var area = kotak && kotak.parentNode;
      if (kotak) kotak.remove();
      if (area && area.classList.contains("flash-area") && !area.children.length) area.remove();
    }
  });
  document.addEventListener("change", function (e) {
    var el = e.target;
    if (el.matches && el.matches("select[data-kirim-otomatis]") && el.form) el.form.submit();
  });

  /* ------------------------------------------------------------------
     Dialog konfirmasi: <form data-konfirmasi="Pesan"> atau
     <button|a data-konfirmasi="Pesan">. Opsi: data-konfirmasi-judul,
     data-konfirmasi-tombol, data-konfirmasi-bahaya="1".
     ------------------------------------------------------------------ */
  var dlg = $("#dlg-konfirmasi");

  function tanya(el, saatYa) {
    var pesan = el.getAttribute("data-konfirmasi") || "Lanjutkan tindakan ini?";
    if (!dlg || typeof dlg.showModal !== "function") {
      if (window.confirm(pesan)) saatYa();
      return;
    }
    var bahaya = el.getAttribute("data-konfirmasi-bahaya") === "1";
    $("#dlg-konfirmasi-judul").textContent = el.getAttribute("data-konfirmasi-judul") || "Konfirmasi";
    $("#dlg-konfirmasi-pesan").textContent = pesan;
    var ya = $("#dlg-konfirmasi-ya");
    ya.textContent = el.getAttribute("data-konfirmasi-tombol") || "Lanjutkan";
    ya.className = bahaya ? "btn btn-bahaya" : "btn";
    $("#dlg-konfirmasi-ikon").classList.toggle("bahaya", bahaya);

    dlg.returnValue = "";
    var selesai = function () {
      dlg.removeEventListener("close", selesai);
      if (dlg.returnValue === "ya") saatYa();
    };
    dlg.addEventListener("close", selesai);
    dlg.showModal();
    ya.focus();
  }

  document.addEventListener("submit", function (e) {
    var form = e.target;
    if (!form.matches || !form.matches("form[data-konfirmasi]")) return;
    if (form.__lolos) { form.__lolos = false; return; }
    e.preventDefault();
    var pengirim = e.submitter || null;
    tanya(form, function () {
      form.__lolos = true;
      if (form.requestSubmit) form.requestSubmit(pengirim); else form.submit();
    });
  });

  document.addEventListener("click", function (e) {
    var el = e.target.closest("button[data-konfirmasi], a[data-konfirmasi]");
    if (!el) return;
    e.preventDefault();
    tanya(el, function () {
      if (el.tagName === "A") { window.location.href = el.href; return; }
      var form = el.form;
      if (!form) return;
      form.__lolos = true;
      if (form.requestSubmit) form.requestSubmit(el); else form.submit();
    });
  });

  /* Dialog konfirmasi dari skrip: SPK.konfirmasi({pesan, judul, tombol, bahaya}, saatYa) */
  function konfirmasi(opsi, saatYa) {
    var peta = {
      "data-konfirmasi": opsi.pesan, "data-konfirmasi-judul": opsi.judul,
      "data-konfirmasi-tombol": opsi.tombol, "data-konfirmasi-bahaya": opsi.bahaya ? "1" : null
    };
    tanya({ getAttribute: function (n) { return peta[n] == null ? null : peta[n]; } }, saatYa);
  }

  /* ------------------------------------------------------------------
     Modal umum: [data-modal-buka="id"], [data-modal-tutup]
     Pengisian formulir edit: atribut data-isi-* pada tombol pembuka
     disalin ke elemen formulir ber-name sama (data-isi-nama -> name="nama").
     ------------------------------------------------------------------ */
  document.addEventListener("click", function (e) {
    var buka = e.target.closest("[data-modal-buka]");
    if (buka) {
      var m = document.getElementById(buka.getAttribute("data-modal-buka"));
      if (!m || typeof m.showModal !== "function") return;
      Array.prototype.forEach.call(buka.attributes, function (a) {
        if (a.name.indexOf("data-isi-") !== 0) return;
        var nama = a.name.slice(9);
        var f = m.querySelector('[name="' + nama + '"]');
        if (!f) return;
        if (f.type === "checkbox") f.checked = a.value === "1";
        else f.value = a.value;
      });
      var aksi = buka.getAttribute("data-aksi");
      var form = m.querySelector("form[method='post']");
      if (aksi && form) form.setAttribute("action", aksi);
      m.showModal();
      var pertama = m.querySelector("input:not([type=hidden]):not([readonly]), select, textarea");
      if (pertama) pertama.focus();
      return;
    }
    var tutup = e.target.closest("[data-modal-tutup]");
    if (tutup) {
      var d = tutup.closest("dialog");
      if (d) d.close();
      return;
    }
    // klik di luar kotak dialog (pada backdrop) menutup modal umum
    if (e.target.tagName === "DIALOG" && e.target.id !== "dlg-konfirmasi") {
      var r = e.target.getBoundingClientRect();
      if (e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom) e.target.close();
    }
  });


  /* ------------------------------------------------------------------
     Tabel: pencarian ([data-cari="#id,#id2"]), saring kategori
     ([data-kat-tabel="#id"] + <tr data-kat>), urut kolom (th.urut[data-urut]),
     tombol cetak ([data-cetak]).
     ------------------------------------------------------------------ */
  var saring = {};   // id tabel -> {q, kat}

  function terapkanSaring(tbl) {
    var st = saring[tbl.id] || {};
    var q = (st.q || "").toLowerCase(), kat = st.kat || "";
    // baris pendamping (.baris-insight) mengikuti baris induknya dan tidak ikut dihitung
    var baris = $$("tbody tr", tbl).filter(function (tr) { return !tr.classList.contains("baris-insight"); }), tampil = 0;
    baris.forEach(function (tr) {
      var ok = (!q || (tr.getAttribute("data-teks") || tr.textContent).toLowerCase().indexOf(q) >= 0) &&
               (!kat || tr.getAttribute("data-kat") === kat);
      tr.hidden = !ok;
      var det = tr.nextElementSibling;
      if (det && det.classList.contains("baris-insight")) det.hidden = !ok || !det.classList.contains("terbuka");
      if (ok) tampil++;
    });
    var info = document.getElementById("hitung-" + tbl.id);
    if (info) info.textContent = (q || kat) ? ("Menampilkan " + angka(tampil) + " dari " + angka(baris.length) + " obat") : "";
  }

  function untukTabel(daftarSel, fn) {
    String(daftarSel || "").split(",").forEach(function (sel) {
      var t = $(sel.trim());
      if (t && t.id) fn(t);
    });
  }

  document.addEventListener("input", function (e) {
    var el = e.target;
    if (!el.matches || !el.matches("input[data-cari]")) return;
    untukTabel(el.getAttribute("data-cari"), function (t) {
      (saring[t.id] = saring[t.id] || {}).q = el.value;
      terapkanSaring(t);
    });
  });
  document.addEventListener("change", function (e) {
    var el = e.target;
    if (!el.matches || !el.matches("select[data-kat-tabel]")) return;
    untukTabel(el.getAttribute("data-kat-tabel"), function (t) {
      (saring[t.id] = saring[t.id] || {}).kat = el.value;
      terapkanSaring(t);
    });
  });

  function urutkan(th) {
    var tbl = th.closest("table");
    if (!tbl) return;
    var idx = Array.prototype.indexOf.call(th.parentNode.children, th);
    var naik = th.getAttribute("aria-sort") !== "ascending";
    $$("th[aria-sort]", tbl).forEach(function (x) { x.removeAttribute("aria-sort"); });
    th.setAttribute("aria-sort", naik ? "ascending" : "descending");
    var tbody = $("tbody", tbl);
    var baris = $$("tr", tbody);
    var angkaSaja = th.getAttribute("data-urut") === "angka";
    function kunci(tr) {
      var c = tr.children[idx];
      var v = c.hasAttribute("data-nilai") ? c.getAttribute("data-nilai") : c.textContent.trim();
      return angkaSaja ? parseFloat(v) : String(v).toLowerCase();
    }
    baris.sort(function (a, b) {
      var x = kunci(a), y = kunci(b);
      if (x === y) return 0;
      return (x > y ? 1 : -1) * (naik ? 1 : -1);
    });
    baris.forEach(function (tr) { tbody.appendChild(tr); });
  }
  document.addEventListener("click", function (e) {
    var th = e.target.closest && e.target.closest("th.urut");
    if (th) urutkan(th);
    if (e.target.closest && e.target.closest("[data-cetak]")) window.print();
  });
  document.addEventListener("keydown", function (e) {
    if ((e.key === "Enter" || e.key === " ") && e.target.matches && e.target.matches("th.urut")) {
      e.preventDefault();
      urutkan(e.target);
    }
  });

  /* ------------------------------------------------------------------
     Grafik SVG
     ------------------------------------------------------------------ */
  var NS = "http://www.w3.org/2000/svg";
  function s(tag, attrs, teks) {
    var el = document.createElementNS(NS, tag);
    for (var k in attrs) if (Object.prototype.hasOwnProperty.call(attrs, k)) el.setAttribute(k, attrs[k]);
    if (teks != null) el.textContent = teks;
    return el;
  }
  function potong(t, n) { t = String(t); return t.length > n ? t.slice(0, n - 1) + "…" : t; }
  function kosongkan(el) { while (el.firstChild) el.removeChild(el.firstChild); }

  /* Batang horizontal. data = {label:[...], nilai:[...]} */
  function batangH(el, data, opsi) {
    opsi = opsi || {};
    kosongkan(el);
    var label = data.label || [], nilai = data.nilai || [];
    if (!label.length) { el.textContent = "Belum ada data."; return; }
    var des = opsi.desimal == null ? 4 : opsi.desimal;
    var W = opsi.lebar || 640, kiri = opsi.kiri || 170, kanan = 64, baris = opsi.tinggiBaris || 28, atas = 6;
    var H = atas + baris * label.length + 6;
    var maks = opsi.maks || Math.max.apply(null, nilai.concat([1e-9]));
    var svg = s("svg", { viewBox: "0 0 " + W + " " + H, role: "img", "aria-label": opsi.judul || "Grafik batang" });
    label.forEach(function (lb, i) {
      var y = atas + i * baris;
      var lebar = Math.max(0, (nilai[i] / maks) * (W - kiri - kanan));
      var g = s("g", {});
      if (data.kunci && data.kunci[i] != null) {   // dapat diklik: ditangani skrip drill down via [data-drill]
        g.setAttribute("class", "g-klik");
        g.setAttribute("data-drill", opsi.klik || "obat");
        g.setAttribute("data-kunci", data.kunci[i]);
        g.setAttribute("tabindex", "0");
        g.setAttribute("role", "button");
        g.setAttribute("aria-label", "Telusuri " + lb + ": " + angka(nilai[i], des));
      }
      g.appendChild(s("title", {}, lb + ": " + angka(nilai[i], des)));
      if (data.kunci && data.kunci[i] != null) {   // area klik selebar satu baris
        g.appendChild(s("rect", { "class": "g-hit", x: 0, y: y, width: W, height: baris, rx: 6, fill: "transparent" }));
      }
      g.appendChild(s("text", { x: kiri - 10, y: y + baris / 2 + 4, "text-anchor": "end" }, potong(lb, opsi.potong || 26)));
      g.appendChild(s("rect", { "class": "g-batang", x: kiri, y: y + 5, width: lebar, height: baris - 10, rx: 4 }));
      g.appendChild(s("text", { "class": "g-nilai", x: kiri + lebar + 8, y: y + baris / 2 + 4 }, angka(nilai[i], des)));
      svg.appendChild(g);
    });
    el.appendChild(svg);
  }

  /* Grafik garis multi-seri.
     data = {x:["0%","10%",...], seri:[{nama:"Obat A", nilai:[...]}, ...]}
     opsi.balik = true untuk sumbu-y terbalik (cocok untuk peringkat: 1 di atas). */
  function garis(el, data, opsi) {
    opsi = opsi || {};
    kosongkan(el);
    var xs = data.x || [], seri = data.seri || [];
    if (!xs.length || !seri.length) { el.textContent = "Belum ada data."; return; }
    var des = opsi.desimal == null ? 4 : opsi.desimal;
    var W = opsi.lebar || 640, H = opsi.tinggi || 300, m = { a: 14, k: 20, b: 36, l: opsi.kiri || 52 };
    var semua = [];
    seri.forEach(function (sr) { semua = semua.concat(sr.nilai); });
    var lo = opsi.min != null ? opsi.min : Math.min.apply(null, semua);
    var hi = opsi.maks != null ? opsi.maks : Math.max.apply(null, semua);
    if (hi === lo) { hi += 1; lo -= opsi.min != null ? 0 : 1; }
    var px = function (i) { return m.l + (xs.length === 1 ? 0 : (i / (xs.length - 1)) * (W - m.l - m.k)); };
    var py = function (v) {
      var t = (v - lo) / (hi - lo);
      if (opsi.balik) t = 1 - t;
      return m.a + (1 - t) * (H - m.a - m.b);
    };
    var svg = s("svg", { viewBox: "0 0 " + W + " " + H, role: "img", "aria-label": opsi.judul || "Grafik garis" });
    for (var g = 0; g <= 4; g++) {
      var v = lo + (hi - lo) * (g / 4), y = py(v);
      svg.appendChild(s("line", { "class": "g-garis-kisi", x1: m.l, x2: W - m.k, y1: y, y2: y }));
      svg.appendChild(s("text", { x: m.l - 8, y: y + 4, "text-anchor": "end" }, angka(v, opsi.desimalSumbu == null ? des : opsi.desimalSumbu)));
    }
    var langkah = Math.ceil(xs.length / 11);
    xs.forEach(function (lb, i) {
      if (i % langkah) return;
      svg.appendChild(s("text", { x: px(i), y: H - 12, "text-anchor": "middle" }, lb));
    });
    svg.appendChild(s("line", { "class": "g-sumbu", x1: m.l, x2: W - m.k, y1: H - m.b, y2: H - m.b }));

    var legenda = document.createElement("div");
    legenda.className = "legenda";
    seri.forEach(function (sr, idx) {
      var nomor = (idx % 6) + 1;
      var kelas = "seri-" + nomor;
      var pts = sr.nilai.map(function (v, i) { return px(i) + "," + py(v); }).join(" ");
      var gr = s("g", { "class": kelas });
      gr.appendChild(s("polyline", { points: pts, fill: "none", style: "stroke:var(--c)", "stroke-width": 2.2, "stroke-linejoin": "round", "stroke-linecap": "round" }));
      sr.nilai.forEach(function (v, i) {
        var c = s("circle", { cx: px(i), cy: py(v), r: 3.2, style: "fill:var(--c)" });
        c.appendChild(s("title", {}, sr.nama + " @ " + xs[i] + ": " + angka(v, des)));
        gr.appendChild(c);
      });
      svg.appendChild(gr);
      var item = document.createElement("span");
      item.className = kelas;
      var kotak = document.createElement("i");
      kotak.style.background = "var(--c)";
      item.appendChild(kotak);
      item.appendChild(document.createTextNode(sr.nama));
      legenda.appendChild(item);
    });
    el.appendChild(svg);
    el.appendChild(legenda);
  }

  /* Inisialisasi otomatis: <div class="grafik" data-grafik="batang|garis" data-json='{...}'> */
  function mulaiGrafik(root) {
    $$("[data-grafik]", root).forEach(function (el) {
      var data;
      try { data = JSON.parse(el.getAttribute("data-json") || "{}"); } catch (err) { return; }
      var opsi = {};
      try { opsi = JSON.parse(el.getAttribute("data-opsi") || "{}"); } catch (err2) { /* abaikan */ }
      if (el.getAttribute("data-grafik") === "garis") garis(el, data, opsi);
      else batangH(el, data, opsi);
    });
  }
  document.addEventListener("DOMContentLoaded", function () { mulaiGrafik(document); });

  /* API publik untuk skrip halaman */
  window.SPK = {
    angka: angka,
    kirimJson: kirimJson,
    ambilJson: ambilJson,
    konfirmasi: konfirmasi,
    el: el,
    kosongkan: kosongkan,
    tunda: tunda,
    csrf: csrf,
    grafik: { batangH: batangH, garis: garis, mulai: mulaiGrafik }
  };
})();
