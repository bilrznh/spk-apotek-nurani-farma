/* Halaman Kriteria: pratinjau bobot AHP + Consistency Ratio langsung saat penilaian diisi.
   Rumus sama dengan spk_engine.ahp_hitung (normalisasi kolom, bobot = rata-rata baris). */
(function () {
  "use strict";

  var form = document.getElementById("form-kriteria");
  var panel = document.getElementById("pratinjau");
  if (!form || !panel) return;

  var RI = { 1: 0, 2: 0, 3: 0.58, 4: 0.90, 5: 1.12, 6: 1.24, 7: 1.32, 8: 1.41, 9: 1.45, 10: 1.49 };
  var kodes = JSON.parse(panel.getAttribute("data-kodes") || "[]");
  var batas = parseFloat(panel.getAttribute("data-batas")) || 0.1;
  var crTersimpan = parseFloat(panel.getAttribute("data-cr-simpan"));
  var skala = JSON.parse(form.getAttribute("data-skala") || "[]");
  var nama = JSON.parse(form.getAttribute("data-nama") || "{}");
  var inputs = Array.prototype.slice.call(form.querySelectorAll("input.saaty"));
  var n = kodes.length;

  var elStatus = document.getElementById("pv-status");
  var elLambda = document.getElementById("pv-lambda");
  var elCi = document.getElementById("pv-ci");
  var elRi = document.getElementById("pv-ri");
  var elKet = document.getElementById("pv-ket");
  var elGrafik = document.getElementById("pv-grafik");
  var opsiGrafik = {};
  try { opsiGrafik = JSON.parse(elGrafik.getAttribute("data-opsi") || "{}"); } catch (e) { /* abaikan */ }

  /* '3', '1/3', '0,5' -> angka; null bila tidak valid / di luar 1/9..9 (sama dengan parse_saaty di app.py) */
  function baca(teks) {
    var s = String(teks || "").trim().replace(",", ".");
    var v;
    if (s.indexOf("/") >= 0) {
      var p = s.split("/");
      if (p.length !== 2) return null;
      v = parseFloat(p[0]) / parseFloat(p[1]);
    } else {
      v = Number(s);
      if (s === "") return null;
    }
    if (!isFinite(v)) return null;
    return (v >= 1 / 9 - 1e-9 && v <= 9 + 1e-9) ? v : null;
  }

  function tingkat(v) {
    var k = Math.max(1, Math.min(9, Math.round(v >= 1 ? v : 1 / v)));
    return skala[k - 1] || "";
  }

  function tulisArti(sel, a, b, v) {
    sel.textContent = "";
    if (v == null) { sel.textContent = "Nilai belum valid (1/9 s.d. 9)."; return; }
    if (Math.abs(v - 1) < 1e-9) {
      sel.appendChild(document.createTextNode("Kedua kriteria "));
      var s = document.createElement("b"); s.textContent = "sama penting"; sel.appendChild(s);
      return;
    }
    var unggul = v > 1 ? a : b;
    var b1 = document.createElement("b"); b1.textContent = nama[unggul] || unggul;
    sel.appendChild(b1);
    sel.appendChild(document.createTextNode(" lebih penting (" + tingkat(v).toLowerCase() + ")"));
  }

  function nilaiBaris(a, b) {
    var inp = form.querySelector('input.saaty[data-a="' + a + '"][data-b="' + b + '"]');
    if (inp) return { inp: inp, v: baca(inp.value) };
    var st = form.querySelector('[data-a="' + a + '"][data-b="' + b + '"][data-nilai]');
    return { inp: null, v: st ? parseFloat(st.getAttribute("data-nilai")) : null };
  }

  function perbaruiArti() {
    Array.prototype.forEach.call(form.querySelectorAll("[data-interp]"), function (sel) {
      var ab = sel.getAttribute("data-interp").split("|");
      var x = nilaiBaris(ab[0], ab[1]);
      if (x.inp) x.inp.classList.toggle("salah", x.v == null);
      tulisArti(sel, ab[0], ab[1], x.v);
    });
  }

  function hitung() {
    var A = [], i, j;
    for (i = 0; i < n; i++) { A.push([]); for (j = 0; j < n; j++) A[i].push(i === j ? 1 : null); }
    for (i = 0; i < n; i++) {
      for (j = i + 1; j < n; j++) {
        var v = nilaiBaris(kodes[i], kodes[j]).v;
        if (v == null) return null;
        A[i][j] = v; A[j][i] = 1 / v;
      }
    }
    var jumlah = [];
    for (j = 0; j < n; j++) { var t = 0; for (i = 0; i < n; i++) t += A[i][j]; jumlah.push(t); }
    var bobot = [];
    for (i = 0; i < n; i++) { var r = 0; for (j = 0; j < n; j++) r += A[i][j] / jumlah[j]; bobot.push(r / n); }
    var lambda = 0;
    for (i = 0; i < n; i++) { var aw = 0; for (j = 0; j < n; j++) aw += A[i][j] * bobot[j]; lambda += aw / bobot[i]; }
    lambda /= n;
    var ci = n > 1 ? (lambda - n) / (n - 1) : 0;
    var ri = RI.hasOwnProperty(n) ? RI[n] : RI[10];
    var cr = ri > 0 ? ci / ri : 0;
    return { bobot: bobot, lambda: lambda, ci: ci, ri: ri, cr: cr, konsisten: cr <= batas + 1e-12 };
  }

  function berubah() {
    return inputs.some(function (i) { return i.value !== i.defaultValue; });
  }

  function gambar() {
    perbaruiArti();
    var h = hitung();
    if (!h) {
      elStatus.className = "pill pill-abu";
      elStatus.textContent = "Nilai belum valid";
      elLambda.textContent = elCi.textContent = elRi.textContent = "-";
      elKet.textContent = "Perbaiki isian bertanda merah.";
      return;
    }
    elStatus.className = "pill " + (h.konsisten ? "pill-ok" : "pill-bad");
    elStatus.textContent = (h.konsisten ? "KONSISTEN" : "TIDAK KONSISTEN") + " · CR " + SPK.angka(h.cr, 4);
    elLambda.textContent = SPK.angka(h.lambda, 4);
    elCi.textContent = SPK.angka(h.ci, 4);
    elRi.textContent = SPK.angka(h.ri, 2);
    elKet.textContent = berubah() ? "Pratinjau dari isian Anda (belum disimpan)." : "Dari nilai tersimpan.";
    SPK.grafik.batangH(elGrafik, {
      label: kodes.map(function (k) { return k + " " + (nama[k] || ""); }),
      nilai: h.bobot.map(function (b) { return b * 100; })
    }, opsiGrafik);
  }

  form.addEventListener("input", function (e) {
    if (e.target && e.target.classList && e.target.classList.contains("saaty")) gambar();
  });

  /* Kunci pratinjau awal pada nilai tersimpan; hanya gambar ulang bila ada isian (mode Admin). */
  perbaruiArti();
  if (inputs.length && isFinite(crTersimpan)) {
    var h0 = hitung();
    if (h0 && Math.abs(h0.cr - crTersimpan) > 1e-6 && window.console) {
      console.warn("Pratinjau CR berbeda dari nilai server:", h0.cr, crTersimpan);
    }
  }
})();
