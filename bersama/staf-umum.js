/* Nenamka CALAKAN - fungsi bersama halaman staf (admin, guru, pengawas).
 * Dimuat setelah config.js. Menyediakan objek global NC. */
window.NC = (function () {
  'use strict';

  var CFG = window.CONFIG || {};
  var KUNCI = 'nc_staf';
  var sesi = null;
  try { sesi = JSON.parse(sessionStorage.getItem(KUNCI) || 'null'); } catch (e) { sesi = null; }

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function simpan(token, profil) {
    sesi = { token: token, profil: profil };
    try { sessionStorage.setItem(KUNCI, JSON.stringify(sesi)); } catch (e) {}
  }

  function hapus() {
    sesi = null;
    try { sessionStorage.removeItem(KUNCI); } catch (e) {}
  }

  function keluar() {
    hapus();
    location.replace('staf.html');
  }

  /** Memastikan sudah masuk dengan peran yang diizinkan; bila tidak, kembali ke halaman masuk. */
  function wajibMasuk(peranDiizinkan) {
    if (!sesi || !sesi.profil || peranDiizinkan.indexOf(sesi.profil.peran) < 0) {
      location.replace('staf.html');
      return null;
    }
    return sesi;
  }

  function api(aksi, data, batasMs) {
    var ctl = new AbortController();
    var t = setTimeout(function () { ctl.abort(); }, batasMs || 30000);
    return fetch(CFG.URL_GAS, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },   // menghindari preflight CORS
      body: JSON.stringify({ aksi: aksi, data: data || null, token: sesi ? sesi.token : null }),
      signal: ctl.signal
    }).then(function (res) { return res.json(); })
      .then(function (j) {
        clearTimeout(t);
        if (j && j.ok === false && /^Sesi berakhir/.test(j.pesan || '')) keluar();
        return j;
      }, function (e) { clearTimeout(t); throw e; });
  }

  function login(username, sandi) {
    return api('login', { jenis: 'staf', id: username, sandi: sandi }).then(function (j) {
      if (j.ok) simpan(j.token, j.profil);
      return j;
    });
  }

  // ---- notifikasi singkat
  var toastEl = null, toastId = null;
  function toast(pesan, jenis) {
    if (!toastEl) {
      toastEl = document.createElement('div');
      document.body.appendChild(toastEl);
    }
    toastEl.className = 'fixed bottom-6 left-1/2 -translate-x-1/2 z-[90] text-white text-sm px-4 py-2 rounded-lg shadow-lg max-w-[90%] text-center ' +
      (jenis === 'galat' ? 'bg-red-600' : 'bg-gray-900');
    toastEl.textContent = pesan;
    toastEl.style.display = 'block';
    clearTimeout(toastId);
    toastId = setTimeout(function () { toastEl.style.display = 'none'; }, 4500);
  }

  // ---- pemuat layar penuh
  var loaderEl = null;
  function loader(aktif, teks) {
    if (!loaderEl) {
      loaderEl = document.createElement('div');
      loaderEl.className = 'fixed inset-0 bg-white/80 z-[85] flex flex-col gap-3 items-center justify-center';
      loaderEl.innerHTML = '<div style="border:4px solid #f3f3f3;border-top:4px solid #3498db;border-radius:50%;width:30px;height:30px;animation:nc-spin 1s linear infinite"></div>' +
        '<p class="text-sm text-gray-600" data-teks></p>' +
        '<style>@keyframes nc-spin{to{transform:rotate(360deg)}}</style>';
      loaderEl.style.display = 'none';
      document.body.appendChild(loaderEl);
    }
    loaderEl.querySelector('[data-teks]').textContent = teks || '';
    loaderEl.style.display = aktif ? 'flex' : 'none';
  }

  // ---- pilihan kelas/kelompok peserta (dropdown + ketik), dipakai Paket Soal dan Perpustakaan Soal
  var KETIK = '*ketik*';     // bukan nama kelas yang sah, jadi tidak mungkin tertukar
  var jumlahSiswa = null;    // jumlah siswa aktif per kelas; hanya admin yang boleh membaca daftar siswa
  var pilihan = {};          // awalan id -> { asal, lain }
  function el(id) { return document.getElementById(id); }

  function kelasHtml(aw) {
    return '<select id="' + aw + '-kelas" class="w-full border border-gray-300 rounded-lg px-3 py-2"></select>' +
      '<div id="' + aw + '-kelas-wadah" class="hidden mt-2"><input id="' + aw + '-kelas-ketik" aria-label="Ketik kelas atau kelompok" placeholder="Misalnya OSNMAT atau 9A, OSNMAT" autocomplete="off" class="w-full border border-gray-300 rounded-lg px-3 py-2">' +
      '<p class="text-xs text-gray-500 mt-1">Huruf dan angka, maksimal 8 karakter. Beberapa dipisah koma.</p></div>';
  }

  function kelasGambar(aw, pilih) {
    var sel = el(aw + '-kelas'), p = pilihan[aw];
    if (!sel || !p) return;
    var ada = {}, n = jumlahSiswa;
    function tambah(k) { k = String(k || '').trim().toUpperCase(); if (/^[0-9A-Z]{1,8}$/.test(k)) ada[k] = true; }
    tambah(CFG.NAMA_KELAS);
    Object.keys(n || {}).forEach(tambah);
    p.lain.forEach(function (x) { String(x).split(',').forEach(tambah); });
    p.asal.split(',').forEach(tambah);
    var daftar = Object.keys(ada).sort();
    if (p.asal && !ada[p.asal]) daftar.push(p.asal);   // paket untuk beberapa kelas sekaligus
    sel.innerHTML = daftar.map(function (k) {
      var jml = n ? k.split(',').reduce(function (t, x) { return t + (n[x.trim()] || 0); }, 0) : null;
      return '<option value="' + esc(k) + '">' + esc(k.split(',').join(', ')) + (jml === null ? '' : jml ? ' (' + jml + ' siswa)' : ' (belum ada siswa)') + '</option>';
    }).join('') + '<option value="' + KETIK + '">Lainnya atau beberapa kelas (ketik)...</option>';
    sel.value = pilih;
    el(aw + '-kelas-wadah').classList.toggle('hidden', sel.value !== KETIK);
  }

  /** Mengisi dropdown. asal: kelas terpilih; lain: kelas lain yang ditawarkan. Jumlah siswa menyusul di latar (admin). */
  function kelasIsi(aw, asal, lain) {
    pilihan[aw] = { asal: String(asal || '').toUpperCase().replace(/\s+/g, ''), lain: lain || [] };
    el(aw + '-kelas-ketik').value = '';
    kelasGambar(aw, pilihan[aw].asal);
    el(aw + '-kelas').onchange = function () {
      var ketik = this.value === KETIK;
      el(aw + '-kelas-wadah').classList.toggle('hidden', !ketik);
      if (ketik) el(aw + '-kelas-ketik').focus();
    };
    if (!sesi || !sesi.profil || sesi.profil.peran !== 'admin') return;
    api('siswa_daftar').then(function (j) {
      if (!j.ok) return;
      jumlahSiswa = {};
      j.siswa.forEach(function (s) { var k = String(s.kelas).trim().toUpperCase(); if (s.aktif && k) jumlahSiswa[k] = (jumlahSiswa[k] || 0) + 1; });
      if (el(aw + '-kelas')) kelasGambar(aw, el(aw + '-kelas').value);
    }).catch(function () {});   // tanpa jumlah siswa pun pilihan kelas tetap dapat dipakai
  }

  function kelasNilai(aw) {
    var v = el(aw + '-kelas').value;
    return (v === KETIK ? el(aw + '-kelas-ketik').value : v).trim();
  }

  return {
    kelas: { html: kelasHtml, isi: kelasIsi, nilai: kelasNilai },
    CFG: CFG, esc: esc, simpan: simpan, hapus: hapus, keluar: keluar, wajibMasuk: wajibMasuk,
    sesi: function () { return sesi; }, api: api, login: login, toast: toast, loader: loader
  };
})();
