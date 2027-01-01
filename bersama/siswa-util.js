/* Nenamka CALAKAN - fungsi murni untuk impor siswa, impor guru/pengawas, dan kartu login.
 * Tidak menyentuh DOM, sehingga bisa diuji terpisah. Menyediakan SiswaUtil. */
(function (root) {
  'use strict';

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  /** "9 a" -> "9A" */
  function normKelas(s) {
    return String(s == null ? '' : s).toUpperCase().replace(/[\s.\-_]/g, '');
  }

  /**
   * Membersihkan NISN dari sel Excel.
   * Angka yang kehilangan nol di depan (kebiasaan Excel) dilengkapi menjadi 10 digit.
   */
  function normNisn(raw) {
    var s;
    var catatan = '';
    if (typeof raw === 'number') {
      s = String(Math.round(raw));
      if (/^\d+$/.test(s) && s.length < 10) {
        s = ('0000000000' + s).slice(-10);
        catatan = 'NISN dilengkapi angka nol di depan';
      }
    } else {
      s = String(raw == null ? '' : raw).replace(/[\s'`]/g, '');
    }
    if (!s) return { nisn: '', galat: 'NISN kosong', catatan: '' };
    if (!/^\d+$/.test(s)) return { nisn: s, galat: 'NISN harus berupa angka', catatan: '' };
    if (s.length !== 10) return { nisn: s, galat: 'NISN harus 10 digit (terbaca ' + s.length + ' digit)', catatan: '' };
    return { nisn: s, galat: '', catatan: catatan };
  }

  /** Menemukan baris judul (NISN, Kelas, Nama) lalu memetakan isi sheet. aoa = larik baris dari sheet. */
  function petakanBaris(aoa) {
    var kepala = -1;
    var kol = {};
    var batas = Math.min(aoa.length, 15);
    for (var i = 0; i < batas; i++) {
      var sel = (aoa[i] || []).map(function (c) { return String(c == null ? '' : c).trim().toLowerCase(); });
      if (sel.indexOf('nisn') >= 0) {
        kepala = i;
        sel.forEach(function (c, j) {
          if (c === 'nisn') kol.nisn = j;
          else if (c === 'kelas') kol.kelas = j;
          else if (['nama', 'nama lengkap', 'nama peserta', 'nama siswa'].indexOf(c) >= 0) kol.nama = j;
        });
        break;
      }
    }
    if (kepala < 0) return { galat: 'Baris judul dengan kolom NISN tidak ditemukan.' };
    var hilang = ['nisn', 'kelas', 'nama'].filter(function (k) { return kol[k] === undefined; });
    if (hilang.length) return { galat: 'Kolom tidak ditemukan: ' + hilang.join(', ').toUpperCase() + '.' };

    var baris = [];
    for (var r = kepala + 1; r < aoa.length; r++) {
      var row = aoa[r] || [];
      var n = row[kol.nisn], k = row[kol.kelas], m = row[kol.nama];
      var kosong = [n, k, m].every(function (x) { return x === '' || x == null; });
      if (kosong) continue;
      baris.push({ no: r + 1, nisn: n, kelas: k, nama: m });
    }
    return { baris: baris };
  }

  /**
   * Memeriksa baris hasil petakanBaris.
   * opsi: { kelasSaya, hanyaKelas, ada: {nisn: true} }
   * status: baru | perbarui | lewati | galat
   */
  function validasi(baris, opsi) {
    opsi = opsi || {};
    var kelasSaya = normKelas(opsi.kelasSaya);
    var hanya = !!opsi.hanyaKelas;
    var ada = opsi.ada || {};
    var pertama = {};
    return baris.map(function (b) {
      var kelas = normKelas(b.kelas);
      var nama = String(b.nama == null ? '' : b.nama).replace(/\s+/g, ' ').trim();
      var n = normNisn(b.nisn);
      var o = { no: b.no, nisn: n.nisn, kelas: kelas, nama: nama, status: '', pesan: '', catatan: n.catatan || '' };

      if (hanya && kelasSaya && kelas && kelas !== kelasSaya) {
        o.status = 'lewati';
        o.pesan = 'Kelas lain (' + kelas + ')';
        return o;
      }
      var galat = '';
      if (!nama) galat = 'Nama kosong';
      else if (n.galat) galat = n.galat;
      else if (!kelas) galat = 'Kelas kosong';
      else if (!/^[0-9A-Z]{1,8}$/.test(kelas)) galat = 'Kelas tidak valid';
      else if (pertama[n.nisn] !== undefined) galat = 'NISN ganda dengan baris ' + pertama[n.nisn];
      if (galat) {
        o.status = 'galat';
        o.pesan = galat;
        return o;
      }
      pertama[n.nisn] = b.no;
      o.status = ada[n.nisn] ? 'perbarui' : 'baru';
      return o;
    });
  }

  /** QR (SVG) berisi alamat halaman ujian kelas. Hanya alamat: Username dan Password tidak pernah dimasukkan. */
  function svgQr(teks, pembuat) {
    if (!teks || typeof pembuat !== 'function') return '';
    try {
      var qr = pembuat(0, 'M');
      qr.addData(teks); qr.make();
      var n = qr.getModuleCount(), tepi = 2, d = '';
      for (var b = 0; b < n; b++) for (var k = 0; k < n; k++) if (qr.isDark(b, k)) d += 'M' + (k + tepi) + ' ' + (b + tepi) + 'h1v1h-1z';
      return '<svg class="kartu-qr" viewBox="0 0 ' + (n + 2 * tepi) + ' ' + (n + 2 * tepi) + '" shape-rendering="crispEdges" role="img" aria-label="QR alamat ujian"><path fill="#000" d="' + d + '"/></svg>';
    } catch (e) { return ''; }
  }

  /**
   * Kerangka cetak: 8 kartu per halaman A4. isi(s) mengembalikan {judul: [baris], atas: [[label, html]], bawah: [[label, html]]}.
   * info.alamat = alamat yang dibuka QR; info.pembuatQr = fungsi qrcode (qrcode.js). Tanpa keduanya kartu tetap tercetak tanpa QR.
   */
  function cetakKartu(daftar, info, labelAlamat, isi) {
    info = info || {};
    var qr = svgQr(info.alamat, info.pembuatQr);
    var alamat = info.alamat ? '<div class="kartu-alamat">' + labelAlamat + ': <strong>' + esc(String(info.alamat).replace(/^https?:\/\//, '')) + '</strong></div>' : '';
    var logoKiri = info.logo_kiri || '../bersama/logo-majalengka.png';
    var logoKanan = info.logo_kanan || '../bersama/logo-smpn6.png';
    var ta = info.tahun_ajaran ? '<span>Tahun Ajaran ' + esc(info.tahun_ajaran) + '</span>' : '';
    function tabel(baris) {
      return '<table class="kartu-isi">' + baris.map(function (b) { return '<tr><td>' + b[0] + '</td><td>:</td><td>' + b[1] + '</td></tr>'; }).join('') + '</table>';
    }
    var halaman = [];
    for (var i = 0; i < daftar.length; i += 8) halaman.push(daftar.slice(i, i + 8));
    return halaman.map(function (hal) {
      return '<div class="halaman-cetak">' + hal.map(function (s) {
        var k = isi(s);
        return '<div class="kartu">' +
          '<div class="kartu-kop">' +
          '<img class="kartu-logo" src="' + esc(logoKiri) + '" alt="">' +
          '<div class="kartu-judul"><strong>' + esc(info.sekolah || '') + '</strong>' +
          k.judul.map(function (j) { return '<span>' + j + '</span>'; }).join('') + ta + '</div>' +
          '<img class="kartu-logo" src="' + esc(logoKanan) + '" alt="">' +
          '</div>' +
          tabel(k.atas) + '<div class="kartu-badan">' + tabel(k.bawah) + qr + '</div>' + alamat +
          '</div>';
      }).join('') + '</div>';
    }).join('');
  }

  /** Username/password siswa pada kartu. */
  function kode(teks) { return '<span class="kartu-kode">' + esc(teks) + '</span>'; }

  /** Username/password staf: huruf berlebar tetap (l, I, 1, O, 0 mudah dibedakan); ukuran mengikuti teks terpanjang agar tidak menabrak QR. */
  function kodeStaf(teks, terpanjang) {
    return '<span class="kartu-kode-staf' + (terpanjang > 15 ? ' kecil' : terpanjang > 12 ? ' sedang' : '') + '">' + esc(teks) + '</span>';
  }

  /** Kartu siswa. daftar: [{nama, kelas, no_peserta, sandi}] */
  function bentukKartu(daftar, info) {
    return cetakKartu(daftar, info, 'Alamat ujian', function (s) {
      return {
        judul: ['KARTU LOGIN CBT NENAMKA CALAKAN'],
        atas: [['Nama', '<strong>' + esc(s.nama) + '</strong>']],
        bawah: [['Kelas', esc(s.kelas)], ['Username', kode(s.no_peserta)], ['Password', kode(s.sandi)]]
      };
    });
  }

  /** Kartu guru dan pengawas. daftar: [{nama, peran, username, sandi}]; info.kelas = kelas backend ini; info.alamat = halaman staf. */
  function bentukKartuStaf(daftar, info) {
    info = info || {};
    return cetakKartu(daftar, info, 'Alamat', function (s) {
      var n = Math.max(String(s.username).length, String(s.sandi).length);
      return {
        judul: ['KARTU LOGIN ' + (s.peran === 'pengawas' ? 'PENGAWAS' : 'GURU'), 'CBT NENAMKA CALAKAN'],
        atas: [['Nama', '<strong>' + esc(s.nama) + '</strong>']],
        bawah: [['Kelas', esc(info.kelas || '-')], ['Username', kodeStaf(s.username, n)], ['Password', kodeStaf(s.sandi, n)]]
      };
    });
  }

  // ============================================================
  // GURU DAN PENGAWAS: templat, unduh data, pembacaan dan pemeriksaan Excel
  // ============================================================
  var JUDUL_STAF = ['Nama', 'Username', 'Peran', 'Mata Pelajaran', 'Password'];

  /** Baris Excel dari daftar akun: [{nama, username, peran, mapel: [nama mapel], sandi}] */
  function aoaStaf(daftar) {
    return [JUDUL_STAF.slice()].concat(daftar.map(function (a) {
      return [a.nama, String(a.username), a.peran, a.peran === 'guru' ? (a.mapel || []).join(', ') : '', a.sandi || ''];
    }));
  }

  function petakanStaf(aoa) {
    var NAMA_KOL = {
      nama: ['nama', 'nama lengkap'], username: ['username', 'nama pengguna'], peran: ['peran'],
      mapel: ['mata pelajaran', 'mapel'], sandi: ['password', 'kata sandi']
    };
    for (var i = 0; i < Math.min(aoa.length, 15); i++) {
      var sel = (aoa[i] || []).map(function (c) { return String(c == null ? '' : c).replace(/\s+/g, ' ').trim().toLowerCase(); });
      if (sel.indexOf('username') < 0 && sel.indexOf('nama pengguna') < 0) continue;
      var kol = {};
      Object.keys(NAMA_KOL).forEach(function (k) {
        sel.forEach(function (c, j) { if (kol[k] === undefined && NAMA_KOL[k].indexOf(c) >= 0) kol[k] = j; });
      });
      var hilang = ['nama', 'username', 'peran', 'mapel'].filter(function (k) { return kol[k] === undefined; });
      if (hilang.length) return { galat: 'Kolom tidak ditemukan: ' + hilang.map(function (k) { return { nama: 'Nama', username: 'Username', peran: 'Peran', mapel: 'Mata Pelajaran' }[k]; }).join(', ') + '. Gunakan templat.' };
      var baris = [];
      for (var r = i + 1; r < aoa.length; r++) {
        var row = aoa[r] || [], b = { no: r + 1 };
        Object.keys(NAMA_KOL).forEach(function (k) { b[k] = kol[k] === undefined || row[kol[k]] == null ? '' : row[kol[k]]; });
        if (['nama', 'username', 'peran', 'mapel', 'sandi'].some(function (k) { return String(b[k]).trim() !== ''; })) baris.push(b);
      }
      return { baris: baris };
    }
    return { galat: 'Baris judul dengan kolom Username tidak ditemukan. Gunakan templat.' };
  }

  /** Aturan yang sama dengan periksaSandiStaf_ di server. */
  function periksaSandiStaf(sandi, username) {
    if (/\s/.test(sandi)) return 'Password tidak boleh memuat spasi';
    if (sandi.length < 8 || sandi.length > 20) return 'Password harus 8 sampai 20 karakter';
    if (!/[A-Za-z]/.test(sandi) || !/\d/.test(sandi)) return 'Password harus memuat huruf dan angka';
    if (sandi.toLowerCase() === String(username).toLowerCase()) return 'Password tidak boleh sama dengan username';
    return '';
  }

  /**
   * opsi: { mapel: [{id, nama}], staf: [{username, peran, aktif}], gantiSandi }
   * hasil per baris: {no, nama, username, peran, mapel: [id], mapelNama: [..], sandi, status: baru|perbarui|galat, pesan, catatan: [..]}
   */
  function validasiStaf(baris, opsi) {
    opsi = opsi || {};
    function rapi(t) { return String(t == null ? '' : t).replace(/\s+/g, ' ').trim(); }
    var petaMapel = {}, ada = {}, pertama = {}, sandiPertama = {};
    (opsi.mapel || []).forEach(function (m) { petaMapel[rapi(m.nama).toLowerCase()] = m; });
    (opsi.staf || []).forEach(function (a) { ada[String(a.username).toLowerCase()] = a; });
    return baris.map(function (b) {
      var o = { no: b.no, nama: rapi(b.nama), username: String(b.username).trim().toLowerCase(), peran: rapi(b.peran).toLowerCase(),
        mapel: [], mapelNama: [], sandi: String(b.sandi == null ? '' : b.sandi).trim(), status: '', pesan: '', catatan: [] };
      var asing = [];
      if (o.peran === 'guru') {
        var teks = rapi(b.mapel);
        (petaMapel[teks.toLowerCase()] ? [teks] : teks.split(/[,;]/)).forEach(function (t) {
          t = rapi(t);
          if (!t) return;
          var m = petaMapel[t.toLowerCase()];
          if (!m) asing.push(t);
          else if (o.mapel.indexOf(m.id) < 0) { o.mapel.push(m.id); o.mapelNama.push(m.nama); }
        });
      }
      var lama = ada[o.username];
      var galat = '';
      if (!o.nama) galat = 'Nama kosong';
      else if (o.nama.length < 2 || o.nama.length > 60) galat = 'Nama harus 2 sampai 60 karakter';
      else if (!o.username) galat = 'Username kosong';
      else if (typeof b.username === 'number' && b.username > 999999999999999) galat = 'Username berupa angka panjang sudah dibulatkan Excel. Atur kolom Username sebagai Teks, lalu ketik ulang';
      else if (!/^[a-z0-9._-]{3,20}$/.test(o.username)) galat = 'Username harus 3 sampai 20 karakter: huruf, angka, titik, garis bawah, atau tanda hubung (tanpa spasi)';
      else if (pertama[o.username] !== undefined) galat = 'Username ganda dengan baris ' + pertama[o.username];
      else if (lama && lama.peran === 'admin') galat = 'Username ini milik akun admin';
      else if (o.peran !== 'guru' && o.peran !== 'pengawas') galat = 'Peran harus guru atau pengawas';
      else if (asing.length) galat = 'Mata pelajaran belum ada di kelas ini: ' + asing.join(', ');
      else if (o.peran === 'guru' && !o.mapel.length) galat = 'Mata pelajaran wajib diisi untuk guru';
      else if (o.sandi) galat = periksaSandiStaf(o.sandi, o.username);
      if (galat) { o.status = 'galat'; o.pesan = galat; return o; }
      pertama[o.username] = b.no;
      o.status = lama ? 'perbarui' : 'baru';
      if (lama && lama.peran !== o.peran) o.catatan.push('peran berubah dari ' + lama.peran + ' menjadi ' + o.peran);
      if (lama && lama.aktif === false) o.catatan.push('akun ini nonaktif');
      if (o.sandi) {
        if (sandiPertama[o.sandi] !== undefined) o.catatan.push('password sama dengan baris ' + sandiPertama[o.sandi]);
        else sandiPertama[o.sandi] = b.no;
      }
      return o;
    });
  }

  var api = { esc: esc, normKelas: normKelas, normNisn: normNisn, petakanBaris: petakanBaris, validasi: validasi, svgQr: svgQr, bentukKartu: bentukKartu,
    bentukKartuStaf: bentukKartuStaf, aoaStaf: aoaStaf, petakanStaf: petakanStaf, periksaSandiStaf: periksaSandiStaf, validasiStaf: validasiStaf };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.SiswaUtil = api;
})(typeof window !== 'undefined' ? window : this);
