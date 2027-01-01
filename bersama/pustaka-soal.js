/* Nenamka CALAKAN - Perpustakaan Soal (admin dan guru).
 * Daftar paket yang sudah disetujui, Lihat soal (dengan kunci dan rubrik), Gunakan ulang (salin paket utuh menjadi paket
 * baru berstatus draf), dan Unduh ZIP (Excel templat + folder gambar) untuk diunggah di kelas lain.
 * Bergantung pada: NC (staf-umum.js); XLSX dan JSZip untuk Unduh ZIP; MathJax dimuat sendiri saat melihat soal.
 * Fungsi murni susunAoa diekspor untuk uji di Node. */
(function (root) {
  'use strict';

  // ============================================================
  // MURNI: data pustaka_zip -> larik-baris sheet Paket, Soal, Rubrik (format templat resmi)
  // ============================================================
  function susunAoa(d, namaGambar, catatan) {
    var pk = d.paket, peta = namaGambar || {};
    var paket = [
      ['PAKET UJIAN'],
      [catatan || ('Dibuat dari Perpustakaan Soal (paket ' + pk.id + '). Periksa Kelas / kelompok peserta, Tahun ajaran, dan Semester sebelum diunggah.')],
      ['A. IDENTITAS PAKET'],
      ['Nama paket ujian', pk.nama],
      ['Mata pelajaran', pk.mapel, 'Harus sama dengan nama mata pelajaran yang terdaftar di CBT kelas tujuan.'],
      ['Kelas / kelompok peserta', pk.kelas, 'Ganti dengan kelas atau kelompok tujuan, misalnya 9B. Beberapa dipisah koma.'],
      ['Tahun ajaran', pk.tahun_ajaran],
      ['Semester', pk.semester],
      ['Nama guru pembuat', pk.guru],
      ['B. PENGATURAN UJIAN (usulan guru; jadwal dan token ditetapkan admin)'],
      ['Durasi pengerjaan (menit)', pk.durasi],
      ['KKTP / nilai ketuntasan (0 sampai 100)', pk.kktp],
      ['Acak urutan soal', pk.acak ? 'Ya' : 'Tidak'],
      ['Tampilkan nilai ke siswa setelah selesai', pk.tampil ? 'Ya' : 'Tidak'],
      ['Batas pelanggaran (pindah tab) sebelum ujian dihentikan', pk.batas],
      ['Cara menghitung nilai', pk.cara || 'Parsial'],
      ['C. BATAS KATEGORI CAPAIAN INDIKATOR (ditetapkan sebelum ujian)'],
      ['Nama kategori', 'Batas bawah (%)']
    ];
    (d.kategori || []).forEach(function (k) { paket.push([k.nama, k.batas]); });
    var soal = [['No', 'Tipe', 'Materi', 'Indikator', 'Level', 'Wacana', 'Soal', 'Gambar', 'Opsi A', 'Opsi B', 'Opsi C', 'Opsi D',
      'Pernyataan 1', 'Pernyataan 2', 'Pernyataan 3', 'Pernyataan 4', 'Kategori PGK', 'Kunci', 'Skor (PG/MCMA)']];
    (d.soal || []).forEach(function (s) {
      soal.push([s.no, s.tipe, s.materi, s.indikator, s.level, s.wacana, s.teks, s.gambar ? (peta[s.no] || '') : '',
        s.a, s.b, s.c, s.d, s.p1, s.p2, s.p3, s.p4, s.kategori, s.kunci, s.skor]);
    });
    var rubrik = [['No Soal', 'Kriteria ke-', 'Kriteria / langkah', 'Pedoman pemberian skor', 'Skor maks']];
    (d.rubrik || []).forEach(function (r) { rubrik.push([r.no, r.ke, r.kriteria, r.pedoman, r.skor]); });
    return { paket: paket, soal: soal, rubrik: rubrik };
  }

  function namaBerkas(id, nama) {
    var s = String(nama || '').replace(/[^A-Za-z0-9 _-]/g, '').trim().replace(/\s+/g, '_').slice(0, 60);
    return id + (s ? '_' + s : '');
  }

  var api = { susunAoa: susunAoa, namaBerkas: namaBerkas };
  if (typeof module !== 'undefined' && module.exports) { module.exports = api; return; }

  // ===================== ANTARMUKA (browser) =====================
  var S = { siap: false, daftar: [], peta: {} };
  function $(id) { return document.getElementById(id); }
  function esc(s) { return NC.esc(s); }
  function admin() { return NC.sesi().profil.peran === 'admin'; }

  /** Teks soal -> HTML aman (sama dengan halaman ujian siswa). */
  function fmt(teks) {
    var s = String(teks == null ? '' : teks).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    s = s.replace(/\r?\n/g, '<br>');
    s = s.replace(/\[b\]/gi, '<strong>').replace(/\[\/b\]/gi, '</strong>');
    s = s.replace(/\[i\]/gi, '<em>').replace(/\[\/i\]/gi, '</em>');
    s = s.replace(/\[ar\]([\s\S]*?)\[\/ar\]/gi, '<span class="ps-arab" dir="rtl">$1</span>');
    s = s.replace(/\[u:([^\]\s]+)\]([\s\S]*?)\[\/u\]/gi, '<span><u>$2</u><sub>$1</sub></span>');
    s = s.replace(/\[u\]([\s\S]*?)\[\/u\]/gi, '<u>$1</u>');
    return s;
  }

  function siapkanMathJax() {
    if (window.MathJax && window.MathJax.typesetPromise) return;
    if (document.getElementById('MathJax-script')) return;
    window.MathJax = { tex: { inlineMath: [['$', '$'], ['\\(', '\\)']] } };
    var sc = document.createElement('script');
    sc.id = 'MathJax-script'; sc.async = true;
    sc.src = 'https://cdn.jsdelivr.net/npm/mathjax@3/es5/tex-mml-chtml.js';
    document.head.appendChild(sc);
  }
  function typeset(el, n) {
    n = n || 0;
    if (window.MathJax && window.MathJax.typesetPromise) window.MathJax.typesetPromise([el]).catch(function () {});
    else if (n < 25) setTimeout(function () { typeset(el, n + 1); }, 400);
  }

  function bangun() {
    if (S.siap) return;
    S.siap = true;
    var gaya = document.createElement('style');
    gaya.textContent = '.ps-wacana{background:#f8fafc;border-left:4px solid #93c5fd;padding:.75rem 1rem;margin-bottom:.75rem;border-radius:.375rem}' +
      '.ps-arab{font-family:Amiri,serif;font-size:1.4em;line-height:2}#ps-isi img{max-width:100%;height:auto}';
    document.head.appendChild(gaya);
    $('ps-akar').innerHTML =
      '<h2 class="text-2xl font-bold text-blue-900 mb-2">Perpustakaan Soal</h2>' +
      '<p class="text-sm text-gray-600 mb-4">Berisi paket yang sudah disetujui' + (admin() ? '' : ' untuk mata pelajaran yang Anda ampu') + '. ' +
      '<b>Gunakan ulang</b> menyalin seluruh soal menjadi paket baru berkode baru (tetap harus disetujui admin); nilai dan analisis paket asal tidak berubah. ' +
      '<b>Unduh ZIP</b> menghasilkan berkas paket yang bisa diunggah di kelas lain.</p>' +
      '<div class="flex flex-wrap gap-2 mb-3">' +
      '<input id="ps-cari" type="search" placeholder="Cari nama atau kode paket" class="flex-1 min-w-[12rem] px-3 py-2 border border-gray-300 rounded-lg text-sm">' +
      '<select id="ps-mapel" class="px-3 py-2 border border-gray-300 rounded-lg text-sm"><option value="">Semua mata pelajaran</option></select></div>' +
      '<div class="bg-white rounded-xl border overflow-x-auto"><table class="w-full text-sm text-left">' +
      '<thead class="bg-gray-50 text-gray-600 text-xs uppercase"><tr><th class="px-3 py-2">Kode</th><th class="px-3 py-2">Nama paket</th><th class="px-3 py-2">Mapel</th>' +
      '<th class="px-3 py-2">Kelas</th><th class="px-3 py-2">Soal</th><th class="px-3 py-2">Peserta</th><th class="px-3 py-2"></th></tr></thead>' +
      '<tbody id="ps-tbody"></tbody></table></div>';

    var lihat = document.createElement('div');
    lihat.id = 'ps-modal-lihat';
    lihat.className = 'fixed inset-0 bg-black/60 z-[85] hidden flex items-center justify-center p-2 sm:p-6';
    lihat.innerHTML = '<div class="bg-white rounded-2xl max-w-3xl w-full shadow-2xl flex flex-col max-h-full overflow-hidden">' +
      '<div class="border-b px-5 py-3 flex items-start justify-between gap-3 shrink-0">' +
      '<div><h3 id="ps-judul" class="text-lg font-bold text-gray-800"></h3><p id="ps-info" class="text-xs text-gray-600"></p></div>' +
      '<button id="ps-tutup" type="button" class="px-3 py-1.5 bg-gray-200 hover:bg-gray-300 rounded-lg text-sm font-medium">Tutup</button></div>' +
      '<div id="ps-isi" class="p-5 space-y-4 overflow-y-auto"></div></div>';
    document.body.appendChild(lihat);
    $('ps-tutup').addEventListener('click', function () { lihat.classList.add('hidden'); });

    var guna = document.createElement('div');
    guna.id = 'ps-modal-guna';
    guna.className = 'fixed inset-0 bg-black/60 z-[86] hidden flex items-center justify-center p-4';
    guna.innerHTML = '<div class="bg-white p-6 rounded-2xl max-w-md w-full shadow-2xl">' +
      '<h3 class="text-lg font-bold text-gray-800 mb-1">Gunakan ulang paket</h3>' +
      '<p id="pg-info" class="text-sm text-gray-600 mb-4"></p>' +
      '<label class="block text-sm font-medium mb-1" for="pg-nama">Nama paket baru</label>' +
      '<input id="pg-nama" maxlength="120" class="w-full border border-gray-300 rounded-lg px-3 py-2 mb-3">' +
      '<label class="block text-sm font-medium mb-1" for="pg-kelas">Kelas / kelompok peserta</label>' +
      '<div class="mb-3">' + NC.kelas.html('pg') + '</div>' +
      '<div class="grid grid-cols-2 gap-3 mb-3"><div><label class="block text-sm font-medium mb-1" for="pg-ta">Tahun ajaran</label>' +
      '<input id="pg-ta" placeholder="2026/2027" class="w-full border border-gray-300 rounded-lg px-3 py-2"></div>' +
      '<div><label class="block text-sm font-medium mb-1" for="pg-sem">Semester</label>' +
      '<select id="pg-sem" class="w-full border border-gray-300 rounded-lg px-3 py-2"><option>Ganjil</option><option>Genap</option></select></div></div>' +
      '<p class="text-xs text-gray-600 bg-blue-50 border border-blue-100 rounded-lg p-2 mb-3">Soal, kunci, skor, rubrik, dan pengaturan ujian disalin apa adanya. Paket baru berstatus <b>draf</b>: ' +
      (admin() ? 'ubah pengaturan ujian bila perlu, setujui, atur jadwal, token, dan pengawasnya di menu Paket Soal.' : 'ubah pengaturan ujian bila perlu, lalu ajukan ke admin dari tab Paket Soal Saya.') + '</p>' +
      '<p id="pg-galat" class="hidden text-sm text-red-600 mb-3"></p>' +
      '<div class="flex gap-3"><button id="pg-batal" type="button" class="flex-1 bg-gray-200 hover:bg-gray-300 font-medium py-2.5 rounded-lg">Batal</button>' +
      '<button id="pg-simpan" type="button" class="flex-1 bg-blue-600 hover:bg-blue-700 text-white font-bold py-2.5 rounded-lg">Buat paket baru</button></div></div>';
    document.body.appendChild(guna);
    $('pg-batal').addEventListener('click', function () { guna.classList.add('hidden'); });

    $('ps-cari').addEventListener('input', tampilDaftar);
    $('ps-mapel').addEventListener('change', tampilDaftar);
    $('ps-tbody').addEventListener('click', function (e) {
      var b = e.target.closest('[data-aksi]'); if (!b) return;
      var id = b.getAttribute('data-id'), aksi = b.getAttribute('data-aksi');
      if (aksi === 'lihat') bukaLihat(id);
      else if (aksi === 'guna') bukaGuna(id);
      else if (aksi === 'zip') unduhZip(id);
    });
  }

  function tgl(ms) { return new Date(ms).toLocaleDateString('id-ID', { day: 'numeric', month: 'short', year: 'numeric' }); }

  function tampilDaftar() {
    var q = $('ps-cari').value.trim().toLowerCase(), m = $('ps-mapel').value;
    var baris = S.daftar.filter(function (p) {
      return (!m || p.id_mapel === m) && (!q || (p.id + ' ' + p.nama).toLowerCase().indexOf(q) >= 0);
    });
    function tombol(aksi, id, ikon, teks, warna) {
      return '<button type="button" class="inline-flex items-center gap-1 px-2 py-1 rounded ' + warna + ' text-xs font-medium mx-0.5 my-0.5" data-aksi="' + aksi + '" data-id="' + esc(id) + '"><i class="fa-solid ' + ikon + '"></i>' + teks + '</button>';
    }
    $('ps-tbody').innerHTML = baris.length ? baris.map(function (p) {
      var ket = [];
      if (p.mulai) ket.push('Dijadwalkan ' + tgl(p.mulai));
      ket.push(p.tahun_ajaran + ' ' + p.semester);
      if (p.asal_paket) ket.push('Salinan dari ' + p.asal_paket);
      if (p.dipakai_ulang) ket.push('Sudah dipakai ulang ' + p.dipakai_ulang + ' kali');
      return '<tr class="border-t" data-baris="' + esc(p.id) + '"><td class="px-3 py-2 font-mono text-xs">' + esc(p.id) + '</td>' +
        '<td class="px-3 py-2"><div class="font-medium">' + esc(p.nama) + '</div><div class="text-xs text-gray-500">' + esc(ket.join(' · ')) + '</div></td>' +
        '<td class="px-3 py-2">' + esc(p.mapel) + '</td><td class="px-3 py-2">' + esc(p.kelas) + '</td>' +
        '<td class="px-3 py-2 whitespace-nowrap">' + p.jumlah_soal + ' <span class="text-xs text-gray-500">(skor ' + p.total_skor + ')</span></td>' +
        '<td class="px-3 py-2">' + p.peserta + '</td>' +
        '<td class="px-3 py-2 text-right">' +
        tombol('lihat', p.id, 'fa-eye', 'Lihat soal', 'bg-gray-100 hover:bg-gray-200 text-gray-800') +
        tombol('guna', p.id, 'fa-copy', 'Gunakan ulang', 'bg-blue-50 hover:bg-blue-100 text-blue-700') +
        tombol('zip', p.id, 'fa-file-zipper', 'Unduh ZIP', 'bg-green-50 hover:bg-green-100 text-green-700') + '</td></tr>';
    }).join('') : '<tr><td colspan="7" class="px-3 py-6 text-center text-gray-500">' +
      (S.daftar.length ? 'Tidak ada paket yang cocok dengan pencarian.' : 'Belum ada paket yang disetujui. Paket masuk ke perpustakaan setelah disetujui admin.') + '</td></tr>';
  }

  function muat() {
    bangun();
    NC.loader(true);
    return NC.api('pustaka_daftar').then(function (j) {
      if (!j.ok) { NC.toast(j.pesan || 'Gagal memuat perpustakaan.', 'galat'); return; }
      S.daftar = j.paket; S.peta = {};
      j.paket.forEach(function (p) { S.peta[p.id] = p; });
      var mapel = {}, pilih = $('ps-mapel').value;
      j.paket.forEach(function (p) { mapel[p.id_mapel] = p.mapel; });
      $('ps-mapel').innerHTML = '<option value="">Semua mata pelajaran</option>' + Object.keys(mapel).sort(function (a, b) { return mapel[a] < mapel[b] ? -1 : 1; })
        .map(function (k) { return '<option value="' + esc(k) + '">' + esc(mapel[k] || k) + '</option>'; }).join('');
      if (mapel[pilih] !== undefined) $('ps-mapel').value = pilih;
      tampilDaftar();
    }).catch(function () { NC.toast('Tidak dapat terhubung ke server.', 'galat'); })
      .then(function () { NC.loader(false); });
  }

  // ---------- Lihat soal ----------
  var LEVEL = { L1: 'L1 Pemahaman', L2: 'L2 Aplikasi', L3: 'L3 Penalaran' };
  function kartuSoal(s) {
    var h = '<div class="border rounded-xl p-4" data-soal="' + s.no + '">' +
      '<div class="flex flex-wrap items-center gap-2 mb-2 text-xs"><span class="font-bold text-base text-blue-900">' + s.no + '.</span>' +
      '<span class="px-2 py-0.5 rounded bg-blue-100 text-blue-800 font-semibold">' + esc(s.tipe) + '</span>' +
      '<span class="px-2 py-0.5 rounded bg-gray-100">' + esc(LEVEL[s.level] || s.level) + '</span>' +
      '<span class="px-2 py-0.5 rounded bg-amber-50 text-amber-800">Skor maks ' + s.skor + '</span></div>' +
      '<div class="text-xs text-gray-500 mb-2"><b>Materi:</b> ' + esc(s.materi) + ' &middot; <b>Indikator:</b> ' + esc(s.indikator) + '</div>';
    if (s.wacana) h += '<div class="ps-wacana">' + fmt(s.wacana) + '</div>';
    h += '<div class="mb-3">' + fmt(s.teks) + '</div>';
    if (s.gambar) h += '<div class="mb-3"><img src="' + esc(s.gambar) + '" alt="Gambar soal nomor ' + s.no + '" class="rounded-lg border" loading="lazy"></div>';
    var kunci = String(s.kunci || '').split(',').map(function (x) { return x.trim(); });
    if (s.tipe === 'PG' || s.tipe === 'MCMA') {
      h += s.opsi.map(function (o) {
        var benar = kunci.indexOf(o.k) >= 0;
        return '<div class="flex items-start gap-2 p-2 mb-1 rounded-lg border ' + (benar ? 'bg-green-50 border-green-300' : 'border-gray-200') + '"' + (benar ? ' data-kunci="1"' : '') + '>' +
          '<span class="font-bold w-6">' + esc(o.k) + '.</span><div class="flex-1">' + fmt(o.t) + '</div>' +
          (benar ? '<span class="text-green-700 text-xs font-semibold whitespace-nowrap"><i class="fa-solid fa-check mr-1"></i>Kunci</span>' : '') + '</div>';
      }).join('');
    } else if (s.tipe === 'PGK') {
      var lb = s.label && s.label.length >= 2 ? s.label : ['Benar', 'Salah'];
      h += '<table class="w-full border-collapse text-sm"><tr class="bg-gray-100"><th class="border p-2 text-left">Pernyataan</th><th class="border p-2 w-32">Kunci (' + esc(lb[0]) + '/' + esc(lb[1]) + ')</th></tr>' +
        s.opsi.map(function (o, n) {
          return '<tr><td class="border p-2">' + fmt(o.t) + '</td><td class="border p-2 text-center font-semibold text-green-700">' + esc(kunci[n] || '-') + '</td></tr>';
        }).join('') + '</table>';
    } else if (s.tipe === 'URAIAN') {
      h += '<div class="text-sm font-semibold mb-1">Rubrik penilaian</div><table class="w-full border-collapse text-sm"><tr class="bg-gray-100"><th class="border p-2 w-10">Ke-</th><th class="border p-2 text-left">Kriteria / langkah</th><th class="border p-2 text-left">Pedoman</th><th class="border p-2 w-16">Skor</th></tr>' +
        (s.rubrik || []).map(function (r) {
          return '<tr><td class="border p-2 text-center">' + r.ke + '</td><td class="border p-2">' + fmt(r.kriteria) + '</td><td class="border p-2">' + fmt(r.pedoman) + '</td><td class="border p-2 text-center">' + r.skor + '</td></tr>';
        }).join('') + '</table>';
    }
    return h + '</div>';
  }

  function bukaLihat(id) {
    siapkanMathJax();
    NC.loader(true, 'Memuat soal...');
    NC.api('pustaka_lihat', { id: id }).then(function (j) {
      if (!j.ok) { NC.toast(j.pesan || 'Gagal memuat soal.', 'galat'); return; }
      var p = j.paket;
      $('ps-judul').textContent = p.id + ' · ' + p.nama;
      $('ps-info').textContent = p.mapel + ' · kelas ' + p.kelas + ' · ' + p.tahun_ajaran + ' ' + p.semester + ' · ' + j.soal.length + ' soal, total skor ' + p.total_skor +
        ' · durasi ' + p.durasi_menit + ' menit' + (p.kktp !== null ? ' · KKTP ' + p.kktp : '') + (p.asal_paket ? ' · salinan dari ' + p.asal_paket : '');
      $('ps-isi').innerHTML = j.soal.map(kartuSoal).join('');
      $('ps-modal-lihat').classList.remove('hidden');
      $('ps-isi').scrollTop = 0;
      typeset($('ps-isi'));
    }).catch(function () { NC.toast('Tidak dapat terhubung ke server.', 'galat'); })
      .then(function () { NC.loader(false); });
  }

  // ---------- Gunakan ulang ----------
  function bukaGuna(id) {
    var p = S.peta[id]; if (!p) return;
    $('pg-info').textContent = 'Menyalin ' + p.id + ' (' + p.nama + ', ' + p.jumlah_soal + ' soal) menjadi paket baru dengan kode baru.';
    $('pg-nama').value = p.nama;
    NC.kelas.isi('pg', p.kelas, S.daftar.map(function (x) { return x.kelas; }));
    $('pg-ta').value = p.tahun_ajaran;
    $('pg-sem').value = p.semester === 'Genap' ? 'Genap' : 'Ganjil';
    $('pg-galat').classList.add('hidden');
    $('pg-simpan').disabled = false;
    $('pg-simpan').onclick = function () {
      function galat(m) { $('pg-galat').textContent = m; $('pg-galat').classList.remove('hidden'); }
      var data = { id: id, nama: $('pg-nama').value.trim(), kelas: NC.kelas.nilai('pg'), tahun_ajaran: $('pg-ta').value.trim(), semester: $('pg-sem').value };
      if (!data.nama) { galat('Nama paket wajib diisi.'); return; }
      if (!data.kelas) { galat('Kelas / kelompok peserta wajib diisi.'); return; }
      $('pg-simpan').disabled = true;
      NC.loader(true, 'Menyalin paket...');
      NC.api('pustaka_gunakan', data, 60000).then(function (j) {
        if (!j.ok) { galat(j.pesan || 'Gagal menyalin paket.'); $('pg-simpan').disabled = false; return; }
        $('ps-modal-guna').classList.add('hidden');
        NC.toast('Paket ' + j.id_paket + ' dibuat sebagai draf (' + j.jumlah_soal + ' soal, salinan dari ' + j.asal_paket + ').');
        if (typeof api.saatDibuat === 'function') api.saatDibuat(j.id_paket);
      }).catch(function () {
        galat('Koneksi terputus. Periksa menu Paket Soal sebelum mengulang, agar paket tidak tersalin dua kali.');
        $('pg-simpan').disabled = false;
      }).then(function () { NC.loader(false); });
    };
    $('ps-modal-guna').classList.remove('hidden');
    $('pg-nama').focus();
  }

  // ---------- Unduh ZIP ----------
  function ambilGambar(id, daftar, i, peta) {
    if (i >= daftar.length) return Promise.resolve(peta);
    NC.loader(true, 'Mengambil gambar ' + (i + 1) + ' dari ' + daftar.length + '...');
    return NC.api('pustaka_gambar', { id: id, no: daftar[i] }, 90000).then(function (j) {
      if (!j.ok) throw new Error(j.pesan || 'Gagal mengambil gambar soal nomor ' + daftar[i] + '.');
      peta.nama[daftar[i]] = j.nama;
      peta.isi[j.nama] = j.base64;
      return ambilGambar(id, daftar, i + 1, peta);
    });
  }

  function unduhZip(id) {
    if (typeof JSZip === 'undefined' || typeof XLSX === 'undefined') { NC.toast('Pustaka ZIP/Excel belum termuat. Periksa internet lalu muat ulang halaman.', 'galat'); return; }
    var data;
    NC.loader(true, 'Menyiapkan berkas paket...');
    NC.api('pustaka_zip', { id: id }, 60000).then(function (j) {
      if (!j.ok) throw new Error(j.pesan || 'Gagal menyiapkan berkas paket.');
      data = j;
      var bergambar = j.soal.filter(function (s) { return s.gambar; }).map(function (s) { return s.no; });
      return ambilGambar(id, bergambar, 0, { nama: {}, isi: {} });
    }).then(function (g) {
      NC.loader(true, 'Menyusun ZIP...');
      var kelas = (NC.CFG && NC.CFG.NAMA_KELAS) ? ', kelas ' + NC.CFG.NAMA_KELAS : '';
      var aoa = susunAoa(data, g.nama, 'Dibuat dari Perpustakaan Soal (paket ' + data.paket.id + kelas + '). Periksa Kelas / kelompok peserta, Tahun ajaran, dan Semester sebelum diunggah.');
      var wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
        ['PETUNJUK'],
        ['Berkas ini disusun otomatis dari Perpustakaan Soal CBT Nenamka CALAKAN dengan format templat resmi.'],
        ['1. Buka sheet Paket, sesuaikan Kelas / kelompok peserta, Tahun ajaran, dan Semester untuk kelas tujuan.'],
        ['2. Pastikan nama Mata pelajaran sama dengan yang terdaftar di CBT kelas tujuan.'],
        ['3. Simpan, lalu unggah ZIP ini (berkas Excel + folder gambar) di menu Paket Soal kelas tujuan.']
      ]), 'Petunjuk');
      var lebar = function (ws, w) { ws['!cols'] = w.map(function (x) { return { wch: x }; }); return ws; };
      XLSX.utils.book_append_sheet(wb, lebar(XLSX.utils.aoa_to_sheet(aoa.paket), [45, 40, 60]), 'Paket');
      XLSX.utils.book_append_sheet(wb, lebar(XLSX.utils.aoa_to_sheet(aoa.soal), [5, 8, 20, 30, 6, 20, 50, 14, 20, 20, 20, 20, 25, 25, 25, 25, 14, 14, 10]), 'Soal');
      XLSX.utils.book_append_sheet(wb, lebar(XLSX.utils.aoa_to_sheet(aoa.rubrik), [8, 10, 35, 50, 10]), 'Rubrik');
      var nama = namaBerkas(data.paket.id, data.paket.nama);
      var zip = new JSZip();
      zip.file(nama + '.xlsx', XLSX.write(wb, { bookType: 'xlsx', type: 'array' }));
      var folder = zip.folder('gambar');
      Object.keys(g.isi).forEach(function (n) { folder.file(n, g.isi[n], { base64: true }); });
      return zip.generateAsync({ type: 'blob' }).then(function (blob) {
        var a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = nama + '.zip';
        document.body.appendChild(a); a.click();
        setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
        NC.toast('ZIP paket ' + data.paket.id + ' diunduh (' + data.soal.length + ' soal, ' + Object.keys(g.isi).length + ' gambar).');
      });
    }).catch(function (e) { NC.toast((e && e.message) || 'Tidak dapat terhubung ke server.', 'galat'); })
      .then(function () { NC.loader(false); });
  }

  api.muat = muat;
  api.saatDibuat = null;
  root.PustakaSoal = api;
})(typeof window !== 'undefined' ? window : globalThis);
