// alamat-kelas.js - SATU-SATUNYA berkas yang perlu diisi pada cadangan GitHub.
// Ganti ISI_ALAMAT_EXEC dengan alamat Apps Script kelas itu (salin dari URL_GAS di config.js kelasnya di hosting).
// Jangan menghapus tanda kutip dan koma.
var ALAMAT = {
  '9A':        'https://script.google.com/macros/s/AKfycbwsSTt1VAjLeNvBj670sSxqkbnhuQzb3EsAgvCaIHwAcusgi38_y7wFvG1X1djup__G/exec',
  '9B':        'https://script.google.com/macros/s/AKfycbyyC1hlshQ79cM8TLkCJOI4m9-Q-oh4Rhx4Yb2UoT-FyGPDV3PlNUdbNdfMJ1lTTndH/exec',
  '9C':        'https://script.google.com/macros/s/AKfycbyPyM7Au3Wv_cLl8Gvknitk582B_IEd5vZOCAsmWWtShSNXRmpjtbsMZr4rQkD759f7/exec',
  '9D':        'https://script.google.com/macros/s/AKfycbx7otiWq7GgneCbDFcA9p2oA3BHJCkpxJYqH-FoW-_R168HI5JZ7w4iOch0iTpTO5dR/exec',
  '9E':        'https://script.google.com/macros/s/AKfycbwuw0Byc67EbWhQ7q8sXYdhtH61T9bZ9O2nSM6Nj3E2iwpPS2qnAYechzhJ6I5uuP3Xdw/exec',
  '9F':        'https://script.google.com/macros/s/AKfycbxmiTT7BwJN-ZDyqSKWCe3ew41hcqde-Zbta4r2QQ5-AuhVdITqeOlETsBc2apIbKkR/exec',
  'ISTIMEWA':  'https://script.google.com/macros/s/AKfycbz7EKJnkqjyHHEcWdaHFlM0cinsj5uFGAdseVxaqZRzq1kKiYejrwYUQfrkImwPI4KE/exec',
};

// ---- bagian di bawah ini jangan diubah ----
(function () {
  var b = decodeURIComponent(location.pathname).split('/');
  var kelas = b[b.length - 2] || '';                 // nama folder, misalnya 9B
  var url = String(ALAMAT[kelas] || '').trim();
  window.CONFIG = {
    URL_GAS: /^https:\/\/script\.google\.com\/.+\/exec$/.test(url) || url.indexOf('http://127.0.0.1') === 0 ? url : 'GANTI_DENGAN_URL_EXEC',
    NAMA_KELAS: kelas,
    NAMA_APLIKASI: 'Nenamka CALAKAN',
    SEKOLAH: 'SMP Negeri 6 Majalengka'
  };
})();
