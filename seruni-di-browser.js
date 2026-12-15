/*
 * Scraper Riwayat Pencairan SERUNI — berjalan di browser pengguna sendiri.
 *
 * Cara pakai:
 *   1. Login SERUNI, buka halaman Data Dosen sampai tabel dosen terlihat.
 *   2. Tekan F12, buka tab Console.
 *   3. Tempel (paste) seluruh isi file ini, tekan Enter.
 *      - Chrome mungkin meminta mengetik: allow pasting  (sekali saja)
 *   4. Saat ditanya mode: ketik UJI untuk mencoba 2 dosen dulu,
 *      atau SEMUA untuk 331 dosen.
 *   5. Jangan tutup tab selama proses. Hasil Excel terunduh otomatis.
 *
 * Data tidak dikirim ke mana pun: skrip hanya membaca halaman yang sedang
 * terbuka dan membuat file Excel secara lokal di komputer ini.
 * Skrip tidak mengubah/menghapus data apa pun di SERUNI.
 */
(async () => {
  'use strict';

  const JENIS = ['Riwayat Pencairan'];
  const KOLOM_NOMINAL = ['JUMLAH KOTOR', 'PAJAK', 'JUMLAH BERSIH', 'NOMINAL'];
  const JEDA_MS = 350; // jeda sopan antar modal

  const tidur = (ms) => new Promise((r) => setTimeout(r, ms));
  const teksSel = (el) => (el ? el.innerText.trim() : '');

  function parseNominal(t) {
    if (t == null) return null;
    const s = String(t).trim();
    if (s === '-' || s === '') return null;
    if (/^-?\d{1,3}(,\d{3})+$/.test(s)) return Number(s.replace(/,/g, ''));
    if (/^-?\d{1,3}(\.\d{3})+$/.test(s)) return Number(s.replace(/\./g, ''));
    if (/^-?\d+$/.test(s)) return Number(s);
    return null;
  }

  // ---------- penemuan elemen halaman ----------
  function tabelDosen() {
    const kandidat = [...document.querySelectorAll('table')].filter((t) => {
      const header = [...t.querySelectorAll('thead th, thead td')]
        .map((th) => th.innerText.toUpperCase()).join(' ');
      return header.includes('NIDN') && t.querySelectorAll('tbody tr').length;
    });
    kandidat.sort((a, b) =>
      b.querySelectorAll('tbody tr').length -
      a.querySelectorAll('tbody tr').length);
    return kandidat[0] || null;
  }

  function barisDosen() {
    const t = tabelDosen();
    if (!t) return [];
    return [...t.querySelectorAll('tbody tr')].filter((tr) => {
      const sel = tr.querySelectorAll('td');
      if (sel.length < 8) return false;
      // Lewati header duplikat (fixed header) bila ikut terbaca sebagai baris.
      return !(/NIDN/i.test(sel[0].innerText) &&
        /NAMA/i.test(sel[0].innerText) && !/\d{10}/.test(sel[0].innerText));
    });
  }

  function modalTerlihat() {
    return [...document.querySelectorAll('.modal, [role="dialog"]')]
      .find((m) => {
        const s = getComputedStyle(m);
        return s.display !== 'none' && s.visibility !== 'hidden' &&
          m.getBoundingClientRect().height > 0;
      }) || null;
  }

  async function tungguModalSiap(timeoutMs = 90000) {
    const mulai = Date.now();
    while (Date.now() - mulai < timeoutMs) {
      const m = modalTerlihat();
      if (m) {
        const isi = m.innerText || '';
        const tabel = m.querySelector('table');
        if (!/please wait/i.test(isi) && tabel &&
            /NAMA PENERIMA/i.test(tabel.innerText)) {
          return m;
        }
        // Modal terbuka tapi memang kosong / tidak ada data
        if (!/please wait/i.test(isi) && /tidak ada|no data|kosong/i.test(isi)) {
          return m;
        }
      }
      await tidur(400);
    }
    return null;
  }

  async function tutupModal() {
    const m = modalTerlihat();
    if (!m) return;
    const tombol = [...m.querySelectorAll('button, a')]
      .find((b) => b.textContent.trim().toUpperCase() === 'CLOSE');
    if (tombol) tombol.click();
    else {
      const latar = document.querySelector(
        '.modal-overlay, .modal-backdrop');
      if (latar) latar.click();
    }
    const mulai = Date.now();
    while (modalTerlihat() && Date.now() - mulai < 10000) await tidur(300);
    await tidur(300);
  }

  function ekstrakModal(m) {
    const tabel = m.querySelector('table');
    if (!tabel) return { header: [], baris: [] };
    const header = [...tabel.querySelectorAll('thead th, thead td')]
      .map((th) => th.innerText.trim().replace(/\s+/g, ' '));
    const baris = [...tabel.querySelectorAll('tbody tr')]
      .map((tr) => [...tr.querySelectorAll('td')].map(teksSel))
      .filter((b) => b.some((c) => c !== ''));
    return { header, baris };
  }

  function tautanDiBaris(tr, jenis) {
    const selTerakhir = tr.querySelectorAll('td');
    const sel = selTerakhir[selTerakhir.length - 1];
    if (!sel) return null;
    return [...sel.querySelectorAll('a, button, span, div')]
      .find((e) => e.textContent.trim() === jenis) || null;
  }

  async function aturBarisPerHalaman() {
    const sel = document.querySelector(
      "select[name$='_length'], .dataTables_length select");
    if (!sel) return;
    const nilai = [...sel.options].map((o) => o.value);
    const pilihan = nilai.includes('-1')
      ? '-1'
      : nilai.reduce((a, b) => (Number(b) > Number(a) ? b : a), nilai[0]);
    if (sel.value !== pilihan) {
      sel.value = pilihan;
      sel.dispatchEvent(new Event('change', { bubbles: true }));
      if (window.jQuery) window.jQuery(sel).trigger('change');
      await tidur(2500);
    }
  }

  function tombolNext() {
    const el = document.querySelector(
      '.dataTables_paginate .next, a.paginate_button.next, li.next a');
    if (!el) return null;
    const nonaktif = el.classList.contains('disabled') ||
      (el.closest('li') && el.closest('li').classList.contains('disabled'));
    return nonaktif ? null : el;
  }

  async function halamanBerikutnya() {
    const next = tombolNext();
    if (!next) return false;
    const penandaAwal = barisDosen()[0]
      ? barisDosen()[0].querySelector('td').innerText : '';
    next.click();
    const mulai = Date.now();
    while (Date.now() - mulai < 30000) {
      await tidur(500);
      const baris = barisDosen();
      const penanda = baris[0] ? baris[0].querySelector('td').innerText : '';
      const proses = document.querySelector('.dataTables_processing');
      const sedangProses = proses &&
        getComputedStyle(proses).display !== 'none';
      if (penanda && penanda !== penandaAwal && !sedangProses) return true;
    }
    return false;
  }

  // ---------- panel progres ----------
  const panel = document.createElement('div');
  panel.style.cssText = 'position:fixed;top:12px;right:12px;z-index:999999;' +
    'background:#1f4e79;color:#fff;padding:14px 16px;border-radius:10px;' +
    'font:14px/1.5 sans-serif;box-shadow:0 4px 18px rgba(0,0,0,.35);' +
    'max-width:360px';
  panel.innerHTML = '<b>Scraper SERUNI</b><div id="seruni-progres">' +
    'Menyiapkan...</div><button id="seruni-batal" style="margin-top:8px;' +
    'padding:6px 12px;border:0;border-radius:6px;cursor:pointer">' +
    'Berhenti &amp; unduh yang sudah terkumpul</button>';
  document.body.appendChild(panel);
  let batal = false;
  panel.querySelector('#seruni-batal').onclick = () => { batal = true; };
  const progres = (t) => {
    panel.querySelector('#seruni-progres').textContent = t;
    console.log('[SERUNI]', t);
  };

  // ---------- pengumpulan data ----------
  if (!tabelDosen()) {
    panel.remove();
    alert('Tabel Data Dosen tidak ditemukan. Buka halaman Data Dosen ' +
      'sampai tabelnya terlihat, lalu jalankan lagi.');
    return;
  }

  const mode = (prompt(
    'Ketik UJI untuk mencoba 2 dosen dulu, atau SEMUA untuk semua dosen:',
    'UJI') || '').trim().toUpperCase();
  if (mode !== 'UJI' && mode !== 'SEMUA') {
    panel.remove();
    alert('Dibatalkan. Jalankan lagi dan ketik UJI atau SEMUA.');
    return;
  }
  const batasDosen = mode === 'UJI' ? 2 : Infinity;

  const profil = [];            // {kunci, nama, sel:[...]}
  const riwayat = {};           // jenis -> [{kunci, nama, header, baris}]
  const gagal = [];             // [kunci, nama, jenis, keterangan]
  JENIS.forEach((j) => { riwayat[j] = []; });
  const kunciSudah = new Set();
  let jumlahDosen = 0;
  let halaman = 1;

  await aturBarisPerHalaman();

  while (!batal && jumlahDosen < batasDosen) {
    const snapshot = barisDosen().map((tr) =>
      [...tr.querySelectorAll('td')].map(teksSel));
    if (!snapshot.length) break;
    progres(`Halaman ${halaman}: ${snapshot.length} dosen terlihat. ` +
      `Sudah diproses ${jumlahDosen} dosen.`);

    for (let i = 0; i < snapshot.length; i++) {
      if (batal || jumlahDosen >= batasDosen) break;
      const sel = snapshot[i];
      const cocok = (sel[0] || '').match(/\b\d{10}\b/);
      const kunci = cocok ? cocok[0]
        : (sel[0] || '').split('\n')[0].trim();
      if (!kunci || kunciSudah.has(kunci)) continue;
      const nama = (sel[0] || '').split('\n').map((s) => s.trim())
        .find((s) => s && !/^[\d\s\-/]+$/.test(s)) || '';
      kunciSudah.add(kunci);
      profil.push({ kunci, nama, sel });
      jumlahDosen++;

      for (const jenis of JENIS) {
        if (batal) break;
        progres(`Dosen ${jumlahDosen} (${kunci}) — ${jenis}...`);
        try {
          const tr = barisDosen()[i];
          const tautan = tr ? tautanDiBaris(tr, jenis) : null;
          if (!tautan) {
            gagal.push([kunci, nama, jenis, 'tautan tidak ditemukan']);
            continue;
          }
          tautan.click();
          const modal = await tungguModalSiap();
          if (!modal) {
            gagal.push([kunci, nama, jenis, 'modal tidak termuat (timeout)']);
            await tutupModal();
            continue;
          }
          const data = ekstrakModal(modal);
          riwayat[jenis].push({ kunci, nama, ...data });
          await tutupModal();
        } catch (e) {
          gagal.push([kunci, nama, jenis, String(e && e.message || e)]);
          await tutupModal();
        }
        await tidur(JEDA_MS);
      }
    }

    if (batal || jumlahDosen >= batasDosen) break;
    if (!(await halamanBerikutnya())) break;
    halaman++;
  }

  // ---------- susun sheet ----------
  const headerProfil = ['Kunci (NIDN)', 'Nama Dosen',
    'NIDN/NUPTK/NO SERDIK/NAMA', 'PT', 'TAHUN SERDIK',
    'STATUS/JABFUNG PEGAWAI', 'JENJANG', 'TGL LAHIR/UMUR',
    'GOL/TMT/MASA KERJA', 'STATUS KEAKTIFAN', 'REKENING', 'NPWP',
    'RWYT.PENCAIRAN'];
  const sheets = [];
  sheets.push({
    nama: 'Profil Dosen',
    baris: [headerProfil, ...profil.map((p) => [p.kunci, p.nama, ...p.sel])],
  });

  const HEADER_RAPI = ['ID Penerima', 'Nama Penerima',
    'Golongan / Masa Kerja', 'Perguruan Tinggi', 'Bulan',
    'Jenis Tunjangan', 'No. SPP', 'Tanggal SPP', 'Jumlah Kotor', 'Pajak',
    'Jumlah Bersih', 'Nama Rekening', 'Nomor Rekening', 'Bank', 'File',
    'SKPP', 'Keterangan'];
  const barisSel = (t) => String(t || '').split('\n')
    .map((s) => s.trim()).filter(Boolean);
  const rapikanBaris = (b) => {
    const sel = [...b];
    while (sel.length < 11) sel.push('');
    const penerima = barisSel(sel[0]);
    const id = penerima[0] && /^\d+$/.test(penerima[0]) ? penerima[0] : '';
    const sisa = id ? penerima.slice(1) : penerima;
    const nama = sisa[0] || '';
    let ptBaris = sisa.slice(1);
    let golongan = '';
    if (ptBaris[0] && ptBaris[0].includes('/')) {
      golongan = ptBaris[0];
      ptBaris = ptBaris.slice(1);
    }
    const spp = barisSel(sel[3]);
    const bank = barisSel(sel[7]);
    const nominal = (t) => parseNominal(t) ?? t;
    return [id, nama, golongan, ptBaris.join(' '),
      barisSel(sel[1]).join(' '), barisSel(sel[2]).join(' '),
      spp[0] || '', spp[1] || '',
      nominal(sel[4]), nominal(sel[5]), nominal(sel[6]),
      bank[0] || '', bank[1] || '', bank.slice(2).join(' '),
      sel[8], sel[9], sel[10]];
  };

  const headerLengkap = ['Kunci (NIDN)', 'Nama Dosen', 'Jenis Riwayat',
    ...HEADER_RAPI];
  const gabungan = [headerLengkap];
  const ringkasan = new Map();

  for (const jenis of JENIS) {
    const records = riwayat[jenis];
    const barisSheet = [headerLengkap];
    for (const r of records) {
      for (const b of r.baris) {
        const nilai = rapikanBaris(b);
        const baris = [r.kunci, r.nama, jenis, ...nilai];
        barisSheet.push(baris);
        gabungan.push(baris);
        const k = `${r.kunci}|${jenis}`;
        const agg = ringkasan.get(k) ||
          { kunci: r.kunci, nama: r.nama, jenis, transaksi: 0, bersih: 0 };
        agg.transaksi++;
        const bersih = nilai[HEADER_RAPI.indexOf('Jumlah Bersih')];
        if (typeof bersih === 'number') agg.bersih += bersih;
        ringkasan.set(k, agg);
      }
    }
    sheets.push({ nama: jenis, baris: barisSheet });
  }

  sheets.push({ nama: 'Gabungan', baris: gabungan });
  sheets.push({
    nama: 'Ringkasan per Dosen',
    baris: [['Kunci (NIDN)', 'Nama Dosen', 'Jenis Riwayat',
      'Jumlah Transaksi', 'Total Jumlah Bersih'],
      ...[...ringkasan.values()].map((a) =>
        [a.kunci, a.nama, a.jenis, a.transaksi, a.bersih])],
  });
  sheets.push({
    nama: 'Info',
    baris: [
      ['Dibuat pada', new Date().toLocaleString('id-ID')],
      ['Mode', mode],
      ['Jumlah dosen', profil.length],
      ['Total baris riwayat', gabungan.length - 1],
      ['Record gagal', gagal.length],
      ['Catatan', 'File memuat data pribadi (rekening, NPWP). ' +
        'Simpan hanya di tempat yang berwenang.'],
    ],
  });
  if (gagal.length) {
    sheets.push({
      nama: 'Gagal',
      baris: [['Kunci (NIDN)', 'Nama Dosen', 'Jenis Riwayat', 'Keterangan'],
        ...gagal],
    });
  }

  const blob = buatXlsx(sheets);
  const a = document.createElement('a');
  const cap = new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-');
  a.href = URL.createObjectURL(blob);
  a.download = `riwayat-pencairan-seruni-${mode.toLowerCase()}-${cap}.xlsx`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);

  progres(`Selesai. ${profil.length} dosen, ${gabungan.length - 1} baris ` +
    `riwayat, ${gagal.length} gagal. File Excel terunduh.`);
  panel.querySelector('#seruni-batal').textContent = 'Tutup panel';
  panel.querySelector('#seruni-batal').onclick = () => panel.remove();

  // ---------- penulis .xlsx minimal (tanpa pustaka luar) ----------
  function buatXlsx(daftarSheet) {
    const enc = new TextEncoder();
    const esc = (s) => String(s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
    const kolomHuruf = (n) => {
      let s = '';
      n++;
      while (n > 0) {
        const m = (n - 1) % 26;
        s = String.fromCharCode(65 + m) + s;
        n = Math.floor((n - 1) / 26);
      }
      return s;
    };

    const sheetXml = (sheet) => {
      const barisXml = sheet.baris.map((baris, r) => {
        const selXml = baris.map((nilai, c) => {
          if (nilai === '' || nilai == null) return '';
          const ref = kolomHuruf(c) + (r + 1);
          const gaya = r === 0 ? ' s="1"' : '';
          if (typeof nilai === 'number' && Number.isFinite(nilai)) {
            return `<c r="${ref}"${gaya}><v>${nilai}</v></c>`;
          }
          return `<c r="${ref}" t="inlineStr"${gaya}><is><t ` +
            `xml:space="preserve">${esc(nilai)}</t></is></c>`;
        }).join('');
        return `<row r="${r + 1}">${selXml}</row>`;
      }).join('');
      const lebarMaks = Math.max(...sheet.baris.map((b) => b.length), 1);
      const cols = Array.from({ length: lebarMaks }, (_, i) => {
        const isi = sheet.baris.slice(0, 200)
          .map((b) => String(b[i] ?? '').length);
        const w = Math.min(Math.max(...isi, 10) + 2, 48);
        return `<col min="${i + 1}" max="${i + 1}" width="${w}" ` +
          'customWidth="1"/>';
      }).join('');
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/' +
        'spreadsheetml/2006/main">' +
        `<cols>${cols}</cols>` +
        '<sheetViews><sheetView workbookViewId="0">' +
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" ' +
        'state="frozen"/></sheetView></sheetViews>' +
        `<sheetData>${barisXml}</sheetData>` +
        (sheet.baris.length > 1
          ? `<autoFilter ref="A1:${kolomHuruf(lebarMaks - 1)}` +
            `${sheet.baris.length}"/>`
          : '') +
        '</worksheet>';
    };

    const berkas = [];
    const tambah = (nama, isi) => berkas.push([nama, enc.encode(isi)]);

    tambah('[Content_Types].xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/' +
      'content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxml' +
      'formats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/' +
      'vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/' +
      'vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      daftarSheet.map((_, i) =>
        `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ` +
        'ContentType="application/vnd.openxmlformats-officedocument.' +
        'spreadsheetml.worksheet+xml"/>').join('') +
      '</Types>');
    tambah('_rels/.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/' +
      'package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/' +
      'officeDocument/2006/relationships/officeDocument" ' +
      'Target="xl/workbook.xml"/></Relationships>');
    tambah('xl/workbook.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/' +
      'spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats' +
      '.org/officeDocument/2006/relationships"><sheets>' +
      daftarSheet.map((s, i) =>
        `<sheet name="${esc(s.nama.slice(0, 31))}" sheetId="${i + 1}" ` +
        `r:id="rId${i + 1}"/>`).join('') +
      '</sheets></workbook>');
    tambah('xl/_rels/workbook.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/' +
      'package/2006/relationships">' +
      daftarSheet.map((_, i) =>
        `<Relationship Id="rId${i + 1}" Type="http://schemas.openxml` +
        'formats.org/officeDocument/2006/relationships/worksheet" ' +
        `Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
      `<Relationship Id="rId${daftarSheet.length + 1}" Type="http://` +
      'schemas.openxmlformats.org/officeDocument/2006/relationships/' +
      'styles" Target="styles.xml"/></Relationships>');
    tambah('xl/styles.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/' +
      'spreadsheetml/2006/main">' +
      '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>' +
      '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/>' +
      '<name val="Calibri"/></font></fonts>' +
      '<fills count="3"><fill><patternFill patternType="none"/></fill>' +
      '<fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid">' +
      '<fgColor rgb="FF1F4E79"/></patternFill></fill></fills>' +
      '<borders count="1"><border/></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" ' +
      'borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="2">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" ' +
      'applyFont="1" applyFill="1"/></cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" ' +
      'builtinId="0"/></cellStyles></styleSheet>');
    daftarSheet.forEach((s, i) =>
      tambah(`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s)));

    // ZIP tanpa kompresi (stored)
    const tabelCrc = (() => {
      const t = new Int32Array(256);
      for (let n = 0; n < 256; n++) {
        let c = n;
        for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
        t[n] = c;
      }
      return t;
    })();
    const crc32 = (data) => {
      let c = -1;
      for (let i = 0; i < data.length; i++) {
        c = (c >>> 8) ^ tabelCrc[(c ^ data[i]) & 0xFF];
      }
      return (c ^ -1) >>> 0;
    };

    const potongan = [];
    const direktori = [];
    let offset = 0;
    for (const [nama, data] of berkas) {
      const namaBytes = enc.encode(nama);
      const crc = crc32(data);
      const lokal = new DataView(new ArrayBuffer(30));
      lokal.setUint32(0, 0x04034b50, true);
      lokal.setUint16(4, 20, true);
      lokal.setUint16(8, 0, true); // stored
      lokal.setUint32(14, crc, true);
      lokal.setUint32(18, data.length, true);
      lokal.setUint32(22, data.length, true);
      lokal.setUint16(26, namaBytes.length, true);
      potongan.push(new Uint8Array(lokal.buffer), namaBytes, data);

      const pusat = new DataView(new ArrayBuffer(46));
      pusat.setUint32(0, 0x02014b50, true);
      pusat.setUint16(4, 20, true);
      pusat.setUint16(6, 20, true);
      pusat.setUint32(16, crc, true);
      pusat.setUint32(20, data.length, true);
      pusat.setUint32(24, data.length, true);
      pusat.setUint16(28, namaBytes.length, true);
      pusat.setUint32(42, offset, true);
      direktori.push(new Uint8Array(pusat.buffer), namaBytes);
      offset += 30 + namaBytes.length + data.length;
    }
    const ukuranDirektori = direktori.reduce((a, b) => a + b.length, 0);
    const akhir = new DataView(new ArrayBuffer(22));
    akhir.setUint32(0, 0x06054b50, true);
    akhir.setUint16(8, berkas.length, true);
    akhir.setUint16(10, berkas.length, true);
    akhir.setUint32(12, ukuranDirektori, true);
    akhir.setUint32(16, offset, true);

    return new Blob([...potongan, ...direktori,
      new Uint8Array(akhir.buffer)],
      { type: 'application/vnd.openxmlformats-officedocument.' +
          'spreadsheetml.sheet' });
  }
})();
