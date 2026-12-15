#!/usr/bin/env python3
"""
Scraper Riwayat Pencairan SERUNI LLDIKTI Wilayah VI.

Mengambil, untuk semua dosen yang bisa diakses akun Admin PT:
  - profil lengkap dosen dari halaman Data Dosen
  - Riwayat Pencairan saja (semua periode)

Hasil akhir: output/riwayat_pencairan.xlsx

Prinsip keamanan:
  - Kredensial tidak pernah ditulis di kode. Login dilakukan manual oleh
    pengguna di jendela browser yang dibuka program; sesi tersimpan lokal
    di folder .browser-profile (jangan dibagikan).
  - Program hanya membaca. Tidak mengubah/menghapus/mengirim data apa pun.
  - Checkpoint: hasil tiap dosen disimpan bertahap ke output/checkpoint.jsonl
    sehingga proses yang terputus bisa dilanjutkan tanpa mengulang dari nol.

Cara pakai:
  pip install -r requirements.txt
  playwright install chromium
  python scraper.py            # ambil data + buat Excel
  python scraper.py --excel    # buat ulang Excel dari checkpoint saja
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
from datetime import datetime
from pathlib import Path

BASE_URL = "https://seruni.lldikti6.id"
ROOT = Path(__file__).resolve().parent
OUTPUT_DIR = ROOT / "output"
PROFILE_DIR = ROOT / ".browser-profile"
CHECKPOINT = OUTPUT_DIR / "checkpoint.jsonl"
EXCEL_PATH = OUTPUT_DIR / "riwayat_pencairan.xlsx"
FAIL_LOG = OUTPUT_DIR / "gagal.log"

JENIS_RIWAYAT = ["Riwayat Pencairan"]

# Kolom halaman Data Dosen (hasil pemeriksaan struktur halaman).
KOLOM_PROFIL = [
    "NIDN/NUPTK/NO SERDIK/NAMA",
    "PT",
    "TAHUN SERDIK",
    "STATUS/JABFUNG PEGAWAI",
    "JENJANG",
    "TGL LAHIR/UMUR",
    "GOL/TMT/MASA KERJA",
    "STATUS KEAKTIFAN",
    "REKENING",
    "NPWP",
    "RWYT.PENCAIRAN",
]

# Kolom modal riwayat (hasil pemeriksaan struktur halaman).
# Keempatnya modal di halaman yang sama, tanpa filter/pagination/ekspor;
# seluruh periode dimuat sekaligus.
KOLOM_RIWAYAT = {
    "Riwayat Pencairan": [
        "NAMA PENERIMA", "BULAN", "JENIS TUNJANGAN", "NO SPP",
        "JUMLAH KOTOR", "PAJAK", "JUMLAH BERSIH", "BANK", "FILE",
        "SKPP", "KETERANGAN",
    ],
    "THR": [
        "NAMA PENERIMA", "BULAN", "JENIS TUNJANGAN", "NO SPP",
        "JUMLAH KOTOR", "PAJAK", "JUMLAH BERSIH", "BANK", "FILE",
        "KETERANGAN",
    ],
    "Gaji 13": [
        "NAMA PENERIMA", "BULAN", "JENIS TUNJANGAN", "NO SPP",
        "JUMLAH KOTOR", "PAJAK", "JUMLAH BERSIH", "BANK", "FILE",
        "KETERANGAN",
    ],
    "Riwayat Tukin": [
        "NAMA PENERIMA", "BULAN", "JENIS TUNJANGAN", "KELAS JABATAN",
        "% PEMBAYARAN", "NOMINAL", "PAJAK", "JUMLAH BERSIH", "NO SPP",
        "TGL SPP", "TGL TRANSFER", "BANK",
    ],
}


def log(msg: str) -> None:
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


def log_gagal(msg: str) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with FAIL_LOG.open("a", encoding="utf-8") as f:
        f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S} {msg}\n")
    log(f"GAGAL: {msg}")


# --------------------------------------------------------------------------
# Checkpoint
# --------------------------------------------------------------------------

def muat_checkpoint() -> dict:
    """Kembalikan dict {(kunci_dosen, jenis): record} dari checkpoint."""
    hasil: dict = {}
    if CHECKPOINT.exists():
        for baris in CHECKPOINT.read_text(encoding="utf-8").splitlines():
            baris = baris.strip()
            if not baris:
                continue
            try:
                rec = json.loads(baris)
            except json.JSONDecodeError:
                continue
            hasil[(rec.get("kunci_dosen", ""), rec.get("jenis", ""))] = rec
    return hasil


def simpan_checkpoint(rec: dict) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with CHECKPOINT.open("a", encoding="utf-8") as f:
        f.write(json.dumps(rec, ensure_ascii=False) + "\n")


# --------------------------------------------------------------------------
# Parsing nilai
# --------------------------------------------------------------------------

def parse_nominal(teks: str):
    """
    Normalisasi nominal SERUNI menjadi angka.
    Riwayat Pencairan/THR/Gaji 13 memakai koma ribuan: '1,234,567'.
    Riwayat Tukin memakai titik ribuan: '1.234.567'.
    '-' atau teks bukan nominal -> None.
    """
    if not teks:
        return None
    t = teks.strip()
    if t in ("-", "") or not re.search(r"\d", t):
        return None
    if re.fullmatch(r"-?\d{1,3}(,\d{3})+", t):          # 1,234,567
        return float(t.replace(",", ""))
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+", t):          # 1.234.567
        return float(t.replace(".", ""))
    if re.fullmatch(r"(?i)rp\s*-?[\d.,]+", t):           # Rp1.234.567,00
        t = re.sub(r"(?i)rp", "", t).strip()
        t = t.replace(".", "").replace(",", ".")
        try:
            return float(t)
        except ValueError:
            return None
    return None


def kunci_dosen_dari_sel(sel_pertama: str) -> str:
    """Ambil NIDN (10 digit) dari sel pertama; fallback baris pertama."""
    m = re.search(r"\b\d{10}\b", sel_pertama or "")
    if m:
        return m.group(0)
    baris = [b.strip() for b in (sel_pertama or "").splitlines() if b.strip()]
    return baris[0] if baris else ""


def nama_dosen_dari_sel(sel_pertama: str) -> str:
    """Nama biasanya baris yang bukan angka murni di sel pertama."""
    for baris in (sel_pertama or "").splitlines():
        b = baris.strip()
        if b and not re.fullmatch(r"[\d\s\-/]+", b):
            return b
    return ""


# --------------------------------------------------------------------------
# Ekstraksi tabel generik (DataTables)
# --------------------------------------------------------------------------

JS_AMBIL_TABEL = """
() => {
  const terlihat = (el) => {
    const r = el.getBoundingClientRect();
    const s = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && s.visibility !== 'hidden'
           && s.display !== 'none';
  };
  const hasil = [];
  for (const tabel of document.querySelectorAll('table')) {
    if (!terlihat(tabel)) continue;
    const header = [...tabel.querySelectorAll('thead th, thead td')]
      .map(th => th.innerText.trim().replace(/\\s+/g, ' '));
    const baris = [];
    for (const tr of tabel.querySelectorAll('tbody tr')) {
      const sel = [...tr.querySelectorAll('td')]
        .map(td => td.innerText.trim());
      if (sel.length && sel.some(s => s !== '')) baris.push(sel);
    }
    if (header.length || baris.length) {
      hasil.push({header, baris, id: tabel.id || '',
                  kelas: tabel.className || ''});
    }
  }
  return hasil;
}
"""


def ambil_semua_tabel(page) -> list:
    try:
        return page.evaluate(JS_AMBIL_TABEL)
    except Exception:
        return []


def tabel_utama_dosen(page):
    """Tabel Data Dosen = tabel terlihat dengan baris terbanyak & >=8 kolom."""
    kandidat = [t for t in ambil_semua_tabel(page)
                if len(t["header"]) >= 8 and t["baris"]]
    if not kandidat:
        return None
    return max(kandidat, key=lambda t: len(t["baris"]))


def tunggu_tabel_dosen(page, timeout_ms=30000):
    batas = time.time() + timeout_ms / 1000
    while time.time() < batas:
        t = tabel_utama_dosen(page)
        if t:
            return t
        page.wait_for_timeout(500)
    return None


# --------------------------------------------------------------------------
# Navigasi DataTables
# --------------------------------------------------------------------------

def atur_baris_per_halaman(page) -> None:
    """Pilih jumlah baris terbesar yang tersedia (mis. 100 / All)."""
    try:
        selects = page.locator("select[name$='_length'], "
                               ".dataTables_length select")
        if selects.count() == 0:
            return
        sel = selects.first
        nilai = sel.evaluate(
            "el => [...el.options].map(o => o.value)")
        # -1 pada DataTables berarti "All".
        pilihan = "-1" if "-1" in nilai else max(
            nilai, key=lambda v: int(v) if v.lstrip('-').isdigit() else 0)
        sel.select_option(pilihan)
        page.wait_for_timeout(1500)
        log(f"Baris per halaman diatur ke {pilihan}.")
    except Exception as e:
        log(f"Tidak bisa mengatur baris per halaman: {e}")


def info_pagination(page) -> str:
    try:
        el = page.locator(".dataTables_info").first
        if el.count():
            return el.inner_text().strip()
    except Exception:
        pass
    return ""


def halaman_berikutnya(page) -> bool:
    """Klik Next bila masih aktif. True bila berhasil pindah."""
    try:
        tombol = page.locator(
            ".dataTables_paginate .next:not(.disabled), "
            "a.paginate_button.next:not(.disabled)").first
        if tombol.count() == 0:
            return False
        tombol.click()
        page.wait_for_timeout(1200)
        return True
    except Exception:
        return False


def cari_dosen(page, kata_kunci: str) -> bool:
    """Isi kotak Search DataTables untuk menyaring satu dosen."""
    try:
        kotak = page.locator(
            ".dataTables_filter input[type='search'], "
            ".dataTables_filter input").first
        if kotak.count() == 0:
            return False
        kotak.fill("")
        kotak.fill(kata_kunci)
        page.wait_for_timeout(1500)
        return tabel_utama_dosen(page) is not None
    except Exception:
        return False


def bersihkan_pencarian(page) -> None:
    try:
        kotak = page.locator(
            ".dataTables_filter input[type='search'], "
            ".dataTables_filter input").first
        if kotak.count():
            kotak.fill("")
            page.wait_for_timeout(1000)
    except Exception:
        pass


# --------------------------------------------------------------------------
# Pengambilan profil semua dosen
# --------------------------------------------------------------------------

def ambil_semua_profil(page) -> list:
    profil: dict = {}
    atur_baris_per_halaman(page)
    halaman = 1
    while True:
        tabel = tunggu_tabel_dosen(page)
        if not tabel:
            log_gagal("Tabel Data Dosen tidak ditemukan.")
            break
        baru = 0
        for sel in tabel["baris"]:
            kunci = kunci_dosen_dari_sel(sel[0] if sel else "")
            if not kunci or kunci in profil:
                continue
            # Lewati baris header duplikat (fixed header) bila ikut terbaca.
            if sel and "NIDN" in sel[0].upper() and "NAMA" in sel[0].upper():
                continue
            profil[kunci] = sel
            baru += 1
        log(f"Halaman {halaman}: {len(tabel['baris'])} baris, "
            f"{baru} dosen baru, total {len(profil)}. {info_pagination(page)}")
        if not halaman_berikutnya(page):
            break
        halaman += 1
        if halaman > 500:  # pengaman
            break
    return [{"kunci": k, "sel": v} for k, v in profil.items()]


# --------------------------------------------------------------------------
# Pengambilan riwayat per dosen
# --------------------------------------------------------------------------

JS_KLIK_TAUTAN = """
(jenis) => {
  const tabelList = [...document.querySelectorAll('table')].filter(t => {
    const header = [...t.querySelectorAll('thead th, thead td')]
      .map(th => th.innerText.toUpperCase()).join(' ');
    return header.includes('NIDN') && t.querySelectorAll('tbody tr').length;
  });
  tabelList.sort((a, b) => b.querySelectorAll('tbody tr').length
    - a.querySelectorAll('tbody tr').length);
  const tabel = tabelList[0];
  if (!tabel) return 'tabel dosen tidak ditemukan';
  const baris = [...tabel.querySelectorAll('tbody tr')]
    .filter(tr => tr.querySelectorAll('td').length >= 8);
  if (!baris.length) return 'baris dosen tidak ditemukan';
  const sel = baris[0].querySelectorAll('td');
  const selTerakhir = sel[sel.length - 1];
  const el = [...selTerakhir.querySelectorAll('a, button, span, div')]
    .find(e => e.textContent.trim() === jenis);
  if (!el) return 'tautan tidak ditemukan';
  el.click();
  return 'ok';
}
"""

JS_MODAL_SIAP = """
() => {
  const modal = [...document.querySelectorAll('.modal, [role="dialog"]')]
    .find(m => {
      const s = getComputedStyle(m);
      return s.display !== 'none' && s.visibility !== 'hidden'
        && m.getBoundingClientRect().height > 0;
    });
  if (!modal) return 'tidak ada modal';
  const isi = modal.innerText || '';
  if (/please wait/i.test(isi)) return 'memuat';
  const tabel = modal.querySelector('table');
  if (tabel && /NAMA PENERIMA/i.test(tabel.innerText)) return 'siap';
  if (/tidak ada|no data|kosong/i.test(isi)) return 'kosong';
  return 'menunggu';
}
"""

JS_EKSTRAK_MODAL = """
() => {
  const modal = [...document.querySelectorAll('.modal, [role="dialog"]')]
    .find(m => {
      const s = getComputedStyle(m);
      return s.display !== 'none' && s.visibility !== 'hidden'
        && m.getBoundingClientRect().height > 0;
    });
  if (!modal) return null;
  const tabel = modal.querySelector('table');
  if (!tabel) return null;
  const header = [...tabel.querySelectorAll('thead th, thead td')]
    .map(th => th.innerText.trim().replace(/\\s+/g, ' '));
  const baris = [...tabel.querySelectorAll('tbody tr')]
    .map(tr => [...tr.querySelectorAll('td')].map(td => td.innerText.trim()))
    .filter(b => b.some(c => c !== ''));
  return {header, baris};
}
"""

JS_TUTUP_MODAL = """
() => {
  const modal = [...document.querySelectorAll('.modal, [role="dialog"]')]
    .find(m => {
      const s = getComputedStyle(m);
      return s.display !== 'none' && s.visibility !== 'hidden'
        && m.getBoundingClientRect().height > 0;
    });
  if (!modal) return 'tidak ada modal';
  const tombol = [...modal.querySelectorAll('button, a')]
    .find(b => b.textContent.trim().toUpperCase() === 'CLOSE');
  if (tombol) { tombol.click(); return 'close'; }
  const latar = document.querySelector('.modal-overlay, .modal-backdrop');
  if (latar) { latar.click(); return 'latar'; }
  return 'gagal';
}
"""


def tutup_modal(page) -> None:
    try:
        page.evaluate(JS_TUTUP_MODAL)
    except Exception:
        pass
    batas = time.time() + 10
    while time.time() < batas:
        try:
            if page.evaluate(JS_MODAL_SIAP) == "tidak ada modal":
                break
        except Exception:
            break
        page.wait_for_timeout(300)
    page.wait_for_timeout(300)


def ambil_riwayat(page, dosen: dict, jenis: str) -> dict:
    """Ambil satu jenis riwayat untuk satu dosen. Mengembalikan record."""
    kunci = dosen["kunci"]
    nama = nama_dosen_dari_sel(dosen["sel"][0] if dosen["sel"] else "")
    record = {
        "kunci_dosen": kunci,
        "nama_dosen": nama,
        "jenis": jenis,
        "diambil_pada": datetime.now().isoformat(timespec="seconds"),
        "header": [],
        "baris": [],
        "status": "ok",
    }
    if not cari_dosen(page, kunci):
        record["status"] = "dosen tidak ditemukan saat pencarian"
        return record

    try:
        # Klik elemen tautan berdasarkan teks persisnya di sel terakhir
        # baris dosen. Tautan SERUNI tidak ber-href dan membuka modal AJAX,
        # jadi jangan pernah membuka href-nya di tab baru.
        hasil_klik = page.evaluate(JS_KLIK_TAUTAN, jenis)
        if hasil_klik != "ok":
            record["status"] = hasil_klik
            return record

        batas = time.time() + 90
        keadaan = ""
        while time.time() < batas:
            page.wait_for_timeout(500)
            keadaan = page.evaluate(JS_MODAL_SIAP)
            if keadaan in ("siap", "kosong"):
                break
        if keadaan == "kosong":
            record["status"] = "ok"
            tutup_modal(page)
            return record
        if keadaan != "siap":
            record["status"] = f"modal tidak termuat ({keadaan})"
            tutup_modal(page)
            return record

        data = page.evaluate(JS_EKSTRAK_MODAL)
        tutup_modal(page)
        if data and (data.get("header") or data.get("baris")):
            record["header"] = data.get("header", [])
            record["baris"] = data.get("baris", [])
        else:
            record["status"] = "tidak ada tabel riwayat terbaca"
    except Exception as e:
        record["status"] = f"error: {e}"
        tutup_modal(page)
    return record


# --------------------------------------------------------------------------
# Pembuatan Excel
# --------------------------------------------------------------------------


HEADER_RIWAYAT_RAPI = [
    "ID Penerima", "Nama Penerima", "Golongan / Masa Kerja",
    "Perguruan Tinggi", "Bulan", "Jenis Tunjangan", "No. SPP",
    "Tanggal SPP", "Jumlah Kotor", "Pajak", "Jumlah Bersih",
    "Nama Rekening", "Nomor Rekening", "Bank", "File", "SKPP",
    "Keterangan",
]


def _baris_sel(teks) -> list:
    return [b.strip() for b in str(teks or "").splitlines() if b.strip()]


def rapikan_baris_riwayat(baris: list) -> list:
    """
    Ubah satu baris modal Riwayat Pencairan (11 kolom, beberapa sel
    berisi banyak baris) menjadi kolom-kolom terpisah berjudul jelas:
    NAMA PENERIMA -> ID, Nama, Golongan/Masa Kerja, Perguruan Tinggi
    NO SPP        -> No. SPP, Tanggal SPP
    BANK          -> Nama Rekening, Nomor Rekening, Bank
    """
    sel = list(baris) + [""] * (11 - len(baris))
    penerima = _baris_sel(sel[0])
    id_penerima = penerima[0] if penerima and penerima[0].isdigit() else ""
    sisa = penerima[1:] if id_penerima else penerima
    nama = sisa[0] if sisa else ""
    golongan = ""
    pt_baris = sisa[1:]
    if pt_baris and "/" in pt_baris[0]:
        golongan = pt_baris[0]
        pt_baris = pt_baris[1:]
    perguruan_tinggi = " ".join(pt_baris)

    spp = _baris_sel(sel[3])
    no_spp = spp[0] if spp else ""
    tgl_spp = spp[1] if len(spp) > 1 else ""

    bank = _baris_sel(sel[7])
    nama_rekening = bank[0] if bank else ""
    nomor_rekening = bank[1] if len(bank) > 1 else ""
    nama_bank = " ".join(bank[2:]) if len(bank) > 2 else ""

    return [
        id_penerima, nama, golongan, perguruan_tinggi,
        " ".join(_baris_sel(sel[1])),          # Bulan
        " ".join(_baris_sel(sel[2])),          # Jenis Tunjangan
        no_spp, tgl_spp,
        parse_nominal(sel[4]) if parse_nominal(sel[4]) is not None else sel[4],
        parse_nominal(sel[5]) if parse_nominal(sel[5]) is not None else sel[5],
        parse_nominal(sel[6]) if parse_nominal(sel[6]) is not None else sel[6],
        nama_rekening, nomor_rekening, nama_bank,
        sel[8], sel[9], sel[10],               # File, SKPP, Keterangan
    ]


def buat_excel(checkpoint: dict, profil_list: list) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    gaya_header = Font(bold=True, color="FFFFFF")
    isi_header = PatternFill("solid", fgColor="1F4E79")

    def tulis_sheet(ws, header, baris_list):
        ws.append(header)
        for sel in ws[1]:
            sel.font = gaya_header
            sel.fill = isi_header
        for baris in baris_list:
            ws.append(baris)
        ws.freeze_panes = "A2"
        if header:
            ws.auto_filter.ref = (
                f"A1:{get_column_letter(len(header))}{max(len(baris_list)+1,1)}")
        for i, h in enumerate(header, start=1):
            lebar = min(max(len(str(h)) + 2, 14), 45)
            ws.column_dimensions[get_column_letter(i)].width = lebar

    # Sheet profil lengkap
    ws = wb.active
    ws.title = "Profil Dosen"
    baris_profil = []
    for d in profil_list:
        sel = list(d["sel"]) + [""] * (len(KOLOM_PROFIL) - len(d["sel"]))
        baris_profil.append([d["kunci"],
                             nama_dosen_dari_sel(sel[0])] + sel[:len(KOLOM_PROFIL)])
    tulis_sheet(ws, ["Kunci (NIDN)", "Nama Dosen"] + KOLOM_PROFIL, baris_profil)

    # Sheet per jenis + gabungan
    gabungan = []
    ringkasan: dict = {}
    header_gabungan = ["Kunci (NIDN)", "Nama Dosen", "Jenis Riwayat"]
    for jenis in JENIS_RIWAYAT:
        records = [r for (k, j), r in checkpoint.items() if j == jenis]
        # Judul kolom selalu memakai daftar baku hasil pemeriksaan struktur,
        # tidak bergantung pada header yang terbaca dari modal.
        header = (["Kunci (NIDN)", "Nama Dosen", "Jenis Riwayat"]
                  + HEADER_RIWAYAT_RAPI)
        header_gabungan = header
        idx_bersih = header.index("Jumlah Bersih")
        baris_list = []
        for r in records:
            for b in r.get("baris", []):
                nilai = rapikan_baris_riwayat(b)
                baris = [r["kunci_dosen"], r.get("nama_dosen", ""), jenis] + nilai
                baris_list.append(baris)
                gabungan.append(baris)
                bersih = baris[idx_bersih]
                kunci_r = (r["kunci_dosen"], r.get("nama_dosen", ""), jenis)
                agg = ringkasan.setdefault(kunci_r, {"transaksi": 0, "total": 0.0})
                agg["transaksi"] += 1
                if isinstance(bersih, float):
                    agg["total"] += bersih
        ws_j = wb.create_sheet(jenis[:31])
        tulis_sheet(ws_j, header, baris_list)
        # Format angka ribuan untuk kolom numerik
        for row in ws_j.iter_rows(min_row=2):
            for sel in row:
                if isinstance(sel.value, float):
                    sel.number_format = '#,##0'

    ws_g = wb.create_sheet("Gabungan")
    tulis_sheet(ws_g, header_gabungan, gabungan)
    for row in ws_g.iter_rows(min_row=2):
        for sel in row:
            if isinstance(sel.value, float):
                sel.number_format = '#,##0'

    ws_r = wb.create_sheet("Ringkasan per Dosen")
    baris_r = [[k[0], k[1], k[2], v["transaksi"], v["total"]]
               for k, v in sorted(ringkasan.items())]
    tulis_sheet(ws_r,
                ["Kunci (NIDN)", "Nama Dosen", "Jenis Riwayat",
                 "Jumlah Transaksi", "Total Jumlah Bersih"],
                baris_r)
    for row in ws_r.iter_rows(min_row=2, min_col=5, max_col=5):
        for sel in row:
            sel.number_format = '#,##0'

    ws_i = wb.create_sheet("Info")
    gagal = [r for r in checkpoint.values() if r.get("status") != "ok"]
    info = [
        ["Dibuat pada", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["Sumber", BASE_URL],
        ["Jumlah dosen (profil)", len(profil_list)],
        ["Jenis riwayat", ", ".join(JENIS_RIWAYAT)],
        ["Total baris riwayat", len(gabungan)],
        ["Record gagal/kosong", len(gagal)],
        ["Catatan", "File memuat data pribadi (rekening, NPWP). "
                    "Simpan hanya di tempat yang berwenang."],
    ]
    for b in info:
        ws_i.append(b)
    ws_i.column_dimensions["A"].width = 26
    ws_i.column_dimensions["B"].width = 90

    wb.save(EXCEL_PATH)
    log(f"Excel tersimpan: {EXCEL_PATH}")
    return EXCEL_PATH


# --------------------------------------------------------------------------
# Alur utama
# --------------------------------------------------------------------------

def jalankan_scraping(batas_dosen: int = 0) -> None:
    from playwright.sync_api import sync_playwright

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    checkpoint = muat_checkpoint()
    if checkpoint:
        log(f"Checkpoint ditemukan: {len(checkpoint)} record. "
            "Yang sudah berstatus ok akan dilewati.")

    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            str(PROFILE_DIR), headless=False,
            viewport={"width": 1400, "height": 900})
        page = context.pages[0] if context.pages else context.new_page()
        page.goto(BASE_URL, wait_until="domcontentloaded")

        print("\n=== LOGIN MANUAL ===")
        print("Silakan login di jendela browser yang terbuka, lalu buka menu")
        print("'Data Dosen' sampai tabel dosen terlihat.")
        input("Setelah tabel dosen terlihat, tekan Enter di sini... ")

        if not tunggu_tabel_dosen(page):
            log_gagal("Tabel dosen tidak terlihat. Pastikan sudah login dan "
                      "berada di halaman Data Dosen, lalu jalankan ulang.")
            context.close()
            return

        profil_list = ambil_semua_profil(page)
        log(f"Total profil dosen terkumpul: {len(profil_list)}")
        if batas_dosen:
            profil_list = profil_list[:batas_dosen]
            log(f"Mode uji: hanya {len(profil_list)} dosen pertama.")
        # Simpan profil ke checkpoint khusus agar --excel bisa memakainya.
        simpan_checkpoint({
            "kunci_dosen": "__profil__", "jenis": "__profil__",
            "profil_list": profil_list,
            "diambil_pada": datetime.now().isoformat(timespec="seconds"),
            "status": "ok", "header": [], "baris": [],
        })

        total_tugas = len(profil_list) * len(JENIS_RIWAYAT)
        selesai = 0
        for d in profil_list:
            for jenis in JENIS_RIWAYAT:
                selesai += 1
                lama = checkpoint.get((d["kunci"], jenis))
                if lama and lama.get("status") == "ok":
                    continue
                log(f"[{selesai}/{total_tugas}] {d['kunci']} - {jenis}")
                record = ambil_riwayat(page, d, jenis)
                simpan_checkpoint(record)
                checkpoint[(d["kunci"], jenis)] = record
                if record["status"] != "ok":
                    log_gagal(f"{d['kunci']} {jenis}: {record['status']}")
                page.wait_for_timeout(400)  # jeda sopan ke server
        bersihkan_pencarian(page)
        context.close()

    buat_excel(checkpoint, profil_list)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--excel", action="store_true",
                        help="buat ulang Excel dari checkpoint tanpa scraping")
    parser.add_argument("--uji", type=int, default=0, metavar="N",
                        help="mode uji: proses N dosen pertama saja")
    args = parser.parse_args()

    if args.excel:
        checkpoint = muat_checkpoint()
        rec_profil = checkpoint.get(("__profil__", "__profil__"), {})
        profil_list = rec_profil.get("profil_list", [])
        if not checkpoint:
            print("Belum ada checkpoint. Jalankan tanpa --excel dulu.")
            return 1
        buat_excel(checkpoint, profil_list)
        return 0

    jalankan_scraping(batas_dosen=args.uji)
    return 0


if __name__ == "__main__":
    sys.exit(main())
