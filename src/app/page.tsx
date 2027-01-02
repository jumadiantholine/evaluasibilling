"use client";

import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { Toaster, toast } from "sonner";
import {
  AlertTriangle,
  CalendarDays,
  CheckCircle2,
  ChevronDown,
  Clock,
  Database,
  Download,
  FileDown,
  FileSpreadsheet,
  Filter,
  Layers,
  ListChecks,
  Loader2,
  LogIn,
  MessageSquare,
  RefreshCw,
  Search,
  Send,
  Sigma,
  SlidersHorizontal,
  Trash2,
  UploadCloud,
  Users,
  X,
  XCircle,
  Zap,
} from "lucide-react";
import * as XLSX from "xlsx";

/* ============================================================
   CEK DPM · Evaluasi Billing — UP3 Banyuwangi
   - MENU UTAMA: Ceklis Evaluasi · Rekap & Riwayat · Pesan ·
     Login New AP2T · Ambil Data AP2T · Unggah Data
   - MENU LOGIN NEW AP2T: buka tab newap2t.pln.co.id/crm/ dari
     aplikasi → userscript v1.7 di tab itu jadi JEMBATAN postMessage
     (count/page, token otomatis, origin di-whitelist) → aplikasi
     mengambil data Monitoring Billing Detil LANGSUNG (paralel).
     TUJUAN HASIL: (a) MASUK DATABASE OTOMATIS — default: baris
     dikirim ke /api/upload-center (protokol chunk+gzip) sebagai
     DPM periode INI, BLTH otomatis dari thblrek (sesuai bulannya),
     bulan sama mengganti data lama; (b) unduh Excel 57 kolom
     "pecahan kota" (semua STAN LWBP/WBP/KVARH) siap diunggah;
     (c) unduh Murni New AP2T (86 kolom); (d) unduh OLAP Lama
     (DIL) 89 kolom — persis file acuan "DIL TNI POLRI ….xls".
     Host AP2T internal PLN — server Vercel tak bisa menjangkaunya,
     jembatan browser-lah jalurnya
   - MENU AMBIL DATA AP2T: userscript AP2T Bulk Download
     v1.7 (Monitoring Billing Detil → Excel 57 kolom template
     "pecahan kota", semua STAN LWBP/WBP/KVARH, token otomatis,
     filter dropdown, paralel ×16) — tombol unduh .user.js +
     salin kode + panduan pasang & pakai; v1.7 = mode jembatan
     untuk menu Login New AP2T
   - SEMUA STAN DIAMBIL: LWBP (evaluasi utama — pelanggan 1 FASA
     dulu), WBP dan KVARH (tampil di kolom sendiri; pelanggan
     3 FASA terdeteksi dari meter kVArh)
   - Format BARU didukung: OLAP "Monitoring Billing Detail"
     (86 kolom, THBLREK, semua stan LWBP/WBP/KVARH, DLPD, MSG)
   - MENU PESAN/MESSAGE: papan pesan internal (API /api/pesan)
   - MENU EVALUASI BILLING 3 FASA: rumus & tampilan sheet EVALUASI file
     acuan CEK DPM F2 (API /api/ceklis3f) — TOTAL KWH, BATAS KVARH 0,62,
     KELB KVARH, RP per tarif, BA, CEK STAN LWBP/WBP/KVARH, CEK FX dst.
   - CEKLIS EVALUASI: dropdown KODE PROSES (51BWGxx) di samping tombol
     Susun Ceklis — filter baris DPM dari kolom KDPROSES data AP2T/OLAP
   - Tampilan MINIMALIS: satu menu upload DPM (otomatis / DPM —
     periode INI; pilihan SOREK DIHAPUS — data bulan lalu diambil
     lewat Login New AP2T, masuk database otomatis), rekap Sorek
     ringkas, riwayat upload ringkas + HAPUS DATA
   - CEKLIS EVALUASI: rumus persis Excel CEK DPM F2 (DAYA LALU
     dari Sorek), data SEMUA ditampilkan (ganda pakai satu)
   - Periode perbandingan CEKLIS dibatasi 3 BULAN SAJA:
     BULAN LALU, BULAN INI, BULAN DEPAN (bergulir otomatis
     mengikuti tanggal); unggah data menyediakan BULAN DEPAN
     agar DPM periode depan tetap bisa masuk
   - Angka ringkasan (BENAR/TERBALIK/PD/GAMET…) BISA DIKLIK →
     tabel menampilkan detailnya, termasuk NAIK/TURUN 500 KWH
   - Filter kolom CEK STAN LALU s.d. kolom paling kanan:
     status = pilih BEBERAPA, angka = rentang min–maks,
     GAP + pilihan SELISIH SELAIN 0 (GAP ≠ 0)
   - Urutan A-Z / Z-A per kolom: klik judul kolom atau
     tombol A-Z / Z-A di panel filter
   - Judul kolom DIBEKUKAN (freeze) + kolom IDPEL dibekukan
   - WARNA BARIS logika DLPD: DLPD LM "J Pelanggan Pecahan
     bila tglrubah < tglbacalalu" = MERAH; DLPD "J Rekening
     Pecahan" + CEK STAN BENAR wajib CEK PECAHAN PD (selain PD
     MERAH); + CEK STAN TERBALIK (orange) wajib GAMET (selain
     GAMET MERAH); DLPD "L Stand Meter Mundur" = KUNING —
     hitungannya tampil DIATAS sebagai chip yang bisa diklik
   - Lebar kolom PAS dengan isi angka (seperti Excel): judul
     kolom yang panjang di-WRAP TEKS agar tabel ringkas & rapi
   ============================================================ */

const BULAN = [
  "Januari", "Februari", "Maret", "April", "Mei", "Juni",
  "Juli", "Agustus", "September", "Oktober", "November", "Desember",
];

type MonthOpt = { value: string; label: string };

function monthOptions(): MonthOpt[] {
  const now = new Date();
  let y = now.getFullYear();
  let m = now.getMonth();
  const out: MonthOpt[] = [];
  for (let i = 0; i < 24; i++) {
    out.push({
      value: `${y}${String(m + 1).padStart(2, "0")}`,
      label: `${BULAN[m]} ${y}`,
    });
    m -= 1;
    if (m < 0) {
      m = 11;
      y -= 1;
    }
  }
  return out;
}

type MonthOpt3 = { value: string; label: string; tag: string };

/* PERBANDINGAN CEKLIS EVALUASI: hanya 3 bulan saja — BULAN LALU,
   BULAN INI, BULAN DEPAN (bergulir mengikuti tanggal hari ini). */
function monthOptions3(): MonthOpt3[] {
  const now = new Date();
  const tags = ["BULAN LALU", "BULAN INI", "BULAN DEPAN"];
  return [-1, 0, 1].map((d, i) => {
    const t = new Date(now.getFullYear(), now.getMonth() + d, 1);
    return {
      value: `${t.getFullYear()}${String(t.getMonth() + 1).padStart(2, "0")}`,
      label: `${BULAN[t.getMonth()]} ${t.getFullYear()}`,
      tag: tags[i],
    };
  });
}

function blthLabel(v: string): string {
  const y = v.slice(0, 4);
  const m = Number(v.slice(4, 6)) - 1;
  return m >= 0 && m < 12 ? `${BULAN[m]} ${y}` : v;
}

const nf = new Intl.NumberFormat("id-ID");
const waktuFmt = new Intl.DateTimeFormat("id-ID", {
  day: "2-digit",
  month: "short",
  year: "numeric",
  hour: "2-digit",
  minute: "2-digit",
  second: "2-digit",
  hourCycle: "h23",
  timeZone: "Asia/Jakarta",
});

function fmtSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(2)} MB`;
}

/* ============================================================
   LOGIN NEW AP2T — bridge ambil data langsung dari
   https://newap2t.pln.co.id/crm/ (host internal PLN, hanya
   bisa dijangkau browser di jaringan PLN, bukan server Vercel).
   Alur: menu ini membuka tab AP2T → userscript v1.7 di tab itu
   menjawab perintah postMessage (count/page) → hasil kembali
   ke aplikasi → disusun jadi Excel 57 kolom "pecahan kota".
   ============================================================ */
const AP2T_URL_CRM = "https://newap2t.pln.co.id/crm/#eb-bridge";
const AP2T_ORIGINS = ["https://newap2t.pln.co.id", "https://ap2t.pln.co.id"];
const AP2T_UNITS = ["51670", "51671", "51672", "51673", "51675"];
const AP2T_KLPS = ["51BWGBA", "51BWGBL", "51BWGP", "51BWGP1", "51BWGSK", "51BWGAP", "51BWGAI", "51BWGAR", "51BWGAM", "51BWGH", "51BWGXX"];
const AP2T_TARIF = ["SEMUA", "R1", "R1M", "R2", "R3", "B1", "B2", "B3", "I1", "I2", "I3", "P1", "P2", "P3", "S1", "T1", "T2", "T3", "L", "C"];
/* daya (VA) — langkah daya PLN yang umum + nilai nyata data AP2T UP3 BWG
   (3500/10600/23000/272200 muncul di file acuan user) — hingga 30.000.000 VA
   (PEN JALAN MUNCAR 272.200 VA terbukti ada di data; SEMUA = tanpa batas
   daya s/d 30.000.000 VA, permintaan user) */
const AP2T_DAYA_MAKS = 30000000;
const AP2T_DAYA = ["SEMUA","450","900","1300","2200","3300","3500","4400","5500","6600","7700","10600","11000","13200","16500","22000","23000","33000","41500","53000","66000","106000","197500","200000","230000","230400","272200","300000","415000","530000","660000","1060000","1570000","2000000","3000000","5000000","7500000","10000000","15000000","30000000"];
const AP2T_POSTING = ["SEMUA", "0", "1", "2", "3"];

/* 57 kolom template "pecahan kota" — identik userscript AP2T */
const AP2T_COLS = ["BLTH","IDPEL","NOPEL","NAMA","UNITAP","UNITUP","KODEPOSTING","KDKELOMPOK","KDPROSES","KDDK","TARIF","DAYA","TG","FKMKWH","FKMKVARH","SLALWBP","LWBPCABUT","LWBPPASANG","SAHLWBP","LWBPPAKAI","SLAWBP","THBLMUT","WBPCABUT","WBPPASANG","SAHWBP","WBPPAKAI","SLAKVARH","KVARHCABUT","KVARHPASANG","SAHKVARH","KVARHPAKAI","KELBKVARH","KVAMAX_WBP","DAYAMAX","DAYAMAX_WBP","TGLBACA","TGLUPLOAD","TGLINISIALISASI","NAMAPNJ","KODERBM","DLPD","DLPD_LM","KDPEMBMETER","PTGENTRIMETER","KODE_BACA","KELAINAN_BC_METER","MSG","DLPD_FKM","DLPD_KVARH","DLPD_3BLN","DLPD_JNSMUTASI","DLPD_TGLBACA","ALASAN_ENTRI","ALASAN_KOREKSI","SAHLWBP_IMPORT","SAHWBP_IMPORT","SAHKVARH_IMPORT"];

type EbRes = {
  type: string;
  id: string;
  ok?: boolean;
  rows?: Record<string, unknown>[];
  totalItems?: number;
  error?: string;
  pesan?: string;
};

function ap2tSTrim(v: unknown): string | null {
  if (v === null || v === undefined) return null;
  const t = String(v).replace(/\s+$/g, "");
  return t === "" ? null : t;
}
function ap2tNum(v: unknown): number | null {
  if (v === null || v === undefined || v === "") return null;
  const n = typeof v === "number" ? v : Number(String(v).trim());
  return Number.isFinite(n) ? n : null;
}
/* pemetaan baris API AP2T → 57 kolom template (port userscript) */
function ap2tMapRow(r: Record<string, unknown>): (string | number | null)[] {
  const unitap = String(r.unitap ?? "");
  const klp = String(r.kdprosesklp ?? "");
  const extra = klp.indexOf(unitap) === 0 ? klp.slice(unitap.length) : "";
  const kddk = ap2tSTrim(r.kddk) ?? "";
  return [
    ap2tSTrim(r.thblrek), ap2tSTrim(r.idpel), null, ap2tSTrim(r.nama),
    ap2tSTrim(r.unitap), ap2tSTrim(r.unitup), ap2tSTrim(r.postingbilling),
    extra.length > 1 ? extra.charAt(1) : null,
    extra.length > 0 ? extra.charAt(0) : null,
    kddk, ap2tSTrim(r.tarif), ap2tNum(r.daya), null,
    ap2tNum(r.fakm), ap2tNum(r.fakmkvarh), ap2tNum(r.slalwbp),
    ap2tNum(r.sahlwbp_cabut), ap2tNum(r.slalwbp_pasang), ap2tNum(r.sahlwbp),
    ap2tNum(r.kwhlwbp), ap2tNum(r.slawbp), ap2tSTrim(r.thblrek),
    ap2tNum(r.sahwbp_cabut), ap2tNum(r.slawbp_pasang), ap2tNum(r.sahwbp),
    ap2tNum(r.kwhwbp), ap2tNum(r.slakvarh), ap2tNum(r.sahkvarh_cabut),
    ap2tNum(r.slakvarh_pasang), ap2tNum(r.sahkvarh), null,
    ap2tNum(r.kelbkvarh), null, ap2tNum(r.dayamaks), ap2tNum(r.dayamax_wbp),
    null, null, null, null, kddk ? kddk.slice(0, 7) : null,
    ap2tSTrim(r.dlpd), ap2tSTrim(r.dlpd_lm), null, null, null, null,
    ap2tSTrim(r.msg), ap2tSTrim(r.dlpd_fkm), ap2tSTrim(r.dlpd_kvarh),
    ap2tSTrim(r.dlpd_3bln), ap2tSTrim(r.dlpd_jnsmutasi), ap2tSTrim(r.dlpd_tglbaca),
    null, ap2tSTrim(r.alasan_koreksi),
    ap2tNum(r.sahlwbp_exp), ap2tNum(r.sahwbp_exp), ap2tNum(r.sahkvarh_exp),
  ];
}
function ebNextMonth(): string {
  const d = new Date();
  const t = new Date(d.getFullYear(), d.getMonth() + 1, 1);
  return `${t.getFullYear()}${String(t.getMonth() + 1).padStart(2, "0")}`;
}
function ebBulanAwal(): string {
  /* bulan rekening DEFAULT: data rekening bulan M tersedia sejak akhir
     bulan M-1 (posting dimulai ± tgl 25) sampai akhir bulan M — jadi bulan
     depan baru berisi data setelah tanggal 25. Sebelum tgl 25 default =
     bulan INI, sesudahnya = bulan depan (persiapan DPM bulan berikutnya).
     (Sebelumnya default selalu bulan depan → di awal bulan kueri sering
     kosong: "0 baris" padahal filternya benar.) */
  const d = new Date();
  const t = d.getDate() >= 25 ? new Date(d.getFullYear(), d.getMonth() + 1, 1) : new Date(d.getFullYear(), d.getMonth(), 1);
  return `${t.getFullYear()}${String(t.getMonth() + 1).padStart(2, "0")}`;
}

/* ---- format OLAP "Monitoring Billing Detail" (86 kolom) ----
   Acuan: file user "Monitoring_Billing_Detail_2027xx ….xlsx" (unduhan OLAP
   AP2T asli) — header PERSIS (huruf kecil + kolom "No" nomor urut); nama
   kolom = nama field respons API AP2T sehingga pemetaan langsung. Nilai
   dipertahankan apa adanya (termasuk spasi pengisi seperti "51BWGP ");
   turunan hanya dihitung bila API tidak mengirim kolomnya: pemkwh,
   jamnyala, pemkvarh, pemkwh_real. KOGOL = kolom BY data AP2T. */
const OLAP_COLS = [
  "No","thblrek","idpel","nama","alamat","nobang","ketnobang","rt","rw","nodlmrt",
  "ketnodlmrt","kodepos","kdgardu","namagardu","kddk","unitupi","unitap","unitup",
  "tarif","kdpt","kdpt_2","daya","kdprosesklp","postingbilling","rpptl","rptb",
  "rpppn","rpbpju","rpbptrafo","rpsewatrafo","rpsewakap","rpangsa","rpangsb",
  "rpangsc","rpmat","rptag","rpbk1","rpbk2","rpbk3","rplwbp","rpwbp","rpblok3",
  "rpkvarh","kwhlwbp","kwhwbp","blok3","slalwbp","sahlwbp_cabut","slalwbp_pasang",
  "sahlwbp","slawbp","sahwbp_cabut","slawbp_pasang","sahwbp","slakvarh",
  "sahkvarh_cabut","slakvarh_pasang","sahkvarh","sahlwbp_exp","sahwbp_exp",
  "sahkvarh_exp","sahlwbp_cabut_exp","slalwbp_pasang_exp","sahwbp_cabut_exp",
  "slawbp_pasang_exp","sahkvarh_cabut_exp","slakvarh_pasang_exp","pemkwh_real",
  "kwhmin_emin_reg","pemkwh","jamnyala","pemkvarh","kelbkvarh","dayamaks",
  "dayamax_wbp","pemda","kogol","subkogol","fakm","fakmkvarh","tglcabutpasang",
  "dlpd","alasan_koreksi","jamnyala600","jamnyala400","msg",
];

/* lebar kolom rapat untuk sheet OLAP (nama/alamat lebih lebar) */
const OLAP_WCH: Record<string, number> = { No: 5, idpel: 13.5, nama: 32, alamat: 36, kdgardu: 20, namagardu: 12, kddk: 14, kdprosesklp: 13, subkogol: 9, ketnobang: 9, dlpd: 22, alasan_koreksi: 14, msg: 10 };

/* baris API AP2T (objek, huruf kecil) → 86 kolom Monitoring Billing Detail */
function ap2tMapRowOLAP(r: Record<string, unknown>, no: number): (string | number | null)[] {
  const isi = (nama: string): string | number | null => {
    const v = r[nama];
    return v === null || v === undefined ? null : (v as string | number);
  };
  const kosong = (nama: string): boolean => {
    const v = r[nama];
    return v === null || v === undefined || v === "";
  };
  /* turunan bila API tidak mengirim kolomnya (rumus sama dengan OLAP):
     pemkwh = kwhlwbp + kwhwbp; jamnyala = pemkwh×1000/daya;
     pemkvarh = (sahkvarh − slakvarh) × fakmkvarh; pemkwh_real = pemkwh */
  const pemkwh = kosong("pemkwh")
    ? (() => {
        const a = ap2tNum(r.kwhlwbp) ?? 0;
        const b = ap2tNum(r.kwhwbp) ?? 0;
        return a + b > 0 ? a + b : null;
      })()
    : isi("pemkwh");
  const daya = ap2tNum(r.daya) ?? 0;
  const jamnyala = kosong("jamnyala")
    ? pemkwh !== null && daya > 0
      ? Math.round((Number(pemkwh) * 1000) / daya)
      : null
    : isi("jamnyala");
  const pemkvarh = kosong("pemkvarh")
    ? (() => {
        const sah = ap2tNum(r.sahkvarh);
        const sla = ap2tNum(r.slakvarh);
        const fkm = ap2tNum(r.fakmkvarh) ?? ap2tNum(r.fakm) ?? 0;
        if (sah !== null && sla !== null && fkm > 0) return Math.round((sah - sla) * fkm);
        return null;
      })()
    : isi("pemkvarh");
  const pemkwhReal = kosong("pemkwh_real") ? pemkwh : isi("pemkwh_real");
  return OLAP_COLS.map((c) => {
    if (c === "No") return no;
    if (c === "pemkwh") return pemkwh;
    if (c === "jamnyala") return jamnyala;
    if (c === "pemkvarh") return pemkvarh;
    if (c === "pemkwh_real") return pemkwhReal;
    return isi(c);
  });
}

/* ---- format "OLAP LAMA" (DIL) — 89 kolom UPPERCASE ----
   Acuan: file user "DIL TNI POLRI DESEMBER 2026.xls" (unduhan OLAP
   lama). Header & urutan kolom PERSIS acuan; tipe sel mengikuti acuan:
   identitas (THBLREK/IDPEL/UNITUP/POSTINGBILLING/MSG/PEMDA/KOGOL/
   TGLCABUTPASANG/kode) = TEKS, biaya/stan/pemakaian/fakm = ANGKA
   murni (format General, tanpa pemisah ribuan). Pemetaan: hampir semua
   kolom = field AP2T (huruf kecil); khusus: RPPLN = RPPTL + RPMAT
   (dihitung — terverifikasi di semua baris file acuan); DLPD &
   DLPD_LM = kolom dlpd AP2T; DLPD_FKM / DLPD_KVARH / DLPD_3BLN /
   DLPD_JNSMUTASI / DLPD_TGLBACA = teks aturan DLPD (3BLN diisi
   "<= 50%" karena rata-rata 3 bulan tidak bisa dihitung dari satu
   bulan data; JNSMUTASI "REKENING PECAHAN" bila dlpd = J); FAKMKVARH apa
   adanya (kosong bila tak ada meter kVArh — seperti file acuan).
   Turunan pemkwh/jamnyala/pemkvarh dihitung bila API tidak
   mengirim (logika sama dengan Murni 86 kolom — lewat pemetaan). */
const OLAP_LAMA_COLS = [
  "THBLREK","IDPEL","NAMA","ALAMAT","NOBANG","KETNOBANG","RT","NODLMRT",
  "KETNODLMRT","RW","KODEPOS","KDGARDU","NAMAGARDU","KDDK","UNITAP","UNITUP",
  "TARIF","KDPT","KDPT_2","DAYA","KDPROSESKLP","POSTINGBILLING","MSG","RPPTL",
  "RPTB","RPPPN","RPBPJU","RPBPTRAFO","RPSEWATRAFO","RPSEWAKAP","RPANGSA",
  "RPANGSB","RPANGSC","RPMAT","RPPLN","RPTAG","RPBK1","RPBK2","RPBK3","RPLWBP",
  "RPWBP","RPBLOK3","RPKVARH","KWHLWBP","KWHWBP","BLOK3","SLALWBP",
  "SAHLWBP_CABUT","SLALWBP_PASANG","SAHLWBP","SLAWBP","SAHWBP_CABUT",
  "SLAWBP_PASANG","SAHWBP","SLAKVARH","SAHKVARH_CABUT","SLAKVARH_PASANG",
  "SAHKVARH","SAHLWBP_EXP","SAHWBP_EXP","SAHKVARH_EXP","SAHLWBP_CABUT_EXP",
  "SLALWBP_PASANG_EXP","SAHWBP_CABUT_EXP","SLAWBP_PASANG_EXP",
  "SAHKVARH_CABUT_EXP","SLAKVARH_PASANG_EXP","PEMKWH","JAMNYALA","PEMKVARH",
  "KELBKVARH","DAYAMAKS","DAYAMAX_WBP","PEMDA","KOGOL","SUBKOGOL","FAKM",
  "FAKMKVARH","TGLCABUTPASANG","DLPD","DLPD_LM","DLPD_FKM","DLPD_KVARH",
  "DLPD_3BLN","DLPD_JNSMUTASI","DLPD_TGLBACA","ALASAN_KOREKSI","JAMNYALA600",
  "JAMNYALA400",
];

/* kolom yang disimpan sebagai TEKS di file acuan (sisanya angka) */
const OLAP_LAMA_TEKS = new Set([
  "THBLREK","IDPEL","NAMA","ALAMAT","NOBANG","KETNOBANG","RT","NODLMRT",
  "KETNODLMRT","RW","KODEPOS","KDGARDU","NAMAGARDU","KDDK","UNITAP","UNITUP",
  "TARIF","KDPT","KDPT_2","KDPROSESKLP","POSTINGBILLING","MSG","SUBKOGOL",
  "PEMDA","KOGOL","TGLCABUTPASANG","DLPD","DLPD_LM","DLPD_FKM","DLPD_KVARH",
  "DLPD_3BLN","DLPD_JNSMUTASI","DLPD_TGLBACA","ALASAN_KOREKSI","JAMNYALA600",
  "JAMNYALA400",
]);

/* lebar kolom (wch) persis file acuan */
const OLAP_LAMA_WCH: Record<string, number> = {
  THBLREK: 10.4, IDPEL: 13, NAMA: 32, ALAMAT: 42.4, NOBANG: 9.7,
  KETNOBANG: 13.4, RT: 4.4, NODLMRT: 11, KETNODLMRT: 14.7, RW: 4.5,
  KODEPOS: 10.4, KDGARDU: 20.5, NAMAGARDU: 14.2, KDDK: 15.5, UNITAP: 8.5,
  UNITUP: 11, TARIF: 7.2, KDPT: 6.5, KDPT_2: 8.4, DAYA: 7.3,
  KDPROSESKLP: 15, POSTINGBILLING: 17.3, MSG: 5.7, RPPTL: 10.2, RPTB: 6.3,
  RPPPN: 7.4, RPBPJU: 8.3, RPBPTRAFO: 12.4, RPSEWATRAFO: 15.5,
  RPSEWAKAP: 13.2, RPANGSA: 10.4, RPANGSB: 11, RPANGSC: 11, RPMAT: 8.2,
  RPPLN: 10.2, RPTAG: 11, RPBK1: 7.5, RPBK2: 11, RPBK3: 11, RPLWBP: 9.2,
  RPWBP: 11, RPBLOK3: 10, RPKVARH: 10.7, KWHLWBP: 11.4, KWHWBP: 10.3,
  BLOK3: 7.7, SLALWBP: 10.4, SAHLWBP_CABUT: 18.2, SLALWBP_PASANG: 19.2,
  SAHLWBP: 10.7, SLAWBP: 9.3, SAHWBP_CABUT: 17, SLAWBP_PASANG: 17.9,
  SAHWBP: 9.5, SLAKVARH: 12, SAHKVARH_CABUT: 19.5, SLAKVARH_PASANG: 20.5,
  SAHKVARH: 12.2, SAHLWBP_EXP: 15.3, SAHWBP_EXP: 14.2, SAHKVARH_EXP: 16.7,
  SAHLWBP_CABUT_EXP: 22.7, SLALWBP_PASANG_EXP: 23.7, SAHWBP_CABUT_EXP: 21.5,
  SLAWBP_PASANG_EXP: 22.4, SAHKVARH_CABUT_EXP: 24.2, SLAKVARH_PASANG_EXP: 25.2,
  PEMKWH: 10, JAMNYALA: 12, PEMKVARH: 12.3, KELBKVARH: 13.3, DAYAMAKS: 12.5,
  DAYAMAX_WBP: 16.5, PEMDA: 8.3, KOGOL: 11, SUBKOGOL: 12, FAKM: 7.2,
  FAKMKVARH: 13.9, TGLCABUTPASANG: 19.4, DLPD: 19.2, DLPD_LM: 11,
  DLPD_FKM: 36, DLPD_KVARH: 27.6, DLPD_3BLN: 23.3, DLPD_JNSMUTASI: 18,
  DLPD_TGLBACA: 37.4, ALASAN_KOREKSI: 18.5, JAMNYALA600: 15, JAMNYALA400: 11,
};

/* baris API AP2T → 89 kolom OLAP Lama (DIL) — dipakai mode "olapLama";
   pemetaan turunan memakai ap2tMapRowOLAP supaya logika pemkwh/
   jamnyala/pemkvarh tidak dobel */
function ap2tMapRowOLAPLama(r: Record<string, unknown>): (string | number | null)[] {
  const m: Record<string, unknown> = {};
  const arr = ap2tMapRowOLAP(r, 1);
  OLAP_COLS.forEach((c, j) => {
    m[c] = arr[j];
  });
  const teks = (v: unknown): string => (v === null || v === undefined ? "" : String(v));
  return OLAP_LAMA_COLS.map((c) => {
    if (c === "RPPLN") return (ap2tNum(m.rpptl) ?? 0) + (ap2tNum(m.rpmat) ?? 0);
    if (c === "DLPD" || c === "DLPD_LM") return teks(m.dlpd);
    if (c === "DLPD_FKM") return "FAKTOR KALI METER = FAKTOR KALI KVARH";
    if (c === "DLPD_KVARH") return "KVARH PAKAI < KWH PAKAI";
    if (c === "DLPD_3BLN") return " <= 50% RATA2 3 BULAN";
    if (c === "DLPD_JNSMUTASI")
      return teks(m.dlpd).includes("PECAHAN") ? "REKENING PECAHAN" : "TANPA PECAHAN";
    if (c === "DLPD_TGLBACA") return "TANGGAL BACA <= TANGGAL 1 BULAN REKENING";
    const v = m[c.toLowerCase()];
    if (OLAP_LAMA_TEKS.has(c)) return teks(v);
    if (v === null || v === undefined || v === "") return null;
    return typeof v === "number" ? v : ap2tNum(v);
  });
}

/* opsi kogol — kode golongan PLN, kolom BY data AP2T "Monitoring Billing
   Detail". Nilai yang benar-benar muncul di data AP2T hanya: 0, 1, 2, 3, 4
   (dicek langsung dari data UP3 Banyuwangi — tidak ada 5/30/31/32; angka 32
   itu kode segmen di kolom PEMDA, kolom yang berbeda). */
const AP2T_KOGOLS = ["SEMUA","0","1","2","3","4"];
function ebShiftMonth(v: string, d: number): string {
  const now = new Date();
  const s = String(v || "").replace(/\D/g, "") || ebNextMonth();
  const t = new Date(Number(s.slice(0, 4)) || now.getFullYear(), (Number(s.slice(4, 6)) || now.getMonth() + 1) - 1 + d, 1);
  return `${t.getFullYear()}${String(t.getMonth() + 1).padStart(2, "0")}`;
}
const ebULabel = (u: string): string => (u === "" ? "SEMUA" : u);

/* nilai multi-pilih → daftar efektif kueri: kosong/SEMUA = ["SEMUA"] */
const ebVals = (list: string[]): string[] =>
  !list.length || list.includes("SEMUA") ? ["SEMUA"] : list.filter((v) => v !== "SEMUA");

/* warna aksen ceklis (string statis agar ter-generate Tailwind) */
const DD_AKSEN: Record<string, string> = {
  sky: "accent-sky-600",
  violet: "accent-violet-600",
  amber: "accent-amber-500",
  emerald: "accent-emerald-600",
};

/* ---------- DDCeklis: dropdown CEKLIS (multi-pilih) — dipakai untuk SEMUA
   filter "Monitoring Billing Detil" (permintaan user): tombol menampilkan
   ringkasan pilihan; panel berisi kotak cari + opsi SEMUA + ceklis nilai;
   tutup saat klik di luar ---------- */
function DDCeklis({
  label,
  opsi,
  nilai,
  setNilai,
  warna = "sky",
  ket,
  semuaLabel = "SEMUA",
  disabled,
}: {
  label: string;
  opsi: Array<string | { v: string; t: string }>;
  nilai: string[];
  setNilai: (v: string[]) => void;
  warna?: "sky" | "violet" | "amber" | "emerald";
  ket?: string;
  semuaLabel?: string;
  disabled?: boolean;
}) {
  const [buka, setBuka] = useState(false);
  const [cari, setCari] = useState("");
  const boxRef = useRef<HTMLDivElement | null>(null);
  useEffect(() => {
    if (!buka) return;
    const klik = (e: MouseEvent) => {
      if (boxRef.current && !boxRef.current.contains(e.target as Node)) setBuka(false);
    };
    document.addEventListener("mousedown", klik);
    return () => document.removeEventListener("mousedown", klik);
  }, [buka]);
  const daftar = opsi.map((o) => (typeof o === "string" ? { v: o, t: o } : o));
  const semua = nilai.includes("SEMUA") || nilai.length === 0;
  const terpilih = semua ? [] : nilai.filter((v) => v !== "SEMUA");
  const ringkas = semua
    ? semuaLabel
    : terpilih.length === 1
    ? daftar.find((o) => o.v === terpilih[0])?.t ?? terpilih[0]
    : `${terpilih.length} dipilih`;
  const ketuk = (v: string) => {
    if (v === "SEMUA") {
      setNilai(["SEMUA"]);
      return;
    }
    const baru = terpilih.includes(v) ? terpilih.filter((x) => x !== v) : [...terpilih, v];
    setNilai(baru.length ? baru : ["SEMUA"]);
  };
  const hasil = cari ? daftar.filter((o) => o.t.toLowerCase().includes(cari.toLowerCase())) : daftar;
  return (
    <div className="relative" ref={boxRef}>
      <p className="text-[10px] font-bold uppercase tracking-wide text-slate-500">{label}</p>
      <button
        type="button"
        disabled={disabled}
        onClick={() => setBuka(!buka)}
        className={
          "mt-1.5 flex w-full items-center justify-between gap-2 rounded-lg border-2 bg-white px-2.5 py-1.5 text-left text-xs font-bold text-slate-800 outline-none transition focus:border-sky-500 disabled:cursor-not-allowed disabled:bg-slate-100 " +
          (semua ? "border-slate-200" : "border-sky-400")
        }
      >
        <span className="truncate">
          {semua ? <span className="text-slate-500">{semuaLabel}</span> : <span>{ringkas}</span>}
        </span>
        <span className="ml-1.5 flex shrink-0 items-center gap-1">
          {!semua && <span className="rounded-full bg-sky-100 px-1.5 py-0.5 text-[9px] font-extrabold text-sky-700">{terpilih.length}</span>}
          <ChevronDown className={"h-3.5 w-3.5 text-slate-400 transition " + (buka ? "rotate-180" : "")} />
        </span>
      </button>
      {buka && (
        <div className="absolute left-0 right-0 z-40 mt-1.5 rounded-xl border border-slate-200 bg-white p-2 shadow-xl shadow-slate-900/20">
          <input
            value={cari}
            onChange={(e) => setCari(e.target.value)}
            placeholder="cari nilai…"
            spellCheck={false}
            className="mb-1.5 w-full rounded-lg border border-slate-200 px-2 py-1 text-[11px] font-semibold text-slate-700 outline-none focus:border-sky-400"
          />
          <div className="max-h-52 overflow-y-auto rounded-lg ring-1 ring-slate-100">
            <label className="flex cursor-pointer items-center gap-2 border-b border-slate-100 bg-slate-50 px-2.5 py-1.5 text-[11px] font-extrabold text-slate-700">
              <input type="checkbox" checked={semua} onChange={() => ketuk("SEMUA")} className="h-3.5 w-3.5 accent-slate-700" />
              {semuaLabel}
            </label>
            {hasil
              .filter((o) => o.v !== "SEMUA")
              .map((o) => (
                <label
                  key={o.v}
                  className="flex cursor-pointer items-center gap-2 px-2.5 py-1.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-50"
                >
                  <input
                    type="checkbox"
                    checked={terpilih.includes(o.v)}
                    onChange={() => ketuk(o.v)}
                    className={"h-3.5 w-3.5 " + (DD_AKSEN[warna] ?? DD_AKSEN.sky)}
                  />
                  <span className="truncate">{o.t}</span>
                </label>
              ))}
            {hasil.filter((o) => o.v !== "SEMUA").length === 0 && (
              <p className="px-2.5 py-2 text-[10.5px] text-slate-400">tidak ada nilai cocok "{cari}"</p>
            )}
          </div>
          {ket && <p className="mt-1.5 text-[9.5px] leading-snug text-slate-400">{ket}</p>}
        </div>
      )}
    </div>
  );
}

/* ---------- tipe data ---------- */

type SheetResult = {
  sheet: string;
  jenis: string;
  blth: string;
  rowCount: number;
  issues: string[];
  preview: Record<string, unknown>[];
};

type UploadResult = {
  ok: boolean;
  sheets?: SheetResult[];
  error?: string;
};

type HistoryRow = {
  id: number;
  ulp: string;
  blth: string;
  jenis: string;
  filename: string | null;
  row_count: number | null;
  uploaded_at: string;
  upload_group: string | null;
  chunk_index: number | null;
  total_chunks: number | null;
};

type Phase = "idle" | "uploading" | "done" | "error";

type MenuKey = "ceklis" | "ceklis3f" | "data" | "pesan" | "loginap2t" | "ap2t" | "unggah";

type JenisPilih = "otomatis" | "SOREK" | "DPM";

type SorekRekap = {
  blth: string;
  baris: number;
  files: number;
  terakhir: string;
};

/* ---------- pesan / message (menu Pesan) ---------- */

type PesanItem = {
  id: number;
  nama: string;
  unit: string;
  kategori: string;
  isi: string;
  periode: string;
  waktu: string;
};

const PESAN_KATEGORI = ["INFO", "URGENT", "TUGAS", "LAPORAN", "ARAHAN"] as const;

const PESAN_KATEGORI_WARNA: Record<string, string> = {
  INFO: "bg-sky-100 text-sky-700 ring-1 ring-sky-200",
  URGENT: "bg-red-100 text-red-700 ring-1 ring-red-200",
  TUGAS: "bg-amber-100 text-amber-700 ring-1 ring-amber-200",
  LAPORAN: "bg-emerald-100 text-emerald-700 ring-1 ring-emerald-200",
  ARAHAN: "bg-violet-100 text-violet-700 ring-1 ring-violet-200",
};

const UNIT_OPT = [
  "UP3 BANYUWANGI",
  "ULP 51670",
  "ULP 51671",
  "ULP 51672",
  "ULP 51673",
  "ULP 51675",
];

/* ---------- ceklis evaluasi (rumus CEK DPM F2) ---------- */

type CeklisRow = {
  idpel: string;
  nama: string;
  unitup: string;
  tarif: string;
  fasa: string; // "1 FASA" / "3 FASA"
  daya: number;
  fk: number;
  stanLalu: number; // LWBP
  stanCabut: number; // LWBP
  stanPasang: number; // LWBP
  stanIni: number; // LWBP
  kwh: number;
  stanWbpLalu: number;
  stanWbpIni: number;
  kwhWbp: number;
  stanKvarhLalu: number;
  stanKvarhIni: number;
  pemkvarh: number;
  msg: string;
  kwhEmin: number;
  kwhIni: number;
  dlpdLm: string;
  dlpd: string;
  cekStan: string;
  dayaLalu: number | null;
  kwhLalu: number;
  jnLalu: number | null;
  jnReal: number | null;
  gap: number;
  prosentase: number;
  cekPecahan: string;
  gapEmin: number;
  pdBongkar: number;
  stanGamet: string;
  pecahanVsIni: string;
};

type CekColDef = {
  k: keyof CeklisRow;
  label: string;
  t: "num" | "pct" | "status" | "txt";
  /** f: kolom punya tombol filter — "vals" (pilih beberapa nilai) atau "range" (min–max) */
  f?: "vals" | "range";
  /** w: lebar kolom (px) pas dengan isi angka — judul panjang di-wrap teks (seperti Excel) */
  w?: number;
};

/* Kolom CEK STAN LALU sampai paling kanan semuanya ber-filter;
   UNITUP/TARIF/FASA/DLPD LM/DLPD tetap ber-filter AutoFilter.
   Semua stan diambil: LWBP (evaluasi) + WBP + KVARH (informasi). */
const CEK_TABLE: CekColDef[] = [
  { k: "idpel", label: "IDPEL", t: "txt", w: 104 },
  { k: "nama", label: "NAMA", t: "txt", w: 168 },
  { k: "unitup", label: "UNITUP", t: "txt", f: "vals", w: 88 },
  { k: "tarif", label: "TARIF", t: "txt", f: "vals", w: 64 },
  { k: "fasa", label: "FASA", t: "txt", f: "vals", w: 66 },
  { k: "daya", label: "DAYA", t: "num", w: 64 },
  { k: "fk", label: "FKMKWH", t: "num", w: 64 },
  { k: "stanLalu", label: "STAN LALU LWBP", t: "num", f: "range", w: 88 },
  { k: "stanCabut", label: "STAN CABUT LWBP", t: "num", f: "range", w: 88 },
  { k: "stanPasang", label: "STAN PASANG LWBP", t: "num", f: "range", w: 92 },
  { k: "stanIni", label: "STAN INI LWBP", t: "num", f: "range", w: 88 },
  { k: "kwh", label: "KWH PAKAI", t: "num", f: "range", w: 84 },
  { k: "stanWbpLalu", label: "STAN LALU WBP", t: "num", f: "range", w: 88 },
  { k: "stanWbpIni", label: "STAN INI WBP", t: "num", f: "range", w: 84 },
  { k: "kwhWbp", label: "KWH WBP", t: "num", f: "range", w: 70 },
  { k: "stanKvarhLalu", label: "STAN LALU KVARH", t: "num", f: "range", w: 92 },
  { k: "stanKvarhIni", label: "STAN INI KVARH", t: "num", f: "range", w: 88 },
  { k: "pemkvarh", label: "KVARH PAKAI", t: "num", f: "range", w: 84 },
  { k: "kwhEmin", label: "KWH EMIN", t: "num", w: 84 },
  { k: "kwhIni", label: "KWH INI", t: "num", w: 84 },
  { k: "dlpdLm", label: "DLPD LM", t: "txt", f: "vals", w: 130 },
  { k: "dlpd", label: "DLPD", t: "txt", f: "vals", w: 130 },
  { k: "cekStan", label: "CEK STAN LALU INI", t: "status", f: "vals", w: 92 },
  { k: "dayaLalu", label: "DAYA LALU", t: "num", f: "range", w: 64 },
  { k: "kwhLalu", label: "KWH LALU", t: "num", f: "range", w: 84 },
  { k: "jnLalu", label: "JN LALU", t: "num", f: "range", w: 56 },
  { k: "jnReal", label: "JN REAL", t: "num", f: "range", w: 56 },
  { k: "gap", label: "GAP", t: "num", f: "range", w: 72 },
  { k: "prosentase", label: "PROSENTASE", t: "pct", f: "range", w: 92 },
  { k: "cekPecahan", label: "CEK PECAHAN", t: "status", f: "vals", w: 84 },
  { k: "gapEmin", label: "GAP EMIN", t: "num", f: "range", w: 72 },
  { k: "pdBongkar", label: "PD BONGKAR PASANG", t: "num", f: "range", w: 80 },
  { k: "stanGamet", label: "STAN PASANG GAMET TIDAK 0", t: "status", f: "vals", w: 76 },
  { k: "pecahanVsIni", label: "PECAHAN VS INI", t: "status", f: "vals", w: 76 },
  { k: "msg", label: "MSG", t: "txt", f: "vals", w: 56 },
];

const CEK_LABEL: Partial<Record<keyof CeklisRow, string>> = Object.fromEntries(
  CEK_TABLE.map((c) => [c.k, c.label])
);

/* lebar total tabel = jumlah lebar kolom (px) — pas isi angka seperti Excel */
const CEK_LEBAR_TOTAL = CEK_TABLE.reduce((a, c) => a + (c.w ?? 0), 0);

/* ================= EVALUASI BILLING 3 FASA =================
   Rumus & tampilan mengikuti sheet EVALUASI file acuan
   CEK DPM F2 v1.0 — hanya pelanggan 3 fasa (stan WBP/KVARH). */

type Cek3fRow = {
  idpel: string; nama: string; unitup: string; kode: string;
  tarif: string; daya: number; fk: number; fkKvarh: number;
  stanLalu: number; stanCabut: number; stanPasang: number; stanIni: number; kwhLbp: number;
  stanWbpLalu: number; stanWbpCabut: number; stanWbpPasang: number; stanWbpIni: number; kwhBp: number;
  totalKwh: number; kwhRek: number; batasKvarh: number;
  stanKvarhLalu: number; stanKvarhCabut: number; stanKvarhPasang: number; stanKvarhIni: number;
  kwhKvarh: number; kelbKvarh: number; idKvarh: boolean;
  kwhEmin: number;
  rpEmin: number | null; rpLwbp: number | null; rpWbp: number | null;
  rpTotalKwh: number | null; rpKvarh: number | null; rpTotalPakai: number | null; rpRekening: number | null;
  dlpd: string; dlpdKvarh: string; ba: string;
  cekStanLwbp: string; cekStanWbp: string; cekStanKvarh: string; lwbpVsWbp: string;
  kwhLbpLalu: number; kwhBpLalu: number; kwhLalu: number;
  kwhLaluSorek: number | null; jnLalu: number | null; jn: number | null;
  kenaikan: number | null; gap: number | null;
  cekFx: string; abaikanFx: boolean; rasioKvarh: number | null; pltsAtap: boolean;
  cekDpmVsSorek: number | null; cekKwhEmin: number;
  cekStanIniVsPasang: string; cekStanLaluVsBongkar: string;
  kwSelisihEmin90: number | null; lamaJam: number | null; lamaHari: number | null;
  stanAhir: number | null; selisih: number; optemin: boolean;
};

type Cek3fColDef = {
  k: keyof Cek3fRow;
  label: string;
  t: "num" | "uang" | "des2" | "pct" | "status" | "bool" | "txt";
  w?: number;
};

/* urutan kolom meniru sheet EVALUASI file acuan */
const CEK3F_TABLE: Cek3fColDef[] = [
  { k: "idpel", label: "IDPEL", t: "txt", w: 104 },
  { k: "nama", label: "NAMA", t: "txt", w: 168 },
  { k: "unitup", label: "UNITUP", t: "txt", w: 88 },
  { k: "kode", label: "KODE PROSES", t: "txt", w: 88 },
  { k: "tarif", label: "TARIF", t: "txt", w: 64 },
  { k: "daya", label: "DAYA", t: "num", w: 76 },
  { k: "fk", label: "FKM KWH", t: "num", w: 72 },
  { k: "fkKvarh", label: "FKM KVARH", t: "num", w: 76 },
  { k: "stanLalu", label: "STAN LALU LWBP", t: "num", w: 88 },
  { k: "stanCabut", label: "LWBP CABUT", t: "num", w: 80 },
  { k: "stanPasang", label: "LWBP PASANG", t: "num", w: 84 },
  { k: "stanIni", label: "SAH LWBP", t: "num", w: 88 },
  { k: "kwhLbp", label: "LWBP PAKAI", t: "num", w: 84 },
  { k: "stanWbpLalu", label: "STAN LALU WBP", t: "num", w: 88 },
  { k: "stanWbpCabut", label: "WBP CABUT", t: "num", w: 80 },
  { k: "stanWbpPasang", label: "WBP PASANG", t: "num", w: 84 },
  { k: "stanWbpIni", label: "SAH WBP", t: "num", w: 84 },
  { k: "kwhBp", label: "WBP PAKAI", t: "num", w: 70 },
  { k: "totalKwh", label: "TOTAL KWH", t: "num", w: 84 },
  { k: "kwhRek", label: "KWH REK", t: "num", w: 84 },
  { k: "batasKvarh", label: "BATAS KVARH", t: "des2", w: 92 },
  { k: "stanKvarhLalu", label: "STAN LALU KVARH", t: "num", w: 92 },
  { k: "stanKvarhCabut", label: "KVARH CABUT", t: "num", w: 88 },
  { k: "stanKvarhPasang", label: "KVARH PASANG", t: "num", w: 92 },
  { k: "stanKvarhIni", label: "SAH KVARH", t: "num", w: 88 },
  { k: "kwhKvarh", label: "KVARH PAKAI", t: "num", w: 84 },
  { k: "kelbKvarh", label: "KELB KVARH", t: "num", w: 88 },
  { k: "idKvarh", label: "ID KVARH", t: "bool", w: 70 },
  { k: "kwhEmin", label: "KWH EMIN", t: "num", w: 84 },
  { k: "rpEmin", label: "RP EMIN", t: "uang", w: 100 },
  { k: "rpLwbp", label: "RP LWBP", t: "uang", w: 110 },
  { k: "rpWbp", label: "RP WBP", t: "uang", w: 100 },
  { k: "rpTotalKwh", label: "RP TOTAL KWH", t: "uang", w: 116 },
  { k: "rpKvarh", label: "RP KVARH", t: "uang", w: 100 },
  { k: "rpTotalPakai", label: "RP TOTAL PAKAI", t: "uang", w: 116 },
  { k: "rpRekening", label: "RP REKENING", t: "uang", w: 112 },
  { k: "dlpd", label: "DLPD", t: "txt", w: 130 },
  { k: "dlpdKvarh", label: "DLPD KVARH", t: "txt", w: 108 },
  { k: "ba", label: "BA", t: "status", w: 84 },
  { k: "cekStanLwbp", label: "CEK STAN LWBP", t: "status", w: 92 },
  { k: "cekStanWbp", label: "CEK STAN WBP", t: "status", w: 92 },
  { k: "cekStanKvarh", label: "CEK STAN KVARH", t: "status", w: 96 },
  { k: "lwbpVsWbp", label: "LWBP VS WBP", t: "status", w: 88 },
  { k: "kwhLbpLalu", label: "KWH LBP LALU", t: "num", w: 92 },
  { k: "kwhBpLalu", label: "KWH BP LALU", t: "num", w: 88 },
  { k: "kwhLalu", label: "KWH LALU", t: "num", w: 84 },
  { k: "kwhLaluSorek", label: "KWH LALU SOREK", t: "num", w: 96 },
  { k: "jnLalu", label: "JN LALU", t: "num", w: 60 },
  { k: "jn", label: "JN", t: "num", w: 56 },
  { k: "kenaikan", label: "KENAIKAN", t: "pct", w: 92 },
  { k: "gap", label: "GAP", t: "num", w: 72 },
  { k: "cekFx", label: "CEK FX", t: "status", w: 76 },
  { k: "abaikanFx", label: "ABAIKAN FX", t: "bool", w: 84 },
  { k: "rasioKvarh", label: "RASIO KVARH", t: "des2", w: 92 },
  { k: "pltsAtap", label: "PLTS ATAP", t: "bool", w: 76 },
  { k: "cekDpmVsSorek", label: "CEK DPM VS SOREK LALU", t: "num", w: 116 },
  { k: "cekKwhEmin", label: "CEK KWH EMIN", t: "num", w: 92 },
  { k: "cekStanIniVsPasang", label: "CEK STAN INI VS PASANG", t: "status", w: 108 },
  { k: "cekStanLaluVsBongkar", label: "CEK STAN LALU VS BONGKAR", t: "status", w: 120 },
  { k: "kwSelisihEmin90", label: "KW SELISIH EMIN 90%", t: "num", w: 108 },
  { k: "lamaJam", label: "LAMA JAM", t: "des2", w: 72 },
  { k: "lamaHari", label: "LAMA HARI", t: "des2", w: 72 },
  { k: "stanAhir", label: "STAN AHIR", t: "num", w: 88 },
  { k: "selisih", label: "SELISIH", t: "num", w: 76 },
  { k: "optemin", label: "OPT EMIN", t: "bool", w: 72 },
];

const CEK3F_LABEL: Partial<Record<keyof Cek3fRow, string>> = Object.fromEntries(
  CEK3F_TABLE.map((c) => [c.k, c.label])
);
const CEK3F_LEBAR_TOTAL = CEK3F_TABLE.reduce((a, c) => a + (c.w ?? 0), 0);

/* status ringkasan 3 fasa yang bisa DIKLIK → detail */
type Cek3fStatusKey =
  | "LWBPT" | "WBPT" | "KVART" | "LWBPWBP" | "BA" | "RASIO2"
  | "FXS" | "FXAB" | "KENA50" | "LALU0" | "RP0" | "PLTS" | "OPTEM" | "IDKV";

function cek3fCocok(r: Cek3fRow, f: Cek3fStatusKey): boolean {
  switch (f) {
    case "LWBPT": return r.cekStanLwbp === "TERBALIK";
    case "WBPT": return r.cekStanWbp === "TERBALIK";
    case "KVART": return r.cekStanKvarh === "TERBALIK";
    case "LWBPWBP": return r.lwbpVsWbp === "TERBALIK";
    case "BA": return r.ba === "BUAT BA";
    case "RASIO2": return r.rasioKvarh != null && r.rasioKvarh >= 2;
    case "FXS": return r.cekFx === "SALAH" && !r.abaikanFx;
    case "FXAB": return r.cekFx === "SALAH" && r.abaikanFx;
    case "KENA50": return r.kenaikan != null && r.kenaikan >= 0.5;
    case "LALU0": return r.kwhLaluSorek === null;
    case "RP0": return r.rpRekening === null;
    case "PLTS": return r.pltsAtap;
    case "OPTEM": return r.optemin;
    case "IDKV": return r.idKvarh;
  }
}

/* ---------- ceklis unitup — rekap per unitup + centang (semua evaluasi) ---------- */

type UnitupStat = { unitup: string; baris: number; temuan: number };

/* Kartu CEKLIS UNITUP — dipakai di setiap evaluasi (Ceklis Evaluasi &
   Evaluasi Billing 3 Fasa): jumlah baris per UNITUP + jumlah temuan +
   centang "sudah dicek" yang tersimpan di perangkat per periode & kode proses. */
function CeklisUnitupCard({
  judul,
  stats,
  prefix,
  centang,
  onToggle,
  onReset,
  onCari,
}: {
  judul: string;
  stats: UnitupStat[];
  prefix: string;
  centang: Record<string, boolean>;
  onToggle: (k: string) => void;
  onReset: () => void;
  onCari: (unitup: string) => void;
}) {
  const f = (n: number) => n.toLocaleString("id-ID");
  const selesai = stats.reduce((a, s) => a + (centang[prefix + "|" + s.unitup] ? 1 : 0), 0);
  const totBaris = stats.reduce((a, s) => a + s.baris, 0);
  const totTemuan = stats.reduce((a, s) => a + s.temuan, 0);
  return (
    <div className="mt-3 rounded-xl border border-slate-200 bg-slate-50/70 p-3 ring-1 ring-slate-900/5">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-1.5">
          <span className="flex h-6 w-6 items-center justify-center rounded-lg bg-red-100 text-red-600 ring-1 ring-red-200">
            <ListChecks className="h-3.5 w-3.5" />
          </span>
          <span className="text-[11px] font-extrabold text-slate-800">Ceklis UNITUP</span>
          <span className="rounded-full bg-slate-900 px-2 py-0.5 text-[9px] font-extrabold leading-none text-white">
            {selesai}/{stats.length} selesai
          </span>
          {stats.length > 0 && selesai === stats.length && (
            <span className="inline-flex items-center gap-1 text-[9px] font-extrabold text-emerald-600">
              <CheckCircle2 className="h-3 w-3" /> SEMUA SUDAH DICEK
            </span>
          )}
        </div>
        <div className="flex items-center gap-2">
          <span className="text-[9px] font-bold text-slate-400">
            {judul} · {f(totTemuan)} temuan dari {f(totBaris)} baris
          </span>
          <button
            type="button"
            onClick={onReset}
            title="Hapus semua centang unitup untuk evaluasi ini"
            className="flex items-center gap-1 rounded-lg bg-slate-200/70 px-2 py-1 text-[9px] font-extrabold text-slate-600 transition hover:bg-slate-300/70"
          >
            <RefreshCw className="h-3 w-3" />
            Reset centang
          </button>
        </div>
      </div>
      <div className="mt-2 grid max-h-44 gap-1.5 overflow-y-auto pr-0.5 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4">
        {stats.map((s) => {
          const k = prefix + "|" + s.unitup;
          const done = !!centang[k];
          const pct = s.baris > 0 ? Math.round((s.temuan / s.baris) * 100) : 0;
          return (
            <div
              key={s.unitup}
              onClick={() => onToggle(k)}
              title="Klik untuk menandai unitup ini sudah dicek"
              className={
                "flex cursor-pointer items-center gap-2 rounded-lg border px-2 py-1.5 transition " +
                (done ? "border-emerald-300 bg-emerald-50" : "border-slate-200 bg-white hover:border-slate-400")
              }
            >
              <span
                className={
                  "flex h-5 w-5 shrink-0 items-center justify-center rounded-md border-2 transition " +
                  (done ? "border-emerald-600 bg-emerald-600 text-white" : "border-slate-300 bg-white")
                }
              >
                {done && <CheckCircle2 className="h-3.5 w-3.5" />}
              </span>
              <div className="min-w-0 flex-1">
                <div className="flex items-baseline justify-between gap-1.5">
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      onCari(s.unitup);
                    }}
                    title="Tampilkan hanya baris unitup ini di tabel"
                    className="truncate text-left text-[11px] font-extrabold text-slate-700 hover:text-red-600 hover:underline"
                  >
                    {s.unitup}
                  </button>
                  <span className="shrink-0 text-[9px] font-bold text-slate-400">
                    {f(s.baris)} baris
                  </span>
                </div>
                <div className="mt-1 h-1.5 overflow-hidden rounded-full bg-slate-200">
                  <div
                    className={
                      "h-full rounded-full " +
                      (pct >= 50 ? "bg-red-500" : pct > 0 ? "bg-amber-500" : "bg-emerald-500")
                    }
                    style={{ width: (s.temuan > 0 ? Math.max(pct, 4) : 0) + "%" }}
                  />
                </div>
                <div className="mt-0.5 flex items-center justify-between gap-1.5">
                  <span
                    className={"text-[9px] font-bold " + (s.temuan > 0 ? "text-red-600" : "text-emerald-600")}
                  >
                    temuan {f(s.temuan)} · {pct}%
                  </span>
                  {done && <span className="text-[9px] font-extrabold text-emerald-600">DICEK</span>}
                </div>
              </div>
            </div>
          );
        })}
      </div>
      <p className="mt-2 text-[9px] font-semibold leading-relaxed text-slate-400">
        Klik baris untuk menandai unitup <b>sudah dicek</b>; klik nama unitup untuk menampilkan
        barisnya di tabel. Temuan = stan terbalik / GAMET / stan pasang tidak 0 / MSG (Ceklis
        Evaluasi) atau stan terbalik LWBP·WBP·KVARH / LWBP di bawah WBP / BUAT BA / FX salah (3 fasa).
        Centang tersimpan di perangkat ini per periode & kode proses.
      </p>
    </div>
  );
}

/* ---------- status ringkasan yang bisa DIKLIK → detail ---------- */

type CekStatusKey =
  | "BENAR" | "TERBALIK" | "PD" | "GAMET" | "GAMET0" | "VSINI" | "SOREK0"
  | "NAIK500" | "TURUN500"
  | "PECAHANLM" | "SELAINPD" | "SELAINGAMET" | "MUNDUR"
  | "FASA1" | "FASA3" | "MSGA";

/* DLPD mengandung kata kunci (huruf besar/kecil diabaikan) */
function dlpdPecahanLm(r: CeklisRow): boolean {
  return String(r.dlpdLm ?? "").toUpperCase().includes("PELANGGAN PECAHAN");
}
function dlpdPecahan(r: CeklisRow): boolean {
  return String(r.dlpd ?? "").toUpperCase().includes("REKENING PECAHAN");
}
function dlpdMundur(r: CeklisRow): boolean {
  return String(r.dlpd ?? "").toUpperCase().includes("STAND METER MUNDUR");
}

/* WARNA BARIS — logika DLPD:
   1. DLPD LM "J Pelanggan Pecahan bila tglrubah < tglbacalalu" → MERAH
   2. DLPD "J Rekening Pecahan" + CEK STAN BENAR → CEK PECAHAN wajib PD;
      selain PD → MERAH
   3. DLPD "J Rekening Pecahan" + CEK STAN TERBALIK (ORANGE) → CEK PECAHAN
      wajib GAMET; selain GAMET → MERAH
   4. DLPD "L Stand Meter Mundur" → KUNING */
function warnaBarisDLPD(r: CeklisRow): "" | "merah" | "kuning" {
  if (dlpdPecahanLm(r)) return "merah";
  if (dlpdPecahan(r)) {
    if (r.cekStan === "BENAR" && r.cekPecahan !== "PD") return "merah";
    if (r.cekStan === "TERBALIK" && r.cekPecahan !== "GAMET") return "merah";
  }
  if (dlpdMundur(r)) return "kuning";
  return "";
}

function cekCocokStatus(r: CeklisRow, f: CekStatusKey): boolean {
  switch (f) {
    case "BENAR":
      return r.cekStan === "BENAR";
    case "TERBALIK":
      return r.cekStan === "TERBALIK";
    case "PD":
      return r.cekPecahan === "PD";
    case "GAMET":
      return r.cekPecahan === "GAMET";
    case "GAMET0":
      return r.stanGamet === "SALAH";
    case "VSINI":
      return r.pecahanVsIni === "SALAH";
    case "SOREK0":
      return r.dayaLalu === null;
    case "NAIK500":
      return r.gap >= 500;
    case "TURUN500":
      return r.gap <= -500;
    /* logika DLPD (warna baris) */
    case "PECAHANLM":
      return dlpdPecahanLm(r);
    case "SELAINPD":
      return dlpdPecahan(r) && r.cekStan === "BENAR" && r.cekPecahan !== "PD";
    case "SELAINGAMET":
      return dlpdPecahan(r) && r.cekStan === "TERBALIK" && r.cekPecahan !== "GAMET";
    case "MUNDUR":
      return dlpdMundur(r);
    /* fasa + msg (format OLAP Monitoring Billing Detail) */
    case "FASA1":
      return r.fasa === "1 FASA";
    case "FASA3":
      return r.fasa === "3 FASA";
    case "MSGA":
      return r.msg !== "" && r.msg !== "0";
  }
}

/* ---------- filter kolom generik: nilai (vals) / rentang (range) ---------- */

type ColF = { vals: string[]; min: string; max: string; kosong: boolean; ne0: boolean };

function kosongColF(): ColF {
  return { vals: [], min: "", max: "", kosong: false, ne0: false };
}

function colFKosong(f: ColF): boolean {
  return f.vals.length === 0 && f.min === "" && f.max === "" && !f.kosong && !f.ne0;
}

function cocokKolom(r: CeklisRow, colF: Partial<Record<keyof CeklisRow, ColF>>): boolean {
  for (const k of Object.keys(colF) as (keyof CeklisRow)[]) {
    const f = colF[k];
    if (!f || colFKosong(f)) continue;
    const v = r[k];
    if (f.kosong) {
      if (v !== null && v !== undefined) return false;
      continue;
    }
    /* SELISIH SELAIN 0 (khusus GAP): lewati baris yang nilainya 0 */
    if (f.ne0 && (v === null || v === undefined || Number(v) === 0)) return false;
    if (f.min !== "" || f.max !== "") {
      if (v === null || v === undefined) return false;
      const n = Number(v);
      if (f.min !== "" && n < Number(f.min)) return false;
      if (f.max !== "" && n > Number(f.max)) return false;
    }
    if (f.vals.length > 0 && !f.vals.includes(String(v ?? ""))) return false;
  }
  return true;
}

/* ---------- urutan tabel A-Z / Z-A ---------- */

function nilaiBanding<T extends object>(
  a: T,
  b: T,
  k: keyof T,
  dir: "asc" | "desc"
): number {
  const va: unknown = a[k];
  const vb: unknown = b[k];
  if (va == null && vb == null) return 0;
  if (va == null) return 1; /* nilai kosong selalu di bawah */
  if (vb == null) return -1;
  if (typeof va === "number" && typeof vb === "number") {
    return dir === "asc" ? va - vb : vb - va;
  }
  const r = String(va).localeCompare(String(vb), "id", { numeric: true });
  return dir === "asc" ? r : -r;
}

/* ---------- upload anti-gagal: baca Excel di browser ---------- */

const ALIAS: Record<string, string> = {
  BTH: "BLTH",
  TARIP: "TARIF",
  THBLREK: "BLTH", // OLAP Monitoring Billing Detail
  FAKM: "FKMKWH", // faktor kali meter pada format OLAP
};

function norm(v: unknown): string {
  return String(v ?? "").trim().toUpperCase();
}

function numC(v: unknown): number {
  const n = Number(String(v ?? "").replace(/[^\d.-]/g, ""));
  return Number.isFinite(n) ? n : 0;
}

/** kenali jenis file dari daftar header (SOREK / DPM / "") */
function deteksiJenis(headers: string[]): string {
  const H = new Set(headers.map(norm));
  if (H.has("JAMNYALA") && H.has("PEMKWH")) return "SOREK";
  if (H.has("NAMA") && (H.has("NOPEL") || H.has("UNITUP"))) return "DPM";
  if (H.has("FKMKWH") || H.has("SLALWBP") || H.has("DLPD")) return "DPM";
  if (H.has("PEMKWH")) return "SOREK";
  return "";
}

type ParsedSheet = {
  sheet: string;
  headers: string[];
  rows: Record<string, unknown>[];
};

/** baca SEMUA sheet ber-header IDPEL (multi-sheet dalam satu file) */
async function parseExcelSheets(file: File): Promise<ParsedSheet[]> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const hasil: ParsedSheet[] = [];
  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    if (!ws) continue;
    const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      defval: "",
      raw: true,
    });
    let headerIdx = -1;
    for (let i = 0; i < Math.min(aoa.length, 20); i++) {
      const cells = (aoa[i] ?? []).map(norm);
      if (cells.includes("IDPEL")) {
        headerIdx = i;
        break;
      }
    }
    if (headerIdx < 0) continue;
    const raw = (aoa[headerIdx] ?? []).map(norm).map((h) => ALIAS[h] ?? h);
    const rows: Record<string, unknown>[] = [];
    for (let i = headerIdx + 1; i < aoa.length; i++) {
      const line = aoa[i] ?? [];
      if (!line.some((c) => String(c ?? "").trim() !== "")) continue;
      const o: Record<string, unknown> = {};
      raw.forEach((h, j) => {
        if (h) o[h] = line[j];
      });
      rows.push(o);
    }
    if (rows.length === 0) continue;
    hasil.push({ sheet: name, headers: raw.filter(Boolean), rows });
  }
  return hasil;
}

/** BLTH terbanyak di dalam data (bukan tebakan) */
function dominantBlth(rows: Record<string, unknown>[]): string | null {
  const c = new Map<string, number>();
  for (const r of rows) {
    const v = String(r["BLTH"] ?? "").trim();
    if (/^\d{6}$/.test(v)) c.set(v, (c.get(v) ?? 0) + 1);
  }
  let best: string | null = null;
  let n = 0;
  for (const [k, v] of c) {
    if (v > n) {
      best = k;
      n = v;
    }
  }
  return n > 0 ? best : null;
}

/** gzip di browser (jika didukung) */
async function gzipU8(data: Uint8Array): Promise<Uint8Array | null> {
  if (typeof CompressionStream === "undefined") return null;
  try {
    const stream = new Blob([data])
      .stream()
      .pipeThrough(new CompressionStream("gzip"));
    const buf = await new Response(stream).arrayBuffer();
    return new Uint8Array(buf);
  } catch {
    return null;
  }
}

/** kirim satu bagian (XHR agar ada progress) */
function xhrSend(
  body: Uint8Array,
  headers: Record<string, string>,
  onProgress: (pct: number) => void
): Promise<{ status: number; text: string }> {
  return new Promise((resolve, reject) => {
    const xhr = new XMLHttpRequest();
    xhr.open("POST", "/api/upload-center");
    for (const [k, v] of Object.entries(headers)) xhr.setRequestHeader(k, v);
    xhr.upload.onprogress = (e) => {
      if (e.lengthComputable && e.total > 0) {
        onProgress(Math.min(100, Math.round((e.loaded / e.total) * 100)));
      }
    };
    xhr.onload = () => resolve({ status: xhr.status, text: xhr.responseText });
    xhr.onerror = () => reject(new Error("network"));
    xhr.send(body);
  });
}

/* ---------- angka berhitung naik ---------- */

function CountUp({ value, duration = 700 }: { value: number; duration?: number }) {
  const [display, setDisplay] = useState(0);
  useEffect(() => {
    let raf = 0;
    const t0 = performance.now();
    const step = (t: number) => {
      const p = Math.min(1, (t - t0) / duration);
      const eased = 1 - Math.pow(1 - p, 3);
      setDisplay(Math.round(value * eased));
      if (p < 1) raf = requestAnimationFrame(step);
    };
    raf = requestAnimationFrame(step);
    return () => cancelAnimationFrame(raf);
  }, [value, duration]);
  return <>{nf.format(display)}</>;
}

/* ---------- kartu statistik ringkas (minimalis) ---------- */

function StatChip({
  icon: Icon,
  label,
  value,
  accent,
}: {
  icon: React.ComponentType<{ className?: string }>;
  label: string;
  value: React.ReactNode;
  accent: string;
}) {
  return (
    <div className="flex items-center gap-3 rounded-2xl border border-slate-200/80 bg-white px-4 py-3 shadow-sm transition hover:-translate-y-0.5 hover:shadow-md">
      <span className={"flex h-8 w-8 shrink-0 items-center justify-center rounded-lg " + accent}>
        <Icon className="h-4 w-4" />
      </span>
      <div className="min-w-0">
        <p className="text-xl font-extrabold leading-none tracking-tight text-slate-900">{value}</p>
        <p className="mt-1 text-[10px] font-bold uppercase tracking-wide text-slate-400">{label}</p>
      </div>
    </div>
  );
}

/* ---------- pill status untuk ceklis ---------- */

function StatusPill({ v }: { v: string }) {
  if (!v) return <span className="text-slate-300">—</span>;
  const warna: Record<string, string> = {
    BENAR: "bg-emerald-100 text-emerald-700",
    TERBALIK: "bg-orange-100 text-orange-700",
    PD: "bg-sky-100 text-sky-700",
    GAMET: "bg-amber-100 text-amber-700",
    SALAH: "bg-red-100 text-red-700",
  };
  return (
    <span
      className={
        "rounded-md px-2 py-0.5 text-[10px] font-extrabold " +
        (warna[v] ?? "bg-slate-100 text-slate-600")
      }
    >
      {v}
    </span>
  );
}

/* ================= HALAMAN ================= */

export default function HomePage() {
  const months = useMemo(monthOptions, []);
  /* 3 bulan untuk PERBANDINGAN CEKLIS: lalu · ini · depan */
  const months3 = useMemo(monthOptions3, []);
  /* daftar unggah: 24 bulan ke belakang + BULAN DEPAN paling atas
     (agar DPM periode depan bisa diunggah manual bila perlu) */
  const monthsUp = useMemo(() => {
    const dp = months3[2];
    return dp && !months.some((m) => m.value === dp.value)
      ? [{ value: dp.value, label: `BULAN DEPAN — ${dp.label}` }, ...months]
      : months;
  }, [months, months3]);
  const [blth, setBlth] = useState<string>(months[0]?.value ?? "");
  const [file, setFile] = useState<File | null>(null);
  const [phase, setPhase] = useState<Phase>("idle");
  const [pct, setPct] = useState(0);
  const [upLabel, setUpLabel] = useState("");
  const [result, setResult] = useState<UploadResult | null>(null);
  const [durasi, setDurasi] = useState(0);
  const [dragging, setDragging] = useState(false);

  const [history, setHistory] = useState<HistoryRow[]>([]);
  const [loadingHistory, setLoadingHistory] = useState(false);
  const [dbError, setDbError] = useState<string | null>(null);
  const [now, setNow] = useState<Date | null>(null);

  /* ---- rekap sorek + jumlah baris DPM ---- */
  const [dpmBaris, setDpmBaris] = useState(0);
  const [sorekRekap, setSorekRekap] = useState<SorekRekap[]>([]);
  const [dpmRekap, setDpmRekap] = useState<SorekRekap[]>([]);

  /* ---- ceklis evaluasi (default: LALU = bulan lalu, INI = bulan ini) ---- */
  const [cekLalu, setCekLalu] = useState<string>(months3[0]?.value ?? "");
  const [cekIni, setCekIni] = useState<string>(months3[1]?.value ?? "");
  const [cekRows, setCekRows] = useState<CeklisRow[]>([]);
  const [cekRing, setCekRing] = useState({
    total: 0, benar: 0, terbalik: 0, pd: 0, gamet: 0,
    gametSalah: 0, vsIniSalah: 0, tanpaSorek: 0,
    fasa1: 0, fasa3: 0, wbp: 0, kvarh: 0, msg: 0,
  });
  const [cekSumber, setCekSumber] = useState<{
    dpmIni: number; dpmUnik: number; sorekLalu: number; dpmLalu: number; duplikat: number;
  } | null>(null);
  const [cekLoading, setCekLoading] = useState(false);
  const [cekError, setCekError] = useState<string | null>(null);
  const [cekDone, setCekDone] = useState(false);
  const [cekCari, setCekCari] = useState("");
  const [cekFilters, setCekFilters] = useState<CekStatusKey[]>([]);
  const [cekColF, setCekColF] = useState<Partial<Record<keyof CeklisRow, ColF>>>({});
  const [cekBukaCol, setCekBukaCol] = useState<keyof CeklisRow | null>(null);
  const [cekPanelPos, setCekPanelPos] = useState({ x: 0, y: 0 });
  const [cekCariCol, setCekCariCol] = useState("");
  const [cekSort, setCekSort] = useState<{ k: keyof CeklisRow; dir: "asc" | "desc" } | null>(null);
  const [cekMax, setCekMax] = useState(800);
  const sentinelRef = useRef<HTMLDivElement | null>(null);
  const tabelRef = useRef<HTMLDivElement | null>(null);

  /* ---- evaluasi billing 3 fasa (menu baru) + kode proses ---- */
  const [cekKode, setCekKode] = useState("SEMUA");
  const [c3fLalu, setC3fLalu] = useState<string>(months3[0]?.value ?? "");
  const [c3fIni, setC3fIni] = useState<string>(months3[1]?.value ?? months3[0]?.value ?? "");
  const [c3fKode, setC3fKode] = useState("SEMUA");
  const [c3fRows, setC3fRows] = useState<Cek3fRow[]>([]);
  const [c3fRing, setC3fRing] = useState({
    total: 0, lwbpTerbalik: 0, wbpTerbalik: 0, kvarhTerbalik: 0, lwbpVsWbpSalah: 0,
    buatBa: 0, rasio2: 0, fxSalah: 0, fxSalahAbaikan: 0, kenaikan50: 0,
    tanpaDataLalu: 0, tanpaTarifRp: 0, plts: 0, optemin: 0, idKvarh: 0,
  });
  const [c3fSumber, setC3fSumber] = useState<{
    dpmIni: number; dpmUnik: number; tigaFasa: number; sorekLalu: number;
    dpmLalu: number; duplikat: number; kode: string;
  } | null>(null);
  const [c3fLoading, setC3fLoading] = useState(false);
  const [c3fError, setC3fError] = useState<string | null>(null);
  const [c3fDone, setC3fDone] = useState(false);
  const [c3fCari, setC3fCari] = useState("");
  const [c3fFilters, setC3fFilters] = useState<Cek3fStatusKey[]>([]);
  const [c3fSort, setC3fSort] = useState<{ k: keyof Cek3fRow; dir: "asc" | "desc" } | null>(null);
  const [c3fMax, setC3fMax] = useState(400);
  const sentinel3fRef = useRef<HTMLDivElement | null>(null);
  const tabel3fRef = useRef<HTMLDivElement | null>(null);

  /* ---- ceklis unitup (di setiap evaluasi): centang per unitup, tersimpan lokal ---- */
  const [unitupCentang, setUnitupCentang] = useState<Record<string, boolean>>({});
  const [c3fUnitupF, setC3fUnitupF] = useState("");
  useEffect(() => {
    try {
      const v = localStorage.getItem("unitup-ceklis-v1");
      if (v) setUnitupCentang(JSON.parse(v) as Record<string, boolean>);
    } catch {
      /* data rusak — mulai kosong */
    }
  }, []);
  const toggleUnitup = useCallback((k: string) => {
    setUnitupCentang((p) => {
      const n: Record<string, boolean> = { ...p };
      if (n[k]) delete n[k];
      else n[k] = true;
      try {
        localStorage.setItem("unitup-ceklis-v1", JSON.stringify(n));
      } catch {
        /* penyimpanan penuh — abaikan */
      }
      return n;
    });
  }, []);
  const resetUnitup = useCallback((prefix: string) => {
    setUnitupCentang((p) => {
      let ada = false;
      for (const k of Object.keys(p)) if (k.startsWith(prefix + "|")) ada = true;
      if (!ada) return p;
      const n: Record<string, boolean> = {};
      for (const k of Object.keys(p)) if (!k.startsWith(prefix + "|")) n[k] = p[k];
      try {
        localStorage.setItem("unitup-ceklis-v1", JSON.stringify(n));
      } catch {
        /* abaikan */
      }
      return n;
    });
  }, []);

  /* ---- riwayat ringkas + hapus data ---- */
  const [riwayatBuka, setRiwayatBuka] = useState(false);
  const [hapusSibuk, setHapusSibuk] = useState(false);

  /* ---- menu utama + jenis unggah ---- */
  const [menu, setMenu] = useState<MenuKey>("ceklis");
  const [jenisPilih, setJenisPilih] = useState<JenisPilih>("otomatis");

  /* ---- pesan / message board ---- */
  const [pesanList, setPesanList] = useState<PesanItem[]>([]);
  const [pesanLoading, setPesanLoading] = useState(false);
  const [pesanError, setPesanError] = useState<string | null>(null);
  const [pesanNama, setPesanNama] = useState("");
  const [pesanUnit, setPesanUnit] = useState("UP3 BANYUWANGI");
  const [pesanKategori, setPesanKategori] = useState<string>("INFO");
  const [pesanIsi, setPesanIsi] = useState("");
  const [pesanPeriode, setPesanPeriode] = useState("");
  const [pesanKirim, setPesanKirim] = useState(false);
  const [pesanHapus, setPesanHapus] = useState<number | null>(null);

  /* ---- ambil data AP2T (userscript) ---- */
  const [ap2tSalin, setAp2tSalin] = useState(false);

  const salinSkripAp2t = useCallback(async () => {
    try {
      const res = await fetch("/ap2t-bulk-download.user.js");
      if (!res.ok) throw new Error("HTTP " + res.status);
      const teks = await res.text();
      await navigator.clipboard.writeText(teks);
      setAp2tSalin(true);
      toast.success("Kode userscript AP2T tersalin ke clipboard.");
      setTimeout(() => setAp2tSalin(false), 3000);
    } catch {
      window.open("/ap2t-bulk-download.user.js", "_blank");
    }
  }, []);

  /* ---- login new ap2t: bridge + ambil data langsung ---- */
  const [ebStat, setEbStat] = useState<{ versi: string; adaToken: boolean; exp: string | null } | null>(null);
  const [ebTabAda, setEbTabAda] = useState(false);
  const ebTabRef = useRef<Window | null>(null);
  const ebPend = useRef<Map<string, { resolve: (v: EbRes) => void; timer: ReturnType<typeof setTimeout> }>>(new Map());
  const ebStop = useRef(false);
  const [ebThblrek, setEbThblrek] = useState<string>(ebBulanAwal());
  const [ebUnitups, setEbUnitups] = useState<string[]>(["SEMUA"]);
  const [ebKlps, setEbKlps] = useState<string[]>(["SEMUA"]);
  const [ebTarifs, setEbTarifs] = useState<string[]>(["SEMUA"]);
  const [ebDayas, setEbDayas] = useState<string[]>(["SEMUA"]);
  const [ebPostings, setEbPostings] = useState<string[]>(["SEMUA"]);
  const [ebIdpel, setEbIdpel] = useState("");
  const [ebPar, setEbPar] = useState(6);
  /* filter kogol (kode golongan) — diterapkan pada data setelah diambil,
     dicocokkan HANYA ke kolom KOGOL (kolom BY data AP2T, nilai 0/1/2/3/4) */
  const [ebKogols, setEbKogols] = useState<string[]>(["SEMUA"]);
  /* sumber data: filter biasa / daftar banyak idpel */
  const [ebSumber, setEbSumber] = useState<"filter" | "idpel">("filter");
  const [ebIdpels, setEbIdpels] = useState("");
  const [ebRun, setEbRun] = useState(false);
  const [ebPct, setEbPct] = useState(0);
  const [ebTeks, setEbTeks] = useState("");
  const [ebLog, setEbLog] = useState<string[]>([]);
  const [ebDone, setEbDone] = useState<{ n: number; file: string | null; blth?: string; totRp?: number; totKwh?: number } | null>(null);
  /* tujuan hasil ambil data: langsung masuk database (default) / unduh Excel
     57 kolom / unduh Murni New AP2T (86 kolom) / unduh OLAP Lama DIL
     (89 kolom) */
  const [ebMode, setEbMode] = useState<"db" | "file" | "olap" | "olapLama">("db");

  /* daftar idpel hasil parsing textarea (unik, urut sesuai input) */
  const ebIdpelList = useMemo(() => {
    const seen = new Set<string>();
    const out: string[] = [];
    for (const m of String(ebIdpels).match(/\d{8,13}/g) ?? []) {
      if (!seen.has(m)) {
        seen.add(m);
        out.push(m);
      }
    }
    return out;
  }, [ebIdpels]);

  const ebLogPush = useCallback((s: string) => {
    setEbLog((old) => [...old.slice(-140), `[${new Date().toLocaleTimeString("id-ID")}] ${s}`]);
  }, []);

  const ebBukaTab = useCallback(() => {
    const w = window.open(AP2T_URL_CRM, "ap2tbridge");
    ebTabRef.current = w;
    setEbStat(null);
    setEbTabAda(!!w);
    if (!w) {
      toast.error("Popup diblokir browser — izinkan popup untuk situs ini, lalu klik lagi.");
    } else {
      toast.success("Tab AP2T terbuka. Login di tab itu (lakukan 1 pencarian bila titik masih merah).");
    }
  }, []);

  /* pesan masuk dari userscript di tab AP2T (EB-HELLO / EB-RES / EB-BYE) */
  useEffect(() => {
    const onMsg = (ev: MessageEvent) => {
      if (!AP2T_ORIGINS.includes(ev.origin)) return;
      const d = ev.data as Record<string, unknown> | null;
      if (!d || typeof d !== "object") return;
      const t = String(d.type ?? "");
      if (t === "EB-HELLO") {
        setEbStat({
          versi: String(d.versi ?? "?"),
          adaToken: !!d.adaToken,
          exp: d.tokenExp ? String(d.tokenExp) : null,
        });
      } else if (t === "EB-RES") {
        const id = String(d.id ?? "");
        const p = ebPend.current.get(id);
        if (p) {
          ebPend.current.delete(id);
          clearTimeout(p.timer);
          p.resolve(d as EbRes);
        }
      } else if (t === "EB-BYE") {
        setEbStat(null);
      }
    };
    window.addEventListener("message", onMsg);
    const iv = setInterval(() => {
      const t = ebTabRef.current;
      if (t && t.closed) {
        ebTabRef.current = null;
        setEbStat(null);
        setEbTabAda(false);
      }
    }, 1500);
    return () => {
      window.removeEventListener("message", onMsg);
      clearInterval(iv);
    };
  }, []);

  /* kirim perintah ke userscript di tab AP2T, tunggu balasan */
  const ebReq = useCallback(
    (cmd: "count" | "page", filter: Record<string, unknown>, page = 0, size = 1): Promise<EbRes> => {
      return new Promise((resolve) => {
        const tab = ebTabRef.current;
        const id = "r" + Math.random().toString(36).slice(2, 10);
        const timer = setTimeout(() => {
          ebPend.current.delete(id);
          resolve({ type: "EB-RES", id, ok: false, error: "TIMEOUT", pesan: "Tab AP2T tidak menjawab dalam 3 menit — periksa tab & userscript (v1.7+)." });
        }, 180000);
        ebPend.current.set(id, { resolve, timer });
        try {
          if (!tab || tab.closed) throw new Error("TABB");
          tab.postMessage({ type: "EB-REQ", id, cmd, filter, page, size }, AP2T_ORIGINS[0]);
        } catch {
          clearTimeout(timer);
          ebPend.current.delete(id);
          resolve({ type: "EB-RES", id, ok: false, error: "TAB_TUTUP", pesan: "Tab AP2T sudah ditutup — buka & login ulang." });
        }
      });
    },
    []
  );

  const ebFilterNow = useCallback(
    (unitup: string, tarif: string, daya: string, posting: string): Record<string, unknown> => ({
      thblrek: ebThblrek,
      unitupi: "51",
      unitap: "51BWG",
      unitup,
      tarif,
      daya,
      idpel: ebIdpel,
      postingbilling: posting,
      kdProsesKlp: ebKlps.includes("SEMUA") ? "SEMUA" : ebKlps.filter((k) => k !== "SEMUA").join(","),
    }),
    [ebThblrek, ebIdpel, ebKlps]
  );

  /* filter khusus mode daftar idpel: bulan + idpel saja — filter lain
     (tarif/daya/posting/klp) SEMUA supaya tiap idpel ditemukan apa adanya.
     unitup DIISI dari 5 digit awal idpel bila cocok unitup UP3 ini —
     unduhan per-unitup terbukti diterima API (seluruh unduhan userscript
     selalu per unitup); "SEMUA" (unitup kosong) dijaga sebagai cadangan
     karena kombinasi unitup kosong + idpel pernah gagal di lapangan */
  const ebFilterIdpel = useCallback(
    (idpel: string | number, unitup: string): Record<string, unknown> => ({
      thblrek: ebThblrek,
      unitupi: "51",
      unitap: "51BWG",
      unitup,
      tarif: "SEMUA",
      daya: "SEMUA",
      idpel,
      postingbilling: "SEMUA",
      kdProsesKlp: "SEMUA",
    }),
    [ebThblrek]
  );

  /* unitup dari 5 digit awal idpel (bila termasuk unitup UP3 ini) */
  const ebUnitupDariIdpel = useCallback(
    (idpel: string): string => {
      const p = String(idpel).slice(0, 5);
      return AP2T_UNITS.includes(p) ? p : "";
    },
    []
  );

  /* bentuk nilai idpel untuk kueri API: teks "516…" atau angka 516… —
     API AP2T bisa saja menuntut salah satu bentuk; mode daftar idpel
     menguji keduanya lalu mengunci bentuk yang berhasil */
  const ebIdpelIsi = useCallback((idpel: string, angka: boolean): string | number => {
    return angka && /^\d{1,15}$/.test(idpel) ? Number(idpel) : idpel;
  }, []);

  /* filter kogol pada baris mentah API — multi-pilih: kogol = kolom BY
     data AP2T, nilainya hanya 0/1/2/3/4 — dicocokkan HANYA ke kolom KOGOL
     (jangan dicampur kolom PEMDA) */
  const ebKogolCocok = useCallback((r: Record<string, unknown>): boolean => {
    if (!ebKogols.length || ebKogols.includes("SEMUA")) return true;
    return ebKogols.includes(String(r.kogol ?? "").trim());
  }, [ebKogols]);

  /* sebaran nilai kogol pada kumpulan baris — untuk log diagnostik, supaya
     langsung terlihat nilai kogol apa saja yang benar-benar ada di data
     (termasuk baris yang kogol-nya kosong) */
  const ebKogolSebaran = useCallback((rows: Record<string, unknown>[]): string => {
    const c = new Map<string, number>();
    let kosong = 0;
    rows.forEach((r) => {
      const v = String(r.kogol ?? "").trim();
      if (v === "") kosong++;
      else c.set(v, (c.get(v) ?? 0) + 1);
    });
    const bag = [...c.entries()].sort((a, b) => (a[0] < b[0] ? -1 : 1)).map(([k, n]) => `${k}=${nf.format(n)}`).join(" · ");
    return (bag || "tidak ada nilai kogol") + (kosong ? ` · (kosong)=${nf.format(kosong)}` : "");
  }, []);

  const ebUnitsTerpilih = useCallback(
    () => (ebUnitups.includes("SEMUA") ? [""] : ebUnitups.filter((u) => u !== "SEMUA")),
    [ebUnitups]
  );

  /* kombinasi kueri: unitup × tarif × daya × posting — API New AP2T menerima
     SATU nilai per kolom per permintaan, jadi multi-pilih dipecah per
     kombinasi lalu hasilnya digabung (SEMUA = 1 nilai) */
  const ebCombos = useCallback((): Array<{ unitup: string; tarif: string; daya: string; posting: string }> => {
    const units = ebUnitsTerpilih();
    const t = ebVals(ebTarifs);
    const d = ebVals(ebDayas);
    const p = ebVals(ebPostings);
    const out: Array<{ unitup: string; tarif: string; daya: string; posting: string }> = [];
    for (const u of units)
      for (const ta of t)
        for (const da of d)
          for (const po of p) out.push({ unitup: u, tarif: ta, daya: da, posting: po });
    return out;
  }, [ebUnitups, ebTarifs, ebDayas, ebPostings, ebUnitsTerpilih]);

  const ebCek = useCallback(async () => {
    const tab = ebTabRef.current;
    if (!tab || tab.closed) {
      toast.error("Buka & login AP2T dulu (tombol di atas).");
      return;
    }
    if (!ebStat?.adaToken) {
      toast.error("Token AP2T belum ada — login di tab AP2T, lakukan 1 pencarian bila perlu.");
      return;
    }
    /* mode daftar idpel: uji 5 idpel pertama satu per satu (unitup dari
       prefix idpel, cadangan unitup SEMUA) — bukan hitungan per unitup */
    if (ebSumber === "idpel") {
      if (!/^\d{6}$/.test(ebThblrek)) {
        toast.error("Isi bulan rekening (YYYYMM) dulu — mode daftar idpel mengambil satu bulan saja.");
        return;
      }
      const cek = ebIdpelList.slice(0, 5);
      if (!cek.length) {
        toast.error("Daftar idpel masih kosong — tempel minimal satu idpel.");
        return;
      }
      ebLogPush(`Cek ${cek.length} idpel pertama · thblrek ${ebThblrek}`);
      for (const ip of cek) {
        if (ebStop.current) return;
        const u0 = ebUnitupDariIdpel(ip);
        const r = await ebReq("page", ebFilterIdpel(ip, u0), 0, 20000);
        const hitung = (rows: Record<string, unknown>[] | undefined): Record<string, unknown>[] =>
          (rows ?? []).filter((row) => String(row.idpel ?? "").trim() === ip);
        if (!r.ok) {
          ebLogPush(`${ip}: GAGAL (${r.pesan || r.error || "?"}) — cek tab AP2T.`);
          continue;
        }
        const cocok = hitung(r.rows);
        if (cocok.length) {
          ebLogPush(`${ip}: ADA — ${cocok.length} baris (unitup ${u0 || "SEMUA"})`);
        } else {
          const r2 = u0 ? await ebReq("page", ebFilterIdpel(ip, ""), 0, 20000) : r;
          const cocok2 = r2.ok ? hitung(r2.rows) : [];
          ebLogPush(
            cocok2.length
              ? `${ip}: ADA — ${cocok2.length} baris (unitup SEMUA)`
              : `${ip}: TIDAK ditemukan di thblrek ${ebThblrek}`
          );
        }
      }
      return;
    }
    const combos = ebCombos();
    const klpTxt = ebKlps.includes("SEMUA") ? "SEMUA" : ebKlps.filter((k) => k !== "SEMUA").join("+");
    ebLogPush(
      `Cek jumlah — ${combos.length} kombinasi kueri · unitup [${ebUnitsTerpilih().map(ebULabel).join(", ")}] · klp ${klpTxt} · thblrek ${ebThblrek} · tarif ${ebVals(ebTarifs).join("+")} · daya ${ebVals(ebDayas).join("+")} · posting ${ebVals(ebPostings).join("+")}`
    );
    let totalSemua = 0;
    for (const q of combos) {
      if (ebStop.current) return;
      const label =
        `unitup ${ebULabel(q.unitup)}` +
        (q.tarif !== "SEMUA" ? ` · tarif ${q.tarif}` : "") +
        (q.daya !== "SEMUA" ? ` · daya ${q.daya}` : "") +
        (q.posting !== "SEMUA" ? ` · posting ${q.posting}` : "");
      const r = await ebReq("count", ebFilterNow(q.unitup, q.tarif, q.daya, q.posting), 0, 1);
      if (!r.ok) {
        ebLogPush(`GAGAL (${r.pesan || r.error || "?"}) — cek tab AP2T.`);
        return;
      }
      totalSemua += r.totalItems ?? 0;
      ebLogPush(`${label}: ${nf.format(r.totalItems ?? 0)} baris`);
      /* pratinjau kogol: kogol TIDAK bisa dikirim ke API (difilter di aplikasi
         setelah data diambil) — ambil 1 halaman contoh supaya langsung
         terlihat nilai kogol yang benar-benar ada di data unitup ini */
      if (!ebKogols.includes("SEMUA") && ebKogols.length && (r.totalItems ?? 0) > 0) {
        const s = await ebReq("page", ebFilterNow(q.unitup, q.tarif, q.daya, q.posting), 0, 1000);
        const sRows = s.ok ? s.rows ?? [] : [];
        if (sRows.length)
          ebLogPush(`   pratinjau kogol (${nf.format(sRows.length)} baris pertama): ${ebKogolSebaran(sRows)}`);
      }
    }
    ebLogPush(`TOTAL: ${nf.format(totalSemua)} baris (${combos.length} kueri di atas dijumlah)`);
    if (totalSemua === 0)
      ebLogPush(
        `TOTAL 0 — kemungkinan: (1) bulan rekening belum ada datanya (bulan DEPAN baru terisi menjelang akhir bulan — coba tombol ‹), (2) filter kode proses / tarif / daya / posting terlalu sempit, (3) unitup salah.`
      );
    if (!ebKogols.includes("SEMUA") && ebKogols.length)
      ebLogPush(
        `Catatan: kogol tidak bisa dikirim ke API — filter kogol ${ebKogols.join("/")} diterapkan SETELAH data diambil (lihat baris pratinjau di atas untuk nilai kogol yang ada di data).`
      );
  }, [ebStat, ebReq, ebCombos, ebUnitsTerpilih, ebKlps, ebThblrek, ebTarifs, ebDayas, ebPostings, ebKogols, ebKogolSebaran, ebLogPush, ebSumber, ebIdpelList, ebFilterIdpel, ebUnitupDariIdpel, ebFilterNow]);

  const ebAmbil = useCallback(async () => {
    if (ebRun) return;
    const tab = ebTabRef.current;
    if (!tab || tab.closed) {
      toast.error("Buka & login AP2T dulu (tombol di atas).");
      return;
    }
    if (!ebStat?.adaToken) {
      toast.error("Token AP2T belum ada — login di tab AP2T, lakukan 1 pencarian bila perlu.");
      return;
    }
    if (ebSumber === "idpel") {
      if (ebIdpelList.length === 0) {
        toast.error("Daftar idpel masih kosong — tempel minimal satu idpel (boleh dipisah baris / koma / spasi).");
        return;
      }
      if (!/^\d{6}$/.test(ebThblrek)) {
        toast.error("Isi bulan rekening (YYYYMM) dulu — mode daftar idpel mengambil satu bulan saja, tidak bisa \"semua bulan\".");
        return;
      }
      if (ebMode === "db") {
        toast.error("Mode MASUK DATABASE tidak tersedia untuk daftar idpel (datanya sebagian, akan menimpa data bulan itu). Pilih Unduh Murni / OLAP Lama / 57 kolom.");
        return;
      }
    }
    const units = ebUnitsTerpilih();
    const combos = ebCombos();
    const klpTxt = ebKlps.includes("SEMUA") ? "SEMUA" : ebKlps.filter((k) => k !== "SEMUA").join("+");
    setEbRun(true);
    setEbDone(null);
    setEbPct(0);
    setEbTeks("");
    ebStop.current = false;
    const t0 = Date.now();
    let all: Record<string, unknown>[] = [];
    const C = Math.max(1, Math.min(8, ebPar || 6));
    const kogolTxt = !ebKogols.length || ebKogols.includes("SEMUA") ? "" : ` · kogol ${ebKogols.join("/")} (diterapkan setelah diambil)`;
    const klpLine =
      ebSumber === "idpel"
        ? `daftar ${ebIdpelList.length} idpel · thblrek ${ebThblrek} · paralel ×${C}${kogolTxt}`
        : `${combos.length} kombinasi kueri · unitup [${units.map(ebULabel).join(", ")}] · klp ${klpTxt} · thblrek ${ebThblrek} · tarif ${ebVals(ebTarifs).join("+")} · daya ${ebVals(ebDayas).join("+")} · posting ${ebVals(ebPostings).join("+")} · paralel ×${C}${kogolTxt}`;
    try {
      ebLogPush("Mulai: " + klpLine);
      if (ebSumber === "idpel") {
        /* ---- MODE DAFTAR IDPEL: ambil satu-satu, paralel ----
           Tahap 0: bentuk kueri diuji dengan idpel PERTAMA (idpel teks /
           angka × unitup dari prefix idpel / SEMUA) lalu dikunci untuk
           seluruh daftar — API AP2T menerima kombinasi tertentu; unduhan
           userscript selalu per-unitup, jadi unitup prefix dicoba lebih
           dulu. Tahap 1: tiap idpel A=bentuk terkunci, B=unitup SEMUA,
           C=tipe idpel lain + SEMUA (bentuk dikunci ulang bila A error). */
        const daftar = ebIdpelList;
        let idx = 0;
        let selesai = 0;
        let gagal = 0;
        const ada = new Set<string>();
        const gagalList: string[] = [];
        let errTek: string | null = null;
        const cocokIdpel = (rows: Record<string, unknown>[] | undefined, idpel: string): Record<string, unknown>[] =>
          (rows ?? []).filter((row) => String(row.idpel ?? "").trim() === idpel);
        let bentuk = { angka: false, prefix: true };
        let adaResponsAneh = false;
        /* satu percobaan kueri — dipakai probe & worker; fatal = token/tab */
        const cobaKueri = async (
          idpel: string,
          unitup: string,
          angka: boolean
        ): Promise<{ fatal: boolean; ok: boolean; rows: Record<string, unknown>[]; err: string | null }> => {
          const r = await ebReq("page", ebFilterIdpel(ebIdpelIsi(idpel, angka), unitup), 0, 20000);
          if (!r.ok) {
            if (r.error === "TOKEN_EXPIRED" || r.error === "TOKEN_KOSONG" || r.error === "TAB_TUTUP") {
              if (!errTek) errTek = r.pesan || r.error || "permintaan gagal";
              return { fatal: true, ok: false, rows: [], err: errTek };
            }
            return { fatal: false, ok: false, rows: [], err: r.pesan || r.error || "gagal" };
          }
          if ((r.totalItems ?? 0) > 0 && !(r.rows ?? []).length && !adaResponsAneh) {
            adaResponsAneh = true;
            ebLogPush("Perhatian: API melaporkan ada data (totalItems > 0) tetapi 0 baris diterima — bentuk respons berubah? bila hasil kosong terus, laporkan hal ini.");
          }
          return { fatal: false, ok: true, rows: cocokIdpel(r.rows, idpel), err: null };
        };
        setEbTeks(`Menguji bentuk kueri dengan idpel pertama (${daftar[0]})…`);
        {
          const kandidat = [
            { angka: false, prefix: true, label: "idpel teks · unitup dari 5 digit awal idpel" },
            { angka: true, prefix: true, label: "idpel angka · unitup dari 5 digit awal idpel" },
            { angka: false, prefix: false, label: "idpel teks · unitup SEMUA" },
            { angka: true, prefix: false, label: "idpel angka · unitup SEMUA" },
          ];
          let errPertama: string | null = null;
          let pernahOk = false;
          let terkunci = false;
          for (const k of kandidat) {
            if (ebStop.current || errTek) break;
            const u = k.prefix ? ebUnitupDariIdpel(daftar[0]) : "";
            const h = await cobaKueri(daftar[0], u, k.angka);
            if (h.fatal) break;
            if (!h.ok) {
              if (!errPertama) errPertama = h.err;
              continue;
            }
            pernahOk = true;
            if (h.rows.length) {
              bentuk = { angka: k.angka, prefix: k.prefix };
              terkunci = true;
              ebLogPush(`Bentuk kueri COCOK: ${k.label} — dipakai untuk seluruh daftar.`);
              break;
            }
          }
          /* bila semua bentuk ditolak (mis. API menolak unitup kosong dan
             prefix idpel pertama tidak dikenal) — coba unitup dikenal */
          if (!terkunci && !pernahOk && !errTek && !ebStop.current) {
            for (const u of AP2T_UNITS) {
              const h = await cobaKueri(daftar[0], u, false);
              if (h.fatal) break;
              if (!h.ok) continue;
              pernahOk = true;
              if (h.rows.length) {
                bentuk = { angka: false, prefix: true };
                terkunci = true;
                ebLogPush(`Bentuk kueri COCOK: idpel teks · unitup ${u} (API menolak unitup kosong) — dipakai untuk seluruh daftar.`);
                break;
              }
            }
          }
          if (errPertama && !pernahOk && !errTek)
            throw new Error(
              `Semua bentuk kueri idpel ditolak API AP2T (${errPertama}) — pastikan tab AP2T terbuka & token hidup, lalu coba lagi.`
            );
          if (errPertama && pernahOk)
            ebLogPush(`Catatan: sebagian bentuk kueri ditolak (${errPertama}) — lanjut dengan bentuk terbaik.`);
          if (!terkunci && pernahOk)
            ebLogPush(`Idpel pertama (${daftar[0]}) belum ditemukan saat uji bentuk — daftar tetap diproses dengan bentuk standar.`);
        }
        const workers = Array.from({ length: C }, async () => {
          try {
            while (true) {
              if (ebStop.current || errTek) return;
              const i = idx++;
              if (i >= daftar.length) return;
              const ip = daftar[i];
              const u0 = bentuk.prefix ? ebUnitupDariIdpel(ip) : "";
              let rows: Record<string, unknown>[] = [];
              let err: string | null = null;
              /* A — bentuk terkunci (unitup prefix), lalu unitup SEMUA;
                 bila SEMUA menjawab OK tapi kosong → yakin tidak ada */
              let habisSemua = false;
              for (const u of u0 !== "" ? [u0, ""] : [""]) {
                if (ebStop.current || errTek) return;
                const h = await cobaKueri(ip, u, bentuk.angka);
                if (h.fatal) return;
                if (h.rows.length) {
                  rows = h.rows;
                  break;
                }
                if (h.err && !err) err = h.err;
                if (u === "" && h.ok) habisSemua = true;
              }
              /* B — SEMUA ditolak API: sapu unitup dikenal satu per satu
                 (prefix bisa ≠ unitup sebenarnya pada sebagian kecil idpel) */
              if (!rows.length && !habisSemua && !errTek && !ebStop.current) {
                for (const u of AP2T_UNITS) {
                  if (u === u0) continue;
                  if (ebStop.current || errTek) return;
                  const h = await cobaKueri(ip, u, bentuk.angka);
                  if (h.fatal) return;
                  if (h.rows.length) {
                    rows = h.rows;
                    break;
                  }
                  if (h.err && !err) err = h.err;
                }
              }
              /* C — tipe idpel lain + unitup SEMUA (upaya terakhir; bila
                 berhasil, bentuk dikunci ulang untuk idpel berikutnya) */
              if (!rows.length && !habisSemua && err && !errTek && !ebStop.current) {
                const h = await cobaKueri(ip, "", !bentuk.angka);
                if (!h.fatal && h.rows.length) {
                  rows = h.rows;
                  bentuk = { angka: !bentuk.angka, prefix: false };
                  ebLogPush(
                    `Bentuk kueri DIGANTI: idpel ${bentuk.angka ? "angka" : "teks"} · unitup SEMUA — dipakai untuk idpel berikutnya.`
                  );
                }
              }
              if (rows.length) {
                all.push(...rows);
                ada.add(ip);
              } else if (err) {
                gagal++;
                gagalList.push(ip);
              }
              selesai++;
              const frac = selesai / daftar.length;
              const secs = (Date.now() - t0) / 1000;
              const eta = frac > 0.01 ? Math.round((secs / frac) * (1 - frac)) : NaN;
              setEbPct(frac * 95);
              setEbTeks(
                `idpel ${selesai}/${daftar.length} · ${nf.format(all.length)} baris` +
                  (isFinite(eta) ? ` · sisa ±${eta >= 60 ? Math.round(eta / 60) + " mnt" : eta + " dtk"}` : "")
              );
            }
          } catch (e) {
            if (!errTek) errTek = String((e as Error)?.message || e);
          }
        });
        await Promise.all(workers);
        if (ebStop.current) throw new Error("DIHENTIKAN");
        if (errTek) throw new Error(errTek);
        const hilang = daftar.filter((d) => !ada.has(d) && gagalList.indexOf(d) === -1);
        ebLogPush(
          `Daftar idpel: ${ada.size}/${daftar.length} ditemukan · total ${nf.format(all.length)} baris` +
            (gagal ? ` · ${gagal} gagal teknis` : "")
        );
        if (gagalList.length)
          ebLogPush("Idpel gagal diambil: " + gagalList.slice(0, 25).join(", ") + (gagalList.length > 25 ? " …" : ""));
        if (hilang.length)
          ebLogPush("Tidak ditemukan (tidak billing / idpel salah): " + hilang.slice(0, 25).join(", ") + (hilang.length > 25 ? " …" : ""));
        if (all.length === 0)
          throw new Error(
            `0 baris — tidak ada satu pun idpel yang ditemukan (cek bulan thblrek ${ebThblrek || "(semua)"} dan daftar idpel).`
          );
      } else
      for (let i = 0; i < combos.length; i++) {
        const q = combos[i];
        const f = ebFilterNow(q.unitup, q.tarif, q.daya, q.posting);
        const label =
          `unitup ${ebULabel(q.unitup)}` +
          (q.tarif !== "SEMUA" ? ` · tarif ${q.tarif}` : "") +
          (q.daya !== "SEMUA" ? ` · daya ${q.daya}` : "") +
          (q.posting !== "SEMUA" ? ` · posting ${q.posting}` : "");
        setEbTeks(`${label} [${i + 1}/${combos.length}] — permintaan awal…`);
        const r0 = await ebReq("page", f, 0, 20000);
        if (!r0.ok) throw new Error(r0.pesan || r0.error || "Permintaan awal gagal");
        const total = r0.totalItems ?? 0;
        const rows0 = r0.rows ?? [];
        if (rows0.length >= total) {
          all.push(...rows0);
          ebLogPush(`${label}: ${nf.format(rows0.length)} baris dalam 1 permintaan ✔`);
        } else {
          const pageSize = Math.max(1, rows0.length);
          const totalPages = Math.max(1, Math.ceil(total / pageSize));
          if (rows0.length) all.push(...rows0);
          ebLogPush(`${label}: total ${nf.format(total)} baris — ${totalPages} halaman ukuran ${pageSize}, unduh paralel ×${C}`);
          let got = rows0.length ? 1 : 0;
          let idx = rows0.length ? 1 : 0;
          let err: string | null = null;
          const workers = Array.from({ length: C }, async () => {
            try {
              while (true) {
                if (ebStop.current || err) return;
                const p = idx++;
                if (p >= totalPages) return;
                const r = await ebReq("page", f, p, pageSize);
                if (!r.ok) {
                  if (!err) err = r.pesan || r.error || `hal ${p} gagal`;
                  return;
                }
                all.push(...(r.rows ?? []));
                got++;
                const frac = (i + got / totalPages) / combos.length;
                const secs = (Date.now() - t0) / 1000;
                const eta = frac > 0.01 ? Math.round((secs / frac) * (1 - frac)) : NaN;
                setEbPct(frac * (ebMode === "db" ? 80 : 100));
                setEbTeks(
                  `${label} [${i + 1}/${combos.length}] — hal ${got}/${totalPages} · ${nf.format(all.length)} baris` +
                    (isFinite(eta) ? ` · sisa ±${eta >= 60 ? Math.round(eta / 60) + " mnt" : eta + " dtk"}` : "")
                );
              }
            } catch (e) {
              if (!err) err = String((e as Error)?.message || e);
            }
          });
          await Promise.all(workers);
          if (ebStop.current) throw new Error("DIHENTIKAN");
          if (err) throw new Error(err);
        }
      }
      if (ebStop.current) throw new Error("DIHENTIKAN");
      if (all.length === 0)
        throw new Error(
          "0 baris ditemukan untuk filter ini — cek bulan rekening (field YYYYMM: bulan DEPAN biasanya belum ada datanya, coba tombol ‹) serta filter kode proses/tarif/daya/posting, lalu ulangi."
        );

      /* ---- FILTER KOGOL (client-side, multi-pilih): kolom BY data AP2T ---- */
      if (!ebKogols.includes("SEMUA") && ebKogols.length) {
        const adaKolom = all.some((r) => r.kogol !== undefined);
        if (adaKolom) {
          const n0 = all.length;
          const sebaran = ebKogolSebaran(all);
          ebLogPush(`Sebaran kogol di ${nf.format(n0)} baris terambil: ${sebaran}`);
          all = all.filter(ebKogolCocok);
          ebLogPush(`Filter kogol ${ebKogols.join("/")}: ${nf.format(all.length)} dari ${nf.format(n0)} baris (kolom KOGOL)`);
          if (all.length === 0)
            throw new Error(`0 baris setelah filter kogol ${ebKogols.join("/")} — sebaran kogol di data terambil: ${sebaran}. Coba nilai yang muncul di sebaran itu, atau SEMUA.`);
        } else {
          ebLogPush(`Perhatian: kolom KOGOL tidak ada di respons API — filter kogol dilewati (${nf.format(all.length)} baris tetap dipakai).`);
        }
      }

      /* susun baris API AP2T -> objek per kolom template (57 kolom) */
      const objRows: Record<string, unknown>[] = all.map((r) => {
        const arr = ap2tMapRow(r);
        const o: Record<string, unknown> = {};
        AP2T_COLS.forEach((h, j) => {
          o[h] = arr[j];
        });
        return o;
      });
      const blthPakai =
        dominantBlth(objRows) ?? (/^\d{6}$/.test(ebThblrek) ? ebThblrek : "");

      if (ebMode === "db") {
        /* ---- MODE DATABASE: kirim langsung ke /api/upload-center ---- */
        if (!blthPakai) {
          throw new Error("Bulan data (BLTH) tidak terbaca dari baris — isi kolom thblrek lalu ulangi.");
        }
        ebLogPush(
          `Menyimpan ke database: ${nf.format(objRows.length)} baris · BLTH ${blthPakai} (otomatis dari data) · jenis DPM periode INI`
        );
        const uploadGroup =
          typeof crypto !== "undefined" && "randomUUID" in crypto
            ? crypto.randomUUID()
            : `eb${Date.now().toString(36)}${Math.random().toString(36).slice(2, 10)}`;
        /* nama file STABIL per bulan → ambil ulang bulan sama mengganti data lama */
        const filename = `AP2T ${blthPakai} · Monitoring Billing Detil`;
        const CHUNK = typeof CompressionStream !== "undefined" ? 25000 : 6000;
        const nBagian = Math.max(1, Math.ceil(objRows.length / CHUNK));
        let terkirim = 0;
        for (let i = 0; i < nBagian; i++) {
          if (ebStop.current) throw new Error("DIHENTIKAN");
          const bagian = objRows.slice(i * CHUNK, (i + 1) * CHUNK);
          const payload = {
            blth: blthPakai,
            filename,
            sheet: "AP2T",
            headers: AP2T_COLS,
            rows: bagian,
            chunkIndex: i,
            totalChunks: nBagian,
            uploadGroup,
            jenisPaksa: "DPM",
          };
          const bytes = new TextEncoder().encode(JSON.stringify(payload));
          const gz = await gzipU8(bytes);
          setEbTeks(`Menyimpan ke database · bagian ${i + 1}/${nBagian} · ${nf.format(bagian.length)} baris`);
          const { status, text } = await xhrSend(
            gz ?? bytes,
            {
              "Content-Type": "application/octet-stream",
              "x-upl-chunk": "1",
              "x-upl-gz": gz ? "1" : "0",
            },
            () => {}
          );
          let json: { ok?: boolean; error?: string; rowCount?: number } = { ok: false };
          try {
            json = JSON.parse(text);
          } catch {
            /* pakai default */
          }
          if (status >= 200 && status < 300 && json.ok) {
            terkirim += json.rowCount ?? bagian.length;
          } else {
            throw new Error(json.error ?? `Bagian ${i + 1}/${nBagian} gagal disimpan (HTTP ${status}). Coba lagi.`);
          }
          setEbPct(80 + Math.round(((i + 1) / nBagian) * 20));
        }
        setEbDone({ n: terkirim, file: null, blth: blthPakai });
        setEbPct(100);
        setEbTeks(`SELESAI · ${nf.format(terkirim)} baris masuk DATABASE · BLTH ${blthPakai} · DPM periode INI`);
        const totTagihDb = all.reduce((s, r) => s + (ap2tNum(r.rptag) ?? 0), 0);
        ebLogPush(
          `TOTAL: ${nf.format(terkirim)} baris · Σ rptag Rp ${nf.format(totTagihDb)} (cek silang dengan New AP2T)`
        );
        ebLogPush(
          `SELESAI: ${nf.format(terkirim)} baris masuk database · BLTH ${blthPakai} · jenis DPM. Siap dipakai Ceklis Evaluasi (periode INI = ${blthPakai}).`
        );
        try {
          refreshHistory();
          refreshRows();
        } catch {
          /* riwayat dimuat ulang saat pindah menu */
        }
      } else if (ebMode === "file") {
        /* ---- MODE FILE: susun Excel 57 kolom seperti biasa ---- */
        setEbTeks(`Menyusun Excel (${nf.format(all.length)} baris)…`);
        ebLogPush(`Menyusun Excel (${nf.format(all.length)} baris)…`);
        const aoa: (string | number | null)[][] = [AP2T_COLS];
        for (const r of all) aoa.push(ap2tMapRow(r));
        const ws = XLSX.utils.aoa_to_sheet(aoa);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
        const nama =
          `billing-${ebThblrek || "data"}-` +
          (units.length === 1 && units[0] ? "unitup" + units[0] : "up3") +
          `-${all.length}baris.xlsx`;
        XLSX.writeFile(wb, nama);
        setEbDone({ n: all.length, file: nama });
        setEbPct(100);
        setEbTeks(`SELESAI · ${nf.format(all.length)} baris → ${nama}`);
        ebLogPush(`SELESAI: ${nf.format(all.length)} baris → ${nama}`);
      } else if (ebMode === "olapLama") {
        /* ---- MODE OLAP LAMA (DIL): Excel 89 kolom UPPERCASE — persis
           file acuan "DIL TNI POLRI DESEMBER 2026.xls" (unduhan OLAP
           lama): kolom, urutan, tipe sel & lebar kolom sama dengan acuan;
           RPPLN = RPPTL + RPMAT (dihitung); DLPD & DLPD_LM = dlpd AP2T;
           DLPD_FKM/KVARH/3BLN/JNSMUTASI/TGLBACA = teks aturan DLPD ---- */
        setEbTeks(`Menyusun Excel OLAP Lama (DIL) — 89 kolom (${nf.format(all.length)} baris)…`);
        ebLogPush(`Menyusun Excel OLAP Lama (DIL) — 89 kolom (${nf.format(all.length)} baris)…`);
        const aoa: (string | number | null)[][] = [OLAP_LAMA_COLS];
        all.forEach((r) => aoa.push(ap2tMapRowOLAPLama(r)));
        const ws = XLSX.utils.aoa_to_sheet(aoa);
        ws["!cols"] = OLAP_LAMA_COLS.map((c) => ({ wch: OLAP_LAMA_WCH[c] ?? 11 }));
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
        const blthLm = blthPakai || (/^\d{6}$/.test(ebThblrek) ? ebThblrek : "");
        const ksKogol = ebKogols.filter((k) => k !== "SEMUA");
        const nama =
          ebSumber === "idpel"
            ? `OLAP LAMA ${blthLm || "data"} ${ebIdpelList.length} idpel.xlsx`
            : `OLAP LAMA ${blthLm || "data"}${ksKogol.length ? ` KOGOL ${ksKogol.join("+")}` : ""}.xlsx`;
        XLSX.writeFile(wb, nama);
        const totTagih = all.reduce((s, r) => s + (ap2tNum(r.rptag) ?? 0), 0);
        const totKwh = all.reduce(
          (s, r) => s + (ap2tNum(r.kwhlwbp) ?? 0) + (ap2tNum(r.kwhwbp) ?? 0),
          0
        );
        setEbDone({ n: all.length, file: nama, totRp: totTagih, totKwh: totKwh });
        setEbPct(100);
        setEbTeks(`SELESAI · ${nf.format(all.length)} baris → ${nama}`);
        ebLogPush(
          `TOTAL: ${nf.format(all.length)} baris · Σ rptag Rp ${nf.format(totTagih)} · Σ pemakaian ${nf.format(totKwh)} kWh (cek silang dengan New AP2T)`
        );
        ebLogPush(`SELESAI: ${nf.format(all.length)} baris → ${nama} (OLAP Lama — 89 kolom persis file DIL acuan)`);
      } else {
        /* ---- MODE MURNI: Excel "Monitoring Billing Detail" 86 kolom —
           PERSIS unduhan New AP2T (file acuan user "kolom new ap2t.xlsx"):
           kolom No + thblrek + idpel + identitas + semua biaya RP… + stan
           LWBP/WBP/KVARH lengkap (+ _EXP) + pemkwh_real/kwhmin_emin_reg/
           pemkwh/jamnyala/pemkvarh + kogol (kolom BY)/subkogol/pemda +
           dlpd/alasan_koreksi/jamnyala600/jamnyala400/msg. Nilai MURNI apa
           adanya; sel angka diberi format #,##0 seperti file AP2T; daya
           s/d 30.000.000 VA (SEMUA) ---- */
        setEbTeks(`Menyusun Excel Murni New AP2T — 86 kolom (${nf.format(all.length)} baris)…`);
        ebLogPush(`Menyusun Excel Murni New AP2T — 86 kolom (${nf.format(all.length)} baris)…`);
        const aoa: (string | number | null)[][] = [OLAP_COLS];
        all.forEach((r, i) => aoa.push(ap2tMapRowOLAP(r, i + 1)));
        const ws = XLSX.utils.aoa_to_sheet(aoa);
        /* format angka #,##0 persis AP2T (kecuali kolom No) */
        Object.keys(ws).forEach((al) => {
          if (al[0] === "!") return;
          const sel = ws[al] as { v?: unknown; z?: string };
          const kol = al.replace(/[0-9]/g, "");
          if (kol !== "A" && typeof sel.v === "number") sel.z = "#,##0";
        });
        ws["!cols"] = OLAP_COLS.map((c) => ({ wch: OLAP_WCH[c] ?? 11 }));
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Monitoring Billing Detail");

        /* ---- TOTAL (rombak total): Σ kolom biaya & kWh — dipisah di sheet
           "TOTAL" supaya sheet data tetap MURNI persis AP2T (boleh
           diunggah ulang); angka yang sama juga ditampilkan di hasil & log
           untuk cek silang dengan New AP2T ---- */
        const totTagih = all.reduce((s, r) => s + (ap2tNum(r.rptag) ?? 0), 0);
        const totPtl = all.reduce((s, r) => s + (ap2tNum(r.rpptl) ?? 0), 0);
        const totKwh = all.reduce((s, r) => s + (ap2tNum(r.kwhlwbp) ?? 0) + (ap2tNum(r.kwhwbp) ?? 0), 0);
        const SUM_COLS = [
          "rpptl","rptb","rpppn","rpbpju","rpbptrafo","rpsewatrafo","rpsewakap",
          "rpangsa","rpangsb","rpangsc","rpmat","rptag","rpbk1","rpbk2","rpbk3",
          "rplwbp","rpwbp","rpblok3","rpkvarh","kwhlwbp","kwhwbp","blok3",
          "pemkwh_real","kwhmin_emin_reg","pemkwh","pemkvarh",
        ];
        const totAoa: (string | number)[][] = [["Kolom", "TOTAL"]];
        totAoa.push(["JUMLAH BARIS (pelanggan)", all.length]);
        for (const c of SUM_COLS) {
          let s = 0;
          for (const r of all) s += ap2tNum(r[c]) ?? 0;
          totAoa.push([c, s]);
        }
        const wsT = XLSX.utils.aoa_to_sheet(totAoa);
        Object.keys(wsT).forEach((al) => {
          if (al[0] === "!") return;
          const sel = wsT[al] as { v?: unknown; z?: string };
          if (typeof sel.v === "number") sel.z = "#,##0";
        });
        wsT["!cols"] = [{ wch: 24 }, { wch: 18 }];
        XLSX.utils.book_append_sheet(wb, wsT, "TOTAL");
        const nama =
          `Monitoring_Billing_Detail_${blthPakai || ebThblrek || "data"}` +
          (!ebKogols.includes("SEMUA") && ebKogols.length ? ` kogol ${ebKogols.join("+")}` : "") +
          (ebSumber === "idpel" ? ` ${ebIdpelList.length} idpel` : "") +
          ".xlsx";
        XLSX.writeFile(wb, nama);
        setEbDone({ n: all.length, file: nama, totRp: totTagih, totKwh: totKwh });
        setEbPct(100);
        setEbTeks(`SELESAI · ${nf.format(all.length)} baris → ${nama}`);
        ebLogPush(
          `TOTAL: ${nf.format(all.length)} baris · Σ rptag Rp ${nf.format(totTagih)} · Σ rpptl Rp ${nf.format(totPtl)} · Σ pemakaian ${nf.format(totKwh)} kWh (detail Σ per kolom ada di sheet "TOTAL")`
        );
        ebLogPush(`SELESAI: ${nf.format(all.length)} baris → ${nama} (Murni New AP2T 86 kolom persis file AP2T + sheet TOTAL)`);
      }
    } catch (e) {
      const msg = String((e as Error)?.message || e);
      if (msg === "DIHENTIKAN") {
        setEbTeks("Dihentikan — data belum disimpan.");
        ebLogPush("Dihentikan pengguna.");
      } else {
        setEbTeks("GAGAL: " + msg);
        ebLogPush("GAGAL: " + msg);
      }
    } finally {
      setEbRun(false);
    }
  }, [ebRun, ebStat, ebUnitsTerpilih, ebCombos, ebKlps, ebThblrek, ebTarifs, ebDayas, ebPostings, ebPar, ebReq, ebFilterNow, ebFilterIdpel, ebUnitupDariIdpel, ebIdpelIsi, ebKogolCocok, ebKogolSebaran, ebLogPush, ebMode, ebSumber, ebIdpelList, ebKogols]);

  const fileInputRef = useRef<HTMLInputElement>(null);

  /* jam hidup (WIB) */
  useEffect(() => {
    setNow(new Date());
    const id = setInterval(() => setNow(new Date()), 1000);
    return () => clearInterval(id);
  }, []);

  /* ambil riwayat */
  const refreshHistory = useCallback(async () => {
    setLoadingHistory(true);
    try {
      const res = await fetch("/api/upload-center", { cache: "no-store" });
      const json = (await res.json()) as { ok?: boolean; data?: HistoryRow[]; error?: string };
      if (json.ok === false && json.error) setDbError(json.error);
      else setDbError(null);
      setHistory(json.data ?? []);
    } catch {
      setDbError("Tidak dapat menghubungi server saat memuat riwayat.");
    } finally {
      setLoadingHistory(false);
    }
  }, []);

  useEffect(() => {
    refreshHistory();
  }, [refreshHistory]);

  /* ambil rekap sorek + jumlah baris DPM */
  const refreshRows = useCallback(async () => {
    try {
      const res = await fetch("/api/upload-rows", { cache: "no-store" });
      const json = (await res.json()) as {
        ok?: boolean;
        rows?: { blth: string; idpel: string }[];
        sorekRekap?: SorekRekap[];
        dpmRekap?: SorekRekap[];
      };
      setDpmBaris((json.rows ?? []).length);
      setSorekRekap(json.sorekRekap ?? []);
      setDpmRekap(json.dpmRekap ?? []);
    } catch {
      /* biarkan rekap kosong */
    }
  }, []);

  useEffect(() => {
    refreshRows();
  }, [refreshRows]);

  /* ambil daftar pesan (menu Pesan) */
  const refreshPesan = useCallback(async () => {
    setPesanLoading(true);
    try {
      const res = await fetch("/api/pesan", { cache: "no-store" });
      const json = (await res.json()) as {
        ok?: boolean;
        data?: PesanItem[];
        error?: string;
      };
      if (json.ok === false && json.error) setPesanError(json.error);
      else setPesanError(null);
      setPesanList(json.data ?? []);
    } catch {
      setPesanError("Tidak dapat menghubungi server saat memuat pesan.");
    } finally {
      setPesanLoading(false);
    }
  }, []);

  useEffect(() => {
    refreshPesan();
  }, [refreshPesan]);

  /* ingat nama pengirim pesan terakhir */
  useEffect(() => {
    try {
      const v = localStorage.getItem("pesan-nama");
      if (v) setPesanNama(v);
    } catch {
      /* abaikan */
    }
  }, []);

  /* kirim pesan baru */
  async function kirimPesan() {
    if (pesanKirim) return;
    if (pesanNama.trim().length < 2) {
      toast.error("Nama pengirim minimal 2 huruf.");
      return;
    }
    if (pesanIsi.trim().length < 2) {
      toast.error("Isi pesan masih kosong.");
      return;
    }
    setPesanKirim(true);
    try {
      const res = await fetch("/api/pesan", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          nama: pesanNama,
          unit: pesanUnit,
          kategori: pesanKategori,
          isi: pesanIsi,
          periode: pesanPeriode,
        }),
      });
      const json = (await res.json()) as { ok?: boolean; error?: string };
      if (!json.ok) throw new Error(json.error ?? "Gagal mengirim pesan.");
      setPesanIsi("");
      try {
        localStorage.setItem("pesan-nama", pesanNama);
      } catch {
        /* abaikan */
      }
      toast.success("Pesan terkirim");
      await refreshPesan();
    } catch (e) {
      toast.error("Gagal mengirim pesan", {
        description: e instanceof Error ? e.message.slice(0, 160) : "",
      });
    } finally {
      setPesanKirim(false);
    }
  }

  /* hapus satu pesan */
  async function hapusPesan(id: number) {
    if (pesanHapus !== null) return;
    if (!confirm("Hapus pesan ini?")) return;
    setPesanHapus(id);
    try {
      const res = await fetch(`/api/pesan?id=${id}`, { method: "DELETE" });
      const json = (await res.json()) as { ok?: boolean; error?: string };
      if (!json.ok) throw new Error(json.error ?? "Gagal menghapus pesan.");
      toast.success("Pesan dihapus");
      await refreshPesan();
    } catch (e) {
      toast.error("Gagal menghapus pesan", {
        description: e instanceof Error ? e.message.slice(0, 140) : "",
      });
    } finally {
      setPesanHapus(null);
    }
  }

  const siap = blth !== "";
  const locked = phase === "uploading";

  function pickFile(f: File | null) {
    setFile(f);
    setPhase("idle");
    setResult(null);
    setPct(0);
  }

  /* ================= UPLOAD MULTI-SHEET ================= */

  async function doUpload() {
    if (!siap || !file || locked) return;
    setPhase("uploading");
    setPct(0);
    setResult(null);
    setUpLabel("Membaca file Excel…");
    const t0 = performance.now();
    try {
      const sheets = await parseExcelSheets(file);

      /* jenis tiap sheet: pilihan manual menimpa deteksi otomatis —
         file OLAP Monitoring Billing Detail memuat JAMNYALA+PEMKWH
         sehingga otomatis terdeteksi SOREK; bila file itu dipakai
         sebagai DPM periode INI, pengguna memilih "DPM" */
      const jenisSheet = (s: ParsedSheet): string =>
        jenisPilih === "otomatis" ? deteksiJenis(s.headers) : jenisPilih;

      /* validasi per sheet: jenis harus dikenali */
      const valid: ParsedSheet[] = [];
      const ditolak: string[] = [];
      for (const s of sheets) {
        if (jenisSheet(s)) valid.push(s);
        else ditolak.push(s.sheet);
      }
      if (valid.length === 0) {
        throw new Error(
          "Tidak ada sheet data Sorek/DPM yang dikenali." +
            (ditolak.length ? ` Sheet dilewati: ${ditolak.join(", ")}.` : "")
        );
      }

      /* hitung bagian total untuk progres */
      const CHUNK = typeof CompressionStream !== "undefined" ? 25000 : 6000;
      const plan: Array<{ s: ParsedSheet; jenis: string; blthSheet: string; nBagian: number }> = [];
      for (const s of valid) {
        const jenis = jenisSheet(s);
        const blthSheet = dominantBlth(s.rows) ?? blth;
        const nBagian = Math.max(1, Math.ceil(s.rows.length / CHUNK));
        plan.push({ s, jenis, blthSheet, nBagian });
      }
      const totalBagian = plan.reduce((a, p) => a + p.nBagian, 0);

      const hasilSheets: SheetResult[] = [];
      let bagianKe = 0;
      let terkirimTotal = 0;

      for (let si = 0; si < plan.length; si++) {
        const { s, jenis, blthSheet, nBagian } = plan[si];
        const uploadGroup =
          (typeof crypto !== "undefined" && "randomUUID" in crypto
            ? crypto.randomUUID()
            : `up${Date.now().toString(36)}${Math.random().toString(36).slice(2, 10)}`) +
          "-s" +
          si;
        const filenameLabel = `${file.name} · ${s.sheet}`;

        /* peringatan kualitas data (tidak menggagalkan) */
        const issues: string[] = [];
        if (blthSheet !== blth) {
          issues.push(`BLTH dipakai dari isi data: ${blthSheet} (pilihan Anda: ${blth}).`);
        }
        const kosong = s.rows.filter(
          (r) => String(r["IDPEL"] ?? "").trim() === ""
        ).length;
        if (kosong > 0) issues.push(`${kosong} baris tidak berisi IDPEL.`);
        const seen = new Set<string>();
        let dup = 0;
        for (const r of s.rows) {
          const v = String(r["IDPEL"] ?? "").trim();
          if (v && seen.has(v)) dup += 1;
          else if (v) seen.add(v);
        }
        if (dup > 0) issues.push(`${dup} baris IDPEL duplikat — satu saja dipakai.`);

        /* catatan format OLAP Monitoring Billing Detail (86 kolom,
           semua stan LWBP/WBP/KVARH) */
        const setH = new Set(s.headers.map(norm));
        if (setH.has("JAMNYALA") && setH.has("SAHKVARH")) {
          issues.push(
            `Format OLAP Monitoring Billing Detail — semua stan LWBP/WBP/KVARH tersimpan (jenis ${jenis})` +
              (jenis === "SOREK"
                ? ". Untuk memakainya sebagai DPM periode INI, unggah ulang dengan jenis \u201CDPM \u2014 periode INI\u201D."
                : ".")
          );
        }

        let terkirim = 0;
        for (let i = 0; i < nBagian; i++) {
          const bagian = s.rows.slice(i * CHUNK, (i + 1) * CHUNK);
          const payload = {
            blth: blthSheet,
            filename: filenameLabel,
            baseFilename: file.name,
            sheet: s.sheet,
            headers: s.headers,
            rows: bagian,
            chunkIndex: i,
            totalChunks: nBagian,
            uploadGroup,
            jenisPaksa: jenisPilih === "otomatis" ? undefined : jenisPilih,
          };
          const bytes = new TextEncoder().encode(JSON.stringify(payload));
          const gz = await gzipU8(bytes);
          setUpLabel(
            `Sheet ${si + 1}/${plan.length} · bagian ${i + 1}/${nBagian} · ${nf.format(
              bagian.length
            )} baris`
          );
          const { status, text } = await xhrSend(
            gz ?? bytes,
            {
              "Content-Type": "application/octet-stream",
              "x-upl-chunk": "1",
              "x-upl-gz": gz ? "1" : "0",
            },
            (p) => {
              const global = bagianKe + (i + p / 100) / nBagian;
              setPct(Math.min(99, Math.round((global / totalBagian) * 100)));
            }
          );
          let json: { ok?: boolean; error?: string; rowCount?: number } = { ok: false };
          try {
            json = JSON.parse(text);
          } catch {
            /* pakai default */
          }
          if (status >= 200 && status < 300 && json.ok) {
            terkirim += json.rowCount ?? bagian.length;
          } else {
            throw new Error(
              json.error ??
                `Bagian ${i + 1}/${nBagian} sheet ${s.sheet} gagal dikirim (HTTP ${status}). Coba lagi.`
            );
          }
        }
        bagianKe += nBagian;
        terkirimTotal += terkirim;
        hasilSheets.push({
          sheet: s.sheet,
          jenis,
          blth: blthSheet,
          rowCount: terkirim,
          issues,
          preview: s.rows.slice(0, 6),
        });
      }

      const ms = performance.now() - t0;
      setPct(100);
      setDurasi(ms);
      setPhase("done");
      setResult({ ok: true, sheets: hasilSheets });
      toast.success(
        `Upload selesai — ${nf.format(terkirimTotal)} baris · ${(ms / 1000).toFixed(1)} detik`
      );
      refreshHistory();
      refreshRows();
    } catch (e) {
      setPhase("error");
      const msg =
        e instanceof Error && e.message === "network"
          ? "Gagal menghubungi server. Periksa koneksi internet lalu coba lagi."
          : e instanceof Error
          ? e.message
          : "Upload gagal.";
      setResult({ ok: false, error: msg });
      toast.error("Upload gagal", { description: msg.slice(0, 140) });
    }
  }

  /* ---------- ceklis evaluasi ---------- */

  async function susunCeklis() {
    if (cekLalu === cekIni || cekLoading) return;
    setCekLoading(true);
    setCekError(null);
    try {
      const res = await fetch(`/api/ceklis?lalu=${cekLalu}&ini=${cekIni}${cekKode !== "SEMUA" ? `&kode=${encodeURIComponent(cekKode)}` : ""}`, {
        cache: "no-store",
      });
      const json = (await res.json()) as {
        ok?: boolean;
        rows?: CeklisRow[];
        ringkasan?: typeof cekRing;
        sumber?: { dpmIni: number; dpmUnik: number; sorekLalu: number; dpmLalu?: number; duplikat?: number; kode?: string };
        error?: string;
      };
      if (json.ok === false) {
        setCekError(json.error ?? "Gagal menyusun ceklis.");
        setCekRows([]);
        setCekDone(false);
        toast.error("Ceklis gagal disusun", { description: json.error ?? "" });
      } else {
        setCekRows(json.rows ?? []);
        setCekRing(
          json.ringkasan ?? {
            total: (json.rows ?? []).length, benar: 0, terbalik: 0, pd: 0,
            gamet: 0, gametSalah: 0, vsIniSalah: 0, tanpaSorek: 0,
            fasa1: 0, fasa3: 0, wbp: 0, kvarh: 0, msg: 0,
          }
        );
        const s = json.sumber ?? null;
        setCekSumber(
          s
            ? {
                dpmIni: s.dpmIni,
                dpmUnik: s.dpmUnik,
                sorekLalu: s.sorekLalu,
                dpmLalu: s.dpmLalu ?? 0,
                duplikat: s.duplikat ?? s.dpmIni - s.dpmUnik,
              }
            : null
        );
        setCekFilters([]);
        setCekColF({});
        setCekCari("");
        setCekBukaCol(null);
        setCekSort(null);
        setCekDone(true);
        toast.success(
          `Ceklis tersusun — ${nf.format(json.rows?.length ?? 0)} baris dievaluasi`
        );
      }
    } catch {
      setCekError("Tidak dapat menghubungi server saat menyusun ceklis.");
      setCekDone(false);
    } finally {
      setCekLoading(false);
    }
  }

  /* ---------- klik angka ringkasan → tampilkan detail ---------- */

  function klikRing(f: CekStatusKey) {
    const next = cekFilters.includes(f)
      ? cekFilters.filter((x) => x !== f)
      : [...cekFilters, f];
    setCekFilters(next);
    requestAnimationFrame(() => {
      tabelRef.current?.scrollIntoView({ behavior: "smooth", block: "nearest" });
    });
  }

  function resetStatus() {
    setCekFilters([]);
    requestAnimationFrame(() => {
      tabelRef.current?.scrollIntoView({ behavior: "smooth", block: "nearest" });
    });
  }

  /* ---------- filter kolom ---------- */

  function toggleCekNilai(k: keyof CeklisRow, v: string) {
    setCekColF((p) => {
      const cur = p[k] ?? kosongColF();
      const vals = cur.vals.includes(v)
        ? cur.vals.filter((x) => x !== v)
        : [...cur.vals, v];
      const q: Partial<Record<keyof CeklisRow, ColF>> = { ...p };
      const baru: ColF = { ...cur, vals };
      if (colFKosong(baru)) delete q[k];
      else q[k] = baru;
      return q;
    });
  }

  function setRange(k: keyof CeklisRow, field: "min" | "max", v: string) {
    setCekColF((p) => {
      const cur = p[k] ?? kosongColF();
      const baru: ColF = { ...cur, [field]: v.replace(/[^\d.\-]/g, "") };
      const q: Partial<Record<keyof CeklisRow, ColF>> = { ...p };
      if (colFKosong(baru)) delete q[k];
      else q[k] = baru;
      return q;
    });
  }

  /* SELISIH SELAIN 0 (GAP ≠ 0) */
  function toggleNe0(k: keyof CeklisRow) {
    setCekColF((p) => {
      const cur = p[k] ?? kosongColF();
      const baru: ColF = { ...cur, ne0: !cur.ne0 };
      const q: Partial<Record<keyof CeklisRow, ColF>> = { ...p };
      if (colFKosong(baru)) delete q[k];
      else q[k] = baru;
      return q;
    });
  }

  /* urutan A-Z / Z-A: klik judul = berputar naik→turun→mati */
  function putarSort(k: keyof CeklisRow) {
    setCekSort((s) =>
      s && s.k === k ? (s.dir === "asc" ? { k, dir: "desc" } : null) : { k, dir: "asc" }
    );
  }

  function aturSortPanel(k: keyof CeklisRow, dir: "asc" | "desc") {
    setCekSort((s) => (s && s.k === k && s.dir === dir ? null : { k, dir }));
  }

  function toggleKosong(k: keyof CeklisRow) {
    setCekColF((p) => {
      const cur = p[k] ?? kosongColF();
      const baru: ColF = { ...cur, kosong: !cur.kosong };
      const q: Partial<Record<keyof CeklisRow, ColF>> = { ...p };
      if (colFKosong(baru)) delete q[k];
      else q[k] = baru;
      return q;
    });
  }

  function hapusCekCol(k: keyof CeklisRow) {
    setCekColF((p) => {
      const q: Partial<Record<keyof CeklisRow, ColF>> = { ...p };
      delete q[k];
      return q;
    });
  }

  function resetCekFilter() {
    setCekFilters([]);
    setCekColF({});
    setCekCari("");
    setCekBukaCol(null);
    setCekSort(null);
  }

  function bukaCekPanel(k: keyof CeklisRow, e: React.MouseEvent<HTMLButtonElement>) {
    const rect = e.currentTarget.getBoundingClientRect();
    const x = Math.max(8, Math.min(rect.left, window.innerWidth - 268));
    let y = rect.bottom + 6;
    if (y + 400 > window.innerHeight) y = Math.max(8, rect.top - 406);
    setCekPanelPos({ x, y });
    setCekCariCol("");
    setCekBukaCol(k);
  }

  /* ---------- hapus data (riwayat) ---------- */

  function resetCeklis() {
    setCekRows([]);
    setCekRing({
      total: 0, benar: 0, terbalik: 0, pd: 0, gamet: 0,
      gametSalah: 0, vsIniSalah: 0, tanpaSorek: 0,
      fasa1: 0, fasa3: 0, wbp: 0, kvarh: 0, msg: 0,
    });
    setCekSumber(null);
    setCekDone(false);
    setCekFilters([]);
    setCekColF({});
    setCekCari("");
    setCekSort(null);
  }

  async function hapusData(key: string, label: string) {
    if (hapusSibuk) return;
    if (!confirm(`HAPUS DATA "${label}"? Data tidak dapat dikembalikan.`)) return;
    setHapusSibuk(true);
    try {
      const url = key.startsWith("id-")
        ? `/api/upload-center?id=${key.slice(3)}`
        : `/api/upload-center?group=${encodeURIComponent(key)}`;
      const res = await fetch(url, { method: "DELETE" });
      const json = (await res.json()) as { ok?: boolean; error?: string };
      if (!json.ok) throw new Error(json.error ?? "Gagal menghapus data.");
      toast.success("Data dihapus");
      resetCeklis();
      await Promise.all([refreshHistory(), refreshRows()]);
    } catch (e) {
      toast.error("Gagal menghapus", {
        description: e instanceof Error ? e.message.slice(0, 140) : "",
      });
    } finally {
      setHapusSibuk(false);
    }
  }

  async function hapusSemuaData() {
    if (hapusSibuk) return;
    if (!confirm("HAPUS SEMUA DATA UPLOAD (SOREK + DPM)? Seluruh riwayat dan rekap akan hilang.")) return;
    setHapusSibuk(true);
    try {
      const res = await fetch("/api/upload-center?semua=1", { method: "DELETE" });
      const json = (await res.json()) as { ok?: boolean; error?: string };
      if (!json.ok) throw new Error(json.error ?? "Gagal menghapus data.");
      toast.success("Semua data dihapus");
      resetCeklis();
      await Promise.all([refreshHistory(), refreshRows()]);
    } catch (e) {
      toast.error("Gagal menghapus", {
        description: e instanceof Error ? e.message.slice(0, 140) : "",
      });
    } finally {
      setHapusSibuk(false);
    }
  }

  /* ---------- ceklis: turunan data ---------- */

  /* ---------- SISA DATA: baris yang lolos SEMUA filter + pencarian KECUALI
     filter kolom yang sedang dibuka. Angka di panel filter berbasis
     SISA DATA, bukan hitungan seluruh data ---------- */

  const cekSisa = useMemo(() => {
    if (!cekBukaCol) return { baris: [] as CeklisRow[] };
    const tanpaKolom: Partial<Record<keyof CeklisRow, ColF>> = { ...cekColF };
    delete tanpaKolom[cekBukaCol];
    const q = cekCari.trim().toLowerCase();
    const baris = cekRows.filter((r) => {
      if (cekFilters.length > 0 && !cekFilters.some((f) => cekCocokStatus(r, f)))
        return false;
      if (!cocokKolom(r, tanpaKolom)) return false;
      if (!q) return true;
      return (
        r.idpel.toLowerCase().includes(q) ||
        r.nama.toLowerCase().includes(q) ||
        r.unitup.toLowerCase().includes(q)
      );
    });
    return { baris };
  }, [cekBukaCol, cekRows, cekColF, cekCari, cekFilters]);

  /* hitungan nilai unik kolom yang dibuka — dari SISA DATA */
  const cekUnik = useMemo(() => {
    const out: Partial<Record<keyof CeklisRow, { v: string; n: number }[]>> = {};
    if (!cekBukaCol) return out;
    const def = CEK_TABLE.find((c) => c.k === cekBukaCol);
    if (!def || def.f !== "vals") return out;
    const hitung = new Map<string, number>();
    for (const r of cekSisa.baris) {
      const v = String(r[cekBukaCol] ?? "");
      hitung.set(v, (hitung.get(v) ?? 0) + 1);
    }
    const arr = Array.from(hitung.entries()).map(([v, n]) => ({ v, n }));
    arr.sort((a, b) => a.v.localeCompare(b.v, "id"));
    out[cekBukaCol] = arr;
    return out;
  }, [cekBukaCol, cekSisa]);

  const cekTampil = useMemo(() => {
    const q = cekCari.trim().toLowerCase();
    const hasil = cekRows.filter((r) => {
      if (cekFilters.length > 0 && !cekFilters.some((f) => cekCocokStatus(r, f)))
        return false;
      if (!cocokKolom(r, cekColF)) return false;
      if (!q) return true;
      return (
        r.idpel.toLowerCase().includes(q) ||
        r.nama.toLowerCase().includes(q) ||
        r.unitup.toLowerCase().includes(q)
      );
    });
    if (cekSort) {
      const { k, dir } = cekSort;
      hasil.sort((a, b) => nilaiBanding(a, b, k, dir));
    }
    return hasil;
  }, [cekRows, cekFilters, cekColF, cekCari, cekSort]);

  /* hitungan menu NAIK / TURUN 500 KWH (GAP ≥ +500 / ≤ −500) */
  const cekEkstra = useMemo(
    () => ({
      naik500: cekRows.filter((r) => r.gap >= 500).length,
      turun500: cekRows.filter((r) => r.gap <= -500).length,
    }),
    [cekRows]
  );

  /* hitungan logika DLPD — tampil DIATAS (chip) + warna baris */
  const cekDlpd = useMemo(
    () => ({
      pecahanLm: cekRows.filter((r) => dlpdPecahanLm(r)).length,
      selainPd: cekRows.filter(
        (r) => dlpdPecahan(r) && r.cekStan === "BENAR" && r.cekPecahan !== "PD"
      ).length,
      selainGamet: cekRows.filter(
        (r) => dlpdPecahan(r) && r.cekStan === "TERBALIK" && r.cekPecahan !== "GAMET"
      ).length,
      mundur: cekRows.filter((r) => dlpdMundur(r)).length,
    }),
    [cekRows]
  );

  const cekListPanel = useMemo(() => {
    if (!cekBukaCol) return [];
    const arr = cekUnik[cekBukaCol] ?? [];
    const q = cekCariCol.trim().toLowerCase();
    const hasil = q ? arr.filter((x) => x.v.toLowerCase().includes(q)) : arr;
    return hasil.slice(0, 400);
  }, [cekBukaCol, cekUnik, cekCariCol]);

  /* reset jumlah tampil saat data / filter / urutan berubah */
  useEffect(() => {
    setCekMax(800);
  }, [cekRows, cekFilters, cekColF, cekCari, cekSort]);

  /* muat semua baris secara otomatis saat digulir */
  useEffect(() => {
    const el = sentinelRef.current;
    if (!el) return;
    if (cekMax >= cekTampil.length) return;
    const io = new IntersectionObserver(
      (entries) => {
        if (entries[0]?.isIntersecting) {
          setCekMax((m) => Math.min(m + 800, cekTampil.length));
        }
      },
      { rootMargin: "800px" }
    );
    io.observe(el);
    return () => io.disconnect();
  }, [cekMax, cekTampil.length, cekDone]);

  function cekCell(v: unknown, t: CekColDef["t"]) {
    if (t === "num") {
      const n = v as number | null;
      if (n === null || n === undefined) return <span className="text-slate-300">—</span>;
      return (
        <span
          className={
            "tabular-nums " + (n < 0 ? "font-bold text-red-600" : "text-slate-700")
          }
        >
          {nf.format(n)}
        </span>
      );
    }
    if (t === "pct") {
      const n = v as number | null;
      if (n === null || n === undefined) return <span className="text-slate-300">—</span>;
      return (
        <span className={"tabular-nums " + (n < 0 ? "font-bold text-red-600" : "text-slate-700")}>
          {n.toLocaleString("id-ID", { maximumFractionDigits: 2 })}%
        </span>
      );
    }
    if (t === "status") return <StatusPill v={String(v ?? "")} />;
    const s = String(v ?? "");
    return <span className="block truncate text-slate-600">{s || "—"}</span>;
  }

  function eksporCeklisCsv() {
    const esc = (s: unknown) => `"${String(s ?? "").replace(/"/g, '""')}"`;
    const lines = [CEK_TABLE.map((c) => c.label).join(";")];
    for (const r of cekTampil) {
      lines.push(
        CEK_TABLE.map((c) => {
          const v = r[c.k];
          if (c.t === "pct") return esc((v as number).toFixed(4) + "%");
          return esc(v ?? "");
        }).join(";")
      );
    }
    const blob = new Blob(["\uFEFF" + lines.join("\r\n")], {
      type: "text/csv;charset=utf-8;",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `ceklis-evaluasi-${cekIni}${cekKode !== "SEMUA" ? "-" + cekKode : ""}-${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
    toast.success(`CSV ceklis diekspor — ${nf.format(cekTampil.length)} baris`);
  }

  /* ================= EVALUASI BILLING 3 FASA ================= */

  async function susunCeklis3f() {
    if (c3fLalu === c3fIni || c3fLoading) return;
    setC3fLoading(true);
    setC3fError(null);
    try {
      const q = new URLSearchParams({ lalu: c3fLalu, ini: c3fIni });
      if (c3fKode !== "SEMUA") q.set("kode", c3fKode);
      const res = await fetch(`/api/ceklis3f?${q.toString()}`, { cache: "no-store" });
      const json = (await res.json()) as {
        ok?: boolean;
        rows?: Cek3fRow[];
        ringkasan?: typeof c3fRing;
        sumber?: {
          dpmIni: number; dpmUnik: number; tigaFasa: number; sorekLalu: number;
          dpmLalu: number; duplikat: number; kode: string;
        };
        error?: string;
      };
      if (json.ok === false) {
        setC3fError(json.error ?? "Gagal menyusun evaluasi 3 fasa.");
        setC3fRows([]);
        setC3fDone(false);
        toast.error("Evaluasi 3 fasa gagal disusun", { description: json.error ?? "" });
      } else {
        setC3fRows(json.rows ?? []);
        setC3fRing(
          json.ringkasan ?? {
            total: (json.rows ?? []).length, lwbpTerbalik: 0, wbpTerbalik: 0, kvarhTerbalik: 0,
            lwbpVsWbpSalah: 0, buatBa: 0, rasio2: 0, fxSalah: 0, fxSalahAbaikan: 0,
            kenaikan50: 0, tanpaDataLalu: 0, tanpaTarifRp: 0, plts: 0, optemin: 0, idKvarh: 0,
          }
        );
        setC3fSumber(json.sumber ?? null);
        setC3fFilters([]);
        setC3fUnitupF("");
        setC3fCari("");
        setC3fSort(null);
        setC3fDone(true);
        toast.success(
          `Evaluasi 3 fasa tersusun — ${nf.format(json.rows?.length ?? 0)} pelanggan dievaluasi`
        );
      }
    } catch {
      setC3fError("Tidak dapat menghubungi server saat menyusun evaluasi 3 fasa.");
      setC3fDone(false);
    } finally {
      setC3fLoading(false);
    }
  }

  function klikRing3f(f: Cek3fStatusKey) {
    const next = c3fFilters.includes(f)
      ? c3fFilters.filter((x) => x !== f)
      : [...c3fFilters, f];
    setC3fFilters(next);
    requestAnimationFrame(() => {
      tabel3fRef.current?.scrollIntoView({ behavior: "smooth", block: "nearest" });
    });
  }

  function putarSort3f(k: keyof Cek3fRow) {
    setC3fSort((p) =>
      p && p.k === k
        ? p.dir === "asc"
          ? { k, dir: "desc" }
          : null
        : { k, dir: "asc" }
    );
  }

  const c3fTampil = useMemo(() => {
    const q = c3fCari.trim().toLowerCase();
    const hasil = c3fRows.filter((r) => {
      if (c3fFilters.length > 0 && !c3fFilters.some((f) => cek3fCocok(r, f))) return false;
      if (c3fUnitupF && r.unitup !== c3fUnitupF) return false;
      if (!q) return true;
      return (
        r.idpel.toLowerCase().includes(q) ||
        r.nama.toLowerCase().includes(q) ||
        r.unitup.toLowerCase().includes(q)
      );
    });
    if (c3fSort) {
      const { k, dir } = c3fSort;
      hasil.sort((a, b) => nilaiBanding(a, b, k, dir));
    }
    return hasil;
  }, [c3fRows, c3fFilters, c3fCari, c3fUnitupF, c3fSort]);

  /* reset jumlah tampil saat data / filter / urutan berubah */
  useEffect(() => {
    setC3fMax(400);
  }, [c3fRows, c3fFilters, c3fCari, c3fUnitupF, c3fSort]);

  /* muat semua baris secara otomatis saat digulir */
  useEffect(() => {
    const el = sentinel3fRef.current;
    if (!el) return;
    if (c3fMax >= c3fTampil.length) return;
    const io = new IntersectionObserver(
      (entries) => {
        if (entries[0]?.isIntersecting) {
          setC3fMax((m) => Math.min(m + 400, c3fTampil.length));
        }
      },
      { rootMargin: "800px" }
    );
    io.observe(el);
    return () => io.disconnect();
  }, [c3fMax, c3fTampil.length, c3fDone]);

  function c3fCell(v: unknown, t: Cek3fColDef["t"]) {
    if (t === "num") {
      const n = v as number | null;
      if (n === null || n === undefined) return <span className="text-slate-300">—</span>;
      return (
        <span className={"tabular-nums " + (n < 0 ? "font-bold text-red-600" : "text-slate-700")}>
          {nf.format(n)}
        </span>
      );
    }
    if (t === "uang") {
      const n = v as number | null;
      if (n === null || n === undefined) return <span className="text-slate-300">—</span>;
      return (
        <span className={"tabular-nums " + (n < 0 ? "font-bold text-red-600" : "text-slate-700")}>
          {n.toLocaleString("id-ID", { maximumFractionDigits: 2 })}
        </span>
      );
    }
    if (t === "des2") {
      const n = v as number | null;
      if (n === null || n === undefined) return <span className="text-slate-300">—</span>;
      return (
        <span className={"tabular-nums " + (n < 0 ? "font-bold text-red-600" : "text-slate-700")}>
          {n.toLocaleString("id-ID", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
        </span>
      );
    }
    if (t === "pct") {
      const n = v as number | null;
      if (n === null || n === undefined) return <span className="text-slate-300">—</span>;
      return (
        <span className={"tabular-nums " + (n < 0 ? "font-bold text-red-600" : "text-slate-700")}>
          {n.toLocaleString("id-ID", { maximumFractionDigits: 2 })}%
        </span>
      );
    }
    if (t === "bool")
      return v === true ? (
        <span className="rounded bg-amber-100 px-1.5 py-0.5 text-[9px] font-extrabold text-amber-700">YA</span>
      ) : (
        <span className="text-slate-300">—</span>
      );
    if (t === "status") return <StatusPill v={String(v ?? "")} />;
    const s = String(v ?? "");
    return <span className="block truncate text-slate-600">{s || "—"}</span>;
  }

  function eksporCeklis3fCsv() {
    const esc = (s: unknown) => `"${String(s ?? "").replace(/"/g, '""')}"`;
    const lines = [CEK3F_TABLE.map((c) => c.label).join(";")];
    for (const r of c3fTampil) {
      lines.push(
        CEK3F_TABLE.map((c) => {
          const v = r[c.k];
          if (c.t === "pct") return esc(v === null || v === undefined ? "" : (v as number).toFixed(4) + "%");
          if (c.t === "des2") return esc(v === null || v === undefined ? "" : (v as number).toFixed(2));
          return esc(v ?? "");
        }).join(";")
      );
    }
    const blob = new Blob(["\uFEFF" + lines.join("\r\n")], {
      type: "text/csv;charset=utf-8;",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `evaluasi-3fasa-${c3fIni}${c3fKode !== "SEMUA" ? "-" + c3fKode : ""}-${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
    toast.success(`CSV evaluasi 3 fasa diekspor — ${nf.format(c3fTampil.length)} baris`);
  }

  /* ---------- statistik dari riwayat ---------- */
  const stats = useMemo(() => {
    const groups = new Set<string>();
    let tunggal = 0;
    for (const h of history) {
      if (h.upload_group) groups.add(h.upload_group);
      else tunggal += 1;
    }
    return { totalUpload: groups.size + tunggal };
  }, [history]);

  const sorekStatus = useMemo(() => {
    const totalPlg = sorekRekap.reduce((s, r) => s + r.baris, 0);
    const sorLalu = sorekRekap.find((r) => r.blth === cekLalu) ?? null;
    const dpmLalu = dpmRekap.find((r) => r.blth === cekLalu) ?? null;
    return { totalPlg, sorLalu, dpmLalu };
  }, [sorekRekap, dpmRekap, cekLalu]);

  /* riwayat dikelompokkan: satu baris per unggahan (chunk digabung) */
  const riwayatGrup = useMemo(() => {
    type G = {
      key: string;
      group: string | null;
      jenis: string;
      blth: string;
      filename: string;
      baris: number;
      waktu: string;
      bagian: number;
    };
    const map = new Map<string, G>();
    for (const h of history) {
      const key = h.upload_group ?? `id-${h.id}`;
      const g = map.get(key);
      if (!g) {
        map.set(key, {
          key,
          group: h.upload_group,
          jenis: h.jenis,
          blth: h.blth,
          filename: h.filename ?? "-",
          baris: h.row_count ?? 0,
          waktu: h.uploaded_at,
          bagian: 1,
        });
      } else {
        g.baris += h.row_count ?? 0;
        g.bagian += 1;
      }
    }
    return Array.from(map.values());
  }, [history]);

  const riwayatTampil = riwayatBuka ? riwayatGrup : riwayatGrup.slice(0, 8);

  const jumlahFilterAktif =
    cekFilters.length +
    Object.keys(cekColF).length +
    (cekCari.trim() !== "" ? 1 : 0) +
    (cekSort ? 1 : 0);

  /* ---------- ceklis unitup: rekap per unitup dari hasil evaluasi ---------- */
  const cekUnitupStats = useMemo(() => {
    const m = new Map<string, UnitupStat>();
    for (const r of cekRows) {
      const u = r.unitup || "(TANPA UNITUP)";
      const s = m.get(u) ?? { unitup: u, baris: 0, temuan: 0 };
      s.baris += 1;
      if (
        r.cekStan === "TERBALIK" ||
        r.cekPecahan === "GAMET" ||
        r.stanGamet === "SALAH" ||
        r.pecahanVsIni === "SALAH" ||
        (r.msg !== "" && r.msg !== "0")
      ) {
        s.temuan += 1;
      }
      m.set(u, s);
    }
    return Array.from(m.values()).sort((a, b) => a.unitup.localeCompare(b.unitup, "id"));
  }, [cekRows]);

  const c3fUnitupStats = useMemo(() => {
    const m = new Map<string, UnitupStat>();
    for (const r of c3fRows) {
      const u = r.unitup || "(TANPA UNITUP)";
      const s = m.get(u) ?? { unitup: u, baris: 0, temuan: 0 };
      s.baris += 1;
      if (
        r.cekStanLwbp === "TERBALIK" ||
        r.cekStanWbp === "TERBALIK" ||
        r.cekStanKvarh === "TERBALIK" ||
        r.lwbpVsWbp === "TERBALIK" ||
        r.ba === "BUAT BA" ||
        (r.cekFx === "SALAH" && !r.abaikanFx)
      ) {
        s.temuan += 1;
      }
      m.set(u, s);
    }
    return Array.from(m.values()).sort((a, b) => a.unitup.localeCompare(b.unitup, "id"));
  }, [c3fRows]);

  /* klik nama unitup pada ceklis unitup → filter tabel lewat kolom UNITUP */
  function lihatUnitup(u: string) {
    setCekCari("");
    setCekColF((p) => {
      const q: Partial<Record<keyof CeklisRow, ColF>> = { ...p };
      if (u === "(TANPA UNITUP)") delete q.unitup;
      else q.unitup = { ...kosongColF(), vals: [u] };
      return q;
    });
    requestAnimationFrame(() => {
      tabelRef.current?.scrollIntoView({ behavior: "smooth", block: "nearest" });
    });
  }

  /* klik nama unitup pada evaluasi 3 fasa → filter tabel */
  function lihatUnitup3f(u: string) {
    setC3fUnitupF(u === "(TANPA UNITUP)" ? "" : u);
    setC3fCari("");
    requestAnimationFrame(() => {
      tabel3fRef.current?.scrollIntoView({ behavior: "smooth", block: "nearest" });
    });
  }

  /* deskripsi chip filter kolom aktif */
  function chipTeks(f: ColF): string {
    if (f.vals.length > 0) return `${f.vals.length} nilai`;
    const bagian: string[] = [];
    if (f.kosong) bagian.push("kosong");
    if (f.ne0) bagian.push("≠ 0");
    if (f.min !== "") bagian.push(`≥ ${f.min}`);
    if (f.max !== "") bagian.push(`≤ ${f.max}`);
    return bagian.join(" ") || "aktif";
  }

  /* ---------- chip ringkasan yang bisa diklik ---------- */
  const ringChips: Array<{ key: CekStatusKey; label: string; n: number; kelas: string }> = [
    { key: "BENAR", label: "BENAR", n: cekRing.benar, kelas: "bg-emerald-100 text-emerald-700 hover:bg-emerald-200" },
    { key: "TERBALIK", label: "TERBALIK", n: cekRing.terbalik, kelas: "bg-red-100 text-red-700 hover:bg-red-200" },
    { key: "PD", label: "PD", n: cekRing.pd, kelas: "bg-sky-100 text-sky-700 hover:bg-sky-200" },
    { key: "GAMET", label: "GAMET", n: cekRing.gamet, kelas: "bg-amber-100 text-amber-700 hover:bg-amber-200" },
    { key: "GAMET0", label: "STAN PASANG ≠ 0", n: cekRing.gametSalah, kelas: "bg-red-100 text-red-700 hover:bg-red-200" },
    { key: "VSINI", label: "PECAHAN VS INI", n: cekRing.vsIniSalah, kelas: "bg-red-100 text-red-700 hover:bg-red-200" },
    { key: "NAIK500", label: "NAIK 500 KWH", n: cekEkstra.naik500, kelas: "bg-teal-100 text-teal-700 hover:bg-teal-200" },
    { key: "TURUN500", label: "TURUN 500 KWH", n: cekEkstra.turun500, kelas: "bg-indigo-100 text-indigo-700 hover:bg-indigo-200" },
    { key: "PECAHANLM", label: "PELANGGAN PECAHAN LM", n: cekDlpd.pecahanLm, kelas: "bg-red-100 text-red-700 hover:bg-red-200" },
    { key: "SELAINPD", label: "PECAHAN ≠ PD", n: cekDlpd.selainPd, kelas: "bg-red-100 text-red-700 hover:bg-red-200" },
    { key: "SELAINGAMET", label: "PECAHAN ≠ GAMET", n: cekDlpd.selainGamet, kelas: "bg-red-100 text-red-700 hover:bg-red-200" },
    { key: "MUNDUR", label: "STAND MUNDUR", n: cekDlpd.mundur, kelas: "bg-amber-100 text-amber-700 hover:bg-amber-200" },
    { key: "FASA1", label: "1 FASA", n: cekRing.fasa1, kelas: "bg-slate-100 text-slate-600 hover:bg-slate-200" },
    { key: "FASA3", label: "3 FASA", n: cekRing.fasa3, kelas: "bg-indigo-100 text-indigo-700 hover:bg-indigo-200" },
    { key: "MSGA", label: "MSG ≠ 0", n: cekRing.msg, kelas: "bg-red-100 text-red-700 hover:bg-red-200" },
    { key: "SOREK0", label: "TANPA DATA LALU", n: cekRing.tanpaSorek, kelas: "bg-slate-100 text-slate-600 hover:bg-slate-200" },
  ];

  /* chip ringkasan evaluasi 3 fasa (klik → detail) */
  const ring3fChips: Array<{ key: Cek3fStatusKey; label: string; n: number; kelas: string }> = [
    { key: "LWBPT", label: "TERBALIK LWBP", n: c3fRing.lwbpTerbalik, kelas: "bg-red-100 text-red-700 hover:bg-red-200" },
    { key: "WBPT", label: "TERBALIK WBP", n: c3fRing.wbpTerbalik, kelas: "bg-red-100 text-red-700 hover:bg-red-200" },
    { key: "KVART", label: "TERBALIK KVARH", n: c3fRing.kvarhTerbalik, kelas: "bg-red-100 text-red-700 hover:bg-red-200" },
    { key: "LWBPWBP", label: "LWBP < WBP", n: c3fRing.lwbpVsWbpSalah, kelas: "bg-orange-100 text-orange-700 hover:bg-orange-200" },
    { key: "BA", label: "BUAT BA", n: c3fRing.buatBa, kelas: "bg-amber-100 text-amber-700 hover:bg-amber-200" },
    { key: "RASIO2", label: "RASIO KVARH ≥ 2", n: c3fRing.rasio2, kelas: "bg-indigo-100 text-indigo-700 hover:bg-indigo-200" },
    { key: "FXS", label: "CEK FX SALAH", n: c3fRing.fxSalah, kelas: "bg-red-100 text-red-700 hover:bg-red-200" },
    { key: "FXAB", label: "FX SALAH (ABAIKAN)", n: c3fRing.fxSalahAbaikan, kelas: "bg-slate-100 text-slate-500 hover:bg-slate-200" },
    { key: "KENA50", label: "KENAIKAN ≥ 50%", n: c3fRing.kenaikan50, kelas: "bg-teal-100 text-teal-700 hover:bg-teal-200" },
    { key: "LALU0", label: "TANPA DATA LALU", n: c3fRing.tanpaDataLalu, kelas: "bg-slate-100 text-slate-600 hover:bg-slate-200" },
    { key: "RP0", label: "TANPA TARIF RP", n: c3fRing.tanpaTarifRp, kelas: "bg-slate-100 text-slate-600 hover:bg-slate-200" },
    { key: "PLTS", label: "PLTS ATAP", n: c3fRing.plts, kelas: "bg-emerald-100 text-emerald-700 hover:bg-emerald-200" },
    { key: "OPTEM", label: "OPT EMIN", n: c3fRing.optemin, kelas: "bg-sky-100 text-sky-700 hover:bg-sky-200" },
    { key: "IDKV", label: "ID KVARH", n: c3fRing.idKvarh, kelas: "bg-sky-100 text-sky-700 hover:bg-sky-200" },
  ];

  return (
    <div className="pb-16">
      {/* ================= JUDUL (tengah, premium) ================= */}
      <header className="relative overflow-hidden rounded-2xl bg-gradient-to-r from-slate-900 via-red-950 to-slate-900 px-4 py-6 text-center text-white shadow-xl shadow-red-900/20">
        {/* kilau dekoratif */}
        <div className="pointer-events-none absolute -top-24 left-1/2 h-48 w-[30rem] -translate-x-1/2 rounded-full bg-red-500/25 blur-3xl" />
        <div className="pointer-events-none absolute -bottom-28 -left-10 h-44 w-72 rounded-full bg-sky-500/15 blur-3xl" />
        <div className="pointer-events-none absolute -right-10 -top-20 h-40 w-64 rounded-full bg-amber-400/10 blur-3xl" />
        <div className="relative flex flex-col items-center gap-2">
          <span className="flex h-12 w-12 items-center justify-center rounded-2xl bg-gradient-to-br from-red-500 to-red-700 shadow-lg shadow-red-900/40 ring-1 ring-white/20">
            <Zap className="h-6 w-6 text-white" />
          </span>
          <h1 className="text-2xl font-black tracking-tight sm:text-3xl">
            EVALUASI BILLING
          </h1>
          <span className="rounded-full bg-white/10 px-3.5 py-1 text-[10px] font-bold uppercase tracking-[0.25em] text-emerald-300 ring-1 ring-white/15">
            UP3 BANYUWANGI
          </span>
          <span className="mt-1 flex items-center gap-1.5 text-[11px] font-semibold text-slate-300">
            <Clock className="h-3.5 w-3.5 text-sky-300" />
            {now ? `${waktuFmt.format(now)} WIB` : "—"}
          </span>
        </div>
      </header>

      {/* ================= MENU UTAMA ================= */}
      <nav className="mt-4 flex flex-wrap items-center gap-1.5 rounded-2xl border border-slate-200/80 bg-white/90 p-1.5 shadow-sm shadow-slate-900/5 backdrop-blur">
        {([
          { key: "ceklis", label: "Ceklis Evaluasi", icon: Sigma },
          { key: "ceklis3f", label: "Evaluasi 3 Fasa", icon: Layers },
          { key: "data", label: "Rekap & Riwayat", icon: Database },
          { key: "pesan", label: "Pesan", icon: MessageSquare },
          { key: "loginap2t", label: "Login New AP2T", icon: LogIn },
          { key: "ap2t", label: "Ambil Data AP2T", icon: Download },
          { key: "unggah", label: "Unggah Data", icon: UploadCloud },
        ] as Array<{ key: MenuKey; label: string; icon: React.ComponentType<{ className?: string }> }>).map(
          (m) => {
            const aktif = menu === m.key;
            return (
              <button
                key={m.key}
                type="button"
                onClick={() => setMenu(m.key)}
                className={
                  "flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-extrabold transition " +
                  (aktif
                    ? "bg-slate-900 text-white shadow-md shadow-slate-900/20"
                    : "text-slate-600 hover:bg-slate-100")
                }
              >
                <m.icon className="h-3.5 w-3.5" />
                {m.label}
                {m.key === "pesan" && pesanList.length > 0 && (
                  <span
                    className={
                      "ml-0.5 rounded-full px-1.5 py-0.5 text-[9px] font-extrabold leading-none " +
                      (aktif ? "bg-white text-slate-900" : "bg-red-600 text-white")
                    }
                  >
                    {pesanList.length}
                  </span>
                )}
              </button>
            );
          }
        )}
      </nav>

      {/* ================= CEKLIS EVALUASI ================= */}
      {menu === "ceklis" && (
      <section className="mt-4 rounded-2xl border border-slate-200/80 bg-white/90 p-4 shadow-sm shadow-slate-900/5 backdrop-blur sm:p-5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2.5">
            <span className="flex h-9 w-9 items-center justify-center rounded-xl bg-red-100 text-red-600 ring-1 ring-red-200">
              <Sigma className="h-4 w-4" />
            </span>
            <div className="leading-tight">
              <h3 className="text-sm font-extrabold tracking-tight text-slate-900">
                Ceklis Evaluasi
              </h3>
              <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">
                Rumus CEK DPM F2 · data lalu (Sorek/AP2T) vs DPM ini · 3 bulan
              </p>
            </div>
          </div>
        </div>

        {/* kontrol: periode + susun */}
        <div className="mt-3 flex flex-wrap items-center gap-2">
          <div className="relative">
            <select
              value={cekLalu}
              onChange={(e) => setCekLalu(e.target.value)}
              className="appearance-none rounded-xl border-2 border-slate-200 bg-slate-50 px-3 py-2 pr-7 text-xs font-bold text-slate-800 outline-none transition focus:border-slate-500 focus:bg-white"
              title="Periode LALU (Sorek / data AP2T bulan lalu) — pilihan terbatas 3 bulan: bulan lalu / bulan ini / bulan depan"
            >
              {months3.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.tag} · {m.label}
                </option>
              ))}
            </select>
            <ChevronDown className="pointer-events-none absolute right-2 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
          </div>
          <div className="relative">
            <select
              value={cekIni}
              onChange={(e) => setCekIni(e.target.value)}
              className="appearance-none rounded-xl border-2 border-slate-200 bg-slate-50 px-3 py-2 pr-7 text-xs font-bold text-slate-800 outline-none transition focus:border-slate-500 focus:bg-white"
              title="Periode INI (DPM) — pilihan terbatas 3 bulan: bulan lalu / bulan ini / bulan depan"
            >
              {months3.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.tag} · {m.label}
                </option>
              ))}
            </select>
            <ChevronDown className="pointer-events-none absolute right-2 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
          </div>
          {/* kode proses — filter baris DPM periode INI (kolom KDPROSES data AP2T / OLAP) */}
          <div className="relative">
            <Filter className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <select
              value={cekKode}
              onChange={(e) => setCekKode(e.target.value)}
              className="appearance-none rounded-xl border-2 border-slate-200 bg-slate-50 py-2 pl-8 pr-7 text-xs font-bold text-slate-800 outline-none transition focus:border-slate-500 focus:bg-white"
              title="Kode proses — filter baris DPM periode INI (dari kolom KDPROSES data AP2T / OLAP)"
            >
              <option value="SEMUA">Kode proses: SEMUA</option>
              {AP2T_KLPS.map((k) => (
                <option key={k} value={k}>
                  {k}
                </option>
              ))}
            </select>
            <ChevronDown className="pointer-events-none absolute right-2 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
          </div>
          <button
            type="button"
            onClick={susunCeklis}
            disabled={cekLoading || cekLalu === cekIni}
            className="flex items-center gap-1.5 rounded-xl bg-red-600 px-4 py-2 text-xs font-extrabold text-white shadow-lg shadow-red-600/25 transition hover:bg-red-700 disabled:cursor-not-allowed disabled:bg-slate-300 disabled:shadow-none"
          >
            {cekLoading ? (
              <>
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
                Menyusun…
              </>
            ) : (
              <>
                <ListChecks className="h-3.5 w-3.5" />
                Susun Ceklis
              </>
            )}
          </button>
          {sorekStatus.sorLalu ? (
            <span className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-50 px-2.5 py-1.5 text-[10px] font-bold text-emerald-800 ring-1 ring-emerald-200">
              <CheckCircle2 className="h-3.5 w-3.5" />
              Sorek {blthLabel(cekLalu)}: {nf.format(sorekStatus.sorLalu.baris)} baris
            </span>
          ) : sorekStatus.dpmLalu ? (
            <span className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-50 px-2.5 py-1.5 text-[10px] font-bold text-emerald-800 ring-1 ring-emerald-200">
              <CheckCircle2 className="h-3.5 w-3.5" />
              Data lalu {blthLabel(cekLalu)} (AP2T/DPM): {nf.format(sorekStatus.dpmLalu.baris)} baris
            </span>
          ) : (
            <span className="inline-flex items-center gap-1.5 rounded-lg bg-amber-50 px-2.5 py-1.5 text-[10px] font-bold text-amber-800 ring-1 ring-amber-200">
              <AlertTriangle className="h-3.5 w-3.5" />
              Data periode LALU belum ada — ambil lewat menu Login New AP2T (bulan lalu)
            </span>
          )}
          {cekLalu === cekIni && (
            <p className="text-[10px] font-bold text-amber-600">
              Periode LALU dan INI tidak boleh sama.
            </p>
          )}
        </div>

        {cekError && (
          <div className="mt-3 flex gap-2 rounded-xl bg-amber-50 p-3 ring-1 ring-amber-200">
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-600" />
            <p className="text-[11px] leading-relaxed text-amber-800">{cekError}</p>
          </div>
        )}

        {cekDone && !cekError && (
          <>
            {/* ringkasan: SEMUA chip bisa DIKLIK → tabel menampilkan detailnya */}
            <div className="mt-3 flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={resetStatus}
                title="Klik untuk menampilkan semua data"
                className={
                  "rounded-lg px-3 py-1.5 text-[11px] font-extrabold transition " +
                  (cekFilters.length === 0
                    ? "bg-slate-900 text-white"
                    : "bg-slate-900/10 text-slate-700 hover:bg-slate-900/20")
                }
              >
                SEMUA: {nf.format(cekRing.total)}
              </button>
              {ringChips.map((c) => {
                const aktif = cekFilters.includes(c.key);
                return (
                  <button
                    key={c.key}
                    type="button"
                    onClick={() => klikRing(c.key)}
                    title="Klik untuk menampilkan detail"
                    className={
                      "rounded-lg px-3 py-1.5 text-[11px] font-extrabold transition ring-offset-1 " +
                      c.kelas +
                      (aktif ? " ring-2 ring-slate-900" : "")
                    }
                  >
                    {c.label}: {nf.format(c.n)}
                  </button>
                );
              })}
              {cekSumber && cekSumber.duplikat > 0 && (
                <span className="rounded-lg bg-slate-100 px-3 py-1.5 text-[11px] font-extrabold text-slate-500">
                  GANDA DIHAPUS: {nf.format(cekSumber.duplikat)}
                </span>
              )}
              {cekSumber && cekSumber.dpmLalu > 0 && (
                <span className="rounded-lg bg-emerald-100 px-3 py-1.5 text-[11px] font-extrabold text-emerald-700">
                  PEMBANDING DARI DATA AP2T LALU: {nf.format(cekSumber.dpmLalu)}
                </span>
              )}
            </div>

            {/* ceklis unitup — rekap baris + temuan + centang per unitup */}
            <CeklisUnitupCard
              judul="Ceklis Evaluasi"
              stats={cekUnitupStats}
              prefix={`ceklis|${cekIni}|${cekKode}`}
              centang={unitupCentang}
              onToggle={toggleUnitup}
              onReset={() => resetUnitup(`ceklis|${cekIni}|${cekKode}`)}
              onCari={lihatUnitup}
            />

            {/* cari + ekspor */}
            <div className="mt-2 flex flex-wrap items-center gap-2">
              <div className="relative">
                <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  value={cekCari}
                  onChange={(e) => setCekCari(e.target.value)}
                  placeholder="Cari IDPEL / NAMA / UNITUP…"
                  className="w-52 rounded-lg border border-slate-200 py-1.5 pl-8 pr-2 text-xs text-slate-700 outline-none transition focus:border-slate-400"
                />
              </div>
              <button
                type="button"
                onClick={eksporCeklisCsv}
                disabled={cekTampil.length === 0}
                className="flex items-center gap-1.5 rounded-lg bg-emerald-600 px-3 py-1.5 text-xs font-bold text-white shadow-sm transition hover:bg-emerald-700 disabled:cursor-not-allowed disabled:bg-slate-300"
              >
                <Download className="h-3.5 w-3.5" />
                Ekspor CSV
              </button>
              <span className="text-[10px] font-semibold text-slate-400">
                {cekMax >= cekTampil.length
                  ? `${nf.format(cekTampil.length)} baris ditampilkan`
                  : `${nf.format(cekTampil.length)} baris — gulir untuk melihat semua`}
              </span>
            </div>

            {/* chip filter aktif */}
            {jumlahFilterAktif > 0 && (
              <div className="mt-2 flex flex-wrap items-center gap-1.5">
                {cekFilters.map((s) => (
                  <span
                    key={s}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-red-600 px-2.5 py-1 text-[10px] font-bold text-white"
                  >
                    {ringChips.find((c) => c.key === s)?.label ?? s}
                    <button
                      type="button"
                      onClick={() => klikRing(s)}
                      className="rounded-full bg-white/20 px-1 text-[11px] leading-none hover:bg-white/40"
                      aria-label="Hapus filter"
                    >
                      ×
                    </button>
                  </span>
                ))}
                {(Object.keys(cekColF) as (keyof CeklisRow)[]).map((k) => {
                  const f = cekColF[k]!;
                  return (
                    <span
                      key={k}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-sky-600 px-2.5 py-1 text-[10px] font-bold text-white"
                    >
                      {CEK_LABEL[k]}: {chipTeks(f)}
                      <button
                        type="button"
                        onClick={() => hapusCekCol(k)}
                        className="rounded-full bg-white/20 px-1 text-[11px] leading-none hover:bg-white/40"
                        aria-label="Hapus filter kolom"
                      >
                        ×
                      </button>
                    </span>
                  );
                })}
                {cekCari.trim() !== "" && (
                  <span className="inline-flex items-center gap-1.5 rounded-lg bg-slate-700 px-2.5 py-1 text-[10px] font-bold text-white">
                    CARI: {cekCari.trim()}
                    <button
                      type="button"
                      onClick={() => setCekCari("")}
                      className="rounded-full bg-white/20 px-1 text-[11px] leading-none hover:bg-white/40"
                      aria-label="Hapus pencarian"
                    >
                      ×
                    </button>
                  </span>
                )}
                {cekSort && (
                  <span className="inline-flex items-center gap-1.5 rounded-lg bg-slate-900 px-2.5 py-1 text-[10px] font-bold text-white">
                    {CEK_LABEL[cekSort.k]}: {cekSort.dir === "asc" ? "A-Z" : "Z-A"}
                    <button
                      type="button"
                      onClick={() => setCekSort(null)}
                      className="rounded-full bg-white/20 px-1 text-[11px] leading-none hover:bg-white/40"
                      aria-label="Hapus urutan"
                    >
                      ×
                    </button>
                  </span>
                )}
                <button
                  type="button"
                  onClick={resetCekFilter}
                  className="rounded-lg border border-slate-200 px-2.5 py-1 text-[10px] font-bold text-slate-600 transition hover:bg-slate-50"
                >
                  Reset semua
                </button>
              </div>
            )}

            {/* tabel — judul kolom DIBEKUKAN (freeze) + kolom IDPEL beku */}
            <div
              ref={tabelRef}
              className="mt-2 overflow-auto rounded-xl border border-slate-200"
              style={{ maxHeight: "72vh" }}
            >
              <table
                className="table-fixed border-separate border-spacing-0 text-left text-[11px]"
                style={{ width: CEK_LEBAR_TOTAL }}
              >
                <colgroup>
                  {CEK_TABLE.map((c) => (
                    <col key={c.k} style={{ width: c.w }} />
                  ))}
                </colgroup>
                <thead>
                  <tr className="text-[10px] uppercase tracking-wide">
                    {CEK_TABLE.map((c, ci) => {
                      const f = cekColF[c.k];
                      const aktifN = f
                        ? f.vals.length > 0
                          ? f.vals.length
                          : f.min !== "" || f.max !== "" || f.kosong || f.ne0
                          ? 1
                          : 0
                        : 0;
                      const urut = cekSort && cekSort.k === c.k ? cekSort.dir : null;
                      return (
                        <th
                          key={c.k}
                          className={
                            "sticky top-0 z-20 whitespace-normal leading-[1.25] border-b-2 border-red-800 bg-red-600 px-3 py-2 text-center font-bold text-white " +
                            (ci === 0 ? "sticky left-0 z-30 " : "")
                          }
                        >
                          <div
                            className={
                              "flex items-center justify-center gap-1 "
                            }
                          >
                            {/* klik judul = urutkan A-Z / Z-A */}
                            <button
                              type="button"
                              onClick={() => putarSort(c.k)}
                              title="Urutkan A-Z / Z-A (klik berulang untuk mengubah arah)"
                              className="inline-flex min-w-0 items-center gap-1 rounded-lg px-1.5 py-1 text-center leading-[1.25] transition hover:bg-red-500"
                            >
                              {c.label}
                              {urut && (
                                <span className="text-[8px] font-extrabold leading-none">
                                  {urut === "asc" ? "▲" : "▼"}
                                </span>
                              )}
                            </button>
                            {/* ikon = panel filter */}
                            {c.f ? (
                              <button
                                type="button"
                                onClick={(e) => bukaCekPanel(c.k, e)}
                                title={`Filter ${c.label}`}
                                className="inline-flex shrink-0 items-center gap-1 rounded-lg px-1.5 py-1 transition hover:bg-red-500"
                              >
                                <Filter
                                  className={
                                    "h-3 w-3 " + (aktifN > 0 ? "text-white" : "text-red-200")
                                  }
                                />
                                {aktifN > 0 && (
                                  <span className="rounded-full bg-white px-1.5 py-0.5 text-[9px] font-extrabold text-red-700">
                                    {aktifN}
                                  </span>
                                )}
                              </button>
                            ) : null}
                          </div>
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody>
                  {cekTampil.slice(0, cekMax).map((r, i) => {
                    /* warna baris: logika DLPD (merah / kuning) */
                    const warna = warnaBarisDLPD(r);
                    return (
                    <tr
                      key={`${r.idpel}-${i}`}
                      className={
                        "group transition " +
                        (warna === "merah"
                          ? "bg-red-100"
                          : warna === "kuning"
                          ? "bg-amber-100"
                          : "hover:bg-red-50/40")
                      }
                    >
                      {CEK_TABLE.map((c, ci) => (
                        <td
                          key={c.k}
                          className={
                            "whitespace-nowrap border-b border-slate-100 px-3 py-2 " +
                            (ci === 0
                              ? "sticky left-0 z-10 shadow-[2px_0_0_0_#e2e8f0] " +
                                (warna === "merah"
                                  ? "bg-red-100"
                                  : warna === "kuning"
                                  ? "bg-amber-100"
                                  : "bg-white group-hover:bg-red-50/60")
                              : "") +
                            (c.t === "txt" ? " text-left" : " text-right")
                          }
                        >
                          {c.k === "nama" ? (
                            <span className="block w-full truncate" title={r.nama}>
                              {r.nama || "—"}
                            </span>
                          ) : c.k === "dlpd" || c.k === "dlpdLm" ? (
                            <span className="block w-full truncate" title={String(r[c.k])}>
                              {String(r[c.k]) || "—"}
                            </span>
                          ) : (
                            cekCell(r[c.k], c.t)
                          )}
                        </td>
                      ))}
                    </tr>
                    );
                  })}
                  {cekTampil.length === 0 && (
                    <tr>
                      <td
                        colSpan={CEK_TABLE.length}
                        className="bg-white px-4 py-8 text-center text-xs font-semibold text-slate-400"
                      >
                        Tidak ada baris yang cocok dengan filter.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {/* penanda muat otomatis */}
            {cekMax < cekTampil.length && (
              <div ref={sentinelRef} className="flex items-center justify-center gap-2 py-3">
                <Loader2 className="h-3.5 w-3.5 animate-spin text-slate-400" />
                <span className="text-[11px] font-semibold text-slate-400">
                  Memuat baris berikutnya…
                </span>
              </div>
            )}
          </>
        )}

        {!cekDone && !cekError && !cekLoading && (
          <div className="mt-4 flex items-center justify-center gap-2 rounded-xl bg-slate-50 py-8 ring-1 ring-slate-200">
            <ListChecks className="h-5 w-5 text-slate-300" />
            <p className="text-xs font-bold text-slate-400">Ceklis belum disusun</p>
          </div>
        )}

        {/* panel filter kolom */}
        {cekBukaCol && (
          <>
            <div className="fixed inset-0 z-40" onClick={() => setCekBukaCol(null)} />
            <div
              className="fixed z-50 w-64 rounded-2xl border border-slate-200 bg-white p-2.5 shadow-2xl shadow-slate-900/25"
              style={{ left: cekPanelPos.x, top: cekPanelPos.y }}
            >
              <p className="px-1 pb-1 text-[10px] font-extrabold uppercase tracking-wide text-slate-400">
                Filter {CEK_LABEL[cekBukaCol]}
              </p>

              {/* angka = SISA DATA (setelah filter lain diterapkan), bukan semua data */}
              <p className="px-1 pb-1.5 text-[10px] font-bold text-slate-500">
                Sisa data: {nf.format(cekSisa.baris.length)} baris
              </p>

              {/* panel nilai (pilih BEBERAPA) */}
              {CEK_TABLE.find((c) => c.k === cekBukaCol)?.f === "vals" && (
                <>
                  <div className="relative">
                    <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                    <input
                      autoFocus
                      value={cekCariCol}
                      onChange={(e) => setCekCariCol(e.target.value)}
                      placeholder="Cari nilai…"
                      className="w-full rounded-lg border border-slate-200 py-1.5 pl-8 pr-2 text-xs text-slate-700 outline-none transition focus:border-slate-400"
                    />
                  </div>
                  <div className="mt-2 max-h-56 overflow-auto">
                    {cekListPanel.map((x) => {
                      const terpilih = (cekColF[cekBukaCol]?.vals ?? []).includes(x.v);
                      return (
                        <label
                          key={x.v || "(kosong)"}
                          className="flex cursor-pointer items-center gap-2 rounded-lg px-2 py-1.5 text-xs text-slate-700 hover:bg-slate-50"
                        >
                          <input
                            type="checkbox"
                            checked={terpilih}
                            onChange={() => toggleCekNilai(cekBukaCol, x.v)}
                            className="h-3.5 w-3.5 accent-red-600"
                          />
                          <span className="min-w-0 flex-1 truncate">
                            {x.v === "" ? "(kosong)" : x.v}
                          </span>
                          <span className="text-[10px] text-slate-400">{nf.format(x.n)}</span>
                        </label>
                      );
                    })}
                    {cekListPanel.length === 0 && (
                      <p className="px-2 py-3 text-center text-[11px] text-slate-400">
                        Tidak ada nilai yang cocok
                      </p>
                    )}
                  </div>
                </>
              )}

              {/* panel rentang angka (min–max) */}
              {CEK_TABLE.find((c) => c.k === cekBukaCol)?.f !== "vals" && (
                <>
                  <div className="grid grid-cols-2 gap-1.5 px-1">
                    <input
                      type="number"
                      inputMode="numeric"
                      value={cekColF[cekBukaCol]?.min ?? ""}
                      onChange={(e) => setRange(cekBukaCol, "min", e.target.value)}
                      placeholder="min"
                      className="w-full rounded-lg border border-slate-200 py-1.5 px-2 text-xs tabular-nums text-slate-700 outline-none transition focus:border-slate-400"
                    />
                    <input
                      type="number"
                      inputMode="numeric"
                      value={cekColF[cekBukaCol]?.max ?? ""}
                      onChange={(e) => setRange(cekBukaCol, "max", e.target.value)}
                      placeholder="maks"
                      className="w-full rounded-lg border border-slate-200 py-1.5 px-2 text-xs tabular-nums text-slate-700 outline-none transition focus:border-slate-400"
                    />
                  </div>
                  <label className="mt-2 flex cursor-pointer items-center gap-2 rounded-lg px-2 py-1.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-50">
                    <input
                      type="checkbox"
                      checked={cekColF[cekBukaCol]?.kosong ?? false}
                      onChange={() => toggleKosong(cekBukaCol)}
                      className="h-3.5 w-3.5 accent-red-600"
                    />
                    Hanya nilai kosong (—)
                  </label>
                </>
              )}

              {/* GAP: pilihan SELISIH SELAIN 0 (GAP ≠ 0) */}
              {cekBukaCol === "gap" && (
                <label className="mt-2 flex cursor-pointer items-center gap-2 rounded-lg px-2 py-1.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-50">
                  <input
                    type="checkbox"
                    checked={cekColF[cekBukaCol]?.ne0 ?? false}
                    onChange={() => toggleNe0(cekBukaCol)}
                    className="h-3.5 w-3.5 accent-red-600"
                  />
                  SELISIH SELAIN 0 (GAP ≠ 0)
                </label>
              )}

              {/* urutan A-Z / Z-A */}
              <div className="mt-2 border-t border-slate-100 pt-2">
                <p className="px-1 text-[9px] font-extrabold uppercase tracking-wide text-slate-400">
                  Urutkan tabel
                </p>
                <div className="mt-1 grid grid-cols-2 gap-1.5">
                  {(["asc", "desc"] as const).map((dir) => {
                    const aktif =
                      cekSort != null && cekSort.k === cekBukaCol && cekSort.dir === dir;
                    return (
                      <button
                        key={dir}
                        type="button"
                        onClick={() => aturSortPanel(cekBukaCol, dir)}
                        className={
                          "rounded-lg border px-2 py-1.5 text-[10px] font-extrabold transition " +
                          (aktif
                            ? "border-slate-900 bg-slate-900 text-white"
                            : "border-slate-200 text-slate-600 hover:bg-slate-50")
                        }
                      >
                        {dir === "asc" ? "A-Z" : "Z-A"}
                      </button>
                    );
                  })}
                </div>
              </div>

              <div className="mt-2 flex gap-1.5 border-t border-slate-100 pt-2">
                <button
                  type="button"
                  onClick={() => hapusCekCol(cekBukaCol)}
                  className="flex-1 rounded-lg border border-slate-200 px-2 py-1.5 text-[10px] font-bold text-slate-600 transition hover:bg-slate-50"
                >
                  Kosongkan
                </button>
                <button
                  type="button"
                  onClick={() => setCekBukaCol(null)}
                  className="flex-1 rounded-lg bg-slate-900 px-2 py-1.5 text-[10px] font-bold text-white transition hover:bg-slate-800"
                >
                  Tutup
                </button>
              </div>
            </div>
          </>
        )}
      </section>
      )}

      {/* ================= EVALUASI BILLING 3 FASA ================= */}
      {menu === "ceklis3f" && (
      <section className="mt-4 rounded-2xl border border-slate-200/80 bg-white/90 p-4 shadow-sm shadow-slate-900/5 backdrop-blur sm:p-5">
        {/* kepala */}
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2.5">
            <span className="flex h-9 w-9 items-center justify-center rounded-xl bg-gradient-to-br from-indigo-500 to-violet-600 text-white shadow-md shadow-indigo-600/25">
              <Layers className="h-4 w-4" />
            </span>
            <div className="leading-tight">
              <h3 className="text-sm font-extrabold tracking-tight text-slate-900">
                Evaluasi Billing 3 Fasa
              </h3>
              <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">
                Rumus EVALUASI CEK DPM F2 · stan LWBP + WBP + KVARH · RP tarif · 3 bulan
              </p>
            </div>
          </div>
          <span className="rounded-full bg-indigo-50 px-2.5 py-1 text-[10px] font-extrabold text-indigo-700 ring-1 ring-indigo-200">
            3 FASA
          </span>
        </div>

        {/* kontrol: periode + kode proses + susun */}
        <div className="mt-3 flex flex-wrap items-center gap-2">
          <div className="relative">
            <select
              value={c3fLalu}
              onChange={(e) => setC3fLalu(e.target.value)}
              className="appearance-none rounded-xl border-2 border-slate-200 bg-slate-50 px-3 py-2 pr-7 text-xs font-bold text-slate-800 outline-none transition focus:border-indigo-500 focus:bg-white"
              title="Periode LALU (pembanding) — pilihan terbatas 3 bulan"
            >
              {months3.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.tag} · {m.label}
                </option>
              ))}
            </select>
            <ChevronDown className="pointer-events-none absolute right-2 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
          </div>
          <div className="relative">
            <select
              value={c3fIni}
              onChange={(e) => setC3fIni(e.target.value)}
              className="appearance-none rounded-xl border-2 border-slate-200 bg-slate-50 px-3 py-2 pr-7 text-xs font-bold text-slate-800 outline-none transition focus:border-indigo-500 focus:bg-white"
              title="Periode INI (DPM 3 fasa) — pilihan terbatas 3 bulan"
            >
              {months3.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.tag} · {m.label}
                </option>
              ))}
            </select>
            <ChevronDown className="pointer-events-none absolute right-2 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
          </div>
          {/* kode proses */}
          <div className="relative">
            <Filter className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <select
              value={c3fKode}
              onChange={(e) => setC3fKode(e.target.value)}
              className="appearance-none rounded-xl border-2 border-slate-200 bg-slate-50 py-2 pl-8 pr-7 text-xs font-bold text-slate-800 outline-none transition focus:border-indigo-500 focus:bg-white"
              title="Kode proses — filter baris DPM periode INI (dari kolom KDPROSES data AP2T / OLAP)"
            >
              <option value="SEMUA">Kode proses: SEMUA</option>
              {AP2T_KLPS.map((k) => (
                <option key={k} value={k}>
                  {k}
                </option>
              ))}
            </select>
            <ChevronDown className="pointer-events-none absolute right-2 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
          </div>
          <button
            type="button"
            onClick={susunCeklis3f}
            disabled={c3fLoading || c3fLalu === c3fIni}
            className="flex items-center gap-1.5 rounded-xl bg-indigo-600 px-4 py-2 text-xs font-extrabold text-white shadow-lg shadow-indigo-600/25 transition hover:bg-indigo-700 disabled:cursor-not-allowed disabled:bg-slate-300 disabled:shadow-none"
          >
            {c3fLoading ? (
              <>
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
                Menyusun…
              </>
            ) : (
              <>
                <Layers className="h-3.5 w-3.5" />
                Susun Ceklis
              </>
            )}
          </button>
          {sorekRekap.some((r) => r.blth === c3fLalu) || dpmRekap.some((r) => r.blth === c3fLalu) ? (
            <span className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-50 px-2.5 py-1.5 text-[10px] font-bold text-emerald-800 ring-1 ring-emerald-200">
              <CheckCircle2 className="h-3.5 w-3.5" />
              Data lalu {blthLabel(c3fLalu)} tersedia
            </span>
          ) : (
            <span className="inline-flex items-center gap-1.5 rounded-lg bg-amber-50 px-2.5 py-1.5 text-[10px] font-bold text-amber-800 ring-1 ring-amber-200">
              <AlertTriangle className="h-3.5 w-3.5" />
              Data periode LALU belum ada — ambil lewat menu Login New AP2T (bulan lalu)
            </span>
          )}
          {c3fLalu === c3fIni && (
            <p className="text-[10px] font-bold text-amber-600">
              Periode LALU dan INI tidak boleh sama.
            </p>
          )}
        </div>

        {c3fError && (
          <div className="mt-3 flex gap-2 rounded-xl bg-amber-50 p-3 ring-1 ring-amber-200">
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-600" />
            <p className="text-[11px] leading-relaxed text-amber-800">{c3fError}</p>
          </div>
        )}

        {c3fDone && !c3fError && (
          <>
            {/* ringkasan chip — SEMUA + detail (klik) */}
            <div className="mt-3 flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => setC3fFilters([])}
                title="Klik untuk menampilkan semua data"
                className={
                  "rounded-lg px-3 py-1.5 text-[11px] font-extrabold transition " +
                  (c3fFilters.length === 0
                    ? "bg-slate-900 text-white"
                    : "bg-slate-900/10 text-slate-700 hover:bg-slate-900/20")
                }
              >
                SEMUA: {nf.format(c3fRing.total)}
              </button>
              {ring3fChips.map((c) => {
                const aktif = c3fFilters.includes(c.key);
                return (
                  <button
                    key={c.key}
                    type="button"
                    onClick={() => klikRing3f(c.key)}
                    title="Klik untuk menampilkan detail"
                    className={
                      "rounded-lg px-3 py-1.5 text-[11px] font-extrabold transition ring-offset-1 " +
                      c.kelas +
                      (aktif ? " ring-2 ring-slate-900" : "")
                    }
                  >
                    {c.label}: {nf.format(c.n)}
                  </button>
                );
              })}
              {c3fSumber && c3fSumber.duplikat > 0 && (
                <span className="rounded-lg bg-slate-100 px-3 py-1.5 text-[11px] font-extrabold text-slate-500">
                  GANDA DIHAPUS: {nf.format(c3fSumber.duplikat)}
                </span>
              )}
              {c3fSumber && c3fSumber.dpmLalu > 0 && (
                <span className="rounded-lg bg-emerald-100 px-3 py-1.5 text-[11px] font-extrabold text-emerald-700">
                  PEMBANDING DARI DATA AP2T LALU: {nf.format(c3fSumber.dpmLalu)}
                </span>
              )}
            </div>

            {/* ceklis unitup — rekap baris + temuan + centang per unitup */}
            <CeklisUnitupCard
              judul="Evaluasi Billing 3 Fasa"
              stats={c3fUnitupStats}
              prefix={`ceklis3f|${c3fIni}|${c3fKode}`}
              centang={unitupCentang}
              onToggle={toggleUnitup}
              onReset={() => resetUnitup(`ceklis3f|${c3fIni}|${c3fKode}`)}
              onCari={lihatUnitup3f}
            />

            {/* cari + ekspor */}
            <div className="mt-2 flex flex-wrap items-center gap-2">
              <div className="relative">
                <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  value={c3fCari}
                  onChange={(e) => setC3fCari(e.target.value)}
                  placeholder="Cari IDPEL / NAMA / UNITUP…"
                  className="w-52 rounded-lg border border-slate-200 py-1.5 pl-8 pr-2 text-xs text-slate-700 outline-none transition focus:border-slate-400"
                />
              </div>
              <button
                type="button"
                onClick={eksporCeklis3fCsv}
                disabled={c3fTampil.length === 0}
                className="flex items-center gap-1.5 rounded-lg bg-indigo-600 px-3 py-1.5 text-xs font-bold text-white shadow-sm transition hover:bg-indigo-700 disabled:cursor-not-allowed disabled:bg-slate-300"
              >
                <Download className="h-3.5 w-3.5" />
                Ekspor CSV
              </button>
              <span className="text-[10px] font-semibold text-slate-400">
                {c3fMax >= c3fTampil.length
                  ? `${nf.format(c3fTampil.length)} baris ditampilkan`
                  : `${nf.format(c3fTampil.length)} baris — gulir untuk melihat semua`}
              </span>
            </div>

            {/* chip filter / urutan aktif */}
            {(c3fFilters.length > 0 || c3fCari.trim() !== "" || c3fUnitupF !== "" || c3fSort) && (
              <div className="mt-2 flex flex-wrap items-center gap-1.5">
                {c3fFilters.map((s) => (
                  <span
                    key={s}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-600 px-2.5 py-1 text-[10px] font-bold text-white"
                  >
                    {ring3fChips.find((c) => c.key === s)?.label ?? s}
                    <button
                      type="button"
                      onClick={() => klikRing3f(s)}
                      className="rounded-full bg-white/20 px-1 text-[11px] leading-none hover:bg-white/40"
                      aria-label="Hapus filter"
                    >
                      ×
                    </button>
                  </span>
                ))}
                {c3fUnitupF !== "" && (
                  <span className="inline-flex items-center gap-1.5 rounded-lg bg-slate-700 px-2.5 py-1 text-[10px] font-bold text-white">
                    UNITUP: {c3fUnitupF}
                    <button
                      type="button"
                      onClick={() => setC3fUnitupF("")}
                      className="rounded-full bg-white/20 px-1 text-[11px] leading-none hover:bg-white/40"
                      aria-label="Hapus filter unitup"
                    >
                      ×
                    </button>
                  </span>
                )}
                {c3fCari.trim() !== "" && (
                  <span className="inline-flex items-center gap-1.5 rounded-lg bg-slate-700 px-2.5 py-1 text-[10px] font-bold text-white">
                    CARI: {c3fCari.trim()}
                    <button
                      type="button"
                      onClick={() => setC3fCari("")}
                      className="rounded-full bg-white/20 px-1 text-[11px] leading-none hover:bg-white/40"
                      aria-label="Hapus pencarian"
                    >
                      ×
                    </button>
                  </span>
                )}
                {c3fSort && (
                  <span className="inline-flex items-center gap-1.5 rounded-lg bg-slate-900 px-2.5 py-1 text-[10px] font-bold text-white">
                    {CEK3F_LABEL[c3fSort.k]}: {c3fSort.dir === "asc" ? "A-Z" : "Z-A"}
                    <button
                      type="button"
                      onClick={() => setC3fSort(null)}
                      className="rounded-full bg-white/20 px-1 text-[11px] leading-none hover:bg-white/40"
                      aria-label="Hapus urutan"
                    >
                      ×
                    </button>
                  </span>
                )}
                <button
                  type="button"
                  onClick={() => {
                    setC3fFilters([]);
                    setC3fUnitupF("");
                    setC3fCari("");
                    setC3fSort(null);
                  }}
                  className="rounded-lg border border-slate-200 px-2.5 py-1 text-[10px] font-bold text-slate-600 transition hover:bg-slate-50"
                >
                  Reset semua
                </button>
              </div>
            )}

            {/* tabel — judul beku + kolom IDPEL beku (meniru sheet EVALUASI) */}
            <div
              ref={tabel3fRef}
              className="mt-2 overflow-auto rounded-xl border border-slate-200"
              style={{ maxHeight: "72vh" }}
            >
              <table
                className="table-fixed border-separate border-spacing-0 text-left text-[11px]"
                style={{ width: CEK3F_LEBAR_TOTAL }}
              >
                <colgroup>
                  {CEK3F_TABLE.map((c) => (
                    <col key={c.k} style={{ width: c.w }} />
                  ))}
                </colgroup>
                <thead>
                  <tr className="text-[10px] uppercase tracking-wide">
                    {CEK3F_TABLE.map((c, ci) => {
                      const urut = c3fSort && c3fSort.k === c.k ? c3fSort.dir : null;
                      return (
                        <th
                          key={c.k}
                          className={
                            "sticky top-0 z-20 whitespace-normal leading-[1.25] border-b-2 border-indigo-800 bg-indigo-600 px-3 py-2 text-center font-bold text-white " +
                            (ci === 0 ? "sticky left-0 z-30 " : "")
                          }
                        >
                          <button
                            type="button"
                            onClick={() => putarSort3f(c.k)}
                            title="Urutkan A-Z / Z-A (klik berulang untuk mengubah arah)"
                            className="inline-flex min-w-0 items-center justify-center gap-1 rounded-lg px-1.5 py-1 text-center leading-[1.25] transition hover:bg-indigo-500"
                          >
                            {c.label}
                            {urut && (
                              <span className="text-[8px] font-extrabold leading-none">
                                {urut === "asc" ? "▲" : "▼"}
                              </span>
                            )}
                          </button>
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody>
                  {c3fTampil.slice(0, c3fMax).map((r, i) => {
                    /* baris bermasalah: stan terbalik (merah) / BUAT BA (kuning) */
                    const merah =
                      r.cekStanLwbp === "TERBALIK" || r.cekStanWbp === "TERBALIK" ||
                      r.cekStanKvarh === "TERBALIK";
                    const kuning = !merah && r.ba === "BUAT BA";
                    return (
                    <tr
                      key={`${r.idpel}-${i}`}
                      className={
                        "group transition " +
                        (merah ? "bg-red-100" : kuning ? "bg-amber-100" : "hover:bg-indigo-50/40")
                      }
                    >
                      {CEK3F_TABLE.map((c, ci) => (
                        <td
                          key={c.k}
                          className={
                            "whitespace-nowrap border-b border-slate-100 px-3 py-2 " +
                            (ci === 0
                              ? "sticky left-0 z-10 shadow-[2px_0_0_0_#e2e8f0] " +
                                (merah ? "bg-red-100" : kuning ? "bg-amber-100" : "bg-white group-hover:bg-indigo-50/60")
                              : "") +
                            (c.t === "txt" ? " text-left" : " text-right")
                          }
                        >
                          {c.k === "nama" ? (
                            <span className="block w-full truncate" title={r.nama}>
                              {r.nama || "—"}
                            </span>
                          ) : c.k === "dlpd" || c.k === "dlpdKvarh" ? (
                            <span className="block w-full truncate" title={String(r[c.k])}>
                              {String(r[c.k]) || "—"}
                            </span>
                          ) : (
                            c3fCell(r[c.k], c.t)
                          )}
                        </td>
                      ))}
                    </tr>
                    );
                  })}
                  {c3fTampil.length === 0 && (
                    <tr>
                      <td
                        colSpan={CEK3F_TABLE.length}
                        className="bg-white px-4 py-8 text-center text-xs font-semibold text-slate-400"
                      >
                        Tidak ada baris yang cocok dengan filter.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {/* penanda muat otomatis */}
            {c3fMax < c3fTampil.length && (
              <div ref={sentinel3fRef} className="flex items-center justify-center gap-2 py-3">
                <Loader2 className="h-3.5 w-3.5 animate-spin text-slate-400" />
                <span className="text-[11px] font-semibold text-slate-400">
                  Memuat baris berikutnya…
                </span>
              </div>
            )}
          </>
        )}

        {!c3fDone && !c3fError && !c3fLoading && (
          <div className="mt-4 flex items-center justify-center gap-2 rounded-xl bg-slate-50 py-8 ring-1 ring-slate-200">
            <Layers className="h-5 w-5 text-slate-300" />
            <p className="text-xs font-bold text-slate-400">Evaluasi 3 fasa belum disusun</p>
          </div>
        )}

        {/* catatan rumus */}
        <details className="mt-3 rounded-xl bg-slate-50/80 ring-1 ring-slate-200">
          <summary className="cursor-pointer px-3 py-2 text-[11px] font-extrabold text-slate-600">
            Rumus evaluasi 3 fasa (acuan: sheet EVALUASI CEK DPM F2)
          </summary>
          <div className="space-y-1.5 px-3 pb-3 text-[11px] leading-relaxed text-slate-600">
            <p>3 FASA = tarif R2/R3/B2/B3/I2/I3/P2/P3/S2/dst. atau ada register WBP/kVArh — semua stan LWBP, WBP, dan KVARH dievaluasi.</p>
            <p>TOTAL KWH = WBP PAKAI + LWBP PAKAI · KWH REK = MAX vs EMIN · BATAS KVARH = KWH REK × 0,62 · KELB KVARH = kelebihan di atas batas.</p>
            <p>RP per tarif mengikuti tabel RPKWH acuan — RP REKENING = MAX(RP TOTAL KWH, RP TOTAL PAKAI); tarif di luar tabel → kolom RP kosong.</p>
            <p>BA = BUAT BA bila rasio KVARH ≥ 2 DAN RP TOTAL PAKAI &gt; RP TOTAL KWH (berpotensi pasang meter kVArh / koreksi).</p>
            <p>CEK FX memakai tabel MASTER FX acuan (daya → faktor kali); IDPEL FX ANOMALI ditandai ABAIKAN. PLG KVARH / OPT EMIN / PLTS ATAP dari daftar statis acuan.</p>
            <p>KWH LALU = LWBP+WBP PAKAI bulan lalu (data AP2T/Sorek) · JN = KWH / DAYA × 1000 · KENAIKAN = (KWH REAL − KWH LALU) / KWH LALU.</p>
          </div>
        </details>
      </section>
      )}

      {/* ================= STATISTIK + REKAP + RIWAYAT ================= */}
      {menu === "data" && (<>
      <section className="mt-4 grid grid-cols-2 gap-3 xl:grid-cols-4">
        <StatChip
          icon={CheckCircle2}
          label="Periode Sorek"
          value={<CountUp value={sorekRekap.length} />}
          accent="bg-emerald-100 text-emerald-700"
        />
        <StatChip
          icon={Users}
          label="Pelanggan Sorek"
          value={<CountUp value={sorekStatus.totalPlg} />}
          accent="bg-sky-100 text-sky-700"
        />
        <StatChip
          icon={Database}
          label="Baris DPM"
          value={<CountUp value={dpmBaris} />}
          accent="bg-slate-900 text-white"
        />
        <StatChip
          icon={Zap}
          label="Upload Tersimpan"
          value={<CountUp value={stats.totalUpload} />}
          accent="bg-amber-100 text-amber-700"
        />
      </section>

      {/* ================= REKAP SOREK (chip) ================= */}
      <section className="mt-4 rounded-2xl border border-slate-200/80 bg-white/90 p-4 shadow-sm shadow-slate-900/5 backdrop-blur sm:p-5">
        <h3 className="flex items-center gap-2.5">
          <span className="flex h-9 w-9 items-center justify-center rounded-xl bg-emerald-100 text-emerald-600 ring-1 ring-emerald-200">
            <CheckCircle2 className="h-4 w-4" />
          </span>
          <div className="leading-tight">
            <p className="text-sm font-extrabold tracking-tight text-slate-900">Rekap Sorek</p>
            <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">Sumber DAYA LALU & KWH LALU</p>
          </div>
        </h3>
        <p className="mt-1 text-[10.5px] leading-relaxed text-slate-500">
          Data bulan lalu kini juga bisa dari <b>Login New AP2T</b> (masuk database otomatis —
          dipakai Ceklis Evaluasi sebagai pembanding bila Sorek bulan itu tidak ada).
        </p>
        {sorekRekap.length === 0 ? (
          <p className="mt-2 text-[11px] font-bold text-slate-400">Belum ada data Sorek — tidak wajib: data bulan lalu cukup diambil lewat Login New AP2T</p>
        ) : (
          <div className="mt-2 flex flex-wrap gap-2">
            {sorekRekap
              .slice()
              .sort((a, b) => b.blth.localeCompare(a.blth))
              .map((r) => (
                <div
                  key={r.blth}
                  className="flex items-center gap-2 rounded-lg bg-emerald-50 px-3 py-1.5 ring-1 ring-emerald-200"
                >
                  <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-600" />
                  <p className="text-[11px] font-extrabold text-emerald-900">
                    {blthLabel(r.blth)} · {nf.format(r.baris)} pelanggan
                  </p>
                </div>
              ))}
          </div>
        )}
      </section>

      {/* ================= RIWAYAT UPLOAD (ringkas + hapus) ================= */}
      <section className="mt-4 rounded-2xl border border-slate-200/80 bg-white/90 p-4 shadow-sm shadow-slate-900/5 backdrop-blur sm:p-5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2.5">
            <span className="flex h-9 w-9 items-center justify-center rounded-xl bg-slate-800 text-white">
              <Database className="h-4 w-4" />
            </span>
            <div className="leading-tight">
              <h3 className="text-sm font-extrabold tracking-tight text-slate-900">Riwayat Upload</h3>
              <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">Data tersimpan di server</p>
            </div>
          </div>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={refreshHistory}
              title="Muat ulang riwayat"
              className="flex items-center gap-1.5 rounded-lg border border-slate-200 px-2.5 py-1.5 text-[11px] font-bold text-slate-600 transition hover:bg-slate-50"
            >
              <RefreshCw className={"h-3.5 w-3.5 " + (loadingHistory ? "animate-spin" : "")} />
            </button>
            <button
              type="button"
              onClick={hapusSemuaData}
              disabled={hapusSibuk || riwayatGrup.length === 0}
              className="flex items-center gap-1.5 rounded-lg border border-red-200 bg-red-50 px-3 py-1.5 text-[11px] font-extrabold text-red-700 transition hover:bg-red-100 disabled:cursor-not-allowed disabled:opacity-40"
            >
              {hapusSibuk ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <Trash2 className="h-3.5 w-3.5" />
              )}
              Hapus Semua
            </button>
          </div>
        </div>

        {dbError && (
          <p className="mt-2 rounded-lg bg-amber-50 px-3 py-2 text-[11px] font-semibold text-amber-800 ring-1 ring-amber-200">
            {dbError}
          </p>
        )}

        <div className="mt-3 overflow-x-auto rounded-xl border border-slate-200">
          <table className="w-full min-w-[680px] text-left text-[11px]">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-[9px] uppercase tracking-wide text-slate-400">
                <th className="px-3 py-2 text-left font-bold">Waktu</th>
                <th className="px-3 py-2 text-left font-bold">Jenis</th>
                <th className="px-3 py-2 text-left font-bold">BLTH</th>
                <th className="px-3 py-2 text-left font-bold">File</th>
                <th className="px-3 py-2 text-right font-bold">Baris</th>
                <th className="w-10 px-2 py-2" />
              </tr>
            </thead>
            <tbody>
              {loadingHistory && riwayatGrup.length === 0 &&
                [1, 2, 3, 4].map((i) => (
                  <tr key={i} className="border-b border-slate-100 last:border-0">
                    {[1, 2, 3, 4, 5, 6].map((c) => (
                      <td key={c} className="px-3 py-2.5">
                        <div className="h-3 animate-pulse rounded bg-slate-100" />
                      </td>
                    ))}
                  </tr>
                ))}
              {!loadingHistory && riwayatGrup.length === 0 && (
                <tr>
                  <td colSpan={6} className="px-3 py-6 text-center">
                    <p className="text-xs font-bold text-slate-400">Belum ada data upload</p>
                  </td>
                </tr>
              )}
              {riwayatTampil.map((g) => (
                <tr
                  key={g.key}
                  className="border-b border-slate-100 transition last:border-0 hover:bg-slate-50/80"
                >
                  <td className="whitespace-nowrap px-3 py-2 text-slate-500">
                    {waktuFmt.format(new Date(g.waktu))}
                  </td>
                  <td className="whitespace-nowrap px-3 py-2">
                    <span
                      className={
                        "rounded-md px-1.5 py-0.5 text-[9px] font-extrabold " +
                        (g.jenis === "DPM"
                          ? "bg-sky-100 text-sky-700"
                          : "bg-emerald-100 text-emerald-700")
                      }
                    >
                      {g.jenis}
                    </span>
                  </td>
                  <td className="whitespace-nowrap px-3 py-2 font-semibold text-slate-600">
                    {blthLabel(g.blth)}
                  </td>
                  <td className="max-w-[300px] px-3 py-2 text-slate-500">
                    <span className="block truncate" title={g.filename + (g.bagian > 1 ? ` · ${g.bagian} bagian` : "")}>
                      {g.filename}
                      {g.bagian > 1 && (
                        <span className="ml-1 text-[9px] font-bold text-slate-400">
                          ×{g.bagian}
                        </span>
                      )}
                    </span>
                  </td>
                  <td className="whitespace-nowrap px-3 py-2 text-right font-extrabold tabular-nums text-slate-700">
                    {nf.format(g.baris)}
                  </td>
                  <td className="px-2 py-2 text-right">
                    <button
                      type="button"
                      disabled={hapusSibuk}
                      onClick={() => hapusData(g.key, g.filename)}
                      title={`Hapus data: ${g.filename}`}
                      className="rounded-lg p-1.5 text-slate-400 transition hover:bg-red-50 hover:text-red-600 disabled:opacity-40"
                    >
                      {hapusSibuk ? (
                        <Loader2 className="h-3.5 w-3.5 animate-spin" />
                      ) : (
                        <Trash2 className="h-3.5 w-3.5" />
                      )}
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {riwayatGrup.length > 8 && (
          <button
            type="button"
            onClick={() => setRiwayatBuka((v) => !v)}
            className="mt-2 w-full rounded-lg border border-slate-200 py-1.5 text-[10px] font-bold text-slate-500 transition hover:bg-slate-50"
          >
            {riwayatBuka
              ? "Tampilkan lebih sedikit"
              : `Tampilkan semua (${riwayatGrup.length})`}
          </button>
        )}
      </section>
      </>)}

      {/* ================= PESAN / MESSAGE ================= */}
      {menu === "pesan" && (
      <section className="mt-4 rounded-2xl border border-slate-200/80 bg-white/90 p-4 shadow-sm shadow-slate-900/5 backdrop-blur sm:p-5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2.5">
            <span className="flex h-9 w-9 items-center justify-center rounded-xl bg-gradient-to-br from-blue-600 to-sky-500 text-white shadow-md shadow-blue-600/25">
              <MessageSquare className="h-4 w-4" />
            </span>
            <div className="leading-tight">
              <h3 className="text-sm font-extrabold tracking-tight text-slate-900">Pesan / Message</h3>
              <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">
                Koordinasi tim evaluasi billing — tersimpan di server
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={refreshPesan}
            title="Muat ulang pesan"
            className="flex items-center gap-1.5 rounded-lg border border-slate-200 px-2.5 py-1.5 text-[11px] font-bold text-slate-600 transition hover:bg-slate-50"
          >
            <RefreshCw className={"h-3.5 w-3.5 " + (pesanLoading ? "animate-spin" : "")} />
            Muat ulang
          </button>
        </div>

        {/* form kirim pesan */}
        <div className="mt-3 rounded-xl bg-slate-50 p-3 ring-1 ring-slate-200">
          <div className="flex flex-wrap gap-2">
            <input
              value={pesanNama}
              onChange={(e) => setPesanNama(e.target.value)}
              placeholder="Nama pengirim (mis. ABDUL — Petugas)"
              maxLength={60}
              className="w-56 rounded-lg border border-slate-200 px-2.5 py-2 text-xs font-bold text-slate-800 outline-none transition focus:border-slate-400"
            />
            <input
              value={pesanUnit}
              onChange={(e) => setPesanUnit(e.target.value)}
              placeholder="Unit"
              list="unit-opt"
              maxLength={40}
              className="w-44 rounded-lg border border-slate-200 px-2.5 py-2 text-xs font-bold text-slate-800 outline-none transition focus:border-slate-400"
            />
            <datalist id="unit-opt">
              {UNIT_OPT.map((u) => (
                <option key={u} value={u} />
              ))}
            </datalist>
            <div className="flex flex-wrap gap-1">
              {PESAN_KATEGORI.map((k) => (
                <button
                  key={k}
                  type="button"
                  onClick={() => setPesanKategori(k)}
                  className={
                    "rounded-lg px-2.5 py-2 text-[10px] font-extrabold transition " +
                    (pesanKategori === k
                      ? PESAN_KATEGORI_WARNA[k]
                      : "bg-white text-slate-500 ring-1 ring-slate-200 hover:bg-slate-100")
                  }
                >
                  {k}
                </button>
              ))}
            </div>
            <div className="relative">
              <select
                value={pesanPeriode}
                onChange={(e) => setPesanPeriode(e.target.value)}
                className="appearance-none rounded-lg border border-slate-200 bg-white px-2.5 py-2 pr-7 text-xs font-bold text-slate-700 outline-none transition focus:border-slate-400"
                title="Periode terkait (opsional)"
              >
                <option value="">Umum (tanpa periode)</option>
                {months.map((m) => (
                  <option key={m.value} value={m.value}>
                    {m.label}
                  </option>
                ))}
              </select>
              <ChevronDown className="pointer-events-none absolute right-2 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            </div>
          </div>
          <div className="mt-2 flex items-end gap-2">
            <textarea
              value={pesanIsi}
              onChange={(e) => setPesanIsi(e.target.value)}
              placeholder="Tulis pesan / arahan / laporan untuk tim evaluasi billing…"
              rows={3}
              maxLength={1500}
              className="min-w-[240px] flex-1 resize-y rounded-lg border border-slate-200 px-2.5 py-2 text-xs leading-relaxed text-slate-700 outline-none transition focus:border-slate-400"
            />
            <button
              type="button"
              onClick={kirimPesan}
              disabled={pesanKirim}
              className="flex h-[42px] shrink-0 items-center gap-1.5 rounded-lg bg-gradient-to-r from-blue-600 to-sky-500 px-4 text-xs font-extrabold text-white shadow-lg shadow-blue-600/25 transition hover:from-blue-700 hover:to-sky-600 disabled:cursor-not-allowed disabled:from-slate-300 disabled:to-slate-300 disabled:shadow-none"
            >
              {pesanKirim ? <Loader2 className="h-4 w-4 animate-spin" /> : <Send className="h-4 w-4" />}
              Kirim
            </button>
          </div>
          <p className="mt-1.5 text-[10px] font-semibold text-slate-400">
            Pesan terlihat oleh semua pengguna aplikasi. Nama pengirim tersimpan di perangkat ini.
          </p>
        </div>

        {pesanError && (
          <p className="mt-2 rounded-lg bg-amber-50 px-3 py-2 text-[11px] font-semibold text-amber-800 ring-1 ring-amber-200">
            {pesanError}
          </p>
        )}

        {/* daftar pesan */}
        {pesanLoading && pesanList.length === 0 ? (
          <div className="mt-3 space-y-2">
            {[1, 2, 3].map((i) => (
              <div key={i} className="h-12 animate-pulse rounded-xl bg-slate-100" />
            ))}
          </div>
        ) : pesanList.length === 0 ? (
          <div className="mt-3 flex items-center justify-center gap-2 rounded-xl bg-slate-50 py-8 ring-1 ring-slate-200">
            <MessageSquare className="h-5 w-5 text-slate-300" />
            <p className="text-xs font-bold text-slate-400">Belum ada pesan — kirim pesan pertama</p>
          </div>
        ) : (
          <div className="mt-3 grid gap-2 md:grid-cols-2">
            {pesanList.map((p) => (
              <div
                key={p.id}
                className="rounded-xl border border-slate-200 bg-white p-3 shadow-sm transition hover:shadow-md"
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="flex min-w-0 flex-wrap items-center gap-1.5">
                    <span
                      className={
                        "rounded-md px-1.5 py-0.5 text-[9px] font-extrabold " +
                        (PESAN_KATEGORI_WARNA[p.kategori] ?? PESAN_KATEGORI_WARNA.INFO)
                      }
                    >
                      {p.kategori}
                    </span>
                    <p className="truncate text-xs font-extrabold text-slate-800">
                      {p.nama || "Tanpa nama"}
                    </p>
                    <span className="text-[10px] font-semibold text-slate-400">· {p.unit}</span>
                    {p.periode && (
                      <span className="rounded-full bg-slate-100 px-2 py-0.5 text-[9px] font-bold text-slate-500">
                        {blthLabel(p.periode)}
                      </span>
                    )}
                  </div>
                  <div className="flex shrink-0 items-center gap-1.5">
                    <span className="whitespace-nowrap text-[9px] font-semibold text-slate-400">
                      {p.waktu ? waktuFmt.format(new Date(p.waktu)) : ""}
                    </span>
                    <button
                      type="button"
                      onClick={() => hapusPesan(p.id)}
                      disabled={pesanHapus !== null}
                      title="Hapus pesan"
                      className="rounded-lg p-1 text-slate-300 transition hover:bg-red-50 hover:text-red-600 disabled:opacity-40"
                    >
                      {pesanHapus === p.id ? (
                        <Loader2 className="h-3.5 w-3.5 animate-spin" />
                      ) : (
                        <Trash2 className="h-3.5 w-3.5" />
                      )}
                    </button>
                  </div>
                </div>
                <p className="mt-1.5 whitespace-pre-wrap text-xs leading-relaxed text-slate-700">
                  {p.isi}
                </p>
              </div>
            ))}
          </div>
        )}
      </section>
      )}

      {/* ================= LOGIN NEW AP2T (bridge) ================= */}
      {menu === "loginap2t" && (
      <section className="mt-4 rounded-2xl border border-slate-200/80 bg-white/90 p-4 shadow-sm shadow-slate-900/5 backdrop-blur sm:p-5">
        {/* kepala */}
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2.5">
            <span className="flex h-9 w-9 items-center justify-center rounded-xl bg-gradient-to-br from-sky-600 to-blue-700 text-white shadow-md shadow-blue-600/25">
              <LogIn className="h-4 w-4" />
            </span>
            <div className="leading-tight">
              <h3 className="text-sm font-extrabold tracking-tight text-slate-900">
                Login New AP2T
              </h3>
              <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">
                Ambil data langsung · newap2t.pln.co.id/crm
              </p>
            </div>
          </div>
          {/* status koneksi */}
          {ebStat ? (
            <span
              className={
                "inline-flex items-center gap-1.5 rounded-lg px-2.5 py-1.5 text-[10px] font-bold ring-1 " +
                (ebStat.adaToken
                  ? "bg-emerald-50 text-emerald-800 ring-emerald-200"
                  : "bg-amber-50 text-amber-800 ring-amber-200")
              }
            >
              <span
                className={
                  "h-2 w-2 rounded-full " +
                  (ebStat.adaToken ? "animate-pulse bg-emerald-500" : "bg-amber-500")
                }
              />
              {ebStat.adaToken ? "TERHUBUNG · token siap" : "TERHUBUNG · login dulu di tab AP2T"}
              {ebStat.exp ? ` · exp ${ebStat.exp}` : ""}
              {ebStat.versi ? ` · v${ebStat.versi}` : ""}
            </span>
          ) : (
            <span className="inline-flex items-center gap-1.5 rounded-lg bg-slate-100 px-2.5 py-1.5 text-[10px] font-bold text-slate-500 ring-1 ring-slate-200">
              <span className="h-2 w-2 rounded-full bg-slate-400" />
              BELUM TERHUBUNG
            </span>
          )}
        </div>

        {/* BARU: download Murni + OLAP Lama + dropdown ceklis semua filter + daftar idpel + filter kogol + TOTAL */}
        <div className="mt-3 flex flex-wrap items-start gap-2 rounded-xl bg-amber-50 p-3 ring-1 ring-amber-200">
          <Zap className="mt-0.5 h-4 w-4 shrink-0 text-amber-600" />
          <p className="min-w-[240px] flex-1 text-[11px] leading-relaxed text-amber-900">
            <b>BARU — Download Murni, OLAP Lama, dropdown ceklis semua filter &amp; total:</b> semua filter Monitoring
            Billing Detil berupa <b>dropdown ceklis (multi-pilih, bisa dicari)</b> — unitup, kode
            proses, tarif, daya, posting, kogol. Mode <b>Unduh Murni — New AP2T (86 kolom)</b>
            menghasilkan file <b>persis unduhan New AP2T</b> (kolom No · thblrek · idpel · … · kogol
            (kolom BY) · msg), daya <b>s/d 30.000.000 VA</b> (SEMUA), nilai murni + format angka #,##0,
            ditambah sheet <b>TOTAL</b> (jumlah baris · Σ rptag · Σ kWh — untuk cek silang).
            Mode <b>Unduh OLAP Lama — DIL (89 kolom)</b> menghasilkan file <b>persis unduhan OLAP
            lama</b> (file acuan "DIL TNI POLRI ….xls" — RPPLN, blok DLPD 7 kolom,
            JAMNYALA600/400).
            Tersedia pula mode <b>Daftar idpel</b> dan <b>filter kogol multi-pilih</b>.
          </p>
        </div>

        {/* langkah 1: buka tab ap2t */}
        <div className="mt-3 rounded-xl bg-gradient-to-r from-sky-50 to-blue-50 p-3.5 ring-1 ring-sky-200">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="min-w-[240px] flex-1">
              <p className="text-xs font-bold text-slate-800">
                1 · Buka tab AP2T dari sini, lalu login dengan akun AP2T Anda
              </p>
              <p className="mt-1 text-[11px] leading-relaxed text-slate-600">
                Tab <b>newap2t.pln.co.id/crm</b> terbuka di jendela baru — login
                di sana seperti biasa (aplikasi <b>tidak menyimpan</b> username/password
                Anda; token ditangkap otomatis oleh userscript). Bila titik status
                di atas masih kuning setelah login, lakukan{" "}
                <b>1 pencarian apa pun</b> di tab AP2T.
              </p>
            </div>
            <button
              type="button"
              onClick={ebBukaTab}
              className="flex items-center gap-1.5 rounded-xl bg-gradient-to-r from-sky-600 to-blue-700 px-4 py-2.5 text-xs font-extrabold text-white shadow-lg shadow-blue-600/30 transition hover:from-sky-700 hover:to-blue-800"
            >
              <LogIn className="h-4 w-4" />
              {ebTabAda ? "Buka / Fokus Ulang Tab AP2T" : "Buka & Login AP2T"}
            </button>
          </div>
        </div>

        {/* syarat userscript */}
        {(!ebStat || (ebStat.versi !== "1.7" && ebStat.versi !== "1.8")) && (
          <div className="mt-2.5 flex flex-wrap items-center gap-2 rounded-xl bg-amber-50 p-3 ring-1 ring-amber-200">
            <AlertTriangle className="h-4 w-4 shrink-0 text-amber-600" />
            <p className="min-w-[220px] flex-1 text-[11px] leading-relaxed text-amber-900">
              {ebStat && ebStat.versi && ebStat.versi !== "1.7" && ebStat.versi !== "1.8"
                ? `Userscript di tab AP2T masih v${ebStat.versi} — perbarui ke v1.8: buka menu "Ambil Data AP2T" di aplikasi ini, unduh & pasang ulang, kemudian muat ulang tab AP2T.`
                : "Jembatan butuh userscript v1.7+ terpasang di browser (sekali saja; v1.8 terbaru menambah kode proses baru). Ambil di menu \"Ambil Data AP2T\" → Unduh Userscript → pasang di Tampermonkey → muat ulang tab AP2T."}
            </p>
          </div>
        )}

        {/* langkah 2: filter */}
        <div className="mt-3 rounded-xl bg-slate-50 p-3.5 ring-1 ring-slate-200">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <p className="text-xs font-bold text-slate-800">2 · Filter data Monitoring Billing Detil</p>
            {/* toggle sumber data: filter biasa / daftar idpel */}
            <div className="flex gap-1.5">
              <button
                type="button"
                disabled={ebRun}
                onClick={() => setEbSumber("filter")}
                className={
                  "flex items-center gap-1.5 rounded-xl px-3 py-1.5 text-[10.5px] font-extrabold transition disabled:cursor-not-allowed " +
                  (ebSumber === "filter"
                    ? "bg-sky-600 text-white shadow-sm shadow-sky-600/30"
                    : "bg-white text-slate-600 ring-1 ring-slate-200 hover:bg-slate-100")
                }
              >
                <SlidersHorizontal className="h-3.5 w-3.5" />
                Semua data (filter)
              </button>
              <button
                type="button"
                disabled={ebRun}
                onClick={() => {
                  setEbSumber("idpel");
                  /* mode database tidak boleh untuk data sebagian — pindah ke OLAP */
                  if (ebMode === "db") setEbMode("olap");
                }}
                className={
                  "flex items-center gap-1.5 rounded-xl px-3 py-1.5 text-[10.5px] font-extrabold transition disabled:cursor-not-allowed " +
                  (ebSumber === "idpel"
                    ? "bg-amber-600 text-white shadow-sm shadow-amber-600/30"
                    : "bg-white text-slate-600 ring-1 ring-slate-200 hover:bg-slate-100")
                }
              >
                <ListChecks className="h-3.5 w-3.5" />
                Daftar idpel — ambil per idpel
              </button>
            </div>
          </div>

          {/* mode daftar idpel: textarea banyak idpel */}
          {ebSumber === "idpel" && (
            <div className="mt-2.5 rounded-xl bg-white p-3 ring-1 ring-amber-200">
              <p className="text-[10px] font-bold uppercase tracking-wide text-slate-500">
                Daftar idpel — tempel banyak idpel (boleh ratusan)
              </p>
              <textarea
                value={ebIdpels}
                onChange={(e) => setEbIdpels(e.target.value)}
                disabled={ebRun}
                rows={5}
                spellCheck={false}
                placeholder={"516700489682\n516701216035\n516700012898, 516700128107\n…"}
                className="mt-1.5 w-full rounded-lg border-2 border-slate-200 bg-white px-2.5 py-2 font-mono text-[11px] leading-relaxed text-slate-800 outline-none transition focus:border-amber-500 disabled:cursor-not-allowed disabled:bg-slate-100"
              />
              <div className="mt-1.5 flex flex-wrap items-center gap-2">
                <span className="rounded-full bg-amber-50 px-2.5 py-1 text-[10px] font-extrabold text-amber-700 ring-1 ring-amber-200">
                  {nf.format(ebIdpelList.length)} idpel terbaca — duplikat otomatis dibuang
                </span>
                <span className="text-[10px] leading-relaxed text-slate-500">
                  Pisahkan dengan baris baru, koma, atau spasi. Data diambil SATU PER SATU per idpel pada bulan rekening di samping — filter unitup/tarif/daya/posting tidak dipakai. Idpel yang tidak ditemukan dilaporkan di log.
                </span>
              </div>
            </div>
          )}

          <div className="mt-2.5 grid gap-3 lg:grid-cols-2">
            {/* kiri: bulan + unitup + klp */}
            <div className="space-y-3">
              {/* bulan rekening */}
              <div>
                <p className="text-[10px] font-bold uppercase tracking-wide text-slate-500">
                  Bulan rekening (thblrek)
                </p>
                <div className="mt-1.5 flex items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => setEbThblrek(ebShiftMonth(ebThblrek, -1))}
                    className="rounded-lg bg-white px-2.5 py-1.5 text-xs font-bold text-slate-600 ring-1 ring-slate-200 transition hover:bg-slate-100"
                  >
                    ‹
                  </button>
                  <input
                    value={ebThblrek}
                    onChange={(e) => setEbThblrek(e.target.value.replace(/[^\d]/g, "").slice(0, 6))}
                    className="w-24 rounded-lg border-2 border-slate-200 bg-white px-2 py-1.5 text-center text-xs font-bold text-slate-800 outline-none transition focus:border-sky-500"
                    placeholder="YYYYMM"
                  />
                  <button
                    type="button"
                    onClick={() => setEbThblrek(ebShiftMonth(ebThblrek, +1))}
                    className="rounded-lg bg-white px-2.5 py-1.5 text-xs font-bold text-slate-600 ring-1 ring-slate-200 transition hover:bg-slate-100"
                  >
                    ›
                  </button>
                  <span className="text-[10px] text-slate-400">kosong = semua bulan</span>
                </div>
                {ebThblrek.length === 6 &&
                  Number(ebThblrek) > Number(`${new Date().getFullYear()}${String(new Date().getMonth() + 1).padStart(2, "0")}`) && (
                    <p className="mt-1 text-[10px] font-bold leading-snug text-amber-600">
                      Bulan DEPAN — rekening bulan ini biasanya baru terbit menjelang akhir bulan; jika hasil 0 baris, coba bulan ini (tombol ‹).
                    </p>
                  )}
              </div>
              {/* unitup + kode proses — hanya mode filter (mode idpel mengabaikan) */}
              {ebSumber === "filter" && (
                <>
              {/* unitup — dropdown ceklis (multi-pilih) */}
              <DDCeklis
                label="Unitup — multi-pilih"
                opsi={AP2T_UNITS}
                nilai={ebUnitups}
                setNilai={setEbUnitups}
                warna="sky"
                ket="5 unitup UP3 Banyuwangi — SEMUA = tanpa filter unitup"
              />
              {/* kode proses — dropdown ceklis (multi-pilih) */}
              <DDCeklis
                label="Kode proses — multi-pilih"
                opsi={AP2T_KLPS}
                nilai={ebKlps}
                setNilai={setEbKlps}
                warna="violet"
                ket="dikirim sebagai satu daftar ke API (BA · BL · P · P1 · SK · AP · AI · AR · AM · H · XX)"
              />
                </>
              )}
            </div>
            {/* kanan: tarif/daya/posting/idpel/kogol/paralel (mode idpel: kogol+paralel saja) */}
            <div className="grid grid-cols-2 gap-3">
              {ebSumber === "filter" && (
                <>
              <DDCeklis
                label="Tarif — multi-pilih"
                opsi={AP2T_TARIF.filter((t) => t !== "SEMUA")}
                nilai={ebTarifs}
                setNilai={setEbTarifs}
                warna="sky"
                ket="multi-pilih diambil per tarif lalu digabung"
              />
              <DDCeklis
                label="Daya (VA) — multi-pilih"
                opsi={AP2T_DAYA.filter((t) => t !== "SEMUA")}
                nilai={ebDayas}
                setNilai={setEbDayas}
                warna="sky"
                semuaLabel={`SEMUA — s/d ${nf.format(AP2T_DAYA_MAKS)} VA`}
                ket={`SEMUA = semua daya sampai ${nf.format(AP2T_DAYA_MAKS)} VA (30 juta VA — mencakup pelanggan besar) · nilai lain dipilih satu per satu (3500 / 10600 / 272200 dst. muncul di data AP2T)`}
              />
              <DDCeklis
                label="Posting billing — multi-pilih"
                opsi={AP2T_POSTING.filter((t) => t !== "SEMUA")}
                nilai={ebPostings}
                setNilai={setEbPostings}
                warna="sky"
                ket="0 = belum posting · 1/2/3 = sudah"
              />
              <div>
                <p className="text-[10px] font-bold uppercase tracking-wide text-slate-500">Idpel (ops.)</p>
                <input
                  value={ebIdpel}
                  onChange={(e) => setEbIdpel(e.target.value.trim())}
                  placeholder="kosong = semua"
                  className="mt-1.5 w-full rounded-lg border-2 border-slate-200 bg-white px-2.5 py-1.5 text-xs font-bold text-slate-800 outline-none transition focus:border-sky-500"
                />
              </div>
                </>
              )}
              {/* kogol — dropdown ceklis (multi-pilih); kode golongan, kolom BY
                  data AP2T Monitoring Billing Detail — nilai hanya 0/1/2/3/4 */}
              <DDCeklis
                label="Kogol — multi-pilih"
                opsi={AP2T_KOGOLS.filter((k) => k !== "SEMUA")}
                nilai={ebKogols}
                setNilai={setEbKogols}
                warna="amber"
                ket="kode golongan — kolom BY data AP2T, nilainya hanya 0/1/2/3/4 — diterapkan SETELAH data diambil"
              />
              <div>
                <p className="text-[10px] font-bold uppercase tracking-wide text-slate-500">Paralel (1–8)</p>
                <input
                  type="number"
                  min={1}
                  max={8}
                  value={ebPar}
                  onChange={(e) => setEbPar(Number(e.target.value) || 6)}
                  disabled={ebRun}
                  className="mt-1.5 w-20 rounded-lg border-2 border-slate-200 bg-white px-2.5 py-1.5 text-center text-xs font-bold text-slate-800 outline-none transition focus:border-sky-500 disabled:cursor-not-allowed disabled:bg-slate-100"
                />
              </div>
            </div>
          </div>
          {/* info kombinasi kueri (dropdown ceklis multi-pilih → dipecah per kombinasi) */}
          {ebSumber === "filter" && (
            <p className="mt-2.5 text-[10px] font-semibold leading-relaxed text-slate-500">
              Semua filter di atas berupa <b>dropdown ceklis (multi-pilih)</b> — beberapa nilai diambil <b>per kombinasi lalu digabung</b>. Kombinasi kueri saat ini:{" "}
              <b className={ebCombos().length > 24 ? "text-amber-600" : "text-slate-700"}>{ebCombos().length}</b>
              {ebCombos().length > 24
                ? " — banyak kombinasi, pengambilan bisa lama; kurangi pilihan bila perlu"
                : " (SEMUA di semua filter = paling cepat)"}
            </p>
          )}
        </div>

        {/* langkah 3: tujuan hasil (database otomatis / excel 57 kolom / Murni New AP2T / OLAP Lama DIL) */}
        <div className="mt-3 rounded-xl bg-gradient-to-r from-emerald-50 to-teal-50 p-3.5 ring-1 ring-emerald-200">
          <p className="text-xs font-bold text-slate-800">3 · Tujuan hasil — mau ke mana data yang diambil?</p>
          <div className="mt-2.5 flex flex-wrap gap-2">
            <button
              type="button"
              onClick={() => setEbMode("db")}
              disabled={ebRun || ebSumber === "idpel"}
              title={ebSumber === "idpel" ? "Tidak tersedia untuk daftar idpel — datanya sebagian dan akan menimpa data bulan itu di database" : undefined}
              className={
                "flex items-center gap-1.5 rounded-xl px-3.5 py-2.5 text-[11px] font-extrabold transition disabled:cursor-not-allowed " +
                (ebMode === "db"
                  ? "bg-gradient-to-r from-emerald-600 to-green-600 text-white shadow-lg shadow-emerald-600/30"
                  : "bg-white text-slate-600 ring-1 ring-slate-200 hover:bg-slate-50")
              }
            >
              <Database className="h-4 w-4" />
              MASUK DATABASE OTOMATIS
            </button>
            <button
              type="button"
              onClick={() => setEbMode("file")}
              disabled={ebRun}
              className={
                "flex items-center gap-1.5 rounded-xl px-3.5 py-2.5 text-[11px] font-extrabold transition disabled:cursor-not-allowed " +
                (ebMode === "file"
                  ? "bg-gradient-to-r from-sky-600 to-blue-700 text-white shadow-lg shadow-blue-600/30"
                  : "bg-white text-slate-600 ring-1 ring-slate-200 hover:bg-slate-50")
              }
            >
              <FileSpreadsheet className="h-4 w-4" />
              Unduh Excel saja (57 kolom)
            </button>
            <button
              type="button"
              onClick={() => setEbMode("olap")}
              disabled={ebRun}
              className={
                "flex items-center gap-1.5 rounded-xl px-3.5 py-2.5 text-[11px] font-extrabold transition disabled:cursor-not-allowed " +
                (ebMode === "olap"
                  ? "bg-gradient-to-r from-amber-500 to-orange-600 text-white shadow-lg shadow-amber-600/30"
                  : "bg-white text-slate-600 ring-1 ring-slate-200 hover:bg-slate-50")
              }
            >
              <Layers className="h-4 w-4" />
              Unduh Murni — New AP2T (86 kolom)
            </button>
            <button
              type="button"
              onClick={() => setEbMode("olapLama")}
              disabled={ebRun}
              className={
                "flex items-center gap-1.5 rounded-xl px-3.5 py-2.5 text-[11px] font-extrabold transition disabled:cursor-not-allowed " +
                (ebMode === "olapLama"
                  ? "bg-gradient-to-r from-rose-500 to-pink-600 text-white shadow-lg shadow-rose-600/30"
                  : "bg-white text-slate-600 ring-1 ring-slate-200 hover:bg-slate-50")
              }
            >
              <FileDown className="h-4 w-4" />
              Unduh OLAP Lama — DIL (89 kolom)
            </button>
          </div>
          <p className="mt-2 text-[11px] leading-relaxed text-slate-600">
            {ebMode === "db" ? (
              <>
                Data langsung <b>masuk database aplikasi</b> (jenis <b>DPM</b>, dengan{" "}
                <b>BLTH otomatis dari isi data</b> kolom thblrek) — sesuai bulannya, tanpa unduh &amp;
                unggah manual. Data <b>bulan ini</b> dipakai Ceklis Evaluasi sebagai <b>DPM periode
                INI</b>; data <b>bulan lalu</b> otomatis jadi <b>pembanding</b> (menggantikan SOREK).
                Mengambil ulang bulan yang sama <b>mengganti</b> data lama (tidak dobel).
              </>
            ) : ebMode === "olapLama" ? (
              <>
                Data disusun jadi file Excel <b>OLAP Lama (DIL) — 89 kolom UPPERCASE</b>,
                persis file acuan <b>"DIL TNI POLRI ….xls"</b> (unduhan OLAP lama): kolom &amp;
                urutan sama persis — THBLREK · IDPEL · identitas · semua biaya RP… ·{" "}
                <b>RPPLN</b> (= RPPTL + RPMAT, dihitung) · stan LWBP/WBP/KVARH lengkap ·
                pemkwh/jamnyala · <b>blok DLPD 7 kolom</b> · JAMNYALA600/400. Isi disesuaikan
                dari data New AP2T: DLPD &amp; DLPD_LM = kolom dlpd; DLPD_FKM/KVARH/3BLN/
                JNSMUTASI/TGLBACA = teks aturan DLPD; FAKMKVARH apa adanya (kosong bila
                tak ada meter kVArh — seperti file acuan);
                pemkwh/jamnyala/pemkvarh dihitung bila API tidak mengirim. Nama file
                "OLAP LAMA &lt;BLTH&gt;.xlsx" (ditambah KOGOL bila difilter).{" "}
                {ebSumber === "idpel"
                  ? "Cocok untuk daftar idpel segmen tertentu (mis. DIL TNI/POLRI)."
                  : "Untuk segmen tertentu seperti DIL TNI/POLRI, gunakan mode Daftar idpel (kode segmen ada di kolom PEMDA, bukan kogol)."}
              </>
            ) : ebMode === "olap" ? (
              <>
                Data mentah <b>New AP2T</b> disusun jadi file Excel <b>"Monitoring Billing Detail" —
                86 kolom MURNI</b>, persis unduhan New AP2T (file acuan "kolom new ap2t.xlsx":
                kolom No · thblrek · idpel · nama · alamat · … · semua biaya RP… · stan LWBP/WBP/KVARH
                lengkap + _EXP · pemkwh_real/kwhmin_emin_reg/pemkwh/jamnyala/pemkvarh · kogol
                (kolom BY) · subkogol · pemda · … · msg), nilai apa adanya + format angka #,##0.
                Daya <b>s/d 30.000.000 VA</b> (SEMUA — mencakup pelanggan besar). File ditambah sheet{" "}
                <b>TOTAL</b> (jumlah baris + Σ rptag/rpptl/kWh per kolom) untuk cek silang.{" "}
                {ebSumber === "idpel"
                  ? "Cocok untuk mengambil data daftar idpel tertentu (mis. DIL segmen tertentu)."
                  : "Gabungkan dengan filter kogol multi-pilih (kolom BY data AP2T — nilainya hanya 0/1/2/3/4) untuk fokus ke golongan tertentu."}
              </>
            ) : (
              <>
                Data disusun jadi file Excel 57 kolom "pecahan kota" lalu terunduh — unggah manual
                lewat menu <b>Unggah Data</b> bila perlu.
              </>
            )}
          </p>
        </div>

        {/* langkah 4: ambil */}
        <div className="mt-3 flex flex-wrap items-center gap-2">
          {ebSumber === "filter" && (
            <button
              type="button"
              onClick={ebCek}
              disabled={ebRun}
              className="flex items-center gap-1.5 rounded-xl bg-white px-3.5 py-2.5 text-xs font-extrabold text-slate-600 ring-1 ring-slate-200 transition hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-50"
            >
              <Search className="h-4 w-4" />
              Cek Jumlah{!ebKogols.includes("SEMUA") && ebKogols.length ? " (sebelum kogol)" : ""}
            </button>
          )}
          <button
            type="button"
            onClick={ebAmbil}
            disabled={ebRun || !ebStat?.adaToken}
            className={
              "flex items-center gap-1.5 rounded-xl px-4 py-2.5 text-xs font-extrabold text-white transition hover:from-emerald-700 hover:to-green-700 disabled:cursor-not-allowed disabled:from-slate-300 disabled:to-slate-300 disabled:shadow-none shadow-lg disabled:shadow-none " +
              (ebMode === "olap"
                ? "bg-gradient-to-r from-amber-500 to-orange-600 shadow-amber-600/30 hover:from-amber-600 hover:to-orange-700"
                : ebMode === "olapLama"
                ? "bg-gradient-to-r from-rose-500 to-pink-600 shadow-rose-600/30 hover:from-rose-600 hover:to-pink-700"
                : "bg-gradient-to-r from-emerald-600 to-green-600 shadow-emerald-600/30")
            }
          >
            {ebMode === "db" ? <Database className="h-4 w-4" /> : <Download className="h-4 w-4" />}
            {ebMode === "db"
              ? "Mulai Ambil → Masuk Database"
              : ebMode === "olap"
              ? ebSumber === "idpel"
                ? `Cari & Unduh → Murni (${nf.format(ebIdpelList.length)} idpel)`
                : "Mulai Ambil → Unduh Murni (86 kolom)"
              : ebMode === "olapLama"
              ? ebSumber === "idpel"
                ? `Cari & Unduh → OLAP Lama (${nf.format(ebIdpelList.length)} idpel)`
                : "Mulai Ambil → Unduh OLAP Lama (89 kolom)"
              : "Mulai Ambil → Unduh Excel"}
          </button>
          {ebRun && (
            <button
              type="button"
              onClick={() => {
                ebStop.current = true;
              }}
              className="flex items-center gap-1.5 rounded-xl bg-gradient-to-r from-red-600 to-red-700 px-4 py-2.5 text-xs font-extrabold text-white shadow-lg shadow-red-600/30 transition hover:from-red-700 hover:to-red-800"
            >
              <XCircle className="h-4 w-4" />
              Stop
            </button>
          )}
        </div>

        {/* progres */}
        {(ebRun || ebPct > 0) && (
          <div className="mt-3">
            <div className="h-3 overflow-hidden rounded-full bg-slate-200">
              <div
                className="h-full rounded-full bg-gradient-to-r from-emerald-400 to-sky-500 transition-all"
                style={{ width: `${Math.min(100, Math.max(0, ebPct))}%` }}
              />
            </div>
            <p className="mt-1.5 text-center text-[10.5px] font-semibold text-slate-600">{ebTeks}</p>
          </div>
        )}

        {/* hasil selesai */}
        {ebDone && !ebRun && (
          <div className="mt-3 flex flex-wrap items-center gap-2 rounded-xl bg-emerald-50 p-3.5 ring-1 ring-emerald-200">
            <CheckCircle2 className="h-5 w-5 shrink-0 text-emerald-600" />
            {ebDone.file ? (
              <p className="min-w-[220px] flex-1 text-xs leading-relaxed text-emerald-900">
                <b>{nf.format(ebDone.n)} baris</b> berhasil diambil → file{" "}
                <code className="rounded bg-emerald-100 px-1.5 py-0.5 text-[10px] font-bold">{ebDone.file}</code>{" "}
                terunduh{" "}
                {ebMode === "olapLama" ? (
                  <>
                    (format <b>OLAP Lama — 89 kolom persis file DIL acuan</b>){ebDone.totRp !== undefined && ebDone.totKwh !== undefined ? (<>: Σ rptag <b>Rp {nf.format(ebDone.totRp)}</b> · Σ pemakaian <b>{nf.format(ebDone.totKwh)} kWh</b></>) : null}.
                  </>
                ) : ebMode === "olap" ? (
                  <>
                    (format <b>Murni New AP2T — 86 kolom persis file AP2T</b> + sheet <b>TOTAL</b>){ebDone.totRp !== undefined && ebDone.totKwh !== undefined ? (<>: Σ rptag <b>Rp {nf.format(ebDone.totRp)}</b> · Σ pemakaian <b>{nf.format(ebDone.totKwh)} kWh</b></>) : null}. Bisa
                    diunggah kembali lewat menu <b>Unggah Data</b> atau dipakai langsung.
                  </>
                ) : (
                  <>
                    (format 57 kolom "pecahan kota", semua STAN LWBP/WBP/KVARH).
                    Lanjut: menu <b>Unggah Data</b> → pilih jenis <b>DPM — periode INI</b>. Untuk pembanding bulan lalu: kembali ke menu ini, pilih bulan lalu, mode <b>MASUK DATABASE OTOMATIS</b>.
                  </>
                )}
              </p>
            ) : (
              <p className="min-w-[220px] flex-1 text-xs leading-relaxed text-emerald-900">
                <b>{nf.format(ebDone.n)} baris</b> otomatis <b>masuk database</b> sebagai{" "}
                <b>DPM — periode INI</b> dengan BLTH{" "}
                <code className="rounded bg-emerald-100 px-1.5 py-0.5 text-[10px] font-bold">{ebDone.blth}</code>{" "}
                (otomatis dari thblrek — sesuai bulannya; semua STAN LWBP/WBP/KVARH tersimpan).
                Lanjut: langsung <b>Ceklis Evaluasi</b> (pilih periode INI = bulan tersebut) atau cek menu <b>Data</b>.
                Ambil ulang bulan yang sama akan mengganti data ini.
              </p>
            )}
          </div>
        )}

        {/* log */}
        {ebLog.length > 0 && (
          <div className="mt-3 max-h-44 overflow-auto rounded-xl border border-slate-800 bg-slate-900 p-3 font-mono text-[10.5px] leading-relaxed whitespace-pre-wrap text-emerald-300">
            {ebLog.join("\n")}
          </div>
        )}

        {/* catatan cara kerja */}
        <details className="mt-3 rounded-xl bg-slate-50 ring-1 ring-slate-200">
          <summary className="cursor-pointer select-none px-4 py-2.5 text-[11px] font-extrabold text-slate-500">
            Cara kerja &amp; syarat (buka untuk detail)
          </summary>
          <div className="px-4 pb-3 text-[11px] leading-relaxed text-slate-600">
            <p className="mt-1">
              Server AP2T (<code className="rounded bg-slate-200 px-1 py-0.5 text-[10px]">newap2t.pln.co.id</code>)
              hanya dikenal di <b>jaringan internal PLN</b> — aplikasi ini (Vercel) tidak dapat
              menjangkaunya langsung. Karena itu menu ini memakai <b>jembatan browser</b>: tab
              AP2T yang Anda buka dari sini berisi userscript v1.7+ yang menjawab perintah
              aplikasi (postMessage, origin di-whitelist) dan mengambil data dengan hak
              akses <b>akun AP2T Anda sendiri</b>.
            </p>
            <ul className="mt-2 list-disc space-y-1 pl-5">
              <li>Userscript <b>v1.7+</b> harus terpasang (menu Ambil Data AP2T — v1.8 terbaru) — sekali saja per komputer.</li>
              <li>Tab AP2T harus <b>tetap terbuka</b> selama mengambil data (boleh di belakang tab).</li>
              <li>Buka aplikasi ini di browser/komputer yang sama &amp; berada di jaringan PLN.</li>
              <li>Token kedaluwarsa? Login ulang di tab AP2T, lalu klik "Mulai Ambil Data" lagi.</li>
              <li>Mode <b>MASUK DATABASE OTOMATIS</b>: data masuk sebagai DPM periode INI, BLTH otomatis dari thblrek — alur jadi <b>Login New AP2T → Ceklis Evaluasi</b> (tanpa unduh/unggah manual).</li>
              <li>Mode <b>Unduh Excel saja</b>: alur lama <b>Login New AP2T</b> → <b>Unggah Data</b> → <b>Ceklis Evaluasi</b>.</li>
              <li>Mode <b>Unduh Murni — New AP2T (86 kolom)</b>: format persis unduhan New AP2T / OLAP (kolom No · thblrek · idpel · … · kogol (kolom BY) · msg) — nilai murni, format angka #,##0, daya s/d 30.000.000 VA (SEMUA), plus sheet <b>TOTAL</b> (Σ per kolom biaya/kWh). Gabungkan dengan <b>filter kogol multi-pilih</b> (kolom BY data AP2T — nilainya hanya 0/1/2/3/4) untuk fokus ke golongan tertentu; kogol tidak bisa dikirim ke API sehingga difilter SETELAH data diambil — jika hasilnya 0, lihat baris <b>"Sebaran kogol"</b> di log proses: itu menampilkan nilai kogol yang benar-benar ada di data (baris dengan kogol kosong ikut terhitung), lalu coba nilai yang muncul di sana. Kolom pemkwh/jamnyala/pemkvarh/pemkwh_real dihitung otomatis dari data bila API tidak mengirimkannya.</li>
              <li>Mode <b>Unduh OLAP Lama — DIL (89 kolom)</b>: format persis unduhan OLAP lama (file acuan "DIL TNI POLRI ….xls") — 89 kolom UPPERCASE, identitas disimpan sebagai teks &amp; biaya/stan sebagai angka murni (format General) seperti acuan. <b>RPPLN = RPPTL + RPMAT</b> dihitung; <b>DLPD &amp; DLPD_LM</b> dari kolom dlpd AP2T; <b>DLPD_FKM / DLPD_KVARH / DLPD_3BLN / DLPD_JNSMUTASI / DLPD_TGLBACA</b> = teks aturan DLPD (3BLN diisi "&lt;= 50%" karena rata-rata 3 bulan tidak tersedia dari satu bulan data; JNSMUTASI otomatis "REKENING PECAHAN" bila dlpd = J); FAKMKVARH apa adanya (kosong bila tak ada meter kVArh — seperti file acuan). Nama file "OLAP LAMA &lt;BLTH&gt;.xlsx" (ditambah KOGOL bila difilter); untuk file DIL TNI/POLRI, ganti namanya sendiri atau gunakan mode Daftar idpel.</li>
              <li>Mode <b>Daftar idpel</b>: tempel banyak idpel → data dicari SATU PER SATU (paralel) → hasil digabung jadi satu Excel Murni (86 kolom + sheet TOTAL). Bentuk kueri diuji otomatis dengan idpel pertama (idpel teks/angka × unitup dari 5 digit awal idpel / SEMUA) lalu dikunci; idpel yang kosong dicoba ulang unitup SEMUA. Idpel yang tidak ditemukan dilaporkan di log. Wajib isi bulan rekening (satu bulan saja). Tidak tersedia untuk MASUK DATABASE (datanya sebagian — akan menimpa data bulan itu).</li>
            </ul>
          </div>
        </details>
      </section>
      )}

      {/* ================= AMBIL DATA AP2T (userscript) ================= */}
      {menu === "ap2t" && (
      <section className="mt-4 rounded-2xl border border-slate-200/80 bg-white/90 p-4 shadow-sm shadow-slate-900/5 backdrop-blur sm:p-5">
        {/* kepala */}
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2.5">
            <span className="flex h-9 w-9 items-center justify-center rounded-xl bg-gradient-to-br from-amber-500 to-orange-600 text-white shadow-md shadow-amber-600/25">
              <Zap className="h-4 w-4" />
            </span>
            <div className="leading-tight">
              <h3 className="text-sm font-extrabold tracking-tight text-slate-900">
                Ambil Data AP2T
              </h3>
              <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">
                Userscript Bulk Download · Monitoring Billing Detil
              </p>
            </div>
          </div>
          <span className="rounded-full bg-amber-50 px-2.5 py-1 text-[10px] font-extrabold text-amber-700 ring-1 ring-amber-200">
            v1.8
          </span>
        </div>

        <p className="mt-3 text-xs leading-relaxed text-slate-700">
          Pasang userscript ini di browser Anda untuk mengunduh{" "}
          <b className="font-extrabold">SEMUA baris Monitoring Billing Detil</b>{" "}
          dari AP2T sekaligus menjadi file Excel (format template{" "}
          <b className="font-extrabold">&ldquo;pecahan kota&rdquo;, 57 kolom</b>) —
          lengkap dengan <b className="font-extrabold">semua STAN: LWBP, WBP, dan KVARH</b>{" "}
          (STAN LALU / CABUT / PASANG / SAH per register), FAKTOR KWH/KVARH, DLPD,
          dan MSG. File hasilnya{" "}
          <b className="font-extrabold text-red-700">siap langsung diunggah</b> ke
          menu &ldquo;Unggah Data&rdquo; aplikasi ini (pilih jenis{" "}
          <b>DPM — periode INI</b>). Data bulan LALU tidak perlu diunggah — cukup
          ambil lewat menu <b>Login New AP2T</b> (mode MASUK DATABASE OTOMATIS):
          otomatis jadi pembanding di Ceklis Evaluasi.
        </p>

        {/* v1.8: kode proses tambahan */}
        <div className="mt-2.5 flex flex-wrap items-center gap-2 rounded-xl bg-amber-50 p-3 ring-1 ring-amber-200">
          <Zap className="h-4 w-4 shrink-0 text-amber-600" />
          <p className="min-w-[220px] flex-1 text-[11px] leading-relaxed text-amber-900">
            <b>BARU di v1.8 — kode proses tambahan:</b> 51BWGAI, 51BWGAR, 51BWGAM
            kini tersedia di dropdown kode proses — baik di panel userscript (halaman AP2T)
            maupun di menu <b>Login New AP2T</b> aplikasi ini (51BWGAP sudah tersedia sebelumnya).
            Pasang ulang userscript untuk memutakhirkan panelnya.
          </p>
        </div>

        {/* v1.7: bridge */}
        <div className="mt-2.5 flex flex-wrap items-center gap-2 rounded-xl bg-sky-50 p-3 ring-1 ring-sky-200">
          <LogIn className="h-4 w-4 shrink-0 text-sky-600" />
          <p className="min-w-[220px] flex-1 text-[11px] leading-relaxed text-sky-900">
            <b>BARU di v1.7 — mode JEMBATAN:</b> setelah terpasang, buka menu{" "}
            <b>Login New AP2T</b> di aplikasi ini. Tab AP2T yang dibuka dari sana akan
            melayani perintah aplikasi, sehingga pengambilan data bisa dijalankan
            <b> langsung dari aplikasi</b> (filter, progres, dan unduh Excel di sini)
            — tanpa mengoperasikan panel di halaman AP2T.
          </p>
        </div>

        {/* tombol unduh + salin */}
        <div className="mt-3 flex flex-wrap items-center gap-2">
          <a
            href="/ap2t-bulk-download.user.js"
            download="ap2t-bulk-download.user.js"
            className="flex items-center gap-1.5 rounded-xl bg-gradient-to-r from-amber-500 to-orange-600 px-4 py-2.5 text-xs font-extrabold text-white shadow-lg shadow-amber-600/30 transition hover:from-amber-600 hover:to-orange-700"
          >
            <Download className="h-4 w-4" />
            Unduh Userscript (.user.js)
          </a>
          <button
            type="button"
            onClick={salinSkripAp2t}
            className={
              "flex items-center gap-1.5 rounded-xl px-4 py-2.5 text-xs font-extrabold transition " +
              (ap2tSalin
                ? "bg-emerald-600 text-white shadow-lg shadow-emerald-600/25"
                : "bg-slate-900 text-white shadow-lg shadow-slate-900/20 hover:bg-slate-800")
            }
          >
            {ap2tSalin ? <CheckCircle2 className="h-4 w-4" /> : <FileSpreadsheet className="h-4 w-4" />}
            {ap2tSalin ? "Kode Tersalin!" : "Salin Kode Skrip"}
          </button>
          <a
            href="/ap2t-bulk-download.user.js"
            target="_blank"
            rel="noreferrer"
            className="flex items-center gap-1.5 rounded-xl bg-white px-4 py-2.5 text-xs font-extrabold text-slate-600 ring-1 ring-slate-200 transition hover:bg-slate-50"
          >
            <Search className="h-4 w-4" />
            Lihat Kode
          </a>
        </div>

        {/* langkah pasang & pakai */}
        <div className="mt-4 grid gap-3 lg:grid-cols-2">
          <div className="rounded-xl bg-slate-50 p-3.5 ring-1 ring-slate-200">
            <p className="text-[10px] font-extrabold uppercase tracking-wider text-slate-500">
              Langkah Pemasangan
            </p>
            <ol className="mt-2 space-y-2 text-xs leading-relaxed text-slate-700">
              <li className="flex gap-2">
                <span className="flex h-5 w-5 shrink-0 items-center justify-center rounded-lg bg-amber-100 text-[10px] font-black text-amber-700">1</span>
                <span>
                  Pasang ekstensi <b>Tampermonkey</b> di browser
                  (<a className="font-bold text-sky-600 underline decoration-dotted hover:text-sky-800" href="https://www.tampermonkey.net/" target="_blank" rel="noreferrer">tampermonkey.net</a>{" "}
                  — tersedia untuk Chrome, Edge, dan Firefox; Violentmonkey juga bisa).
                </span>
              </li>
              <li className="flex gap-2">
                <span className="flex h-5 w-5 shrink-0 items-center justify-center rounded-lg bg-amber-100 text-[10px] font-black text-amber-700">2</span>
                <span>
                  Klik <b>Unduh Userscript</b> di atas. Bila Tampermonkey belum
                  muncul, klik <b>Lihat Kode</b> → tekan{" "}
                  <b>Ctrl+S</b> simpan sebagai file <code className="rounded bg-slate-200 px-1 py-0.5 text-[10px]">ap2t-bulk-download.user.js</code>,
                  lalu buka file itu dari browser.
                </span>
              </li>
              <li className="flex gap-2">
                <span className="flex h-5 w-5 shrink-0 items-center justify-center rounded-lg bg-amber-100 text-[10px] font-black text-amber-700">3</span>
                <span>
                  Halaman instalasi Tampermonkey terbuka → tekan tombol{" "}
                  <b>Install</b>. Selesai — skrip aktif otomatis di{" "}
                  <code className="rounded bg-slate-200 px-1 py-0.5 text-[10px]">newap2t.pln.co.id</code> dan{" "}
                  <code className="rounded bg-slate-200 px-1 py-0.5 text-[10px]">ap2t.pln.co.id</code>.
                </span>
              </li>
            </ol>
          </div>
          <div className="rounded-xl bg-slate-50 p-3.5 ring-1 ring-slate-200">
            <p className="text-[10px] font-extrabold uppercase tracking-wider text-slate-500">
              Langkah Pemakaian di AP2T
            </p>
            <ol className="mt-2 space-y-2 text-xs leading-relaxed text-slate-700">
              <li className="flex gap-2">
                <span className="flex h-5 w-5 shrink-0 items-center justify-center rounded-lg bg-sky-100 text-[10px] font-black text-sky-700">4</span>
                <span>
                  Login ke AP2T seperti biasa dan lakukan{" "}
                  <b>satu kali pencarian</b> di menu Monitoring Billing Detil —
                  token &amp; filter terisi <b>otomatis</b> (titik hijau menyala).
                </span>
              </li>
              <li className="flex gap-2">
                <span className="flex h-5 w-5 shrink-0 items-center justify-center rounded-lg bg-sky-100 text-[10px] font-black text-sky-700">5</span>
                <span>
                  Atur filter (semuanya dropdown): <b>unitup multi-pilih</b>{" "}
                  (51670–51675), <b>kode proses</b> (11 pilihan), tarif, daya,
                  posting billing, bulan rekening. Klik{" "}
                  <b>&ldquo;Cek jumlah&rdquo;</b> dulu bila ingin tahu total baris.
                </span>
              </li>
              <li className="flex gap-2">
                <span className="flex h-5 w-5 shrink-0 items-center justify-center rounded-lg bg-sky-100 text-[10px] font-black text-sky-700">6</span>
                <span>
                  Klik <b>&ldquo;Mulai unduh&rdquo;</b> — unduhan berjalan{" "}
                  <b>paralel</b> (bisa diatur 1–16), ada progres &amp; sisa waktu.
                  Hasil: 1 file Excel per unitup. Bila token kedaluwarsa, login
                  ulang lalu klik <b>&ldquo;Lanjutkan&rdquo;</b>.
                </span>
              </li>
            </ol>
          </div>
        </div>

        {/* info chips */}
        <div className="mt-4 flex flex-wrap gap-1.5">
          {[
            "57 kolom template pecahan kota",
            "Semua STAN: LWBP + WBP + KVARH",
            "Token otomatis (tanpa salin-tempel)",
            "Paralel 1–16 unduhan",
            "Riwayat filter & unitup",
            "Batas Excel 1.048.575 baris",
            "Output XLSX atau CSV",
          ].map((t) => (
            <span
              key={t}
              className="rounded-lg bg-emerald-50 px-2.5 py-1.5 text-[10px] font-bold text-emerald-800 ring-1 ring-emerald-200"
            >
              {t}
            </span>
          ))}
        </div>

        {/* catatan penting */}
        <div className="mt-3 flex gap-2 rounded-xl bg-sky-50 p-3 ring-1 ring-sky-200">
          <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-sky-600" />
          <p className="text-[11px] leading-relaxed text-sky-900">
            Skrip ini hanya berjalan di halaman <b>AP2T (pln.co.id)</b> dan mengambil
            data sesuai <b>hak akses akun login AP2T Anda</b> — tidak mengubah,
            menghapus, atau mengirim data ke mana pun selain komputer Anda.
            Alur lengkap: <b>Ambil Data AP2T</b> (unduh Excel) →{" "}
            <b>Unggah Data</b> (upload ke aplikasi ini) →{" "}
            <b>Ceklis Evaluasi</b> (bandingkan data bulan lalu vs DPM ini).
          </p>
        </div>

        {/* pratinjau metadata skrip */}
        <details className="mt-3 rounded-xl bg-slate-900 ring-1 ring-slate-800">
          <summary className="cursor-pointer select-none px-4 py-2.5 text-[11px] font-extrabold text-emerald-300">
            Pratinjau kode (metadata userscript)
          </summary>
          <pre className="overflow-x-auto px-4 pb-3 text-[10px] leading-relaxed text-slate-300">
{`// ==UserScript==
// @name         AP2T Bulk Download – Monitoring Billing Detil
// @namespace    ap2t-billing-bulk
// @version      1.8
// @description  Unduh SEMUA baris Monitoring Billing Detil AP2T
//               → Excel (.xlsx) format template (pecahan kota),
//               paralel & cepat, token OTOMATIS. SEMUA filter berupa
//               dropdown: unitup, kode proses, tarif, daya, posting.
// @match        https://newap2t.pln.co.id/*
// @match        https://ap2t.pln.co.id/*
// @noframes
// @run-at       document-start
// @grant        none
// ==/UserScript==`}
          </pre>
        </details>
      </section>
      )}

      {/* ================= UPLOAD (minimalis, satu baris) ================= */}
      {menu === "unggah" && (
      <section className="mt-4 rounded-2xl border border-slate-200/80 bg-white/90 p-4 shadow-sm shadow-slate-900/5 backdrop-blur sm:p-5">
        <div className="flex flex-wrap items-center gap-2">
          <span className="mr-1 flex h-9 w-9 items-center justify-center rounded-xl bg-gradient-to-br from-blue-600 to-sky-500 text-white shadow-md shadow-blue-600/25">
            <UploadCloud className="h-4 w-4" />
          </span>
          <div className="mr-2 leading-tight">
            <p className="text-sm font-extrabold tracking-tight text-slate-900">Unggah Data</p>
            <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">DPM / OLAP — otomatis atau pilih manual</p>
          </div>

          {/* BLTH */}
          <div className="relative w-44">
            <CalendarDays className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" />
            <select
              value={blth}
              disabled={locked}
              onChange={(e) => setBlth(e.target.value)}
              className="w-full appearance-none rounded-xl border-2 border-slate-200 bg-slate-50 py-2.5 pl-9 pr-8 text-xs font-bold text-slate-800 outline-none transition focus:border-slate-500 focus:bg-white disabled:cursor-not-allowed"
            >
              {monthsUp.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>
            <ChevronDown className="pointer-events-none absolute right-2.5 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" />
          </div>

          {/* JENIS: otomatis, atau paksa DPM — pilihan SOREK dihapus
              (data bulan lalu diambil lewat Login New AP2T) */}
          <div className="relative w-56">
            <Filter className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" />
            <select
              value={jenisPilih}
              disabled={locked}
              onChange={(e) => setJenisPilih(e.target.value as JenisPilih)}
              className="w-full appearance-none rounded-xl border-2 border-slate-200 bg-slate-50 py-2.5 pl-9 pr-8 text-xs font-bold text-slate-800 outline-none transition focus:border-slate-500 focus:bg-white disabled:cursor-not-allowed"
              title="Jenis data — file OLAP Monitoring Billing Detail dipakai sebagai DPM periode INI (pilih DPM bila otomatis salah kenal); data bulan lalu: ambil lewat Login New AP2T"
            >
              <option value="otomatis">Jenis: Otomatis</option>
              <option value="DPM">DPM — periode INI</option>
            </select>
            <ChevronDown className="pointer-events-none absolute right-2.5 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" />
          </div>
          <div
            role="button"
            tabIndex={0}
            onClick={() => !locked && fileInputRef.current?.click()}
            onKeyDown={(e) => {
              if (e.key === "Enter" && !locked) fileInputRef.current?.click();
            }}
            onDragOver={(e) => {
              e.preventDefault();
              setDragging(true);
            }}
            onDragLeave={() => setDragging(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragging(false);
              pickFile(e.dataTransfer.files?.[0] ?? null);
            }}
            className={
              "flex h-[42px] min-w-[240px] flex-1 cursor-pointer items-center gap-2 rounded-xl border-2 border-dashed px-3 text-xs font-bold transition " +
              (dragging
                ? "border-emerald-500 bg-emerald-50/60 text-emerald-700"
                : file
                ? "border-emerald-300 bg-emerald-50/40 text-slate-700"
                : "border-slate-300 bg-slate-50/60 text-slate-500 hover:border-slate-400")
            }
          >
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls"
              className="hidden"
              onChange={(e) => pickFile(e.target.files?.[0] ?? null)}
            />
            {file ? (
              <>
                <FileSpreadsheet className="h-4 w-4 shrink-0 text-emerald-600" />
                <span className="min-w-0 flex-1 truncate">{file.name}</span>
                <span className="shrink-0 text-[10px] font-semibold text-slate-400">
                  {fmtSize(file.size)}
                </span>
                <button
                  type="button"
                  disabled={locked}
                  onClick={(e) => {
                    e.stopPropagation();
                    pickFile(null);
                  }}
                  className="rounded-lg p-1 text-slate-400 transition hover:bg-red-50 hover:text-red-500 disabled:opacity-40"
                  aria-label="Hapus pilihan file"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </>
            ) : (
              <>
                <UploadCloud className="h-4 w-4 shrink-0" />
                <span>Tarik file Excel ke sini / klik memilih (DPM / OLAP)</span>
              </>
            )}
          </div>

          {/* tombol unggah */}
          <button
            type="button"
            onClick={doUpload}
            disabled={!siap || !file || locked}
            className="flex h-[42px] items-center gap-2 rounded-xl bg-gradient-to-r from-emerald-600 to-teal-500 px-5 text-xs font-extrabold text-white shadow-lg shadow-emerald-600/25 transition hover:from-emerald-700 hover:to-teal-600 disabled:cursor-not-allowed disabled:from-slate-300 disabled:to-slate-300 disabled:shadow-none"
          >
            {locked ? (
              <>
                <Loader2 className="h-4 w-4 animate-spin" />
                {pct}%
              </>
            ) : (
              <>
                <UploadCloud className="h-4 w-4" />
                Unggah
              </>
            )}
          </button>

          {/* catatan: data bulan lalu lewat Login New AP2T (pengganti upload SOREK) */}
          <span className="flex h-[42px] items-center gap-1.5 rounded-xl border border-slate-200 bg-sky-50/60 px-3 text-[11px] font-bold text-sky-700">
            <LogIn className="h-3.5 w-3.5 text-sky-600" />
            Data bulan lalu? → Login New AP2T
          </span>

          {/* contoh format DPM/OLAP (Monitoring Billing Detail, 86 kolom,
              semua stan LWBP + WBP + KVARH) */}
          <a
            href="/templates/contoh-dpm-olap.xlsx"
            download
            className="flex h-[42px] items-center gap-1.5 rounded-xl border border-slate-200 px-3 text-[11px] font-bold text-slate-600 transition hover:bg-slate-50"
          >
            <FileDown className="h-3.5 w-3.5 text-sky-600" />
            Contoh DPM/OLAP
          </a>
        </div>

        {/* panduan format file yang didukung */}
        <details className="mt-3 rounded-xl bg-slate-50 ring-1 ring-slate-200">
          <summary className="cursor-pointer select-none px-3 py-2 text-[11px] font-extrabold text-slate-600">
            Format file yang didukung — klik untuk melihat
          </summary>
          <div className="space-y-1.5 px-3 pb-3 text-[11px] leading-relaxed text-slate-600">
            <p>
              <span className="font-extrabold text-emerald-700">Data bulan LALU (pengganti SOREK)</span> —
              tidak perlu diunggah lagi: ambil lewat menu <b>Login New AP2T</b> dengan mode{" "}
              <b>MASUK DATABASE OTOMATIS</b> (pilih bulan lalu) — otomatis jadi pembanding evaluasi.
              File SOREK lama (BLTH/BTH, IDPEL, TARIF, DAYA, JAMNYALA, PEMKWH) tetap dikenali bila diunggah.
            </p>
            <p>
              <span className="font-extrabold text-sky-700">DPM lama</span> (rek NOP AMR) — kolom BLTH,
              IDPEL, NOPEL, NAMA, UNITUP, SLALWBP, LWBPCABUT, LWBPPASANG, SAHLWBP, LWBPPAKAI, DLPD.
            </p>
            <p>
              <span className="font-extrabold text-sky-700">Monitoring DPM Detail</span> (56 kolom) —
              THBLREK, SLALWBP, SAHLWBP_CABUT, SLALWBP_PASANG, SAHLWBP, PEMKWH.
            </p>
            <p>
              <span className="font-extrabold text-blue-700">Monitoring Billing Detail / OLAP</span> (86 kolom) —
              BARU: hasil download OLAP; memuat SEMUA STAN LWBP + WBP + KVARH
              (SLALWBP/SAHLWBP, SLAWBP/SAHWBP, SLAKVARH/SAHKVARH), KWHLWBP/KWHWBP, PEMKVARH,
              DLPD lengkap, MSG, FAKM.
            </p>
            <p className="rounded-lg bg-amber-50 px-2.5 py-1.5 font-semibold text-amber-800 ring-1 ring-amber-200">
              File OLAP memuat JAMNYALA + PEMKWH sehingga otomatis dikenali sebagai SOREK.
              Bila file itu dipakai sebagai DPM periode INI, pilih “DPM — periode INI” pada pilihan jenis.
              Pelanggan 1 FASA: stan yang dievaluasi = LWBP (WBP/KVARH tampil sebagai kolom informasi).
            </p>
          </div>
        </details>

        {/* progres */}
        {phase === "uploading" && (
          <div className="mt-3">
            <div className="flex items-center justify-between text-[10px] font-bold">
              <span className="text-slate-500">{upLabel}</span>
              <span className="text-emerald-700">{pct < 100 ? `${pct}%` : "sebentar…"}</span>
            </div>
            <div className="p-track mt-1.5">
              {pct < 100 ? (
                <div className="p-fill" style={{ width: `${pct}%` }} />
              ) : (
                <div className="p-shim" />
              )}
            </div>
          </div>
        )}

        {/* hasil sukses: ringkas satu baris per sheet */}
        {phase === "done" && result?.ok && (
          <div className="mt-3 rounded-xl bg-emerald-50 px-3 py-2.5 ring-1 ring-emerald-200">
            <p className="flex items-center gap-2 text-xs font-extrabold text-emerald-800">
              <CheckCircle2 className="h-4 w-4 shrink-0" />
              Tersimpan — {(result.sheets ?? []).length} sheet ·{" "}
              {nf.format((result.sheets ?? []).reduce((a, s) => a + s.rowCount, 0))} baris ·{" "}
              {(durasi / 1000).toFixed(1)} dtk
            </p>
            <div className="mt-1 space-y-0.5">
              {(result.sheets ?? []).map((s, i) => (
                <div key={i} className="space-y-0.5">
                  <p className="text-[10px] font-semibold text-emerald-700">
                    {s.jenis} · sheet &ldquo;{s.sheet}&rdquo; · BLTH {blthLabel(s.blth)} ·{" "}
                    {nf.format(s.rowCount)} baris
                    {s.issues.length > 0 ? ` · ${s.issues.length} catatan` : ""}
                  </p>
                  {s.issues.slice(0, 4).map((it, ii) => (
                    <p
                      key={ii}
                      className="text-[10px] font-medium leading-relaxed text-emerald-600/90"
                    >
                      · {it}
                    </p>
                  ))}
                </div>
              ))}
            </div>
          </div>
        )}

        {/* hasil gagal */}
        {phase === "error" && result && (
          <div className="mt-3 flex items-center gap-2 rounded-xl bg-red-50 px-3 py-2.5 ring-1 ring-red-200">
            <XCircle className="h-4 w-4 shrink-0 text-red-600" />
            <p className="text-[11px] font-bold text-red-700">{result.error}</p>
          </div>
        )}
      </section>
      )}

      {/* efek css halaman ini */}
      <style>{`
@keyframes shimmerBar {
  0% { background-position: -1.5rem 0; }
  100% { background-position: 1.5rem 0; }
}
.p-track { height: 0.5rem; border-radius: 9999px; background: #f1f5f9; overflow: hidden; }
.p-fill { height: 100%; border-radius: 9999px; background: linear-gradient(90deg, #10b981, #0d9488); transition: width 0.35s ease; }
.p-shim {
  height: 100%; width: 100%; border-radius: 9999px;
  background: linear-gradient(90deg, #e2e8f0 25%, #a7f3d0 50%, #e2e8f0 75%);
  background-size: 1.5rem 100%;
  animation: shimmerBar 1s linear infinite;
}
`}</style>

      {/* notifikasi toast */}
      <Toaster position="top-right" richColors closeButton />
    </div>
  );
}
