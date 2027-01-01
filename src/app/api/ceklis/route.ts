import { NextRequest, NextResponse } from "next/server";
import { createClient } from "@supabase/supabase-js";

export const dynamic = "force-dynamic";
export const runtime = "nodejs";
export const maxDuration = 60;

/* ============================================================
   API CEKLIS EVALUASI — level UP3
   GET ?lalu=YYYYMM&ini=YYYYMM

   Rumus PERSIS sheet EVALUASI file Excel
   "CEK DPM F2 v1.0" (SOREK = periode LALU, DPM = periode INI):

   KWH EMIN            = DAYA * 40 / 1000
   KWH INI             = MAX(KWH, KWH EMIN)
   CEK STAN LALU INI   = IF(STAN INI >= STAN LALU, "BENAR", "TERBALIK")
   DAYA LALU           = VLOOKUP(IDPEL, SOREK, DAYA)      <- dari Sorek
   KWH LALU            = IFERROR(VLOOKUP(IDPEL, SOREK, PEMKWH), 0)
   JN LALU             = KWH LALU / DAYA LALU * 1000
   JN REAL             = KWH / DAYA * 1000
   GAP                 = KWH INI - KWH LALU
   PROSENTASE          = IFERROR(GAP / KWH LALU, 0)
   CEK PECAHAN         = IF(AND(DLPD="J REKENING PECAHAN", STAN PASANG=STAN CABUT), "PD",
                        IF(AND(DLPD="J REKENING PECAHAN", STAN PASANG<>STAN CABUT), "GAMET", " "))
   GAP EMIN            = KWH INI - KWH EMIN
   PD BONGKAR PASANG   = STAN PASANG - STAN CABUT
   STAN PASANG GAMET ≠0= IF(STAN PASANG > 0, "SALAH", "BENAR")
   PECAHAN VS INI      = SALAH bila STAN CABUT < STAN LALU ATAU
                         STAN INI < STAN PASANG; selain itu BENAR
                         (baris tanpa stan cabut tidak diuji aturan 1)

   Sumber data:
   - DPM INI : tabel dpm_uploads (jenis DPM, blth = periode INI)
     Mendukung 3 format DPM:
     · lama (rek NOP AMR): STAN LALU=SLALWBP, CABUT=LWBPCABUT,
       PASANG=LWBPPASANG, INI=SAHLWBP, KWH=LWBPPAKAI, ada DLPD/DLPD_LM
     · baru (Monitoring DPM Detail): CABUT=SAHLWBP_CABUT,
       PASANG=SLALWBP_PASANG, KWH=PEMKWH; tanpa kolom DLPD →
       diturunkan: cabut/pasang > 0 = J REKENING PECAHAN,
       stan ini < stan lalu = L STAND METER MUNDUR
     · OLAP (Monitoring Billing Detail, 86 kolom): punya semua stan
       LWBP + WBP + KVARH (SLAWBP/SAHWBP/SLAKVARH/SAHKVARH), KWHWBP,
       PEMKVARH, FAKM(→FKMKWH), DLPD lengkap dari OLAP, dan MSG.
       Semua stan diambil — pelanggan 1 FASA dievaluasi dari stan LWBP.
   - SOREK   : tabel sorek_rows (blth = periode LALU) via RPC
               sorek_lookup(blth, idpels[]) per kelompok 500 IDPEL.
               Bila IDPEL tidak ada di SOREK (menu unggah SOREK sudah
               dihapus), pembanding diambil dari data DPM bulan LALU
               (kolom DAYA + LWBPPAKAI) — hasil Login New AP2T
   ============================================================ */

const MAX_DPM_UPLOADS = 80; // baris luar dpm_uploads yang dibaca
const MAX_ROWS = 20000; // baris ceklis maksimum yang diproses
const BATCH = 500; // IDPEL per panggilan RPC

function num(v: unknown): number {
  const n = Number(String(v ?? "").replace(/[^\d.-]/g, ""));
  return Number.isFinite(n) ? n : 0;
}

function txt(v: unknown): string {
  return String(v ?? "").replace(/\s+/g, " ").trim();
}

/* kode proses 51BWGxx dari data: AP2T 57 kolom menyimpan KDPROSES =
   karakter pertama suffix + KDKELOMPOK = karakter kedua ("SK" = S+K);
   OLAP menyimpan kode lengkap di kolom KDPROSESKLP */
function kodeProsesOf(r: Record<string, unknown>): string {
  let k = txt(r["KDPROSES"]) || txt(r["KDPROSESKLP"]);
  if (!k) return "";
  k = k.toUpperCase().replace(/^51BWG/, "").trim();
  const g = txt(r["KDKELOMPOK"]).toUpperCase();
  if (g && k.length === 1) k = k + g;
  return k;
}

function getSupabase() {
  const url = process.env.NEXT_PUBLIC_SUPABASE_URL;
  const key =
    process.env.SUPABASE_SERVICE_ROLE_KEY ||
    process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY;
  if (!url || !key) {
    throw new Error("Environment variable Supabase belum diisi.");
  }
  return createClient(url, key);
}

type Sor = { idpel: string; daya: number | null; jamnyala: number | null; pemkwh: number | null };

type CeklisRow = {
  idpel: string;
  nama: string;
  unitup: string;
  tarif: string;
  fasa: string; // "1 FASA" / "3 FASA" (ada meter kVArh)
  daya: number;
  fk: number;
  stanLalu: number; // LWBP
  stanCabut: number; // LWBP (bongkar)
  stanPasang: number; // LWBP (pasang meter baru)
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

export async function GET(req: NextRequest) {
  try {
    const sp = req.nextUrl.searchParams;
    const lalu = sp.get("lalu") ?? "";
    const ini = sp.get("ini") ?? "";
    const kode = (sp.get("kode") ?? "").trim().toUpperCase();
    if (!/^\d{6}$/.test(lalu) || !/^\d{6}$/.test(ini)) {
      return NextResponse.json(
        { ok: false, rows: [], error: "Parameter lalu/ini wajib format YYYYMM." },
        { status: 400 }
      );
    }

    const supabase = getSupabase();

    /* ---------- 1. baris DPM periode INI ---------- */
    const { data: dpmUps, error: errDpm } = await supabase
      .from("dpm_uploads")
      .select("id, filename, data")
      .eq("blth", ini)
      .eq("jenis", "DPM")
      .order("id", { ascending: true })
      .limit(MAX_DPM_UPLOADS);
    if (errDpm) {
      return NextResponse.json(
        { ok: false, rows: [], error: "DPM: " + String(errDpm.message) },
        { status: 500 }
      );
    }

    /* peta IDPEL -> baris; upload terbaru (id besar) menimpa yang lama */
    const dpmMap = new Map<string, Record<string, unknown>>();
    let dpmBaris = 0;
    for (const u of dpmUps ?? []) {
      const arr = Array.isArray(u.data) ? (u.data as Record<string, unknown>[]) : [];
      for (const r of arr) {
        const idpel = txt(r["IDPEL"]);
        if (!idpel) continue;
        dpmBaris += 1;
        if (dpmMap.size >= MAX_ROWS && !dpmMap.has(idpel)) continue;
        dpmMap.set(idpel, r);
      }
    }
    if (dpmMap.size === 0) {
      return NextResponse.json(
        {
          ok: false,
          rows: [],
          error:
            "Belum ada data DPM untuk periode INI. Unggah dulu file DPM periode ini — rek NOP AMR, Monitoring DPM Detail, atau OLAP Monitoring Billing Detail (pilih jenis \"DPM — periode INI\" saat unggah).",
        },
        { status: 400 }
      );
    }

    /* ---------- 1b. filter kode proses (opsional) ---------- */
    if (kode && kode !== "SEMUA") {
      const sufiks = kode.replace(/^51BWG/, "");
      for (const [idpel, r] of Array.from(dpmMap)) {
        if (kodeProsesOf(r) !== sufiks) dpmMap.delete(idpel);
      }
      if (dpmMap.size === 0) {
        return NextResponse.json(
          {
            ok: false,
            rows: [],
            error: `Tidak ada data DPM periode INI dengan kode proses ${kode}. Kode proses diambil dari kolom KDPROSES data AP2T / OLAP — pastikan data diambil dengan filter kode proses yang sesuai.`,
          },
          { status: 400 }
        );
      }
    }

    /* ---------- 2. sorek periode LALU (RPC per kelompok) ---------- */
    const idpels = Array.from(dpmMap.keys());
    const sorekMap = new Map<string, Sor>();
    for (let i = 0; i < idpels.length; i += BATCH) {
      const batch = idpels.slice(i, i + BATCH);
      const { data: sor, error: errSor } = await supabase.rpc("sorek_lookup", {
        p_blth: lalu,
        p_idpels: batch,
      });
      if (errSor) {
        return NextResponse.json(
          { ok: false, rows: [], error: "SOREK: " + String(errSor.message) },
          { status: 500 }
        );
      }
      for (const s of (sor ?? []) as Sor[] ) {
        sorekMap.set(s.idpel, s);
      }
    }

    /* ---------- 2b. data DPM bulan LALU (fallback pembanding) ----------
       Menu unggah SOREK sudah dihapus — data bulan lalu cukup
       diambil lewat Login New AP2T (masuk database sebagai DPM,
       BLTH = bulan lalu). Untuk IDPEL yang tidak ada di sorek_rows,
       DAYA LALU & KWH LALU diambil dari baris DPM bulan lalu
       (kolom DAYA dan LWBPPAKAI/PEMKWH). Query hanya bila perlu. */
    const dpmLaluMap = new Map<string, { daya: number; kwh: number }>();
    let pakaiDpmLalu = 0;
    if (idpels.some((i) => !sorekMap.has(i))) {
      const { data: dpmLaluUps, error: errDpmLalu } = await supabase
        .from("dpm_uploads")
        .select("id, data")
        .eq("blth", lalu)
        .eq("jenis", "DPM")
        .order("id", { ascending: true })
        .limit(MAX_DPM_UPLOADS);
      if (errDpmLalu) {
        return NextResponse.json(
          { ok: false, rows: [], error: "DPM LALU: " + String(errDpmLalu.message) },
          { status: 500 }
        );
      }
      for (const u of dpmLaluUps ?? []) {
        const arr = Array.isArray(u.data) ? (u.data as Record<string, unknown>[]) : [];
        for (const r of arr) {
          const idpelLalu = txt(r["IDPEL"]);
          if (!idpelLalu) continue;
          dpmLaluMap.set(idpelLalu, {
            daya: num(r["DAYA"]),
            kwh: num(r["LWBPPAKAI"] || r["PEMKWH"]),
          });
        }
      }
    }

    /* ---------- 3. hitung rumus EVALUASI per baris DPM ---------- */
    const rows: CeklisRow[] = [];
    for (const [idpel, r] of dpmMap) {
      /* kolom sesuai posisi file DPM — format lama (rek NOP AMR), format
         baru (Monitoring DPM Detail), maupun OLAP (Monitoring Billing Detail) */
      const daya = num(r["DAYA"]);
      const kwh = num(r["LWBPPAKAI"] || r["PEMKWH"]); // lama: LWBPPAKAI, baru: PEMKWH
      const stanLalu = num(r["SLALWBP"]);
      const stanCabut = num(r["LWBPCABUT"] || r["SAHLWBP_CABUT"]); // lama / baru
      const stanPasang = num(r["LWBPPASANG"] || r["SLALWBP_PASANG"]); // lama / baru
      const stanIni = num(r["SAHLWBP"]);

      /* stan WBP + KVARH (format OLAP Monitoring Billing Detail);
         pelanggan 1 FASA nilainya 0 — evaluasi tetap pakai stan LWBP */
      const stanWbpLalu = num(r["SLAWBP"]);
      const stanWbpIni = num(r["SAHWBP"]);
      const kwhWbp = num(r["KWHWBP"]);
      const stanKvarhLalu = num(r["SLAKVARH"]);
      const stanKvarhIni = num(r["SAHKVARH"]);
      const pemkvarh = num(r["PEMKVARH"] || r["KELBKVARH"]);
      /* 3 FASA bila ada meter kVArh (stan kvarh terisi) */
      const fasa =
        stanKvarhIni > 0 || stanKvarhLalu > 0 || num(r["SAHKVARH_CABUT"]) > 0
          ? "3 FASA"
          : "1 FASA";
      const msg = txt(r["MSG"]);

      /* DLPD: file lama punya kolomnya; format baru diturunkan dari data */
      let dlpd = txt(r["DLPD"]);
      if (!dlpd) {
        if (stanCabut > 0 || stanPasang > 0) dlpd = "J REKENING PECAHAN";
        else if (stanIni > 0 && stanIni < stanLalu) dlpd = "L STAND METER MUNDUR";
      }
      const dlpdLm = txt(r["DLPD_LM"]);

      const kwhEmin = (daya * 40) / 1000; // N: =G*40/1000
      const kwhIni = Math.max(kwh, kwhEmin); // O: =MAX(M:N)
      const cekStan = stanIni >= stanLalu ? "BENAR" : "TERBALIK"; // R

      const sor = sorekMap.get(idpel) ?? null;
      let dayaLalu = sor && sor.daya != null ? num(sor.daya) : null; // S
      let kwhLalu = sor && sor.pemkwh != null ? num(sor.pemkwh) : 0; // T
      if (!sor) {
        /* fallback pembanding: data DPM bulan lalu (Login New AP2T) */
        const dl = dpmLaluMap.get(idpel);
        if (dl) {
          dayaLalu = dl.daya;
          kwhLalu = dl.kwh;
          pakaiDpmLalu += 1;
        }
      }
      const jnLalu = dayaLalu && dayaLalu > 0 ? (kwhLalu / dayaLalu) * 1000 : null; // U
      const jnReal = daya > 0 ? (kwh / daya) * 1000 : null; // W

      const gap = kwhIni - kwhLalu; // X: =O-T
      const prosentase = kwhLalu !== 0 ? gap / kwhLalu : 0; // Y: IFERROR(X/T,0)

      const cekPecahan =
        dlpd === "J REKENING PECAHAN"
          ? stanPasang === stanCabut
            ? "PD"
            : "GAMET"
          : ""; // Z

      rows.push({
        idpel,
        nama: txt(r["NAMA"]),
        unitup: txt(r["UNITUP"]),
        tarif: txt(r["TARIF"] ?? r["TARIP"]),
        fasa,
        daya,
        fk: num(r["FKMKWH"]),
        stanLalu,
        stanCabut,
        stanPasang,
        stanIni,
        kwh,
        stanWbpLalu,
        stanWbpIni,
        kwhWbp,
        stanKvarhLalu,
        stanKvarhIni,
        pemkvarh,
        msg,
        kwhEmin,
        kwhIni,
        dlpdLm,
        dlpd,
        cekStan,
        dayaLalu,
        kwhLalu,
        jnLalu,
        jnReal,
        gap,
        prosentase,
        cekPecahan,
        gapEmin: kwhIni - kwhEmin, // AA: =O-N
        pdBongkar: stanPasang - stanCabut, // AB: =K-J
        stanGamet: stanPasang > 0 ? "SALAH" : "BENAR", // AC
        // AD — PECAHAN VS INI:
        //   1. STAN CABUT < STAN LALU  -> SALAH
        //   2. STAN INI  < STAN PASANG -> SALAH
        // Aturan 1 hanya diuji bila ada stan cabut / baris rekening pecahan;
        // baris normal (cabut = 0) tidak ikut diuji agar tidak semua tertandai SALAH.
        pecahanVsIni:
          ((stanCabut > 0 || dlpd === "J REKENING PECAHAN") && stanCabut < stanLalu) ||
          stanIni < stanPasang
            ? "SALAH"
            : "BENAR", // AD
      });
    }

    const ringkasan = {
      total: rows.length,
      benar: rows.filter((x) => x.cekStan === "BENAR").length,
      terbalik: rows.filter((x) => x.cekStan === "TERBALIK").length,
      pd: rows.filter((x) => x.cekPecahan === "PD").length,
      gamet: rows.filter((x) => x.cekPecahan === "GAMET").length,
      gametSalah: rows.filter((x) => x.stanGamet === "SALAH").length,
      vsIniSalah: rows.filter((x) => x.pecahanVsIni === "SALAH").length,
      tanpaSorek: rows.filter((x) => x.dayaLalu === null).length,
      fasa1: rows.filter((x) => x.fasa === "1 FASA").length,
      fasa3: rows.filter((x) => x.fasa === "3 FASA").length,
      wbp: rows.filter((x) => x.stanWbpLalu > 0 || x.stanWbpIni > 0).length,
      kvarh: rows.filter((x) => x.stanKvarhLalu > 0 || x.stanKvarhIni > 0).length,
      msg: rows.filter((x) => x.msg !== "" && x.msg !== "0").length,
    };

    return NextResponse.json({
      ok: true,
      lalu,
      ini,
      rows,
      ringkasan,
      sumber: {
        dpmIni: dpmBaris,
        dpmUnik: dpmMap.size,
        sorekLalu: sorekMap.size,
        dpmLalu: pakaiDpmLalu, // pembanding dari data DPM bulan lalu (AP2T)
        duplikat: Math.max(0, dpmBaris - dpmMap.size), // data ganda -> hanya satu dipakai
        kode: kode || "SEMUA",
      },
      catatan: [
        "Rumus identik sheet EVALUASI file CEK DPM F2: KWH EMIN = DAYA×40/1000; KWH INI = MAX(KWH, KWH EMIN).",
        "CEK STAN LALU INI = BENAR bila STAN INI ≥ STAN LALU, selain itu TERBALIK.",
        "Semua stan diambil: LWBP (evaluasi utama), WBP dan KVARH (kolom informasi; pelanggan 1 FASA nilainya 0).",
        "FASA ditentukan dari meter kVArh: ada stan KVARH = 3 FASA, selain itu 1 FASA.",
        "DAYA LALU & KWH LALU dari SOREK periode LALU (VLOOKUP IDPEL); bila tidak ada, dari data DPM bulan LALU (hasil Login New AP2T); bila tetap tidak ada, KWH LALU = 0.",
        "CEK PECAHAN: DLPD 'J REKENING PECAHAN' → STAN PASANG = STAN CABUT = PD, selisih = GAMET.",
        "STAN PASANG GAMET TIDAK 0: SALAH bila STAN PASANG > 0.",
        "PECAHAN VS INI: SALAH bila STAN CABUT < STAN LALU atau STAN INI < STAN PASANG (baris tanpa stan cabut tidak diuji).",
        `Kode proses: ${kode || "SEMUA"} — baris difilter dari kolom KDPROSES (data AP2T) / KDPROSESKLP (OLAP).`,
      ],
    });
  } catch (e) {
    return NextResponse.json(
      { ok: false, rows: [], error: String(e).slice(0, 200) },
      { status: 500 }
    );
  }
}
