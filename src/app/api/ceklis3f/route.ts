import { NextRequest, NextResponse } from "next/server";
import { createClient } from "@supabase/supabase-js";

export const dynamic = "force-dynamic";
export const runtime = "nodejs";
export const maxDuration = 60;

/* ============================================================
   API EVALUASI BILLING 3 FASA — level UP3
   GET ?lalu=YYYYMM&ini=YYYYMM&kode=51BWGBA (opsional)

   Rumus PERSIS sheet EVALUASI file Excel acuan
   "CEK DPM F2 v1.0 REK DES AMR 2026 RGJ" — khusus pelanggan
   3 FASA (tarif R2/R3/B2/B3/I2/I3/P2/P3/S2/dst. atau ada meter
   kVArh / register WBP):

   TOTAL KWH         = WBP PAKAI + LWBP PAKAI              (T)
   KWH REK           = IF(TOTAL>EMIN, MAX(TOTAL,EMIN), TOTAL)  (U)
   BATAS KVARH       = KWH REK * 0.62                      (V)
   KELB KVARH        = IF(KVARH PAKAI < BATAS, 0, KVARH PAKAI - BATAS)  (AB)
   KWH EMIN          = DAYA * 40 / 1000                    (AD)
   RP EMIN           = tarif LWBP * KWH EMIN               (AE)
   RP LWBP           = tarif LWBP * LWBP PAKAI             (AF)
   RP WBP            = tarif WBP  * WBP PAKAI              (AG)
   RP TOTAL KWH      = IF(RP EMIN > RP LWBP+RP WBP, RP EMIN, RP LWBP+RP WBP) (AH)
   RP KVARH          = tarif KVARH * KELB KVARH             (AI)
   RP TOTAL PAKAI    = RP LWBP + RP WBP + RP KVARH          (AJ)
   RP REKENING       = MAX(RP TOTAL KWH, RP TOTAL PAKAI)   (AK)
   BA                = IF(AND(RASIO KVARH>=2, RP TOTAL PAKAI>RP TOTAL KWH), "BUAT BA", "TIDAK") (AM)
   CEK STAN LWBP     = IF(SAHLWBP>=SLALWBP, "BENAR", "TERBALIK")   (AP)
   CEK STAN WBP      = IF(SAHWBP>=SLAWBP, "BENAR", "TERBALIK")     (AQ)
   CEK STAN KVARH    = IF(SAHKVARH>=SLAKVARH, "BENAR", "TERBALIK") (AR)
   LWBP VS WBP       = IF(SAHLWBP>=SAHWBP, "BENAR", "TERBALIK")    (AS)
   KWH LALU          = DPM bulan LALU: LWBPPAKAI + WBPPAKAI (AT+AU=AV)
   KWH LALU SOREK    = SOREK pemkwh — fallback: data DPM bulan lalu (AP2T)  (AW)
   JN LALU / JN      = KWH LALU / DAYA * 1000 ; TOTAL KWH / DAYA * 1000 (AZ/BA)
   KENAIKAN          = IFERROR((KWH REAL - KWH LALU)/KWH LALU, "")  (BB)
   GAP               = KWH REAL - KWH LALU SOREK            (BC)
   CEK FX            = MASTER FX (VLOOKUP DAYA) = FKM KWH → BENAR/SALAH (BD)
   RASIO KVARH       = IFERROR(KVARH PAKAI / TOTAL KWH, "")  (BF)
   CEK DPM VS SOREK LALU = KWH LALU SOREK - KWH LALU        (BH)
   CEK KWH EMIN      = KWH REAL - KWH EMIN                  (BI)
   CEK STAN INI VS PASANG  = IF(SAHLWBP>=LWBPPASANG, "BENAR", "CEK")  (BJ)
   CEK STAN LALU VS BONGKAR= IF(LWBPCABUT>=SLALWBP, "BENAR", "CEK JIKA MUTASI J") (BK)
   kw selisih emin 90% = ((DAYA*0.04)/FKM KWH)*0.9          (BM)
   LAMA JAM          = kw selisih / (3*5*220/1000 = 3.3)     (BO)
   LAMA HARI         = LAMA JAM / 24                       (BP)
   STAN AHIR         = kw selisih emin 90% + SAHLWBP        (BR)
   SELISIH           = MAX(TOTAL, EMIN) - TOTAL             (BS)

   Tabel acuan dari file Excel (statis):
   - RPKWH: tarif -> LWBP/WBP/KVARH
   - MASTER FX: daya -> faktor kali
   - PLG KVARH / OPTEMIN / PLTS ATAP / FX ANOMALI: daftar IDPEL
   Kolom RATE KVARH / PERUNTUKAN / TARIF EOB dari acuan memakai data
   export EOB yang selalu berubah — tidak diikutsertakan.

   Sumber data:
   - DPM INI : dpm_uploads (jenis DPM, blth = periode INI) — hanya
     baris 3 FASA; filter kode proses opsional (KDPROSES /
     KDPROSESKLP + KDKELOMPOK, rekonstruksi suffix 51BWGxx).
   - LALU    : sorek_rows via RPC sorek_lookup, fallback data
     DPM bulan LALU (hasil Login New AP2T).
   ============================================================ */

const MAX_DPM_UPLOADS = 80;
const MAX_ROWS = 20000;
const BATCH = 500;

function num(v: unknown): number {
  const n = Number(String(v ?? "").replace(/[^\d.-]/g, ""));
  return Number.isFinite(n) ? n : 0;
}
function txt(v: unknown): string {
  return String(v ?? "").replace(/\s+/g, " ").trim();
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

/* ---------- tabel acuan (dari file Excel "CEK DPM F2 v1.0 RGJ") ---------- */

/* RPKWH: tarif -> [LWBP, WBP, KVARH] */
const RPKWH: Record<string, [number, number, number]> = {
  I2: [972, 1458, 1057],
  I3: [1035.78, 1553.67, 1114.74],
  LI3: [1090.78, 1608.67, 1114.74],
  B2: [1444.7, 0, 0],
  B3: [1035.78, 1553.67, 1114.74],
  P2: [1415.01, 2122.52, 1522.88],
  P3: [1699.53, 0, 0],
  S1: [900, 0, 0],
  S2: [735, 1102.5, 925],
  S2K: [955.5, 1433.25, 925],
  P1: [1699.53, 0, 0],
  R3: [1699.53, 0, 0],
  LB2: [1931, 1316.85, 0],
  I1: [1112, 0, 0],
  L: [1644.52, 0, 0],
  I3P: [1035.78, 1553.67, 1114.74],
  I4: [996.74, 996.74, 996.74],
  C: [1444.68, 1444.68, 1444.68],
};

/* MASTER FX: daya -> faktor kali (urut naik; VLOOKUP approx) */
const MASTER_FX: Array<[number, number]> = [
  [5500, 1], [6600, 1], [10600, 1], [13200, 1], [16500, 1], [23000, 1],
  [33000, 1], [41500, 1], [53000, 20], [66000, 20], [82500, 30],
  [105000, 40], [131000, 40], [147000, 50], [164000, 50], [197000, 60],
  [240000, 400], [345000, 400], [555000, 800], [690000, 800],
  [865000, 1000], [1110000, 1600], [1385000, 1600], [1450000, 2000],
  [1730000, 2000], [2180000, 3000], [2400000, 4000], [2770000, 4000],
  [4330000, 6000], [8660000, 10000], [13500000, 16000],
];

function fxLookup(daya: number): number | null {
  /* eksak dulu, lalu nilai terbesar <= daya (VLOOKUP approx) */
  for (const [d, fx] of MASTER_FX) if (d === daya) return fx;
  let hasil: number | null = null;
  for (const [d, fx] of MASTER_FX) if (d <= daya) hasil = fx;
  return hasil;
}

const PLG_KVARH = new Set([
  "516700194495", "516700497023", "516700553775", "516700886869", "516701162926",
  "516701379188", "516701404485", "516710183098", "516710202512", "516710214892",
  "516710231184", "516710646405", "516710873597", "516710979827", "516711107432",
  "516711154081", "516711190954", "516711419774", "516720071982", "516720435372",
  "516720499931", "516720523893", "516720528895", "516720564317", "516720936294",
  "516730932169", "516730941627", "516750796918",
]);

const OPTEMIN = new Set([
  "516700102664", "516700346291", "516700406920", "516701471814", "516710192469",
  "516710810674", "516711290779", "516711617527", "516711629155", "516711691509",
  "516720096811", "516720409159", "516720688432", "516720886538", "516720903241",
]);

const PLTS_ATAP = new Set([
  "516700000790", "516700094895", "516700166251", "516700458173", "516700843600",
  "516701205830", "516710779179", "516711389521", "516720672206", "516720706068",
  "516750381393", "516750409243", "516760031681",
]);

const FX_ANOMALI = new Set([
  "516700000496", "516700009152", "516700025534", "516700063414", "516700085122",
  "516700149746", "516700202186", "516700314154", "516700389763", "516700451023",
  "516700475875", "516700486382", "516700504716", "516700506822", "516700533511",
  "516700545117", "516700568195", "516700706326", "516700981228", "516701012708",
  "516701024889", "516701392123", "516701527907", "516710058771", "516710229524",
  "516710399603", "516710683014", "516710721367", "516710727395", "516711008053",
  "516711092313", "516711389521", "516720105952", "516720244954", "516720440578",
  "516720465465", "516720478367", "516720736933", "516721153496", "516730091280",
  "516730150368", "516730199650", "516730280149", "516730486243", "516730486322",
  "516730489120", "516730514149", "516730899510", "516731039169", "516731054939",
  "516731311540", "516731407613", "516740016680", "516740063647", "516740107625",
  "516750180074", "516750432011", "516750456545", "516760001020", "516760181921",
]);

/* ---------- kode proses: rekonstruksi suffix (51BWGxx) ----------
   Data AP2T 57 kolom: KDPROSES = karakter pertama suffix,
   KDKELOMPOK = karakter kedua (bila ada) — "SK" = S + K.
   OLAP: kolom KDPROSESKLP berisi kode lengkap (mis. 51BWGP). */
function kodeProsesOf(r: Record<string, unknown>): string {
  let k = txt(r["KDPROSES"]) || txt(r["KDPROSESKLP"]);
  if (!k) return "";
  k = k.toUpperCase().replace(/^51BWG/, "").trim();
  const g = txt(r["KDKELOMPOK"]).toUpperCase();
  if (g && k.length === 1) k = k + g;
  return k;
}

/* 3 FASA: tarif 3 fasa ATAU ada register kVArh / WBP */
function is3Fasa(r: Record<string, unknown>): boolean {
  const t = txt(r["TARIF"]).toUpperCase();
  const adaKvarh =
    num(r["SLAKVARH"]) > 0 || num(r["SAHKVARH"]) > 0 ||
    num(r["KVARHCABUT"]) > 0 || num(r["KVARHPASANG"]) > 0 ||
    num(r["SAHKVARH_CABUT"]) > 0 || num(r["SLAKVARH_PASANG"]) > 0;
  const adaWbp = num(r["SLAWBP"]) > 0 || num(r["SAHWBP"]) > 0;
  if (!t) return adaKvarh || adaWbp;
  const tarif1 = /^(R1|B1|I1|P1|S1)/.test(t);
  return !tarif1 || adaKvarh || adaWbp;
}

type Sor = { idpel: string; daya: number | null; jamnyala: number | null; pemkwh: number | null };

type Row3f = {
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
            "Belum ada data DPM untuk periode INI. Unggah dulu file DPM / OLAP Monitoring Billing Detail periode ini (menu Unggah Data) atau ambil lewat Login New AP2T.",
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

    /* ---------- 1c. khusus 3 FASA ---------- */
    for (const [idpel, r] of Array.from(dpmMap)) {
      if (!is3Fasa(r)) dpmMap.delete(idpel);
    }
    if (dpmMap.size === 0) {
      return NextResponse.json(
        {
          ok: false,
          rows: [],
          error:
            "Tidak ada pelanggan 3 FASA pada data DPM periode INI. Evaluasi 3 fasa membutuhkan data lengkap stan WBP + KVARH — gunakan file OLAP Monitoring Billing Detail / hasil Login New AP2T.",
        },
        { status: 400 }
      );
    }

    /* ---------- 2. sorek periode LALU ---------- */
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
      for (const s of (sor ?? []) as Sor[]) {
        sorekMap.set(s.idpel, s);
      }
    }

    /* ---------- 2b. DPM bulan LALU (fallback pembanding) ---------- */
    const dpmLaluMap = new Map<string, { lbp: number; wbp: number }>();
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
            lbp: num(r["LWBPPAKAI"] || r["KWHLWBP"]),
            wbp: num(r["WBPPAKAI"] || r["KWHWBP"]),
          });
        }
      }
    }

    /* ---------- 3. hitung rumus EVALUASI 3 fasa per baris ---------- */
    const KWH_APEM_PER_JAM = (3 * 5 * 220) / 1000; // 3.3 (BN)
    const rows: Row3f[] = [];
    let pakaiDpmLalu = 0;
    for (const [idpel, r] of dpmMap) {
      const tarif = txt(r["TARIF"] ?? r["TARIP"]).toUpperCase();
      const daya = num(r["DAYA"]);
      const fk = num(r["FKMKWH"]);
      const fkKvarh = num(r["FKMKVARH"] ?? r["FAKMKVARH"]);

      const stanLalu = num(r["SLALWBP"]);
      const stanCabut = num(r["LWBPCABUT"] || r["SAHLWBP_CABUT"]);
      const stanPasang = num(r["LWBPPASANG"] || r["SLALWBP_PASANG"]);
      const stanIni = num(r["SAHLWBP"]);
      const kwhLbp = num(r["LWBPPAKAI"] || r["KWHLWBP"]);

      const stanWbpLalu = num(r["SLAWBP"]);
      const stanWbpCabut = num(r["WBPCABUT"] || r["SAHWBP_CABUT"]);
      const stanWbpPasang = num(r["WBPPASANG"] || r["SLAWBP_PASANG"]);
      const stanWbpIni = num(r["SAHWBP"]);
      const kwhBp = num(r["WBPPAKAI"] || r["KWHWBP"]);

      const stanKvarhLalu = num(r["SLAKVARH"]);
      const stanKvarhCabut = num(r["KVARHCABUT"] || r["SAHKVARH_CABUT"]);
      const stanKvarhPasang = num(r["KVARHPASANG"] || r["SLAKVARH_PASANG"]);
      const stanKvarhIni = num(r["SAHKVARH"]);
      const kwhKvarh = num(r["KVARHPAKAI"] || r["PEMKVARH"]);

      /* rumus utama (persis sheet EVALUASI) */
      const totalKwh = kwhBp + kwhLbp; // T
      const kwhEmin = (daya * 40) / 1000; // AD
      const kwhRek = totalKwh > kwhEmin ? Math.max(totalKwh, kwhEmin) : totalKwh; // U
      const batasKvarh = kwhRek * 0.62; // V
      const kelbKvarh = kwhKvarh - batasKvarh < 0 ? 0 : kwhKvarh - batasKvarh; // AB

      /* tarif RP (RPKWH) */
      const rt = RPKWH[tarif] ?? null;
      const rpEmin = rt ? rt[0] * kwhEmin : null; // AE
      const rpLwbp = rt ? rt[0] * kwhLbp : null; // AF
      const rpWbp = rt ? rt[1] * kwhBp : null; // AG
      const rpTotalKwh =
        rt && rpEmin != null && rpLwbp != null && rpWbp != null
          ? rpEmin > rpLwbp + rpWbp
            ? rpEmin
            : rpLwbp + rpWbp
          : null; // AH
      const rpKvarh = rt ? rt[2] * kelbKvarh : null; // AI
      const rpTotalPakai =
        rpLwbp != null && rpWbp != null && rpKvarh != null
          ? rpLwbp + rpWbp + rpKvarh
          : null; // AJ
      const rpRekening =
        rpTotalKwh != null && rpTotalPakai != null
          ? Math.max(rpTotalKwh, rpTotalPakai)
          : rpTotalKwh != null || rpTotalPakai != null
          ? Math.max(rpTotalKwh ?? 0, rpTotalPakai ?? 0)
          : null; // AK

      const rasioKvarh = totalKwh > 0 ? kwhKvarh / totalKwh : null; // BF
      const ba =
        rasioKvarh != null &&
        rasioKvarh >= 2 &&
        rpTotalPakai != null &&
        rpTotalKwh != null &&
        rpTotalPakai > rpTotalKwh
          ? "BUAT BA"
          : "TIDAK"; // AM

      /* pembanding bulan lalu */
      const dl = dpmLaluMap.get(idpel) ?? null;
      const kwhLbpLalu = dl ? dl.lbp : 0; // AT
      const kwhBpLalu = dl ? dl.wbp : 0; // AU
      const kwhLalu = kwhLbpLalu + kwhBpLalu; // AV
      const sor = sorekMap.get(idpel) ?? null;
      let kwhLaluSorek: number | null = sor && sor.pemkwh != null ? num(sor.pemkwh) : null; // AW
      if (kwhLaluSorek === null && dl) {
        kwhLaluSorek = kwhLalu;
        pakaiDpmLalu += 1;
      }
      const jnLalu = daya > 0 && dl ? (kwhLalu / daya) * 1000 : null; // AZ
      const jn = daya > 0 ? (totalKwh / daya) * 1000 : null; // BA
      const kenaikan = kwhLalu !== 0 ? (totalKwh - kwhLalu) / kwhLalu : null; // BB
      const gap = kwhLaluSorek !== null ? totalKwh - kwhLaluSorek : null; // BC
      const cekDpmVsSorek = kwhLaluSorek !== null ? kwhLaluSorek - kwhLalu : null; // BH

      /* CEK FX + list statis */
      const fx = fxLookup(daya);
      const cekFx = fx !== null && fk > 0 ? (fx === fk ? "BENAR" : "SALAH") : "SALAH"; // BD
      const abaikanFx = FX_ANOMALI.has(idpel); // BE
      const pltsAtap = PLTS_ATAP.has(idpel); // BG

      /* turunan emin 90% */
      const kwSelisihEmin90 = fk > 0 ? ((daya * 0.04) / fk) * 0.9 : null; // BM
      const lamaJam = kwSelisihEmin90 !== null ? kwSelisihEmin90 / KWH_APEM_PER_JAM : null; // BO
      const lamaHari = lamaJam !== null ? lamaJam / 24 : null; // BP
      const stanAhir = kwSelisihEmin90 !== null ? kwSelisihEmin90 + stanIni : null; // BR

      rows.push({
        idpel,
        nama: txt(r["NAMA"]),
        unitup: txt(r["UNITUP"]),
        kode: kodeProsesOf(r),
        tarif,
        daya, fk, fkKvarh,
        stanLalu, stanCabut, stanPasang, stanIni, kwhLbp,
        stanWbpLalu, stanWbpCabut, stanWbpPasang, stanWbpIni, kwhBp,
        totalKwh, kwhRek, batasKvarh,
        stanKvarhLalu, stanKvarhCabut, stanKvarhPasang, stanKvarhIni,
        kwhKvarh, kelbKvarh, idKvarh: PLG_KVARH.has(idpel),
        kwhEmin,
        rpEmin, rpLwbp, rpWbp, rpTotalKwh, rpKvarh, rpTotalPakai, rpRekening,
        dlpd: txt(r["DLPD"]),
        dlpdKvarh: txt(r["DLPD_KVARH"]),
        ba,
        cekStanLwbp: stanIni >= stanLalu ? "BENAR" : "TERBALIK",
        cekStanWbp: stanWbpIni >= stanWbpLalu ? "BENAR" : "TERBALIK",
        cekStanKvarh: stanKvarhIni >= stanKvarhLalu ? "BENAR" : "TERBALIK",
        lwbpVsWbp: stanIni >= stanWbpIni ? "BENAR" : "TERBALIK",
        kwhLbpLalu, kwhBpLalu, kwhLalu,
        kwhLaluSorek, jnLalu, jn,
        kenaikan, gap,
        cekFx, abaikanFx, rasioKvarh, pltsAtap,
        cekDpmVsSorek, cekKwhEmin: totalKwh - kwhEmin,
        cekStanIniVsPasang: stanIni >= stanPasang ? "BENAR" : "CEK",
        cekStanLaluVsBongkar: stanCabut >= stanLalu ? "BENAR" : "CEK JIKA MUTASI J",
        kwSelisihEmin90, lamaJam, lamaHari, stanAhir,
        selisih: Math.max(totalKwh, kwhEmin) - totalKwh,
        optemin: OPTEMIN.has(idpel),
      });
    }

    const ringkasan = {
      total: rows.length,
      lwbpTerbalik: rows.filter((x) => x.cekStanLwbp === "TERBALIK").length,
      wbpTerbalik: rows.filter((x) => x.cekStanWbp === "TERBALIK").length,
      kvarhTerbalik: rows.filter((x) => x.cekStanKvarh === "TERBALIK").length,
      lwbpVsWbpSalah: rows.filter((x) => x.lwbpVsWbp === "TERBALIK").length,
      buatBa: rows.filter((x) => x.ba === "BUAT BA").length,
      rasio2: rows.filter((x) => x.rasioKvarh != null && x.rasioKvarh >= 2).length,
      fxSalah: rows.filter((x) => x.cekFx === "SALAH" && !x.abaikanFx).length,
      fxSalahAbaikan: rows.filter((x) => x.cekFx === "SALAH" && x.abaikanFx).length,
      kenaikan50: rows.filter((x) => x.kenaikan != null && x.kenaikan >= 0.5).length,
      tanpaDataLalu: rows.filter((x) => x.kwhLaluSorek === null).length,
      tanpaTarifRp: rows.filter((x) => x.rpRekening === null).length,
      plts: rows.filter((x) => x.pltsAtap).length,
      optemin: rows.filter((x) => x.optemin).length,
      idKvarh: rows.filter((x) => x.idKvarh).length,
    };

    return NextResponse.json({
      ok: true,
      lalu,
      ini,
      kode: kode || "SEMUA",
      rows,
      ringkasan,
      sumber: {
        dpmIni: dpmBaris,
        dpmUnik: dpmMap.size,
        tigaFasa: rows.length,
        sorekLalu: sorekMap.size,
        dpmLalu: pakaiDpmLalu,
        duplikat: Math.max(0, dpmBaris - dpmMap.size),
        kode: kode || "SEMUA",
      },
      catatan: [
        "Rumus identik sheet EVALUASI file acuan CEK DPM F2: TOTAL KWH = WBP+LWBP PAKAI; BATAS KVARH = KWH REK × 0,62; KELB KVARH = kelebihan di atas batas.",
        "RP per tarif mengikuti tabel RPKWH acuan (I3 1035,78 / 1553,67 / 1114,74 dsb.); RP REKENING = MAX(RP TOTAL KWH, RP TOTAL PAKAI).",
        "BA: rasio KVARH ≥ 2 DAN RP TOTAL PAKAI > RP TOTAL KWH → BUAT BA (berpotensi pasang meter kVArh / koreksi).",
        "CEK FX memakai tabel MASTER FX acuan (daya → faktor kali); baris FX ANOMALI ditandai agar diabaikan.",
        "KWH LALU = LWBP+WBP PAKAI data DPM bulan lalu; KWH LALU SOREK dari Sorek, fallback data AP2T bulan lalu; JN LALU/JN = KWH / DAYA × 1000.",
        "Kolom RATE KVARH / PERUNTUKAN / TARIF EOB pada file acuan memakai export EOB yang selalu berubah — tidak diikutsertakan di sini.",
        "Daftar statis PLG KVARH, OPTEMIN, PLTS ATAP, dan FX ANOMALI disalin dari file acuan (perbarui lewat pengembang bila daerah berubah).",
      ],
    });
  } catch (e) {
    return NextResponse.json(
      { ok: false, rows: [], error: String(e).slice(0, 200) },
      { status: 500 }
    );
  }
}
