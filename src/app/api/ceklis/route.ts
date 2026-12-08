import { NextRequest, NextResponse } from "next/server";
import { createClient } from "@supabase/supabase-js";

export const dynamic = "force-dynamic";

/* ============================================================
   API CEKLIS EVALUASI (level UP3)
   GET ?lalu=YYYYMM&ini=YYYYMM
   Menyusun ceklis 15 kolom per IDPEL dari unggahan DPM (stan,
   DLPD, kelompok, NOPEL) dan SOREK (KWH, jam nyala).

   Logika yang sudah diterapkan:
   - CEK STAN LALU INI : TERBALIK bila stan ini < stan lalu
     (SAHLWBP < SLALWBP dari DPM periode INI), selain itu BENAR.
   - CEK PECAHAN       : khusus LBKB J (KDKELOMPOK = "J") yang
     rekening pecahan (satu NOPEL dipakai >= 2 meter pada DPM INI):
     TERBALIK -> GAMET, BENAR -> PB.
   - GAP = KWH INI - KWH LALU ; PROSENTASE = GAP / KWH LALU * 100.
   - GAP EMIN, PD BONGKAR PASANG, STAN PASANG GAMET TIDAK 0,
     PECAHAN VS INI : menunggu logika berikutnya (dikosongkan).
   ============================================================ */

const MAX_UPLOADS = 90;
const MAX_ROWS = 6000;

function num(v: unknown): number {
  const n = Number(String(v ?? "").replace(/[^\d.-]/g, ""));
  return Number.isFinite(n) ? n : 0;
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

type UploadRec = {
  id: number;
  ulp: string;
  blth: string;
  jenis: string;
  filename: string | null;
  data: unknown;
};

/** peta IDPEL -> baris; upload terbaru (id besar) menimpa yang lama */
function petaIdpel(uploads: UploadRec[], blth: string, jenis: string) {
  const m = new Map<string, Record<string, unknown>>();
  for (const u of uploads) {
    if (u.blth !== blth || u.jenis !== jenis) continue;
    const arr = Array.isArray(u.data) ? (u.data as Record<string, unknown>[]) : [];
    for (const r of arr) {
      const idpel = String(r["IDPEL"] ?? "").trim();
      if (idpel) m.set(idpel, r);
    }
  }
  return m;
}

/** total pakai DPM = LWBP pakai + WBP pakai */
function totalPakai(r: Record<string, unknown> | undefined): number | null {
  if (!r) return null;
  return num(r["LWBPPAKAI"]) + num(r["WBPPAKAI"]);
}

export async function GET(req: NextRequest) {
  try {
    const sp = req.nextUrl.searchParams;
    const lalu = sp.get("lalu") ?? "";
    const ini = sp.get("ini") ?? "";
    if (!/^\d{6}$/.test(lalu) || !/^\d{6}$/.test(ini)) {
      return NextResponse.json(
        { ok: false, rows: [], error: "Parameter lalu/ini wajib format YYYYMM." },
        { status: 400 }
      );
    }

    const supabase = getSupabase();
    const { data, error } = await supabase
      .from("dpm_uploads")
      .select("id, ulp, blth, jenis, filename, data")
      .in("blth", [lalu, ini])
      .order("id", { ascending: true })
      .limit(MAX_UPLOADS);
    if (error) {
      return NextResponse.json(
        { ok: false, rows: [], error: String(error.message) },
        { status: 500 }
      );
    }

    const uploads = (data ?? []) as UploadRec[];
    const dpmLalu = petaIdpel(uploads, lalu, "DPM");
    const dpmIni = petaIdpel(uploads, ini, "DPM");
    const sorLalu = petaIdpel(uploads, lalu, "SOREK");
    const sorIni = petaIdpel(uploads, ini, "SOREK");

    /* rekening pecahan: satu NOPEL dipakai >= 2 meter (DPM INI) */
    const nopelJumlah = new Map<string, number>();
    for (const [idpel, r] of dpmIni) {
      const nopel = String(r["NOPEL"] ?? "").trim();
      if (!nopel) continue;
      nopelJumlah.set(nopel, (nopelJumlah.get(nopel) ?? 0) + 1);
      void idpel;
    }

    const rows: Array<{
      idpel: string;
      nopel: string;
      nama: string;
      unitup: string;
      kel: string;
      pecahan: boolean;
      dlpdLm: number | null;
      dlpd: number | null;
      cekStan: string;
      dayaLalu: number | null;
      kwhLalu: number | null;
      jnLalu: number | null;
      kwhIni: number | null;
      jnReal: number | null;
      gap: number | null;
      prosentase: number | null;
      cekPecahan: string;
      gapEmin: string | null;
      pdBongkar: string | null;
      stanGamet: string | null;
      pecahanVsIni: string | null;
    }> = [];

    const idpelSet = new Set<string>([...dpmIni.keys(), ...sorIni.keys()]);
    for (const idpel of idpelSet) {
      if (rows.length >= MAX_ROWS) break;
      const di = dpmIni.get(idpel);
      const si = sorIni.get(idpel);
      const dl = dpmLalu.get(idpel);
      const sl = sorLalu.get(idpel);
      if (!di && !si) continue;

      const nopel = String(di?.["NOPEL"] ?? "").trim();
      const kel = String(di?.["KDKELOMPOK"] ?? "").trim().toUpperCase();

      const stanLalu = num(di?.["SLALWBP"]);
      const stanIni = num(di?.["SAHLWBP"]);
      const cekStan =
        stanLalu > 0 && stanIni > 0
          ? stanIni < stanLalu
            ? "TERBALIK"
            : "BENAR"
          : "";

      const kwhLalu =
        sl && num(sl["PEMKWH"]) > 0
          ? num(sl["PEMKWH"])
          : totalPakai(dl);
      const kwhIni =
        si && num(si["PEMKWH"]) > 0
          ? num(si["PEMKWH"])
          : totalPakai(di);
      const jnLalu = sl ? num(sl["JAMNYALA"]) : null;
      const jnReal = si ? num(si["JAMNYALA"]) : null;
      const dayaLalu = dl ? num(dl["DAYA"]) : null;

      const gap =
        kwhIni !== null && kwhLalu !== null ? kwhIni - kwhLalu : null;
      const prosentase =
        gap !== null && kwhLalu !== null && kwhLalu > 0
          ? (gap / kwhLalu) * 100
          : null;

      const lbkbJ = kel === "J";
      const pecahan = Boolean(nopel) && (nopelJumlah.get(nopel) ?? 0) >= 2;
      const cekPecahan =
        lbkbJ && pecahan && cekStan
          ? cekStan === "TERBALIK"
            ? "GAMET"
            : "PB"
          : "";

      rows.push({
        idpel,
        nopel,
        nama: String(di?.["NAMA"] ?? "").trim(),
        unitup: String(di?.["UNITUP"] ?? "").trim(),
        kel,
        pecahan,
        dlpdLm: di ? num(di["DLPD_LM"]) : null,
        dlpd: di ? num(di["DLPD"]) : null,
        cekStan,
        dayaLalu,
        kwhLalu,
        jnLalu,
        kwhIni,
        jnReal,
        gap,
        prosentase,
        cekPecahan,
        gapEmin: null,
        pdBongkar: null,
        stanGamet: null,
        pecahanVsIni: null,
      });
    }

    const ringkasan = {
      total: rows.length,
      terbalik: rows.filter((r) => r.cekStan === "TERBALIK").length,
      gamet: rows.filter((r) => r.cekPecahan === "GAMET").length,
      pb: rows.filter((r) => r.cekPecahan === "PB").length,
    };

    return NextResponse.json({
      ok: true,
      lalu,
      ini,
      rows,
      ringkasan,
      sumber: {
        laluDpm: dpmLalu.size,
        laluSorek: sorLalu.size,
        iniDpm: dpmIni.size,
        iniSorek: sorIni.size,
      },
      catatan: [
        "CEK STAN LALU INI: TERBALIK bila stan ini < stan lalu (DPM INI: SAHLWBP < SLALWBP).",
        "CEK PECAHAN: LBKB J + rekening pecahan (satu NOPEL >= 2 meter) -> TERBALIK = GAMET, BENAR = PB.",
        "KWH/JN dari SOREK bila tersedia, jika tidak dari DPM (LWBPPAKAI+WBPPAKAI).",
        "GAP EMIN, PD BONGKAR PASANG, STAN PASANG GAMET TIDAK 0, PECAHAN VS INI: menunggu logika berikutnya.",
      ],
    });
  } catch (e) {
    return NextResponse.json(
      { ok: false, rows: [], error: String(e).slice(0, 200) },
      { status: 500 }
    );
  }
}
