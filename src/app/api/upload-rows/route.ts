import { NextRequest, NextResponse } from "next/server";
import { createClient } from "@supabase/supabase-js";

export const dynamic = "force-dynamic";

/* ============================================================
   API UPLOAD ROWS - Data Explorer (filter gaya Excel)
   GET : baris DPM terbaru (max 30 ribu) + REKAP SOREK per BLTH
         + REKAP DPM per BLTH (ringan, tanpa kolom data — dipakai
         chip "data bulan lalu" di Ceklis Evaluasi).
         Baris Sorek tidak ditampilkan detail — cukup rekap
         (blth, jumlah pelanggan, jumlah file, waktu terakhir).
   ============================================================ */

const MAX_UPLOADS = 90;
const MAX_ROWS = 30000;

function toNum(v: unknown): number {
  const n = Number(String(v ?? "").replace(/[^\d.-]/g, ""));
  return Number.isFinite(n) ? n : 0;
}

function toTxt(v: unknown): string {
  return String(v ?? "").replace(/\s+/g, " ").trim();
}

export async function GET(_req: NextRequest) {
  try {
    const url = process.env.NEXT_PUBLIC_SUPABASE_URL;
    const key =
      process.env.SUPABASE_SERVICE_ROLE_KEY ||
      process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY;
    if (!url || !key) {
      return NextResponse.json(
        { ok: false, rows: [], error: "Environment variable Supabase belum diisi." },
        { status: 500 }
      );
    }
    const supabase = createClient(url, key);

    /* ---------- 1. metadata: upload DPM terbaru ---------- */
    const { data: meta, error: errMeta } = await supabase
      .from("dpm_uploads")
      .select("id, row_count")
      .eq("jenis", "DPM")
      .order("id", { ascending: false })
      .limit(MAX_UPLOADS);
    if (errMeta) {
      return NextResponse.json(
        { ok: false, rows: [], error: String(errMeta.message) },
        { status: 500 }
      );
    }

    const perlukah: number[] = [];
    let akumulasi = 0;
    for (const u of meta ?? []) {
      if (akumulasi >= MAX_ROWS) break;
      perlukah.push(u.id);
      akumulasi += u.row_count ?? 0;
    }
    const dibatasi = akumulasi > MAX_ROWS;

    /* ---------- 2. baris DPM dinormalisasi ---------- */
    const rows: Array<{
      _id: number;
      blth: string;
      idpel: string;
      nopel: string;
      nama: string;
      unitup: string;
      kel: string;
      tarif: string;
      daya: number;
      stanLalu: number;
      stanCabut: number;
      stanPasang: number;
      stanIni: number;
      kwh: number;
      dlpd: string;
      dlpdLm: string;
      filename: string | null;
    }> = [];

    if (perlukah.length > 0) {
      const { data: full, error: errFull } = await supabase
        .from("dpm_uploads")
        .select("id, blth, filename, data")
        .in("id", perlukah);
      if (errFull) {
        return NextResponse.json(
          { ok: false, rows: [], error: String(errFull.message) },
          { status: 500 }
        );
      }
      const urut = (full ?? []).slice().sort((a: { id: number }, b: { id: number }) => b.id - a.id);
      for (const u of urut) {
        const arr = Array.isArray(u.data) ? (u.data as Record<string, unknown>[]) : [];
        for (const r of arr) {
          if (rows.length >= MAX_ROWS) break;
          rows.push({
            _id: u.id,
            blth: String(u.blth ?? ""),
            idpel: toTxt(r["IDPEL"]),
            nopel: toTxt(r["NOPEL"]),
            nama: toTxt(r["NAMA"]),
            unitup: toTxt(r["UNITUP"]),
            kel: toTxt(r["KDKELOMPOK"]),
            tarif: toTxt(r["TARIF"] ?? r["TARIP"]),
            daya: toNum(r["DAYA"]),
            stanLalu: toNum(r["SLALWBP"]),
            stanCabut: toNum(r["LWBPCABUT"]),
            stanPasang: toNum(r["LWBPPASANG"]),
            stanIni: toNum(r["SAHLWBP"]),
            kwh: toNum(r["LWBPPAKAI"]),
            dlpd: toTxt(r["DLPD"]),
            dlpdLm: toTxt(r["DLPD_LM"]),
            filename: u.filename ?? null,
          });
        }
        if (rows.length >= MAX_ROWS) break;
      }
    }

    /* ---------- 3. rekap sorek per BLTH (tanpa detail) ---------- */
    const { data: sorMeta, error: errSor } = await supabase
      .from("dpm_uploads")
      .select("blth, filename, row_count, uploaded_at")
      .eq("jenis", "SOREK")
      .order("id", { ascending: false })
      .limit(500);
    const rekapMap = new Map<
      string,
      { blth: string; baris: number; files: Set<string>; terakhir: string }
    >();
    if (!errSor) {
      for (const s of sorMeta ?? []) {
        const k = String(s.blth ?? "");
        if (!k) continue;
        const cur =
          rekapMap.get(k) ??
          { blth: k, baris: 0, files: new Set<string>(), terakhir: "" };
        cur.baris += s.row_count ?? 0;
        if (s.filename) cur.files.add(s.filename);
        const t = String(s.uploaded_at ?? "");
        if (t > cur.terakhir) cur.terakhir = t;
        rekapMap.set(k, cur);
      }
    }
    const sorekRekap = Array.from(rekapMap.values())
      .map((x) => ({
        blth: x.blth,
        baris: x.baris,
        files: x.files.size,
        terakhir: x.terakhir,
      }))
      .sort((a, b) => a.blth.localeCompare(b.blth));

    /* ---------- 4. rekap DPM per BLTH (ringan, tanpa kolom data) ---------- */
    const { data: dpmMeta, error: errDpm } = await supabase
      .from("dpm_uploads")
      .select("blth, row_count")
      .eq("jenis", "DPM")
      .order("id", { ascending: false })
      .limit(500);
    const dpmRekapMap = new Map<string, number>();
    if (!errDpm) {
      for (const d of dpmMeta ?? []) {
        const k = String(d.blth ?? "");
        if (!k) continue;
        dpmRekapMap.set(k, (dpmRekapMap.get(k) ?? 0) + (d.row_count ?? 0));
      }
    }
    const dpmRekap = Array.from(dpmRekapMap.entries())
      .map(([blth, baris]) => ({ blth, baris }))
      .sort((a, b) => a.blth.localeCompare(b.blth));

    return NextResponse.json({
      ok: true,
      rows,
      dibatasi,
      sorekRekap,
      dpmRekap,
      sorekError: errSor ? String(errSor.message) : null,
    });
  } catch (e) {
    return NextResponse.json(
      { ok: false, rows: [], error: String(e).slice(0, 160) },
      { status: 500 }
    );
  }
}
