import { NextRequest, NextResponse } from "next/server";
import { createClient } from "@supabase/supabase-js";

export const dynamic = "force-dynamic";

/* ============================================================
   API UPLOAD ROWS - Data Explorer (filter gaya Excel)
   GET : gabungan baris data dari 30 upload terakhir,
         kolom dinormalisasi: ulp, blth, idpel, tarif, daya,
         jamnyala, pemkwh, filename
   ============================================================ */

const MAX_UPLOADS = 30;
const MAX_ROWS = 30000;

function toNum(v: unknown): number {
  const n = Number(String(v ?? "").replace(/[^\d.-]/g, ""));
  return Number.isFinite(n) ? n : 0;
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
    const { data, error } = await supabase
      .from("dpm_uploads")
      .select("id, ulp, blth, jenis, filename, uploaded_at, data")
      .order("id", { ascending: false })
      .limit(MAX_UPLOADS);

    if (error) {
      return NextResponse.json(
        { ok: false, rows: [], error: String(error.message) },
        { status: 500 }
      );
    }

    const rows: Array<{
      _id: number;
      jenis: string;
      blth: string;
      idpel: string;
      tarif: string;
      daya: number;
      jamnyala: number;
      pemkwh: number;
      filename: string | null;
    }> = [];

    let dibatasi = false;
    for (const u of data ?? []) {
      const arr = Array.isArray(u.data) ? (u.data as Record<string, unknown>[]) : [];
      for (const r of arr) {
        if (rows.length >= MAX_ROWS) {
          dibatasi = true;
          break;
        }
        rows.push({
          _id: u.id,
          jenis: String(u.jenis ?? ""),
          blth: String(u.blth ?? ""),
          idpel: String(r["IDPEL"] ?? "").trim(),
          tarif: String(r["TARIF"] ?? r["TARIP"] ?? "").trim(),
          daya: toNum(r["DAYA"]),
          jamnyala: toNum(r["JAMNYALA"]),
          pemkwh: toNum(r["PEMKWH"]),
          filename: u.filename ?? null,
        });
      }
      if (rows.length >= MAX_ROWS) {
        dibatasi = true;
        break;
      }
    }

    return NextResponse.json({ ok: true, rows, dibatasi });
  } catch (e) {
    return NextResponse.json(
      { ok: false, rows: [], error: String(e).slice(0, 160) },
      { status: 500 }
    );
  }
}
