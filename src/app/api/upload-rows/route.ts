import { NextRequest, NextResponse } from "next/server";
import { createClient } from "@supabase/supabase-js";

export const dynamic = "force-dynamic";

/* ============================================================
   API UPLOAD ROWS - Data Explorer (filter gaya Excel)
   GET : gabungan baris data dari upload terbaru,
         kolom dinormalisasi: jenis, blth, idpel, tarif, daya,
         jamnyala, pemkwh, filename

   Dua tahap agar ringan:
   1) ambil metadata (tanpa kolom data) sampai ~MAX_ROWS baris
   2) ambil kolom data HANYA untuk upload yang diperlukan
   (upload ber-chunk: file besar tersimpan per 25 ribu baris)
   ============================================================ */

const MAX_UPLOADS = 90;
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

    /* tahap 1: metadata saja — tidak memuat JSON besar */
    const { data: meta, error: errMeta } = await supabase
      .from("dpm_uploads")
      .select("id, row_count")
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

    /* tahap 2: data hanya untuk upload terpakai */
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

    if (perlukah.length > 0) {
      const { data: full, error: errFull } = await supabase
        .from("dpm_uploads")
        .select("id, blth, jenis, filename, data")
        .in("id", perlukah);
      if (errFull) {
        return NextResponse.json(
          { ok: false, rows: [], error: String(errFull.message) },
          { status: 500 }
        );
      }
      const urut = (full ?? []).slice().sort((a, b) => b.id - a.id);
      for (const u of urut) {
        const arr = Array.isArray(u.data) ? (u.data as Record<string, unknown>[]) : [];
        for (const r of arr) {
          if (rows.length >= MAX_ROWS) break;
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
        if (rows.length >= MAX_ROWS) break;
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
