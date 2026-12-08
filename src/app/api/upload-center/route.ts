import { NextRequest, NextResponse } from "next/server";
import * as XLSX from "xlsx";
import { createClient } from "@supabase/supabase-js";

export const dynamic = "force-dynamic";

/* ============================================================
   API UPLOAD CENTER - CEK DPM Evaluasi Billing (level UP3)
   POST : unggah Excel SOREK atau DPM - jenis dikenali otomatis
          (header boleh di baris mana pun; BTH->BLTH, TARIP->TARIF)
   GET  : riwayat upload terbaru (100 data)
   ============================================================ */

/** Alias nama kolom file asli PLN -> nama standar */
const ALIAS: Record<string, string> = {
  BTH: "BLTH",
  TARIP: "TARIF",
};

function norm(v: unknown): string {
  return String(v ?? "").trim().toUpperCase();
}

function num(v: unknown): number {
  const n = Number(String(v ?? "").replace(/[^\d.-]/g, ""));
  return Number.isFinite(n) ? n : 0;
}

/** 202611 -> 202610 (bulan sebelumnya) */
function prevBlth(blth: string): string {
  let y = Number(blth.slice(0, 4));
  let m = Number(blth.slice(4, 6));
  m -= 1;
  if (m === 0) {
    m = 12;
    y -= 1;
  }
  return `${y}${String(m).padStart(2, "0")}`;
}

function getSupabase() {
  const url = process.env.NEXT_PUBLIC_SUPABASE_URL;
  const key =
    process.env.SUPABASE_SERVICE_ROLE_KEY ||
    process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY;
  if (!url || !key) {
    throw new Error(
      "Environment variable Supabase belum diisi di Vercel (NEXT_PUBLIC_SUPABASE_URL / SUPABASE_SERVICE_ROLE_KEY)."
    );
  }
  return createClient(url, key);
}

export async function POST(req: NextRequest) {
  try {
    const form = await req.formData();
    const blth = String(form.get("blth") ?? "");
    const file = form.get("file");

    /* --- validasi input dasar (tanpa ULP: upload level UP3) --- */
    if (!/^\d{6}$/.test(blth)) {
      return NextResponse.json(
        { ok: false, error: "BLTH tidak valid (format YYYYMM, contoh 202611)." },
        { status: 400 }
      );
    }
    if (!(file instanceof File)) {
      return NextResponse.json(
        { ok: false, error: "File belum dipilih." },
        { status: 400 }
      );
    }

    /* --- baca excel --- */
    const buf = Buffer.from(await file.arrayBuffer());
    let wb: XLSX.WorkBook;
    try {
      wb = XLSX.read(buf, { type: "buffer" });
    } catch {
      return NextResponse.json(
        {
          ok: false,
          error:
            "File tidak dapat dibaca. Pastikan file Excel (.xlsx/.xls) yang valid.",
        },
        { status: 400 }
      );
    }

    /* --- cari sheet + baris header yang memuat kolom IDPEL --- */
    let headers: string[] = [];
    let rows: Record<string, unknown>[] = [];
    let sheetPakai = "";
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

      const raw = (aoa[headerIdx] ?? [])
        .map(norm)
        .map((h) => ALIAS[h] ?? h);
      const dataRows: Record<string, unknown>[] = [];
      for (let i = headerIdx + 1; i < aoa.length; i++) {
        const line = aoa[i] ?? [];
        if (!line.some((c) => String(c ?? "").trim() !== "")) continue;
        const o: Record<string, unknown> = {};
        raw.forEach((h, j) => {
          if (h) o[h] = line[j];
        });
        dataRows.push(o);
      }
      if (dataRows.length === 0) continue;

      headers = raw.filter(Boolean);
      rows = dataRows;
      sheetPakai = name;
      break;
    }

    if (rows.length === 0) {
      return NextResponse.json(
        {
          ok: false,
          error:
            "Kolom IDPEL tidak ditemukan pada 20 baris pertama sheet mana pun. Pastikan file memuat kolom IDPEL (standar Sorek/DPM).",
        },
        { status: 400 }
      );
    }

    /* --- kenali jenis file secara otomatis --- */
    const H = new Set(headers);
    let jenis = "";
    if (H.has("JAMNYALA") && H.has("PEMKWH")) jenis = "SOREK";
    else if (H.has("NAMA") && (H.has("NOPEL") || H.has("UNITUP"))) jenis = "DPM";
    else if (H.has("FKMKWH") || H.has("SLALWBP") || H.has("DLPD")) jenis = "DPM";
    else if (H.has("PEMKWH")) jenis = "SOREK";

    if (!jenis) {
      return NextResponse.json(
        {
          ok: false,
          error:
            "Jenis file tidak dikenali. Sorek memuat kolom BLTH/BTH, IDPEL, TARIF, DAYA, JAMNYALA, PEMKWH. DPM memuat kolom BLTH, IDPEL, NOPEL, NAMA, UNITUP, dst.",
        },
        { status: 400 }
      );
    }

    /* --- peringatan kualitas data (tidak menggagalkan) --- */
    const issues: string[] = [
      `Jenis terdeteksi: ${jenis} (sheet "${sheetPakai}").`,
    ];
    const col = (name: string): string | undefined =>
      Object.keys(rows[0]).find((k) => norm(k) === name);

    const blthKey = col("BLTH");
    if (blthKey) {
      const allowed = new Set<string>([blth, prevBlth(blth)]);
      const nyelisih = rows.filter(
        (r) => !allowed.has(String(r[blthKey] ?? "").trim())
      ).length;
      if (nyelisih > 0) {
        issues.push(
          `${nyelisih} baris berisi BLTH berbeda dari pilihan Anda (${blth}). Pastikan ini disengaja.`
        );
      }
    }

    const idpelKey = col("IDPEL");
    if (idpelKey) {
      const kosong = rows.filter(
        (r) => String(r[idpelKey] ?? "").trim() === ""
      ).length;
      if (kosong > 0) issues.push(`${kosong} baris tidak berisi IDPEL.`);
      const seen = new Set<string>();
      let dup = 0;
      for (const r of rows) {
        const v = String(r[idpelKey] ?? "").trim();
        if (v && seen.has(v)) dup += 1;
        else if (v) seen.add(v);
      }
      if (dup > 0) issues.push(`${dup} baris IDPEL duplikat terdeteksi.`);
    }

    if (jenis === "DPM") {
      const sl = col("SLALWBP");
      const si = col("SAHLWBP");
      if (sl && si) {
        const terbalik = rows.filter((r) => {
          const a = num(r[sl]);
          const b = num(r[si]);
          return a > 0 && b > 0 && b < a;
        }).length;
        if (terbalik > 0)
          issues.push(
            `${terbalik} baris stan LALU-INI terbalik (stan ini < stan lalu).`
          );
      }
    }

    /* --- simpan ke Supabase (ulp UP3, mencakup semua unit) --- */
    const MAX_ROWS = 50000;
    const disimpan = rows.slice(0, MAX_ROWS);
    if (rows.length > MAX_ROWS) {
      issues.push(
        `File berisi ${rows.length} baris; hanya ${MAX_ROWS} baris pertama disimpan.`
      );
    }

    const supabase = getSupabase();
    const { error: dbError } = await supabase.from("dpm_uploads").insert({
      ulp: "UP3",
      blth,
      jenis,
      filename: file.name,
      row_count: rows.length,
      data: disimpan,
    });

    if (dbError) {
      const msg = String(dbError.message ?? "");
      if (/relation|does not exist|schema/i.test(msg)) {
        return NextResponse.json(
          {
            ok: false,
            error:
              "Tabel 'dpm_uploads' belum ada di Supabase. Jalankan dulu SQL pembuat tabel, lalu upload ulang.",
          },
          { status: 500 }
        );
      }
      if (/JWT|api key|Invalid/i.test(msg)) {
        return NextResponse.json(
          {
            ok: false,
            error:
              "Koneksi Supabase ditolak (API key). Pastikan SUPABASE_SERVICE_ROLE_KEY sudah diisi di Environment Variables Vercel.",
          },
          { status: 500 }
        );
      }
      return NextResponse.json(
        { ok: false, error: "Gagal menyimpan ke database: " + msg },
        { status: 500 }
      );
    }

    return NextResponse.json({
      ok: true,
      rowCount: rows.length,
      issues,
      preview: rows.slice(0, 10),
      jenis,
      blth,
    });
  } catch (e) {
    return NextResponse.json(
      { ok: false, error: "Kesalahan tak terduga: " + String(e).slice(0, 200) },
      { status: 500 }
    );
  }
}

export async function GET() {
  try {
    const supabase = getSupabase();
    const { data, error } = await supabase
      .from("dpm_uploads")
      .select("id, ulp, blth, jenis, filename, row_count, uploaded_at")
      .order("id", { ascending: false })
      .limit(100);
    if (error) {
      return NextResponse.json({ ok: false, data: [], error: String(error.message) });
    }
    return NextResponse.json({ ok: true, data: data ?? [] });
  } catch (e) {
    return NextResponse.json({ ok: false, data: [], error: String(e).slice(0, 120) });
  }
}
