import { NextRequest, NextResponse } from "next/server";
import * as XLSX from "xlsx";
import zlib from "node:zlib";
import { createClient } from "@supabase/supabase-js";

export const dynamic = "force-dynamic";
export const runtime = "nodejs";

/* ============================================================
   API UPLOAD CENTER - CEK DPM Evaluasi Billing (level UP3)
   POST : unggah Excel SOREK atau DPM - jenis dikenali otomatis
         (header boleh di baris mana pun; THBLREK/BTH->BLTH, TARIP->TARIF,
         FAKM->FKMKWH). Format OLAP 'Monitoring Billing Detail' (86 kolom,
         semua stan LWBP/WBP/KVARH) terdeteksi SOREK karena memuat
         JAMNYALA+PEMKWH — bila dipakai sebagai DPM periode INI, kirim
         jenisPaksa="DPM" dari halaman (atau pilihan jenis di form).
         Dua mode:
         1) multipart form-data (file kecil, kompatibilitas lama)
         2) mode "chunk" JSON (bisa ter-gzip): file besar dibaca
            browser lalu dikirim per-bagian ±25.000 baris —
            meloloskan batas body 4,5 MB Vercel + hemat kuota.
            Retry aman: upsert onConflict (upload_group, chunk_index).
         Khusus SOREK: baris juga disalin ke tabel sorek_rows
         (blth, idpel, daya, jamnyala, pemkwh) untuk ceklis
         evaluasi cepat. Bagian pertama mengganti sorek bulan itu.
   GET  : riwayat upload terbaru (100 data, tanpa baris PESAN)
   ============================================================ */

/** Alias nama kolom file asli PLN -> nama standar */
const ALIAS: Record<string, string> = {
  BTH: "BLTH",
  TARIP: "TARIF",
  THBLREK: "BLTH", // format OLAP Monitoring Billing Detail
  FAKM: "FKMKWH", // faktor kali meter pada format OLAP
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

/** kenali jenis file dari daftar header (SOREK / DPM / "") */
function deteksiJenis(headers: string[]): string {
  const H = new Set(headers.map(norm));
  if (H.has("JAMNYALA") && H.has("PEMKWH")) return "SOREK";
  if (H.has("NAMA") && (H.has("NOPEL") || H.has("UNITUP"))) return "DPM";
  if (H.has("FKMKWH") || H.has("SLALWBP") || H.has("DLPD")) return "DPM";
  if (H.has("PEMKWH")) return "SOREK";
  return "";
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

/* salin baris SOREK ke tabel sorek_rows (ramping, untuk ceklis) */
async function simpanSorekRows(
  supabase: ReturnType<typeof createClient>,
  blth: string,
  rows: Record<string, unknown>[],
  ganti: boolean
): Promise<string | null> {
  try {
    if (ganti) {
      await supabase.from("sorek_rows").delete().eq("blth", blth);
    }
    const ramping = rows
      .map((r) => ({
        blth,
        idpel: String(r["IDPEL"] ?? "").trim(),
        daya: num(r["DAYA"]),
        jamnyala: num(r["JAMNYALA"]),
        pemkwh: num(r["PEMKWH"]),
      }))
      .filter((x) => x.idpel !== "");
    for (let i = 0; i < ramping.length; i += 5000) {
      const bagian = ramping.slice(i, i + 5000);
      const { error } = await supabase.from("sorek_rows").insert(bagian);
      if (error) return String(error.message);
    }
    return null;
  } catch (e) {
    return String(e).slice(0, 160);
  }
}

/* ---------- mode chunk: bentuk kiriman browser ---------- */

type ChunkBody = {
  blth: string;
  filename: string;
  baseFilename?: string;
  sheet: string;
  headers: string[];
  rows: Record<string, unknown>[];
  chunkIndex: number;
  totalChunks: number;
  uploadGroup: string;
  jenisPaksa?: string; // "SOREK" | "DPM" — pilihan manual dari halaman
};

const MAX_PER_CHUNK = 30000;

async function handleChunk(req: NextRequest) {
  /* body mentah: bisa ter-gzip (header x-upl-gz) */
  let raw = Buffer.from(await req.arrayBuffer());
  if (req.headers.get("x-upl-gz") === "1") {
    try {
      raw = zlib.gunzipSync(raw);
    } catch {
      return NextResponse.json(
        { ok: false, error: "Data terkirim tidak dapat dibuka (gzip rusak). Kirim ulang." },
        { status: 400 }
      );
    }
  }
  let body: ChunkBody;
  try {
    body = JSON.parse(raw.toString("utf8")) as ChunkBody;
  } catch {
    return NextResponse.json(
      { ok: false, error: "Data bagian tidak dapat dibaca. Kirim ulang." },
      { status: 400 }
    );
  }

  const blth = String(body.blth ?? "");
  const filename = String(body.filename ?? "").trim();
  const baseFilename = String(body.baseFilename ?? "").trim();
  const headers = Array.isArray(body.headers) ? body.headers.map(String) : [];
  const rows = Array.isArray(body.rows) ? body.rows : [];
  const chunkIndex = Number(body.chunkIndex ?? -1);
  const totalChunks = Number(body.totalChunks ?? 0);
  const uploadGroup = String(body.uploadGroup ?? "");

  if (!/^\d{6}$/.test(blth)) {
    return NextResponse.json(
      { ok: false, error: "BLTH tidak valid (format YYYYMM, contoh 202611)." },
      { status: 400 }
    );
  }
  if (!filename) {
    return NextResponse.json({ ok: false, error: "Nama file kosong." }, { status: 400 });
  }
  if (rows.length === 0) {
    return NextResponse.json(
      { ok: false, error: "Bagian ini tidak memuat baris data." },
      { status: 400 }
    );
  }
  if (!/^[A-Za-z0-9_-]{6,64}$/.test(uploadGroup)) {
    return NextResponse.json(
      { ok: false, error: "Identitas unggahan tidak valid." },
      { status: 400 }
    );
  }
  if (chunkIndex < 0 || totalChunks < 1 || chunkIndex >= totalChunks) {
    return NextResponse.json(
      { ok: false, error: "Nomor bagian tidak valid." },
      { status: 400 }
    );
  }

  let jenis = "";
  const jenisPaksa = String(body.jenisPaksa ?? "").toUpperCase();
  if (jenisPaksa === "SOREK" || jenisPaksa === "DPM") {
    jenis = jenisPaksa;
  } else {
    jenis = deteksiJenis(headers);
  }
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

  const disimpan = rows.slice(0, MAX_PER_CHUNK);
  const issues: string[] = [];
  if (rows.length > MAX_PER_CHUNK) {
    issues.push(
      `Bagian berisi ${rows.length} baris; hanya ${MAX_PER_CHUNK} baris pertama disimpan.`
    );
  }

  const supabase = getSupabase();

  /* bagian pertama: buang upaya lama file yang sama (unggah ulang = ganti).
     Nama file lama tanpa akhiran sheet juga ikut dibersihkan. */
  if (chunkIndex === 0) {
    const namaBerkas = [filename];
    if (baseFilename && baseFilename !== filename) namaBerkas.push(baseFilename);
    await supabase
      .from("dpm_uploads")
      .delete()
      .eq("blth", blth)
      .eq("jenis", jenis)
      .in("filename", namaBerkas)
      .or(`upload_group.is.null,upload_group.neq.${uploadGroup}`);
  }

  /* upsert: kalau bagian ini dikirim ulang (retry), tidak menjadi duplikat */
  const { error: dbError } = await supabase
    .from("dpm_uploads")
    .upsert(
      {
        ulp: "UP3",
        blth,
        jenis,
        filename,
        row_count: disimpan.length,
        data: disimpan,
        upload_group: uploadGroup,
        chunk_index: chunkIndex,
        total_chunks: totalChunks,
      },
      { onConflict: "upload_group,chunk_index" }
    );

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

  if (jenis === "SOREK") {
    const errSor = await simpanSorekRows(supabase, blth, disimpan, chunkIndex === 0);
    if (errSor) issues.push("Rekap Sorek gagal disimpan: " + errSor);
  }

  return NextResponse.json({
    ok: true,
    rowCount: disimpan.length,
    chunkIndex,
    totalChunks,
    issues,
    jenis,
    blth,
  });
}

export async function POST(req: NextRequest) {
  try {
    const ct = req.headers.get("content-type") ?? "";
    if (!ct.includes("multipart/form-data")) {
      /* ---------- mode chunk (file besar, dari browser) ---------- */
      return await handleChunk(req);
    }

    /* ---------- mode multipart (file kecil, kompatibilitas) ---------- */
    const form = await req.formData();
    const blth = String(form.get("blth") ?? "");
    const file = form.get("file");
    const jenisForm = String(form.get("jenis") ?? "").toUpperCase();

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

    let jenis = "";
    if (jenisForm === "SOREK" || jenisForm === "DPM") jenis = jenisForm;
    else jenis = deteksiJenis(headers);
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

    /* pesan khusus format OLAP Monitoring Billing Detail (punya JAMNYALA
       + stan KVARH — beda dari Monitoring DPM Detail yang tanpa JAMNYALA) */
    const setHeader = new Set(headers.map(norm));
    if (setHeader.has("JAMNYALA") && setHeader.has("SAHKVARH")) {
      issues.push(
        `Format OLAP Monitoring Billing Detail terdeteksi — semua stan LWBP/WBP/KVARH tersimpan. Jenis dipakai: ${jenis}` +
          (jenis === "SOREK"
            ? " (bila file ini hendak dipakai sebagai DPM periode INI, unggah ulang dengan jenis DPM)"
            : "") +
          "."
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

    if (jenis === "SOREK") {
      const errSor = await simpanSorekRows(supabase, blth, disimpan, true);
      if (errSor) issues.push("Rekap Sorek gagal disimpan: " + errSor);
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
      .select(
        "id, ulp, blth, jenis, filename, row_count, uploaded_at, upload_group, chunk_index, total_chunks"
      )
      .neq("jenis", "PESAN")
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

/* ============================================================
   DELETE : hapus data upload
   ?id=N          → hapus satu baris unggahan
   ?group=UUID     → hapus satu unggahan utuh (semua bagian/chunk)
   ?semua=1       → hapus SEMUA data (dpm_uploads + sorek_rows)
   Khusus SOREK: bila tidak ada unggahan SOREK lain pada bulan
   tersebut, baris sorek_rows bulan itu juga dihapus.
   ============================================================ */

export async function DELETE(req: NextRequest) {
  try {
    const sp = req.nextUrl.searchParams;
    const id = sp.get("id");
    const group = sp.get("group");
    const semua = sp.get("semua");

    const supabase = getSupabase();

    /* bila bulan SOREK sudah tidak punya unggahan lain → bersihkan sorek_rows */
    const bersihkanSorekBulan = async (blth: string) => {
      if (!/^\d{6}$/.test(blth)) return;
      const { data: sisa } = await supabase
        .from("dpm_uploads")
        .select("id")
        .eq("jenis", "SOREK")
        .eq("blth", blth)
        .limit(1);
      if (!sisa || sisa.length === 0) {
        await supabase.from("sorek_rows").delete().eq("blth", blth);
      }
    };

    if (semua === "1") {
      const { data: sor, error: eSor } = await supabase
        .from("dpm_uploads")
        .select("blth")
        .eq("jenis", "SOREK");
      if (eSor) {
        return NextResponse.json(
          { ok: false, error: "Gagal membaca data: " + String(eSor.message) },
          { status: 500 }
        );
      }
      const bulan = new Set((sor ?? []).map((r) => String(r.blth)));
      /* PESAN tidak ikut terhapus — menu Pesan punya hapus sendiri */
      const { error } = await supabase
        .from("dpm_uploads")
        .delete()
        .neq("jenis", "PESAN")
        .gte("id", 0);
      if (error) {
        return NextResponse.json(
          { ok: false, error: "Gagal menghapus: " + String(error.message) },
          { status: 500 }
        );
      }
      for (const b of bulan) {
        await supabase.from("sorek_rows").delete().eq("blth", b);
      }
      return NextResponse.json({ ok: true, deleted: "semua" });
    }

    if (group) {
      if (!/^[A-Za-z0-9_-]{6,64}$/.test(group)) {
        return NextResponse.json(
          { ok: false, error: "Identitas unggahan tidak valid." },
          { status: 400 }
        );
      }
      const { data: gRows, error: eG } = await supabase
        .from("dpm_uploads")
        .select("blth, jenis")
        .eq("upload_group", group);
      if (eG) {
        return NextResponse.json(
          { ok: false, error: "Gagal membaca data: " + String(eG.message) },
          { status: 500 }
        );
      }
      const { error } = await supabase
        .from("dpm_uploads")
        .delete()
        .eq("upload_group", group);
      if (error) {
        return NextResponse.json(
          { ok: false, error: "Gagal menghapus: " + String(error.message) },
          { status: 500 }
        );
      }
      const bulan = new Set(
        (gRows ?? []).filter((r) => r.jenis === "SOREK").map((r) => String(r.blth))
      );
      for (const b of bulan) {
        await bersihkanSorekBulan(b);
      }
      return NextResponse.json({ ok: true, deleted: gRows?.length ?? 0 });
    }

    if (id && /^\d+$/.test(id)) {
      const { data: row, error: eR } = await supabase
        .from("dpm_uploads")
        .select("blth, jenis")
        .eq("id", Number(id))
        .limit(1);
      if (eR) {
        return NextResponse.json(
          { ok: false, error: "Gagal membaca data: " + String(eR.message) },
          { status: 500 }
        );
      }
      const { error } = await supabase.from("dpm_uploads").delete().eq("id", Number(id));
      if (error) {
        return NextResponse.json(
          { ok: false, error: "Gagal menghapus: " + String(error.message) },
          { status: 500 }
        );
      }
      if (row && row[0] && row[0].jenis === "SOREK") {
        await bersihkanSorekBulan(String(row[0].blth));
      }
      return NextResponse.json({ ok: true, deleted: 1 });
    }

    return NextResponse.json(
      { ok: false, error: "Parameter id / group / semua diperlukan." },
      { status: 400 }
    );
  } catch (e) {
    return NextResponse.json(
      { ok: false, error: "Kesalahan tak terduga: " + String(e).slice(0, 160) },
      { status: 500 }
    );
  }
}
