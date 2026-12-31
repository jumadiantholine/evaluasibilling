import { NextRequest, NextResponse } from "next/server";
import { createClient } from "@supabase/supabase-js";

export const dynamic = "force-dynamic";
export const runtime = "nodejs";

/* ============================================================
   API PESAN — papan pesan internal aplikasi (menu "Pesan")
   Disimpan pada tabel dpm_uploads dengan jenis = 'PESAN'
   (tanpa perubahan database apa pun):
     ulp        -> unit pengirim (mis. "UP3 BANYUWANGI")
     blth       -> periode terkait ('' bila umum)
     filename   -> nama pengirim
     data       -> { kategori, isi, periode }
   Baris PESAN tidak pernah muncul di riwayat upload, rekap
   sorek, maupun ceklis (semuanya memfilter jenis).

   GET    : daftar pesan terbaru (maks 200)
   POST   : kirim pesan { nama, unit, kategori, isi, periode? }
   DELETE : ?id=N  hapus satu pesan
   ============================================================ */

const KATEGORI = ["INFO", "URGENT", "TUGAS", "LAPORAN", "ARAHAN"] as const;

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

export type PesanItem = {
  id: number;
  nama: string;
  unit: string;
  kategori: string;
  isi: string;
  periode: string;
  waktu: string;
};

function bersih(v: unknown, maks: number): string {
  return String(v ?? "").replace(/\s+/g, " ").trim().slice(0, maks);
}

export async function GET() {
  try {
    const supabase = getSupabase();
    const { data, error } = await supabase
      .from("dpm_uploads")
      .select("id, ulp, blth, filename, data, uploaded_at")
      .eq("jenis", "PESAN")
      .order("id", { ascending: false })
      .limit(200);
    if (error) {
      return NextResponse.json(
        { ok: false, data: [], error: String(error.message) },
        { status: 500 }
      );
    }
    const pesan: PesanItem[] = (data ?? []).map((r) => {
      const d =
        r.data && typeof r.data === "object" && !Array.isArray(r.data)
          ? (r.data as Record<string, unknown>)
          : {};
      return {
        id: Number(r.id),
        nama: String(r.filename ?? "").trim(),
        unit: String(r.ulp ?? "").trim(),
        kategori: bersih(d.kategori, 12) || "INFO",
        isi: String(d.isi ?? "").trim(),
        periode: String(d.periode ?? r.blth ?? "").trim(),
        waktu: String(r.uploaded_at ?? ""),
      };
    });
    return NextResponse.json({ ok: true, data: pesan });
  } catch (e) {
    return NextResponse.json(
      { ok: false, data: [], error: String(e).slice(0, 160) },
      { status: 500 }
    );
  }
}

export async function POST(req: NextRequest) {
  try {
    let body: Record<string, unknown>;
    try {
      body = (await req.json()) as Record<string, unknown>;
    } catch {
      return NextResponse.json(
        { ok: false, error: "Data pesan tidak dapat dibaca." },
        { status: 400 }
      );
    }

    const nama = bersih(body.nama, 60);
    const unit = bersih(body.unit, 40) || "UP3 BANYUWANGI";
    const kategori = bersih(body.kategori, 12).toUpperCase();
    const isi = String(body.isi ?? "")
      .trim()
      .slice(0, 1500);
    const periode = /^\d{6}$/.test(String(body.periode ?? ""))
      ? String(body.periode)
      : "";

    if (nama.length < 2) {
      return NextResponse.json(
        { ok: false, error: "Nama pengirim minimal 2 huruf." },
        { status: 400 }
      );
    }
    if (!KATEGORI.includes(kategori as (typeof KATEGORI)[number])) {
      return NextResponse.json(
        { ok: false, error: "Kategori pesan tidak dikenal." },
        { status: 400 }
      );
    }
    if (isi.length < 2) {
      return NextResponse.json(
        { ok: false, error: "Isi pesan masih kosong." },
        { status: 400 }
      );
    }

    const supabase = getSupabase();
    const { data, error } = await supabase
      .from("dpm_uploads")
      .insert({
        ulp: unit,
        blth: periode,
        jenis: "PESAN",
        filename: nama,
        row_count: 0,
        data: { kategori, isi, periode },
      })
      .select("id")
      .single();

    if (error) {
      const msg = String(error.message ?? "");
      /* bila tabel masih memakai check constraint jenis lama */
      if (/check|constraint/i.test(msg)) {
        return NextResponse.json(
          {
            ok: false,
            error:
              "Tabel belum mengizinkan jenis PESAN. Jalankan sekali di Supabase SQL Editor: " +
              "alter table public.dpm_uploads drop constraint if exists dpm_uploads_jenis_check;",
          },
          { status: 500 }
        );
      }
      return NextResponse.json(
        { ok: false, error: "Gagal mengirim pesan: " + msg.slice(0, 140) },
        { status: 500 }
      );
    }
    return NextResponse.json({ ok: true, id: data?.id ?? null });
  } catch (e) {
    return NextResponse.json(
      { ok: false, error: "Kesalahan tak terduga: " + String(e).slice(0, 140) },
      { status: 500 }
    );
  }
}

export async function DELETE(req: NextRequest) {
  try {
    const id = req.nextUrl.searchParams.get("id");
    if (!id || !/^\d+$/.test(id)) {
      return NextResponse.json(
        { ok: false, error: "Parameter id diperlukan." },
        { status: 400 }
      );
    }
    const supabase = getSupabase();
    const { error } = await supabase
      .from("dpm_uploads")
      .delete()
      .eq("id", Number(id))
      .eq("jenis", "PESAN");
    if (error) {
      return NextResponse.json(
        { ok: false, error: "Gagal menghapus pesan: " + String(error.message) },
        { status: 500 }
      );
    }
    return NextResponse.json({ ok: true });
  } catch (e) {
    return NextResponse.json(
      { ok: false, error: "Kesalahan tak terduga: " + String(e).slice(0, 140) },
      { status: 500 }
    );
  }
}
