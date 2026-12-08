"use client";

import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { motion } from "framer-motion";
import { Toaster, toast } from "sonner";
import {
  Bar,
  BarChart,
  CartesianGrid,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from "recharts";
import {
  AlertTriangle,
  BarChart3,
  CalendarDays,
  CheckCircle2,
  ChevronDown,
  Clock,
  Database,
  Download,
  FileDown,
  FileSpreadsheet,
  Filter,
  ListChecks,
  Loader2,
  MapPin,
  RefreshCw,
  Search,
  Sigma,
  UploadCloud,
  Users,
  X,
  XCircle,
  Zap,
} from "lucide-react";
import * as XLSX from "xlsx";

/* ============================================================
   CEK DPM — Evaluasi Billing · UP3 Banyuwangi
   - Satu menu upload: Sorek / DPM dikenali OTOMATIS
   - Rekap Sorek per bulan (tanpa detail baris)
   - CEKLIS EVALUASI: rumus persis Excel CEK DPM F2,
     data ditampilkan SEMUA (data ganda dihapus satu),
     filter dapat dipilih BEBERAPA sekaligus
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

function blthLabel(v: string): string {
  const y = v.slice(0, 4);
  const m = Number(v.slice(4, 6)) - 1;
  return m >= 0 && m < 12 ? `${BULAN[m]} ${y}` : v;
}

const nf = new Intl.NumberFormat("id-ID");
const dateFmt = new Intl.DateTimeFormat("id-ID", {
  weekday: "long",
  day: "numeric",
  month: "long",
  year: "numeric",
  timeZone: "Asia/Jakarta",
});
const clockFmt = new Intl.DateTimeFormat("id-ID", {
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

type SorekRekap = {
  blth: string;
  baris: number;
  files: number;
  terakhir: string;
};

type BarisData = {
  _id: number;
  blth: string;
  idpel: string;
  filename: string | null;
};

/* ---------- ceklis evaluasi (rumus CEK DPM F2) ---------- */

type CeklisRow = {
  idpel: string;
  nama: string;
  unitup: string;
  tarif: string;
  daya: number;
  fk: number;
  stanLalu: number;
  stanCabut: number;
  stanPasang: number;
  stanIni: number;
  kwh: number;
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
};

const CEK_TABLE: CekColDef[] = [
  { k: "idpel", label: "IDPEL", t: "txt" },
  { k: "nama", label: "NAMA", t: "txt" },
  { k: "unitup", label: "UNITUP", t: "txt" },
  { k: "tarif", label: "TARIF", t: "txt" },
  { k: "daya", label: "DAYA", t: "num" },
  { k: "fk", label: "FKMKWH", t: "num" },
  { k: "stanLalu", label: "STAN LALU", t: "num" },
  { k: "stanCabut", label: "STAN CABUT", t: "num" },
  { k: "stanPasang", label: "STAN PASANG", t: "num" },
  { k: "stanIni", label: "STAN INI", t: "num" },
  { k: "kwh", label: "KWH", t: "num" },
  { k: "kwhEmin", label: "KWH EMIN", t: "num" },
  { k: "kwhIni", label: "KWH INI", t: "num" },
  { k: "dlpdLm", label: "DLPD LM", t: "txt" },
  { k: "dlpd", label: "DLPD", t: "txt" },
  { k: "cekStan", label: "CEK STAN LALU INI", t: "status" },
  { k: "dayaLalu", label: "DAYA LALU", t: "num" },
  { k: "kwhLalu", label: "KWH LALU", t: "num" },
  { k: "jnLalu", label: "JN LALU", t: "num" },
  { k: "jnReal", label: "JN REAL", t: "num" },
  { k: "gap", label: "GAP", t: "num" },
  { k: "prosentase", label: "PROSENTASE", t: "pct" },
  { k: "cekPecahan", label: "CEK PECAHAN", t: "status" },
  { k: "gapEmin", label: "GAP EMIN", t: "num" },
  { k: "pdBongkar", label: "PD BONGKAR PASANG", t: "num" },
  { k: "stanGamet", label: "STAN PASANG GAMET TIDAK 0", t: "status" },
  { k: "pecahanVsIni", label: "PECAHAN VS INI", t: "status" },
];

/* filter status yang bisa dipilih BEBERAPA sekaligus */
type CekStatusKey = "TERBALIK" | "GAMET" | "PD" | "SALAH" | "TANPA SOREK";
const CEK_STATUS: CekStatusKey[] = ["TERBALIK", "GAMET", "PD", "SALAH", "TANPA SOREK"];

function cekCocokStatus(r: CeklisRow, f: CekStatusKey): boolean {
  if (f === "TERBALIK") return r.cekStan === "TERBALIK";
  if (f === "GAMET") return r.cekPecahan === "GAMET";
  if (f === "PD") return r.cekPecahan === "PD";
  if (f === "SALAH") return r.stanGamet === "SALAH" || r.pecahanVsIni === "SALAH";
  return r.dayaLalu === null; // TANPA SOREK
}

/* filter AutoFilter per kolom teks ceklis */
type CekFilterCol = "unitup" | "tarif" | "dlpdLm" | "dlpd";
const CEK_FILTER_COLS: CekFilterCol[] = ["unitup", "tarif", "dlpdLm", "dlpd"];
const CEK_FILTER_LABEL: Record<CekFilterCol, string> = {
  unitup: "UNITUP",
  tarif: "TARIF",
  dlpdLm: "DLPD LM",
  dlpd: "DLPD",
};

function cekVal(r: CeklisRow, c: CekFilterCol): string {
  if (c === "unitup") return r.unitup;
  if (c === "tarif") return r.tarif;
  if (c === "dlpdLm") return r.dlpdLm;
  return r.dlpd;
}

/* ---------- upload anti-gagal: baca Excel di browser ---------- */

const ALIAS: Record<string, string> = { BTH: "BLTH", TARIP: "TARIF" };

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

function CountUp({ value, duration = 850 }: { value: number; duration?: number }) {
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

/* ---------- kartu statistik (tanpa deskripsi) ---------- */

function StatCard({
  icon: Icon,
  label,
  value,
  accent,
  delay,
}: {
  icon: React.ComponentType<{ className?: string }>;
  label: string;
  value: React.ReactNode;
  accent: string;
  delay: number;
}) {
  return (
    <motion.div
      initial={{ opacity: 0, y: 14 }}
      animate={{ opacity: 1, y: 0 }}
      transition={{ duration: 0.45, delay }}
      className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm transition-all hover:-translate-y-0.5 hover:shadow-lg hover:shadow-slate-200/70"
    >
      <span className={"flex h-9 w-9 items-center justify-center rounded-xl " + accent}>
        <Icon className="h-4 w-4" />
      </span>
      <p className="mt-3 text-2xl font-extrabold tracking-tight text-slate-900 sm:text-[26px]">
        {value}
      </p>
      <p className="mt-0.5 text-[11px] font-bold uppercase tracking-wide text-slate-400">
        {label}
      </p>
    </motion.div>
  );
}

/* ---------- pill status untuk ceklis ---------- */

function StatusPill({ v }: { v: string }) {
  if (!v) return <span className="text-slate-300">—</span>;
  const warna: Record<string, string> = {
    BENAR: "bg-emerald-100 text-emerald-700",
    TERBALIK: "bg-red-100 text-red-700",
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

  /* ---- ceklis evaluasi ---- */
  const [cekLalu, setCekLalu] = useState<string>(months[1]?.value ?? "");
  const [cekIni, setCekIni] = useState<string>(months[0]?.value ?? "");
  const [cekRows, setCekRows] = useState<CeklisRow[]>([]);
  const [cekRing, setCekRing] = useState({
    total: 0, benar: 0, terbalik: 0, pd: 0, gamet: 0,
    gametSalah: 0, vsIniSalah: 0, tanpaSorek: 0,
  });
  const [cekSumber, setCekSumber] = useState<{
    dpmIni: number; dpmUnik: number; sorekLalu: number; duplikat: number;
  } | null>(null);
  const [cekLoading, setCekLoading] = useState(false);
  const [cekError, setCekError] = useState<string | null>(null);
  const [cekDone, setCekDone] = useState(false);
  const [cekCari, setCekCari] = useState("");
  const [cekFilters, setCekFilters] = useState<CekStatusKey[]>([]);
  const [cekColPilihan, setCekColPilihan] = useState<Partial<Record<CekFilterCol, string[]>>>({});
  const [cekBukaCol, setCekBukaCol] = useState<CekFilterCol | null>(null);
  const [cekPanelPos, setCekPanelPos] = useState({ x: 0, y: 0 });
  const [cekCariCol, setCekCariCol] = useState("");
  const [cekMax, setCekMax] = useState(800);
  const sentinelRef = useRef<HTMLDivElement | null>(null);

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
        rows?: BarisData[];
        sorekRekap?: SorekRekap[];
      };
      setDpmBaris((json.rows ?? []).length);
      setSorekRekap(json.sorekRekap ?? []);
    } catch {
      /* biarkan rekap kosong */
    }
  }, []);

  useEffect(() => {
    refreshRows();
  }, [refreshRows]);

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

      /* validasi per sheet: jenis harus dikenali */
      const valid: ParsedSheet[] = [];
      const ditolak: string[] = [];
      for (const s of sheets) {
        if (deteksiJenis(s.headers)) valid.push(s);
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
        const jenis = deteksiJenis(s.headers);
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
          issues.push(`BLTH data terbaca ${blthSheet} — yang dipakai: ${blthSheet}.`);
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
      const res = await fetch(`/api/ceklis?lalu=${cekLalu}&ini=${cekIni}`, {
        cache: "no-store",
      });
      const json = (await res.json()) as {
        ok?: boolean;
        rows?: CeklisRow[];
        ringkasan?: typeof cekRing;
        sumber?: { dpmIni: number; dpmUnik: number; sorekLalu: number; duplikat?: number };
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
          }
        );
        const s = json.sumber ?? null;
        setCekSumber(
          s
            ? {
                dpmIni: s.dpmIni,
                dpmUnik: s.dpmUnik,
                sorekLalu: s.sorekLalu,
                duplikat: s.duplikat ?? s.dpmIni - s.dpmUnik,
              }
            : null
        );
        setCekFilters([]);
        setCekColPilihan({});
        setCekCari("");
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

  /* ---------- ceklis: interaksi filter multi ---------- */

  function toggleStatus(f: CekStatusKey) {
    setCekFilters((cur) =>
      cur.includes(f) ? cur.filter((x) => x !== f) : [...cur, f]
    );
  }

  function toggleCekNilai(c: CekFilterCol, v: string) {
    setCekColPilihan((p) => {
      const cur = p[c] ?? [];
      const nxt = cur.includes(v) ? cur.filter((x) => x !== v) : [...cur, v];
      const q = { ...p };
      if (nxt.length === 0) delete q[c];
      else q[c] = nxt;
      return q;
    });
  }

  function hapusCekCol(c: CekFilterCol) {
    setCekColPilihan((p) => {
      const q = { ...p };
      delete q[c];
      return q;
    });
  }

  function resetCekFilter() {
    setCekFilters([]);
    setCekColPilihan({});
    setCekCari("");
    setCekBukaCol(null);
  }

  function bukaCekPanel(c: CekFilterCol, e: React.MouseEvent<HTMLButtonElement>) {
    const rect = e.currentTarget.getBoundingClientRect();
    const x = Math.max(8, Math.min(rect.left, window.innerWidth - 252));
    let y = rect.bottom + 6;
    if (y + 400 > window.innerHeight) y = Math.max(8, rect.top - 406);
    setCekPanelPos({ x, y });
    setCekCariCol("");
    setCekBukaCol(c);
  }

  /* ---------- ceklis: turunan data ---------- */

  const cekUnik = useMemo(() => {
    const out: Partial<Record<CekFilterCol, { v: string; n: number }[]>> = {};
    for (const c of CEK_FILTER_COLS) {
      const hitung = new Map<string, number>();
      for (const r of cekRows) {
        const v = cekVal(r, c);
        hitung.set(v, (hitung.get(v) ?? 0) + 1);
      }
      const arr = Array.from(hitung.entries()).map(([v, n]) => ({ v, n }));
      arr.sort((a, b) => a.v.localeCompare(b.v, "id"));
      out[c] = arr;
    }
    return out;
  }, [cekRows]);

  const cekTampil = useMemo(() => {
    const q = cekCari.trim().toLowerCase();
    const cols = Object.keys(cekColPilihan) as CekFilterCol[];
    return cekRows.filter((r) => {
      if (cekFilters.length > 0 && !cekFilters.some((f) => cekCocokStatus(r, f)))
        return false;
      for (const c of cols) {
        const sel = cekColPilihan[c];
        if (sel && sel.length > 0 && !sel.includes(cekVal(r, c))) return false;
      }
      if (!q) return true;
      return (
        r.idpel.toLowerCase().includes(q) ||
        r.nama.toLowerCase().includes(q) ||
        r.unitup.toLowerCase().includes(q)
      );
    });
  }, [cekRows, cekFilters, cekColPilihan, cekCari]);

  const cekListPanel = useMemo(() => {
    if (!cekBukaCol) return [];
    const arr = cekUnik[cekBukaCol] ?? [];
    const q = cekCariCol.trim().toLowerCase();
    const hasil = q ? arr.filter((x) => x.v.toLowerCase().includes(q)) : arr;
    return hasil.slice(0, 400);
  }, [cekBukaCol, cekUnik, cekCariCol]);

  /* reset jumlah tampil saat data / filter berubah */
  useEffect(() => {
    setCekMax(800);
  }, [cekRows, cekFilters, cekColPilihan, cekCari]);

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
    return <span className="text-slate-600">{s || "—"}</span>;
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
    a.download = `ceklis-evaluasi-${cekIni}-${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
    toast.success(`CSV ceklis diekspor — ${nf.format(cekTampil.length)} baris`);
  }

  /* ---------- statistik & grafik dari riwayat ---------- */
  const stats = useMemo(() => {
    const groups = new Set<string>();
    let tunggal = 0;
    for (const h of history) {
      if (h.upload_group) groups.add(h.upload_group);
      else tunggal += 1;
    }
    const totalUpload = groups.size + tunggal;
    const totalBaris = history.reduce((s, h) => s + (h.row_count ?? 0), 0);
    const periode = new Set(history.map((h) => h.blth)).size;
    const blthIni = history.filter((h) => h.blth === (months[0]?.value ?? "")).length;
    return { totalUpload, totalBaris, periode, blthIni };
  }, [history, months]);

  const chartData = useMemo(
    () =>
      ["SOREK", "DPM"].map((j) => ({
        jenis: j,
        baris: history
          .filter((h) => h.jenis === j)
          .reduce((s, h) => s + (h.row_count ?? 0), 0),
      })),
    [history]
  );

  const sorekStatus = useMemo(() => {
    const totalPlg = sorekRekap.reduce((s, r) => s + r.baris, 0);
    const untukLalu = sorekRekap.find((r) => r.blth === cekLalu) ?? null;
    const untukIni = sorekRekap.find((r) => r.blth === cekIni) ?? null;
    return { totalPlg, untukLalu, untukIni };
  }, [sorekRekap, cekLalu, cekIni]);

  const jumlahFilterAktif =
    cekFilters.length +
    Object.keys(cekColPilihan).length +
    (cekCari.trim() !== "" ? 1 : 0);

  return (
    <div className="pb-16">
      {/* ================= HERO ================= */}
      <section className="relative overflow-hidden rounded-3xl bg-slate-900 px-6 py-10 text-white shadow-2xl shadow-slate-900/30 sm:px-10 sm:py-12">
        <div className="aurora aurora-1" style={{ top: "-6rem", left: "-5rem" }} />
        <div className="aurora aurora-2" style={{ bottom: "-8rem", left: "30%" }} />
        <div className="aurora aurora-3" style={{ top: "-4rem", right: "-6rem" }} />
        <div className="dotgrid pointer-events-none absolute inset-0 opacity-50" />

        <div className="relative max-w-3xl">
          <motion.div
            initial={{ opacity: 0, y: 16 }}
            animate={{ opacity: 1, y: 0 }}
            transition={{ duration: 0.5 }}
          >
            <span className="inline-flex items-center gap-2 rounded-full bg-white/10 px-3 py-1 text-[11px] font-bold uppercase tracking-wider ring-1 ring-white/15 backdrop-blur">
              <span className="h-1.5 w-1.5 rounded-full bg-emerald-400" />
              UP3 Banyuwangi
            </span>
            <h1 className="mt-4 text-3xl font-extrabold leading-tight tracking-tight sm:text-[42px]">
              Evaluasi Billing
              <span className="block bg-gradient-to-r from-sky-300 via-cyan-300 to-emerald-300 bg-clip-text text-transparent">
                Ceklis Rumus CEK DPM F2
              </span>
            </h1>
          </motion.div>

          <motion.div
            initial={{ opacity: 0, y: 16 }}
            animate={{ opacity: 1, y: 0 }}
            transition={{ duration: 0.5, delay: 0.12 }}
            className="mt-6 flex flex-wrap items-center gap-3"
          >
            <span className="inline-flex items-center gap-2 rounded-xl bg-white/10 px-3 py-2 text-xs font-semibold text-slate-200 ring-1 ring-white/10 backdrop-blur">
              <Clock className="h-3.5 w-3.5 text-sky-300" />
              {now ? `${dateFmt.format(now)} · ${clockFmt.format(now)} WIB` : "—"}
            </span>
            <span className="inline-flex items-center gap-2 rounded-xl bg-white/10 px-3 py-2 text-xs font-semibold text-slate-200 ring-1 ring-white/10 backdrop-blur">
              <MapPin className="h-3.5 w-3.5 text-emerald-300" />
              Level UP3
            </span>
          </motion.div>
        </div>
      </section>

      {/* ================= LANGKAH 1 : PERIODE + UPLOAD ================= */}
      <motion.section
        initial={{ opacity: 0, y: 18 }}
        animate={{ opacity: 1, y: 0 }}
        transition={{ duration: 0.5, delay: 0.08 }}
        className="mt-6 rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6"
      >
        <div className="mb-4 flex flex-wrap items-center justify-between gap-2">
          <h2 className="flex items-center gap-2.5 text-lg font-bold text-slate-900">
            <span className="flex h-7 w-7 items-center justify-center rounded-lg bg-slate-900 text-[13px] font-extrabold text-white">
              1
            </span>
            Pusat Upload
          </h2>
          <span
            className={
              "inline-flex items-center gap-2 rounded-xl px-3 py-1.5 text-xs font-bold ring-1 " +
              (siap
                ? "bg-emerald-50 text-emerald-800 ring-emerald-200"
                : "bg-amber-50 text-amber-700 ring-amber-200")
            }
          >
            {siap ? (
              <>
                <CheckCircle2 className="h-3.5 w-3.5" />
                BLTH {blth}
              </>
            ) : (
              <>
                <AlertTriangle className="h-3.5 w-3.5" />
                Pilih BLTH dulu
              </>
            )}
          </span>
        </div>

        <div className="grid gap-6 lg:grid-cols-5">
          <div className="lg:col-span-2">
            <label className="mb-1.5 block text-[11px] font-bold uppercase tracking-wide text-slate-400">
              BLTH
            </label>
            <div className="relative">
              <CalendarDays className="pointer-events-none absolute left-3.5 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" />
              <select
                value={blth}
                disabled={locked}
                onChange={(e) => setBlth(e.target.value)}
                className="w-full appearance-none rounded-xl border-2 border-slate-200 bg-slate-50 py-3 pl-10 pr-10 text-sm font-semibold text-slate-800 outline-none transition focus:border-slate-500 focus:bg-white disabled:cursor-not-allowed"
              >
                {months.map((m) => (
                  <option key={m.value} value={m.value}>
                    {m.label}
                  </option>
                ))}
              </select>
              <ChevronDown className="pointer-events-none absolute right-3.5 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" />
            </div>

            <a
              href="/templates/template-sorek.xlsx"
              download
              className="mt-3 flex w-full items-center justify-center gap-2 rounded-xl border-2 border-dashed border-emerald-300 bg-emerald-50/50 py-3 text-xs font-extrabold text-emerald-700 transition hover:border-emerald-500 hover:bg-emerald-50"
            >
              <FileDown className="h-4 w-4" />
              Unduh Template Sorek
            </a>
          </div>

          <div className="lg:col-span-3">
            {file && (
              <div className="mb-4 flex items-center gap-3 rounded-xl bg-slate-50 p-3 ring-1 ring-slate-200">
                <FileSpreadsheet className="h-8 w-8 shrink-0 text-emerald-600" />
                <div className="min-w-0 flex-1">
                  <p className="truncate text-sm font-bold text-slate-800">{file.name}</p>
                  <p className="text-[11px] text-slate-500">{fmtSize(file.size)}</p>
                </div>
                <button
                  type="button"
                  disabled={locked}
                  onClick={() => pickFile(null)}
                  className="rounded-lg p-1.5 text-slate-400 transition hover:bg-red-50 hover:text-red-500 disabled:opacity-40"
                  aria-label="Hapus pilihan file"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
            )}

            <label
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
                "flex cursor-pointer flex-col items-center justify-center rounded-2xl border-2 border-dashed px-4 py-8 text-center transition-all " +
                (dragging
                  ? "scale-[1.01] border-emerald-500 bg-emerald-50/60"
                  : file
                  ? "border-emerald-300 bg-emerald-50/40"
                  : "border-slate-300 bg-slate-50/60 hover:border-slate-400 hover:bg-slate-100/60")
              }
            >
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls"
                className="hidden"
                onChange={(e) => pickFile(e.target.files?.[0] ?? null)}
              />
              <UploadCloud
                className={
                  "h-10 w-10 " +
                  (dragging ? "floaty text-emerald-500" : file ? "text-emerald-500" : "text-slate-300")
                }
              />
              <p className="mt-2.5 text-sm font-bold text-slate-700">
                Tarik file Excel ke sini
              </p>
            </label>

            <motion.button
              type="button"
              whileTap={{ scale: 0.98 }}
              onClick={doUpload}
              disabled={!siap || !file || locked}
              className="mt-4 flex w-full items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-emerald-600 to-teal-500 py-3.5 text-sm font-extrabold text-white shadow-lg shadow-emerald-600/25 transition hover:from-emerald-700 hover:to-teal-600 disabled:cursor-not-allowed disabled:from-slate-300 disabled:to-slate-300 disabled:shadow-none"
            >
              {locked ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  Mengunggah… {pct}%
                </>
              ) : (
                <>
                  <Zap className="h-4 w-4" />
                  Unggah
                </>
              )}
            </motion.button>

            {phase === "uploading" && (
              <div className="mt-4">
                <div className="flex items-center justify-between text-xs font-bold">
                  <span className="text-slate-600">{upLabel || "Mengunggah file…"}</span>
                  <span className="text-emerald-700">{pct < 100 ? `${pct}%` : "sebentar…"}</span>
                </div>
                <div className="p-track mt-2">
                  {pct < 100 ? (
                    <div className="p-fill" style={{ width: `${pct}%` }} />
                  ) : (
                    <div className="p-shim" />
                  )}
                </div>
              </div>
            )}

            {/* hasil sukses: rekap per sheet */}
            {phase === "done" && result?.ok && (
              <div className="mt-5 rounded-2xl bg-emerald-50/70 p-4 ring-1 ring-emerald-200">
                <div className="flex items-center gap-2">
                  <CheckCircle2 className="h-5 w-5 shrink-0 text-emerald-600" />
                  <p className="text-sm font-extrabold text-emerald-800">
                    Berhasil — {(result.sheets ?? []).length} sheet tersimpan
                  </p>
                </div>
                <div className="mt-2 space-y-2">
                  {(result.sheets ?? []).map((s, i) => (
                    <div key={i} className="rounded-xl bg-white/80 p-2.5 ring-1 ring-emerald-100">
                      <p className="text-xs font-bold text-slate-800">
                        <span
                          className={
                            "mr-2 rounded-md px-1.5 py-0.5 text-[10px] font-extrabold " +
                            (s.jenis === "DPM"
                              ? "bg-sky-100 text-sky-700"
                              : "bg-emerald-100 text-emerald-700")
                          }
                        >
                          {s.jenis}
                        </span>
                        sheet &ldquo;{s.sheet}&rdquo; · BLTH {blthLabel(s.blth)} ·{" "}
                        {nf.format(s.rowCount)} baris
                      </p>
                      {s.issues.length > 0 && (
                        <ul className="mt-1 space-y-0.5">
                          {s.issues.map((it, j) => (
                            <li key={j} className="flex gap-1.5 text-[10px] leading-snug text-amber-700">
                              <AlertTriangle className="mt-0.5 h-3 w-3 shrink-0" />
                              {it}
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>
                  ))}
                </div>
              </div>
            )}

            {/* hasil gagal */}
            {phase === "error" && result && (
              <div className="mt-5 rounded-2xl bg-red-50 p-4 ring-1 ring-red-200">
                <div className="flex items-center gap-2">
                  <XCircle className="h-5 w-5 shrink-0 text-red-600" />
                  <p className="text-sm font-extrabold text-red-700">Upload gagal</p>
                </div>
                <p className="mt-1 text-[11px] leading-relaxed text-red-700">{result.error}</p>
              </div>
            )}
          </div>
        </div>
      </motion.section>

      {/* ================= STATISTIK ================= */}
      <section className="mt-6 grid grid-cols-2 gap-4 xl:grid-cols-4">
        <StatCard
          icon={CheckCircle2}
          label="Periode Sorek Terupload"
          value={<CountUp value={sorekRekap.length} />}
          accent="bg-emerald-100 text-emerald-700"
          delay={0.1}
        />
        <StatCard
          icon={Users}
          label="Total Pelanggan Sorek"
          value={<CountUp value={sorekStatus.totalPlg} />}
          accent="bg-sky-100 text-sky-700"
          delay={0.16}
        />
        <StatCard
          icon={Database}
          label="Baris DPM Tersimpan"
          value={<CountUp value={dpmBaris} />}
          accent="bg-slate-900 text-white"
          delay={0.22}
        />
        <StatCard
          icon={Zap}
          label="Upload Tersimpan"
          value={<CountUp value={stats.totalUpload} />}
          accent="bg-amber-100 text-amber-700"
          delay={0.28}
        />
      </section>

      {/* ================= REKAP SOREK ================= */}
      <section className="mt-6 rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6">
        <h3 className="flex items-center gap-2 text-sm font-extrabold text-slate-900">
          <CheckCircle2 className="h-4 w-4 text-emerald-600" />
          Rekap Data Sorek
        </h3>

        {sorekRekap.length === 0 ? (
          <div className="mt-3 flex flex-col items-center justify-center rounded-xl bg-slate-50 py-8 text-center ring-1 ring-slate-200">
            <FileSpreadsheet className="h-8 w-8 text-slate-300" />
            <p className="mt-2 text-sm font-bold text-slate-500">Sorek belum diunggah</p>
          </div>
        ) : (
          <div className="mt-3 flex flex-wrap gap-2">
            {sorekRekap
              .slice()
              .sort((a, b) => b.blth.localeCompare(a.blth))
              .map((r) => (
                <div
                  key={r.blth}
                  className="flex items-center gap-2.5 rounded-xl bg-emerald-50 px-4 py-2.5 ring-1 ring-emerald-200"
                >
                  <CheckCircle2 className="h-5 w-5 shrink-0 text-emerald-600" />
                  <div>
                    <p className="text-xs font-extrabold text-emerald-900">
                      SOREK {blthLabel(r.blth)} TERUPLOAD
                    </p>
                    <p className="text-[10px] font-semibold text-emerald-700">
                      {nf.format(r.baris)} pelanggan · {r.files} file
                    </p>
                  </div>
                </div>
              ))}
          </div>
        )}
      </section>

      {/* ================= CEKLIS EVALUASI ================= */}
      <section className="mt-6 rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6">
        <div className="mb-1 flex flex-wrap items-center justify-between gap-2">
          <h3 className="flex items-center gap-2 text-sm font-extrabold text-slate-900">
            <Sigma className="h-4 w-4 text-red-600" />
            Ceklis Evaluasi
          </h3>
        </div>

        <div className="mt-3 flex flex-wrap items-end gap-2">
          <div>
            <label className="mb-1 block text-[10px] font-bold uppercase tracking-wide text-slate-400">
              Periode LALU (Sorek)
            </label>
            <select
              value={cekLalu}
              onChange={(e) => setCekLalu(e.target.value)}
              className="rounded-xl border-2 border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold text-slate-800 outline-none transition focus:border-slate-500 focus:bg-white"
            >
              {months.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label className="mb-1 block text-[10px] font-bold uppercase tracking-wide text-slate-400">
              Periode INI (DPM)
            </label>
            <select
              value={cekIni}
              onChange={(e) => setCekIni(e.target.value)}
              className="rounded-xl border-2 border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold text-slate-800 outline-none transition focus:border-slate-500 focus:bg-white"
            >
              {months.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>
          </div>
          <motion.button
            type="button"
            whileTap={{ scale: 0.97 }}
            onClick={susunCeklis}
            disabled={cekLoading || cekLalu === cekIni}
            className="flex items-center gap-1.5 rounded-xl bg-red-600 px-4 py-2.5 text-xs font-extrabold text-white shadow-lg shadow-red-600/25 transition hover:bg-red-700 disabled:cursor-not-allowed disabled:bg-slate-300 disabled:shadow-none"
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
          </motion.button>

          {sorekStatus.untukLalu ? (
            <span className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-100 px-3 py-2 text-[11px] font-bold text-emerald-800 ring-1 ring-emerald-200">
              <CheckCircle2 className="h-3.5 w-3.5" />
              Sorek {blthLabel(cekLalu)}: {nf.format(sorekStatus.untukLalu.baris)} pelanggan
            </span>
          ) : (
            <span className="inline-flex items-center gap-1.5 rounded-lg bg-amber-100 px-3 py-2 text-[11px] font-bold text-amber-800 ring-1 ring-amber-200">
              <AlertTriangle className="h-3.5 w-3.5" />
              Sorek periode LALU belum diunggah
            </span>
          )}
          {cekLalu === cekIni && (
            <p className="text-[11px] font-semibold text-amber-600">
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
            {/* ringkasan */}
            <div className="mt-3 flex flex-wrap items-center gap-2">
              <span className="rounded-lg bg-slate-900 px-3 py-1.5 text-[11px] font-extrabold text-white">
                {nf.format(cekRing.total)} baris
              </span>
              <span className="rounded-lg bg-emerald-100 px-3 py-1.5 text-[11px] font-extrabold text-emerald-700">
                BENAR: {nf.format(cekRing.benar)}
              </span>
              <span className="rounded-lg bg-red-100 px-3 py-1.5 text-[11px] font-extrabold text-red-700">
                TERBALIK: {nf.format(cekRing.terbalik)}
              </span>
              <span className="rounded-lg bg-sky-100 px-3 py-1.5 text-[11px] font-extrabold text-sky-700">
                PD: {nf.format(cekRing.pd)}
              </span>
              <span className="rounded-lg bg-amber-100 px-3 py-1.5 text-[11px] font-extrabold text-amber-700">
                GAMET: {nf.format(cekRing.gamet)}
              </span>
              <span className="rounded-lg bg-red-100 px-3 py-1.5 text-[11px] font-extrabold text-red-700">
                STAN PASANG ≠ 0: {nf.format(cekRing.gametSalah)}
              </span>
              <span className="rounded-lg bg-red-100 px-3 py-1.5 text-[11px] font-extrabold text-red-700">
                PECAHAN VS INI: {nf.format(cekRing.vsIniSalah)}
              </span>
              <span className="rounded-lg bg-slate-100 px-3 py-1.5 text-[11px] font-extrabold text-slate-600">
                TANPA SOREK: {nf.format(cekRing.tanpaSorek)}
              </span>
              {cekSumber && cekSumber.duplikat > 0 && (
                <span className="rounded-lg bg-slate-100 px-3 py-1.5 text-[11px] font-extrabold text-slate-600">
                  GANDA DIHAPUS: {nf.format(cekSumber.duplikat)}
                </span>
              )}
            </div>

            {/* filter: cari + beberapa status + ekspor */}
            <div className="mt-2 flex flex-wrap items-center gap-2">
              <div className="relative">
                <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  value={cekCari}
                  onChange={(e) => setCekCari(e.target.value)}
                  placeholder="Cari IDPEL / NAMA / UNITUP…"
                  className="w-56 rounded-lg border border-slate-200 py-1.5 pl-8 pr-2 text-xs text-slate-700 outline-none transition focus:border-slate-400"
                />
              </div>
              <button
                type="button"
                onClick={() => setCekFilters([])}
                className={
                  "rounded-lg px-3 py-1.5 text-[11px] font-bold transition " +
                  (cekFilters.length === 0
                    ? "bg-red-600 text-white"
                    : "border border-slate-200 text-slate-600 hover:bg-slate-50")
                }
              >
                SEMUA
              </button>
              {CEK_STATUS.map((s) => {
                const aktif = cekFilters.includes(s);
                return (
                  <button
                    key={s}
                    type="button"
                    onClick={() => toggleStatus(s)}
                    className={
                      "rounded-lg px-3 py-1.5 text-[11px] font-bold transition " +
                      (aktif
                        ? "bg-red-600 text-white"
                        : "border border-slate-200 text-slate-600 hover:bg-slate-50")
                    }
                  >
                    {s}
                    {aktif && <span className="ml-1 font-black">✓</span>}
                  </button>
                );
              })}
              <button
                type="button"
                onClick={eksporCeklisCsv}
                disabled={cekTampil.length === 0}
                className="flex items-center gap-1.5 rounded-lg bg-emerald-600 px-3 py-1.5 text-xs font-bold text-white shadow-sm transition hover:bg-emerald-700 disabled:cursor-not-allowed disabled:bg-slate-300"
              >
                <Download className="h-3.5 w-3.5" />
                Ekspor CSV
              </button>
              <span className="text-[11px] font-semibold text-slate-500">
                {cekMax >= cekTampil.length
                  ? `Semua ${nf.format(cekTampil.length)} baris ditampilkan`
                  : `${nf.format(cekMax)} / ${nf.format(cekTampil.length)} baris — gulir untuk melihat semua`}
              </span>
            </div>

            {/* chip filter kolom aktif */}
            {jumlahFilterAktif > 0 && (
              <div className="mt-2 flex flex-wrap items-center gap-1.5">
                {cekFilters.map((s) => (
                  <span
                    key={s}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-red-600 px-2.5 py-1 text-[10px] font-bold text-white"
                  >
                    {s}
                    <button
                      type="button"
                      onClick={() => toggleStatus(s)}
                      className="rounded-full bg-white/20 px-1 text-[11px] leading-none hover:bg-white/40"
                      aria-label={`Hapus filter ${s}`}
                    >
                      ×
                    </button>
                  </span>
                ))}
                {(Object.keys(cekColPilihan) as CekFilterCol[]).map((c) => (
                  <span
                    key={c}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-sky-600 px-2.5 py-1 text-[10px] font-bold text-white"
                  >
                    {CEK_FILTER_LABEL[c]}: {(cekColPilihan[c] ?? []).length} nilai
                    <button
                      type="button"
                      onClick={() => hapusCekCol(c)}
                      className="rounded-full bg-white/20 px-1 text-[11px] leading-none hover:bg-white/40"
                      aria-label={`Hapus filter ${CEK_FILTER_LABEL[c]}`}
                    >
                      ×
                    </button>
                  </span>
                ))}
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
                <button
                  type="button"
                  onClick={resetCekFilter}
                  className="rounded-lg border border-slate-200 px-2.5 py-1 text-[10px] font-bold text-slate-600 transition hover:bg-slate-50"
                >
                  Reset semua filter
                </button>
              </div>
            )}

            {/* tabel selebar mungkin — SEMUA baris ditampilkan */}
            <div className="mt-2 overflow-x-auto rounded-xl border border-slate-200">
              <table className="w-full min-w-[2600px] text-left text-[11px]">
                <thead>
                  <tr className="border-b-2 border-red-800 bg-red-600 text-[10px] uppercase tracking-wide text-white">
                    {CEK_TABLE.map((c) => {
                      const bisaFilter =
                        c.k === "unitup" || c.k === "tarif" || c.k === "dlpdLm" || c.k === "dlpd";
                      const col = c.k as CekFilterCol;
                      const aktif = bisaFilter ? (cekColPilihan[col] ?? []).length : 0;
                      return (
                        <th
                          key={c.k}
                          className={
                            "whitespace-nowrap px-3 py-2.5 text-left " +
                            (c.t === "num" || c.t === "pct" ? "text-right" : "")
                          }
                        >
                          {bisaFilter ? (
                            <button
                              type="button"
                              onClick={(e) => bukaCekPanel(col, e)}
                              className="inline-flex items-center gap-1.5 rounded-lg px-1.5 py-1 font-bold transition hover:bg-red-500"
                              title={`Filter ${c.label}`}
                            >
                              {c.label}
                              {aktif > 0 && (
                                <span className="rounded-full bg-white px-1.5 py-0.5 text-[9px] font-extrabold text-red-700">
                                  {aktif}
                                </span>
                              )}
                              <Filter
                                className={"h-3 w-3 " + (aktif > 0 ? "text-white" : "text-red-200")}
                              />
                            </button>
                          ) : (
                            c.label
                          )}
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody>
                  {cekTampil.slice(0, cekMax).map((r, i) => (
                    <tr
                      key={`${r.idpel}-${i}`}
                      className="border-b border-slate-100 transition last:border-0 hover:bg-red-50/30"
                    >
                      {CEK_TABLE.map((c) => (
                        <td
                          key={c.k}
                          className={
                            "whitespace-nowrap px-3 py-2 text-right " +
                            (c.t === "txt" ? "text-left" : "")
                          }
                        >
                          {c.k === "nama" ? (
                            <span className="block max-w-[170px] truncate" title={r.nama}>
                              {r.nama || "—"}
                            </span>
                          ) : c.k === "dlpd" || c.k === "dlpdLm" ? (
                            <span className="block max-w-[150px] truncate" title={String(r[c.k])}>
                              {String(r[c.k]) || "—"}
                            </span>
                          ) : (
                            cekCell(r[c.k], c.t)
                          )}
                        </td>
                      ))}
                    </tr>
                  ))}
                  {cekTampil.length === 0 && (
                    <tr>
                      <td colSpan={CEK_TABLE.length} className="px-4 py-8 text-center text-xs font-semibold text-slate-400">
                        Tidak ada baris yang cocok dengan filter.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {/* penanda muat otomatis: semua baris tetap dimuat saat digulir */}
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
          <div className="mt-4 flex flex-col items-center justify-center rounded-xl bg-slate-50 py-10 text-center ring-1 ring-slate-200">
            <ListChecks className="h-9 w-9 text-slate-300" />
            <p className="mt-3 text-sm font-bold text-slate-500">Ceklis belum disusun</p>
          </div>
        )}

        {/* panel filter kolom (pilih BEBERAPA nilai, gaya AutoFilter Excel) */}
        {cekBukaCol && (
          <>
            <div className="fixed inset-0 z-40" onClick={() => setCekBukaCol(null)} />
            <div
              className="fixed z-50 w-60 rounded-2xl border border-slate-200 bg-white p-2.5 shadow-2xl shadow-slate-900/25"
              style={{ left: cekPanelPos.x, top: cekPanelPos.y }}
            >
              <p className="px-1 pb-1.5 text-[10px] font-extrabold uppercase tracking-wide text-slate-400">
                Filter {CEK_FILTER_LABEL[cekBukaCol]}
              </p>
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
                  const terpilih = (cekColPilihan[cekBukaCol] ?? []).includes(x.v);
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
                  Terapkan
                </button>
              </div>
            </div>
          </>
        )}
      </section>

      {/* ================= RIWAYAT + GRAFIK ================= */}
      <section className="mt-6 grid gap-6 xl:grid-cols-5">
        {/* riwayat */}
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6 xl:col-span-3">
          <div className="mb-4 flex items-center justify-between">
            <h3 className="flex items-center gap-2 text-sm font-extrabold text-slate-900">
              <Database className="h-4 w-4 text-slate-600" />
              Riwayat Upload
            </h3>
            <button
              type="button"
              onClick={refreshHistory}
              className="flex items-center gap-1.5 rounded-lg border border-slate-200 px-3 py-1.5 text-xs font-bold text-slate-600 transition hover:bg-slate-50"
            >
              <RefreshCw className={"h-3.5 w-3.5 " + (loadingHistory ? "animate-spin" : "")} />
              {loadingHistory ? "Memuat…" : "Muat ulang"}
            </button>
          </div>

          {dbError && (
            <div className="mb-3 flex gap-2 rounded-xl bg-amber-50 p-3 ring-1 ring-amber-200">
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-600" />
              <p className="text-[11px] leading-relaxed text-amber-800">
                Riwayat belum dapat dimuat: {dbError}.
              </p>
            </div>
          )}

          <div className="overflow-x-auto rounded-xl border border-slate-200">
            <table className="w-full min-w-[620px] text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-[10px] uppercase tracking-wide text-slate-500">
                  <th className="px-4 py-3">Waktu</th>
                  <th className="px-4 py-3">Jenis</th>
                  <th className="px-4 py-3">BLTH</th>
                  <th className="px-4 py-3">Nama File</th>
                  <th className="px-4 py-3 text-right">Jumlah Baris</th>
                </tr>
              </thead>
              <tbody>
                {loadingHistory && history.length === 0 &&
                  [1, 2, 3, 4, 5].map((i) => (
                    <tr key={i} className="border-b border-slate-100 last:border-0">
                      {[1, 2, 3, 4, 5].map((c) => (
                        <td key={c} className="px-4 py-3">
                          <div className="h-3 animate-pulse rounded bg-slate-100" />
                        </td>
                      ))}
                    </tr>
                  ))}
                {!loadingHistory && history.length === 0 && (
                  <tr>
                    <td colSpan={5} className="px-4 py-10 text-center">
                      <UploadCloud className="mx-auto h-8 w-8 text-slate-300" />
                      <p className="mt-2 text-sm font-bold text-slate-500">
                        Belum ada data upload
                      </p>
                    </td>
                  </tr>
                )}
                {history.map((h) => (
                  <tr
                    key={h.id}
                    className="border-b border-slate-100 transition last:border-0 hover:bg-slate-50/80"
                  >
                    <td className="whitespace-nowrap px-4 py-2.5 text-slate-500">
                      {new Date(h.uploaded_at).toLocaleString("id-ID")}
                    </td>
                    <td className="whitespace-nowrap px-4 py-2.5">
                      <span
                        className={
                          "rounded-md px-2 py-1 text-[10px] font-extrabold " +
                          (h.jenis === "DPM"
                            ? "bg-sky-100 text-sky-700"
                            : "bg-emerald-100 text-emerald-700")
                        }
                      >
                        {h.jenis}
                      </span>
                    </td>
                    <td className="whitespace-nowrap px-4 py-2.5 text-slate-600">
                      {blthLabel(h.blth)}
                    </td>
                    <td className="max-w-[240px] px-4 py-2.5 text-slate-500">
                      <span className="block truncate" title={h.filename ?? ""}>
                        {h.filename ?? "-"}
                      </span>
                    </td>
                    <td className="px-4 py-2.5 text-right font-extrabold text-slate-700">
                      {h.row_count != null ? nf.format(h.row_count) : "-"}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>

        {/* grafik */}
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6 xl:col-span-2">
          <h3 className="flex items-center gap-2 text-sm font-extrabold text-slate-900">
            <BarChart3 className="h-4 w-4 text-emerald-600" />
            Sebaran Baris Data per Jenis File
          </h3>
          {stats.totalBaris === 0 ? (
            <div className="flex h-64 flex-col items-center justify-center text-center">
              <BarChart3 className="h-10 w-10 text-slate-300" />
              <p className="mt-3 text-sm font-bold text-slate-500">
                Belum ada data untuk digrafikkan
              </p>
            </div>
          ) : (
            <div className="mt-3 h-64">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={chartData} margin={{ top: 8, right: 8, left: -12, bottom: 0 }}>
                  <defs>
                    <linearGradient id="gradBar" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="0%" stopColor="#10b981" />
                      <stop offset="100%" stopColor="#0d9488" />
                    </linearGradient>
                  </defs>
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                  <XAxis
                    dataKey="jenis"
                    interval={0}
                    tick={{ fontSize: 10, fill: "#64748b" }}
                    axisLine={{ stroke: "#cbd5e1" }}
                    tickLine={false}
                  />
                  <YAxis
                    tick={{ fontSize: 10, fill: "#64748b" }}
                    axisLine={false}
                    tickLine={false}
                    tickFormatter={(v: number) => (v >= 1000 ? `${Math.round(v / 1000)}rb` : `${v}`)}
                  />
                  <Tooltip
                    cursor={{ fill: "rgba(16,185,129,0.07)" }}
                    contentStyle={{
                      borderRadius: 12,
                      border: "1px solid #e2e8f0",
                      boxShadow: "0 8px 24px rgba(15,23,42,0.08)",
                      fontSize: 12,
                    }}
                    formatter={(value) => [nf.format(Number(value)), "Baris data"]}
                    labelFormatter={(label) => `Jenis ${label}`}
                  />
                  <Bar dataKey="baris" fill="url(#gradBar)" radius={[6, 6, 0, 0]} maxBarSize={34} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          )}
        </div>
      </section>

      {/* animasi & efek css halaman ini */}
      <style>{`
@keyframes auroraDrift {
  0% { transform: translate(0, 0) scale(1); }
  50% { transform: translate(48px, -36px) scale(1.18); }
  100% { transform: translate(-36px, 24px) scale(0.92); }
}
@keyframes floatY {
  0%, 100% { transform: translateY(0); }
  50% { transform: translateY(-7px); }
}
@keyframes shimmerBar {
  0% { background-position: -1.5rem 0; }
  100% { background-position: 1.5rem 0; }
}
.aurora { position: absolute; border-radius: 9999px; filter: blur(64px); will-change: transform; }
.aurora-1 { width: 20rem; height: 20rem; background: rgba(59, 110, 247, 0.45); animation: auroraDrift 16s ease-in-out infinite alternate; }
.aurora-2 { width: 16rem; height: 16rem; background: rgba(16, 185, 129, 0.32); animation: auroraDrift 19s ease-in-out infinite alternate-reverse; }
.aurora-3 { width: 14rem; height: 14rem; background: rgba(56, 189, 248, 0.32); animation: auroraDrift 22s ease-in-out infinite alternate; }
.dotgrid {
  background-image: radial-gradient(circle at 1px 1px, rgba(255,255,255,0.13) 1px, transparent 0);
  background-size: 22px 22px;
}
.floaty { animation: floatY 3.2s ease-in-out infinite; }
.p-track { height: 0.625rem; border-radius: 9999px; background: #f1f5f9; overflow: hidden; }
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
