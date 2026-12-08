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
  Info,
  ListChecks,
  Loader2,
  MapPin,
  RefreshCw,
  Search,
  Sigma,
  SlidersHorizontal,
  UploadCloud,
  Users,
  X,
  XCircle,
  Zap,
} from "lucide-react";
import * as XLSX from "xlsx";

/* ============================================================
   CEK DPM — Evaluasi Billing · UP3 Banyuwangi
   - Satu menu upload: Sorek / DPM dikenali OTOMATIS,
     multi-sheet dalam satu file juga dikenal per sheet
   - BLTH diambil dari isi data (bukan tebakan)
   - Rekap Sorek per bulan (tanpa detail baris)
   - CEKLIS EVALUASI: rumus persis Excel CEK DPM F2
   - Data Explorer DPM dengan filter gaya Excel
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

/* ---------- data explorer DPM (filter gaya Excel) ---------- */

type BarisData = {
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
};

const EXP_COLS = [
  "blth", "idpel", "nopel", "nama", "unitup", "kel", "tarif", "daya",
  "stanLalu", "stanIni", "kwh", "dlpd", "sumber",
] as const;
type ExpCol = (typeof EXP_COLS)[number];

const EXP_LABEL: Record<ExpCol, string> = {
  blth: "BLTH",
  idpel: "IDPEL",
  nopel: "NOPEL",
  nama: "NAMA",
  unitup: "UNITUP",
  kel: "KEL",
  tarif: "TARIF",
  daya: "DAYA",
  stanLalu: "STAN LALU",
  stanIni: "STAN INI",
  kwh: "KWH PAKAI",
  dlpd: "DLPD",
  sumber: "SUMBER",
};

const EXP_NUM = new Set<string>(["daya", "stanLalu", "stanIni", "kwh"]);
const EXP_MAX_UNIK = 500;

function expVal(r: BarisData, c: ExpCol): string {
  if (c === "blth") return r.blth;
  if (c === "idpel") return r.idpel;
  if (c === "nopel") return r.nopel;
  if (c === "nama") return r.nama;
  if (c === "unitup") return r.unitup;
  if (c === "kel") return r.kel;
  if (c === "tarif") return r.tarif;
  if (c === "daya") return String(r.daya);
  if (c === "stanLalu") return String(r.stanLalu);
  if (c === "stanIni") return String(r.stanIni);
  if (c === "kwh") return String(r.kwh);
  if (c === "dlpd") return r.dlpd;
  return r.filename ?? "";
}

function expTampil(r: BarisData, c: ExpCol): string {
  const v = expVal(r, c);
  if (v === "") return "—";
  if (c === "blth") return blthLabel(v);
  if (EXP_NUM.has(c)) return nf.format(Number(v));
  return v;
}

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

type CekFilter = "SEMUA" | "TERBALIK" | "GAMET" | "PD" | "SALAH" | "TANPA SOREK";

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

/* ---------- kartu statistik ---------- */

function StatCard({
  icon: Icon,
  label,
  value,
  hint,
  accent,
  delay,
}: {
  icon: React.ComponentType<{ className?: string }>;
  label: string;
  value: React.ReactNode;
  hint?: string;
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
      {hint && <p className="mt-0.5 text-[10px] text-slate-400">{hint}</p>}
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

  /* ---- data explorer DPM + rekap sorek ---- */
  const [rows, setRows] = useState<BarisData[]>([]);
  const [loadingRows, setLoadingRows] = useState(false);
  const [rowsError, setRowsError] = useState<string | null>(null);
  const [rowsDibatasi, setRowsDibatasi] = useState(false);
  const [sorekRekap, setSorekRekap] = useState<SorekRekap[]>([]);
  const [pilihan, setPilihan] = useState<Partial<Record<ExpCol, string[]>>>({});
  const [bukaCol, setBukaCol] = useState<ExpCol | null>(null);
  const [panelPos, setPanelPos] = useState({ x: 0, y: 0 });
  const [cariCol, setCariCol] = useState("");
  const [maxTampil, setMaxTampil] = useState(100);

  /* ---- ceklis evaluasi ---- */
  const [cekLalu, setCekLalu] = useState<string>(months[1]?.value ?? "");
  const [cekIni, setCekIni] = useState<string>(months[0]?.value ?? "");
  const [cekRows, setCekRows] = useState<CeklisRow[]>([]);
  const [cekRing, setCekRing] = useState({
    total: 0, benar: 0, terbalik: 0, pd: 0, gamet: 0,
    gametSalah: 0, vsIniSalah: 0, tanpaSorek: 0,
  });
  const [cekSumber, setCekSumber] = useState<{
    dpmIni: number; dpmUnik: number; sorekLalu: number;
  } | null>(null);
  const [cekLoading, setCekLoading] = useState(false);
  const [cekError, setCekError] = useState<string | null>(null);
  const [cekDone, setCekDone] = useState(false);
  const [cekCari, setCekCari] = useState("");
  const [cekStatus, setCekStatus] = useState<CekFilter>("SEMUA");
  const [cekMax, setCekMax] = useState(200);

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

  /* ambil baris DPM + rekap sorek */
  const refreshRows = useCallback(async () => {
    setLoadingRows(true);
    try {
      const res = await fetch("/api/upload-rows", { cache: "no-store" });
      const json = (await res.json()) as {
        ok?: boolean;
        rows?: BarisData[];
        dibatasi?: boolean;
        sorekRekap?: SorekRekap[];
        error?: string;
      };
      if (json.ok === false && json.error) setRowsError(json.error);
      else setRowsError(null);
      setRows(json.rows ?? []);
      setRowsDibatasi(Boolean(json.dibatasi));
      setSorekRekap(json.sorekRekap ?? []);
    } catch {
      setRowsError("Tidak dapat menghubungi server saat memuat data.");
    } finally {
      setLoadingRows(false);
    }
  }, []);

  useEffect(() => {
    refreshRows();
  }, [refreshRows]);

  useEffect(() => {
    setMaxTampil(100);
  }, [pilihan]);

  useEffect(() => {
    setCekMax(200);
  }, [cekRows, cekStatus, cekCari]);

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
          "Tidak ada sheet data Sorek/DPM yang dikenali. Sorek memuat kolom BLTH/BTH, IDPEL, TARIF, DAYA, JAMNYALA, PEMKWH. DPM memuat kolom BLTH, IDPEL, NOPEL, NAMA, UNITUP, dst." +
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
          issues.push(
            `BLTH data terbaca ${blthSheet} — berbeda dari pilihan Anda (${blth}); yang dipakai: ${blthSheet}.`
          );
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
        if (dup > 0) issues.push(`${dup} baris IDPEL duplikat terdeteksi.`);
        if (jenis === "DPM") {
          const terbalik = s.rows.filter((r) => {
            const a = numC(r["SLALWBP"]);
            const b = numC(r["SAHLWBP"]);
            return a > 0 && b > 0 && b < a;
          }).length;
          if (terbalik > 0)
            issues.push(
              `${terbalik} baris stan LALU-INI terbalik (stan ini < stan lalu).`
            );
        }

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
      toast.success("Upload selesai", {
        description: `${hasilSheets.length} sheet · ${nf.format(terkirimTotal)} baris tersimpan · ${(
          ms / 1000
        ).toFixed(1)} detik`,
      });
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

  /* ---------- data explorer: interaksi filter ---------- */

  function toggleNilai(c: ExpCol, v: string) {
    setPilihan((p) => {
      const cur = p[c] ?? [];
      const nxt = cur.includes(v) ? cur.filter((x) => x !== v) : [...cur, v];
      const q = { ...p };
      if (nxt.length === 0) delete q[c];
      else q[c] = nxt;
      return q;
    });
  }

  function hapusFilterCol(c: ExpCol) {
    setPilihan((p) => {
      const q = { ...p };
      delete q[c];
      return q;
    });
  }

  function resetFilter() {
    setPilihan({});
    setCariCol("");
    setBukaCol(null);
  }

  function bukaPanel(c: ExpCol, e: React.MouseEvent<HTMLButtonElement>) {
    const rect = e.currentTarget.getBoundingClientRect();
    const x = Math.max(8, Math.min(rect.left, window.innerWidth - 252));
    let y = rect.bottom + 6;
    if (y + 400 > window.innerHeight) y = Math.max(8, rect.top - 406);
    setPanelPos({ x, y });
    setCariCol("");
    setBukaCol(c);
  }

  function eksporCsv() {
    const head = EXP_COLS.map((c) => EXP_LABEL[c]);
    const esc = (s: unknown) => `"${String(s ?? "").replace(/"/g, '""')}"`;
    const lines = [head.join(";")];
    for (const r of barisTersaring) {
      lines.push(EXP_COLS.map((c) => esc(expVal(r, c))).join(";"));
    }
    const blob = new Blob(["\uFEFF" + lines.join("\r\n")], {
      type: "text/csv;charset=utf-8;",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `data-dpm-terfilter-${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
    toast.success("CSV berhasil diekspor", {
      description: `${nf.format(barisTersaring.length)} baris hasil filter`,
    });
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
        sumber?: typeof cekSumber;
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
        setCekSumber(json.sumber ?? null);
        setCekDone(true);
        toast.success("Ceklis tersusun", {
          description: `${nf.format(json.rows?.length ?? 0)} baris IDPEL dievaluasi`,
        });
      }
    } catch {
      setCekError("Tidak dapat menghubungi server saat menyusun ceklis.");
      setCekDone(false);
    } finally {
      setCekLoading(false);
    }
  }

  const cekTampil = useMemo(() => {
    const q = cekCari.trim().toLowerCase();
    return cekRows.filter((r) => {
      if (cekStatus === "TERBALIK" && r.cekStan !== "TERBALIK") return false;
      if (cekStatus === "GAMET" && r.cekPecahan !== "GAMET") return false;
      if (cekStatus === "PD" && r.cekPecahan !== "PD") return false;
      if (
        cekStatus === "SALAH" &&
        r.stanGamet !== "SALAH" &&
        r.pecahanVsIni !== "SALAH"
      )
        return false;
      if (cekStatus === "TANPA SOREK" && r.dayaLalu !== null) return false;
      if (!q) return true;
      return (
        r.idpel.toLowerCase().includes(q) ||
        r.nama.toLowerCase().includes(q) ||
        r.unitup.toLowerCase().includes(q)
      );
    });
  }, [cekRows, cekCari, cekStatus]);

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
    toast.success("CSV ceklis diekspor", {
      description: `${nf.format(cekTampil.length)} baris hasil filter`,
    });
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

  /* ---------- data explorer: turunan data ---------- */
  const unik = useMemo(() => {
    const out: Partial<Record<ExpCol, { v: string; n: number }[]>> = {};
    for (const c of EXP_COLS) {
      const hitung = new Map<string, number>();
      for (const r of rows) {
        const v = expVal(r, c);
        hitung.set(v, (hitung.get(v) ?? 0) + 1);
      }
      const arr = Array.from(hitung.entries()).map(([v, n]) => ({ v, n }));
      if (EXP_NUM.has(c)) arr.sort((a, b) => Number(a.v) - Number(b.v));
      else arr.sort((a, b) => a.v.localeCompare(b.v, "id"));
      out[c] = arr;
    }
    return out;
  }, [rows]);

  const barisTersaring = useMemo(
    () =>
      rows.filter((r) =>
        (Object.keys(pilihan) as ExpCol[]).every((c) => {
          const sel = pilihan[c];
          if (!sel || sel.length === 0) return true;
          return sel.includes(expVal(r, c));
        })
      ),
    [rows, pilihan]
  );

  const listPanel = useMemo(() => {
    if (!bukaCol) return [];
    const arr = unik[bukaCol] ?? [];
    const q = cariCol.trim().toLowerCase();
    const hasil = q ? arr.filter((x) => x.v.toLowerCase().includes(q)) : arr;
    return hasil.slice(0, EXP_MAX_UNIK);
  }, [bukaCol, unik, cariCol]);

  return (
    <div className="pb-16">
      {/* ================= HERO ================= */}
      <section className="relative overflow-hidden rounded-3xl bg-slate-900 px-6 py-12 text-white shadow-2xl shadow-slate-900/30 sm:px-10 sm:py-14">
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
              UP3 Banyuwangi · Aplikasi Internal
            </span>
            <h1 className="mt-4 text-3xl font-extrabold leading-tight tracking-tight sm:text-[42px]">
              Evaluasi Billing
              <span className="block bg-gradient-to-r from-sky-300 via-cyan-300 to-emerald-300 bg-clip-text text-transparent">
                Ceklis Rumus CEK DPM F2
              </span>
            </h1>
            <p className="mt-4 max-w-xl text-sm leading-relaxed text-slate-300 sm:text-base">
              Unggah Sorek dan DPM dalam satu menu — jenis file dikenali
              otomatis, BLTH dibaca dari isi data. Ceklis evaluasi memakai
              rumus persis Excel CEK DPM F2: DAYA LALU &amp; KWH LALU
              di-VLOOKUP dari Sorek, lengkap dengan cek pecahan, GAMET, dan
              PD bongkar pasang.
            </p>
          </motion.div>

          <motion.div
            initial={{ opacity: 0, y: 16 }}
            animate={{ opacity: 1, y: 0 }}
            transition={{ duration: 0.5, delay: 0.12 }}
            className="mt-6 flex flex-wrap items-center gap-3"
          >
            <span className="inline-flex items-center gap-2 rounded-xl bg-white/10 px-3 py-2 text-xs font-semibold text-slate-200 ring-1 ring-white/10 backdrop-blur">
              <Clock className="h-3.5 w-3.5 text-sky-300" />
              {now ? `${dateFmt.format(now)} · ${clockFmt.format(now)} WIB` : "Memuat waktu…"}
            </span>
            <span className="inline-flex items-center gap-2 rounded-xl bg-white/10 px-3 py-2 text-xs font-semibold text-slate-200 ring-1 ring-white/10 backdrop-blur">
              <MapPin className="h-3.5 w-3.5 text-emerald-300" />
              Level UP3 · 5 ULP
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
            Pusat Upload — Sorek &amp; DPM (otomatis)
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
          {/* kiri: BLTH + petunjuk */}
          <div className="lg:col-span-2">
            <label className="mb-1.5 block text-[11px] font-bold uppercase tracking-wide text-slate-400">
              BLTH (Bulan-Tahun) — 24 periode terakhir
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

            <div className="mt-3 flex items-start gap-2.5 rounded-xl bg-sky-50 px-4 py-3 ring-1 ring-sky-100">
              <Info className="mt-0.5 h-4 w-4 shrink-0 text-sky-600" />
              <p className="text-[11px] leading-relaxed text-sky-800">
                Satu menu untuk semua file. Jenis <b>SOREK</b> / <b>DPM</b>{" "}
                dikenali otomatis dari kolomnya; file dengan banyak sheet data
                diproses <b>per sheet</b>. BLTH disimpan mengikuti isi data —
                misal Sorek Oktober untuk evaluasi rekening November.
              </p>
            </div>

            <a
              href="/templates/template-sorek.xlsx"
              download
              className="mt-3 flex w-full items-center justify-center gap-2 rounded-xl border-2 border-dashed border-emerald-300 bg-emerald-50/50 py-3 text-xs font-extrabold text-emerald-700 transition hover:border-emerald-500 hover:bg-emerald-50"
            >
              <FileDown className="h-4 w-4" />
              Unduh Template Sorek (TARIF)
            </a>
          </div>

          {/* kanan: dropzone + progres + hasil */}
          <div className="lg:col-span-3">
            {file && (
              <div className="mb-4 flex items-center gap-3 rounded-xl bg-slate-50 p-3 ring-1 ring-slate-200">
                <FileSpreadsheet className="h-8 w-8 shrink-0 text-emerald-600" />
                <div className="min-w-0 flex-1">
                  <p className="truncate text-sm font-bold text-slate-800">{file.name}</p>
                  <p className="text-[11px] text-slate-500">
                    {fmtSize(file.size)} · {file.type || "Excel"} · siap diperiksa
                  </p>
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
                Tarik file Excel ke sini — Sorek atau DPM
              </p>
              <p className="mt-0.5 text-[11px] text-slate-400">
                SOREK: BLTH, IDPEL, TARIF, DAYA, JAMNYALA, PEMKWH · DPM: kolom rekening NOP AMR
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
                  Unggah &amp; Periksa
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
                <p className="mt-1.5 text-[11px] text-emerald-700">
                  Total durasi {(durasi / 1000).toFixed(1)} detik.
                </p>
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
          hint="bulan dengan data sorek"
          accent="bg-emerald-100 text-emerald-700"
          delay={0.1}
        />
        <StatCard
          icon={Users}
          label="Total Pelanggan Sorek"
          value={<CountUp value={sorekStatus.totalPlg} />}
          hint="baris sorek terakhir tiap bulan"
          accent="bg-sky-100 text-sky-700"
          delay={0.16}
        />
        <StatCard
          icon={Database}
          label="Baris DPM Tersimpan"
          value={<CountUp value={rows.length} />}
          hint="tampil di Data Explorer"
          accent="bg-slate-900 text-white"
          delay={0.22}
        />
        <StatCard
          icon={Zap}
          label="Upload Tersimpan"
          value={<CountUp value={stats.totalUpload} />}
          hint="100 riwayat terakhir"
          accent="bg-amber-100 text-amber-700"
          delay={0.28}
        />
      </section>

      {/* ================= REKAP SOREK ================= */}
      <section className="mt-6 rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6">
        <div className="mb-1 flex flex-wrap items-center justify-between gap-2">
          <h3 className="flex items-center gap-2 text-sm font-extrabold text-slate-900">
            <CheckCircle2 className="h-4 w-4 text-emerald-600" />
            Rekap Data Sorek — Sudah Terupload
          </h3>
          <span className="text-[10px] font-bold uppercase tracking-wide text-slate-400">
            tanpa detail baris · rekap per BLTH
          </span>
        </div>
        <p className="text-[11px] leading-relaxed text-slate-400">
          Baris Sorek tidak ditampilkan satu-satu — cukup rekap per periode.
          Sorek dipakai sebagai sumber DAYA LALU &amp; KWH LALU pada Ceklis
          Evaluasi.
        </p>

        {sorekRekap.length === 0 ? (
          <div className="mt-3 flex flex-col items-center justify-center rounded-xl bg-slate-50 py-8 text-center ring-1 ring-slate-200">
            <FileSpreadsheet className="h-8 w-8 text-slate-300" />
            <p className="mt-2 text-sm font-bold text-slate-500">Sorek belum diunggah</p>
            <p className="mt-0.5 text-[11px] text-slate-400">
              Unggah file Sorek di Pusat Upload untuk memulai rekap.
            </p>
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
                      {nf.format(r.baris)} pelanggan · {r.files} file ·{" "}
                      {r.terakhir
                        ? new Date(r.terakhir).toLocaleDateString("id-ID", {
                            day: "numeric",
                            month: "short",
                          })
                        : "-"}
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
            Ceklis Evaluasi — Rumus Excel CEK DPM F2
          </h3>
          <span className="text-[10px] font-bold uppercase tracking-wide text-slate-400">
            DPM periode INI × Sorek periode LALU
          </span>
        </div>
        <p className="text-[11px] leading-relaxed text-slate-400">
          Setiap baris DPM dievaluasi: KWH EMIN = DAYA×40÷1000, KWH INI =
          MAX(KWH, KWH EMIN), DAYA LALU &amp; KWH LALU dari Sorek, cek stan
          terbalik, cek pecahan (PD / GAMET), GAP EMIN, PD bongkar pasang,
          stan pasang gamet, dan pecahan vs ini.
        </p>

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

          {/* status sorek utk periode lalu */}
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
          {sorekStatus.untukIni && (
            <span className="inline-flex items-center gap-1.5 rounded-lg bg-sky-100 px-3 py-2 text-[11px] font-bold text-sky-800 ring-1 ring-sky-200">
              <Database className="h-3.5 w-3.5" />
              Sorek {blthLabel(cekIni)} juga ada ({nf.format(sorekStatus.untukIni.baris)})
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
            </div>
            {cekSumber && (
              <p className="mt-1 text-[11px] font-semibold text-slate-500">
                Sumber — DPM INI {nf.format(cekSumber.dpmIni)} baris ({nf.format(cekSumber.dpmUnik)}{" "}
                IDPEL unik) · SOREK LALU cocok {nf.format(cekSumber.sorekLalu)} IDPEL
              </p>
            )}

            {/* filter + cari + ekspor */}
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
              {(["SEMUA", "TERBALIK", "GAMET", "PD", "SALAH", "TANPA SOREK"] as CekFilter[]).map((s) => (
                <button
                  key={s}
                  type="button"
                  onClick={() => setCekStatus(s)}
                  className={
                    "rounded-lg px-3 py-1.5 text-[11px] font-bold transition " +
                    (cekStatus === s
                      ? "bg-red-600 text-white"
                      : "border border-slate-200 text-slate-600 hover:bg-slate-50")
                  }
                >
                  {s}
                </button>
              ))}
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
                Menampilkan {nf.format(Math.min(cekMax, cekTampil.length))} dari{" "}
                {nf.format(cekTampil.length)} baris
              </span>
            </div>

            {/* tabel selebar mungkin */}
            <div className="mt-2 overflow-x-auto rounded-xl border border-slate-200">
              <table className="w-full min-w-[2600px] text-left text-[11px]">
                <thead>
                  <tr className="border-b-2 border-red-800 bg-red-600 text-[10px] uppercase tracking-wide text-white">
                    <th className="sticky left-0 z-10 bg-red-600 px-3 py-2.5 text-left">
                      IDPEL
                    </th>
                    {CEK_TABLE.slice(1).map((c) => (
                      <th
                        key={c.k}
                        className={
                          "whitespace-nowrap px-3 py-2.5 text-left " +
                          (c.t === "num" || c.t === "pct" ? "text-right" : "")
                        }
                      >
                        {c.label}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {cekTampil.slice(0, cekMax).map((r, i) => (
                    <tr
                      key={`${r.idpel}-${i}`}
                      className="border-b border-slate-100 transition last:border-0 hover:bg-red-50/30"
                    >
                      <td className="sticky left-0 z-10 whitespace-nowrap bg-white px-3 py-2 font-mono font-semibold text-slate-800">
                        {r.idpel}
                      </td>
                      {CEK_TABLE.slice(1).map((c) => (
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

            {cekTampil.length > cekMax && (
              <button
                type="button"
                onClick={() => setCekMax((m) => m + 200)}
                className="mt-3 w-full rounded-xl border border-slate-200 py-2.5 text-xs font-bold text-slate-600 transition hover:bg-slate-50"
              >
                Tampilkan 200 baris lagi (sisa {nf.format(cekTampil.length - cekMax)})
              </button>
            )}
          </>
        )}

        {!cekDone && !cekError && !cekLoading && (
          <div className="mt-4 flex flex-col items-center justify-center rounded-xl bg-slate-50 py-10 text-center ring-1 ring-slate-200">
            <ListChecks className="h-9 w-9 text-slate-300" />
            <p className="mt-3 text-sm font-bold text-slate-500">Ceklis belum disusun</p>
            <p className="mt-0.5 max-w-md text-[11px] leading-relaxed text-slate-400">
              Pilih periode LALU (Sorek) dan INI (DPM) lalu tekan Susun Ceklis.
              Rumus otomatis mengikuti sheet EVALUASI file CEK DPM F2.
            </p>
          </div>
        )}

        {/* legenda rumus */}
        <div className="mt-4 grid gap-2 rounded-xl bg-slate-50 p-3 ring-1 ring-slate-200 lg:grid-cols-2">
          <p className="text-[11px] leading-relaxed text-slate-600">
            <b>KWH EMIN</b> = DAYA × 40 ÷ 1000 · <b>KWH INI</b> = MAX(KWH, KWH EMIN) ·{" "}
            <b>GAP EMIN</b> = KWH INI − KWH EMIN
          </p>
          <p className="text-[11px] leading-relaxed text-slate-600">
            <b>CEK STAN LALU INI</b> = BENAR bila STAN INI ≥ STAN LALU; selain itu{" "}
            <b>TERBALIK</b> (LBKB).
          </p>
          <p className="text-[11px] leading-relaxed text-slate-600">
            <b>DAYA LALU</b> &amp; <b>KWH LALU</b> = VLOOKUP IDPEL pada Sorek periode LALU ·{" "}
            <b>JN LALU</b> = KWH LALU ÷ DAYA LALU × 1000 · <b>JN REAL</b> = KWH ÷ DAYA × 1000
          </p>
          <p className="text-[11px] leading-relaxed text-slate-600">
            <b>GAP</b> = KWH INI − KWH LALU · <b>PROSENTASE</b> = GAP ÷ KWH LALU
          </p>
          <p className="text-[11px] leading-relaxed text-slate-600">
            <b>CEK PECAHAN</b>: DLPD &ldquo;J REKENING PECAHAN&rdquo; → STAN PASANG = STAN
            CABUT beri <b>PD</b>; selisih beri <b>GAMET</b>.
          </p>
          <p className="text-[11px] leading-relaxed text-slate-600">
            <b>PD BONGKAR PASANG</b> = STAN PASANG − STAN CABUT · <b>STAN PASANG GAMET ≠ 0</b>:
            SALAH bila &gt; 0 · <b>PECAHAN VS INI</b>: SALAH bila STAN INI &lt; STAN PASANG.
          </p>
        </div>
      </section>

      {/* ================= RIWAYAT + GRAFIK ================= */}
      <section className="mt-6 grid gap-6 xl:grid-cols-5">
        {/* riwayat */}
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6 xl:col-span-3">
          <div className="mb-4 flex items-center justify-between">
            <h3 className="flex items-center gap-2 text-sm font-extrabold text-slate-900">
              <Database className="h-4 w-4 text-slate-600" />
              Riwayat Upload Terbaru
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
                      <p className="mt-0.5 text-[11px] text-slate-400">
                        Mulai dari Pusat Upload di atas.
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
                      {h.chunk_index != null && h.total_chunks != null && (
                        <span className="mt-0.5 inline-block rounded bg-slate-100 px-1.5 py-0.5 text-[9px] font-bold text-slate-500">
                          bagian {h.chunk_index + 1}/{h.total_chunks}
                        </span>
                      )}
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
          <p className="mt-1 text-[11px] text-slate-400">
            Agregat dari 100 upload terakhir
          </p>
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

      {/* ================= DATA EXPLORER — FILTER GAYA EXCEL ================= */}
      <section className="mt-6 rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6">
        <div className="mb-1 flex flex-wrap items-center justify-between gap-2">
          <h3 className="flex items-center gap-2 text-sm font-extrabold text-slate-900">
            <SlidersHorizontal className="h-4 w-4 text-sky-600" />
            Data Explorer DPM — Filter Gaya Excel
          </h3>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={refreshRows}
              className="flex items-center gap-1.5 rounded-lg border border-slate-200 px-3 py-1.5 text-xs font-bold text-slate-600 transition hover:bg-slate-50"
            >
              <RefreshCw className={"h-3.5 w-3.5 " + (loadingRows ? "animate-spin" : "")} />
              {loadingRows ? "Memuat…" : "Muat ulang"}
            </button>
            <button
              type="button"
              onClick={eksporCsv}
              disabled={barisTersaring.length === 0}
              className="flex items-center gap-1.5 rounded-lg bg-emerald-600 px-3 py-1.5 text-xs font-bold text-white shadow-sm transition hover:bg-emerald-700 disabled:cursor-not-allowed disabled:bg-slate-300"
            >
              <Download className="h-3.5 w-3.5" />
              Ekspor CSV
            </button>
          </div>
        </div>
        <p className="text-[11px] leading-relaxed text-slate-400">
          Baris DPM dari upload terbaru (hingga 30 ribu baris). Klik ikon filter
          pada judul kolom untuk memilih nilai seperti AutoFilter Excel —
          hasil tersaring dan bisa diekspor ke CSV.
        </p>

        {rowsError && (
          <div className="mt-3 flex gap-2 rounded-xl bg-amber-50 p-3 ring-1 ring-amber-200">
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-600" />
            <p className="text-[11px] leading-relaxed text-amber-800">
              Data explorer belum dapat dimuat: {rowsError}
            </p>
          </div>
        )}

        {/* chip filter aktif */}
        {Object.keys(pilihan).length > 0 && (
          <div className="mt-3 flex flex-wrap items-center gap-1.5">
            {(Object.keys(pilihan) as ExpCol[]).map((c) => (
              <span
                key={c}
                className="inline-flex items-center gap-1.5 rounded-lg bg-sky-600 px-2.5 py-1 text-[10px] font-bold text-white"
              >
                {EXP_LABEL[c]}: {(pilihan[c] ?? []).length} nilai
                <button
                  type="button"
                  onClick={() => hapusFilterCol(c)}
                  className="rounded-full bg-white/20 px-1 text-[11px] leading-none hover:bg-white/40"
                  aria-label={`Hapus filter ${EXP_LABEL[c]}`}
                >
                  ×
                </button>
              </span>
            ))}
            <button
              type="button"
              onClick={resetFilter}
              className="rounded-lg border border-slate-200 px-2.5 py-1 text-[10px] font-bold text-slate-600 transition hover:bg-slate-50"
            >
              Reset semua filter
            </button>
          </div>
        )}

        <div className="mt-3 flex flex-wrap items-center justify-between gap-2 text-[11px] font-semibold text-slate-500">
          <span>
            Menampilkan{" "}
            <b className="text-slate-700">
              {nf.format(Math.min(maxTampil, barisTersaring.length))}
            </b>{" "}
            dari <b className="text-slate-700">{nf.format(barisTersaring.length)}</b>{" "}
            baris terfilter · total <b className="text-slate-700">{nf.format(rows.length)}</b> baris
          </span>
          {rowsDibatasi && (
            <span className="text-amber-600">Dibatasi 30.000 baris terbaru</span>
          )}
        </div>

        <div className="mt-2 overflow-x-auto rounded-xl border border-slate-200">
          <table className="w-full min-w-[1250px] text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-[10px] uppercase tracking-wide text-slate-500">
                {EXP_COLS.map((c) => {
                  const aktif = (pilihan[c] ?? []).length;
                  return (
                    <th key={c} className="px-3 py-2.5">
                      <button
                        type="button"
                        onClick={(e) => bukaPanel(c, e)}
                        className="inline-flex items-center gap-1.5 rounded-lg px-1.5 py-1 font-bold transition hover:bg-slate-200/70"
                      >
                        {EXP_LABEL[c]}
                        {aktif > 0 && (
                          <span className="rounded-full bg-emerald-600 px-1.5 py-0.5 text-[9px] font-extrabold text-white">
                            {aktif}
                          </span>
                        )}
                        <Filter
                          className={"h-3 w-3 " + (aktif > 0 ? "text-emerald-600" : "text-slate-400")}
                        />
                      </button>
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody>
              {loadingRows && rows.length === 0 &&
                [1, 2, 3, 4, 5].map((i) => (
                  <tr key={i} className="border-b border-slate-100 last:border-0">
                    {EXP_COLS.map((c) => (
                      <td key={c} className="px-3 py-3">
                        <div className="h-3 animate-pulse rounded bg-slate-100" />
                      </td>
                    ))}
                  </tr>
                ))}
              {!loadingRows && rows.length === 0 && (
                <tr>
                  <td colSpan={EXP_COLS.length} className="px-4 py-10 text-center">
                    <FileSpreadsheet className="mx-auto h-8 w-8 text-slate-300" />
                    <p className="mt-2 text-sm font-bold text-slate-500">
                      Belum ada baris DPM
                    </p>
                    <p className="mt-0.5 text-[11px] text-slate-400">
                      Menu ini aktif setelah file DPM diunggah.
                    </p>
                  </td>
                </tr>
              )}
              {!loadingRows && rows.length > 0 && barisTersaring.length === 0 && (
                <tr>
                  <td colSpan={EXP_COLS.length} className="px-4 py-8 text-center text-xs font-semibold text-slate-400">
                    Tidak ada baris yang cocok dengan filter — tekan “Reset semua filter”.
                  </td>
                </tr>
              )}
              {barisTersaring.slice(0, maxTampil).map((r, i) => (
                <tr
                  key={`${r._id}-${r.idpel}-${i}`}
                  className="border-b border-slate-100 transition last:border-0 hover:bg-emerald-50/40"
                >
                  {EXP_COLS.map((c) => (
                    <td
                      key={c}
                      className={
                        "whitespace-nowrap px-3 py-2 " +
                        (EXP_NUM.has(c)
                          ? "text-right tabular-nums text-slate-700"
                          : "text-slate-600")
                      }
                    >
                      {c === "idpel" || c === "nopel" ? (
                        <span className="font-mono">{expTampil(r, c)}</span>
                      ) : (
                        expTampil(r, c)
                      )}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {barisTersaring.length > maxTampil && (
          <button
            type="button"
            onClick={() => setMaxTampil((m) => m + 200)}
            className="mt-3 w-full rounded-xl border border-slate-200 py-2.5 text-xs font-bold text-slate-600 transition hover:bg-slate-50"
          >
            Tampilkan 200 baris lagi (sisa {nf.format(barisTersaring.length - maxTampil)})
          </button>
        )}

        {/* panel filter (posisi tetap, gaya AutoFilter Excel) */}
        {bukaCol && (
          <>
            <div className="fixed inset-0 z-40" onClick={() => setBukaCol(null)} />
            <div
              className="fixed z-50 w-60 rounded-2xl border border-slate-200 bg-white p-2.5 shadow-2xl shadow-slate-900/25"
              style={{ left: panelPos.x, top: panelPos.y }}
            >
              <p className="px-1 pb-1.5 text-[10px] font-extrabold uppercase tracking-wide text-slate-400">
                Filter {EXP_LABEL[bukaCol]}
              </p>
              <div className="relative">
                <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  autoFocus
                  value={cariCol}
                  onChange={(e) => setCariCol(e.target.value)}
                  placeholder="Cari nilai…"
                  className="w-full rounded-lg border border-slate-200 py-1.5 pl-8 pr-2 text-xs text-slate-700 outline-none transition focus:border-slate-400"
                />
              </div>
              <div className="mt-2 max-h-56 overflow-auto">
                {listPanel.map((x) => {
                  const terpilih = (pilihan[bukaCol] ?? []).includes(x.v);
                  return (
                    <label
                      key={x.v || "(kosong)"}
                      className="flex cursor-pointer items-center gap-2 rounded-lg px-2 py-1.5 text-xs text-slate-700 hover:bg-slate-50"
                    >
                      <input
                        type="checkbox"
                        checked={terpilih}
                        onChange={() => toggleNilai(bukaCol, x.v)}
                        className="h-3.5 w-3.5 accent-emerald-600"
                      />
                      <span className="min-w-0 flex-1 truncate">
                        {x.v === ""
                          ? "(kosong)"
                          : bukaCol === "blth"
                          ? blthLabel(x.v)
                          : EXP_NUM.has(bukaCol)
                          ? nf.format(Number(x.v))
                          : x.v}
                      </span>
                      <span className="text-[10px] text-slate-400">{nf.format(x.n)}</span>
                    </label>
                  );
                })}
                {listPanel.length === 0 && (
                  <p className="px-2 py-3 text-center text-[11px] text-slate-400">
                    Tidak ada nilai yang cocok
                  </p>
                )}
                {(unik[bukaCol]?.length ?? 0) > EXP_MAX_UNIK && (
                  <p className="px-2 py-1 text-[10px] leading-snug text-amber-600">
                    Hanya {EXP_MAX_UNIK} nilai pertama ditampilkan — gunakan kotak pencarian.
                  </p>
                )}
              </div>
              <div className="mt-2 flex gap-1.5 border-t border-slate-100 pt-2">
                <button
                  type="button"
                  onClick={() => hapusFilterCol(bukaCol)}
                  className="flex-1 rounded-lg border border-slate-200 px-2 py-1.5 text-[10px] font-bold text-slate-600 transition hover:bg-slate-50"
                >
                  Kosongkan
                </button>
                <button
                  type="button"
                  onClick={() => setBukaCol(null)}
                  className="flex-1 rounded-lg bg-slate-900 px-2 py-1.5 text-[10px] font-bold text-white transition hover:bg-slate-800"
                >
                  Terapkan
                </button>
              </div>
            </div>
          </>
        )}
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
