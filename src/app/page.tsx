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
  SlidersHorizontal,
  UploadCloud,
  X,
  XCircle,
  Zap,
} from "lucide-react";
import * as XLSX from "xlsx";

/* ============================================================
   CEK DPM - Evaluasi Billing : Pusat Upload Sorek (UP3)
   - Pilih BLTH terlebih dahulu (level UP3, mencakup 5 ULP)
   - Satu menu upload: Sorek / DPM dikenali otomatis
   - Data Explorer filter gaya Excel + Ceklis Evaluasi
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

type UploadResult = {
  ok: boolean;
  rowCount?: number;
  issues?: string[];
  preview?: Record<string, unknown>[];
  error?: string;
  jenis?: string;
  blth?: string;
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

/* ---------- data explorer (filter gaya Excel) ---------- */

type BarisData = {
  _id: number;
  jenis: string;
  blth: string;
  idpel: string;
  tarif: string;
  daya: number;
  jamnyala: number;
  pemkwh: number;
  filename: string | null;
};

const EXP_COLS = [
  "jenis", "blth", "idpel", "tarif", "daya", "jamnyala", "pemkwh", "filename",
] as const;
type ExpCol = (typeof EXP_COLS)[number];

const EXP_LABEL: Record<ExpCol, string> = {
  jenis: "JENIS",
  blth: "BLTH",
  idpel: "IDPEL",
  tarif: "TARIF",
  daya: "DAYA",
  jamnyala: "JAMNYALA",
  pemkwh: "PEMKWH",
  filename: "SUMBER",
};

const EXP_NUM = new Set<string>(["daya", "jamnyala", "pemkwh"]);
const EXP_MAX_UNIK = 500;

function expVal(r: BarisData, c: ExpCol): string {
  if (c === "jenis") return r.jenis;
  if (c === "blth") return r.blth;
  if (c === "idpel") return r.idpel;
  if (c === "tarif") return r.tarif;
  if (c === "daya") return String(r.daya);
  if (c === "jamnyala") return String(r.jamnyala);
  if (c === "pemkwh") return String(r.pemkwh);
  return r.filename ?? "";
}

function expTampil(r: BarisData, c: ExpCol): string {
  const v = expVal(r, c);
  if (v === "") return "—";
  if (c === "blth") return blthLabel(v);
  if (c === "jenis") return v;
  if (EXP_NUM.has(c)) return nf.format(Number(v));
  return v;
}

/* ---------- ceklis evaluasi ---------- */

type CeklisRow = {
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
};

const CEK_COLS = [
  "DLPD LM", "DLPD", "CEK STAN LALU INI", "DAYA LALU", "KWH LALU", "JN LALU",
  "KWH INI", "JN REAL", "GAP", "PROSENTASE", "CEK PECAHAN", "GAP EMIN",
  "PD BONGKAR PASANG", "STAN PASANG GAMET TIDAK 0", "PECAHAN VS INI",
];

/* ---------- upload anti-gagal: baca Excel di browser, kirim per bagian ---------- */

const ALIAS: Record<string, string> = { BTH: "BLTH", TARIP: "TARIF" };

function norm(v: unknown): string {
  return String(v ?? "").trim().toUpperCase();
}

function numC(v: unknown): number {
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

function deteksiJenis(headers: string[]): string {
  const H = new Set(headers.map(norm));
  if (H.has("JAMNYALA") && H.has("PEMKWH")) return "SOREK";
  if (H.has("NAMA") && (H.has("NOPEL") || H.has("UNITUP"))) return "DPM";
  if (H.has("FKMKWH") || H.has("SLALWBP") || H.has("DLPD")) return "DPM";
  if (H.has("PEMKWH")) return "SOREK";
  return "";
}

type ParsedExcel = {
  sheet: string;
  headers: string[];
  rows: Record<string, unknown>[];
};

/** baca file Excel di browser: cari sheet + baris header berkolom IDPEL */
async function parseExcelClient(file: File): Promise<ParsedExcel> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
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
    return { sheet: name, headers: raw.filter(Boolean), rows };
  }
  throw new Error(
    "Kolom IDPEL tidak ditemukan pada 20 baris pertama sheet mana pun. Pastikan file memuat kolom IDPEL (standar Sorek/DPM)."
  );
}

/** gzip di browser (jika didukung) — hemat kuota & meloloskan batas ukuran */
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

/** kirim satu bagian (XHR agar ada progress naik) */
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

  const fileInputRef = useRef<HTMLInputElement>(null);

  /* ---- data explorer (filter gaya Excel) ---- */
  const [rows, setRows] = useState<BarisData[]>([]);
  const [loadingRows, setLoadingRows] = useState(false);
  const [rowsError, setRowsError] = useState<string | null>(null);
  const [rowsDibatasi, setRowsDibatasi] = useState(false);
  const [pilihan, setPilihan] = useState<Partial<Record<ExpCol, string[]>>>({});
  const [bukaCol, setBukaCol] = useState<ExpCol | null>(null);
  const [panelPos, setPanelPos] = useState({ x: 0, y: 0 });
  const [cariCol, setCariCol] = useState("");
  const [maxTampil, setMaxTampil] = useState(100);

  /* ---- ceklis evaluasi ---- */
  const [cekLalu, setCekLalu] = useState<string>(months[1]?.value ?? "");
  const [cekIni, setCekIni] = useState<string>(months[0]?.value ?? "");
  const [cekRows, setCekRows] = useState<CeklisRow[]>([]);
  const [cekRing, setCekRing] = useState({ total: 0, terbalik: 0, gamet: 0, pb: 0 });
  const [cekSumber, setCekSumber] = useState<{
    laluDpm: number; laluSorek: number; iniDpm: number; iniSorek: number;
  } | null>(null);
  const [cekLoading, setCekLoading] = useState(false);
  const [cekError, setCekError] = useState<string | null>(null);
  const [cekDone, setCekDone] = useState(false);
  const [cekCari, setCekCari] = useState("");
  const [cekStatus, setCekStatus] = useState<"SEMUA" | "TERBALIK" | "BENAR">("SEMUA");
  const [cekMax, setCekMax] = useState(300);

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

  /* ambil baris data untuk data explorer */
  const refreshRows = useCallback(async () => {
    setLoadingRows(true);
    try {
      const res = await fetch("/api/upload-rows", { cache: "no-store" });
      const json = (await res.json()) as {
        ok?: boolean;
        rows?: BarisData[];
        dibatasi?: boolean;
        error?: string;
      };
      if (json.ok === false && json.error) setRowsError(json.error);
      else setRowsError(null);
      setRows(json.rows ?? []);
      setRowsDibatasi(Boolean(json.dibatasi));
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
    setCekMax(300);
  }, [cekRows, cekStatus, cekCari]);

  const siap = blth !== "";
  const locked = phase === "uploading";

  function pickFile(f: File | null) {
    setFile(f);
    setPhase("idle");
    setResult(null);
    setPct(0);
  }

  async function doUpload() {
    if (!siap || !file || locked) return;
    setPhase("uploading");
    setPct(0);
    setResult(null);
    setUpLabel("Membaca file Excel…");
    const t0 = performance.now();
    try {
      const parsed = await parseExcelClient(file);
      const total = parsed.rows.length;
      const jenis = deteksiJenis(parsed.headers);
      if (!jenis) {
        throw new Error(
          "Jenis file tidak dikenali. Sorek memuat kolom BLTH/BTH, IDPEL, TARIF, DAYA, JAMNYALA, PEMKWH. DPM memuat kolom BLTH, IDPEL, NOPEL, NAMA, UNITUP, dst."
        );
      }

      /* validasi menyeluruh di sisi browser (datanya lengkap di sini) */
      const issues: string[] = [
        `Jenis terdeteksi: ${jenis} (sheet "${parsed.sheet}").`,
      ];
      const allowed = new Set<string>([blth, prevBlth(blth)]);
      const nyelisih = parsed.rows.filter(
        (r) => !allowed.has(String(r["BLTH"] ?? "").trim())
      ).length;
      if (nyelisih > 0) {
        issues.push(
          `${nyelisih} baris berisi BLTH berbeda dari pilihan Anda (${blth}). Pastikan ini disengaja.`
        );
      }

      const kosong = parsed.rows.filter(
        (r) => String(r["IDPEL"] ?? "").trim() === ""
      ).length;
      if (kosong > 0) issues.push(`${kosong} baris tidak berisi IDPEL.`);

      const seen = new Set<string>();
      let dup = 0;
      for (const r of parsed.rows) {
        const v = String(r["IDPEL"] ?? "").trim();
        if (v && seen.has(v)) dup += 1;
        else if (v) seen.add(v);
      }
      if (dup > 0) issues.push(`${dup} baris IDPEL duplikat terdeteksi.`);

      if (jenis === "DPM") {
        const terbalik = parsed.rows.filter((r) => {
          const a = numC(r["SLALWBP"]);
          const b = numC(r["SAHLWBP"]);
          return a > 0 && b > 0 && b < a;
        }).length;
        if (terbalik > 0) {
          issues.push(
            `${terbalik} baris stan LALU-INI terbalik (stan ini < stan lalu).`
          );
        }
      }

      /* potong bagian lalu kirim terkompresi */
      const CHUNK = typeof CompressionStream !== "undefined" ? 25000 : 6000;
      const nBagian = Math.max(1, Math.ceil(total / CHUNK));
      const uploadGroup =
        typeof crypto !== "undefined" && "randomUUID" in crypto
          ? crypto.randomUUID()
          : `up${Date.now().toString(36)}${Math.random().toString(36).slice(2, 10)}`;

      let terkirim = 0;
      for (let i = 0; i < nBagian; i++) {
        const bagian = parsed.rows.slice(i * CHUNK, (i + 1) * CHUNK);
        const payload = {
          blth,
          filename: file.name,
          sheet: parsed.sheet,
          headers: parsed.headers,
          rows: bagian,
          chunkIndex: i,
          totalChunks: nBagian,
          uploadGroup,
        };
        const bytes = new TextEncoder().encode(JSON.stringify(payload));
        const gz = await gzipU8(bytes);
        setUpLabel(
          `Mengunggah bagian ${i + 1} dari ${nBagian} · ${nf.format(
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
          (p) =>
            setPct(Math.min(99, Math.round(((i + p / 100) / nBagian) * 100)))
        );
        let json: UploadResult = { ok: false };
        try {
          json = JSON.parse(text) as UploadResult;
        } catch {
          /* pakai default */
        }
        if (status >= 200 && status < 300 && json.ok) {
          terkirim += json.rowCount ?? bagian.length;
        } else {
          throw new Error(
            json.error ??
              `Bagian ${i + 1}/${nBagian} gagal dikirim (HTTP ${status}). Coba lagi.`
          );
        }
      }

      const ms = performance.now() - t0;
      setPct(100);
      setDurasi(ms);
      setPhase("done");
      setResult({
        ok: true,
        rowCount: terkirim,
        issues,
        preview: parsed.rows.slice(0, 10),
        jenis,
        blth,
      });
      toast.success(`${nf.format(terkirim)} baris data tersimpan`, {
        description: `File ${jenis} · ${nBagian} bagian · BLTH ${blth} · ${(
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
    const head = ["JENIS", "BLTH", "IDPEL", "TARIF", "DAYA", "JAMNYALA", "PEMKWH", "SUMBER"];
    const esc = (s: unknown) => `"${String(s ?? "").replace(/"/g, '""')}"`;
    const lines = [head.join(";")];
    for (const r of barisTersaring) {
      lines.push(
        [r.jenis, r.blth, r.idpel, r.tarif, r.daya, r.jamnyala, r.pemkwh, r.filename ?? ""]
          .map(esc)
          .join(";")
      );
    }
    const blob = new Blob(["\uFEFF" + lines.join("\r\n")], {
      type: "text/csv;charset=utf-8;",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `data-sorek-terfilter-${new Date().toISOString().slice(0, 10)}.csv`;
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
        ringkasan?: { total: number; terbalik: number; gamet: number; pb: number };
        sumber?: { laluDpm: number; laluSorek: number; iniDpm: number; iniSorek: number };
        error?: string;
      };
      if (json.ok === false) {
        setCekError(json.error ?? "Gagal menyusun ceklis.");
        setCekRows([]);
        setCekDone(false);
        toast.error("Ceklis gagal disusun", { description: json.error ?? "" });
      } else {
        setCekRows(json.rows ?? []);
        setCekRing(json.ringkasan ?? { total: (json.rows ?? []).length, terbalik: 0, gamet: 0, pb: 0 });
        setCekSumber(json.sumber ?? null);
        setCekDone(true);
        toast.success("Ceklis tersusun", {
          description: `${nf.format(json.rows?.length ?? 0)} baris IDPEL diperiksa`,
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
      if (cekStatus !== "SEMUA" && r.cekStan !== cekStatus) return false;
      if (!q) return true;
      return (
        r.idpel.includes(q) ||
        r.nopel.toLowerCase().includes(q) ||
        r.nama.toLowerCase().includes(q)
      );
    });
  }, [cekRows, cekCari, cekStatus]);

  const fmtN = (v: number | null | undefined) =>
    v === null || v === undefined ? "—" : nf.format(v);
  const fmtPct = (v: number | null | undefined) =>
    v === null || v === undefined ? "—" : v.toFixed(2).replace(".", ",") + "%";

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

        <div className="relative max-w-2xl">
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
                Pusat Upload Sorek
              </span>
            </h1>
            <p className="mt-4 max-w-xl text-sm leading-relaxed text-slate-300 sm:text-base">
              Pilih periode BLTH, lalu unggah file Sorek atau DPM — jenis
              file dikenali otomatis. Sistem memeriksa format, memberi
              peringatan data, dan menyimpannya ke database — semua dalam
              satu alur.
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

      {/* ================= LANGKAH 1 : UNIT & PERIODE ================= */}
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
            Pilih Periode (BLTH)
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

        <p className="text-[11px] leading-relaxed text-slate-500">
          Upload bersifat level <b>UP3 Banyuwangi</b> — satu file mencakup
          seluruh 5 ULP (51670 Banyuwangi Kota, 51671 Rogojampi, 51672 Muncar,
          51673 Genteng, 51675 Jajag). Jenis file SOREK / DPM dikenali otomatis
          saat diunggah; tidak perlu memilih ULP.
        </p>

        {/* BLTH */}
        <div className="mt-5 grid gap-4 sm:grid-cols-2">
          <div>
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
          </div>
          <div className="flex items-center gap-2.5 rounded-xl bg-sky-50 px-4 py-3 ring-1 ring-sky-100">
            <Info className="h-4 w-4 shrink-0 text-sky-600" />
            <p className="text-[11px] leading-relaxed text-sky-800">
              Data Sorek umumnya memakai BLTH <b>satu bulan sebelum</b> periode
              rekening yang dievaluasi. Contoh: evaluasi rekening Desember 2026
              gunakan BLTH November 2026.
            </p>
          </div>
        </div>
      </motion.section>

      {/* ================= LANGKAH 2 : UPLOAD ================= */}
      <motion.section
        initial={{ opacity: 0, y: 18 }}
        animate={{ opacity: 1, y: 0 }}
        transition={{ duration: 0.5, delay: 0.14 }}
        className="mt-6 grid gap-6 lg:grid-cols-5"
      >
        {/* kartu kiri: dropzone + progres + hasil */}
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6 lg:col-span-3">
          <h2 className="mb-4 flex items-center gap-2.5 text-lg font-bold text-slate-900">
            <span className="flex h-7 w-7 items-center justify-center rounded-lg bg-slate-900 text-[13px] font-extrabold text-white">
              2
            </span>
            Unggah File Sorek
          </h2>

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

          {/* dropzone */}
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
              "flex cursor-pointer flex-col items-center justify-center rounded-2xl border-2 border-dashed px-4 py-10 text-center transition-all " +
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
                "h-11 w-11 " +
                (dragging ? "floaty text-emerald-500" : file ? "text-emerald-500" : "text-slate-300")
              }
            />
            <p className="mt-2.5 text-sm font-bold text-slate-700">
              Tarik file Excel ke sini — Sorek atau DPM
            </p>
            <p className="mt-0.5 text-[11px] text-slate-400">
              satu menu untuk semua · disarankan 1 sheet data per file (.xlsx / .xls)
            </p>
          </label>

          {/* tombol unggah */}
          <motion.button
            type="button"
            whileTap={{ scale: 0.98 }}
            onClick={doUpload}
            disabled={!siap || !file || locked}
            className="mt-5 flex w-full items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-emerald-600 to-teal-500 py-3.5 text-sm font-extrabold text-white shadow-lg shadow-emerald-600/25 transition hover:from-emerald-700 hover:to-teal-600 disabled:cursor-not-allowed disabled:from-slate-300 disabled:to-slate-300 disabled:shadow-none"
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
          {!siap && (
            <p className="mt-2 text-center text-[11px] font-semibold text-amber-600">
              Pilih BLTH dulu di Langkah 1 untuk membuka tombol unggah.
            </p>
          )}

          {/* progres */}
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

          {/* hasil sukses */}
          {phase === "done" && result?.ok && (
            <div className="mt-5 rounded-2xl bg-emerald-50/70 p-4 ring-1 ring-emerald-200">
              <div className="flex items-center gap-2">
                <CheckCircle2 className="h-5 w-5 shrink-0 text-emerald-600" />
                <p className="text-sm font-extrabold text-emerald-800">
                  Berhasil — {nf.format(result.rowCount ?? 0)} baris tersimpan
                </p>
              </div>
              <p className="mt-1 text-[11px] text-emerald-700">
                File {result.jenis ?? "-"} · BLTH {result.blth ?? blth} · {(durasi / 1000).toFixed(1)} detik
              </p>
              {(result.issues ?? []).length > 0 && (
                <ul className="mt-2 space-y-1 rounded-xl bg-white/70 p-2.5">
                  {(result.issues ?? []).map((s, i) => (
                    <li key={i} className="flex gap-1.5 text-[11px] leading-snug text-amber-700">
                      <AlertTriangle className="mt-0.5 h-3 w-3 shrink-0" />
                      {s}
                    </li>
                  ))}
                </ul>
              )}
              {(result.preview ?? []).length > 0 && (
                <details className="mt-2.5">
                  <summary className="cursor-pointer text-[11px] font-bold text-emerald-800">
                    Lihat pratinjau data ({result.preview?.length} baris pertama)
                  </summary>
                  <div className="mt-2 max-h-44 overflow-auto rounded-xl bg-white ring-1 ring-slate-200">
                    <table className="w-full text-[10px]">
                      <thead>
                        <tr className="bg-slate-100 text-left">
                          {(result.preview ?? [])
                            .slice(0, 1)
                            .map((row) =>
                              Object.keys(row)
                                .slice(0, 8)
                                .map((k) => (
                                  <th
                                    key={k}
                                    className="whitespace-nowrap px-2 py-1 font-bold text-slate-600"
                                  >
                                    {k}
                                  </th>
                                ))
                            )}
                        </tr>
                      </thead>
                      <tbody>
                        {(result.preview ?? []).slice(0, 6).map((row, ri) => (
                          <tr key={ri} className="border-t border-slate-100">
                            {Object.values(row)
                              .slice(0, 8)
                              .map((v, ci) => (
                                <td key={ci} className="whitespace-nowrap px-2 py-1 text-slate-600">
                                  {String(v).slice(0, 18)}
                                </td>
                              ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </details>
              )}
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

        {/* kartu kanan: standar file */}
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6 lg:col-span-2">
          <h3 className="flex items-center gap-2 text-sm font-extrabold text-slate-900">
            <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
            Standar File Excel
          </h3>
          <p className="mt-2 text-xs leading-relaxed text-slate-500">
            Satu menu untuk semua file — jenis <b>SOREK</b> atau <b>DPM</b>
            dikenali otomatis dari kolomnya. Header boleh di baris mana pun;
            varian <b>BTH</b> otomatis dianggap BLTH, dan nama kolom tarif lama
            otomatis dianggap TARIF.
          </p>
          <p className="mt-3 text-[10px] font-bold uppercase tracking-wide text-slate-400">
            SOREK
          </p>
          <div className="mt-1 flex flex-wrap gap-1.5">
            {["BLTH/BTH", "IDPEL", "TARIF", "DAYA", "JAMNYALA", "PEMKWH"].map((c) => (
              <span
                key={c}
                className="rounded-lg bg-slate-900 px-2 py-1 font-mono text-[10px] font-bold text-white"
              >
                {c}
              </span>
            ))}
          </div>
          <p className="mt-3 text-[10px] font-bold uppercase tracking-wide text-slate-400">
            DPM
          </p>
          <div className="mt-1 flex flex-wrap gap-1.5">
            {["BLTH", "IDPEL", "NOPEL", "NAMA", "UNITUP", "KDKELOMPOK", "SLALWBP", "SAHLWBP", "DLPD", "DLPD_LM"].map((c) => (
              <span
                key={c}
                className="rounded-lg bg-sky-600 px-2 py-1 font-mono text-[10px] font-bold text-white"
              >
                {c}
              </span>
            ))}
          </div>

          <a
            href="/templates/template-sorek.xlsx"
            download
            className="mt-4 flex w-full items-center justify-center gap-2 rounded-xl border-2 border-dashed border-emerald-300 bg-emerald-50/50 py-3 text-xs font-extrabold text-emerald-700 transition hover:border-emerald-500 hover:bg-emerald-50"
          >
            <FileDown className="h-4 w-4" />
            Unduh Template Excel Standar
          </a>

          <ul className="mt-4 space-y-2 text-[11px] leading-relaxed text-slate-500">
            <li className="flex gap-2">
              <CheckCircle2 className="mt-0.5 h-3 w-3 shrink-0 text-emerald-500" />
              BLTH pada file harus sama dengan pilihan BLTH di Langkah 1 (atau satu bulan sebelumnya).
            </li>
            <li className="flex gap-2">
              <CheckCircle2 className="mt-0.5 h-3 w-3 shrink-0 text-emerald-500" />
              IDPEL kosong atau duplikat akan dilaporkan sebagai peringatan.
            </li>
            <li className="flex gap-2">
              <CheckCircle2 className="mt-0.5 h-3 w-3 shrink-0 text-emerald-500" />
              File besar ratusan ribu baris aman — otomatis dipotong bagian dan dikompres saat unggah.
            </li>
          </ul>
        </div>
      </motion.section>

      {/* ================= STATISTIK ================= */}
      <section className="mt-6 grid grid-cols-2 gap-4 lg:grid-cols-4">
        <StatCard
          icon={Database}
          label="Total Upload"
          value={<CountUp value={stats.totalUpload} />}
          hint="100 riwayat terakhir"
          accent="bg-slate-900 text-white"
          delay={0.1}
        />
        <StatCard
          icon={Zap}
          label="Total Baris Data"
          value={<CountUp value={stats.totalBaris} />}
          hint="akumulasi baris tersimpan"
          accent="bg-emerald-100 text-emerald-700"
          delay={0.16}
        />
        <StatCard
          icon={MapPin}
          label="Periode Terdata"
          value={<CountUp value={stats.periode} />}
          hint="bulan-tahun dengan data"
          accent="bg-sky-100 text-sky-700"
          delay={0.22}
        />
        <StatCard
          icon={CalendarDays}
          label="Upload Bulan Ini"
          value={<CountUp value={stats.blthIni} />}
          hint={blthLabel(months[0]?.value ?? "")}
          accent="bg-amber-100 text-amber-700"
          delay={0.28}
        />
      </section>

      {/* ================= RIWAYAT + GRAFIK ================= */}
      <section className="mt-6 grid gap-6 lg:grid-cols-5">
        {/* riwayat */}
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6 lg:col-span-3">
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
                Riwayat belum dapat dimuat: {dbError}. Pastikan tabel
                <span className="font-mono font-bold"> dpm_uploads </span>
                sudah dibuat di Supabase (jalankan sql/supabase-dpm-uploads.sql
                di SQL Editor) dan Environment Variables sudah benar.
              </p>
            </div>
          )}

          <div className="overflow-x-auto rounded-xl border border-slate-200">
            <table className="w-full min-w-[560px] text-left text-xs">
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
                        Mulai dari pilih BLTH di Langkah 1, lalu unggah file Sorek atau DPM.
                      </p>
                    </td>
                  </tr>
                )}
                {history.map((h) => {
                  return (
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
                      <td className="max-w-[220px] px-4 py-2.5 text-slate-500">
                        <span className="block truncate">{h.filename ?? "-"}</span>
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
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>

        {/* grafik */}
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6 lg:col-span-2">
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
              <p className="mt-0.5 text-[11px] text-slate-400">
                Grafik akan tampil setelah unggahan pertama tersimpan.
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
            Data Explorer — Filter Gaya Excel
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
          Gabungan seluruh baris dari upload terbaru (hingga 30 ribu baris).
          Klik ikon filter pada judul kolom untuk memilih nilai seperti
          AutoFilter Excel — hasil langsung tersaring dan bisa diekspor ke CSV.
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
          <table className="w-full min-w-[820px] text-left text-xs">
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
                      Belum ada baris data
                    </p>
                    <p className="mt-0.5 text-[11px] text-slate-400">
                      Menu filter gaya Excel akan aktif setelah file Sorek pertama diunggah.
                    </p>
                  </td>
                </tr>
              )}
              {!loadingRows && rows.length > 0 && barisTersaring.length === 0 && (
                <tr>
                  <td colSpan={EXP_COLS.length} className="px-4 py-8 text-center text-xs font-semibold text-slate-400">
                    Tidak ada baris yang cocok dengan filter — tekan “Reset semua filter” untuk mengulang.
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
                      {c === "idpel" ? (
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

      {/* ================= CEKLIS EVALUASI ================= */}
      <section className="mt-6 rounded-2xl border border-slate-200 bg-white p-5 shadow-sm sm:p-6">
        <div className="mb-1 flex flex-wrap items-center justify-between gap-2">
          <h3 className="flex items-center gap-2 text-sm font-extrabold text-slate-900">
            <ListChecks className="h-4 w-4 text-sky-600" />
            Ceklis Evaluasi — Pecahan &amp; Stan
          </h3>
          <span className="text-[10px] font-bold uppercase tracking-wide text-slate-400">
            15 kolom standar ceklis
          </span>
        </div>
        <p className="text-[11px] leading-relaxed text-slate-400">
          Menyusun ceklis per IDPEL dari file DPM (stan, DLPD, kelompok,
          NOPEL) dan Sorek (KWH, jam nyala) periode LALU vs INI yang sudah
          diunggah.
        </p>

        <div className="mt-3 flex flex-wrap items-end gap-2">
          <div>
            <label className="mb-1 block text-[10px] font-bold uppercase tracking-wide text-slate-400">
              Periode LALU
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
              Periode INI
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
            className="flex items-center gap-1.5 rounded-xl bg-slate-900 px-4 py-2.5 text-xs font-extrabold text-white shadow-lg shadow-slate-900/25 transition hover:bg-slate-800 disabled:cursor-not-allowed disabled:bg-slate-300 disabled:shadow-none"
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
            <div className="mt-3 flex flex-wrap items-center gap-2">
              <span className="rounded-lg bg-slate-900 px-3 py-1.5 text-[11px] font-extrabold text-white">
                {nf.format(cekRing.total)} baris
              </span>
              <span className="rounded-lg bg-red-100 px-3 py-1.5 text-[11px] font-extrabold text-red-700">
                Terbalik: {nf.format(cekRing.terbalik)}
              </span>
              <span className="rounded-lg bg-amber-100 px-3 py-1.5 text-[11px] font-extrabold text-amber-700">
                GAMET: {nf.format(cekRing.gamet)}
              </span>
              <span className="rounded-lg bg-sky-100 px-3 py-1.5 text-[11px] font-extrabold text-sky-700">
                PB: {nf.format(cekRing.pb)}
              </span>
              {cekSumber && (
                <span className="text-[11px] font-semibold text-slate-500">
                  Sumber — DPM LALU {nf.format(cekSumber.laluDpm)} · SOREK LALU{" "}
                  {nf.format(cekSumber.laluSorek)} · DPM INI {nf.format(cekSumber.iniDpm)} ·
                  SOREK INI {nf.format(cekSumber.iniSorek)} IDPEL
                </span>
              )}
            </div>
            <div className="mt-2 flex flex-wrap items-center gap-2">
              <div className="relative">
                <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  value={cekCari}
                  onChange={(e) => setCekCari(e.target.value)}
                  placeholder="Cari IDPEL / NAMA / NOPEL…"
                  className="w-56 rounded-lg border border-slate-200 py-1.5 pl-8 pr-2 text-xs text-slate-700 outline-none transition focus:border-slate-400"
                />
              </div>
              {(["SEMUA", "TERBALIK", "BENAR"] as const).map((s) => (
                <button
                  key={s}
                  type="button"
                  onClick={() => setCekStatus(s)}
                  className={
                    "rounded-lg px-3 py-1.5 text-[11px] font-bold transition " +
                    (cekStatus === s
                      ? "bg-slate-900 text-white"
                      : "border border-slate-200 text-slate-600 hover:bg-slate-50")
                  }
                >
                  {s === "SEMUA" ? "Semua stan" : s}
                </button>
              ))}
              <span className="text-[11px] font-semibold text-slate-500">
                Menampilkan {nf.format(Math.min(cekMax, cekTampil.length))} dari{" "}
                {nf.format(cekTampil.length)} baris
              </span>
            </div>

            <div className="mt-2 overflow-x-auto rounded-xl border border-slate-200">
              <table className="w-full min-w-[1900px] text-left text-[11px]">
                <thead>
                  <tr className="border-b border-red-700 bg-red-600 text-[10px] uppercase tracking-wide text-white">
                    <th className="sticky left-0 z-10 bg-red-600 px-3 py-2.5">IDPEL</th>
                    <th className="px-3 py-2.5">NAMA</th>
                    <th className="px-3 py-2.5">UNITUP</th>
                    <th className="px-3 py-2.5">KEL</th>
                    {CEK_COLS.map((c) => (
                      <th key={c} className="whitespace-nowrap px-3 py-2.5">
                        {c}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {cekTampil.slice(0, cekMax).map((r, i) => (
                    <tr
                      key={`${r.idpel}-${i}`}
                      className="border-b border-slate-100 transition last:border-0 hover:bg-sky-50/40"
                    >
                      <td className="sticky left-0 z-10 whitespace-nowrap bg-white px-3 py-2 font-mono text-slate-700">
                        {r.idpel}
                      </td>
                      <td className="max-w-[160px] truncate whitespace-nowrap px-3 py-2 text-slate-600">
                        {r.nama || "—"}
                      </td>
                      <td className="whitespace-nowrap px-3 py-2 text-slate-600">
                        {r.unitup || "—"}
                      </td>
                      <td className="whitespace-nowrap px-3 py-2 text-center font-bold text-slate-700">
                        {r.kel || "—"}
                      </td>
                      <td className="whitespace-nowrap px-3 py-2 text-right tabular-nums text-slate-700">{fmtN(r.dlpdLm)}</td>
                      <td className="whitespace-nowrap px-3 py-2 text-right tabular-nums text-slate-700">{fmtN(r.dlpd)}</td>
                      <td className="whitespace-nowrap px-3 py-2">
                        {r.cekStan === "TERBALIK" ? (
                          <span className="rounded-md bg-red-100 px-2 py-0.5 text-[10px] font-extrabold text-red-700">TERBALIK</span>
                        ) : r.cekStan === "BENAR" ? (
                          <span className="rounded-md bg-emerald-100 px-2 py-0.5 text-[10px] font-extrabold text-emerald-700">BENAR</span>
                        ) : (
                          "—"
                        )}
                      </td>
                      <td className="whitespace-nowrap px-3 py-2 text-right tabular-nums text-slate-700">{fmtN(r.dayaLalu)}</td>
                      <td className="whitespace-nowrap px-3 py-2 text-right tabular-nums text-slate-700">{fmtN(r.kwhLalu)}</td>
                      <td className="whitespace-nowrap px-3 py-2 text-right tabular-nums text-slate-700">{fmtN(r.jnLalu)}</td>
                      <td className="whitespace-nowrap px-3 py-2 text-right tabular-nums text-slate-700">{fmtN(r.kwhIni)}</td>
                      <td className="whitespace-nowrap px-3 py-2 text-right tabular-nums text-slate-700">{fmtN(r.jnReal)}</td>
                      <td className={
                        "whitespace-nowrap px-3 py-2 text-right tabular-nums font-bold " +
                        (r.gap !== null && r.gap < 0 ? "text-red-600" : "text-slate-700")
                      }>
                        {fmtN(r.gap)}
                      </td>
                      <td className={
                        "whitespace-nowrap px-3 py-2 text-right tabular-nums " +
                        (r.prosentase !== null && r.prosentase < 0 ? "font-bold text-red-600" : "text-slate-700")
                      }>
                        {fmtPct(r.prosentase)}
                      </td>
                      <td className="whitespace-nowrap px-3 py-2">
                        {r.cekPecahan === "GAMET" ? (
                          <span className="rounded-md bg-amber-100 px-2 py-0.5 text-[10px] font-extrabold text-amber-700">GAMET</span>
                        ) : r.cekPecahan === "PB" ? (
                          <span className="rounded-md bg-sky-100 px-2 py-0.5 text-[10px] font-extrabold text-sky-700">PB</span>
                        ) : (
                          "—"
                        )}
                      </td>
                      <td className="whitespace-nowrap px-3 py-2 text-slate-300">—</td>
                      <td className="whitespace-nowrap px-3 py-2 text-slate-300">—</td>
                      <td className="whitespace-nowrap px-3 py-2 text-slate-300">—</td>
                      <td className="whitespace-nowrap px-3 py-2 text-slate-300">—</td>
                    </tr>
                  ))}
                  {cekTampil.length === 0 && (
                    <tr>
                      <td colSpan={4 + CEK_COLS.length} className="px-4 py-8 text-center text-xs font-semibold text-slate-400">
                        Tidak ada baris — pastikan file DPM dan/atau Sorek untuk kedua periode sudah diunggah.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {cekTampil.length > cekMax && (
              <button
                type="button"
                onClick={() => setCekMax((m) => m + 300)}
                className="mt-3 w-full rounded-xl border border-slate-200 py-2.5 text-xs font-bold text-slate-600 transition hover:bg-slate-50"
              >
                Tampilkan 300 baris lagi (sisa {nf.format(cekTampil.length - cekMax)})
              </button>
            )}
          </>
        )}

        {!cekDone && !cekError && !cekLoading && (
          <div className="mt-4 flex flex-col items-center justify-center rounded-xl bg-slate-50 py-10 text-center ring-1 ring-slate-200">
            <ListChecks className="h-9 w-9 text-slate-300" />
            <p className="mt-3 text-sm font-bold text-slate-500">
              Ceklis belum disusun
            </p>
            <p className="mt-0.5 max-w-md text-[11px] leading-relaxed text-slate-400">
              Pilih periode LALU dan INI lalu tekan Susun Ceklis. Data diambil
              dari unggahan DPM/Sorek yang tersimpan untuk kedua periode.
            </p>
          </div>
        )}

        <div className="mt-4 grid gap-2 rounded-xl bg-slate-50 p-3 ring-1 ring-slate-200 sm:grid-cols-2">
          <p className="text-[11px] leading-relaxed text-slate-600">
            <b>CEK STAN LALU INI</b> — BENAR bila stan ini ≥ stan lalu;
            TERBALIK bila stan ini &lt; stan lalu (SLALWBP vs SAHLWBP file DPM).
          </p>
          <p className="text-[11px] leading-relaxed text-slate-600">
            <b>CEK PECAHAN</b> — khusus LBKB J (KDKELOMPOK = J) rekening pecahan
            (satu NOPEL ≥ 2 meter): TERBALIK → <b>GAMET</b>, BENAR → <b>PB</b>.
          </p>
          <p className="text-[11px] leading-relaxed text-slate-600">
            <b>GAP</b> = KWH INI − KWH LALU · <b>PROSENTASE</b> = GAP ÷ KWH LALU × 100.
          </p>
          <p className="text-[11px] leading-relaxed text-slate-600">
            Kolom GAP EMIN, PD BONGKAR PASANG, STAN PASANG GAMET TIDAK 0, dan
            PECAHAN VS INI menunggu logika berikutnya dari Anda.
          </p>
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
