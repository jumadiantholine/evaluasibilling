import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "CEK DPM · Evaluasi Billing — UP3 Banyuwangi",
};

export default function RootLayout({
  children,
}: Readonly<{ children: React.ReactNode }>) {
  return (
    <html lang="id" suppressHydrationWarning>
      <body className="min-h-screen bg-slate-50 font-sans text-slate-800 antialiased">
        {/* Kilau lembut di bagian atas halaman */}
        <div className="pointer-events-none fixed inset-x-0 top-0 -z-10 h-72 bg-gradient-to-b from-blue-100/80 via-slate-50 to-transparent" />

        {/* ================= NAVBAR (judul di tengah) ================= */}
        <header className="sticky top-0 z-40 border-b border-slate-200/70 bg-white/85 shadow-sm backdrop-blur-md">
          <div className="mx-auto grid w-full max-w-[1800px] grid-cols-[1fr_auto_1fr] items-center px-4 py-3 sm:px-6">
            {/* kiri: status */}
            <div className="flex items-center">
              <span className="hidden items-center gap-1.5 rounded-full bg-emerald-50 px-2.5 py-1 text-[11px] font-bold text-emerald-700 ring-1 ring-emerald-200 sm:inline-flex">
                <span className="h-1.5 w-1.5 animate-pulse rounded-full bg-emerald-500" />
                Sistem Aktif
              </span>
            </div>

            {/* tengah: judul website */}
            <div className="flex items-center justify-center gap-2.5">
              <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl bg-gradient-to-br from-blue-700 via-blue-600 to-sky-500 text-[11px] font-extrabold tracking-tight text-white shadow-md shadow-blue-600/30 ring-1 ring-blue-900/10">
                DPM
              </div>
              <div className="min-w-0 leading-tight">
                <p className="whitespace-nowrap text-[15px] font-bold tracking-tight text-slate-900">
                  CEK DPM
                  <span className="mx-1 font-normal text-slate-400">·</span>
                  Evaluasi Billing
                </p>
                <p className="whitespace-nowrap text-[11px] font-medium text-slate-500">
                  UP3 Banyuwangi
                </p>
              </div>
            </div>

            {/* kanan: seimbang */}
            <div className="flex items-center justify-end" />
          </div>

          {/* Garis aksen biru-merah */}
          <div className="h-[3px] bg-gradient-to-r from-blue-700 via-sky-500 to-red-500" />
        </header>

        {/* ================= KONTEN: SELEBAR MUNGKIN ================= */}
        <main className="mx-auto w-full max-w-[1800px] px-4 py-8 sm:px-6">
          {children}
        </main>

        {/* ================= FOOTER ================= */}
        <footer className="border-t border-slate-200 bg-white">
          <div className="mx-auto flex w-full max-w-[1800px] items-center justify-center px-4 py-4">
            <p className="text-xs font-semibold tracking-wide text-slate-500">
              CEK DPM · Evaluasi Billing — UP3 Banyuwangi
            </p>
          </div>
        </footer>
      </body>
    </html>
  );
}
