import { useEffect, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  AlertTriangle,
  CheckCircle2,
  CloudUpload,
  ExternalLink,
  FileSpreadsheet,
  Loader2,
  LogOut,
  RefreshCw,
  ShieldCheck,
  X,
} from 'lucide-react';
import type {
  MasterDataExportPayload,
  MasterImportMode,
} from '../types.ts';
import { api, UnauthorizedError } from '../utils/api.ts';
import {
  clearGoogleAccessToken,
  initGoogleAuth,
  signInWithGoogleSheets,
  signOutGoogleSheets,
} from '../utils/googleAuth.ts';
import {
  buildBackupSheetsData,
  createBackupSpreadsheet,
  extractSpreadsheetId,
  getSpreadsheetMetadata,
  readBackupSpreadsheet,
  SheetsApiError,
  updateBackupSpreadsheet,
  type SheetReadResult,
  type SheetSyncResult,
  type SheetTabPayload,
} from '../utils/googleSheetsBackup.ts';

const LAST_SHEET_ID_KEY = 'sikadu_last_backup_sheet_id';

interface PendingOverwrite {
  spreadsheetId: string;
  spreadsheetTitle: string;
  spreadsheetUrl: string;
  scopeLabel: string;
  tabs: SheetTabPayload[];
  totalDataRows: number;
}

interface GoogleSheetsBackupCardProps {
  token: string;
  onUnauthorized: () => void;
  fetchExportPayload: () => Promise<MasterDataExportPayload | null>;
  filterPayloadBySelection: (payload: MasterDataExportPayload) => {
    filtered: MasterDataExportPayload;
    scopeLabel: string;
    fileSuffix: string;
  };
  onRestored: () => Promise<void> | void;
}

function getBackupDateSlug(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function GoogleSheetsBackupCard({
  token,
  onUnauthorized,
  fetchExportPayload,
  filterPayloadBySelection,
  onRestored,
}: GoogleSheetsBackupCardProps) {
  const [isCheckingAuth, setIsCheckingAuth] = useState(true);
  const [needsAuth, setNeedsAuth] = useState(true);
  const [googleUser, setGoogleUser] = useState<User | null>(null);
  const [accessToken, setAccessToken] = useState<string | null>(null);
  const [isSigningIn, setIsSigningIn] = useState(false);
  const [authNotice, setAuthNotice] = useState<string | null>(null);

  // Store only the non-secret spreadsheet ID preference in localStorage
  const [sheetInput, setSheetInput] = useState<string>(() => {
    try {
      return window.localStorage.getItem(LAST_SHEET_ID_KEY) || '';
    } catch {
      return '';
    }
  });
  const [customTitle, setCustomTitle] = useState<string>('');
  const [busyAction, setBusyAction] = useState<
    'create' | 'prepare-update' | 'update' | 'read' | 'restore' | null
  >(null);
  const [statusMessage, setStatusMessage] = useState<{
    text: string;
    isError: boolean;
  } | null>(null);
  const [lastSync, setLastSync] = useState<SheetSyncResult | null>(null);
  const [pendingOverwrite, setPendingOverwrite] = useState<PendingOverwrite | null>(null);

  const [readPreview, setReadPreview] = useState<SheetReadResult | null>(null);
  const [restoreMode, setRestoreMode] = useState<MasterImportMode>('merge');

  useEffect(() => {
    const unsubscribe = initGoogleAuth(
      (user, tok) => {
        setGoogleUser(user);
        setAccessToken(tok);
        setNeedsAuth(false);
        setIsCheckingAuth(false);
      },
      () => {
        setGoogleUser(null);
        setAccessToken(null);
        setNeedsAuth(true);
        setIsCheckingAuth(false);
      },
    );
    return unsubscribe;
  }, []);

  const persistSheetId = (spreadsheetId: string) => {
    setSheetInput(spreadsheetId);
    try {
      if (spreadsheetId) {
        window.localStorage.setItem(LAST_SHEET_ID_KEY, spreadsheetId);
      } else {
        window.localStorage.removeItem(LAST_SHEET_ID_KEY);
      }
    } catch {
      // Ignore storage quota errors
    }
  };

  const handleSheetInputChange = (value: string) => {
    setSheetInput(value);
    const trimmed = value.trim();
    const extracted = extractSpreadsheetId(trimmed);
    try {
      if (extracted) {
        window.localStorage.setItem(LAST_SHEET_ID_KEY, extracted);
      } else if (!trimmed) {
        window.localStorage.removeItem(LAST_SHEET_ID_KEY);
      }
    } catch {
      // Ignore storage quota errors
    }
  };

  const handleExpiredGoogleSession = (msg: string) => {
    clearGoogleAccessToken();
    setAccessToken(null);
    setNeedsAuth(true);
    setPendingOverwrite(null);
    setAuthNotice(msg);
  };

  const handleGoogleSignIn = async () => {
    setIsSigningIn(true);
    setAuthNotice(null);
    setStatusMessage(null);
    try {
      const result = await signInWithGoogleSheets();
      setGoogleUser(result.user);
      setAccessToken(result.accessToken);
      setNeedsAuth(false);
    } catch (err: unknown) {
      const msg =
        err instanceof Error
          ? err.message
          : 'Login Google dibatalkan atau pop-up diblokir. Izinkan pop-up lalu coba kembali.';
      setAuthNotice(
        msg.toLowerCase().includes('popup') || msg.toLowerCase().includes('cancel')
          ? 'Login Google dibatalkan atau pop-up diblokir. Pastikan pop-up diizinkan lalu coba lagi.'
          : msg,
      );
    } finally {
      setIsSigningIn(false);
    }
  };

  const handleGoogleSignOut = async () => {
    setStatusMessage(null);
    setPendingOverwrite(null);
    setReadPreview(null);
    await signOutGoogleSheets();
    setGoogleUser(null);
    setAccessToken(null);
    setNeedsAuth(true);
  };

  const handleCreateNewSheet = async () => {
    if (!accessToken) {
      handleExpiredGoogleSession('Silakan masuk dengan akun Google terlebih dahulu.');
      return;
    }

    setStatusMessage(null);
    setBusyAction('create');
    try {
      const rawPayload = await fetchExportPayload();
      if (!rawPayload) return;

      const { filtered, scopeLabel, fileSuffix } = filterPayloadBySelection(rawPayload);
      const dateSlug = getBackupDateSlug();
      const title =
        customTitle.trim() ||
        `Backup Data ${fileSuffix.replace(/_/g, ' ')} SMPN 1 Ngawen (${dateSlug})`;

      const tabs = buildBackupSheetsData(filtered, scopeLabel, rawPayload.counts);
      const result = await createBackupSpreadsheet(accessToken, title, tabs);

      persistSheetId(result.spreadsheetId);
      setLastSync(result);
      setStatusMessage({
        text: `Backup permanen berhasil disimpan ke spreadsheet baru "${result.title}" (${result.sheetCount} tab, ${result.totalDataRows} baris data).`,
        isError: false,
      });
    } catch (err: unknown) {
      if (err instanceof UnauthorizedError) {
        onUnauthorized();
        return;
      }
      if (err instanceof SheetsApiError && err.status === 401) {
        handleExpiredGoogleSession(err.message);
        return;
      }
      const msg =
        err instanceof Error
          ? err.message
          : 'Gagal membuat spreadsheet backup di Google Sheets.';
      setStatusMessage({ text: msg, isError: true });
    } finally {
      setBusyAction(null);
    }
  };

  const handlePrepareUpdateExisting = async () => {
    if (!accessToken) {
      handleExpiredGoogleSession('Silakan masuk dengan akun Google terlebih dahulu.');
      return;
    }

    const spreadsheetId = extractSpreadsheetId(sheetInput);
    if (!spreadsheetId) {
      setStatusMessage({
        text: 'Masukkan ID atau link Google Sheets yang valid terlebih dahulu.',
        isError: true,
      });
      return;
    }

    setStatusMessage(null);
    setBusyAction('prepare-update');
    try {
      const [meta, rawPayload] = await Promise.all([
        getSpreadsheetMetadata(accessToken, spreadsheetId),
        fetchExportPayload(),
      ]);
      if (!rawPayload) return;

      const { filtered, scopeLabel } = filterPayloadBySelection(rawPayload);
      const tabs = buildBackupSheetsData(filtered, scopeLabel, rawPayload.counts);
      const totalDataRows = tabs.reduce(
        (sum, t) => sum + Math.max(0, t.rows.length - 1),
        0,
      );

      setPendingOverwrite({
        spreadsheetId: meta.spreadsheetId,
        spreadsheetTitle: meta.title,
        spreadsheetUrl: meta.spreadsheetUrl,
        scopeLabel,
        tabs,
        totalDataRows,
      });
    } catch (err: unknown) {
      if (err instanceof UnauthorizedError) {
        onUnauthorized();
        return;
      }
      if (err instanceof SheetsApiError && err.status === 401) {
        handleExpiredGoogleSession(err.message);
        return;
      }
      const msg =
        err instanceof Error
          ? err.message
          : 'Gagal memeriksa spreadsheet tujuan di Google Sheets.';
      setStatusMessage({ text: msg, isError: true });
    } finally {
      setBusyAction(null);
    }
  };

  const handleConfirmOverwrite = async () => {
    if (!pendingOverwrite || !accessToken) return;

    const target = pendingOverwrite;
    setBusyAction('update');
    setStatusMessage(null);
    try {
      const result = await updateBackupSpreadsheet(
        accessToken,
        target.spreadsheetId,
        target.tabs,
      );
      persistSheetId(result.spreadsheetId);
      setLastSync(result);
      setPendingOverwrite(null);
      setStatusMessage({
        text: `Spreadsheet "${result.title}" berhasil diperbarui (${result.sheetCount} tab, ${result.totalDataRows} baris data).`,
        isError: false,
      });
    } catch (err: unknown) {
      if (err instanceof SheetsApiError && err.status === 401) {
        handleExpiredGoogleSession(err.message);
        return;
      }
      const msg =
        err instanceof Error
          ? err.message
          : 'Gagal memperbarui data di Google Sheets.';
      setStatusMessage({ text: msg, isError: true });
      setPendingOverwrite(null);
    } finally {
      setBusyAction(null);
    }
  };

  const handleReadFromSheet = async () => {
    if (!accessToken) {
      handleExpiredGoogleSession('Silakan masuk dengan akun Google terlebih dahulu.');
      return;
    }

    const spreadsheetId = extractSpreadsheetId(sheetInput);
    if (!spreadsheetId) {
      setStatusMessage({
        text: 'Masukkan ID atau link Google Sheets yang valid untuk dibaca.',
        isError: true,
      });
      return;
    }

    setStatusMessage(null);
    setReadPreview(null);
    setBusyAction('read');
    try {
      const result = await readBackupSpreadsheet(accessToken, spreadsheetId);
      persistSheetId(result.spreadsheetId);
      const p = result.payload;
      const totalItems =
        (p.students?.length ?? 0) +
        (p.schedules?.length ?? 0) +
        (p.attendanceLogs?.length ?? 0) +
        (p.sikaduAccounts?.length ?? 0) +
        (p.teacherNotes?.length ?? 0) +
        (p.settings?.principalName || p.settings?.principalNip ? 1 : 0);

      if (totalItems === 0) {
        setStatusMessage({
          text: `Spreadsheet "${result.title}" ditemukan, tetapi tidak berisi baris data yang dapat dipulihkan.`,
          isError: true,
        });
        return;
      }

      setReadPreview(result);
    } catch (err: unknown) {
      if (err instanceof SheetsApiError && err.status === 401) {
        handleExpiredGoogleSession(err.message);
        return;
      }
      const msg =
        err instanceof Error
          ? err.message
          : 'Gagal membaca data backup dari Google Sheets.';
      setStatusMessage({ text: msg, isError: true });
    } finally {
      setBusyAction(null);
    }
  };

  const handleConfirmRestoreFromSheet = async () => {
    if (!readPreview) return;

    setStatusMessage(null);
    setBusyAction('restore');
    try {
      const res = await api.importMasterData(token, {
        mode: restoreMode,
        ...readPreview.payload,
      });
      if (res.success) {
        setStatusMessage({
          text: `Pemulihan dari "${readPreview.title}" selesai: ${res.message}`,
          isError: false,
        });
        setReadPreview(null);
        await onRestored();
      } else {
        setStatusMessage({
          text: res.message || 'Gagal memulihkan data dari Google Sheets.',
          isError: true,
        });
      }
    } catch (err: unknown) {
      if (err instanceof UnauthorizedError) {
        onUnauthorized();
        return;
      }
      setStatusMessage({
        text: 'Gagal menghubungi server saat memulihkan data.',
        isError: true,
      });
    } finally {
      setBusyAction(null);
    }
  };

  return (
    <section className="bg-slate-900 border border-slate-800 rounded-2xl p-6 space-y-4">
      <div className="flex flex-wrap items-start justify-between gap-3 border-b border-slate-800 pb-4">
        <div className="flex items-start gap-3">
          <FileSpreadsheet className="w-5 h-5 text-emerald-400 mt-0.5 shrink-0" />
          <div>
            <h3 className="text-base font-bold text-slate-100">
              Simpan &amp; Pulihkan Permanen via Google Sheets
            </h3>
            <p className="text-xs text-slate-400 mt-0.5">
              Simpan seluruh data siswa, riwayat presensi, jadwal jam, akun SIKADU, catatan guru, dan info sekolah langsung ke Google Sheets Anda agar tersimpan permanen.
            </p>
          </div>
        </div>

        {!needsAuth && googleUser && (
          <button
            type="button"
            disabled={busyAction !== null}
            onClick={() => void handleGoogleSignOut()}
            className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-semibold text-slate-200 flex items-center gap-1.5 cursor-pointer disabled:opacity-60"
          >
            <LogOut className="w-3.5 h-3.5" />
            <span>Keluar Google</span>
          </button>
        )}
      </div>

      {isCheckingAuth ? (
        <div className="py-6 flex items-center justify-center gap-2 text-xs text-slate-400">
          <Loader2 className="w-4 h-4 animate-spin text-emerald-400" />
          <span>Memeriksa koneksi Google Sheets...</span>
        </div>
      ) : needsAuth ? (
        <div className="bg-slate-950 border border-slate-800 rounded-xl p-5 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="space-y-1.5 max-w-xl">
            <div className="flex items-center gap-2 text-xs font-bold text-slate-100">
              <ShieldCheck className="w-4 h-4 text-emerald-400 shrink-0" />
              <span>Hubungkan Akun Google Anda</span>
            </div>
            <p className="text-xs text-slate-400 leading-relaxed">
              Gunakan <strong>akun Google mana saja</strong> sesuai email yang Anda gunakan saat membuka aplikasi ini. Dengan izin Anda, aplikasi menyimpan dan membaca backup langsung di <strong>Google Sheets</strong> akun tersebut. Password hash, PIN admin, dan token Fonnte tidak pernah dikirim ke spreadsheet.
            </p>
            {authNotice && (
              <p className="text-xs text-amber-300 pt-1">{authNotice}</p>
            )}
          </div>

          <button
            type="button"
            disabled={isSigningIn}
            onClick={() => void handleGoogleSignIn()}
            className="shrink-0 inline-flex items-center justify-center gap-2 h-9 px-3.5 rounded-lg bg-slate-800 hover:bg-slate-700 active:bg-slate-700/80 border border-slate-700 text-slate-100 text-xs font-medium transition-colors cursor-pointer disabled:opacity-60"
          >
            {isSigningIn ? (
              <Loader2 className="w-3.5 h-3.5 animate-spin text-slate-300" />
            ) : (
              <svg
                xmlns="http://www.w3.org/2000/svg"
                viewBox="0 0 48 48"
                className="w-4 h-4 shrink-0 block"
                aria-hidden="true"
              >
                <path
                  fill="#EA4335"
                  d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"
                />
                <path
                  fill="#4285F4"
                  d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"
                />
                <path
                  fill="#FBBC05"
                  d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"
                />
                <path
                  fill="#34A853"
                  d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"
                />
              </svg>
            )}
            <span>{isSigningIn ? 'Menghubungkan...' : 'Masuk dengan Google'}</span>
          </button>
        </div>
      ) : (
        <div className="space-y-4">
          {/* Connected account bar */}
          <div className="flex flex-wrap items-center justify-between gap-3 bg-emerald-500/10 border border-emerald-500/30 rounded-xl px-4 py-2.5 text-xs">
            <div className="flex items-center gap-2.5 min-w-0">
              {googleUser?.photoURL ? (
                <img
                  src={googleUser.photoURL}
                  alt={googleUser.displayName || 'Akun Google'}
                  className="w-6 h-6 rounded-full shrink-0 border border-emerald-400/40"
                  referrerPolicy="no-referrer"
                />
              ) : (
                <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
              )}
              <div className="min-w-0">
                <span className="text-emerald-200 font-semibold">
                  Terhubung ke Google Sheets:
                </span>{' '}
                <span className="text-white font-medium break-all">
                  {googleUser?.displayName || googleUser?.email || 'Akun Google'}
                </span>
                {googleUser?.displayName && googleUser?.email && (
                  <span className="text-emerald-200/80 ml-1">({googleUser.email})</span>
                )}
              </div>
            </div>
            <span className="text-[11px] text-emerald-300 shrink-0">
              Izin aktif di sesi ini
            </span>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            {/* Option A: Create new spreadsheet */}
            <div className="bg-slate-950 border border-slate-800 rounded-xl p-4 space-y-3">
              <div>
                <h4 className="text-xs font-bold text-slate-100">
                  1. Buat Spreadsheet Backup Baru
                </h4>
                <p className="text-[11px] text-slate-400 mt-0.5">
                  Membuat file Google Sheets baru berisi 7 tab sesuai filter cakupan di atas.
                </p>
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-300 mb-1">
                  Judul Spreadsheet (opsional)
                </label>
                <input
                  type="text"
                  disabled={busyAction !== null}
                  value={customTitle}
                  onChange={(e) => setCustomTitle(e.target.value)}
                  placeholder="Otomatis: Backup Data SMPN 1 Ngawen (tanggal)"
                  className="w-full bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs text-slate-100 placeholder:text-slate-500 focus:outline-none focus:border-emerald-500"
                />
              </div>
              <button
                type="button"
                disabled={busyAction !== null}
                onClick={() => void handleCreateNewSheet()}
                className="w-full py-2.5 px-4 rounded-xl bg-emerald-600 hover:bg-emerald-500 disabled:opacity-60 text-white text-xs font-bold flex items-center justify-center gap-2 cursor-pointer transition-colors"
              >
                {busyAction === 'create' ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <CloudUpload className="w-4 h-4" />
                )}
                <span>
                  {busyAction === 'create'
                    ? 'Membuat & Menyimpan...'
                    : 'Buat & Simpan Backup Baru'}
                </span>
              </button>
            </div>

            {/* Option B: Update existing or Restore */}
            <div className="bg-slate-950 border border-slate-800 rounded-xl p-4 space-y-3">
              <div>
                <h4 className="text-xs font-bold text-slate-100">
                  2. Perbarui / Pulihkan dari Spreadsheet yang Ada
                </h4>
                <p className="text-[11px] text-slate-400 mt-0.5">
                  Tempel link URL atau Spreadsheet ID Google Sheets backup Anda.
                </p>
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-300 mb-1">
                  Link URL atau ID Google Sheets
                </label>
                <input
                  type="text"
                  disabled={busyAction !== null}
                  value={sheetInput}
                  onChange={(e) => handleSheetInputChange(e.target.value)}
                  placeholder="https://docs.google.com/spreadsheets/d/..."
                  className="w-full bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs font-mono text-slate-100 placeholder:text-slate-500 focus:outline-none focus:border-sky-500"
                />
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                <button
                  type="button"
                  disabled={busyAction !== null}
                  onClick={() => void handlePrepareUpdateExisting()}
                  className="py-2.5 px-3 rounded-xl bg-amber-600 hover:bg-amber-500 disabled:opacity-60 text-white text-xs font-bold flex items-center justify-center gap-1.5 cursor-pointer transition-colors"
                >
                  {busyAction === 'prepare-update' || busyAction === 'update' ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <RefreshCw className="w-3.5 h-3.5" />
                  )}
                  <span>Perbarui Spreadsheet</span>
                </button>
                <button
                  type="button"
                  disabled={busyAction !== null}
                  onClick={() => void handleReadFromSheet()}
                  className="py-2.5 px-3 rounded-xl bg-sky-600 hover:bg-sky-500 disabled:opacity-60 text-white text-xs font-bold flex items-center justify-center gap-1.5 cursor-pointer transition-colors"
                >
                  {busyAction === 'read' ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                  )}
                  <span>Baca untuk Restore</span>
                </button>
              </div>
            </div>
          </div>

          {lastSync && (
            <div className="bg-slate-950 border border-emerald-500/30 rounded-xl p-3.5 flex flex-wrap items-center justify-between gap-3 text-xs">
              <div className="min-w-0 space-y-0.5">
                <div className="text-emerald-300 font-bold truncate">
                  Terakhir Disimpan: {lastSync.title}
                </div>
                <div className="text-[11px] text-slate-400 font-mono truncate">
                  ID: {lastSync.spreadsheetId} · {lastSync.sheetCount} tab · {lastSync.totalDataRows} baris data
                </div>
              </div>
              <a
                href={lastSync.spreadsheetUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold inline-flex items-center gap-1.5 shrink-0"
              >
                <span>Buka Google Sheets</span>
                <ExternalLink className="w-3.5 h-3.5" />
              </a>
            </div>
          )}

          {/* Restore preview from Google Sheets */}
          {readPreview && (
            <div className="bg-slate-950 border border-sky-500/40 rounded-xl p-4 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="text-xs text-slate-200">
                  <span className="font-bold text-sky-300">Pratinjau dari Google Sheets:</span>{' '}
                  <span className="font-semibold">{readPreview.title}</span>{' '}
                  <span className="text-[11px] text-slate-400">
                    ({readPreview.matchedTabs.length} tab cocok)
                  </span>
                </div>
                <button
                  type="button"
                  disabled={busyAction === 'restore'}
                  onClick={() => setReadPreview(null)}
                  className="text-xs text-slate-400 hover:text-slate-200 inline-flex items-center gap-1 cursor-pointer"
                >
                  <X className="w-3.5 h-3.5" />
                  <span>Batal</span>
                </button>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-5 gap-2 text-center text-[11px]">
                <div className="bg-slate-900 border border-slate-800 rounded-lg p-2">
                  <div className="font-extrabold text-amber-400 text-sm tabular-nums">
                    {readPreview.payload.students?.length ?? 0}
                  </div>
                  <div className="text-slate-400">Siswa</div>
                </div>
                <div className="bg-slate-900 border border-slate-800 rounded-lg p-2">
                  <div className="font-extrabold text-emerald-400 text-sm tabular-nums">
                    {readPreview.payload.attendanceLogs?.length ?? 0}
                  </div>
                  <div className="text-slate-400">Log Presensi</div>
                </div>
                <div className="bg-slate-900 border border-slate-800 rounded-lg p-2">
                  <div className="font-extrabold text-sky-400 text-sm tabular-nums">
                    {readPreview.payload.schedules?.length ?? 0}
                  </div>
                  <div className="text-slate-400">Jadwal</div>
                </div>
                <div className="bg-slate-900 border border-slate-800 rounded-lg p-2">
                  <div className="font-extrabold text-blue-400 text-sm tabular-nums">
                    {readPreview.payload.sikaduAccounts?.length ?? 0}
                  </div>
                  <div className="text-slate-400">Akun User</div>
                </div>
                <div className="bg-slate-900 border border-slate-800 rounded-lg p-2">
                  <div className="font-extrabold text-violet-400 text-sm tabular-nums">
                    {readPreview.payload.teacherNotes?.length ?? 0}
                  </div>
                  <div className="text-slate-400">Catatan Guru</div>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-3">
                <select
                  value={restoreMode}
                  disabled={busyAction === 'restore'}
                  onChange={(e) => setRestoreMode(e.target.value as MasterImportMode)}
                  className="flex-1 min-w-[220px] bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs text-slate-100 focus:outline-none focus:border-sky-500"
                >
                  <option value="merge">Gabung &amp; Perbarui (Aman — data lama tetap ada)</option>
                  <option value="replace">Ganti Data Lama (timpa kategori yang ada di sheet)</option>
                </select>
                <button
                  type="button"
                  disabled={busyAction === 'restore'}
                  onClick={() => void handleConfirmRestoreFromSheet()}
                  className="px-4 py-2 rounded-xl bg-sky-600 hover:bg-sky-500 disabled:opacity-60 text-white text-xs font-bold inline-flex items-center gap-2 cursor-pointer"
                >
                  {busyAction === 'restore' ? (
                    <Loader2 className="w-4 h-4 animate-spin" />
                  ) : (
                    <CheckCircle2 className="w-4 h-4" />
                  )}
                  <span>
                    {busyAction === 'restore'
                      ? 'Memulihkan...'
                      : 'Konfirmasi & Pulihkan Data'}
                  </span>
                </button>
              </div>
              {restoreMode === 'replace' && (
                <p className="text-[11px] text-amber-300">
                  Mode <strong>Ganti Data Lama</strong> akan mengganti seluruh data lama pada kategori yang ada di spreadsheet ini (password hash, PIN admin, token Fonnte, dan akun Admin SIKADU tetap aman dipertahankan).
                </p>
              )}
            </div>
          )}
        </div>
      )}

      {statusMessage && (
        <div
          className={`text-xs flex items-start gap-1.5 ${
            statusMessage.isError ? 'text-rose-400' : 'text-emerald-400'
          }`}
        >
          {!statusMessage.isError && (
            <CheckCircle2 className="w-3.5 h-3.5 shrink-0 mt-0.5" />
          )}
          <span>{statusMessage.text}</span>
        </div>
      )}

      {/* Mandatory explicit confirmation dialog before overwriting an existing Google Sheet */}
      {pendingOverwrite && (
        <div
          role="dialog"
          aria-modal="true"
          aria-labelledby="confirm-overwrite-title"
          className="fixed inset-0 z-50 bg-slate-950/80 backdrop-blur-xs flex items-center justify-center p-4"
        >
          <div className="w-full max-w-lg bg-slate-900 border border-amber-500/40 rounded-2xl p-5 shadow-2xl space-y-4">
            <div className="flex items-start gap-3">
              <div className="w-9 h-9 rounded-xl bg-amber-500/15 border border-amber-500/30 flex items-center justify-center shrink-0">
                <AlertTriangle className="w-5 h-5 text-amber-400" />
              </div>
              <div className="min-w-0">
                <h4
                  id="confirm-overwrite-title"
                  className="text-sm font-bold text-slate-100"
                >
                  Konfirmasi Timpa Data Google Sheets
                </h4>
                <p className="text-xs text-slate-400 mt-1 leading-relaxed">
                  Anda akan mengganti isi {pendingOverwrite.tabs.length} tab backup pada spreadsheet{' '}
                  <strong className="text-slate-100">"{pendingOverwrite.spreadsheetTitle}"</strong>{' '}
                  dengan {pendingOverwrite.totalDataRows} baris data baru ({pendingOverwrite.scopeLabel}). Data lama pada tab tersebut akan dihapus dan diganti.
                </p>
              </div>
            </div>

            <div className="bg-slate-950 border border-slate-800 rounded-xl p-3 space-y-1.5 text-[11px] text-slate-300">
              <div className="flex justify-between gap-2">
                <span className="text-slate-400">Spreadsheet ID:</span>
                <span className="font-mono text-slate-200 truncate">
                  {pendingOverwrite.spreadsheetId}
                </span>
              </div>
              <div className="pt-1 border-t border-slate-800">
                <span className="text-slate-400 block mb-1">Tab yang akan diperbarui:</span>
                <div className="flex flex-wrap gap-1.5">
                  {pendingOverwrite.tabs.map((tab) => (
                    <span
                      key={tab.title}
                      className="px-2 py-0.5 rounded bg-slate-800 text-slate-200 border border-slate-700"
                    >
                      {tab.title} ({Math.max(0, tab.rows.length - 1)})
                    </span>
                  ))}
                </div>
              </div>
            </div>

            <div className="flex items-center justify-end gap-2 pt-1">
              <button
                type="button"
                disabled={busyAction === 'update'}
                onClick={() => setPendingOverwrite(null)}
                className="px-4 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-700 text-xs font-semibold text-slate-200 cursor-pointer disabled:opacity-60"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={busyAction === 'update'}
                onClick={() => void handleConfirmOverwrite()}
                className="px-4 py-2 rounded-xl bg-amber-600 hover:bg-amber-500 text-white text-xs font-bold inline-flex items-center gap-2 cursor-pointer disabled:opacity-60"
              >
                {busyAction === 'update' ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <RefreshCw className="w-3.5 h-3.5" />
                )}
                <span>
                  {busyAction === 'update' ? 'Memperbarui...' : 'Ya, Perbarui Spreadsheet'}
                </span>
              </button>
            </div>
          </div>
        </div>
      )}
    </section>
  );
}
