import type {
  MasterDataExportPayload,
  MasterImportPayload,
  SikaduRole,
} from '../types.ts';

const SHEETS_API_BASE = 'https://sheets.googleapis.com/v4/spreadsheets';
const VALID_ROLES: SikaduRole[] = ['Admin', 'Kepsek', 'Wali', 'Guru', 'Siswa'];

export const BACKUP_SHEET_TITLES = [
  'Semua User & Aktivitas',
  'Data Siswa',
  'Riwayat Presensi',
  'Jadwal Jam',
  'Akun SIKADU',
  'Catatan Guru',
  'Pengaturan Sekolah',
] as const;

export interface SheetTabPayload {
  title: (typeof BACKUP_SHEET_TITLES)[number];
  rows: string[][];
}

export interface SheetSyncResult {
  spreadsheetId: string;
  title: string;
  spreadsheetUrl: string;
  sheetCount: number;
  totalDataRows: number;
  syncedAt: string;
}

export interface SheetReadResult {
  spreadsheetId: string;
  title: string;
  spreadsheetUrl: string;
  matchedTabs: string[];
  payload: Omit<MasterImportPayload, 'mode'>;
}

export class SheetsApiError extends Error {
  status: number;

  constructor(message: string, status: number) {
    super(message);
    this.name = 'SheetsApiError';
    this.status = status;
  }
}

export function extractSpreadsheetId(input: string): string | null {
  const trimmed = input.trim();
  if (!trimmed) return null;

  const urlMatch = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (urlMatch?.[1]) {
    return urlMatch[1];
  }

  if (/^[a-zA-Z0-9_-]{15,}$/.test(trimmed)) {
    return trimmed;
  }

  return null;
}

function asCellString(val: unknown): string {
  if (val === null || val === undefined) return '';
  return String(val).trim();
}

function normalizeHeader(val: unknown): string {
  return asCellString(val).toLowerCase().replace(/\s+/g, ' ');
}

function findColumnIndex(headers: string[], candidates: string[]): number {
  for (const c of candidates) {
    const idx = headers.indexOf(c);
    if (idx !== -1) return idx;
  }
  return -1;
}

function escapeSheetTitle(title: string): string {
  return `'${title.replace(/'/g, "''")}'`;
}

async function sheetsFetch<T>(
  url: string,
  accessToken: string,
  init: RequestInit = {},
): Promise<T> {
  if (!accessToken) {
    throw new SheetsApiError(
      'Sesi Google belum aktif. Silakan masuk dengan akun Google terlebih dahulu.',
      401,
    );
  }

  const headers = new Headers(init.headers);
  headers.set('Authorization', `Bearer ${accessToken}`);
  if (typeof init.body === 'string' && !headers.has('Content-Type')) {
    headers.set('Content-Type', 'application/json');
  }

  const res = await fetch(url, { ...init, headers });
  if (!res.ok) {
    let errorMessage = `Permintaan ke Google Sheets gagal (HTTP ${res.status}).`;
    try {
      const body = (await res.json()) as {
        error?: { message?: string; status?: string };
      };
      if (body?.error?.message) {
        errorMessage = body.error.message;
      }
    } catch {
      // Ignore JSON parsing failure for non-JSON error responses
    }
    if (res.status === 401) {
      errorMessage =
        'Sesi akses Google telah berakhir. Silakan klik "Sign in with Google" kembali.';
    } else if (res.status === 403) {
      errorMessage =
        'Akun Google ini tidak memiliki izin untuk mengakses spreadsheet tersebut.';
    } else if (res.status === 404) {
      errorMessage =
        'Spreadsheet tidak ditemukan. Periksa kembali ID atau link Google Sheets.';
    }
    throw new SheetsApiError(errorMessage, res.status);
  }

  return (await res.json()) as T;
}

export function buildBackupSheetsData(
  payload: MasterDataExportPayload,
  scopeLabel: string,
  rawCounts?: MasterDataExportPayload['counts'],
): SheetTabPayload[] {
  const counts = rawCounts ?? payload.counts;
  const byRole = counts.usersByRole;

  const usersRows: string[][] = [
    [
      'Role',
      'Username / NIP / NISN',
      'Nama Lengkap',
      'Kelas',
      'Mata Pelajaran',
      'No WA',
      'Sumber Data',
      'Status Password',
      'Total Log Presensi',
      'Total Catatan Guru',
      'Input Manual Wali',
      'Edit Admin',
      'Keterangan',
    ],
    ...payload.userSummaries.map((u) => [
      asCellString(u.role),
      asCellString(u.username),
      asCellString(u.name),
      asCellString(u.className),
      asCellString(u.subject),
      asCellString(u.phone),
      asCellString(u.source),
      u.hasPassword ? 'Aktif (Terenkripsi)' : 'Belum Diatur',
      String(u.totalAttendanceLogs ?? 0),
      String(u.totalTeacherNotes ?? 0),
      String(u.totalManualInputWali ?? 0),
      String(u.totalEditedByAdmin ?? 0),
      asCellString(u.note),
    ]),
  ];

  const studentsRows: string[][] = [
    ['ID', 'NISN', 'Nama Siswa', 'Kelas', 'No WA Orang Tua', 'Kode Barcode'],
    ...payload.students.map((s) => [
      String(s.id),
      asCellString(s.nisn),
      asCellString(s.name),
      asCellString(s.className),
      asCellString(s.phone),
      asCellString(s.barcode),
    ]),
  ];

  const attendanceRows: string[][] = [
    [
      'ID',
      'Tanggal',
      'NISN',
      'Nama Siswa',
      'Kelas',
      'Jam Masuk',
      'Status Masuk',
      'Jam Pulang',
      'Status Pulang',
      'Metode',
      'Status WA',
      'Keterangan',
    ],
    ...payload.attendanceLogs.map((l) => [
      String(l.id),
      asCellString(l.attendanceDate),
      asCellString(l.nisn),
      asCellString(l.studentName),
      asCellString(l.className),
      asCellString(l.jamMasuk),
      asCellString(l.statusMasuk),
      asCellString(l.jamPulang),
      asCellString(l.statusPulang),
      asCellString(l.metode),
      asCellString(l.statusWa),
      asCellString(l.keterangan),
    ]),
  ];

  const scheduleRows: string[][] = [
    ['Kode Hari', 'Hari', 'Jam Masuk', 'Jam Pulang'],
    ...payload.schedules.map((s) => [
      String(s.dayOfWeek),
      asCellString(s.day),
      asCellString(s.masuk),
      asCellString(s.pulang),
    ]),
  ];

  const accountsRows: string[][] = [
    [
      'Role',
      'Username / NIP / NISN',
      'Nama Lengkap',
      'Kelas',
      'Mata Pelajaran',
      'Status Password',
    ],
    ...payload.sikaduAccounts.map((a) => [
      asCellString(a.role),
      asCellString(a.username),
      asCellString(a.name),
      asCellString(a.className),
      asCellString(a.subject),
      a.hasPassword ? 'Aktif (Terenkripsi)' : 'Belum Diatur',
    ]),
  ];

  const notesRows: string[][] = [
    [
      'ID',
      'Tanggal',
      'Kelas',
      'NISN',
      'Nama Siswa',
      'Mata Pelajaran',
      'NIP Guru',
      'Nama Guru',
      'Catatan',
    ],
    ...payload.teacherNotes.map((n) => [
      String(n.id),
      asCellString(n.noteDate),
      asCellString(n.className),
      asCellString(n.nisn),
      asCellString(n.studentName),
      asCellString(n.subject),
      asCellString(n.teacherNip),
      asCellString(n.teacherName),
      asCellString(n.noteText),
    ]),
  ];

  const settingsRows: string[][] = [
    ['Pengaturan / Ringkasan', 'Nilai'],
    ['Aplikasi', asCellString(payload.appName)],
    ['Cakupan Backup', scopeLabel],
    ['Waktu Backup (UTC)', asCellString(payload.exportedAt)],
    [
      'Total User Terdaftar (Semua Role)',
      String(counts.totalAllUsers ?? payload.userSummaries.length),
    ],
    ['Jumlah User Admin', String(byRole?.Admin ?? 0)],
    ['Jumlah User Kepsek', String(byRole?.Kepsek ?? 0)],
    ['Jumlah User Wali Kelas', String(byRole?.Wali ?? 0)],
    ['Jumlah User Guru', String(byRole?.Guru ?? 0)],
    ['Jumlah User Siswa', String(byRole?.Siswa ?? 0)],
    ['Nama Kepala Sekolah', asCellString(payload.settings.principalName) || '-'],
    ['NIP Kepala Sekolah', asCellString(payload.settings.principalNip) || '-'],
    [
      'Logo Sekolah Terupload',
      payload.settings.hasSchoolLogo
        ? 'Ya (gunakan backup JSON untuk menyimpan file gambar logo)'
        : 'Tidak',
    ],
    [
      'PIN Admin Presensi',
      payload.settings.hasAdminPin ? 'Aktif (Terenkripsi)' : 'Belum Diatur',
    ],
    [
      'Token Fonnte WA',
      payload.settings.hasFonnteToken
        ? 'Tersimpan (Disembunyikan)'
        : 'Belum Diatur',
    ],
  ];

  return [
    { title: 'Semua User & Aktivitas', rows: usersRows },
    { title: 'Data Siswa', rows: studentsRows },
    { title: 'Riwayat Presensi', rows: attendanceRows },
    { title: 'Jadwal Jam', rows: scheduleRows },
    { title: 'Akun SIKADU', rows: accountsRows },
    { title: 'Catatan Guru', rows: notesRows },
    { title: 'Pengaturan Sekolah', rows: settingsRows },
  ];
}

function countTotalDataRows(tabs: SheetTabPayload[]): number {
  return tabs.reduce((sum, tab) => sum + Math.max(0, tab.rows.length - 1), 0);
}

interface SpreadsheetMetadataResponse {
  spreadsheetId: string;
  spreadsheetUrl?: string;
  properties?: { title?: string };
  sheets?: Array<{
    properties?: { sheetId?: number; title?: string };
  }>;
}

export async function createBackupSpreadsheet(
  accessToken: string,
  title: string,
  tabs: SheetTabPayload[],
): Promise<SheetSyncResult> {
  const created = await sheetsFetch<SpreadsheetMetadataResponse>(
    SHEETS_API_BASE,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        properties: { title },
        sheets: tabs.map((tab, index) => ({
          properties: {
            title: tab.title,
            index,
            gridProperties: {
              frozenRowCount: 1,
              rowCount: Math.max(100, tab.rows.length + 20),
              columnCount: Math.max(10, tab.rows[0]?.length ?? 10),
            },
          },
        })),
      }),
    },
  );

  const spreadsheetId = created.spreadsheetId;
  const spreadsheetUrl =
    created.spreadsheetUrl ||
    `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`;

  await sheetsFetch(
    `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        valueInputOption: 'RAW',
        data: tabs.map((tab) => ({
          range: `${escapeSheetTitle(tab.title)}!A1`,
          values: tab.rows,
        })),
      }),
    },
  );

  const headerFormatRequests = (created.sheets ?? [])
    .map((s) => s.properties?.sheetId)
    .filter((id): id is number => typeof id === 'number')
    .map((sheetId) => ({
      repeatCell: {
        range: {
          sheetId,
          startRowIndex: 0,
          endRowIndex: 1,
        },
        cell: {
          userEnteredFormat: {
            textFormat: { bold: true },
            backgroundColor: { red: 0.9, green: 0.94, blue: 0.92 },
          },
        },
        fields: 'userEnteredFormat(textFormat,backgroundColor)',
      },
    }));

  if (headerFormatRequests.length > 0) {
    await sheetsFetch(
      `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        body: JSON.stringify({ requests: headerFormatRequests }),
      },
    ).catch(() => {
      // Non-fatal formatting polish error
    });
  }

  return {
    spreadsheetId,
    title: created.properties?.title || title,
    spreadsheetUrl,
    sheetCount: tabs.length,
    totalDataRows: countTotalDataRows(tabs),
    syncedAt: new Date().toISOString(),
  };
}

export async function getSpreadsheetMetadata(
  accessToken: string,
  spreadsheetId: string,
): Promise<{
  spreadsheetId: string;
  title: string;
  spreadsheetUrl: string;
  sheetTitles: string[];
}> {
  const meta = await sheetsFetch<SpreadsheetMetadataResponse>(
    `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}?fields=spreadsheetId,spreadsheetUrl,properties.title,sheets.properties(sheetId,title)`,
    accessToken,
  );

  return {
    spreadsheetId: meta.spreadsheetId || spreadsheetId,
    title: meta.properties?.title || spreadsheetId,
    spreadsheetUrl:
      meta.spreadsheetUrl ||
      `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`,
    sheetTitles: (meta.sheets ?? [])
      .map((s) => s.properties?.title)
      .filter((t): t is string => Boolean(t)),
  };
}

export async function updateBackupSpreadsheet(
  accessToken: string,
  spreadsheetId: string,
  tabs: SheetTabPayload[],
): Promise<SheetSyncResult> {
  const meta = await getSpreadsheetMetadata(accessToken, spreadsheetId);
  const existingTitles = new Map(
    meta.sheetTitles.map((t) => [t.trim().toLowerCase(), t]),
  );

  const missingTabs = tabs.filter(
    (tab) => !existingTitles.has(tab.title.toLowerCase()),
  );

  if (missingTabs.length > 0) {
    await sheetsFetch(
      `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        body: JSON.stringify({
          requests: missingTabs.map((tab) => ({
            addSheet: {
              properties: {
                title: tab.title,
                gridProperties: {
                  frozenRowCount: 1,
                  rowCount: Math.max(100, tab.rows.length + 20),
                  columnCount: Math.max(10, tab.rows[0]?.length ?? 10),
                },
              },
            },
          })),
        }),
      },
    );
    for (const tab of missingTabs) {
      existingTitles.set(tab.title.toLowerCase(), tab.title);
    }
  }

  const targetTitles = tabs.map(
    (tab) => existingTitles.get(tab.title.toLowerCase()) || tab.title,
  );

  await sheetsFetch(
    `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}/values:batchClear`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        ranges: targetTitles.map((t) => escapeSheetTitle(t)),
      }),
    },
  );

  await sheetsFetch(
    `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        valueInputOption: 'RAW',
        data: tabs.map((tab, idx) => ({
          range: `${escapeSheetTitle(targetTitles[idx])}!A1`,
          values: tab.rows,
        })),
      }),
    },
  );

  return {
    spreadsheetId: meta.spreadsheetId,
    title: meta.title,
    spreadsheetUrl: meta.spreadsheetUrl,
    sheetCount: tabs.length,
    totalDataRows: countTotalDataRows(tabs),
    syncedAt: new Date().toISOString(),
  };
}

interface BatchGetResponse {
  valueRanges?: Array<{
    range?: string;
    values?: string[][];
  }>;
}

export async function readBackupSpreadsheet(
  accessToken: string,
  spreadsheetId: string,
): Promise<SheetReadResult> {
  const meta = await getSpreadsheetMetadata(accessToken, spreadsheetId);
  const titleByLower = new Map(
    meta.sheetTitles.map((t) => [t.trim().toLowerCase(), t]),
  );

  const wantedNames = [
    'data siswa',
    'jadwal jam',
    'riwayat presensi',
    'akun sikadu',
    'semua user & aktivitas',
    'catatan guru',
    'pengaturan sekolah',
  ];

  const matchedKeys = wantedNames.filter((key) => titleByLower.has(key));
  if (matchedKeys.length === 0) {
    throw new SheetsApiError(
      `Spreadsheet "${meta.title}" tidak memiliki tab backup aplikasi (seperti "Data Siswa", "Riwayat Presensi", atau "Akun SIKADU").`,
      400,
    );
  }

  const queryParams = new URLSearchParams();
  for (const key of matchedKeys) {
    queryParams.append('ranges', escapeSheetTitle(titleByLower.get(key)!));
  }
  queryParams.set('valueRenderOption', 'FORMATTED_VALUE');

  const batchData = await sheetsFetch<BatchGetResponse>(
    `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}/values:batchGet?${queryParams.toString()}`,
    accessToken,
  );

  const byName = new Map<string, string[][]>();
  matchedKeys.forEach((key, idx) => {
    byName.set(key, batchData.valueRanges?.[idx]?.values ?? []);
  });

  const payload: Omit<MasterImportPayload, 'mode'> = {};

  const studentsData = byName.get('data siswa');
  if (studentsData && studentsData.length > 1) {
    const h = studentsData[0].map(normalizeHeader);
    const iNisn = findColumnIndex(h, ['nisn']);
    const iName = findColumnIndex(h, ['nama siswa', 'nama']);
    const iClass = findColumnIndex(h, ['kelas']);
    const iPhone = findColumnIndex(h, ['no wa orang tua', 'no wa', 'no hp']);
    const iBarcode = findColumnIndex(h, ['kode barcode', 'barcode']);
    if (iNisn >= 0 && iName >= 0) {
      payload.students = studentsData
        .slice(1)
        .map((row) => ({
          nisn: asCellString(row[iNisn]),
          name: asCellString(row[iName]),
          className: iClass >= 0 ? asCellString(row[iClass]) : '',
          phone: iPhone >= 0 ? asCellString(row[iPhone]) : '',
          barcode: iBarcode >= 0 ? asCellString(row[iBarcode]) : '',
        }))
        .filter((s) => s.nisn && s.name);
    }
  }

  const scheduleData = byName.get('jadwal jam');
  if (scheduleData && scheduleData.length > 1) {
    const h = scheduleData[0].map(normalizeHeader);
    const iCode = findColumnIndex(h, ['kode hari', 'day of week']);
    const iDay = findColumnIndex(h, ['hari']);
    const iMasuk = findColumnIndex(h, ['jam masuk', 'masuk']);
    const iPulang = findColumnIndex(h, ['jam pulang', 'pulang']);
    if (iCode >= 0 && iMasuk >= 0 && iPulang >= 0) {
      payload.schedules = scheduleData
        .slice(1)
        .map((row) => ({
          dayOfWeek: Number(asCellString(row[iCode])),
          day: iDay >= 0 ? asCellString(row[iDay]) : '',
          masuk: asCellString(row[iMasuk]),
          pulang: asCellString(row[iPulang]),
        }))
        .filter(
          (s) =>
            Number.isInteger(s.dayOfWeek) &&
            s.dayOfWeek >= 1 &&
            s.dayOfWeek <= 6 &&
            s.masuk &&
            s.pulang,
        );
    }
  }

  const attData = byName.get('riwayat presensi');
  if (attData && attData.length > 1) {
    const h = attData[0].map(normalizeHeader);
    const iDate = findColumnIndex(h, ['tanggal']);
    const iNisn = findColumnIndex(h, ['nisn']);
    const iName = findColumnIndex(h, ['nama siswa', 'nama']);
    const iClass = findColumnIndex(h, ['kelas']);
    const iJm = findColumnIndex(h, ['jam masuk']);
    const iSm = findColumnIndex(h, ['status masuk']);
    const iJp = findColumnIndex(h, ['jam pulang']);
    const iSp = findColumnIndex(h, ['status pulang']);
    const iMetode = findColumnIndex(h, ['metode']);
    const iWa = findColumnIndex(h, ['status wa']);
    const iKet = findColumnIndex(h, ['keterangan']);
    if (iDate >= 0 && iNisn >= 0) {
      payload.attendanceLogs = attData
        .slice(1)
        .map((row) => ({
          attendanceDate: asCellString(row[iDate]),
          nisn: asCellString(row[iNisn]),
          studentName: iName >= 0 ? asCellString(row[iName]) : '',
          className: iClass >= 0 ? asCellString(row[iClass]) : '',
          jamMasuk: iJm >= 0 ? asCellString(row[iJm]) || '-' : '-',
          statusMasuk:
            iSm >= 0 ? asCellString(row[iSm]) || 'HADIR MASUK' : 'HADIR MASUK',
          jamPulang: iJp >= 0 ? asCellString(row[iJp]) || '-' : '-',
          statusPulang:
            iSp >= 0 ? asCellString(row[iSp]) || 'BELUM PULANG' : 'BELUM PULANG',
          metode:
            iMetode >= 0
              ? asCellString(row[iMetode]) || 'Restore Google Sheets'
              : 'Restore Google Sheets',
          statusWa: iWa >= 0 ? asCellString(row[iWa]) || '-' : '-',
          keterangan: iKet >= 0 ? asCellString(row[iKet]) : '',
        }))
        .filter((l) => l.attendanceDate && l.nisn);
    }
  }

  const accData =
    byName.get('akun sikadu') ?? byName.get('semua user & aktivitas');
  if (accData && accData.length > 1) {
    const h = accData[0].map(normalizeHeader);
    const iRole = findColumnIndex(h, ['role']);
    const iUser = findColumnIndex(h, ['username / nip / nisn', 'username']);
    const iName = findColumnIndex(h, ['nama lengkap', 'nama']);
    const iClass = findColumnIndex(h, ['kelas']);
    const iMapel = findColumnIndex(h, ['mata pelajaran', 'mapel']);
    const iSource = findColumnIndex(h, ['sumber data']);
    if (iRole >= 0 && iUser >= 0 && iName >= 0) {
      payload.sikaduAccounts = accData
        .slice(1)
        .map((row) => {
          const source = iSource >= 0 ? asCellString(row[iSource]) : 'SIKADU';
          if (source && source.toLowerCase() === 'presensi') return null;
          const role = asCellString(row[iRole]) as SikaduRole;
          const username = asCellString(row[iUser]);
          const name = asCellString(row[iName]);
          if (!VALID_ROLES.includes(role) || !username || !name) return null;
          return {
            role,
            username,
            name,
            className: iClass >= 0 ? asCellString(row[iClass]) : '',
            subject: iMapel >= 0 ? asCellString(row[iMapel]) : '',
          };
        })
        .filter((a): a is NonNullable<typeof a> => a !== null);
    }
  }

  const notesData = byName.get('catatan guru');
  if (notesData && notesData.length > 1) {
    const h = notesData[0].map(normalizeHeader);
    const iDate = findColumnIndex(h, ['tanggal']);
    const iClass = findColumnIndex(h, ['kelas']);
    const iNisn = findColumnIndex(h, ['nisn']);
    const iMapel = findColumnIndex(h, ['mata pelajaran', 'mapel']);
    const iNip = findColumnIndex(h, ['nip guru', 'nip']);
    const iNote = findColumnIndex(h, ['catatan']);
    if (iDate >= 0 && iNisn >= 0 && iNote >= 0) {
      payload.teacherNotes = notesData
        .slice(1)
        .map((row) => ({
          noteDate: asCellString(row[iDate]),
          className: iClass >= 0 ? asCellString(row[iClass]) : '',
          nisn: asCellString(row[iNisn]),
          subject: iMapel >= 0 ? asCellString(row[iMapel]) || 'Umum' : 'Umum',
          teacherNip: iNip >= 0 ? asCellString(row[iNip]) : '',
          noteText: asCellString(row[iNote]),
        }))
        .filter((n) => n.noteDate && n.nisn && n.noteText);
    }
  }

  const settingsData = byName.get('pengaturan sekolah');
  if (settingsData && settingsData.length > 1) {
    let principalName = '';
    let principalNip = '';
    for (const row of settingsData.slice(1)) {
      const key = normalizeHeader(row[0]);
      const val = asCellString(row[1]);
      if (key === 'nama kepala sekolah' && val !== '-') principalName = val;
      if (key === 'nip kepala sekolah' && val !== '-') principalNip = val;
    }
    if (principalName || principalNip) {
      payload.settings = {
        principalName: principalName || undefined,
        principalNip: principalNip || undefined,
      };
    }
  }

  return {
    spreadsheetId: meta.spreadsheetId,
    title: meta.title,
    spreadsheetUrl: meta.spreadsheetUrl,
    matchedTabs: matchedKeys.map((k) => titleByLower.get(k)!),
    payload,
  };
}
