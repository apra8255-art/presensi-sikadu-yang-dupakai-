import type {
  AdminAuthStatus,
  AdminSettingsResponse,
  AttendanceMonitoringResponse,
  AttendanceTotalsResponse,
  ImportStudentsResult,
  MasterAdminOverview,
  MasterDataExportPayload,
  MasterImportPayload,
  MasterImportResult,
  ScanAttendanceResponse,
  ScheduleDay,
  Student,
} from '../types.ts';

export const COOKIE_AUTH_TOKEN = '__cookie__';

export class UnauthorizedError extends Error {
  constructor(message = 'Sesi admin berakhir.') {
    super(message);
    this.name = 'UnauthorizedError';
  }
}

async function requestJson<T>(
  url: string,
  options: RequestInit = {},
  token?: string,
): Promise<T> {
  const headers = new Headers(options.headers);
  headers.set('X-Requested-With', 'XMLHttpRequest');
  if (token && token !== COOKIE_AUTH_TOKEN) {
    headers.set('Authorization', `Bearer ${token}`);
  }
  if (typeof options.body === 'string' && !headers.has('Content-Type')) {
    headers.set('Content-Type', 'application/json');
  }

  const res = await fetch(url, { ...options, headers, credentials: 'same-origin' });
  const data = (await res.json().catch(() => ({}))) as T & { message?: string };

  if (res.status === 401 && token) {
    throw new UnauthorizedError(data.message || 'Sesi admin kedaluwarsa.');
  }

  return data;
}

export const api = {
  getPublicLogo: () =>
    requestJson<{ success: boolean; logoData: string | null }>('/api/public/logo'),

  scanAttendance: (studentId: string, method: string) =>
    requestJson<ScanAttendanceResponse>('/api/attendance/scan', {
      method: 'POST',
      body: JSON.stringify({ studentId, method }),
    }),

  getAuthStatus: () => requestJson<AdminAuthStatus>('/api/admin/auth-status'),

  checkAdminSession: () =>
    requestJson<{ success: boolean; authenticated?: boolean }>('/api/admin/me'),

  logoutAdmin: () =>
    requestJson<{ success: boolean }>('/api/admin/logout', { method: 'POST' }),

  setupAdminPin: (pin: string) =>
    requestJson<{ success: boolean; token?: string; message?: string }>('/api/admin/setup-pin', {
      method: 'POST',
      body: JSON.stringify({ pin }),
    }),

  loginAdmin: (pin: string) =>
    requestJson<{ success: boolean; token?: string; needsSetup?: boolean; message?: string }>(
      '/api/admin/login',
      {
        method: 'POST',
        body: JSON.stringify({ pin }),
      },
    ),

  getAdminSettings: (token: string) =>
    requestJson<AdminSettingsResponse>('/api/admin/settings', {}, token),

  updateAdminSettings: (token: string, schedule: ScheduleDay[], newPin: string) =>
    requestJson<{ success: boolean; message: string }>(
      '/api/admin/settings',
      {
        method: 'PUT',
        body: JSON.stringify({ schedule, newPin }),
      },
      token,
    ),

  saveFonnteToken: (token: string, fonnteToken: string) =>
    requestJson<{
      success: boolean;
      hasSavedToken?: boolean;
      maskedToken?: string;
      message: string;
    }>(
      '/api/admin/fonnte',
      {
        method: 'PUT',
        body: JSON.stringify({ token: fonnteToken }),
      },
      token,
    ),

  savePrincipalInfo: (token: string, payload: { name: string; nip: string }) =>
    requestJson<{
      success: boolean;
      principalName?: string;
      principalNip?: string;
      message: string;
    }>(
      '/api/admin/principal',
      {
        method: 'PUT',
        body: JSON.stringify(payload),
      },
      token,
    ),

  saveSchoolLogo: (token: string, logoDataUrl: string | null) =>
    requestJson<{ success: boolean; logoData?: string | null; message: string }>(
      '/api/admin/logo',
      {
        method: 'PUT',
        body: JSON.stringify({ logoDataUrl }),
      },
      token,
    ),

  getStudents: (token: string) =>
    requestJson<{ success: boolean; students: Student[]; message?: string }>(
      '/api/admin/students',
      {},
      token,
    ),

  createStudent: (
    token: string,
    payload: { nisn: string; name: string; className: string; phone: string; barcode: string },
  ) =>
    requestJson<{ success: boolean; message: string; student?: Student }>(
      '/api/admin/students',
      {
        method: 'POST',
        body: JSON.stringify(payload),
      },
      token,
    ),

  updateStudent: (
    token: string,
    id: number,
    payload: { nisn: string; name: string; className: string; phone: string; barcode: string },
  ) =>
    requestJson<{ success: boolean; message: string }>(
      `/api/admin/students/${id}`,
      {
        method: 'PUT',
        body: JSON.stringify(payload),
      },
      token,
    ),

  deleteStudent: (token: string, id: number) =>
    requestJson<{ success: boolean; message: string }>(
      `/api/admin/students/${id}`,
      {
        method: 'DELETE',
      },
      token,
    ),

  deleteStudentsBatch: (token: string, ids: number[]) =>
    requestJson<{ success: boolean; deletedCount: number; message: string }>(
      '/api/admin/students/delete-batch',
      {
        method: 'POST',
        body: JSON.stringify({ ids }),
      },
      token,
    ),

  importStudentsBatch: (
    token: string,
    students: Array<{ nisn: string; name: string; className: string; phone: string; barcode: string }>,
  ) =>
    requestJson<ImportStudentsResult>(
      '/api/admin/students/import',
      {
        method: 'POST',
        body: JSON.stringify({ students }),
      },
      token,
    ),

  getAttendanceMonitoring: (token: string, isoDate: string) =>
    requestJson<AttendanceMonitoringResponse>(
      `/api/admin/monitoring?date=${encodeURIComponent(isoDate)}`,
      {},
      token,
    ),

  getAttendanceTotals: (token: string, startDate?: string, endDate?: string) => {
    const params = new URLSearchParams();
    if (startDate) params.set('startDate', startDate);
    if (endDate) params.set('endDate', endDate);
    const qs = params.toString();
    return requestJson<AttendanceTotalsResponse>(
      `/api/admin/monitoring/totals${qs ? `?${qs}` : ''}`,
      {},
      token,
    );
  },

  editAttendanceManual: (
    token: string,
    payload: { date: string; nisn: string; statusMode: string; keterangan: string },
  ) =>
    requestJson<{ success: boolean; message: string }>(
      '/api/admin/monitoring/edit',
      {
        method: 'POST',
        body: JSON.stringify(payload),
      },
      token,
    ),

  getMasterAdminOverview: (token: string) =>
    requestJson<{ success: boolean; message?: string } & MasterAdminOverview>(
      '/api/admin/master-overview',
      {},
      token,
    ),

  resetPresensiAdminPin: (token: string, newPin: string) =>
    requestJson<{ success: boolean; message: string }>(
      '/api/admin/master/presensi-pin',
      {
        method: 'PUT',
        body: JSON.stringify({ newPin }),
      },
      token,
    ),

  resetSikaduAdminPassword: (
    token: string,
    payload: { username: string; nama?: string; newPassword: string },
  ) =>
    requestJson<{ success: boolean; message: string }>(
      '/api/admin/master/sikadu-admin',
      {
        method: 'PUT',
        body: JSON.stringify(payload),
      },
      token,
    ),

  getMasterSikaduSession: (token: string) =>
    requestJson<{ success: boolean; token?: string; message?: string }>(
      '/api/admin/master/sikadu-session',
      {
        method: 'POST',
      },
      token,
    ),

  exportMasterData: (token: string) =>
    requestJson<{ success: boolean; message?: string } & MasterDataExportPayload>(
      '/api/admin/master/export',
      {},
      token,
    ),

  importMasterData: (token: string, payload: MasterImportPayload) =>
    requestJson<MasterImportResult>(
      '/api/admin/master/import',
      {
        method: 'POST',
        body: JSON.stringify(payload),
      },
      token,
    ),

  getServerAutoBackup: (token: string) =>
    requestJson<{
      success: boolean;
      config: {
        enabled: boolean;
        intervalMinutes: number;
        runOnEnable: boolean;
        lastRunIso: string | null;
        lastStatusText: string;
        lastIsError: boolean;
      };
      running: boolean;
      nextRunIso: string | null;
      maxSnapshots: number;
      snapshots: Array<{
        filename: string;
        createdAtIso: string;
        sizeBytes: number;
        studentsCount: number;
        attendanceLogsCount: number;
        sikaduAccountsCount: number;
        teacherNotesCount: number;
      }>;
      message?: string;
    }>('/api/admin/master/auto-backup', {}, token),

  updateServerAutoBackup: (
    token: string,
    payload: { enabled?: boolean; intervalMinutes?: number; runOnEnable?: boolean },
  ) =>
    requestJson<{
      success: boolean;
      config: {
        enabled: boolean;
        intervalMinutes: number;
        runOnEnable: boolean;
        lastRunIso: string | null;
        lastStatusText: string;
        lastIsError: boolean;
      };
      running: boolean;
      nextRunIso: string | null;
      maxSnapshots: number;
      snapshots: Array<{
        filename: string;
        createdAtIso: string;
        sizeBytes: number;
        studentsCount: number;
        attendanceLogsCount: number;
        sikaduAccountsCount: number;
        teacherNotesCount: number;
      }>;
      message?: string;
    }>(
      '/api/admin/master/auto-backup',
      {
        method: 'PUT',
        body: JSON.stringify(payload),
      },
      token,
    ),

  runServerAutoBackupNow: (token: string) =>
    requestJson<{
      success: boolean;
      config: {
        enabled: boolean;
        intervalMinutes: number;
        runOnEnable: boolean;
        lastRunIso: string | null;
        lastStatusText: string;
        lastIsError: boolean;
      };
      running: boolean;
      nextRunIso: string | null;
      maxSnapshots: number;
      snapshots: Array<{
        filename: string;
        createdAtIso: string;
        sizeBytes: number;
        studentsCount: number;
        attendanceLogsCount: number;
        sikaduAccountsCount: number;
        teacherNotesCount: number;
      }>;
      message?: string;
    }>(
      '/api/admin/master/auto-backup/run',
      {
        method: 'POST',
      },
      token,
    ),

  downloadServerAutoBackupFile: async (token: string, filename: string): Promise<Blob> => {
    const headers: Record<string, string> = {
      'X-Requested-With': 'XMLHttpRequest',
    };
    if (token && token !== COOKIE_AUTH_TOKEN) {
      headers.Authorization = `Bearer ${token}`;
    }
    const res = await fetch(
      `/api/admin/master/auto-backup/files/${encodeURIComponent(filename)}`,
      {
        headers,
        credentials: 'same-origin',
      },
    );
    if (res.status === 401) {
      throw new UnauthorizedError('Sesi admin kedaluwarsa.');
    }
    if (!res.ok) {
      throw new Error('Gagal mengunduh file backup server.');
    }
    return res.blob();
  },

  deleteServerAutoBackupFile: (token: string, filename: string) =>
    requestJson<{ success: boolean; message?: string }>(
      `/api/admin/master/auto-backup/files/${encodeURIComponent(filename)}`,
      {
        method: 'DELETE',
      },
      token,
    ),
};
