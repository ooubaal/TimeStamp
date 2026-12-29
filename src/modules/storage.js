/**
 * Storage, JSON backup, GitHub Gist sync, and Cloud API config helpers.
 * Preserves 100% compatibility with v1 LocalStorage (`TimeStampDB`) & `TimeStampGistConfig`.
 */

export const DEFAULT_RULES = {
  morningWorkStart: '08:30',
  afternoonWorkEnd: '16:30',
  lateAllowanceMinutes: 0,
  halfDayLateMinutes: 240,
  earlyCheckoutAllowanceMinutes: 0,
  morningLeaveStart: '10:30',
  morningLeaveEnd: '13:00',
  afternoonLeaveStart: '12:00',
  afternoonLeaveEnd: '13:00',
  otWeekdayStart: '19:30',
  otHolidayHours: 8,
};

export const DEFAULT_HOLIDAYS_2026 = [
  { date: '2026-01-01', name: 'วันขึ้นปีใหม่' },
  { date: '2026-03-03', name: 'วันมาฆบูชา' },
  { date: '2026-04-06', name: 'วันจักรี' },
  { date: '2026-04-13', name: 'วันสงกรานต์' },
  { date: '2026-04-14', name: 'วันสงกรานต์' },
  { date: '2026-04-15', name: 'วันสงกรานต์' },
  { date: '2026-05-01', name: 'วันแรงงานแห่งชาติ' },
  { date: '2026-05-04', name: 'วันฉัตรมงคล' },
  { date: '2026-05-11', name: 'วันพืชมงคล' },
  { date: '2026-05-31', name: 'วันวิสาขบูชา' },
  { date: '2026-06-03', name: 'วันเฉลิมพระชนมพรรษาสมเด็จพระนางเจ้าฯ พระบรมราชินี' },
  { date: '2026-07-28', name: 'วันเฉลิมพระชนมพรรษาพระบาทสมเด็จพระเจ้าอยู่หัว' },
  { date: '2026-07-29', name: 'วันอาสาฬหบูชา' },
  { date: '2026-07-30', name: 'วันเข้าพรรษา' },
  { date: '2026-08-12', name: 'วันแม่แห่งชาติ' },
  { date: '2026-10-13', name: 'วันนวมินทรมหาราช' },
  { date: '2026-10-23', name: 'วันปิยมหาราช' },
  { date: '2026-12-05', name: 'วันคล้ายวันพระบรมราชสมภพ ร.9 / วันพ่อแห่งชาติ' },
  { date: '2026-12-10', name: 'วันรัฐธรรมนูญ' },
  { date: '2026-12-31', name: 'วันสิ้นปี' },
];

const DB_KEY = 'TimeStampDB';
const GIST_CONFIG_KEY = 'TimeStampGistConfig';
const CLOUD_CONFIG_KEY = 'TimeStampCloudConfig';

export function createEmptyDB() {
  return {
    rules: { ...DEFAULT_RULES },
    holidays: [...DEFAULT_HOLIDAYS_2026],
    employees: [],
    importedFiles: [],
    fileDates: {},
    leaveSheetUrl: '',
    leaveRecords: [],
    version: '2.0.0',
    updatedAt: new Date().toISOString(),
  };
}

export function normalizeDB(raw) {
  const empty = createEmptyDB();
  if (!raw || typeof raw !== 'object') return empty;
  return {
    rules: { ...empty.rules, ...(raw.rules || {}) },
    holidays: Array.isArray(raw.holidays) ? raw.holidays : empty.holidays,
    employees: Array.isArray(raw.employees) ? raw.employees : empty.employees,
    importedFiles: Array.isArray(raw.importedFiles) ? raw.importedFiles : empty.importedFiles,
    fileDates: raw.fileDates && typeof raw.fileDates === 'object' ? raw.fileDates : empty.fileDates,
    leaveSheetUrl: typeof raw.leaveSheetUrl === 'string' ? raw.leaveSheetUrl : empty.leaveSheetUrl,
    leaveRecords: Array.isArray(raw.leaveRecords) ? raw.leaveRecords : empty.leaveRecords,
    version: raw.version || empty.version,
    updatedAt: raw.updatedAt || empty.updatedAt,
  };
}

export function loadDB() {
  const raw = localStorage.getItem(DB_KEY);
  if (raw) {
    try {
      return normalizeDB(JSON.parse(raw));
    } catch (err) {
      console.error('Failed to parse TimeStampDB from localStorage', err);
    }
  }
  return createEmptyDB();
}

export function saveDB(db) {
  db.updatedAt = new Date().toISOString();
  localStorage.setItem(DB_KEY, JSON.stringify(db));
}

export function exportDBJson(db) {
  db.updatedAt = new Date().toISOString();
  const content = JSON.stringify(db, null, 2);
  const blob = new Blob([content], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'TimeStampDB.json';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export function importDBJson(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        resolve(normalizeDB(JSON.parse(e.target?.result)));
      } catch {
        reject(new Error('ไม่สามารถอ่านไฟล์ JSON ได้ กรุณาตรวจสอบรูปแบบไฟล์'));
      }
    };
    reader.onerror = () => reject(new Error('ไม่สามารถเปิดอ่านไฟล์ได้'));
    reader.readAsText(file);
  });
}

/* ---------- Legacy GitHub Gist Sync (Preserved 100%) ---------- */

export function loadGistConfig() {
  const raw = localStorage.getItem(GIST_CONFIG_KEY);
  if (raw) {
    try {
      return JSON.parse(raw);
    } catch (err) {
      console.error('Failed to parse Gist config', err);
    }
  }
  return null;
}

export function saveGistConfig(cfg) {
  localStorage.setItem(GIST_CONFIG_KEY, JSON.stringify(cfg));
}

export function clearGistConfig() {
  localStorage.removeItem(GIST_CONFIG_KEY);
}

export async function pullFromGist(cfg) {
  const resp = await fetch(`https://api.github.com/gists/${cfg.gistId}`, {
    headers: {
      Authorization: `token ${cfg.githubToken}`,
      Accept: 'application/vnd.github.v3+json',
    },
  });
  if (!resp.ok) {
    throw new Error(`Failed to fetch Gist: ${resp.statusText} (${resp.status})`);
  }
  const data = await resp.json();
  const jsonFile = Object.keys(data.files).find((name) => name.endsWith('.json'));
  if (!jsonFile) {
    throw new Error('ไม่พบไฟล์ฐานข้อมูล .json ใน Gist ที่ระบุ');
  }
  return JSON.parse(data.files[jsonFile].content);
}

export async function pushToGist(cfg, db) {
  const resp = await fetch(`https://api.github.com/gists/${cfg.gistId}`, {
    method: 'PATCH',
    headers: {
      Authorization: `token ${cfg.githubToken}`,
      Accept: 'application/vnd.github.v3+json',
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      description: 'TimeStamp Analysis DB Configuration (Sync)',
      files: {
        'TimeStampDB.json': {
          content: JSON.stringify(db, null, 2),
        },
      },
    }),
  });
  if (!resp.ok) {
    throw new Error(`Failed to update Gist: ${resp.statusText} (${resp.status})`);
  }
}

/* ---------- New v2 Google Apps Script Cloud Config ---------- */

export const DEFAULT_CLOUD_WEBAPP_URL =
  'https://script.google.com/macros/s/AKfycbzmJj-4pCuJy4lvPWCeyPS91raHyncEkWYs1qOaqZosCOYFCF3r-W7gyEOGS93TtH4a/exec';

export function loadCloudConfig() {
  const raw = localStorage.getItem(CLOUD_CONFIG_KEY);
  if (raw) {
    try {
      const parsed = JSON.parse(raw);
      return {
        webAppUrl: parsed.webAppUrl || DEFAULT_CLOUD_WEBAPP_URL,
        adminPasscode: parsed.adminPasscode || '',
      };
    } catch (err) {
      console.error('Failed to parse Cloud config', err);
    }
  }
  return { webAppUrl: DEFAULT_CLOUD_WEBAPP_URL, adminPasscode: '' };
}

export function saveCloudConfig(cfg) {
  localStorage.setItem(
    CLOUD_CONFIG_KEY,
    JSON.stringify({
      webAppUrl: (cfg.webAppUrl || '').trim(),
      adminPasscode: cfg.adminPasscode || '',
    })
  );
}

export function clearCloudConfig() {
  localStorage.removeItem(CLOUD_CONFIG_KEY);
}
