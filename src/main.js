import './styles/main.css';

import {
  DEFAULT_HOLIDAYS_2026,
  loadDB,
  saveDB,
  normalizeDB,
  exportDBJson,
  importDBJson,
  loadGistConfig,
  saveGistConfig,
  clearGistConfig,
  pullFromGist,
  pushToGist,
  loadCloudConfig,
  saveCloudConfig,
  clearCloudConfig,
} from './modules/storage.js';
import { parseExcelFile, previewExcelRows, mergeEmployees } from './modules/excelParser.js';
import {
  parseCsv,
  parseLeaveRecordsFromCsv,
  expandLeaveDays,
  formatThaiDate,
} from './modules/leaveCsvParser.js';
import { analyzeEmployeeAttendance } from './modules/attendanceEngine.js';
import { exportSummaryCsv, printA4Reports } from './modules/exportPrint.js';
import { TimeStampApiClient } from './modules/apiClient.js';
import { createPhase3Manager } from './modules/phase3Manager.js';
import { createPhase4Manager } from './modules/phase4Manager.js';

let db = loadDB();
let currentEmployees = [];
let analyzedEmployees = [];
let gistConfig = loadGistConfig();
let cloudConfig = loadCloudConfig();
let apiClient = new TimeStampApiClient(cloudConfig);
let isReadOnlyMode = false;
let isAdminVerified = false;
let phase3Manager = null;
let phase4Manager = null;

const sortState = { column: null, direction: 'asc' };

// DOM References (v1 — 100% preserved)
const statusDot = document.querySelector('.status-dot');
const statusText = document.querySelector('.status-text');
const btnImportDb = document.getElementById('btn-import-db');
const btnExportDb = document.getElementById('btn-export-db');
const dbFileInput = document.getElementById('db-file-input');
const btnToggleGist = document.getElementById('btn-toggle-gist');
const gistConfigPanel = document.getElementById('gist-config-panel');
const gistGithubToken = document.getElementById('gist-github-token');
const gistIdInput = document.getElementById('gist-id');
const btnSaveGistConfig = document.getElementById('btn-save-gist-config');
const btnPullGist = document.getElementById('btn-pull-gist');
const btnPushGist = document.getElementById('btn-push-gist');
const btnClearGistConfig = document.getElementById('btn-clear-gist-config');

const dropzone = document.getElementById('dropzone');
const excelFileInput = document.getElementById('excel-file-input');
const fileInfo = document.getElementById('file-info');
const fileNameSpan = fileInfo.querySelector('.file-name');
const fileListContainer = document.getElementById('file-list-container');
const btnClearFile = document.getElementById('btn-clear-file');
const btnAddMoreFiles = document.getElementById('btn-add-more-files');
const statStaffCount = document.getElementById('stat-staff-count');
const statDaysCount = document.getElementById('stat-days-count');
const statsOverview = document.getElementById('stats-overview');

const rulesForm = document.getElementById('rules-form');
const morningWorkStart = document.getElementById('morningWorkStart');
const afternoonWorkEnd = document.getElementById('afternoonWorkEnd');
const lateAllowanceMinutes = document.getElementById('lateAllowanceMinutes');
const earlyCheckoutAllowanceMinutes = document.getElementById('earlyCheckoutAllowanceMinutes');
const halfDayLateMinutes = document.getElementById('halfDayLateMinutes');
const morningLeaveStart = document.getElementById('morningLeaveStart');
const morningLeaveEnd = document.getElementById('morningLeaveEnd');
const afternoonLeaveStart = document.getElementById('afternoonLeaveStart');
const afternoonLeaveEnd = document.getElementById('afternoonLeaveEnd');
const otWeekdayStart = document.getElementById('otWeekdayStart');
const otHolidayHours = document.getElementById('otHolidayHours');

const holidayDateInput = document.getElementById('holiday-date');
const holidayNameInput = document.getElementById('holiday-name');
const btnAddHoliday = document.getElementById('btn-add-holiday');
const btnLoadDefaultHolidays = document.getElementById('btn-load-default-holidays');
const holidayListBody = document.getElementById('holiday-list-body');

const filterStartDate = document.getElementById('filter-start-date');
const filterEndDate = document.getElementById('filter-end-date');
const searchStaffInput = document.getElementById('search-staff');
const btnExportExcel = document.getElementById('btn-export-excel');
const btnPrintReports = document.getElementById('btn-print-reports');
const filterMode = document.getElementById('filter-mode');
const filterMonth = document.getElementById('filter-month');
const filterYear = document.getElementById('filter-year');
const filterDepartment = document.getElementById('filter-department');
const printContainer = document.getElementById('print-container');
const printShowStatus = document.getElementById('print-show-status');
const printShowVerification = document.getElementById('print-show-verification');
const selectAllPrint = document.getElementById('select-all-print');

const leaveSheetUrlInput = document.getElementById('leave-sheet-url');
const btnSyncLeave = document.getElementById('btn-sync-leave');
const btnClearLeave = document.getElementById('btn-clear-leave');
const summaryTableBody = document.getElementById('summary-table-body');
const detailModal = document.getElementById('detail-modal');
const modalTitle = document.getElementById('modal-title');
const detailTableBody = document.getElementById('detail-table-body');
const btnCloseModal = document.getElementById('btn-close-modal');

// DOM References (v2 Cloud DB & Tabs)
const modeBadge = document.getElementById('mode-badge');
const btnToggleCloud = document.getElementById('btn-toggle-cloud');
const cloudConfigPanel = document.getElementById('cloud-config-panel');
const cloudConnectionBadge = document.getElementById('cloud-connection-badge');
const cloudWebAppUrlInput = document.getElementById('cloud-webapp-url');
const cloudAdminPasscodeInput = document.getElementById('cloud-admin-passcode');
const btnSaveCloudConfig = document.getElementById('btn-save-cloud-config');
const btnPullCloud = document.getElementById('btn-pull-cloud');
const btnCopyShareLink = document.getElementById('btn-copy-share-link');
const btnClearCloudConfig = document.getElementById('btn-clear-cloud-config');
const cloudStatusMessage = document.getElementById('cloud-status-message');

const cloudFiscalYearSelect = document.getElementById('cloud-fiscal-year');
const btnRefreshCloudSummary = document.getElementById('btn-refresh-cloud-summary');
const cloudUpcomingAlert = document.getElementById('cloud-upcoming-alert');
const cloudUpcomingList = document.getElementById('cloud-upcoming-list');
const cloudSummaryTbody = document.getElementById('cloud-summary-tbody');

/* ============================================================================
 * STATUS, MODE & TABS
 * ==========================================================================*/

function setSyncStatus(isOnline, message) {
  if (!statusDot || !statusText) return;
  statusDot.className = isOnline ? 'status-dot online' : 'status-dot offline';
  statusText.textContent = message;
}

function updateModeBadge() {
  if (!modeBadge) return;
  if (isReadOnlyMode) {
    document.body.classList.add('readonly-mode');
    modeBadge.className = 'mode-badge mode-readonly';
    modeBadge.textContent = '👀 โหมดดูอย่างเดียว (Read-Only)';
  } else if (isAdminVerified) {
    document.body.classList.remove('readonly-mode');
    modeBadge.className = 'mode-badge mode-admin';
    modeBadge.textContent = '🔐 Admin (เชื่อมต่อ Cloud)';
  } else {
    document.body.classList.remove('readonly-mode');
    modeBadge.className = 'mode-badge mode-local';
    modeBadge.textContent = '🖥️ Local / Admin';
  }
}

function switchTab(tabId) {
  document.querySelectorAll('.v2-tab-pane').forEach((pane) => {
    pane.style.display = pane.id === tabId ? 'block' : 'none';
  });
  document.querySelectorAll('.v2-tab-btn').forEach((btn) => {
    btn.classList.toggle('active', btn.getAttribute('data-tab') === tabId);
  });
}

function persistLocalAndGist() {
  saveDB(db);
  if (gistConfig) {
    handlePushGist(true);
  }
}

/* ============================================================================
 * v2 GOOGLE SHEETS CLOUD CONNECTION & PUBLIC SUMMARY
 * ==========================================================================*/

function getCurrentFiscalYear() {
  const now = new Date();
  return now.getMonth() + 1 >= 10 ? now.getFullYear() + 1 : now.getFullYear();
}

function initCloudFromQueryParams() {
  const params = new URLSearchParams(window.location.search);
  const queryApi = params.get('api');
  const queryMode = params.get('mode');

  if (queryApi) {
    cloudConfig = {
      webAppUrl: queryApi.trim(),
      adminPasscode: queryMode === 'readonly' ? '' : (cloudConfig.adminPasscode || ''),
    };
    apiClient = new TimeStampApiClient(cloudConfig);
  }

  if (queryMode === 'readonly') {
    isReadOnlyMode = true;
    isAdminVerified = false;
    updateModeBadge();
    switchTab('tab-cloud-summary');
  }

  if (cloudWebAppUrlInput && cloudConfig.webAppUrl) {
    cloudWebAppUrlInput.value = cloudConfig.webAppUrl;
  }
  if (cloudAdminPasscodeInput && cloudConfig.adminPasscode && !isReadOnlyMode) {
    cloudAdminPasscodeInput.value = cloudConfig.adminPasscode;
  }

  if (cloudFiscalYearSelect) {
    const curFY = String(getCurrentFiscalYear());
    if (Array.from(cloudFiscalYearSelect.options).some((o) => o.value === curFY)) {
      cloudFiscalYearSelect.value = curFY;
    }
  }
}

function setCloudStatus(text, isError = false) {
  if (cloudStatusMessage) {
    cloudStatusMessage.textContent = text;
    cloudStatusMessage.style.color = isError ? '#f87171' : '#34d399';
  }
}

function setCloudBadge(connected, label) {
  if (!cloudConnectionBadge) return;
  cloudConnectionBadge.textContent = label;
  cloudConnectionBadge.className = connected ? 'badge badge-success' : 'badge badge-secondary';
}

async function handleSaveAndConnectCloud() {
  const url = (cloudWebAppUrlInput.value || '').trim();
  const passcode = cloudAdminPasscodeInput.value || '';

  if (!url) {
    setCloudStatus('กรุณากรอก Google Apps Script Web App URL', true);
    return;
  }

  cloudConfig = { webAppUrl: url, adminPasscode: passcode };
  apiClient = new TimeStampApiClient(cloudConfig);
  setCloudStatus('⏳ กำลังทดสอบการเชื่อมต่อกับ Google Sheets...');

  try {
    if (passcode) {
      await apiClient.verifyAdmin();
      isAdminVerified = true;
      isReadOnlyMode = false;
      saveCloudConfig(cloudConfig);
      updateModeBadge();
      setCloudBadge(true, 'เชื่อมต่อแล้ว (Admin)');
      setSyncStatus(true, 'เชื่อมต่อ Google Sheets Cloud (Admin)');
      setCloudStatus('✅ เชื่อมต่อสำเร็จและยืนยันสิทธิ์ Admin เรียบร้อยแล้ว!');
    } else {
      await apiClient.getPublicSummary(cloudFiscalYearSelect?.value);
      isAdminVerified = false;
      saveCloudConfig(cloudConfig);
      updateModeBadge();
      setCloudBadge(true, 'เชื่อมต่อแล้ว (Read-Only)');
      setSyncStatus(true, 'เชื่อมต่อ Google Sheets Cloud (Read-Only)');
      setCloudStatus('✅ เชื่อมต่อสำเร็จ (โหมดดูอย่างเดียว — หากต้องการแก้ไขให้กรอก Admin Passcode)');
    }

    await loadCloudSummary();
    if (phase3Manager) {
      phase3Manager.updateAdminNotices();
      if (isAdminVerified) await phase3Manager.loadAdminBootstrapData();
    }
  } catch (err) {
    console.error(err);
    isAdminVerified = false;
    updateModeBadge();
    setCloudBadge(false, 'เชื่อมต่อไม่สำเร็จ');
    setCloudStatus(`❌ เชื่อมต่อไม่สำเร็จ: ${err.message}`, true);
    phase3Manager?.updateAdminNotices();
  }
}

async function loadCloudSummary() {
  if (!apiClient.isConfigured()) {
    if (cloudSummaryTbody) {
      cloudSummaryTbody.innerHTML =
        '<tr><td colspan="13" class="text-center text-muted">กรุณาเชื่อมต่อ Google Sheets Cloud ด้านบนเพื่อแสดงสรุปวันลาสะสม</td></tr>';
    }
    return;
  }

  const fy = parseInt(cloudFiscalYearSelect?.value, 10) || getCurrentFiscalYear();
  if (cloudSummaryTbody) {
    cloudSummaryTbody.innerHTML =
      '<tr><td colspan="13" class="text-center text-muted">⏳ กำลังโหลดข้อมูลจาก Google Sheets...</td></tr>';
  }

  try {
    const res = await apiClient.getPublicSummary(fy);
    const summary = res.data;
    setCloudBadge(true, isAdminVerified ? 'เชื่อมต่อแล้ว (Admin)' : 'เชื่อมต่อแล้ว (Read-Only)');
    setSyncStatus(true, `Google Sheets Cloud (ปีงบ ${fy + 543})`);
    if (phase4Manager) {
      await phase4Manager.applySummaryData(summary);
    } else {
      renderCloudUpcoming(summary.upcomingLeaves);
      renderCloudSummaryTable(summary.employees || []);
    }
  } catch (err) {
    console.error(err);
    setCloudBadge(false, 'โหลดข้อมูลล้มเหลว');
    if (cloudSummaryTbody) {
      cloudSummaryTbody.innerHTML = `<tr><td colspan="13" class="text-center" style="color:#f87171;">❌ โหลดข้อมูลไม่สำเร็จ: ${err.message}</td></tr>`;
    }
  }
}

function renderCloudUpcoming(upcoming) {
  if (!cloudUpcomingAlert || !cloudUpcomingList) return;
  const items = upcoming?.items || [];
  if (items.length === 0) {
    cloudUpcomingAlert.style.display = 'none';
    return;
  }

  cloudUpcomingAlert.style.display = 'block';
  cloudUpcomingList.innerHTML = items
    .map((item) => {
      const range =
        item.endDate && item.endDate !== item.date
          ? `${formatThaiDate(item.date)} – ${formatThaiDate(item.endDate)}`
          : formatThaiDate(item.date);
      return `• <strong>${escapeHtml(item.employeeName || item.employeeId)}</strong> — <span class="badge badge-info">${escapeHtml(item.leaveLabel)}</span> (${range})`;
    })
    .join('<br/>');
}

function renderCloudSummaryTable(employees) {
  if (!cloudSummaryTbody) return;
  if (!employees || employees.length === 0) {
    cloudSummaryTbody.innerHTML =
      '<tr><td colspan="13" class="text-center text-muted">ยังไม่มีข้อมูลพนักงานหรือรายการลาในปีงบประมาณนี้ใน Google Sheets</td></tr>';
    return;
  }

  cloudSummaryTbody.innerHTML = '';
  employees.forEach((emp) => {
    const tr = document.createElement('tr');
    const remBadge = emp.vacationRemaining <= 2 ? 'badge-warning' : 'badge-success';
    const forfeitedNote =
      emp.vacationForfeited > 0
        ? `<div style="font-size:0.72rem; color:#f87171;">ตัดเกินเพดาน ${emp.vacationForfeited} วัน</div>`
        : '';

    tr.innerHTML = `
      <td><strong>${escapeHtml(emp.employeeId)}</strong></td>
      <td>${escapeHtml(emp.fullName)}</td>
      <td>${escapeHtml(emp.department || '-')}</td>
      <td>${emp.tenureYears} ปี</td>
      <td>
        <span class="badge badge-info">${emp.vacationAvailable} / ${emp.vacationCap} วัน</span>
        ${forfeitedNote}
      </td>
      <td>${emp.vacationUsed} วัน</td>
      <td><span class="badge ${remBadge}">${emp.vacationRemaining} วัน</span></td>
      <td>${emp.personalUsed} วัน</td>
      <td>${emp.sickUsed} วัน</td>
      <td>${emp.lateCount} ครั้ง</td>
      <td><span class="badge badge-info">${emp.ot3Count} วัน</span></td>
      <td><span class="badge badge-info">${emp.ot8Count} วัน</span></td>
      <td>${emp.hasAttachmentCount > 0 ? `<span class="badge badge-success">📎 แนบแล้ว (${emp.hasAttachmentCount})</span>` : '<span class="text-muted">-</span>'}</td>
    `;
    cloudSummaryTbody.appendChild(tr);
  });
}

function handleCopyShareLink() {
  const url = (cloudWebAppUrlInput.value || cloudConfig.webAppUrl || '').trim();
  if (!url) {
    alert('กรุณากรอก Google Apps Script Web App URL ก่อนคัดลอกลิงก์แชร์');
    return;
  }
  const shareUrl = new URL(window.location.href.split('?')[0]);
  shareUrl.searchParams.set('api', url);
  shareUrl.searchParams.set('mode', 'readonly');

  navigator.clipboard
    .writeText(shareUrl.toString())
    .then(() => {
      setCloudStatus('🔗 คัดลอกลิงก์แชร์ (Read-Only) แล้ว! ส่งให้หัวหน้างาน/ทีมเปิดดูได้ทันที (ไม่มีรหัสผ่าน Admin ติดไป)');
    })
    .catch(() => {
      prompt('คัดลอกลิงก์แชร์ (Read-Only):', shareUrl.toString());
    });
}

/* ============================================================================
 * v1 FEATURES (100% PRESERVED)
 * ==========================================================================*/

function renderEmployeeFileState() {
  if (db.employees && db.employees.length > 0) {
    currentEmployees = db.employees;
    fileNameSpan.textContent = `ข้อมูลพนักงานสะสม (${currentEmployees.length} คน)`;
    dropzone.style.display = 'none';
    fileInfo.style.display = 'flex';

    if (fileListContainer) {
      fileListContainer.innerHTML = '';
      if (db.importedFiles && db.importedFiles.length > 0) {
        db.importedFiles.forEach((fname) => {
          const item = document.createElement('div');
          item.style.display = 'flex';
          item.style.justifyContent = 'space-between';
          item.style.alignItems = 'center';
          item.style.background = 'rgba(255, 255, 255, 0.05)';
          item.style.padding = '4px 8px';
          item.style.borderRadius = '4px';
          item.innerHTML = `
            <span>📄 ${escapeHtml(fname)}</span>
            <button class="btn-delete-file" data-filename="${escapeHtml(fname)}" style="background: none; border: none; color: #f87171; cursor: pointer; font-size: 0.85rem; font-weight: bold; padding: 2px 6px;">✕</button>
          `;
          fileListContainer.appendChild(item);
        });

        document.querySelectorAll('.btn-delete-file').forEach((btn) => {
          btn.addEventListener('click', (ev) => {
            ev.stopPropagation();
            const fname = ev.currentTarget.getAttribute('data-filename');
            if (fname) deleteImportedFile(fname);
          });
        });
      } else {
        fileListContainer.innerHTML = '<div style="font-style: italic; opacity: 0.6;">(ไม่มีรายชื่อไฟล์นำเข้า)</div>';
      }
    }

    const allDates = [];
    currentEmployees.forEach((emp) => {
      allDates.push(...Object.keys(emp.records || {}));
    });

    if (allDates.length > 0) {
      allDates.sort();
      const firstDate = allDates[0];
      const lastDate = allDates[allDates.length - 1];
      if (!filterStartDate.value) filterStartDate.value = firstDate;
      if (!filterEndDate.value) filterEndDate.value = lastDate;

      const parts = firstDate.split('-');
      if (parts.length === 3) {
        const yr = parts[0];
        const mo = parts[1];
        const hasYearOption = Array.from(filterYear.options).some((opt) => opt.value === yr);
        if (!hasYearOption) {
          const opt = document.createElement('option');
          opt.value = yr;
          opt.textContent = yr;
          filterYear.appendChild(opt);
        }
        filterYear.value = yr;
        filterMonth.value = mo;
      }
      statDaysCount.textContent = String(new Set(allDates).size);
    }

    statStaffCount.textContent = String(currentEmployees.length);
    statsOverview.style.display = 'grid';
    renderAttendanceSummary();
  } else {
    currentEmployees = [];
    excelFileInput.value = '';
    dropzone.style.display = 'block';
    fileInfo.style.display = 'none';
    statsOverview.style.display = 'none';
    if (fileListContainer) fileListContainer.innerHTML = '';
    summaryTableBody.innerHTML = `
      <tr>
        <td colspan="12" class="text-center text-muted">กรุณานำเข้าไฟล์สแกนบัตร (Excel) เพื่อคำนวณและแสดงผลตารางสรุป</td>
      </tr>
    `;
  }
}

function deleteImportedFile(fileName) {
  if (!confirm(`คุณต้องการลบไฟล์ "${fileName}" และข้อมูลสแกนบัตรทั้งหมดในไฟล์นี้ใช่หรือไม่?`) || !db.importedFiles) {
    return;
  }
  const remainingFiles = db.importedFiles.filter((f) => f !== fileName);
  const keptDates = new Set();
  remainingFiles.forEach((f) => {
    (db.fileDates?.[f] || []).forEach((d) => keptDates.add(d));
  });

  db.employees.forEach((emp) => {
    const nextRecords = {};
    for (const [d, times] of Object.entries(emp.records || {})) {
      if (keptDates.has(d)) nextRecords[d] = times;
    }
    emp.records = nextRecords;
  });

  db.employees = db.employees.filter((emp) => Object.keys(emp.records).length > 0);
  db.importedFiles = remainingFiles;
  if (db.fileDates) delete db.fileDates[fileName];

  persistLocalAndGist();
  renderEmployeeFileState();
}

function renderRulesForm() {
  const r = db.rules;
  morningWorkStart.value = r.morningWorkStart;
  afternoonWorkEnd.value = r.afternoonWorkEnd;
  lateAllowanceMinutes.value = String(r.lateAllowanceMinutes);
  earlyCheckoutAllowanceMinutes.value = String(r.earlyCheckoutAllowanceMinutes);
  halfDayLateMinutes.value = String(r.halfDayLateMinutes);
  morningLeaveStart.value = r.morningLeaveStart || '10:30';
  morningLeaveEnd.value = r.morningLeaveEnd || '13:00';
  afternoonLeaveStart.value = r.afternoonLeaveStart || '12:00';
  afternoonLeaveEnd.value = r.afternoonLeaveEnd || '13:00';
  otWeekdayStart.value = r.otWeekdayStart || '19:30';
  otHolidayHours.value = String(r.otHolidayHours || 8);
}

function renderHolidays() {
  db.holidays.sort((a, b) => a.date.localeCompare(b.date));
  holidayListBody.innerHTML = '';
  if (db.holidays.length === 0) {
    holidayListBody.innerHTML = '<tr><td colspan="3" class="text-center text-muted">ไม่มีวันหยุดพิเศษ</td></tr>';
    return;
  }

  db.holidays.forEach((hol, idx) => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${escapeHtml(hol.date)}</td>
      <td>${escapeHtml(hol.name)}</td>
      <td><button class="btn btn-danger btn-sm btn-delete-holiday" data-index="${idx}">✕</button></td>
    `;
    holidayListBody.appendChild(tr);
  });

  document.querySelectorAll('.btn-delete-holiday').forEach((btn) => {
    btn.addEventListener('click', (ev) => {
      const idx = parseInt(ev.currentTarget.getAttribute('data-index') || '0', 10);
      db.holidays.splice(idx, 1);
      persistLocalAndGist();
      renderHolidays();
      renderAttendanceSummary();
    });
  });
}

function handleAddHoliday() {
  const date = holidayDateInput.value;
  const name = holidayNameInput.value.trim();
  if (!date || !name) {
    alert('กรุณาระบุวันที่และชื่อวันหยุด');
    return;
  }
  if (db.holidays.some((h) => h.date === date)) {
    alert('มีวันหยุดในวันที่เลือกแล้ว');
    return;
  }
  db.holidays.push({ date, name });
  persistLocalAndGist();
  renderHolidays();
  holidayDateInput.value = '';
  holidayNameInput.value = '';
  renderAttendanceSummary();
}

function handleLoadDefaultHolidays() {
  let added = 0;
  DEFAULT_HOLIDAYS_2026.forEach((h) => {
    if (!db.holidays.some((existing) => existing.date === h.date)) {
      db.holidays.push({ ...h });
      added++;
    }
  });
  if (added === 0) {
    alert('มีวันหยุดราชการปี 2026 ทั้งหมดในระบบแล้ว');
    return;
  }
  persistLocalAndGist();
  renderHolidays();
  renderAttendanceSummary();
  alert(`โหลดวันหยุดราชการประจำปี 2026 สำเร็จ (เพิ่มใหม่ ${added} วัน)`);
}

async function handlePullGist() {
  if (!gistConfig) return;
  try {
    const raw = await pullFromGist(gistConfig);
    db = normalizeDB(raw);
    saveDB(db);
    renderRulesForm();
    renderHolidays();
    renderEmployeeFileState();
    leaveSheetUrlInput.value = db.leaveSheetUrl || '';
    renderLeaveSummaryTable();
    renderTomorrowLeaveAlert();
    setSyncStatus(true, 'ซิงค์ข้อมูลจาก Gist Cloud สำเร็จ!');
  } catch (err) {
    console.error(err);
    alert(`ไม่สามารถดึงข้อมูลจาก Cloud Gist ได้: ${err.message}`);
  }
}

async function handlePushGist(silent = false) {
  if (!gistConfig) {
    if (!silent) alert('กรุณาตั้งค่าเชื่อมต่อ Gist ก่อน');
    return;
  }
  try {
    setSyncStatus(true, 'กำลังส่งข้อมูลขึ้น Cloud...');
    await pushToGist(gistConfig, db);
    setSyncStatus(true, 'ส่งข้อมูลขึ้น Gist Cloud สำเร็จ!');
    if (!silent) alert('อัปเดตข้อมูลขึ้น Cloud Gist สำเร็จแล้ว!');
  } catch (err) {
    console.error(err);
    if (!silent) alert(`ไม่สามารถส่งข้อมูลขึ้น Cloud Gist ได้: ${err.message}`);
  }
}

async function handleImportJson(ev) {
  const file = ev.target.files?.[0];
  if (!file) return;
  try {
    db = await importDBJson(file);
    persistLocalAndGist();
    renderRulesForm();
    renderHolidays();
    setSyncStatus(true, `เชื่อมต่อสำเร็จ: ${file.name}`);
    alert('นำเข้าฐานข้อมูล JSON สำเร็จแล้ว!');
    renderEmployeeFileState();
  } catch (err) {
    alert(err.message || 'การนำเข้าล้มเหลว');
  }
}

async function handleExcelUpload() {
  const file = excelFileInput.files?.[0];
  if (!file) return;
  try {
    const preview = await previewExcelRows(file);
    console.log('Raw Excel Rows (first 50):', preview);
    const parsed = await parseExcelFile(file);
    db.employees = mergeEmployees(db.employees || [], parsed);
    db.importedFiles = db.importedFiles || [];
    if (!db.importedFiles.includes(file.name)) {
      db.importedFiles.push(file.name);
    }
    const datesInFile = new Set();
    parsed.forEach((emp) => {
      Object.keys(emp.records || {}).forEach((d) => datesInFile.add(d));
    });
    db.fileDates = db.fileDates || {};
    db.fileDates[file.name] = Array.from(datesInFile);

    persistLocalAndGist();
    renderEmployeeFileState();
  } catch (err) {
    console.error(err);
    alert('เกิดข้อผิดพลาดในการเปิดและสแกนไฟล์ Excel กรุณาตรวจสอบรูปแบบไฟล์ต้นฉบับ');
  }
}

function handleClearAllFiles() {
  currentEmployees = [];
  db.employees = [];
  db.importedFiles = [];
  db.fileDates = {};
  persistLocalAndGist();
  renderEmployeeFileState();
}

function updateDepartmentDropdown() {
  const depts = new Set();
  currentEmployees.forEach((emp) => {
    if (emp.department) depts.add(emp.department.trim());
  });
  const sorted = Array.from(depts).sort();
  const existing = Array.from(filterDepartment.options)
    .map((o) => o.value)
    .filter((v) => v !== 'all');

  if (existing.length === sorted.length && existing.every((v, i) => v === sorted[i])) {
    return;
  }

  const prev = filterDepartment.value || 'all';
  filterDepartment.innerHTML = '<option value="all">ทั้งหมด</option>';
  sorted.forEach((d) => {
    const opt = document.createElement('option');
    opt.value = d;
    opt.textContent = d;
    filterDepartment.appendChild(opt);
  });
  filterDepartment.value = depts.has(prev) ? prev : 'all';
}

function renderAttendanceSummary() {
  if (currentEmployees.length === 0) return;
  updateDepartmentDropdown();

  let start = filterStartDate.value;
  let end = filterEndDate.value;
  if (filterMode.value === 'monthly') {
    const y = filterYear.value;
    const m = filterMonth.value;
    start = `${y}-${m}-01`;
    const lastDay = new Date(Number(y), Number(m), 0).getDate();
    end = `${y}-${m}-${String(lastDay).padStart(2, '0')}`;
  }

  const keyword = searchStaffInput.value.trim().toLowerCase();
  const selectedDept = filterDepartment.value;

  analyzedEmployees = currentEmployees.map((emp) =>
    analyzeEmployeeAttendance(emp, db.rules, db.holidays, start, end, currentEmployees, db.leaveRecords)
  );

  let filtered = analyzedEmployees.filter(
    (emp) => emp.name.toLowerCase().includes(keyword) || emp.id.toLowerCase().includes(keyword)
  );
  if (selectedDept && selectedDept !== 'all') {
    filtered = filtered.filter((emp) => emp.department === selectedDept);
  }

  if (sortState.column) {
    const col = sortState.column;
    const dir = sortState.direction === 'asc' ? 1 : -1;
    filtered.sort((a, b) => {
      let va = '';
      let vb = '';
      if (col === 'id') { va = a.id; vb = b.id; }
      else if (col === 'name') { va = a.name; vb = b.name; }
      else if (col === 'workedDays') { va = a.workedDays; vb = b.workedDays; }
      else if (col === 'lateCount') { va = a.lateCount + a.holidayLateCount; vb = b.lateCount + b.holidayLateCount; }
      else if (col === 'leaveCount') { va = a.leaveCount; vb = b.leaveCount; }
      else if (col === 'earlyOutCount') { va = a.earlyOutCount; vb = b.earlyOutCount; }
      else if (col === 'ot3Count') { va = a.ot3Count; vb = b.ot3Count; }
      else if (col === 'ot8Count') { va = a.ot8Count; vb = b.ot8Count; }
      else if (col === 'missingInCount') { va = a.missingInCount; vb = b.missingInCount; }
      else if (col === 'missingOutCount') { va = a.missingOutCount; vb = b.missingOutCount; }

      return typeof va === 'string' && typeof vb === 'string'
        ? va.localeCompare(vb, 'th') * dir
        : (va - vb) * dir;
    });
  }

  document.querySelectorAll('.sortable').forEach((th) => {
    const col = th.getAttribute('data-sort');
    const icon = th.querySelector('.sort-icon');
    if (icon) {
      if (sortState.column === col) {
        icon.textContent = sortState.direction === 'asc' ? '▲' : '▼';
        th.style.color = '#60a5fa';
      } else {
        icon.textContent = '↕';
        th.style.color = '';
      }
    }
  });

  summaryTableBody.innerHTML = '';
  if (filtered.length === 0) {
    summaryTableBody.innerHTML = `
      <tr>
        <td colspan="12" class="text-center text-muted">ไม่พบข้อมูลตามคำค้นหาที่ระบุ</td>
      </tr>
    `;
    return;
  }

  const fmtDDMM = (iso) => {
    const p = iso.split('-');
    return p.length === 3 ? `${p[2]}/${p[1]}` : iso;
  };

  filtered.forEach((emp) => {
    const wkLates = [];
    const holLates = [];
    emp.records.forEach((r) => {
      if (r.status === 'สาย' || r.status === 'สายครึ่งวัน') {
        const dow = new Date(r.date).getDay();
        const isHol = db.holidays.some((h) => h.date === r.date) || dow === 0 || dow === 6;
        if (isHol) holLates.push(fmtDDMM(r.date));
        else wkLates.push(fmtDDMM(r.date));
      }
    });

    let lateDatesText = '';
    if (wkLates.length > 0 && holLates.length > 0) {
      lateDatesText = `${wkLates.join(', ')} (${holLates.join(', ')})`;
    } else if (wkLates.length > 0) {
      lateDatesText = wkLates.join(', ');
    } else if (holLates.length > 0) {
      lateDatesText = `(${holLates.join(', ')})`;
    }

    const leaveDates = emp.records
      .filter((r) => r.status === 'ลา/ขาดงาน' || r.status === 'ลาครึ่งวันเช้า' || r.status === 'ลาครึ่งวันบ่าย')
      .map((r) => {
        const d = fmtDDMM(r.date);
        if (r.status === 'ลาครึ่งวันเช้า') return `${d}(เช้า)`;
        if (r.status === 'ลาครึ่งวันบ่าย') return `${d}(บ่าย)`;
        return d;
      });
    const earlyDates = emp.records.filter((r) => r.status === 'ออกก่อนเวลา').map((r) => fmtDDMM(r.date));
    const missInDates = emp.records.filter((r) => r.status === 'ไม่สแกนเข้า').map((r) => fmtDDMM(r.date));
    const missOutDates = emp.records.filter((r) => r.status === 'ไม่สแกนออก').map((r) => fmtDDMM(r.date));

    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td style="text-align: center;"><input type="checkbox" class="select-emp-print" data-id="${escapeHtml(emp.id)}" checked /></td>
      <td><strong>${escapeHtml(emp.id)}</strong></td>
      <td>${escapeHtml(emp.name)}</td>
      <td><span class="badge badge-info">${emp.workedDays} วัน</span></td>
      <td>
        <span class="badge ${emp.lateCount > 0 || emp.holidayLateCount > 0 ? 'badge-danger' : 'badge-success'}">
          ${emp.holidayLateCount > 0 ? `${emp.lateCount}(+${emp.holidayLateCount}) ครั้ง` : `${emp.lateCount} ครั้ง`}
        </span>
        ${lateDatesText ? `<div style="font-size: 0.75rem; opacity: 0.8; margin-top: 4px; max-width: 140px; word-wrap: break-word; color: #f87171;">${lateDatesText}</div>` : ''}
      </td>
      <td>
        <span class="badge ${emp.leaveCount > 0 ? 'badge-warning' : 'badge-success'}">${emp.leaveCount} วัน</span>
        ${leaveDates.length > 0 ? `<div style="font-size: 0.75rem; opacity: 0.8; margin-top: 4px; max-width: 140px; word-wrap: break-word; color: #fbbf24;">${leaveDates.join(', ')}</div>` : ''}
      </td>
      <td>
        <span class="badge ${emp.earlyOutCount > 0 ? 'badge-warning' : 'badge-success'}">${emp.earlyOutCount} ครั้ง</span>
        ${earlyDates.length > 0 ? `<div style="font-size: 0.75rem; opacity: 0.8; margin-top: 4px; max-width: 140px; word-wrap: break-word; color: #fbbf24;">${earlyDates.join(', ')}</div>` : ''}
      </td>
      <td>
        <span class="badge ${emp.missingInCount > 0 ? 'badge-danger' : 'badge-success'}">${emp.missingInCount} ครั้ง</span>
        ${missInDates.length > 0 ? `<div style="font-size: 0.75rem; opacity: 0.8; margin-top: 4px; max-width: 140px; word-wrap: break-word; color: #f87171;">${missInDates.join(', ')}</div>` : ''}
      </td>
      <td>
        <span class="badge ${emp.missingOutCount > 0 ? 'badge-danger' : 'badge-success'}">${emp.missingOutCount} ครั้ง</span>
        ${missOutDates.length > 0 ? `<div style="font-size: 0.75rem; opacity: 0.8; margin-top: 4px; max-width: 140px; word-wrap: break-word; color: #f87171;">${missOutDates.join(', ')}</div>` : ''}
      </td>
      <td><span class="badge ${emp.ot3Count > 0 ? 'badge-info' : 'badge-success'}">${emp.ot3Count} วัน</span></td>
      <td><span class="badge ${emp.ot8Count > 0 ? 'badge-info' : 'badge-success'}">${emp.ot8Count} วัน</span></td>
      <td><button class="btn btn-secondary btn-sm btn-view-detail" data-id="${escapeHtml(emp.id)}">🔍 รายละเอียด</button></td>
    `;
    summaryTableBody.appendChild(tr);
  });

  const allChecked = selectAllPrint.checked;
  document.querySelectorAll('.select-emp-print').forEach((cb) => {
    cb.checked = allChecked;
  });

  document.querySelectorAll('.btn-view-detail').forEach((btn) => {
    btn.addEventListener('click', (ev) => {
      const id = ev.currentTarget.getAttribute('data-id');
      const emp = analyzedEmployees.find((e) => e.id === id);
      if (emp) openDetailModal(emp);
    });
  });
}

function openDetailModal(emp) {
  modalTitle.textContent = `รายละเอียดเวลาปฏิบัติงาน: ${emp.name} (${emp.id}) - ${emp.position || ''}`;
  detailTableBody.innerHTML = '';

  const thaiDays = ['อา.', 'จ.', 'อ.', 'พ.', 'พฤ.', 'ศ.', 'ส.'];
  const fmtDate = (iso) => {
    const dow = thaiDays[new Date(iso).getDay()];
    const p = iso.split('-');
    return p.length === 3 ? `${dow} ${p[2]}/${p[1]}/${p[0]}` : iso;
  };

  emp.records.forEach((r) => {
    let badgeClass = 'badge-success';
    if (r.status === 'สาย' || r.status === 'สายครึ่งวัน' || r.status === 'ไม่สแกนออก' || r.status === 'ไม่สแกนเข้า') {
      badgeClass = 'badge-danger';
    } else if (r.status === 'ออกก่อนเวลา' || r.status === 'ลา/ขาดงาน' || r.status === 'ลาครึ่งวันเช้า' || r.status === 'ลาครึ่งวันบ่าย') {
      badgeClass = 'badge-warning';
    } else if (r.status === 'วันหยุด' || r.status.startsWith('OT')) {
      badgeClass = 'badge-info';
    } else if (r.status === 'ไม่มีข้อมูล') {
      badgeClass = 'badge-secondary';
    }

    const dow = new Date(r.date).getDay();
    const isHol = dow === 0 || dow === 6 || db.holidays.some((h) => h.date === r.date);
    const tr = document.createElement('tr');
    if (isHol) tr.classList.add('highlight-weekend');

    tr.innerHTML = `
      <td>${fmtDate(r.date)}</td>
      <td>${escapeHtml(r.checkIn)}</td>
      <td>${escapeHtml(r.checkOut)}</td>
      <td><span class="badge ${badgeClass}">${escapeHtml(r.status)}</span></td>
      <td>${r.lateMinutes > 0 ? `${r.lateMinutes} นาที` : '-'}</td>
      <td>${r.earlyMinutes > 0 ? `${r.earlyMinutes} นาที` : '-'}</td>
    `;
    detailTableBody.appendChild(tr);
  });

  detailModal.style.display = 'flex';
}

function renderLeaveSummaryTable() {
  const tbody = document.getElementById('leave-summary-table-body');
  if (!tbody) return;
  const records = db.leaveRecords || [];
  const countBadge = document.getElementById('leave-sync-count');

  if (records.length === 0) {
    tbody.innerHTML = `
      <tr>
        <td colspan="8" class="text-center text-muted" style="padding: 12px; border: 1px solid var(--border-color); background-color: #0f172a;">ยังไม่มีการเชื่อมต่อหรือข้อมูลดิบของการขอลา</td>
      </tr>
    `;
    if (countBadge) countBadge.textContent = '0 รายการ';
    return;
  }

  const map = new Map();
  records.forEach((rec) => {
    if (!map.has(rec.staffId)) {
      map.set(rec.staffId, {
        name: rec.staffName,
        vacation: 0,
        personal: 0,
        sick: 0,
        hourMinutes: 0,
        fieldwork: 0,
        forgot: 0,
      });
    }
    const row = map.get(rec.staffId);
    const weight = rec.leaveFormat === 'ครึ่งวันเช้า' || rec.leaveFormat === 'ครึ่งวันบ่าย' ? 0.5 : 1;
    const type = rec.leaveType || '';

    if (type.includes('พักร้อน')) row.vacation += weight;
    else if (type.includes('กิจ')) row.personal += weight;
    else if (type.includes('ป่วย')) row.sick += weight;
    else if (type.includes('ชั่วโมง')) row.hourMinutes += rec.hourMinutes;
    else if (type.includes('นอกสถานที่')) row.fieldwork += 1;
    else if (type.includes('ลืม') || type.includes('ประทับตรา')) row.forgot += 1;
  });

  tbody.innerHTML = '';
  map.forEach((row, staffId) => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td style="padding: 8px; text-align: center; border: 1px solid var(--border-color);">${escapeHtml(staffId)}</td>
      <td style="padding: 8px; text-align: left; border: 1px solid var(--border-color);">${escapeHtml(row.name)}</td>
      <td style="padding: 8px; text-align: center; border: 1px solid var(--border-color);">${row.vacation} วัน</td>
      <td style="padding: 8px; text-align: center; border: 1px solid var(--border-color);">${row.personal} วัน</td>
      <td style="padding: 8px; text-align: center; border: 1px solid var(--border-color);">${row.sick} วัน</td>
      <td style="padding: 8px; text-align: center; border: 1px solid var(--border-color);">${row.hourMinutes} นาที</td>
      <td style="padding: 8px; text-align: center; border: 1px solid var(--border-color);">${row.fieldwork} ครั้ง</td>
      <td style="padding: 8px; text-align: center; border: 1px solid var(--border-color);">${row.forgot} ครั้ง</td>
    `;
    tbody.appendChild(tr);
  });

  if (countBadge) countBadge.textContent = `${records.length} รายการ`;
}

function renderTomorrowLeaveAlert() {
  const panel = document.getElementById('leave-alert-panel');
  const listEl = document.getElementById('leave-alert-list');
  if (!panel || !listEl) return;

  const records = db.leaveRecords || [];
  if (records.length === 0) {
    panel.style.display = 'none';
    return;
  }

  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  const tomorrowISO = tomorrow.toISOString().split('T')[0];

  const matches = [];
  records.forEach((rec) => {
    if (expandLeaveDays(rec).some((d) => d.date === tomorrowISO)) {
      matches.push({ name: rec.staffName, type: rec.leaveType, format: rec.leaveFormat });
    }
  });

  if (matches.length > 0) {
    panel.style.display = 'block';
    listEl.innerHTML = matches
      .map((m) => {
        const fmt = m.format && m.format !== 'เต็มวัน' ? ` (${m.format})` : '';
        return `• <strong>${escapeHtml(m.name)}</strong> ขอ <strong>${escapeHtml(m.type)}${escapeHtml(fmt)}</strong> ในวันพรุ่งนี้ (${formatThaiDate(tomorrowISO)})`;
      })
      .join('<br/>');
  } else {
    panel.style.display = 'none';
  }
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/* ============================================================================
 * INITIALIZATION
 * ==========================================================================*/

function initApp() {
  setSyncStatus(false, 'ใช้งานแบบ Local (บันทึกลงเบราว์เซอร์ชั่วคราว)');
  renderRulesForm();
  renderHolidays();
  initCloudFromQueryParams();
  updateModeBadge();

  phase3Manager = createPhase3Manager({
    getApiClient: () => apiClient,
    isAdminAuthenticated: () => isAdminVerified,
    getExcelEmployees: () => currentEmployees,
    onCloudDataChanged: () => loadCloudSummary(),
    getCurrentFiscalYear,
  });

  phase4Manager = createPhase4Manager({
    getApiClient: () => apiClient,
    isAdminAuthenticated: () => isAdminVerified,
  });

  // Tab switching
  document.querySelectorAll('.v2-tab-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      const target = btn.getAttribute('data-tab');
      if (target) switchTab(target);
      if (target === 'tab-cloud-summary' && apiClient.isConfigured()) {
        loadCloudSummary();
      } else if ((target === 'tab-employees' || target === 'tab-adjustments') && apiClient.isConfigured()) {
        phase3Manager?.loadAdminBootstrapData();
      }
    });
  });

  // Cloud DB panel events
  btnToggleCloud?.addEventListener('click', () => {
    const isHidden = cloudConfigPanel.style.display === 'none';
    cloudConfigPanel.style.display = isHidden ? 'block' : 'none';
  });
  btnSaveCloudConfig?.addEventListener('click', handleSaveAndConnectCloud);
  btnPullCloud?.addEventListener('click', async () => {
    await loadCloudSummary();
    if (isAdminVerified) await phase3Manager?.loadAdminBootstrapData();
  });
  btnRefreshCloudSummary?.addEventListener('click', loadCloudSummary);
  cloudFiscalYearSelect?.addEventListener('change', loadCloudSummary);
  btnCopyShareLink?.addEventListener('click', handleCopyShareLink);
  btnClearCloudConfig?.addEventListener('click', () => {
    clearCloudConfig();
    cloudConfig = { webAppUrl: '', adminPasscode: '' };
    apiClient = new TimeStampApiClient(cloudConfig);
    isAdminVerified = false;
    isReadOnlyMode = false;
    if (cloudWebAppUrlInput) cloudWebAppUrlInput.value = '';
    if (cloudAdminPasscodeInput) cloudAdminPasscodeInput.value = '';
    updateModeBadge();
    setCloudBadge(false, 'ยังไม่เชื่อมต่อ');
    setSyncStatus(false, 'Local Storage เท่านั้น');
    setCloudStatus('ตัดการเชื่อมต่อ Google Sheets Cloud แล้ว');
    phase3Manager?.updateAdminNotices();
  });

  // Auto-load Cloud summary (and verify Admin if saved passcode exists)
  if (apiClient.isConfigured()) {
    if (cloudConfig.adminPasscode && !isReadOnlyMode) {
      apiClient
        .verifyAdmin()
        .then(() => {
          isAdminVerified = true;
          updateModeBadge();
          setCloudBadge(true, 'เชื่อมต่อแล้ว (Admin)');
          phase3Manager?.loadAdminBootstrapData();
        })
        .catch(() => {
          isAdminVerified = false;
          updateModeBadge();
          phase3Manager?.updateAdminNotices();
        });
    } else {
      phase3Manager?.updateAdminNotices();
    }
    loadCloudSummary();
  }

  // Excel upload (v1)
  dropzone.addEventListener('click', () => excelFileInput.click());
  excelFileInput.addEventListener('change', handleExcelUpload);
  dropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropzone.classList.add('dragover');
  });
  dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
  dropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropzone.classList.remove('dragover');
    if (e.dataTransfer?.files.length) {
      excelFileInput.files = e.dataTransfer.files;
      handleExcelUpload();
    }
  });
  btnClearFile.addEventListener('click', handleClearAllFiles);
  btnAddMoreFiles?.addEventListener('click', () => {
    excelFileInput.value = '';
    excelFileInput.click();
  });

  // JSON Import / Export (v1)
  btnImportDb.addEventListener('click', () => dbFileInput.click());
  dbFileInput.addEventListener('change', handleImportJson);
  btnExportDb.addEventListener('click', () => {
    exportDBJson(db);
    setSyncStatus(true, 'ส่งออกไฟล์ JSON สำเร็จ!');
  });

  // Gist Sync (v1)
  btnToggleGist.addEventListener('click', () => {
    gistConfigPanel.style.display = gistConfigPanel.style.display === 'none' ? 'block' : 'none';
  });
  if (gistConfig) {
    gistGithubToken.value = gistConfig.githubToken;
    gistIdInput.value = gistConfig.gistId;
    setSyncStatus(true, 'เชื่อมต่อ GitHub Gist แล้ว');
    handlePullGist();
  }
  btnSaveGistConfig.addEventListener('click', () => {
    const token = gistGithubToken.value.trim();
    const id = gistIdInput.value.trim();
    if (!token || !id) {
      alert('กรุณากรอกทั้ง GitHub Token และ Gist ID');
      return;
    }
    gistConfig = { githubToken: token, gistId: id };
    saveGistConfig(gistConfig);
    setSyncStatus(true, 'บันทึกสิทธิ์ Gist แล้ว');
    alert('บันทึกสิทธิ์ Gist สำเร็จ! กำลังดึงข้อมูลจาก Cloud...');
    handlePullGist();
  });
  btnPullGist.addEventListener('click', handlePullGist);
  btnPushGist.addEventListener('click', () => handlePushGist(false));
  btnClearGistConfig.addEventListener('click', () => {
    clearGistConfig();
    gistConfig = null;
    gistGithubToken.value = '';
    gistIdInput.value = '';
    setSyncStatus(false, 'Local Storage เท่านั้น');
    alert('ล้างสิทธิ์เชื่อมต่อ Gist เรียบร้อยแล้ว');
  });

  // Rules & Holidays (v1)
  rulesForm.addEventListener('submit', (e) => {
    e.preventDefault();
    db.rules = {
      morningWorkStart: morningWorkStart.value,
      afternoonWorkEnd: afternoonWorkEnd.value,
      lateAllowanceMinutes: parseInt(lateAllowanceMinutes.value, 10) || 0,
      earlyCheckoutAllowanceMinutes: parseInt(earlyCheckoutAllowanceMinutes.value, 10) || 0,
      halfDayLateMinutes: parseInt(halfDayLateMinutes.value, 10) || 240,
      morningLeaveStart: morningLeaveStart.value,
      morningLeaveEnd: morningLeaveEnd.value,
      afternoonLeaveStart: afternoonLeaveStart.value,
      afternoonLeaveEnd: afternoonLeaveEnd.value,
      otWeekdayStart: otWeekdayStart.value,
      otHolidayHours: parseInt(otHolidayHours.value, 10) || 8,
    };
    persistLocalAndGist();
    alert('บันทึกเงื่อนไขและเกณฑ์เวลาแล้ว!');
    renderAttendanceSummary();
  });

  btnAddHoliday.addEventListener('click', handleAddHoliday);
  btnLoadDefaultHolidays.addEventListener('click', handleLoadDefaultHolidays);

  // Filters & Sorting (v1)
  const dateGroups = document.querySelectorAll('.filter-date-group');
  const monthlyGroups = document.querySelectorAll('.filter-monthly-group');
  const syncFilterVisibility = () => {
    const isMonthly = filterMode.value === 'monthly';
    dateGroups.forEach((el) => (el.style.display = isMonthly ? 'none' : 'block'));
    monthlyGroups.forEach((el) => (el.style.display = isMonthly ? 'flex' : 'none'));
  };
  syncFilterVisibility();

  filterMode.addEventListener('change', () => {
    syncFilterVisibility();
    renderAttendanceSummary();
  });
  filterMonth.addEventListener('change', renderAttendanceSummary);
  filterYear.addEventListener('change', renderAttendanceSummary);
  filterDepartment.addEventListener('change', renderAttendanceSummary);
  filterStartDate.addEventListener('change', renderAttendanceSummary);
  filterEndDate.addEventListener('change', renderAttendanceSummary);
  searchStaffInput.addEventListener('input', renderAttendanceSummary);

  selectAllPrint.addEventListener('change', () => {
    const checked = selectAllPrint.checked;
    document.querySelectorAll('.select-emp-print').forEach((cb) => (cb.checked = checked));
  });

  document.querySelectorAll('.sortable').forEach((th) => {
    th.addEventListener('click', () => {
      const col = th.getAttribute('data-sort');
      if (sortState.column === col) {
        sortState.direction = sortState.direction === 'asc' ? 'desc' : 'asc';
      } else {
        sortState.column = col;
        sortState.direction = 'asc';
      }
      renderAttendanceSummary();
    });
  });

  // Detail modal (v1)
  btnCloseModal.addEventListener('click', () => (detailModal.style.display = 'none'));
  window.addEventListener('click', (e) => {
    if (e.target === detailModal) detailModal.style.display = 'none';
  });

  // Export CSV & Print A4 (v1)
  btnExportExcel.addEventListener('click', () => exportSummaryCsv(analyzedEmployees));
  btnPrintReports?.addEventListener('click', () => {
    const selectedIds = Array.from(document.querySelectorAll('.select-emp-print:checked')).map((el) =>
      el.getAttribute('data-id')
    );
    printA4Reports({
      analyzedList: analyzedEmployees,
      selectedIds,
      holidays: db.holidays,
      filterMode: filterMode.value,
      month: filterMonth.value,
      year: filterYear.value,
      startDate: filterStartDate.value,
      endDate: filterEndDate.value,
      showStatus: printShowStatus.checked,
      showVerification: printShowVerification.checked,
      printContainer,
    });
  });

  // Google Sheets CSV Leave Sync (v1)
  renderEmployeeFileState();
  if (db.leaveSheetUrl) leaveSheetUrlInput.value = db.leaveSheetUrl;
  renderLeaveSummaryTable();
  renderTomorrowLeaveAlert();

  btnSyncLeave.addEventListener('click', () => {
    const url = leaveSheetUrlInput.value.trim();
    if (!url) {
      alert('กรุณากรอก Google Sheets CSV URL');
      return;
    }
    btnSyncLeave.disabled = true;
    btnSyncLeave.textContent = '⏳ กำลังซิงค์...';
    fetch(url)
      .then((res) => {
        if (!res.ok) throw new Error('Network response was not ok');
        return res.text();
      })
      .then((text) => {
        const records = parseLeaveRecordsFromCsv(parseCsv(text));
        db.leaveSheetUrl = url;
        db.leaveRecords = records;
        persistLocalAndGist();
        renderLeaveSummaryTable();
        renderTomorrowLeaveAlert();
        renderAttendanceSummary();
        alert(`ซิงค์ข้อมูลวันลาสำเร็จ! โหลดได้ทั้งหมด ${records.length} รายการ`);
      })
      .catch((err) => {
        console.error(err);
        alert('เกิดข้อผิดพลาดในการดึงข้อมูลจาก URL กรุณาตรวจสอบว่าคุณได้ "เผยแพร่ไปยังเว็บ" เป็นไฟล์ CSV เรียบร้อยแล้ว');
      })
      .finally(() => {
        btnSyncLeave.disabled = false;
        btnSyncLeave.textContent = '🔄 ซิงค์ข้อมูลวันลา';
      });
  });

  btnClearLeave.addEventListener('click', () => {
    if (confirm('คุณต้องการล้างข้อมูลวันลาทั้งหมดหรือไม่?')) {
      db.leaveSheetUrl = '';
      db.leaveRecords = [];
      leaveSheetUrlInput.value = '';
      persistLocalAndGist();
      renderLeaveSummaryTable();
      renderTomorrowLeaveAlert();
      renderAttendanceSummary();
      alert('ล้างข้อมูลวันลาเรียบร้อยแล้ว');
    }
  });
}

document.addEventListener('DOMContentLoaded', initApp);
