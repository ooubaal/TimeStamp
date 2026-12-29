/**
 * TimeStamp & Leave Management Backend — Google Apps Script (Web App API)
 * สภากาชาดไทย (Thai Red Cross Society)
 *
 * Architecture: Option B (Google Sheets + Google Drive + Apps Script + MS Teams Workflow)
 *
 * REQUIRED SCRIPT PROPERTIES (Project Settings > Script Properties):
 *   - ADMIN_PASSCODE        : Strong passcode for Admin write operations (REQUIRED)
 *   - MS_TEAMS_WEBHOOK_URL  : Power Automate Workflow Webhook URL (Optional, for Teams alerts)
 *   - ATTACHMENTS_FOLDER_ID : Private Google Drive folder ID for medical certs (Auto-created by setupDatabase)
 *
 * SECURITY & PDPA RULES:
 *   1. Never hardcode ADMIN_PASSCODE or MS_TEAMS_WEBHOOK_URL in this file.
 *   2. Public GET endpoints return ONLY aggregated summary & schedule status (NO attachment URLs, NO medical details).
 *   3. Attachments folder in Google Drive MUST remain private (Admin/HR only).
 *   4. FormResponses tab is treated as immutable raw evidence (read-only from API).
 */

const SHEET_NAMES = {
  EMPLOYEES: 'Employees',
  FORM_RESPONSES: 'FormResponses',
  LEAVE_ADJUSTMENTS: 'LeaveAdjustments',
  HOLIDAYS: 'Holidays',
  SETTINGS: 'Settings',
  RECONCILE_LOG: 'ReconcileLog',
};

const HEADERS = {
  Employees: [
    'employeeId',
    'fullName',
    'department',
    'startDate',
    'openingVacationDays',
    'openingFiscalYear',
    'status',
    'updatedAt',
  ],
  LeaveAdjustments: [
    'id',
    'recordMode',
    'fiscalYear',
    'date',
    'endDate',
    'employeeId',
    'employeeName',
    'category',
    'amount',
    'unit',
    'note',
    'attachmentFileId',
    'attachmentName',
    'createdAt',
    'createdBy',
  ],
  Holidays: ['date', 'name', 'fiscalYear'],
  Settings: ['key', 'value'],
  ReconcileLog: [
    'id',
    'fiscalYear',
    'date',
    'employeeId',
    'employeeName',
    'issueType',
    'status',
    'note',
    'updatedAt',
  ],
};

const DEFAULT_SETTINGS = {
  annualVacationGrant: '10',
  capUnder10Years: '20',
  capOverOrEqual10Years: '30',
  morningWorkStart: '08:30',
  afternoonWorkEnd: '16:30',
  lateAllowanceMinutes: '0',
  earlyCheckoutAllowanceMinutes: '0',
  halfDayLateMinutes: '240',
  morningLeaveStart: '10:30',
  morningLeaveEnd: '13:00',
  afternoonLeaveStart: '12:00',
  afternoonLeaveEnd: '13:00',
  otWeekdayStart: '19:30',
  otHolidayHours: '8',
  teamsAlertLookaheadDays: '3',
};

/* ============================================================================
 * 1. ONE-TIME SETUP & TRIGGER HELPERS (Run manually from Apps Script Editor)
 * ==========================================================================*/

/**
 * Run this once after pasting Code.gs into your Google Sheet's Apps Script editor.
 * Creates all required tabs (without overwriting existing data) and a private Drive folder.
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.keys(HEADERS).forEach((sheetName) => {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    if (sheet.getLastRow() === 0) {
      const headerRow = HEADERS[sheetName];
      sheet.getRange(1, 1, 1, headerRow.length).setValues([headerRow]);
      sheet.setFrozenRows(1);
    }
  });

  // Ensure FormResponses tab exists (if Google Form isn't linked yet)
  if (!ss.getSheetByName(SHEET_NAMES.FORM_RESPONSES)) {
    const formSheet = ss.insertSheet(SHEET_NAMES.FORM_RESPONSES);
    formSheet.getRange(1, 1, 1, 10).setValues([[
      'ประทับเวลา',
      'รหัสพนักงาน',
      'ชื่อ-นามสกุล',
      'ประเภทการลา',
      'รูปแบบการลา',
      'วันที่เริ่มลา',
      'วันที่สิ้นสุดการลา',
      'จำนวนวัน/นาที',
      'หมายเหตุ',
      'ไฟล์แนบ',
    ]]);
    formSheet.setFrozenRows(1);
  }

  // Seed default settings if Settings tab only has header
  const settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (settingsSheet.getLastRow() <= 1) {
    const rows = Object.entries(DEFAULT_SETTINGS).map(([k, v]) => [k, v]);
    settingsSheet.getRange(2, 1, rows.length, 2).setValues(rows);
  }

  // Create private Drive folder for attachments if not yet configured
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ATTACHMENTS_FOLDER_ID')) {
    const folder = DriveApp.createFolder('TimeStamp_Attachments_Private');
    // Explicitly ensure folder is private (not shared via link)
    folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    props.setProperty('ATTACHMENTS_FOLDER_ID', folder.getId());
  }

  Logger.log('setupDatabase() completed successfully.');
}

/**
 * Optional helper: Install a daily weekday trigger at 08:00 (Asia/Bangkok)
 * to send upcoming leave reminders to Microsoft Teams.
 */
function installDailyTeamsTrigger() {
  const existing = ScriptApp.getProjectTriggers();
  existing.forEach((t) => {
    if (t.getHandlerFunction() === 'sendDailyTeamsLeaveAlert') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('sendDailyTeamsLeaveAlert')
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .inTimezone('Asia/Bangkok')
    .create();

  Logger.log('Installed daily 08:00 Asia/Bangkok trigger for sendDailyTeamsLeaveAlert.');
}

/* ============================================================================
 * 2. HTTP ENTRY POINTS (doGet = Public Read-Only, doPost = Admin Write)
 * ==========================================================================*/

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || 'getPublicSummary';

    switch (action) {
      case 'health':
        return jsonResponse({ ok: true, service: 'TimeStamp API', version: '2.0.0' });

      case 'getPublicSummary': {
        const fy = parseInt(params.fiscalYear, 10) || getCurrentFiscalYear();
        return jsonResponse({
          ok: true,
          fiscalYear: fy,
          data: buildPublicSummary(fy),
        });
      }

      case 'getUpcomingLeaves': {
        const days = Math.min(Math.max(parseInt(params.days, 10) || 7, 1), 31);
        return jsonResponse({
          ok: true,
          days: days,
          data: getUpcomingLeavesData(days),
        });
      }

      default:
        return jsonResponse({ ok: false, error: 'Unknown GET action: ' + action });
    }
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: 'Empty request body' });
    }

    const body = JSON.parse(e.postData.contents);
    const action = body.action;

    // Verify Admin Passcode for EVERY POST request
    if (!verifyAdminPasscode(body.adminPasscode)) {
      return jsonResponse({ ok: false, error: 'Unauthorized: รหัสผ่าน Admin ไม่ถูกต้อง' });
    }

    switch (action) {
      case 'verifyAdmin':
        return jsonResponse({ ok: true, authenticated: true });

      case 'getAdminBootstrap': {
        const fy = parseInt(body.fiscalYear, 10) || getCurrentFiscalYear();
        return jsonResponse({
          ok: true,
          fiscalYear: fy,
          data: {
            employees: readSheetObjects(SHEET_NAMES.EMPLOYEES),
            formResponses: readFormResponsesNormalized(),
            adjustments: readSheetObjects(SHEET_NAMES.LEAVE_ADJUSTMENTS),
            holidays: readSheetObjects(SHEET_NAMES.HOLIDAYS),
            settings: getSettingsMap(),
            reconcileLog: readSheetObjects(SHEET_NAMES.RECONCILE_LOG),
            publicSummary: buildPublicSummary(fy),
          },
        });
      }

      case 'upsertEmployee':
        return jsonResponse({ ok: true, employee: upsertEmployeeRecord(body.employee) });

      case 'addAdjustment':
        return jsonResponse({ ok: true, adjustment: appendAdjustmentRecord(body.adjustment) });

      case 'deleteAdjustment':
        return jsonResponse({ ok: true, deleted: deleteRowById(SHEET_NAMES.LEAVE_ADJUSTMENTS, body.id) });

      case 'uploadAttachment':
        return jsonResponse({ ok: true, file: uploadPrivateAttachment(body) });

      case 'saveReconcileNote':
        return jsonResponse({ ok: true, note: upsertReconcileNote(body.note) });

      case 'saveSettings':
        saveSettingsMap(body.settings || {});
        return jsonResponse({ ok: true, settings: getSettingsMap() });

      case 'saveHolidays':
        replaceHolidays(body.holidays || []);
        return jsonResponse({ ok: true, count: (body.holidays || []).length });

      case 'sendTeamsTestAlert': {
        const result = sendDailyTeamsLeaveAlert(true);
        return jsonResponse({ ok: true, result: result });
      }

      default:
        return jsonResponse({ ok: false, error: 'Unknown POST action: ' + action });
    }
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

/* ============================================================================
 * 3. FISCAL YEAR & VACATION ACCRUAL ENGINE (Oct 1, +10 days, Cap 20 / 30)
 * ==========================================================================*/

/**
 * Thai Fiscal Year: Oct 1 (year-1) to Sep 30 (year).
 * Example: Oct 1, 2026 belongs to Fiscal Year 2027 (ปีงบประมาณ 2570).
 */
function getCurrentFiscalYear(refDate) {
  const d = refDate ? new Date(refDate) : new Date();
  const year = d.getFullYear();
  const month = d.getMonth() + 1; // 1..12
  return month >= 10 ? year + 1 : year;
}

function getFiscalYearBounds(fiscalYear) {
  return {
    start: (fiscalYear - 1) + '-10-01',
    end: fiscalYear + '-09-30',
  };
}

/**
 * Calculates years of service as of Oct 1 of the given fiscal year.
 */
function calcTenureYearsAtFiscalStart(startDateStr, fiscalYear) {
  if (!startDateStr) return 0;
  const start = parseDateSafe(startDateStr);
  if (!start) return 0;
  const fyStart = new Date(fiscalYear - 1, 9, 1); // Oct 1
  let years = fyStart.getFullYear() - start.getFullYear();
  const mDiff = fyStart.getMonth() - start.getMonth();
  if (mDiff < 0 || (mDiff === 0 && fyStart.getDate() < start.getDate())) {
    years--;
  }
  return Math.max(0, years);
}

/**
 * Computes vacation entitlement for a given employee & fiscal year:
 * - Tenure < 10 years  => cap 20 days
 * - Tenure >= 10 years => cap 30 days
 * - Annual grant on Oct 1 => +10 days
 * - available = min(carryOver + grant, cap)
 */
function computeVacationEntitlement(employee, fiscalYear, settings) {
  const annualGrant = Number(settings.annualVacationGrant || 10);
  const capUnder10 = Number(settings.capUnder10Years || 20);
  const capOver10 = Number(settings.capOverOrEqual10Years || 30);

  const tenureYears = calcTenureYearsAtFiscalStart(employee.startDate, fiscalYear);
  const cap = tenureYears >= 10 ? capOver10 : capUnder10;

  const openingFY = parseInt(employee.openingFiscalYear, 10) || fiscalYear;
  const carryOver = openingFY === fiscalYear ? Math.max(0, Number(employee.openingVacationDays || 0)) : 0;

  const rawTotal = carryOver + annualGrant;
  const available = Math.min(rawTotal, cap);
  const forfeited = Math.max(0, rawTotal - cap);

  return {
    tenureYears: tenureYears,
    cap: cap,
    carryOver: carryOver,
    annualGrant: annualGrant,
    available: available,
    forfeited: forfeited,
  };
}

/* ============================================================================
 * 4. PUBLIC SUMMARY BUILDER (PDPA-Safe Read-Only View)
 * ==========================================================================*/

function buildPublicSummary(fiscalYear) {
  const settings = getSettingsMap();
  const bounds = getFiscalYearBounds(fiscalYear);
  const employees = readSheetObjects(SHEET_NAMES.EMPLOYEES);
  const formLeaves = readFormResponsesNormalized();
  const adjustments = readSheetObjects(SHEET_NAMES.LEAVE_ADJUSTMENTS);
  const holidays = readSheetObjects(SHEET_NAMES.HOLIDAYS);

  const byEmp = {};

  employees.forEach((emp) => {
    const id = String(emp.employeeId || '').trim();
    if (!id) return;
    const vac = computeVacationEntitlement(emp, fiscalYear, settings);
    byEmp[id] = {
      employeeId: id,
      fullName: emp.fullName || '',
      department: emp.department || '',
      tenureYears: vac.tenureYears,
      vacationCap: vac.cap,
      vacationCarryOver: vac.carryOver,
      vacationGrant: vac.annualGrant,
      vacationAvailable: vac.available,
      vacationForfeited: vac.forfeited,
      vacationUsed: 0,
      vacationRemaining: vac.available,
      personalUsed: 0,
      sickUsed: 0,
      hourLeaveMinutes: 0,
      fieldworkCount: 0,
      forgotScanCount: 0,
      lateCount: 0,
      lateMinutes: 0,
      ot3Count: 0,
      ot8Count: 0,
      hasAttachmentCount: 0,
      monthlyLeaves: {}, // { 'YYYY-MM': [{ date, category, amount, unit, source, hasAttachment }] }
    };
  });

  function ensureEmp(id, name) {
    const key = String(id || '').trim() || ('NAME:' + String(name || 'ไม่ระบุ').trim());
    if (!byEmp[key]) {
      byEmp[key] = {
        employeeId: String(id || '').trim(),
        fullName: name || '',
        department: '',
        tenureYears: 0,
        vacationCap: Number(settings.capUnder10Years || 20),
        vacationCarryOver: 0,
        vacationGrant: Number(settings.annualVacationGrant || 10),
        vacationAvailable: Number(settings.annualVacationGrant || 10),
        vacationForfeited: 0,
        vacationUsed: 0,
        vacationRemaining: Number(settings.annualVacationGrant || 10),
        personalUsed: 0,
        sickUsed: 0,
        hourLeaveMinutes: 0,
        fieldworkCount: 0,
        forgotScanCount: 0,
        lateCount: 0,
        lateMinutes: 0,
        ot3Count: 0,
        ot8Count: 0,
        hasAttachmentCount: 0,
        monthlyLeaves: {},
      };
    }
    return byEmp[key];
  }

  // Merge Google Form responses within fiscal year
  formLeaves.forEach((rec) => {
    if (!rec.date || rec.date < bounds.start || rec.date > bounds.end) return;
    const target = ensureEmp(rec.employeeId, rec.employeeName);
    applyMetric(target, rec.category, rec.amount, rec.unit);
    if (rec.hasAttachment) target.hasAttachmentCount += 1;

    const ym = rec.date.slice(0, 7);
    if (!target.monthlyLeaves[ym]) target.monthlyLeaves[ym] = [];
    // PDPA-safe: NO attachment URL, NO medical reason text
    target.monthlyLeaves[ym].push({
      date: rec.date,
      endDate: rec.endDate || rec.date,
      category: rec.category,
      amount: rec.amount,
      unit: rec.unit,
      source: 'google_form',
      hasAttachment: Boolean(rec.hasAttachment),
    });
  });

  // Merge Admin adjustments / retrospective records within fiscal year
  adjustments.forEach((adj) => {
    const adjFY = parseInt(adj.fiscalYear, 10) || (adj.date ? getCurrentFiscalYear(adj.date) : fiscalYear);
    if (adjFY !== fiscalYear) return;

    const target = ensureEmp(adj.employeeId, adj.employeeName);
    const amount = Number(adj.amount || 0);
    const unit = adj.unit || 'days';
    applyMetric(target, adj.category, amount, unit);
    const hasAttachment = Boolean(adj.attachmentFileId);
    if (hasAttachment) target.hasAttachmentCount += 1;

    const ym = adj.date ? String(adj.date).slice(0, 7) : 'opening_balance';
    if (!target.monthlyLeaves[ym]) target.monthlyLeaves[ym] = [];
    target.monthlyLeaves[ym].push({
      date: adj.date || '',
      endDate: adj.endDate || adj.date || '',
      category: adj.category,
      amount: amount,
      unit: unit,
      source: adj.recordMode || 'manual',
      hasAttachment: hasAttachment,
    });
  });

  // Finalize remaining vacation days
  const rows = Object.values(byEmp).map((row) => {
    row.vacationRemaining = round2(row.vacationAvailable - row.vacationUsed);
    row.vacationUsed = round2(row.vacationUsed);
    row.personalUsed = round2(row.personalUsed);
    row.sickUsed = round2(row.sickUsed);
    return row;
  });

  return {
    fiscalYear: fiscalYear,
    bounds: bounds,
    generatedAt: new Date().toISOString(),
    upcomingLeaves: getUpcomingLeavesData(Number(settings.teamsAlertLookaheadDays || 7)),
    holidays: holidays,
    employees: rows,
  };
}

function applyMetric(target, category, amount, unit) {
  const val = Number(amount || 0);
  switch (category) {
    case 'vacation':
      target.vacationUsed += val;
      break;
    case 'personal':
      target.personalUsed += val;
      break;
    case 'sick':
      target.sickUsed += val;
      break;
    case 'hour_leave':
      target.hourLeaveMinutes += val;
      break;
    case 'fieldwork':
      target.fieldworkCount += val;
      break;
    case 'forgot_scan':
      target.forgotScanCount += val;
      break;
    case 'late':
      if (unit === 'minutes') {
        target.lateMinutes += val;
        if (val > 0) target.lateCount += 1;
      } else {
        target.lateCount += val;
      }
      break;
    case 'ot3':
      target.ot3Count += val;
      break;
    case 'ot8':
      target.ot8Count += val;
      break;
    default:
      break;
  }
}

/* ============================================================================
 * 5. UPCOMING LEAVES & MICROSOFT TEAMS WORKFLOW ALERTS
 * ==========================================================================*/

function getUpcomingLeavesData(lookaheadDays) {
  const tz = 'Asia/Bangkok';
  const today = new Date();
  const todayStr = Utilities.formatDate(today, tz, 'yyyy-MM-dd');
  const endDate = new Date(today.getTime() + lookaheadDays * 24 * 60 * 60 * 1000);
  const endStr = Utilities.formatDate(endDate, tz, 'yyyy-MM-dd');

  const combined = [];

  readFormResponsesNormalized().forEach((rec) => {
    if (!rec.date) return;
    const recEnd = rec.endDate || rec.date;
    if (recEnd >= todayStr && rec.date <= endStr) {
      combined.push({
        date: rec.date,
        endDate: recEnd,
        employeeId: rec.employeeId,
        employeeName: rec.employeeName,
        category: rec.category,
        leaveLabel: categoryToThaiLabel(rec.category),
        source: 'google_form',
      });
    }
  });

  readSheetObjects(SHEET_NAMES.LEAVE_ADJUSTMENTS).forEach((adj) => {
    if (!adj.date || adj.recordMode === 'opening_balance') return;
    if (!['vacation', 'personal', 'sick', 'hour_leave', 'fieldwork'].includes(adj.category)) return;
    const recEnd = adj.endDate || adj.date;
    if (recEnd >= todayStr && adj.date <= endStr) {
      combined.push({
        date: String(adj.date).slice(0, 10),
        endDate: String(recEnd).slice(0, 10),
        employeeId: adj.employeeId || '',
        employeeName: adj.employeeName || '',
        category: adj.category,
        leaveLabel: categoryToThaiLabel(adj.category),
        source: 'manual',
      });
    }
  });

  combined.sort((a, b) => (a.date > b.date ? 1 : -1));
  return {
    today: todayStr,
    until: endStr,
    items: combined,
  };
}

/**
 * Triggered daily (or via Admin test button) to post upcoming leave summary to MS Teams.
 * Uses Power Automate Workflow Webhook (Adaptive Card format).
 */
function sendDailyTeamsLeaveAlert(isTest) {
  const props = PropertiesService.getScriptProperties();
  const webhookUrl = props.getProperty('MS_TEAMS_WEBHOOK_URL');
  if (!webhookUrl) {
    throw new Error('ยังไม่ได้ตั้งค่า MS_TEAMS_WEBHOOK_URL ใน Script Properties');
  }

  const settings = getSettingsMap();
  const lookaheadDays = Number(settings.teamsAlertLookaheadDays || 3);
  const upcoming = getUpcomingLeavesData(lookaheadDays);

  // Skip empty alerts on scheduled runs (always send when testing)
  if (!isTest && upcoming.items.length === 0) {
    return { sent: false, reason: 'ไม่มีรายการลาในช่วง ' + lookaheadDays + ' วันข้างหน้า' };
  }

  const lines = upcoming.items.length > 0
    ? upcoming.items.map((item) => {
        const rangeText = item.endDate && item.endDate !== item.date
          ? item.date + ' ถึง ' + item.endDate
          : item.date;
        return '- **' + item.employeeName + '** — ' + item.leaveLabel + ' (' + rangeText + ')';
      }).join('\n')
    : '_ไม่มีรายการแจ้งลาในช่วง ' + lookaheadDays + ' วันข้างหน้า (ข้อความทดสอบระบบ)_';

  const payload = {
    type: 'message',
    attachments: [
      {
        contentType: 'application/vnd.microsoft.card.adaptive',
        contentUrl: null,
        content: {
          $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
          type: 'AdaptiveCard',
          version: '1.4',
          body: [
            {
              type: 'TextBlock',
              size: 'Medium',
              weight: 'Bolder',
              text: isTest
                ? '🔔 [ทดสอบ] แจ้งเตือนวางแผนกำลังพล (ระบบ TimeStamp)'
                : '🔔 แจ้งเตือนวางแผนกำลังพลล่วงหน้า (' + upcoming.today + ')',
            },
            {
              type: 'TextBlock',
              wrap: true,
              text: 'รายการแจ้งลาช่วง ' + upcoming.today + ' ถึง ' + upcoming.until + ':',
            },
            {
              type: 'TextBlock',
              wrap: true,
              text: lines,
            },
          ],
        },
      },
    ],
  };

  const resp = UrlFetchApp.fetch(webhookUrl, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  const code = resp.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error('MS Teams Webhook ตอบกลับ HTTP ' + code + ': ' + resp.getContentText());
  }

  return { sent: true, statusCode: code, count: upcoming.items.length };
}

/* ============================================================================
 * 6. PRIVATE GOOGLE DRIVE ATTACHMENT UPLOAD (Medical Certs / Leave Docs)
 * ==========================================================================*/

function uploadPrivateAttachment(body) {
  const props = PropertiesService.getScriptProperties();
  const rootFolderId = props.getProperty('ATTACHMENTS_FOLDER_ID');
  if (!rootFolderId) {
    throw new Error('ยังไม่ได้ตั้งค่า ATTACHMENTS_FOLDER_ID (กรุณารัน setupDatabase ก่อน)');
  }

  const fileName = String(body.fileName || 'attachment.jpg').replace(/[^\w.\-\u0E00-\u0E7F]/g, '_');
  const mimeType = body.mimeType || 'image/jpeg';
  const base64Data = body.base64Data || '';
  if (!base64Data) {
    throw new Error('ไม่พบข้อมูลไฟล์สำหรับอัปโหลด');
  }

  // Enforce reasonable server-side size limit (~5 MB decoded)
  const decoded = Utilities.base64Decode(base64Data);
  if (decoded.length > 5 * 1024 * 1024) {
    throw new Error('ขนาดไฟล์เกิน 5 MB กรุณาบีบอัดก่อนอัปโหลด');
  }

  const rootFolder = DriveApp.getFolderById(rootFolderId);
  const subFolderName = String(body.fiscalMonth || Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM'));
  const subFolders = rootFolder.getFoldersByName(subFolderName);
  const targetFolder = subFolders.hasNext() ? subFolders.next() : rootFolder.createFolder(subFolderName);

  // Enforce private sharing (PDPA protection)
  targetFolder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);

  const safePrefix = body.employeeId ? String(body.employeeId).replace(/[^\w-]/g, '') + '_' : '';
  const blob = Utilities.newBlob(decoded, mimeType, safePrefix + fileName);
  const file = targetFolder.createFile(blob);
  file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);

  return {
    fileId: file.getId(),
    fileName: file.getName(),
    sizeBytes: decoded.length,
    folder: subFolderName,
  };
}

/* ============================================================================
 * 7. CRUD HELPERS FOR SHEETS
 * ==========================================================================*/

function upsertEmployeeRecord(emp) {
  if (!emp || !emp.employeeId) throw new Error('ต้องระบุรหัสพนักงาน (employeeId)');
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.EMPLOYEES);
  const headers = HEADERS.Employees;
  const rows = sheet.getDataRange().getValues();
  const idStr = String(emp.employeeId).trim();
  const now = new Date().toISOString();

  const record = [
    idStr,
    String(emp.fullName || '').trim(),
    String(emp.department || '').trim(),
    String(emp.startDate || '').trim(),
    Number(emp.openingVacationDays || 0),
    parseInt(emp.openingFiscalYear, 10) || getCurrentFiscalYear(),
    emp.status || 'active',
    now,
  ];

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === idStr) {
      sheet.getRange(i + 1, 1, 1, headers.length).setValues([record]);
      return arrayToObj(headers, record);
    }
  }

  sheet.appendRow(record);
  return arrayToObj(headers, record);
}

function appendAdjustmentRecord(adj) {
  if (!adj || !adj.employeeId || !adj.category) {
    throw new Error('ข้อมูลไม่ครบ: ต้องระบุ employeeId และ category');
  }
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.LEAVE_ADJUSTMENTS);
  const headers = HEADERS.LeaveAdjustments;
  const id = adj.id || ('ADJ-' + Utilities.getUuid().slice(0, 8));
  const now = new Date().toISOString();

  const record = [
    id,
    adj.recordMode || 'daily',
    parseInt(adj.fiscalYear, 10) || (adj.date ? getCurrentFiscalYear(adj.date) : getCurrentFiscalYear()),
    String(adj.date || ''),
    String(adj.endDate || adj.date || ''),
    String(adj.employeeId).trim(),
    String(adj.employeeName || '').trim(),
    String(adj.category).trim(),
    Number(adj.amount || 0),
    String(adj.unit || 'days'),
    String(adj.note || ''),
    String(adj.attachmentFileId || ''),
    String(adj.attachmentName || ''),
    now,
    String(adj.createdBy || 'admin'),
  ];

  sheet.appendRow(record);
  return arrayToObj(headers, record);
}

function upsertReconcileNote(note) {
  if (!note || !note.date || !note.employeeId) {
    throw new Error('ต้องระบุ date และ employeeId');
  }
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.RECONCILE_LOG);
  const headers = HEADERS.ReconcileLog;
  const rows = sheet.getDataRange().getValues();
  const id = note.id || (note.date + '_' + note.employeeId + '_' + (note.issueType || 'check'));
  const now = new Date().toISOString();

  const record = [
    id,
    parseInt(note.fiscalYear, 10) || getCurrentFiscalYear(note.date),
    String(note.date),
    String(note.employeeId).trim(),
    String(note.employeeName || '').trim(),
    String(note.issueType || ''),
    String(note.status || 'pending'),
    String(note.note || ''),
    now,
  ];

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === id) {
      sheet.getRange(i + 1, 1, 1, headers.length).setValues([record]);
      return arrayToObj(headers, record);
    }
  }

  sheet.appendRow(record);
  return arrayToObj(headers, record);
}

function deleteRowById(sheetName, id) {
  if (!id) return false;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

function getSettingsMap() {
  const result = Object.assign({}, DEFAULT_SETTINGS);
  const rows = readSheetObjects(SHEET_NAMES.SETTINGS);
  rows.forEach((r) => {
    if (r.key) result[String(r.key)] = String(r.value);
  });
  return result;
}

function saveSettingsMap(settingsObj) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SETTINGS);
  const merged = Object.assign({}, getSettingsMap(), settingsObj);
  sheet.clearContents();
  const out = [['key', 'value']].concat(Object.entries(merged).map(([k, v]) => [k, String(v)]));
  sheet.getRange(1, 1, out.length, 2).setValues(out);
}

function replaceHolidays(holidays) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.HOLIDAYS);
  sheet.clearContents();
  const out = [HEADERS.Holidays].concat(
    holidays.map((h) => [
      String(h.date || ''),
      String(h.name || ''),
      parseInt(h.fiscalYear, 10) || (h.date ? getCurrentFiscalYear(h.date) : getCurrentFiscalYear()),
    ])
  );
  sheet.getRange(1, 1, out.length, HEADERS.Holidays.length).setValues(out);
}

/* ============================================================================
 * 8. FORM RESPONSES PARSER & UTILITIES
 * ==========================================================================*/

function readFormResponsesNormalized() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.FORM_RESPONSES);
  if (!sheet || sheet.getLastRow() <= 1) return [];

  const values = sheet.getDataRange().getValues();
  const headers = values[0].map((h) => String(h || '').trim());

  const findCol = (keywords) =>
    headers.findIndex((h) => keywords.some((kw) => h.toLowerCase().includes(kw.toLowerCase())));

  const idxId = findCol(['รหัสพนักงาน', 'รหัส', 'employee']);
  const idxName = findCol(['ชื่อ', 'เจ้าหน้าที่', 'name']);
  const idxType = findCol(['ประเภท', 'ชนิด', 'type']);
  const idxFormat = findCol(['รูปแบบ', 'ช่วงเวลา', 'format']);
  const idxStart = findCol(['วันที่เริ่ม', 'ตั้งแต่วันที่', 'วันที่ลา', 'start']);
  const idxEnd = findCol(['วันที่สิ้นสุด', 'ถึงวันที่', 'end']);
  const idxAmount = findCol(['จำนวน', 'นาที', 'amount']);
  const idxAttach = findCol(['ไฟล์', 'ใบรับรอง', 'แนบ', 'file', 'attachment']);

  const out = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const startDate = formatDateISO(idxStart >= 0 ? row[idxStart] : '');
    if (!startDate) continue;

    const endDate = formatDateISO(idxEnd >= 0 ? row[idxEnd] : '') || startDate;
    const rawType = idxType >= 0 ? String(row[idxType] || '') : '';
    const rawFormat = idxFormat >= 0 ? String(row[idxFormat] || '') : '';
    const category = mapThaiLeaveTypeToCategory(rawType);

    let amount = idxAmount >= 0 ? Number(row[idxAmount]) : NaN;
    let unit = category === 'hour_leave' ? 'minutes' : (category === 'fieldwork' || category === 'forgot_scan' ? 'times' : 'days');

    if (isNaN(amount) || amount <= 0) {
      if (rawFormat.includes('ครึ่งวัน')) {
        amount = 0.5;
      } else if (unit === 'days') {
        amount = countInclusiveDays(startDate, endDate);
      } else {
        amount = 1;
      }
    }

    const rawAttach = idxAttach >= 0 ? String(row[idxAttach] || '').trim() : '';

    out.push({
      rowNumber: i + 1,
      employeeId: idxId >= 0 ? String(row[idxId] || '').trim() : '',
      employeeName: idxName >= 0 ? String(row[idxName] || '').trim() : '',
      category: category,
      rawType: rawType,
      leaveFormat: rawFormat,
      date: startDate,
      endDate: endDate,
      amount: amount,
      unit: unit,
      hasAttachment: Boolean(rawAttach),
    });
  }
  return out;
}

function mapThaiLeaveTypeToCategory(rawType) {
  const s = String(rawType || '');
  if (s.includes('พักร้อน') || s.includes('พักผ่อน')) return 'vacation';
  if (s.includes('กิจ')) return 'personal';
  if (s.includes('ป่วย')) return 'sick';
  if (s.includes('ชั่วโมง')) return 'hour_leave';
  if (s.includes('นอกสถานที่') || s.includes('ไปราชการ')) return 'fieldwork';
  if (s.includes('ลืม')) return 'forgot_scan';
  return 'personal';
}

function categoryToThaiLabel(cat) {
  const map = {
    vacation: 'ลาพักร้อน',
    personal: 'ลากิจ',
    sick: 'ลาป่วย',
    hour_leave: 'ลาชั่วโมง',
    fieldwork: 'ปฏิบัติงานนอกสถานที่',
    forgot_scan: 'ลืมประทับตรา',
    late: 'สาย',
    ot3: 'OT3',
    ot8: 'OT8',
  };
  return map[cat] || cat;
}

function readSheetObjects(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map((h) => String(h).trim());
  const out = [];
  for (let i = 1; i < values.length; i++) {
    if (values[i].every((cell) => cell === '' || cell === null)) continue;
    out.push(arrayToObj(headers, values[i]));
  }
  return out;
}

function arrayToObj(headers, row) {
  const obj = {};
  headers.forEach((h, idx) => {
    const val = row[idx];
    if (val instanceof Date) {
      obj[h] = Utilities.formatDate(val, 'Asia/Bangkok', 'yyyy-MM-dd');
    } else {
      obj[h] = val;
    }
  });
  return obj;
}

function verifyAdminPasscode(provided) {
  const expected = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSCODE');
  if (!expected || !provided) return false;
  const a = String(provided);
  const b = String(expected);
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

function formatDateISO(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Bangkok', 'yyyy-MM-dd');
  }
  const str = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) return str.slice(0, 10);
  const parsed = parseDateSafe(str);
  return parsed ? Utilities.formatDate(parsed, 'Asia/Bangkok', 'yyyy-MM-dd') : '';
}

function parseDateSafe(str) {
  if (!str) return null;
  if (str instanceof Date) return str;
  const s = String(str).trim();
  // Support DD/MM/YYYY (including Buddhist Era > 2400)
  const dmy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (dmy) {
    let year = parseInt(dmy[3], 10);
    if (year > 2400) year -= 543;
    return new Date(year, parseInt(dmy[2], 10) - 1, parseInt(dmy[1], 10));
  }
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function countInclusiveDays(startISO, endISO) {
  const s = new Date(startISO + 'T00:00:00');
  const e = new Date(endISO + 'T00:00:00');
  const diff = Math.round((e - s) / (24 * 60 * 60 * 1000)) + 1;
  return Math.max(1, diff);
}

function round2(n) {
  return Math.round((Number(n) || 0) * 100) / 100;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
