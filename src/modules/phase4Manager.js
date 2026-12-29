import { formatThaiDate } from './leaveCsvParser.js';

const THAI_MONTH_NAMES = [
  'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
  'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม',
];

const CATEGORY_LABELS = {
  vacation: 'ลาพักร้อน',
  personal: 'ลากิจ',
  sick: 'ลาป่วย',
  late: 'สาย',
  ot3: 'OT3',
  ot8: 'OT8',
  hour_leave: 'ลาชั่วโมง',
  fieldwork: 'นอกสถานที่',
  forgot_scan: 'ลืมประทับตรา',
};

const SOURCE_LABELS = {
  google_form: 'Google Form',
  daily: 'บันทึกย้อนหลัง',
  manual: 'บันทึกย้อนหลัง',
  opening_balance: 'ยอดยกมา',
};

const UNIT_LABELS = {
  days: 'วัน',
  times: 'ครั้ง',
  minutes: 'นาที',
};

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatYearMonthThai(ym) {
  if (ym === 'opening_balance') return 'ยอดยกมาต้นงวด';
  const parts = String(ym || '').split('-');
  if (parts.length !== 2) return ym;
  const yr = parseInt(parts[0], 10) + 543;
  const mo = parseInt(parts[1], 10) - 1;
  return `${THAI_MONTH_NAMES[mo] || parts[1]} ${yr}`;
}

function getFiscalYearMonths(fiscalYear) {
  const fy = Number(fiscalYear);
  const months = [];
  // Oct, Nov, Dec of (fy - 1)
  for (let m = 10; m <= 12; m++) {
    months.push(`${fy - 1}-${String(m).padStart(2, '0')}`);
  }
  // Jan..Sep of fy
  for (let m = 1; m <= 9; m++) {
    months.push(`${fy}-${String(m).padStart(2, '0')}`);
  }
  return months;
}

function addDaysISO(baseISO, deltaDays) {
  const d = new Date(`${baseISO}T00:00:00`);
  d.setDate(d.getDate() + deltaDays);
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

export function createPhase4Manager({ getApiClient, isAdminAuthenticated }) {
  let latestSummary = null;

  // DOM: 3-tier upcoming alerts
  const todayCountEl = document.getElementById('upcoming-today-count');
  const todayListEl = document.getElementById('upcoming-today-list');
  const tomorrowCountEl = document.getElementById('upcoming-tomorrow-count');
  const tomorrowListEl = document.getElementById('upcoming-tomorrow-list');
  const weekCountEl = document.getElementById('upcoming-week-count');
  const weekListEl = document.getElementById('upcoming-week-list');

  // DOM: Summary filters & table
  const filterDeptSelect = document.getElementById('cloud-filter-dept');
  const searchStaffInput = document.getElementById('cloud-search-staff');
  const summaryTbody = document.getElementById('cloud-summary-tbody');

  // DOM: Monthly breakdown
  const breakdownMonthSelect = document.getElementById('cloud-breakdown-month');
  const breakdownTbody = document.getElementById('cloud-monthly-breakdown-tbody');

  // DOM: MS Teams controls
  const teamsDaysInput = document.getElementById('teams-lookahead-days');
  const btnSaveTeamsDays = document.getElementById('btn-save-teams-days');
  const btnTestTeamsAlert = document.getElementById('btn-test-teams-alert');
  const teamsAlertStatus = document.getElementById('teams-alert-status');

  function renderUpcoming3Tier(upcomingData) {
    const today = upcomingData?.today || new Date().toISOString().slice(0, 10);
    const tomorrow = addDaysISO(today, 1);
    const items = upcomingData?.items || [];

    const todayItems = [];
    const tomorrowItems = [];
    const weekItems = [];

    items.forEach((item) => {
      const start = item.date;
      const end = item.endDate || item.date;
      if (start <= today && end >= today) {
        todayItems.push(item);
      }
      if (start <= tomorrow && end >= tomorrow) {
        tomorrowItems.push(item);
      }
      if (end > tomorrow) {
        weekItems.push(item);
      }
    });

    const formatList = (list, emptyMsg) => {
      if (list.length === 0) return `<span class="text-muted">${emptyMsg}</span>`;
      return list
        .map((item) => {
          const range =
            item.endDate && item.endDate !== item.date
              ? `${formatThaiDate(item.date)} – ${formatThaiDate(item.endDate)}`
              : formatThaiDate(item.date);
          return `• <strong>${escapeHtml(item.employeeName || item.employeeId)}</strong> — ${escapeHtml(item.leaveLabel)} <span style="opacity:0.75;">(${range})</span>`;
        })
        .join('<br/>');
    };

    if (todayCountEl) todayCountEl.textContent = String(todayItems.length);
    if (todayListEl) todayListEl.innerHTML = formatList(todayItems, 'ไม่มีเจ้าหน้าที่ลาวันนี้');
    if (tomorrowCountEl) tomorrowCountEl.textContent = String(tomorrowItems.length);
    if (tomorrowListEl) tomorrowListEl.innerHTML = formatList(tomorrowItems, 'ไม่มีเจ้าหน้าที่ลาพรุ่งนี้');
    if (weekCountEl) weekCountEl.textContent = String(weekItems.length);
    if (weekListEl) weekListEl.innerHTML = formatList(weekItems, 'ไม่มีรายการแจ้งลาในช่วง 2–7 วันข้างหน้า');
  }

  function populateDeptFilter(employees) {
    if (!filterDeptSelect) return;
    const prev = filterDeptSelect.value || 'all';
    const depts = new Set();
    (employees || []).forEach((e) => {
      if (e.department) depts.add(String(e.department).trim());
    });
    const sorted = Array.from(depts).sort((a, b) => a.localeCompare(b, 'th'));
    filterDeptSelect.innerHTML = '<option value="all">ทุกฝ่าย/หน่วยงาน</option>';
    sorted.forEach((d) => {
      const opt = document.createElement('option');
      opt.value = d;
      opt.textContent = d;
      filterDeptSelect.appendChild(opt);
    });
    filterDeptSelect.value = depts.has(prev) ? prev : 'all';
  }

  function populateMonthDropdown(fiscalYear) {
    if (!breakdownMonthSelect) return;
    const prev = breakdownMonthSelect.value || 'all';
    const months = getFiscalYearMonths(fiscalYear);
    breakdownMonthSelect.innerHTML = '<option value="all">ทั้งปีงบประมาณ</option>';
    months.forEach((ym) => {
      const opt = document.createElement('option');
      opt.value = ym;
      opt.textContent = formatYearMonthThai(ym);
      breakdownMonthSelect.appendChild(opt);
    });
    const openOpt = document.createElement('option');
    openOpt.value = 'opening_balance';
    openOpt.textContent = '📦 ยอดยกมาต้นงวด';
    breakdownMonthSelect.appendChild(openOpt);

    if (Array.from(breakdownMonthSelect.options).some((o) => o.value === prev)) {
      breakdownMonthSelect.value = prev;
    }
  }

  function getFilteredEmployees() {
    const employees = latestSummary?.employees || [];
    const dept = filterDeptSelect?.value || 'all';
    const kw = (searchStaffInput?.value || '').trim().toLowerCase();

    return employees.filter((emp) => {
      if (dept !== 'all' && String(emp.department || '').trim() !== dept) return false;
      if (kw) {
        const matchId = String(emp.employeeId || '').toLowerCase().includes(kw);
        const matchName = String(emp.fullName || '').toLowerCase().includes(kw);
        if (!matchId && !matchName) return false;
      }
      return true;
    });
  }

  function renderSummaryTable() {
    if (!summaryTbody) return;
    const filtered = getFilteredEmployees();

    if (filtered.length === 0) {
      summaryTbody.innerHTML =
        '<tr><td colspan="13" class="text-center text-muted">ไม่พบข้อมูลพนักงานในปีงบประมาณหรือตัวกรองที่เลือก</td></tr>';
      return;
    }

    summaryTbody.innerHTML = '';
    filtered.forEach((emp) => {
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
      summaryTbody.appendChild(tr);
    });
  }

  function renderMonthlyBreakdown() {
    if (!breakdownTbody) return;
    const filtered = getFilteredEmployees();
    const selectedMonth = breakdownMonthSelect?.value || 'all';

    const rows = [];
    filtered.forEach((emp) => {
      const monthlyMap = emp.monthlyLeaves || {};
      Object.entries(monthlyMap).forEach(([ym, entries]) => {
        if (!entries || entries.length === 0) return;
        if (selectedMonth !== 'all' && ym !== selectedMonth) return;
        rows.push({ ym, emp, entries });
      });
    });

    rows.sort((a, b) => {
      if (a.ym !== b.ym) return a.ym.localeCompare(b.ym);
      return String(a.emp.employeeId).localeCompare(String(b.emp.employeeId), 'th');
    });

    if (rows.length === 0) {
      breakdownTbody.innerHTML =
        '<tr><td colspan="6" class="text-center text-muted">ยังไม่มีรายการลา / สาย / OT ในเดือนที่เลือก</td></tr>';
      return;
    }

    breakdownTbody.innerHTML = '';
    rows.forEach(({ ym, emp, entries }) => {
      const chips = entries
        .map((item) => {
          const cat = CATEGORY_LABELS[item.category] || item.category;
          const unit = UNIT_LABELS[item.unit] || item.unit || '';
          const dateText = item.date
            ? item.endDate && item.endDate !== item.date
              ? `${formatThaiDate(item.date)}–${formatThaiDate(item.endDate)}`
              : formatThaiDate(item.date)
            : 'ยอดยกมา';
          const attachMark = item.hasAttachment ? ' 📎' : '';
          return `<span class="v2-date-chip">${escapeHtml(dateText)}: <strong>${escapeHtml(cat)}</strong> (${item.amount} ${escapeHtml(unit)})${attachMark}</span>`;
        })
        .join('');

      const sources = Array.from(new Set(entries.map((e) => SOURCE_LABELS[e.source] || e.source))).join(', ');

      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td><strong>${escapeHtml(formatYearMonthThai(ym))}</strong></td>
        <td>${escapeHtml(emp.employeeId)}</td>
        <td>${escapeHtml(emp.fullName)}</td>
        <td>${escapeHtml(emp.department || '-')}</td>
        <td>${chips}</td>
        <td><span class="badge badge-secondary">${escapeHtml(sources)}</span></td>
      `;
      breakdownTbody.appendChild(tr);
    });
  }

  async function applySummaryData(summary) {
    latestSummary = summary;
    populateDeptFilter(summary.employees || []);
    populateMonthDropdown(summary.fiscalYear);
    renderSummaryTable();
    renderMonthlyBreakdown();

    // Fetch 7-day upcoming leaves so the 3-tier alert cards always show full 7 days
    const api = getApiClient();
    if (api.isConfigured()) {
      try {
        const upRes = await api.getUpcomingLeaves(7);
        renderUpcoming3Tier(upRes.data);
      } catch {
        renderUpcoming3Tier(summary.upcomingLeaves);
      }
    } else {
      renderUpcoming3Tier(summary.upcomingLeaves);
    }
  }

  function bindEvents() {
    filterDeptSelect?.addEventListener('change', () => {
      renderSummaryTable();
      renderMonthlyBreakdown();
    });
    searchStaffInput?.addEventListener('input', () => {
      renderSummaryTable();
      renderMonthlyBreakdown();
    });
    breakdownMonthSelect?.addEventListener('change', renderMonthlyBreakdown);

    btnSaveTeamsDays?.addEventListener('click', async () => {
      if (!isAdminAuthenticated()) {
        alert('กรุณายืนยันรหัสผ่าน Admin ในแผง "🟢 Google Sheets Cloud" ด้านบนก่อน');
        return;
      }
      const days = Math.min(Math.max(parseInt(teamsDaysInput?.value || '3', 10) || 3, 1), 14);
      btnSaveTeamsDays.disabled = true;
      try {
        await getApiClient().saveSettings({ teamsAlertLookaheadDays: String(days) });
        if (teamsAlertStatus) {
          teamsAlertStatus.style.color = '#34d399';
          teamsAlertStatus.textContent = `✅ บันทึกค่าแจ้งเตือนล่วงหน้า ${days} วัน ลง Google Sheets แล้ว`;
        }
      } catch (err) {
        if (teamsAlertStatus) {
          teamsAlertStatus.style.color = '#f87171';
          teamsAlertStatus.textContent = `❌ บันทึกไม่สำเร็จ: ${err.message}`;
        }
      } finally {
        btnSaveTeamsDays.disabled = false;
      }
    });

    btnTestTeamsAlert?.addEventListener('click', async () => {
      if (!isAdminAuthenticated()) {
        alert('กรุณายืนยันรหัสผ่าน Admin ในแผง "🟢 Google Sheets Cloud" ด้านบนก่อนทดสอบส่งเข้า MS Teams');
        return;
      }
      btnTestTeamsAlert.disabled = true;
      btnTestTeamsAlert.textContent = '⏳ กำลังส่งเข้า MS Teams...';
      if (teamsAlertStatus) {
        teamsAlertStatus.style.color = '#60a5fa';
        teamsAlertStatus.textContent = '⏳ กำลังส่งการ์ดทดสอบไปยัง Microsoft Teams Webhook...';
      }
      try {
        const res = await getApiClient().sendTeamsTestAlert();
        if (teamsAlertStatus) {
          teamsAlertStatus.style.color = '#34d399';
          teamsAlertStatus.textContent = `✅ ส่งแจ้งเตือนทดสอบเข้า Microsoft Teams สำเร็จ! (พบรายการลา ${res.result?.count ?? 0} รายการ)`;
        }
      } catch (err) {
        if (teamsAlertStatus) {
          teamsAlertStatus.style.color = '#f87171';
          teamsAlertStatus.textContent = `❌ ส่งไม่สำเร็จ: ${err.message}`;
        }
      } finally {
        btnTestTeamsAlert.disabled = false;
        btnTestTeamsAlert.textContent = '🔔 ทดสอบส่งแจ้งเตือนเข้า MS Teams';
      }
    });
  }

  bindEvents();

  return {
    applySummaryData,
    setTeamsLookaheadDays(val) {
      if (teamsDaysInput && val) teamsDaysInput.value = String(val);
    },
  };
}
