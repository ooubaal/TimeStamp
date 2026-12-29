import { compressAttachment, formatBytes } from './fileCompressor.js';

const CATEGORY_LABELS = {
  vacation: '🏖️ ลาพักร้อน',
  personal: '📋 ลากิจ',
  sick: '🏥 ลาป่วย',
  late: '⏰ สาย',
  ot3: '🌙 OT3',
  ot8: '☀️ OT8',
  hour_leave: '⏱️ ลาชั่วโมง',
  fieldwork: '🚗 นอกสถานที่',
  forgot_scan: '🪪 ลืมประทับตรา',
};

const UNIT_LABELS = {
  days: 'วัน',
  times: 'ครั้ง',
  minutes: 'นาที',
};

const CATEGORY_DEFAULT_UNIT = {
  vacation: 'days',
  personal: 'days',
  sick: 'days',
  late: 'times',
  ot3: 'days',
  ot8: 'days',
  hour_leave: 'minutes',
  fieldwork: 'times',
  forgot_scan: 'times',
};

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function calcTenureYearsAtFiscalStart(startDateStr, fiscalYear) {
  if (!startDateStr) return 0;
  const start = new Date(startDateStr);
  if (isNaN(start.getTime())) return 0;
  const fyStart = new Date(Number(fiscalYear) - 1, 9, 1); // Oct 1
  let years = fyStart.getFullYear() - start.getFullYear();
  const mDiff = fyStart.getMonth() - start.getMonth();
  if (mDiff < 0 || (mDiff === 0 && fyStart.getDate() < start.getDate())) {
    years--;
  }
  return Math.max(0, years);
}

export function computeVacationPreview(startDateStr, openingDays, fiscalYear, annualGrant = 10) {
  const tenure = calcTenureYearsAtFiscalStart(startDateStr, fiscalYear);
  const cap = tenure >= 10 ? 30 : 20;
  const carry = Math.max(0, Number(openingDays) || 0);
  const rawTotal = carry + annualGrant;
  const available = Math.min(rawTotal, cap);
  const forfeited = Math.max(0, rawTotal - cap);
  return { tenure, cap, carry, annualGrant, available, forfeited };
}

export function createPhase3Manager({
  getApiClient,
  isAdminAuthenticated,
  getExcelEmployees,
  onCloudDataChanged,
  getCurrentFiscalYear,
}) {
  let cloudEmployees = [];
  let cloudAdjustments = [];
  let pendingCompressedFile = null;

  // DOM: Employee Management
  const empAdminNotice = document.getElementById('emp-admin-notice');
  const employeeForm = document.getElementById('employee-form');
  const empIdInput = document.getElementById('emp-id');
  const empFullNameInput = document.getElementById('emp-fullname');
  const empDeptInput = document.getElementById('emp-dept');
  const empStartDateInput = document.getElementById('emp-start-date');
  const empOpeningVacInput = document.getElementById('emp-opening-vac');
  const empOpeningFySelect = document.getElementById('emp-opening-fy');
  const empVacationPreview = document.getElementById('emp-vacation-preview');
  const btnSaveEmployee = document.getElementById('btn-save-employee');
  const btnResetEmployeeForm = document.getElementById('btn-reset-employee-form');
  const btnRefreshEmployees = document.getElementById('btn-refresh-employees');
  const btnSyncEmpFromExcel = document.getElementById('btn-sync-emp-from-excel');
  const employeesTableBody = document.getElementById('employees-table-body');

  // DOM: Adjustments / Retrospective Entries
  const adjAdminNotice = document.getElementById('adj-admin-notice');
  const adjustmentForm = document.getElementById('adjustment-form');
  const adjModeSelect = document.getElementById('adj-mode');
  const adjFiscalYearSelect = document.getElementById('adj-fiscal-year');
  const adjEmployeeSelect = document.getElementById('adj-employee-select');
  const adjEmpIdInput = document.getElementById('adj-emp-id');
  const adjEmpNameInput = document.getElementById('adj-emp-name');
  const adjCategorySelect = document.getElementById('adj-category');
  const adjDateInput = document.getElementById('adj-date');
  const adjEndDateInput = document.getElementById('adj-end-date');
  const adjAmountInput = document.getElementById('adj-amount');
  const adjUnitSelect = document.getElementById('adj-unit');
  const adjNoteInput = document.getElementById('adj-note');
  const adjFileInput = document.getElementById('adj-file-input');
  const adjSkipPdfCompress = document.getElementById('adj-skip-pdf-compress');
  const adjCompressStatus = document.getElementById('adj-compress-status');
  const adjPreviewWrap = document.getElementById('adj-preview-wrap');
  const adjPreviewImg = document.getElementById('adj-preview-img');
  const btnClearAdjFile = document.getElementById('btn-clear-adj-file');
  const btnSaveAdjustment = document.getElementById('btn-save-adjustment');
  const adjSubmitStatus = document.getElementById('adj-submit-status');
  const btnRefreshAdjustments = document.getElementById('btn-refresh-adjustments');
  const adjustmentsTableBody = document.getElementById('adjustments-table-body');

  function updateAdminNotices() {
    const authed = isAdminAuthenticated();
    if (empAdminNotice) empAdminNotice.style.display = authed ? 'none' : 'block';
    if (adjAdminNotice) adjAdminNotice.style.display = authed ? 'none' : 'block';
  }

  function updateVacationPreviewUI() {
    if (!empVacationPreview) return;
    const start = empStartDateInput?.value || '';
    const opening = empOpeningVacInput?.value || 0;
    const fy = Number(empOpeningFySelect?.value || getCurrentFiscalYear());
    const p = computeVacationPreview(start, opening, fy, 10);

    const forfeitedHtml =
      p.forfeited > 0
        ? ` <span style="color:#f87171;">(เกินเพดาน ตัดทิ้ง ${p.forfeited} วัน)</span>`
        : '';

    empVacationPreview.innerHTML = `
      💡 <strong>คำนวณสิทธิ์ปีงบประมาณ ${fy} (พ.ศ. ${fy + 543}) ณ 1 ต.ค.:</strong>
      อายุงาน <strong>${p.tenure} ปี</strong> → เพดานสะสม <strong>${p.cap} วัน</strong> |
      ยกมา ${p.carry} + เติมใหม่ ${p.annualGrant} = <strong>ใช้ได้ ${p.available} วัน</strong>${forfeitedHtml}
    `;
  }

  function populateEmployeeDropdown() {
    if (!adjEmployeeSelect) return;
    const prevVal = adjEmployeeSelect.value;
    const merged = new Map();

    cloudEmployees.forEach((e) => {
      if (e.employeeId) merged.set(String(e.employeeId), { id: String(e.employeeId), name: e.fullName || '' });
    });
    (getExcelEmployees() || []).forEach((e) => {
      if (e.id && !merged.has(String(e.id))) {
        merged.set(String(e.id), { id: String(e.id), name: e.name || '' });
      }
    });

    adjEmployeeSelect.innerHTML = '<option value="">-- เลือกพนักงาน หรือกรอกรหัสเองด้านข้าง --</option>';
    Array.from(merged.values())
      .sort((a, b) => a.id.localeCompare(b.id, 'th'))
      .forEach((emp) => {
        const opt = document.createElement('option');
        opt.value = emp.id;
        opt.textContent = `${emp.id} — ${emp.name}`;
        opt.dataset.name = emp.name;
        adjEmployeeSelect.appendChild(opt);
      });

    if (prevVal && merged.has(prevVal)) adjEmployeeSelect.value = prevVal;
  }

  function renderEmployeesTable() {
    if (!employeesTableBody) return;
    if (!cloudEmployees.length) {
      employeesTableBody.innerHTML =
        '<tr><td colspan="9" class="text-center text-muted">ยังไม่มีข้อมูลพนักงานใน Google Sheets (เพิ่มด้านบนหรือกดดึงจากไฟล์ Excel)</td></tr>';
      return;
    }

    const fy = Number(empOpeningFySelect?.value || getCurrentFiscalYear());
    employeesTableBody.innerHTML = '';

    cloudEmployees.forEach((emp) => {
      const p = computeVacationPreview(emp.startDate, emp.openingVacationDays, fy, 10);
      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td><strong>${escapeHtml(emp.employeeId)}</strong></td>
        <td>${escapeHtml(emp.fullName)}</td>
        <td>${escapeHtml(emp.department || '-')}</td>
        <td>${escapeHtml(emp.startDate || '-')}</td>
        <td>${p.tenure} ปี</td>
        <td><span class="badge badge-info">${p.cap} วัน</span></td>
        <td>${Number(emp.openingVacationDays || 0)} วัน</td>
        <td><span class="badge badge-success">${p.available} วัน</span></td>
        <td><button type="button" class="btn btn-secondary btn-sm btn-edit-emp" data-id="${escapeHtml(emp.employeeId)}">✏️ แก้ไข</button></td>
      `;
      employeesTableBody.appendChild(tr);
    });

    employeesTableBody.querySelectorAll('.btn-edit-emp').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.getAttribute('data-id');
        const emp = cloudEmployees.find((e) => String(e.employeeId) === String(id));
        if (!emp) return;
        empIdInput.value = emp.employeeId || '';
        empFullNameInput.value = emp.fullName || '';
        empDeptInput.value = emp.department || '';
        empStartDateInput.value = emp.startDate || '';
        empOpeningVacInput.value = String(emp.openingVacationDays ?? 0);
        if (emp.openingFiscalYear && empOpeningFySelect) {
          empOpeningFySelect.value = String(emp.openingFiscalYear);
        }
        updateVacationPreviewUI();
        empIdInput.focus();
      });
    });
  }

  function renderAdjustmentsTable() {
    if (!adjustmentsTableBody) return;
    if (!cloudAdjustments.length) {
      adjustmentsTableBody.innerHTML =
        '<tr><td colspan="8" class="text-center text-muted">ยังไม่มีรายการบันทึกย้อนหลังใน Google Sheets</td></tr>';
      return;
    }

    adjustmentsTableBody.innerHTML = '';
    const sorted = [...cloudAdjustments].reverse();
    sorted.forEach((adj) => {
      const modeBadge =
        adj.recordMode === 'opening_balance'
          ? '<span class="badge badge-warning">ยอดยกมา</span>'
          : '<span class="badge badge-info">รายวัน</span>';
      const dateDisplay =
        adj.recordMode === 'opening_balance'
          ? `ปีงบ ${adj.fiscalYear}`
          : adj.endDate && adj.endDate !== adj.date
            ? `${adj.date} – ${adj.endDate}`
            : adj.date || `ปีงบ ${adj.fiscalYear}`;
      const catLabel = CATEGORY_LABELS[adj.category] || adj.category;
      const unitLabel = UNIT_LABELS[adj.unit] || adj.unit || '';
      const attachHtml = adj.attachmentFileId
        ? `<span class="badge badge-success" title="${escapeHtml(adj.attachmentName || '')}">📎 แนบแล้ว (Private)</span>`
        : '<span class="text-muted">-</span>';

      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td>${modeBadge}</td>
        <td>${escapeHtml(dateDisplay)}</td>
        <td><strong>${escapeHtml(adj.employeeId)}</strong> ${escapeHtml(adj.employeeName)}</td>
        <td>${catLabel}</td>
        <td><strong>${adj.amount}</strong> ${escapeHtml(unitLabel)}</td>
        <td>${attachHtml}</td>
        <td>${escapeHtml(adj.note || '-')}</td>
        <td><button type="button" class="btn btn-danger btn-sm btn-del-adj" data-id="${escapeHtml(adj.id)}">✕</button></td>
      `;
      adjustmentsTableBody.appendChild(tr);
    });

    adjustmentsTableBody.querySelectorAll('.btn-del-adj').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const id = btn.getAttribute('data-id');
        if (!id || !confirm('ต้องการลบรายการบันทึกย้อนหลังนี้ใช่หรือไม่?')) return;
        try {
          btn.disabled = true;
          await getApiClient().deleteAdjustment(id);
          await loadAdminBootstrapData();
          if (onCloudDataChanged) await onCloudDataChanged();
        } catch (err) {
          alert(`ลบไม่สำเร็จ: ${err.message}`);
          btn.disabled = false;
        }
      });
    });
  }

  async function loadAdminBootstrapData() {
    updateAdminNotices();
    populateEmployeeDropdown();
    const api = getApiClient();
    if (!api.isConfigured() || !isAdminAuthenticated()) return;

    const fy = Number(adjFiscalYearSelect?.value || getCurrentFiscalYear());
    try {
      const res = await api.getAdminBootstrap(fy);
      cloudEmployees = res.data?.employees || [];
      cloudAdjustments = res.data?.adjustments || [];
      renderEmployeesTable();
      renderAdjustmentsTable();
      populateEmployeeDropdown();
    } catch (err) {
      console.error('Failed to load admin bootstrap:', err);
    }
  }

  function clearPendingAttachment() {
    pendingCompressedFile = null;
    if (adjFileInput) adjFileInput.value = '';
    if (adjCompressStatus) {
      adjCompressStatus.textContent = '';
      adjCompressStatus.style.color = 'var(--text-muted)';
    }
    if (adjPreviewWrap) adjPreviewWrap.style.display = 'none';
    if (adjPreviewImg) adjPreviewImg.src = '';
  }

  async function handleAttachmentSelected() {
    const file = adjFileInput?.files?.[0];
    if (!file) {
      clearPendingAttachment();
      return;
    }

    pendingCompressedFile = null;
    if (adjCompressStatus) {
      adjCompressStatus.style.color = '#60a5fa';
      adjCompressStatus.textContent = `⏳ กำลังประมวลผลและบีบอัดไฟล์ "${file.name}" (${formatBytes(file.size)})...`;
    }

    try {
      const result = await compressAttachment(file, {
        skipPdfCompression: Boolean(adjSkipPdfCompress?.checked),
        onProgress: (msg) => {
          if (adjCompressStatus) adjCompressStatus.textContent = `⏳ ${msg}`;
        },
      });
      pendingCompressedFile = result;

      const savedPct =
        result.originalSize > 0
          ? Math.max(0, Math.round((1 - result.compressedSize / result.originalSize) * 100))
          : 0;

      if (adjCompressStatus) {
        adjCompressStatus.style.color = '#34d399';
        const reasonText = result.skippedReason ? ` (${result.skippedReason})` : ` — ประหยัดพื้นที่ ${savedPct}%`;
        adjCompressStatus.textContent = `✅ พร้อมอัปโหลด: ${result.fileName} | ${formatBytes(result.originalSize)} → ${formatBytes(result.compressedSize)}${reasonText}`;
      }

      if (adjPreviewWrap && adjPreviewImg) {
        if (result.previewDataUrl) {
          adjPreviewImg.src = result.previewDataUrl;
          adjPreviewImg.style.display = 'block';
        } else {
          adjPreviewImg.style.display = 'none';
        }
        adjPreviewWrap.style.display = 'flex';
      }
    } catch (err) {
      console.error(err);
      pendingCompressedFile = null;
      if (adjCompressStatus) {
        adjCompressStatus.style.color = '#f87171';
        adjCompressStatus.textContent = `❌ ${err.message}`;
      }
      if (adjPreviewWrap) adjPreviewWrap.style.display = 'none';
    }
  }

  function bindEvents() {
    const curFY = String(getCurrentFiscalYear());
    if (empOpeningFySelect && Array.from(empOpeningFySelect.options).some((o) => o.value === curFY)) {
      empOpeningFySelect.value = curFY;
    }
    if (adjFiscalYearSelect && Array.from(adjFiscalYearSelect.options).some((o) => o.value === curFY)) {
      adjFiscalYearSelect.value = curFY;
    }

    // Live vacation preview
    [empStartDateInput, empOpeningVacInput, empOpeningFySelect].forEach((el) => {
      el?.addEventListener('input', updateVacationPreviewUI);
      el?.addEventListener('change', updateVacationPreviewUI);
    });
    updateVacationPreviewUI();

    btnResetEmployeeForm?.addEventListener('click', () => {
      employeeForm?.reset();
      updateVacationPreviewUI();
    });

    btnRefreshEmployees?.addEventListener('click', loadAdminBootstrapData);
    btnRefreshAdjustments?.addEventListener('click', loadAdminBootstrapData);

    // Save Employee
    employeeForm?.addEventListener('submit', async (e) => {
      e.preventDefault();
      if (!isAdminAuthenticated()) {
        alert('กรุณายืนยันรหัสผ่าน Admin ในแผง "🟢 Google Sheets Cloud" ด้านบนก่อนบันทึก');
        return;
      }

      btnSaveEmployee.disabled = true;
      btnSaveEmployee.textContent = '⏳ กำลังบันทึก...';
      try {
        await getApiClient().upsertEmployee({
          employeeId: empIdInput.value.trim(),
          fullName: empFullNameInput.value.trim(),
          department: empDeptInput.value.trim(),
          startDate: empStartDateInput.value,
          openingVacationDays: Number(empOpeningVacInput.value || 0),
          openingFiscalYear: Number(empOpeningFySelect.value || getCurrentFiscalYear()),
          status: 'active',
        });
        employeeForm.reset();
        updateVacationPreviewUI();
        await loadAdminBootstrapData();
        if (onCloudDataChanged) await onCloudDataChanged();
        alert('✅ บันทึกข้อมูลพนักงานลง Google Sheets สำเร็จ!');
      } catch (err) {
        alert(`❌ บันทึกไม่สำเร็จ: ${err.message}`);
      } finally {
        btnSaveEmployee.disabled = false;
        btnSaveEmployee.textContent = '💾 บันทึกข้อมูลพนักงานลง Google Sheets';
      }
    });

    // Sync employees from loaded Excel scan file
    btnSyncEmpFromExcel?.addEventListener('click', async () => {
      if (!isAdminAuthenticated()) {
        alert('กรุณายืนยันรหัสผ่าน Admin ในแผง "🟢 Google Sheets Cloud" ด้านบนก่อน');
        return;
      }
      const excelEmps = getExcelEmployees() || [];
      if (excelEmps.length === 0) {
        alert('ยังไม่มีข้อมูลพนักงานจากไฟล์ Excel กรุณานำเข้าไฟล์ Excel ในแท็บ "ตรวจสแกนบัตร" ก่อน');
        return;
      }
      const existingIds = new Set(cloudEmployees.map((e) => String(e.employeeId)));
      const newOnes = excelEmps.filter((e) => !existingIds.has(String(e.id)));
      if (newOnes.length === 0) {
        alert('รายชื่อพนักงานทั้งหมดจากไฟล์ Excel มีอยู่ใน Google Sheets แล้ว');
        return;
      }
      if (!confirm(`พบพนักงานใหม่ ${newOnes.length} คนจากไฟล์ Excel ต้องการเพิ่มเข้า Google Sheets ใช่หรือไม่?`)) {
        return;
      }

      btnSyncEmpFromExcel.disabled = true;
      btnSyncEmpFromExcel.textContent = `⏳ กำลังนำเข้า ${newOnes.length} คน...`;
      try {
        const api = getApiClient();
        const fy = Number(empOpeningFySelect?.value || getCurrentFiscalYear());
        for (const emp of newOnes) {
          await api.upsertEmployee({
            employeeId: emp.id,
            fullName: emp.name,
            department: emp.department || '',
            startDate: '',
            openingVacationDays: 0,
            openingFiscalYear: fy,
            status: 'active',
          });
        }
        await loadAdminBootstrapData();
        if (onCloudDataChanged) await onCloudDataChanged();
        alert(`✅ นำเข้าพนักงานใหม่ ${newOnes.length} คนเข้า Google Sheets สำเร็จ!`);
      } catch (err) {
        alert(`❌ เกิดข้อผิดพลาดระหว่างนำเข้า: ${err.message}`);
      } finally {
        btnSyncEmpFromExcel.disabled = false;
        btnSyncEmpFromExcel.textContent = '📥 ดึงรายชื่อจากไฟล์ Excel ที่โหลดไว้';
      }
    });

    // Adjustments UI helpers
    adjModeSelect?.addEventListener('change', () => {
      const isOpening = adjModeSelect.value === 'opening_balance';
      document.querySelectorAll('.adj-date-field').forEach((el) => {
        el.style.display = isOpening ? 'none' : 'block';
      });
    });

    adjCategorySelect?.addEventListener('change', () => {
      const defUnit = CATEGORY_DEFAULT_UNIT[adjCategorySelect.value] || 'days';
      if (adjUnitSelect) adjUnitSelect.value = defUnit;
    });

    adjEmployeeSelect?.addEventListener('change', () => {
      const opt = adjEmployeeSelect.selectedOptions?.[0];
      if (opt && opt.value) {
        adjEmpIdInput.value = opt.value;
        adjEmpNameInput.value = opt.dataset.name || '';
      }
    });

    adjFileInput?.addEventListener('change', handleAttachmentSelected);
    adjSkipPdfCompress?.addEventListener('change', () => {
      if (adjFileInput?.files?.length) handleAttachmentSelected();
    });
    btnClearAdjFile?.addEventListener('click', clearPendingAttachment);

    // Save Adjustment (+ optional compressed attachment upload to private Drive)
    adjustmentForm?.addEventListener('submit', async (e) => {
      e.preventDefault();
      if (!isAdminAuthenticated()) {
        alert('กรุณายืนยันรหัสผ่าน Admin ในแผง "🟢 Google Sheets Cloud" ด้านบนก่อนบันทึก');
        return;
      }

      btnSaveAdjustment.disabled = true;
      if (adjSubmitStatus) {
        adjSubmitStatus.style.color = '#60a5fa';
        adjSubmitStatus.textContent = '⏳ กำลังบันทึกข้อมูล...';
      }

      try {
        const api = getApiClient();
        let attachmentFileId = '';
        let attachmentName = '';

        if (pendingCompressedFile) {
          if (adjSubmitStatus) {
            adjSubmitStatus.textContent = '⏳ กำลังอัปโหลดไฟล์แนบที่บีบอัดแล้วไปยัง Google Drive (Private)...';
          }
          const dateVal = adjDateInput.value || new Date().toISOString().slice(0, 10);
          const uploadRes = await api.uploadAttachment({
            fileName: pendingCompressedFile.fileName,
            mimeType: pendingCompressedFile.mimeType,
            base64Data: pendingCompressedFile.base64Data,
            fiscalMonth: dateVal.slice(0, 7),
            employeeId: adjEmpIdInput.value.trim(),
          });
          attachmentFileId = uploadRes.file?.fileId || '';
          attachmentName = uploadRes.file?.fileName || pendingCompressedFile.fileName;
        }

        if (adjSubmitStatus) {
          adjSubmitStatus.textContent = '⏳ กำลังบันทึกรายการลง Google Sheets...';
        }

        const isOpening = adjModeSelect.value === 'opening_balance';
        await api.addAdjustment({
          recordMode: adjModeSelect.value,
          fiscalYear: Number(adjFiscalYearSelect.value || getCurrentFiscalYear()),
          date: isOpening ? '' : adjDateInput.value,
          endDate: isOpening ? '' : (adjEndDateInput.value || adjDateInput.value),
          employeeId: adjEmpIdInput.value.trim(),
          employeeName: adjEmpNameInput.value.trim(),
          category: adjCategorySelect.value,
          amount: Number(adjAmountInput.value || 0),
          unit: adjUnitSelect.value,
          note: adjNoteInput.value.trim(),
          attachmentFileId,
          attachmentName,
        });

        clearPendingAttachment();
        adjNoteInput.value = '';
        if (adjSubmitStatus) {
          adjSubmitStatus.style.color = '#34d399';
          adjSubmitStatus.textContent = '✅ บันทึกเรียบร้อยแล้ว!';
        }

        await loadAdminBootstrapData();
        if (onCloudDataChanged) await onCloudDataChanged();
      } catch (err) {
        console.error(err);
        if (adjSubmitStatus) {
          adjSubmitStatus.style.color = '#f87171';
          adjSubmitStatus.textContent = `❌ บันทึกไม่สำเร็จ: ${err.message}`;
        }
      } finally {
        btnSaveAdjustment.disabled = false;
      }
    });
  }

  bindEvents();

  return {
    loadAdminBootstrapData,
    updateAdminNotices,
    populateEmployeeDropdown,
  };
}
