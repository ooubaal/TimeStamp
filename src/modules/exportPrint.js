/**
 * CSV Export & A4 Leave Verification Print module (migrated 100% from v1).
 */

const THAI_MONTHS = [
  'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
  'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม',
];

const THAI_DAYS = ['อา.', 'จ.', 'อ.', 'พ.', 'พฤ.', 'ศ.', 'ส.'];

export function exportSummaryCsv(analyzedList) {
  if (!analyzedList || analyzedList.length === 0) {
    alert('ไม่มีข้อมูลสำหรับส่งออกรายงาน');
    return;
  }

  const lines = [
    [
      'รหัสพนักงาน',
      'ชื่อพนักงาน',
      'ตำแหน่งงาน',
      'ฝ่าย/หน่วยงาน',
      'มาทำงาน (วัน)',
      'สาย (ครั้ง)',
      'ลา/ขาดงาน (วัน)',
      'ออกก่อนเวลา (ครั้ง)',
      'ไม่สแกนเข้า (ครั้ง)',
      'ไม่สแกนออก (ครั้ง)',
      'OT3 (วัน)',
      'OT8 (วัน)',
    ].join(','),
  ];

  analyzedList.forEach((emp) => {
    lines.push(
      [
        `"${emp.id}"`,
        `"${emp.name}"`,
        `"${emp.position || ''}"`,
        `"${emp.department || ''}"`,
        emp.workedDays,
        emp.lateCount,
        emp.leaveCount,
        emp.earlyOutCount,
        emp.missingInCount,
        emp.missingOutCount,
        emp.ot3Count,
        emp.ot8Count,
      ].join(',')
    );
  });

  const csvContent = '\uFEFF' + lines.join('\n');
  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `รายงานสรุปเวลาทำงาน_${new Date().toISOString().split('T')[0]}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export function printA4Reports({
  analyzedList,
  selectedIds,
  holidays,
  filterMode,
  month,
  year,
  startDate,
  endDate,
  showStatus,
  showVerification,
  printContainer,
}) {
  if (!analyzedList || analyzedList.length === 0) {
    alert('ไม่มีข้อมูลสำหรับพิมพ์รายงาน');
    return;
  }
  if (!selectedIds || selectedIds.length === 0) {
    alert('กรุณาเลือกเจ้าหน้าที่อย่างน้อย 1 คนเพื่อพิมพ์รายงาน');
    return;
  }

  const targets = analyzedList.filter((e) => selectedIds.includes(e.id));
  let periodLabel = '';
  if (filterMode === 'monthly') {
    const mIdx = parseInt(month, 10) - 1;
    const buddhistYear = parseInt(year, 10) + 543;
    periodLabel = `${THAI_MONTHS[mIdx]} พ.ศ. ${buddhistYear}`;
  } else {
    const fmtBE = (iso) => {
      const p = String(iso || '').split('-');
      return p.length === 3 ? `${p[2]}/${p[1]}/${parseInt(p[0], 10) + 543}` : '';
    };
    periodLabel = `ระหว่างวันที่ ${fmtBE(startDate)} ถึง ${fmtBE(endDate)}`;
  }

  const fmtDDMM = (iso) => {
    const p = iso.split('-');
    return p.length === 3 ? `${p[2]}/${p[1]}` : iso;
  };

  const fmtShortBE = (iso) => {
    const dow = THAI_DAYS[new Date(iso).getDay()];
    const p = iso.split('-');
    if (p.length === 3) {
      const yy = String(parseInt(p[0], 10) + 543).slice(-2);
      return `${dow} ${p[2]}/${p[1]}/${yy}`;
    }
    return iso;
  };

  printContainer.innerHTML = '';

  targets.forEach((emp) => {
    const page = document.createElement('div');
    page.className = 'print-page';

    const half = Math.ceil(emp.records.length / 2);
    const leftRecords = emp.records.slice(0, half);
    const rightRecords = emp.records.slice(half);

    const buildTable = (rows) => {
      const bodyHtml = rows
        .map((r) => {
          const boldStyle =
            r.status === 'สาย' ||
            r.status === 'สายครึ่งวัน' ||
            r.status === 'ไม่สแกนออก' ||
            r.status === 'ไม่สแกนเข้า' ||
            r.status === 'ลา/ขาดงาน'
              ? 'font-weight: bold; color: black;'
              : '';
          return `
            <tr>
              <td style="padding: 3px 4px !important; font-size: 13px;">${fmtShortBE(r.date)}</td>
              <td style="padding: 3px 4px !important; font-size: 13px;">${r.checkIn || '-'}</td>
              <td style="padding: 3px 4px !important; font-size: 13px;">${r.checkOut || '-'}</td>
              ${showStatus ? `<td style="${boldStyle} padding: 3px 4px !important; font-size: 13px;">${r.status}</td>` : ''}
              <td style="padding: 3px 4px !important; font-size: 13px;"></td>
            </tr>
          `;
        })
        .join('');

      return `
        <table class="print-table" style="width: 100%; margin-bottom: 0; font-size: 13px; border-collapse: collapse;">
          <thead>
            <tr>
              <th style="padding: 3px 4px !important; font-size: 13px; width: ${showStatus ? '28%' : '38%'};">วันที่</th>
              <th style="padding: 3px 4px !important; font-size: 13px; width: ${showStatus ? '17%' : '22%'};">สแกนเข้า</th>
              <th style="padding: 3px 4px !important; font-size: 13px; width: ${showStatus ? '17%' : '22%'};">สแกนออก</th>
              ${showStatus ? '<th style="padding: 3px 4px !important; font-size: 13px; width: 18%;">สถานะ</th>' : ''}
              <th style="padding: 3px 4px !important; font-size: 13px; width: 20%;">หมายเหตุ</th>
            </tr>
          </thead>
          <tbody>${bodyHtml}</tbody>
        </table>
      `;
    };

    const weekdayLates = [];
    const holidayLates = [];
    emp.records.forEach((r) => {
      if (r.status === 'สาย' || r.status === 'สายครึ่งวัน') {
        const dow = new Date(r.date).getDay();
        const isHol = (holidays || []).some((h) => h.date === r.date) || dow === 0 || dow === 6;
        if (isHol) holidayLates.push(fmtDDMM(r.date));
        else weekdayLates.push(fmtDDMM(r.date));
      }
    });

    const verificationHtml = showVerification
      ? `
        <div class="print-verification-title">ตารางสรุปเพื่อลงข้อมูลยืนยันจากเจ้าหน้าที่</div>
        <table class="print-verification-table">
          <thead>
            <tr>
              <th style="width: 25%;">ประเภทวันลา/สาย</th>
              <th style="width: 55%;">วันที่</th>
              <th style="width: 20%;">รวม (วัน/ครั้ง)</th>
            </tr>
          </thead>
          <tbody>
            <tr><td style="font-weight: bold;">พักร้อน</td><td></td><td></td></tr>
            <tr><td style="font-weight: bold;">ลากิจ</td><td></td><td></td></tr>
            <tr><td style="font-weight: bold;">ลาป่วย</td><td></td><td></td></tr>
            <tr>
              <td style="font-weight: bold;">สาย (วันธรรมดา)</td>
              <td style="font-size: 11px;">${weekdayLates.join(', ')}</td>
              <td style="text-align: center; font-weight: bold;">${emp.lateCount > 0 ? `${emp.lateCount} ครั้ง` : '-'}</td>
            </tr>
            <tr>
              <td style="font-weight: bold;">สาย (วันหยุด)</td>
              <td style="font-size: 11px;">${holidayLates.join(', ')}</td>
              <td style="text-align: center; font-weight: bold;">${emp.holidayLateCount > 0 ? `${emp.holidayLateCount} ครั้ง` : '-'}</td>
            </tr>
            <tr><td style="font-weight: bold;">อื่นๆ</td><td></td><td></td></tr>
          </tbody>
        </table>
      `
      : '';

    page.innerHTML = `
      <div class="print-header" style="margin-bottom: 10px; padding-bottom: 5px;">
        <h1 style="font-size: 16px; margin: 0 0 3px 0;">ใบตรวจสอบเวลาปฏิบัติงานและวันลาเจ้าหน้าที่</h1>
        <div style="font-size: 12px; font-weight: bold;">ประจำเดือน ${periodLabel}</div>
      </div>

      <div class="print-info-grid" style="margin-bottom: 10px; font-size: 12px; grid-template-columns: repeat(4, 1fr);">
        <div><strong>ชื่อ-นามสกุล:</strong> ${emp.name}</div>
        <div><strong>รหัสประจำตัว:</strong> ${emp.id}</div>
        <div><strong>ตำแหน่ง:</strong> ${emp.position || ''}</div>
        <div><strong>ฝ่าย/หน่วยงาน:</strong> ${emp.department || ''}</div>
      </div>

      <h3 style="font-size: 12px; font-weight: bold; margin-top: 0; margin-bottom: 5px; text-align: left;">ประวัติเวลาปฏิบัติงานจริงประจำเดือน</h3>
      <div style="display: flex; gap: 12px; margin-bottom: 10px; align-items: start;">
        <div style="flex: 1;">${buildTable(leftRecords)}</div>
        <div style="flex: 1;">${buildTable(rightRecords)}</div>
      </div>

      ${verificationHtml}
    `;

    printContainer.appendChild(page);
  });

  window.print();
}
