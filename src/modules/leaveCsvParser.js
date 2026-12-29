/**
 * Google Sheet CSV leave parser & Thai date helpers (migrated 100% from v1).
 */

const THAI_SHORT_MONTHS = [
  'ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.',
  'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.',
];

export function normalizeDate(str) {
  if (!str) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
  const parts = str.split('/');
  if (parts.length === 3) {
    const day = parts[0].padStart(2, '0');
    const month = parts[1].padStart(2, '0');
    let year = parseInt(parts[2], 10);
    if (year > 2500) year -= 543;
    return `${year}-${month}-${day}`;
  }
  return str;
}

export function formatThaiDate(iso) {
  const parts = String(iso || '').split('-');
  if (parts.length !== 3) return iso;
  return `${parseInt(parts[2], 10)} ${THAI_SHORT_MONTHS[parseInt(parts[1], 10) - 1]} ${parseInt(parts[0], 10) + 543}`;
}

export function parseCsv(text) {
  const rows = [];
  let row = [];
  let inQuotes = false;
  let cell = '';

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const next = text[i + 1];

    if (ch === '"') {
      if (inQuotes && next === '"') {
        cell += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (ch === ',' && !inQuotes) {
      row.push(cell.trim());
      cell = '';
    } else if ((ch === '\r' || ch === '\n') && !inQuotes) {
      row.push(cell.trim());
      if (row.length > 0 && row.some((v) => v !== '')) {
        rows.push(row);
      }
      row = [];
      cell = '';
      if (ch === '\r' && next === '\n') i++;
    } else {
      cell += ch;
    }
  }

  if (cell || row.length > 0) {
    row.push(cell.trim());
    if (row.some((v) => v !== '')) {
      rows.push(row);
    }
  }

  return rows;
}

export function parseLeaveRecordsFromCsv(rows) {
  if (!rows || rows.length < 2) return [];

  const headers = rows[0].map((h) => h.toLowerCase());
  const idxId = headers.findIndex((h) => h.includes('รหัส') || h.includes('id') || h.includes('staff'));
  const idxName = headers.findIndex((h) => h.includes('ชื่อ') || h.includes('name'));
  const idxType = headers.findIndex((h) => h.includes('ประเภท') || h.includes('leave type') || h.includes('การลา'));
  const idxFormat = headers.findIndex((h) => h.includes('รูปแบบ') || h.includes('ลักษณะ') || h.includes('ครึ่งวัน') || h.includes('format'));
  const idxMinutes = headers.findIndex((h) => h.includes('นาที') || h.includes('ชั่วโมง') || h.includes('minute') || h.includes('hour'));
  const idxMissed = headers.findIndex((h) => h.includes('ลืม') || h.includes('ประทับตรา') || h.includes('รูด') || h.includes('missed'));
  const idxStart = headers.findIndex((h) => h.includes('เริ่ม') || h.includes('วันที่ลา') || h.includes('วันที่') || h.includes('start'));
  const idxEnd = headers.findIndex((h) => h.includes('สิ้นสุด') || h.includes('ถึงวันที่') || h.includes('end'));

  const records = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const staffId = idxId === -1 ? '' : r[idxId];
    const staffName = idxName === -1 ? '' : r[idxName];
    if (!staffId) continue;

    const leaveType = idxType === -1 ? '' : r[idxType];
    const leaveFormat = idxFormat === -1 ? 'เต็มวัน' : r[idxFormat];
    const hourMinutes = idxMinutes !== -1 && r[idxMinutes] ? parseInt(r[idxMinutes], 10) || 0 : 0;
    const missedScanType = idxMissed === -1 ? '' : r[idxMissed];
    const startDate = normalizeDate(idxStart === -1 ? '' : r[idxStart]);
    let endDate = normalizeDate(idxEnd === -1 ? '' : r[idxEnd]);
    if (!endDate) endDate = startDate;

    records.push({
      timestamp: r[0] || '',
      staffId,
      staffName,
      leaveType,
      leaveFormat,
      hourMinutes,
      missedScanType,
      startDate,
      endDate,
    });
  }

  return records;
}

export function expandLeaveDays(record) {
  const days = [];
  if (!record.startDate) return days;

  const start = new Date(record.startDate);
  const end = record.endDate ? new Date(record.endDate) : start;

  for (let d = new Date(start); d <= end; d.setDate(d.getDate() + 1)) {
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    days.push({
      date: `${y}-${m}-${day}`,
      type: record.leaveType,
      format: record.leaveFormat,
      hourMinutes: record.hourMinutes || 0,
      missedScanType: record.missedScanType || '',
    });
  }

  return days;
}
