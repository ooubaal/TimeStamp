import * as XLSX from 'xlsx';

/**
 * Exact Thai Red Cross timeclock Excel parser (migrated 100% from v1).
 */

function parseSlashDateToISO(str) {
  const parts = String(str || '').trim().split('/');
  if (parts.length === 3) {
    const day = parts[0].padStart(2, '0');
    const month = parts[1].padStart(2, '0');
    let year = parseInt(parts[2], 10);
    if (year > 2400) year -= 543;
    return `${year}-${month}-${day}`;
  }
  return '';
}

export function previewExcelRows(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target?.result), { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        resolve(XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' }).slice(0, 50));
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error('Failed to read Excel file.'));
    reader.readAsArrayBuffer(file);
  });
}

export function parseExcelFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target?.result), { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

        const employeeMap = {};
        let currentEmp = null;
        let currentDate = '';

        for (let r = 0; r < rows.length; r++) {
          const row = rows[r];
          if (!row || row.length === 0) continue;

          const cells = [];
          for (let c = 0; c < row.length; c++) {
            cells.push(String(row[c] || '').trim());
          }

          const isStaffId = /^\d{5,10}$/.test(cells[0] || '');
          const staffName = cells[7] || '';
          const notDateCell = cells[0] ? !cells[0].includes('/') : true;

          if (
            isStaffId &&
            staffName &&
            notDateCell &&
            !cells.includes('รหัสพนักงาน') &&
            !cells.includes('เวลา')
          ) {
            const id = cells[0];
            currentEmp = {
              id,
              name: staffName,
              position: cells[14] || '',
              group: cells[16] || '',
              department: cells[17] || '',
              records: {},
            };
            employeeMap[id] = currentEmp;
            currentDate = '';
            continue;
          }

          if (currentEmp) {
            let rowDate = '';
            const times = [];
            const rawDate = cells[1] || '';

            if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(rawDate)) {
              rowDate = parseSlashDateToISO(rawDate);
            }

            for (let c = 0; c < cells.length; c++) {
              if (/^\d{2}:\d{2}$/.test(cells[c])) {
                times.push(cells[c]);
              }
            }

            if (rowDate) {
              currentDate = rowDate;
              if (!currentEmp.records[currentDate]) {
                currentEmp.records[currentDate] = [];
              }
              if (times.length > 0) {
                currentEmp.records[currentDate].push(...times);
              }
            } else if (currentDate && times.length > 0) {
              currentEmp.records[currentDate].push(...times);
            }
          }
        }

        resolve(Object.values(employeeMap));
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error('Failed to read Excel file.'));
    reader.readAsArrayBuffer(file);
  });
}

export function mergeEmployees(existing, incoming) {
  const map = new Map();
  (existing || []).forEach((emp) => {
    map.set(emp.id, { ...emp, records: { ...emp.records } });
  });

  (incoming || []).forEach((emp) => {
    if (map.has(emp.id)) {
      const target = map.get(emp.id);
      for (const [date, times] of Object.entries(emp.records || {})) {
        target.records[date] = Array.from(new Set([...(target.records[date] || []), ...times])).sort();
      }
      if (emp.name) target.name = emp.name;
      if (emp.position) target.position = emp.position;
      if (emp.group) target.group = emp.group;
      if (emp.department) target.department = emp.department;
    } else {
      map.set(emp.id, { ...emp, records: { ...emp.records } });
    }
  });

  return Array.from(map.values());
}
