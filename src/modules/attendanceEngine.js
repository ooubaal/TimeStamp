import { expandLeaveDays } from './leaveCsvParser.js';

/**
 * Attendance analysis engine (migrated 100% from v1).
 */

export function timeToMinutes(hhmm) {
  if (!hhmm) return 0;
  const [h, m] = hhmm.split(':').map(Number);
  return h * 60 + m;
}

export function analyzeEmployeeAttendance(
  employee,
  rules,
  holidays,
  startDate,
  endDate,
  allEmployees,
  leaveRecords
) {
  const empDates = Object.keys(employee.records || {})
    .filter((d) => (!startDate || d >= startDate) && (!endDate || d <= endDate))
    .sort();

  const dates = [];
  if (startDate && endDate) {
    const cur = new Date(startDate);
    const end = new Date(endDate);
    while (cur <= end) {
      const y = cur.getFullYear();
      const m = String(cur.getMonth() + 1).padStart(2, '0');
      const d = String(cur.getDate()).padStart(2, '0');
      dates.push(`${y}-${m}-${d}`);
      cur.setDate(cur.getDate() + 1);
    }
  } else {
    dates.push(...empDates);
  }

  const empLeaves = (leaveRecords || [])
    .filter((rec) => rec.staffId === employee.id)
    .flatMap(expandLeaveDays);

  const dailyRecords = [];
  let workedDays = 0;
  let lateCount = 0;
  let holidayLateCount = 0;
  let leaveCount = 0;
  let earlyOutCount = 0;
  let ot3Count = 0;
  let ot8Count = 0;
  let missingInCount = 0;
  let missingOutCount = 0;

  const workStartMin = timeToMinutes(rules.morningWorkStart || '08:30');
  const workEndMin = timeToMinutes(rules.afternoonWorkEnd || '16:30');
  const morningLeaveStartMin = timeToMinutes(rules.morningLeaveStart || '10:30');
  const morningLeaveEndMin = timeToMinutes(rules.morningLeaveEnd || '13:00');
  const afternoonLeaveStartMin = timeToMinutes(rules.afternoonLeaveStart || '12:00');
  const afternoonLeaveEndMin = timeToMinutes(rules.afternoonLeaveEnd || '13:00');
  const otWeekdayStartMin = timeToMinutes(rules.otWeekdayStart || '19:30');
  const otHolidayMin = (Number(rules.otHolidayHours) || 8) * 60;

  dates.forEach((date) => {
    const dow = new Date(date).getDay();
    const isWeekend = dow === 0 || dow === 6;
    const isHoliday = (holidays || []).some((h) => h.date === date) || isWeekend;
    const scans = [...(employee.records[date] || [])].sort();
    const leave = empLeaves.find((l) => l.date === date);

    if (scans.length === 0) {
      if (isHoliday) {
        dailyRecords.push({
          date,
          checkIn: '-',
          checkOut: '-',
          status: 'วันหยุด',
          lateMinutes: 0,
          earlyMinutes: 0,
        });
      } else if (leave) {
        if (leave.type === 'แจ้งลืมประทับตราบัตร' && leave.missedScanType === 'ลืมทั้งวัน') {
          workedDays++;
          dailyRecords.push({
            date,
            checkIn: '08:30 (แจ้ง)',
            checkOut: '16:30 (แจ้ง)',
            status: 'ลืมรูดบัตร',
            lateMinutes: 0,
            earlyMinutes: 0,
          });
        } else {
          let label = leave.type;
          if (leave.format === 'ครึ่งวันเช้า') {
            label = `${leave.type}(เช้า)`;
            leaveCount += 0.5;
          } else if (leave.format === 'ครึ่งวันบ่าย') {
            label = `${leave.type}(บ่าย)`;
            leaveCount += 0.5;
          } else {
            leaveCount += 1;
          }
          dailyRecords.push({
            date,
            checkIn: '-',
            checkOut: '-',
            status: label,
            lateMinutes: 0,
            earlyMinutes: 0,
          });
        }
      } else if ((allEmployees || []).some((e) => e.records[date] && e.records[date].length > 0)) {
        leaveCount++;
        dailyRecords.push({
          date,
          checkIn: '-',
          checkOut: '-',
          status: 'ลา/ขาดงาน',
          lateMinutes: 0,
          earlyMinutes: 0,
        });
      } else {
        dailyRecords.push({
          date,
          checkIn: '-',
          checkOut: '-',
          status: 'ไม่มีข้อมูล',
          lateMinutes: 0,
          earlyMinutes: 0,
        });
      }
      return;
    }

    workedDays++;
    let checkIn = '';
    let checkOut = '';

    if (scans.length >= 2) {
      checkIn = scans[0];
      checkOut = scans[scans.length - 1];
    } else if (scans.length === 1) {
      if (timeToMinutes(scans[0]) < workStartMin + 120) {
        checkIn = scans[0];
      } else {
        checkOut = scans[0];
      }
    }

    if (leave && leave.type === 'แจ้งลืมประทับตราบัตร') {
      if (leave.missedScanType === 'รอบเข้างาน' && !checkIn) {
        checkIn = '08:30 (แจ้ง)';
      } else if (leave.missedScanType === 'รอบออกงาน' && !checkOut) {
        checkOut = '16:30 (แจ้ง)';
      }
    }

    let lateMinutes = 0;
    let earlyMinutes = 0;
    let isLate = false;
    let isHalfDayLate = false;
    let isEarlyOut = false;

    if (checkIn) {
      if (checkIn.includes('(แจ้ง)')) {
        lateMinutes = 0;
        isLate = false;
      } else {
        let diff = timeToMinutes(checkIn) - workStartMin;
        if (leave && leave.type === 'ลาชั่วโมง') {
          diff = Math.max(0, diff - leave.hourMinutes);
        }
        if (diff > rules.lateAllowanceMinutes) {
          lateMinutes = diff;
          isLate = true;
          if (diff >= rules.halfDayLateMinutes) {
            isHalfDayLate = true;
          }
        }
      }
    }

    if (leave && leave.type === 'ปฏิบัติงานนอกสถานที่') {
      isLate = false;
      isHalfDayLate = false;
      lateMinutes = 0;
    }

    let isAfternoonLeave = false;
    let isMorningLeave = false;

    if (leave) {
      if (leave.format === 'ครึ่งวันเช้า') isMorningLeave = true;
      else if (leave.format === 'ครึ่งวันบ่าย') isAfternoonLeave = true;
    }

    if (!isMorningLeave && scans.length >= 1) {
      const firstMin = timeToMinutes(scans[0]);
      if (firstMin >= morningLeaveStartMin && firstMin <= morningLeaveEndMin) {
        checkIn = scans[0];
        checkOut = scans[scans.length - 1] === checkIn ? '' : scans[scans.length - 1];
        isMorningLeave = true;
      }
    }

    if (checkOut && !isMorningLeave) {
      if (checkOut.includes('(แจ้ง)')) {
        earlyMinutes = 0;
        isEarlyOut = false;
      } else {
        const outMin = timeToMinutes(checkOut);
        if (outMin >= afternoonLeaveStartMin && outMin <= afternoonLeaveEndMin) {
          isAfternoonLeave = true;
          earlyMinutes = 0;
        } else {
          let diff = workEndMin - outMin;
          if (leave && leave.type === 'ลาชั่วโมง') {
            diff = Math.max(0, diff - leave.hourMinutes);
          }
          if (diff > rules.earlyCheckoutAllowanceMinutes) {
            earlyMinutes = diff;
            isEarlyOut = true;
          }
        }
      }
    } else if (!checkOut && !isMorningLeave) {
      isEarlyOut = true;
    }

    if (isMorningLeave && checkIn) {
      isLate = false;
      lateMinutes = 0;
      if (checkOut) {
        if (checkOut.includes('(แจ้ง)')) {
          earlyMinutes = 0;
          isEarlyOut = false;
        } else {
          let diff = workEndMin - timeToMinutes(checkOut);
          if (leave && leave.type === 'ลาชั่วโมง') {
            diff = Math.max(0, diff - leave.hourMinutes);
          }
          if (diff > rules.earlyCheckoutAllowanceMinutes) {
            earlyMinutes = diff;
            isEarlyOut = true;
          }
        }
      } else {
        isEarlyOut = true;
      }
    }

    if (leave && leave.type === 'ปฏิบัติงานนอกสถานที่') {
      isEarlyOut = false;
      earlyMinutes = 0;
    }

    let status = 'ปกติ';
    const isMissingOut = !checkOut && scans.length === 1;
    const isMissingIn = !checkIn && scans.length === 1;
    const isOT3 = Boolean(checkOut && !isHoliday && !checkOut.includes('(แจ้ง)') && timeToMinutes(checkOut) >= otWeekdayStartMin);
    let isOT8 = false;

    if (checkIn && checkOut && isHoliday && !checkIn.includes('(แจ้ง)') && !checkOut.includes('(แจ้ง)')) {
      if (timeToMinutes(checkOut) - timeToMinutes(checkIn) >= otHolidayMin - rules.earlyCheckoutAllowanceMinutes) {
        isOT8 = true;
      }
    }

    if (isAfternoonLeave) {
      status = leave ? `${leave.type}(บ่าย)` : 'ลาครึ่งวันบ่าย';
    } else if (isMorningLeave) {
      status = leave ? `${leave.type}(เช้า)` : 'ลาครึ่งวันเช้า';
    } else if (isMissingOut) {
      status = 'ไม่สแกนออก';
      missingOutCount++;
      earlyMinutes = 0;
    } else if (isMissingIn) {
      status = 'ไม่สแกนเข้า';
      missingInCount++;
      lateMinutes = 0;
    } else if (isHalfDayLate) {
      status = 'สายครึ่งวัน';
      if (isHoliday) holidayLateCount++;
      else lateCount++;
    } else if (isLate) {
      status = 'สาย';
      if (isHoliday) holidayLateCount++;
      else lateCount++;
    } else if (isEarlyOut) {
      status = 'ออกก่อนเวลา';
      earlyOutCount++;
    } else if (isOT3) {
      status = 'OT3';
      ot3Count++;
    } else if (isOT8) {
      status = 'OT8';
      ot8Count++;
    } else if (checkIn.includes('(แจ้ง)') || checkOut.includes('(แจ้ง)')) {
      status = 'ลืมรูดบัตร';
    } else if (leave && leave.type === 'ปฏิบัติงานนอกสถานที่') {
      status = 'นอกสถานที่';
    } else if (leave && leave.type === 'ลาชั่วโมง') {
      status = 'ลาชั่วโมง';
    }

    dailyRecords.push({
      date,
      checkIn: checkIn || 'ไม่มี',
      checkOut: checkOut || 'ไม่มี',
      status,
      lateMinutes,
      earlyMinutes,
    });

    if (isAfternoonLeave || isMorningLeave) {
      leaveCount += 0.5;
    }
  });

  return {
    id: employee.id,
    name: employee.name,
    department: employee.department,
    position: employee.position,
    workedDays,
    lateCount,
    holidayLateCount,
    leaveCount,
    earlyOutCount,
    ot3Count,
    ot8Count,
    missingInCount,
    missingOutCount,
    records: dailyRecords,
  };
}
