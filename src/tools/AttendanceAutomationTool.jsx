import React, { useState, useRef, useMemo, useEffect, useCallback } from 'react';
import { Link } from 'react-router-dom';
import * as pdfjsLib from 'pdfjs-dist';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import * as XLSX from 'xlsx';
import {
  ArrowLeft,
  Layers,
  FileText,
  Upload,
  RotateCcw,
  FilePlus2,
  UploadCloud,
  Undo2,
  Redo2,
  History,
  Terminal,
  Sheet,
  Printer,
  FileDown,
  Download,
  FileUp,
  Sparkles,
  Edit3,
  FileCheck,
  FolderOpen,
  Lock,
  Users,
  ShieldAlert,
  Plus,
  Calendar,
  CalendarDays,
  CheckCircle2,
  XCircle,
  Briefcase,
  Coffee,
  Sun,
  ClockAlert,
  Zap,
  Search,
  Wand2,
  Calculator,
  Clock,
  CalendarOff,
  CalendarRange,
  Copy,
  Trash2,
  FileCode2,
  X,
} from 'lucide-react';

// =========================================================================
// 1. CONSTANTS & SHIFT SCHEDULES
// =========================================================================
const STATUS_CHOICES = [
  'Present',
  'Absent',
  'Weekend',
  'Leave (SL)',
  'Leave (CL)',
  'Leave (EL)',
  'Leave (LWP)',
  'Holiday',
  'Late',
];

const WEEKDAY_NAMES = [
  'Sunday',
  'Monday',
  'Tuesday',
  'Wednesday',
  'Thursday',
  'Friday',
  'Saturday',
];

const SHIFT_SCHEDULE_MINUTES = {
  'MO-6': { start: 6 * 60, end: 14 * 60, overnight: false },
  'MO-07': { start: 7 * 60, end: 16 * 60, overnight: false },
  'MO-8': { start: 8 * 60, end: 17 * 60, overnight: false },
  'AF-2': { start: 14 * 60, end: 22 * 60, overnight: false },
  'NI-8': { start: 20 * 60, end: 28 * 60, overnight: true },
  'NI-10': { start: 22 * 60, end: 30 * 60, overnight: true },
};

function createEmptyEmployeeRecord() {
  return {
    meta: {
      company: '',
      address: '',
      reportTitle: 'Monthly Individual Attendance',
      period: '',
      empName: '',
      empId: '',
      empCard: '',
      empType: '',
      designation: '',
      department: '',
      section: '',
      line: '',
      joiningDate: '',
      lastDay: '',
      genHd: '',
    },
    kpis: {
      working: 0,
      present: 0,
      absent: 0,
      leave: 0,
      weekend: 0,
      holiday: 0,
      late: 0,
      ot: 0,
    },
    records: [],
  };
}

function cloneEmployeesSnapshot(employees) {
  return JSON.parse(JSON.stringify(employees || []));
}

// =========================================================================
// 2. PURE TIME, SHIFT, AUDIT & PDF PARSING HELPERS
// =========================================================================
function capitalizeWord(str) {
  return str ? str.charAt(0).toUpperCase() + str.slice(1).toLowerCase() : '';
}

function normalizeStatusLabel(raw) {
  const s = raw.trim();
  if (/^present$/i.test(s)) return 'Present';
  if (/^absent$/i.test(s)) return 'Absent';
  if (/^(weekend|weekly\s*off)$/i.test(s)) return 'Weekend';
  if (
    /^(holiday|eid[\s\-]*ul[\s\-]*(adha|fitr)|puja|may\s*day|victory\s*day|independence\s*day|govt\.?\s*holiday)/i.test(
      s
    )
  ) {
    return 'Holiday';
  }
  if (/^late$/i.test(s)) return 'Late';
  if (/^leave/i.test(s)) {
    const sub = s.match(/\(([^)]+)\)/);
    return sub ? `Leave (${sub[1].toUpperCase()})` : 'Leave (SL)';
  }
  return s;
}

function deriveWeekdayFromDate(dateStr) {
  const m = String(dateStr || '').match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})$/);
  if (!m) return '';
  const d = parseInt(m[1], 10);
  const mo = parseInt(m[2], 10) - 1;
  let yr = parseInt(m[3], 10);
  if (yr < 100) yr += 2000;
  const dt = new Date(yr, mo, d);
  return Number.isNaN(dt.getTime()) ? '' : WEEKDAY_NAMES[dt.getDay()];
}

function parseTimeToMinutes(timeStr) {
  if (!timeStr) return null;
  const m = String(timeStr)
    .trim()
    .match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
  if (!m) return null;
  let h = parseInt(m[1], 10);
  const min = parseInt(m[2], 10);
  const period = m[4] ? m[4].toUpperCase() : null;
  if (period === 'PM' && h < 12) h += 12;
  if (period === 'AM' && h === 12) h = 0;
  return h * 60 + min;
}

function parseTimeToSeconds(timeStr) {
  if (!timeStr) return null;
  const m = String(timeStr)
    .trim()
    .match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
  if (!m) return null;
  let h = parseInt(m[1], 10);
  const min = parseInt(m[2], 10);
  const sec = m[3] ? parseInt(m[3], 10) : 0;
  const period = m[4] ? m[4].toUpperCase() : null;
  if (period === 'PM' && h < 12) h += 12;
  if (period === 'AM' && h === 12) h = 0;
  return h * 3600 + min * 60 + sec;
}

function formatMinutesTo12HourWithSeconds(totalMins, secVal = null) {
  const mins = ((Math.round(totalMins) % 1440) + 1440) % 1440;
  const h24 = Math.floor(mins / 60);
  const m = mins % 60;
  const s = secVal !== null ? secVal : Math.floor(Math.random() * 60);
  const period = h24 >= 12 ? 'PM' : 'AM';
  let h12 = h24 % 12;
  if (h12 === 0) h12 = 12;
  return `${h12}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')} ${period}`;
}

function randomOffset(min, max) {
  return Math.floor(Math.random() * (max - min + 1)) + min;
}

function detectShiftFromPunchTimes(inTimeStr, outTimeStr) {
  const inMins = parseTimeToMinutes(inTimeStr);
  if (inMins !== null) {
    if (inMins >= 300 && inMins < 405) return 'MO-6';
    if (inMins >= 405 && inMins < 450) return 'MO-07';
    if (inMins >= 450 && inMins < 660) return 'MO-8';
    if (inMins >= 780 && inMins < 1020) return 'AF-2';
    if (inMins >= 1140 && inMins < 1260) return 'NI-8';
    if (inMins >= 1260 || inMins < 120) return 'NI-10';
  }
  const outMins = parseTimeToMinutes(outTimeStr);
  if (outMins !== null) {
    if (outMins >= 120 && outMins < 300) return 'NI-8';
    if (outMins >= 300 && outMins < 480) return 'NI-10';
    if (outMins >= 810 && outMins < 930) return 'MO-6';
    if (outMins >= 930 && outMins < 990) return 'MO-07';
    if (outMins >= 990 && outMins < 1200) return 'MO-8';
    if (outMins >= 1290 && outMins < 1410) return 'AF-2';
  }
  return '';
}

function orderClockTimesForShift(rec, clockTimes) {
  if (!clockTimes || clockTimes.length < 2) return;
  const shiftKey = String(rec.shift || '').trim().toUpperCase();
  const sched = SHIFT_SCHEDULE_MINUTES[shiftKey];
  const t1 = parseTimeToMinutes(clockTimes[0]);
  const t2 = parseTimeToMinutes(clockTimes[1]);
  if (t1 === null || t2 === null) return;

  if (sched && sched.overnight) {
    if (t1 < 720 && t2 >= 720) {
      rec.inTime = clockTimes[1];
      rec.outTime = clockTimes[0];
    }
  } else if (t2 < t1) {
    rec.inTime = clockTimes[1];
    rec.outTime = clockTimes[0];
  }
}

function applyInTimeFromLateDuration(rec, isManualEdit = false) {
  const st = String(rec.status || '').trim().toLowerCase();
  if (
    st.includes('weekend') ||
    st.includes('weekly') ||
    st.includes('absent') ||
    st.includes('leave') ||
    st.includes('holiday')
  ) {
    return;
  }
  const shiftKey = String(rec.shift || '').trim().toUpperCase();
  const sched = SHIFT_SCHEDULE_MINUTES[shiftKey];

  const lateStr = String(rec.late || '').trim();
  if (!lateStr) {
    if (isManualEdit) {
      rec.late = '00:00';
      rec.status = 'Present';
    }
    return;
  }

  let lateMins = 0;
  let lateSecs = 0;
  const m = lateStr.match(/^(\d{1,3}):(\d{1,2})$/);
  const plainMins = lateStr.match(/^(\d{1,3})$/);
  if (m) {
    lateMins = parseInt(m[1], 10);
    lateSecs = Math.min(59, parseInt(m[2], 10));
  } else if (plainMins) {
    lateMins = parseInt(plainMins[1], 10);
  } else {
    return;
  }

  if (lateMins > 240) return;

  const totalLateSecs = lateMins * 60 + lateSecs;

  if (isManualEdit) {
    if (totalLateSecs === 0) {
      rec.late = '00:00';
      if (sched) rec.inTime = formatMinutesTo12HourWithSeconds(sched.start, 0);
      rec.status = 'Present';
    } else {
      rec.late = `${String(lateMins).padStart(2, '0')}:${String(lateSecs).padStart(2, '0')}`;
      if (sched) rec.inTime = formatMinutesTo12HourWithSeconds(sched.start + 5 + lateMins, lateSecs);
      rec.status = 'Late';
    }
    return;
  }

  if (totalLateSecs === 0) {
    rec.late = '00:00';
    if (sched && !rec.inTime) rec.inTime = formatMinutesTo12HourWithSeconds(sched.start, 0);
    if (st === 'late') rec.status = 'Present';
    return;
  }

  rec.late = `${String(lateMins).padStart(2, '0')}:${String(lateSecs).padStart(2, '0')}`;
  if (sched) rec.inTime = formatMinutesTo12HourWithSeconds(sched.start + 5 + lateMins, lateSecs);
  rec.status = 'Late';
}

function applyShiftAutoTimesToRow(rec, forceOverwrite = false) {
  const st = String(rec.status || '').trim().toLowerCase();
  if (
    st.includes('weekend') ||
    st.includes('weekly') ||
    st.includes('absent') ||
    st.includes('leave') ||
    st.includes('holiday')
  ) {
    return;
  }

  const shiftKey = String(rec.shift || '').trim().toUpperCase();
  const sched = SHIFT_SCHEDULE_MINUTES[shiftKey];
  if (!sched) return;

  const inMins = parseTimeToMinutes(rec.inTime);
  const outMins = parseTimeToMinutes(rec.outTime);
  const isDuplicate = inMins !== null && outMins !== null && Math.abs(inMins - outMins) < 5;

  let isWrongShiftRange = false;
  if (inMins !== null && outMins !== null && !isDuplicate) {
    if (sched.overnight) {
      const normIn = inMins < 720 ? inMins + 1440 : inMins;
      const normOut = outMins < 720 ? outMins + 1440 : outMins;
      if (normIn < sched.start - 180 || normIn > sched.start + 360 || normOut <= normIn) {
        isWrongShiftRange = true;
      }
    } else {
      if (inMins < sched.start - 180 || inMins > sched.start + 360 || outMins <= inMins) {
        isWrongShiftRange = true;
      }
    }
  }

  const needIn = forceOverwrite || inMins === null || isWrongShiftRange;
  const needOut = forceOverwrite || outMins === null || isDuplicate || isWrongShiftRange;

  if (needIn) {
    if (st === 'late') {
      rec.inTime = formatMinutesTo12HourWithSeconds(sched.start + randomOffset(6, 15));
    } else {
      rec.inTime = formatMinutesTo12HourWithSeconds(sched.start + randomOffset(-2, 4));
    }
  }

  if (needOut) {
    const otHrs = Math.max(0, Math.round(Number(rec.ot || 0)));
    rec.outTime = formatMinutesTo12HourWithSeconds(sched.end + otHrs * 60 + randomOffset(0, 12));
  }
}

function recalculateRowLateAndStatus(rec) {
  const st = String(rec.status || '').trim().toLowerCase();
  if (
    st.includes('weekend') ||
    st.includes('weekly') ||
    st.includes('absent') ||
    st.includes('leave') ||
    st.includes('holiday')
  ) {
    return;
  }

  const shiftKey = String(rec.shift || '').trim().toUpperCase();
  const sched = SHIFT_SCHEDULE_MINUTES[shiftKey];
  const inSecsTotal = parseTimeToSeconds(rec.inTime);
  if (!sched || inSecsTotal === null) return;

  const normInSecs = sched.overnight && inSecsTotal < 43200 ? inSecsTotal + 86400 : inSecsTotal;
  const diffSecs = normInSecs - sched.start * 60;

  if (diffSecs > 300) {
    const countableLateSecs = diffSecs - 300;
    const mins = Math.floor(countableLateSecs / 60);
    const secs = countableLateSecs % 60;
    rec.late = `${String(mins).padStart(2, '0')}:${String(secs).padStart(2, '0')}`;
    rec.status = 'Late';
  } else {
    rec.late = '00:00';
    if (st === 'late' || !rec.status) {
      rec.status = 'Present';
    }
  }
}

function computeExpectedOtFromOutTime(shiftKey, outMins) {
  const sched = SHIFT_SCHEDULE_MINUTES[shiftKey];
  if (!sched || outMins === null) return 0;
  const normOut = sched.overnight && outMins < 720 ? outMins + 1440 : outMins;
  const diffMins = normOut - sched.end;
  if (diffMins <= 35) return 0;
  return Math.max(0, Math.round(diffMins / 60));
}

function recalculateRowOTFromSchedule(rec) {
  const st = String(rec.status || '').trim().toLowerCase();
  if (
    st.includes('weekend') ||
    st.includes('weekly') ||
    st.includes('absent') ||
    st.includes('leave') ||
    st.includes('holiday')
  ) {
    rec.ot = '';
    return;
  }
  const shiftKey = String(rec.shift || '').trim().toUpperCase();
  const sched = SHIFT_SCHEDULE_MINUTES[shiftKey];
  const inMins = parseTimeToMinutes(rec.inTime);
  const outMins = parseTimeToMinutes(rec.outTime);
  if (!sched || outMins === null) return;
  if (inMins !== null && Math.abs(inMins - outMins) < 5) {
    rec.ot = 0;
    return;
  }
  rec.ot = computeExpectedOtFromOutTime(shiftKey, outMins);
}

function adjustOutTimeForTargetOT(rec, targetOtHours) {
  const shiftKey = String(rec.shift || '').trim().toUpperCase();
  const sched = SHIFT_SCHEDULE_MINUTES[shiftKey];
  if (!sched) return;
  const otHrs = Math.max(0, Math.round(Number(targetOtHours || 0)));
  rec.ot = otHrs;
  rec.outTime = formatMinutesTo12HourWithSeconds(sched.end + otHrs * 60 + randomOffset(0, 12));
}

function enforceMonthlyOtCapOnRecords(records) {
  let total = records.reduce(
    (sum, r) => sum + (isOffOrNonWorkingRow(r) ? 0 : Math.max(0, Math.round(Number(r.ot || 0)))),
    0
  );
  if (total <= 52) return 0;

  let trimmedHours = 0;
  for (let pass = 0; pass < 4 && total > 52; pass++) {
    for (let i = records.length - 1; i >= 0 && total > 52; i--) {
      const rec = records[i];
      if (isOffOrNonWorkingRow(rec)) continue;
      const curOt = Math.max(0, Math.round(Number(rec.ot || 0)));
      if (curOt > 0) {
        adjustOutTimeForTargetOT(rec, curOt - 1);
        total -= 1;
        trimmedHours += 1;
      }
    }
  }
  return trimmedHours;
}

function isNightShiftCode(shift) {
  return /^NI-/i.test(String(shift || '').trim());
}

function isOffOrNonWorkingRow(rec) {
  const st = String(rec?.status || '').trim().toLowerCase();
  return (
    st.includes('weekend') ||
    st.includes('weekly') ||
    st.includes('absent') ||
    st.includes('leave') ||
    st.includes('holiday')
  );
}

function computeKPIsFromRecords(records) {
  let present = 0;
  let absent = 0;
  let leave = 0;
  let weekend = 0;
  let holiday = 0;
  let late = 0;
  let ot = 0;

  records.forEach((r) => {
    const st = (r.status || '').toLowerCase();
    if (st.includes('present')) present++;
    else if (st.includes('absent')) absent++;
    else if (st.includes('leave')) leave++;
    else if (st.includes('weekend') || st.includes('weekly')) weekend++;
    else if (st.includes('holiday')) holiday++;
    else if (st.includes('late')) {
      present++;
      late++;
    }

    if (!st.includes('late') && r.late && /^0*[1-9]/.test(r.late.replace(/:/g, ''))) {
      late++;
    }
    ot += Number(r.ot || 0);
  });

  return {
    working: records.length,
    present,
    absent,
    leave,
    weekend,
    holiday,
    late,
    ot: Math.round(ot * 100) / 100,
  };
}

function computeRowAuditState(records) {
  const weeks = [];
  let currentWeek = [];
  records.forEach((rec, idx) => {
    const st = String(rec.status || '').trim().toLowerCase();
    if (st.includes('weekend') || st.includes('weekly')) {
      if (currentWeek.length) {
        weeks.push(currentWeek);
        currentWeek = [];
      }
    } else {
      currentWeek.push({ rec, idx });
    }
  });
  if (currentWeek.length) weeks.push(currentWeek);

  const nightConflictIndices = new Set();
  let prevWeekWasNight = false;

  weeks.forEach((wk) => {
    const nightItems = wk.filter(({ rec }) => !isOffOrNonWorkingRow(rec) && isNightShiftCode(rec.shift));
    const hasNightThisWeek = nightItems.length > 0;
    if (hasNightThisWeek && prevWeekWasNight) {
      nightItems.forEach(({ idx }) => nightConflictIndices.add(idx));
    }

    for (let i = 0; i < wk.length - 1; i++) {
      const curr = wk[i];
      const next = wk[i + 1];
      if (isOffOrNonWorkingRow(curr.rec) || isOffOrNonWorkingRow(next.rec)) continue;
      const currShift = String(curr.rec.shift || '').trim().toUpperCase();
      const nextShift = String(next.rec.shift || '').trim().toUpperCase();
      if ((currShift === 'NI-8' || currShift === 'NI-10') && (nextShift === 'MO-6' || nextShift === 'MO-8')) {
        nightConflictIndices.add(next.idx);
      }
    }

    if (wk.some(({ rec }) => !isOffOrNonWorkingRow(rec))) {
      prevWeekWasNight = hasNightThisWeek;
    }
  });

  for (let i = 0; i < records.length - 1; i++) {
    if (isOffOrNonWorkingRow(records[i]) || isOffOrNonWorkingRow(records[i + 1])) continue;
    const currShift = String(records[i].shift || '').trim().toUpperCase();
    const nextShift = String(records[i + 1].shift || '').trim().toUpperCase();
    if ((currShift === 'NI-8' || currShift === 'NI-10') && (nextShift === 'MO-6' || nextShift === 'MO-8')) {
      nightConflictIndices.add(i + 1);
    }
  }

  const missingShiftIndices = new Set();
  const fixableIndices = new Set();
  const monthlyExcessOtIndices = new Set();
  let cumulativeOt = 0;

  records.forEach((rec, idx) => {
    if (isOffOrNonWorkingRow(rec)) return;
    const shiftKey = String(rec.shift || '').trim().toUpperCase();
    if (!shiftKey) {
      missingShiftIndices.add(idx);
      fixableIndices.add(idx);
    }

    const inMins = parseTimeToMinutes(rec.inTime);
    const outMins = parseTimeToMinutes(rec.outTime);
    const sched = SHIFT_SCHEDULE_MINUTES[shiftKey];

    const missingPunch = inMins === null || outMins === null;
    const duplicatePunch = inMins !== null && outMins !== null && Math.abs(inMins - outMins) < 5;
    let outOfRange = false;
    let outOver15Mins = false;

    if (sched && inMins !== null && outMins !== null && !duplicatePunch) {
      if (sched.overnight) {
        const normIn = inMins < 720 ? inMins + 1440 : inMins;
        const normOut = outMins < 720 ? outMins + 1440 : outMins;
        if (normIn < sched.start - 180 || normIn > sched.start + 360 || normOut <= normIn) {
          outOfRange = true;
        }
      } else {
        if (inMins < sched.start - 180 || inMins > sched.start + 360 || outMins <= inMins) {
          outOfRange = true;
        }
      }
    }

    const rowOtVal = Number(rec.ot || 0);
    const expectedOt =
      sched && inMins !== null && outMins !== null && !duplicatePunch
        ? computeExpectedOtFromOutTime(shiftKey, outMins)
        : rowOtVal;

    if (sched && outMins !== null && !duplicatePunch && !outOfRange) {
      const outSecsTotal = parseTimeToSeconds(rec.outTime);
      const normOutSecs = sched.overnight && outSecsTotal < 43200 ? outSecsTotal + 86400 : outSecsTotal;
      const otForAllowance = Math.max(0, Math.min(2, Math.round(rowOtVal)));
      const scheduledEndWithOtSecs = (sched.end + otForAllowance * 60) * 60;
      if (normOutSecs - scheduledEndWithOtSecs > 900) {
        outOver15Mins = true;
      }
    }

    const highOt = rowOtVal > 2 || expectedOt > 2 || Math.round(rowOtVal) !== Math.round(expectedOt);
    cumulativeOt += Math.max(0, rowOtVal);
    if (cumulativeOt > 52 && rowOtVal > 0) {
      monthlyExcessOtIndices.add(idx);
      fixableIndices.add(idx);
    }

    if (
      missingPunch ||
      duplicatePunch ||
      outOfRange ||
      outOver15Mins ||
      nightConflictIndices.has(idx) ||
      highOt
    ) {
      fixableIndices.add(idx);
    }
  });

  return {
    nightConflictIndices,
    missingShiftIndices,
    fixableIndices,
    monthlyExcessOtIndices,
    totalOt: cumulativeOt,
  };
}

function getSplitWorkWeeks(records) {
  const weeks = [];
  let currentWeek = [];
  (records || []).forEach((rec, idx) => {
    const isFriOrWeekend =
      String(rec.day || '').trim().toLowerCase() === 'friday' ||
      /weekend|weekly/i.test(String(rec.status || ''));
    if (isFriOrWeekend) {
      if (currentWeek.length > 0) {
        weeks.push(currentWeek);
        currentWeek = [];
      }
    } else {
      currentWeek.push({ rec, idx });
    }
  });
  if (currentWeek.length > 0) {
    weeks.push(currentWeek);
  }
  return weeks;
}

function fixSingleEmployeeRecordSet(records) {
  let fixedRows = 0;
  let fixedNightWeeks = 0;
  let cappedOtRows = 0;

  for (let i = 0; i < records.length - 1; i++) {
    if (isOffOrNonWorkingRow(records[i]) || isOffOrNonWorkingRow(records[i + 1])) continue;
    const currShift = String(records[i].shift || '').trim().toUpperCase();
    const nextShift = String(records[i + 1].shift || '').trim().toUpperCase();
    if ((currShift === 'NI-8' || currShift === 'NI-10') && (nextShift === 'MO-6' || nextShift === 'MO-8')) {
      records[i + 1].shift = currShift;
      applyShiftAutoTimesToRow(records[i + 1], true);
      recalculateRowLateAndStatus(records[i + 1]);
      recalculateRowOTFromSchedule(records[i + 1]);
      fixedNightWeeks++;
    }
  }

  const weeks = [];
  let currentWeek = [];
  records.forEach((rec) => {
    const st = String(rec.status || '').trim().toLowerCase();
    if (st.includes('weekend') || st.includes('weekly')) {
      if (currentWeek.length) {
        weeks.push(currentWeek);
        currentWeek = [];
      }
    } else {
      currentWeek.push(rec);
    }
  });
  if (currentWeek.length) weeks.push(currentWeek);

  let prevWeekWasNight = false;
  weeks.forEach((wk) => {
    const nightRecs = wk.filter((r) => !isOffOrNonWorkingRow(r) && isNightShiftCode(r.shift));
    const hasNightThisWeek = nightRecs.length > 0;
    if (hasNightThisWeek && prevWeekWasNight) {
      const replacementDayShift = Math.random() < 0.5 ? 'MO-8' : 'AF-2';
      nightRecs.forEach((rec) => {
        rec.shift = replacementDayShift;
        applyShiftAutoTimesToRow(rec, true);
        recalculateRowLateAndStatus(rec);
        recalculateRowOTFromSchedule(rec);
      });
      fixedNightWeeks++;
      prevWeekWasNight = false;
    } else if (wk.some((r) => !isOffOrNonWorkingRow(r))) {
      prevWeekWasNight = hasNightThisWeek;
    }
  });

  records.forEach((rec) => {
    if (isOffOrNonWorkingRow(rec)) {
      rec.shift = '';
      rec.inTime = '';
      rec.outTime = '';
      rec.late = '';
      rec.ot = '';
      return;
    }

    const before = JSON.stringify(rec);
    if (!rec.shift) {
      rec.shift = detectShiftFromPunchTimes(rec.inTime, rec.outTime) || 'MO-8';
    }
    applyInTimeFromLateDuration(rec);
    applyShiftAutoTimesToRow(rec, false);
    recalculateRowLateAndStatus(rec);
    recalculateRowOTFromSchedule(rec);

    if (Number(rec.ot || 0) > 2) {
      adjustOutTimeForTargetOT(rec, 2);
      cappedOtRows++;
    }

    const shiftKey = String(rec.shift || '').trim().toUpperCase();
    const sched = SHIFT_SCHEDULE_MINUTES[shiftKey];
    const outSecsTotal = parseTimeToSeconds(rec.outTime);
    if (sched && outSecsTotal !== null) {
      const normOutSecs = sched.overnight && outSecsTotal < 43200 ? outSecsTotal + 86400 : outSecsTotal;
      const otForAllowance = Math.max(0, Math.min(2, Math.round(Number(rec.ot || 0))));
      const scheduledEndWithOtSecs = (sched.end + otForAllowance * 60) * 60;
      if (normOutSecs - scheduledEndWithOtSecs > 900) {
        rec.outTime = formatMinutesTo12HourWithSeconds(
          sched.end + otForAllowance * 60 + randomOffset(0, 12)
        );
      }
    }

    if (JSON.stringify(rec) !== before) fixedRows++;
  });

  const trimmedMonthlyOt = enforceMonthlyOtCapOnRecords(records);

  return { fixedRows, fixedNightWeeks, cappedOtRows, trimmedMonthlyOt };
}

function parseAttendanceLines(lines) {
  const emp = createEmptyEmployeeRecord();
  const nonRowLines = [];
  const parsedRows = [];

  const dateRegex = /\b(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4})\b/;
  const timeRegex = /\b(\d{1,2}:\d{2}(?::\d{2})?\s*(?:AM|PM)?)\b/gi;
  const dayRegex = /\b(Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday)\b/i;
  const statusRegex = /\b(Present|Absent|Weekend|Weekly Off|Holiday|Late|Leave(?:\s*\([A-Z0-9\/]+\))?)\b/i;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const dateMatch = line.match(dateRegex);

    if (dateMatch && !/Joining\s*Date|Last\s*Day|Printed\s*on/i.test(line)) {
      const dateVal = dateMatch[1];
      let rest = line.replace(dateVal, ' ');

      const slMatch = rest.match(/^\s*(\d{1,2})\b/);
      if (slMatch) rest = rest.replace(slMatch[0], ' ');

      const dayMatch = rest.match(dayRegex);
      const dayVal = dayMatch ? capitalizeWord(dayMatch[1]) : deriveWeekdayFromDate(dateVal);
      if (dayMatch) rest = rest.replace(dayMatch[0], ' ');

      const times = [];
      let tMatch;
      timeRegex.lastIndex = 0;
      while ((tMatch = timeRegex.exec(rest)) !== null) {
        times.push(tMatch[1].trim());
      }
      rest = rest.replace(timeRegex, ' ');

      const clockTimes = times.filter((t) => /AM|PM/i.test(t));
      const durationTimes = times.filter((t) => !/AM|PM/i.test(t));

      let inTime = clockTimes[0] || '';
      let outTime = clockTimes[1] || '';
      let late = durationTimes[0] || '';

      if (!inTime && times.length >= 2) {
        inTime = times[0];
        outTime = times[1];
        late = times[2] || '';
      }

      const shiftMatch = rest.match(/\b(M[O0]|NI|AF)\s*-?\s*(0?6|0?7|0?8|10|0?2)\b/i);
      const normalizedPrefix = shiftMatch ? shiftMatch[1].toUpperCase().replace('M0', 'MO') : '';
      let normalizedNum = shiftMatch ? String(parseInt(shiftMatch[2], 10)) : '';
      if (normalizedPrefix === 'MO' && normalizedNum === '7') normalizedNum = '07';
      const rawShift = shiftMatch ? `${normalizedPrefix}-${normalizedNum}` : '';
      let shiftVal = SHIFT_SCHEDULE_MINUTES[rawShift] ? rawShift : '';
      if (shiftMatch) rest = rest.replace(shiftMatch[0], ' ');

      const statusMatch = rest.match(statusRegex);
      let statusVal = statusMatch ? normalizeStatusLabel(statusMatch[1]) : '';
      if (statusMatch) rest = rest.replace(statusMatch[0], ' ');

      const leftoverTokens = rest
        .replace(/\b\d+(?:\.\d+)?\b/g, ' ')
        .replace(/[^A-Za-z\-]/g, ' ')
        .trim();
      const hasUnwantedShiftOrFestival = Boolean(leftoverTokens) && !statusVal;

      let otVal = '';
      const otMatch = rest.match(/(?:^|\s)(\d+(?:\.\d+)?)(?=\s|$)/);
      if (otMatch) {
        otVal = Math.round(parseFloat(otMatch[1]));
        rest = rest.replace(otMatch[0], ' ');
      }

      const remarkVal = '';

      const hasNoActivityData =
        !shiftVal &&
        !inTime &&
        !outTime &&
        (!late || /^0{1,2}:0{2}(?::0{2})?$/.test(late)) &&
        (!otVal || Number(otVal) === 0);

      if (!statusVal) {
        if (hasUnwantedShiftOrFestival && !inTime && !outTime) {
          statusVal = 'Holiday';
          shiftVal = '';
        } else if (dayVal.toLowerCase() === 'friday' && hasNoActivityData) {
          statusVal = 'Weekend';
        } else if (inTime || outTime) {
          statusVal = 'Present';
        } else if (hasNoActivityData) {
          statusVal = 'Holiday';
        } else {
          statusVal = 'Absent';
        }
      }

      if (/^(weekend|weekly\s*off|holiday|leave|absent)/i.test(statusVal)) {
        shiftVal = '';
        inTime = '';
        outTime = '';
        late = '';
        otVal = '';
      }

      if (!shiftVal && !/^(weekend|weekly\s*off|absent|leave|holiday)/i.test(statusVal)) {
        shiftVal = detectShiftFromPunchTimes(inTime, outTime);
      }

      const rowObj = {
        id: `row_${Date.now()}_${parsedRows.length}_${Math.random().toString(36).slice(2, 5)}`,
        date: dateVal,
        day: dayVal,
        shift: shiftVal,
        inTime,
        outTime,
        late,
        ot: otVal,
        status: statusVal,
        remark: remarkVal,
      };
      orderClockTimesForShift(rowObj, clockTimes);
      applyInTimeFromLateDuration(rowObj);
      applyShiftAutoTimesToRow(rowObj, false);
      recalculateRowLateAndStatus(rowObj);
      recalculateRowOTFromSchedule(rowObj);
      parsedRows.push(rowObj);
    } else {
      nonRowLines.push(line);
    }
  }

  const headerBlob = nonRowLines.join('\n');
  const extractField = (patterns) => {
    for (const rx of patterns) {
      const m = headerBlob.match(rx);
      if (m && m[1] !== undefined) {
        const val = m[1].trim();
        if (
          /^(ID|Card\s*No|Emp\s*Type|Department|Section|Line|Name|Designation|Joining\s*Date|Working\s*Days|Present|Holiday|Leave|Late|Absent|Weekly\s*Off|Last\s*Day|Gen_HD|SL\s*No|Date|Day|Shift)\s*:?$/i.test(
            val
          )
        ) {
          return '';
        }
        return val;
      }
    }
    return '';
  };

  emp.meta.empId = extractField([/\bID\s*:\s*([A-Za-z0-9\-_]*)/i]);
  emp.meta.empCard = extractField([/\bCard\s*No\s*:\s*([A-Za-z0-9\-_]*)/i]);
  emp.meta.empType = extractField([
    /\bEmp\s*Type\s*:\s*([^\n|]*?)(?=\s+(?:Department|Section|Line|Name|Designation|Joining|Working|Present|Holiday|Leave|Late|Absent|Weekly|Last|Gen_HD|SL\s*No)\b|$)/i,
  ]);
  emp.meta.empName = extractField([
    /\bName\s*:\s*([^\n|]*?)(?=\s+(?:Department|Section|Line|Designation|Joining|Working|Present|Holiday|Leave|Late|Absent|Weekly|Last|Gen_HD|ID|Card|SL\s*No)\b|$)/i,
  ]);
  emp.meta.designation = extractField([
    /\bDesignation\s*:\s*([^\n|]*?)(?=\s+(?:Department|Section|Line|Joining|Working|Present|Holiday|Leave|Late|Absent|Weekly|Last|Gen_HD|SL\s*No)\b|$)/i,
  ]);
  emp.meta.department = extractField([
    /\bDepartment\s*:\s*([^\n|]*?)(?=\s+(?:Section|Line|Name|Designation|Joining|Working|Present|Holiday|Leave|Late|Absent|Weekly|Last|Gen_HD|SL\s*No)\b|$)/i,
  ]);
  emp.meta.section = extractField([
    /\bSection\s*:\s*([^\n|]*?)(?=\s+(?:Line|Name|Designation|Joining|Working|Present|Holiday|Leave|Late|Absent|Weekly|Last|Gen_HD|SL\s*No)\b|$)/i,
  ]);
  emp.meta.line = extractField([
    /\bLine\s*:\s*([^\n|]*?)(?=\s+(?:Name|Designation|Joining|Working|Present|Holiday|Leave|Late|Absent|Weekly|Last|Gen_HD|SL\s*No)\b|$)/i,
  ]);
  emp.meta.joiningDate = extractField([/\bJoining\s*Date\s*:\s*(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4})?/i]);
  emp.meta.lastDay = extractField([/\bLast\s*Day\s*:\s*(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4})?/i]);
  emp.meta.genHd = extractField([
    /\bGen_HD\s*:\s*([^\n|]*?)(?=\s+(?:SL\s*No|Date|Day|Shift|Leave|Late|Absent|Weekly|Last)\b|$)/i,
  ]);

  const topLines = nonRowLines.filter(
    (l) =>
      !/^(ID|Card No|Emp Type|Department|Section|Line|Name|Designation|Joining Date|Working Days|Present|Holiday|Leave|Late|Absent|Weekly Off|Last Day|Gen_HD|SL No|Total)\b/i.test(
        l
      )
  );

  for (const l of topLines) {
    if (
      !emp.meta.company &&
      /(Ltd\.?|Limited|Inc\.?|Corp\.?|Company|Industries|Textiles|Packages|Apparels|Garments)/i.test(l)
    ) {
      emp.meta.company = l;
    } else if (
      emp.meta.company &&
      !emp.meta.address &&
      !/Attendance|Report|Statement/i.test(l) &&
      !/^[A-Za-z]+\s*[-–]\s*\d{4}$/.test(l)
    ) {
      emp.meta.address = l;
    } else if (/Monthly\s+Individual\s+Attendance|Attendance\s+Report|Job\s+Card/i.test(l)) {
      emp.meta.reportTitle = l;
    } else if (
      /^(January|February|March|April|May|June|July|August|September|October|November|December)\s*[-–]\s*\d{4}$/i.test(
        l
      )
    ) {
      emp.meta.period = l;
    }
  }

  if (!emp.meta.company && topLines.length > 0) emp.meta.company = topLines[0];

  emp.records = parsedRows;
  emp.kpis = computeKPIsFromRecords(parsedRows);

  return [emp];
}

async function extractSinglePDFFile(file) {
  const arrayBuffer = await file.arrayBuffer();
  if (pdfjsLib.GlobalWorkerOptions) {
    pdfjsLib.GlobalWorkerOptions.workerSrc = '';
  }
  const pdfDoc = await pdfjsLib.getDocument({ data: arrayBuffer, disableWorker: true }).promise;

  const allEmployees = [];
  const allLines = [];

  for (let pageNum = 1; pageNum <= pdfDoc.numPages; pageNum++) {
    const page = await pdfDoc.getPage(pageNum);
    const textContent = await page.getTextContent();
    const items = textContent.items || [];

    const rows = [];
    items.forEach((item) => {
      const str = (item.str || '').trim();
      if (!str) return;
      const x = item.transform ? item.transform[4] : 0;
      const y = item.transform ? item.transform[5] : 0;
      let row = rows.find((r) => Math.abs(r.y - y) <= 3.2);
      if (!row) {
        row = { y, tokens: [] };
        rows.push(row);
      }
      row.tokens.push({ x, str });
    });

    rows.sort((a, b) => b.y - a.y);
    const pageLines = [];
    rows.forEach((r) => {
      r.tokens.sort((a, b) => a.x - b.x);
      const joined = r.tokens
        .map((t) => t.str)
        .join(' ')
        .replace(/\s{2,}/g, ' ')
        .trim();
      if (joined) {
        pageLines.push(joined);
        allLines.push(joined);
      }
    });

    const parsedOnPage = parseAttendanceLines(pageLines);
    if (parsedOnPage.length && parsedOnPage[0].records.length > 0) {
      allEmployees.push(...parsedOnPage);
    }
  }

  if (!allEmployees.length) {
    allEmployees.push(...parseAttendanceLines(allLines));
  }

  return { employees: allEmployees, rawText: allLines.join('\n') };
}

function getStatusBadgeClass(status) {
  const s = (status || '').toLowerCase();
  if (s.includes('present')) return 'bg-emerald-50 text-emerald-700 border-emerald-200/90';
  if (s.includes('absent')) return 'bg-rose-50 text-rose-700 border-rose-200/90';
  if (s.includes('leave')) return 'bg-amber-50 text-amber-800 border-amber-200/90';
  if (s.includes('weekend') || s.includes('weekly'))
    return 'bg-slate-100 text-slate-600 border-slate-200';
  if (s.includes('holiday')) return 'bg-sky-50 text-sky-700 border-sky-200/90';
  if (s.includes('late')) return 'bg-orange-50 text-orange-700 border-orange-200/90';
  return 'bg-slate-50 text-slate-700 border-slate-200';
}

// =========================================================================
// 3. MAIN REACT COMPONENT
// =========================================================================
export default function AttendanceAutomationTool() {
  const [sourceFileName, setSourceFileName] = useState('');
  const [rawExtractedText, setRawExtractedText] = useState('');
  const [employees, setEmployees] = useState([]);
  const [activeEmployeeIdx, setActiveEmployeeIdx] = useState(0);
  const [autoSyncKPIs, setAutoSyncKPIs] = useState(true);
  const [activeFilter, setActiveFilter] = useState('ALL');
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedRows, setSelectedRows] = useState(() => new Set());
  const [isEdited, setIsEdited] = useState(false);
  const [originalSnapshot, setOriginalSnapshot] = useState(null);
  const [undoStack, setUndoStack] = useState([]);
  const [redoStack, setRedoStack] = useState([]);

  const [isLoading, setIsLoading] = useState(false);
  const [loadingText, setLoadingText] = useState('Analyzing PDF structure & extracting records...');
  const [dragOver, setDragOver] = useState(false);
  const [rawModalOpen, setRawModalOpen] = useState(false);
  const [toasts, setToasts] = useState([]);

  const fileInputRef = useRef(null);
  const appendNextUploadRef = useRef(false);

  const showToast = useCallback((message, type = 'info') => {
    const id = `${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    setToasts((prev) => [...prev, { id, message, type }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3400);
  }, []);

  const currentEmployee = useMemo(() => {
    if (!employees.length) return createEmptyEmployeeRecord();
    return employees[Math.min(activeEmployeeIdx, employees.length - 1)] || createEmptyEmployeeRecord();
  }, [employees, activeEmployeeIdx]);

  const pushUndoSnapshot = useCallback((currentEmps) => {
    setUndoStack((prev) => {
      const next = [...prev, cloneEmployeesSnapshot(currentEmps)];
      if (next.length > 40) next.shift();
      return next;
    });
    setRedoStack([]);
  }, []);

  const handleUndo = useCallback(() => {
    setUndoStack((prevUndo) => {
      if (!prevUndo.length) return prevUndo;
      const last = prevUndo[prevUndo.length - 1];
      setRedoStack((prevRedo) => [...prevRedo, cloneEmployeesSnapshot(employees)]);
      setEmployees(last);
      setSelectedRows(new Set());
      showToast('Undid last change.', 'info');
      return prevUndo.slice(0, -1);
    });
  }, [employees, showToast]);

  const handleRedo = useCallback(() => {
    setRedoStack((prevRedo) => {
      if (!prevRedo.length) return prevRedo;
      const nextState = prevRedo[prevRedo.length - 1];
      setUndoStack((prevUndo) => [...prevUndo, cloneEmployeesSnapshot(employees)]);
      setEmployees(nextState);
      setSelectedRows(new Set());
      showToast('Redid change.', 'info');
      return prevRedo.slice(0, -1);
    });
  }, [employees, showToast]);

  const handleRevertToOriginal = () => {
    if (!originalSnapshot) return;
    pushUndoSnapshot(employees);
    const restored = cloneEmployeesSnapshot(originalSnapshot);
    setEmployees(restored);
    setActiveEmployeeIdx((idx) => Math.min(idx, restored.length - 1));
    setSelectedRows(new Set());
    setIsEdited(false);
    showToast('Reverted all edits back to original parsed PDF.', 'success');
  };

  useEffect(() => {
    const onKeyDown = (e) => {
      if (
        document.activeElement &&
        ['INPUT', 'SELECT', 'TEXTAREA'].includes(document.activeElement.tagName)
      ) {
        return;
      }
      if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === 'z') {
        e.preventDefault();
        handleUndo();
      } else if (
        (e.ctrlKey || e.metaKey) &&
        (e.key.toLowerCase() === 'y' || (e.shiftKey && e.key.toLowerCase() === 'z'))
      ) {
        e.preventDefault();
        handleRedo();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [handleUndo, handleRedo]);

  const triggerFilePicker = (append = false) => {
    appendNextUploadRef.current = Boolean(append);
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
      fileInputRef.current.click();
    }
  };

  const processUploadedPDFBatch = async (files, append = false) => {
    const pdfFiles = Array.from(files || []).filter(
      (f) => f.name.toLowerCase().endsWith('.pdf') || f.type === 'application/pdf'
    );
    if (!pdfFiles.length) {
      showToast('Please select valid PDF file(s) (.pdf).', 'error');
      return;
    }

    setIsLoading(true);
    setLoadingText(
      pdfFiles.length > 1
        ? `Reading ${pdfFiles.length} PDF files...`
        : `Reading "${pdfFiles[0].name}"...`
    );

    try {
      const extractedEmployees = [];
      const rawBlocks = [];

      for (let i = 0; i < pdfFiles.length; i++) {
        const f = pdfFiles[i];
        setLoadingText(`Parsing (${i + 1}/${pdfFiles.length}): "${f.name}"...`);
        const res = await extractSinglePDFFile(f);
        extractedEmployees.push(...res.employees);
        rawBlocks.push(`=== ${f.name} ===\n${res.rawText}`);
      }

      if (append && employees.length) {
        pushUndoSnapshot(employees);
        const merged = [...employees, ...extractedEmployees];
        setEmployees(merged);
        setRawExtractedText((prev) => [prev, ...rawBlocks].filter(Boolean).join('\n\n'));
        setSourceFileName(`${merged.length} Employees Loaded`);
        setActiveEmployeeIdx(merged.length - extractedEmployees.length);
        setOriginalSnapshot(cloneEmployeesSnapshot(merged));
      } else {
        const nextList = extractedEmployees.length
          ? extractedEmployees
          : [createEmptyEmployeeRecord()];
        setEmployees(nextList);
        setRawExtractedText(rawBlocks.join('\n\n'));
        setSourceFileName(
          pdfFiles.length > 1
            ? `${pdfFiles.length} PDFs (${nextList.length} Employees)`
            : pdfFiles[0].name
        );
        setActiveEmployeeIdx(0);
        setUndoStack([]);
        setRedoStack([]);
        setOriginalSnapshot(cloneEmployeesSnapshot(nextList));
      }

      setIsEdited(false);
      setSelectedRows(new Set());
      setActiveFilter('ALL');

      const totalRows = extractedEmployees.reduce((sum, e) => sum + e.records.length, 0);
      showToast(
        extractedEmployees.length > 1
          ? `Loaded ${extractedEmployees.length} employees (${totalRows} total rows) from ${pdfFiles.length} PDF(s).`
          : `Extracted ${totalRows} attendance rows from "${pdfFiles[0].name}".`,
        'success'
      );
    } catch (err) {
      console.error('PDF Parse Error:', err);
      showToast('Could not parse PDF. Try another file or start a blank sheet.', 'error');
    } finally {
      setIsLoading(false);
    }
  };

  const resetToBlankState = (notify = false) => {
    setSourceFileName('');
    setRawExtractedText('');
    setEmployees([]);
    setActiveEmployeeIdx(0);
    setActiveFilter('ALL');
    setSearchQuery('');
    setSelectedRows(new Set());
    setIsEdited(false);
    setOriginalSnapshot(null);
    setUndoStack([]);
    setRedoStack([]);
    if (notify) showToast('Workspace cleared.', 'info');
  };

  const startBlankManualSheet = () => {
    const emp = createEmptyEmployeeRecord();
    emp.records = [
      {
        id: `row_${Date.now()}_0`,
        date: '',
        day: '',
        shift: '',
        inTime: '',
        outTime: '',
        late: '',
        ot: 0,
        status: 'Present',
        remark: '',
      },
    ];
    emp.kpis = computeKPIsFromRecords(emp.records);
    setSourceFileName('Manual_Attendance_Sheet.pdf');
    setEmployees([emp]);
    setActiveEmployeeIdx(0);
    setIsEdited(false);
    setSelectedRows(new Set());
    setOriginalSnapshot(cloneEmployeesSnapshot([emp]));
    showToast('Started a blank editable attendance sheet.', 'info');
  };

  // Mutate active employee helper with undo snapshot & optional KPI sync
  const mutateActiveEmployee = (mutatorFn, syncKpis = true) => {
    pushUndoSnapshot(employees);
    setEmployees((prev) =>
      prev.map((emp, idx) => {
        if (idx !== activeEmployeeIdx) return emp;
        const copy = cloneEmployeesSnapshot([emp])[0];
        mutatorFn(copy);
        if (syncKpis) {
          const computed = computeKPIsFromRecords(copy.records);
          if (autoSyncKPIs) {
            copy.kpis = computed;
          } else {
            copy.kpis.ot = computed.ot;
          }
        }
        return copy;
      })
    );
    setIsEdited(true);
  };

  const handleMetaChange = (field, value) => {
    mutateActiveEmployee((emp) => {
      emp.meta[field] = value;
    }, false);
  };

  const handleManualKpiEdit = (field, rawValue) => {
    if (autoSyncKPIs) setAutoSyncKPIs(false);
    mutateActiveEmployee((emp) => {
      emp.kpis[field] = rawValue === '' ? '' : Number(rawValue);
    }, false);
  };

  const handleAutoSyncToggle = (checked) => {
    setAutoSyncKPIs(checked);
    if (checked) {
      setEmployees((prev) =>
        prev.map((emp, idx) => {
          if (idx !== activeEmployeeIdx) return emp;
          return { ...emp, kpis: computeKPIsFromRecords(emp.records) };
        })
      );
    }
  };

  const handleRowFieldChange = (index, field, value) => {
    mutateActiveEmployee((emp) => {
      const rec = emp.records[index];
      if (!rec) return;
      const val = field === 'ot' ? (value === '' ? '' : Math.max(0, Math.round(Number(value)))) : value;
      rec[field] = val;

      if (field === 'date' && value) {
        const derivedDay = deriveWeekdayFromDate(value);
        if (derivedDay) rec.day = derivedDay;
      }

      if (field === 'status' && /^(weekend|weekly\s*off|holiday|leave|absent)/i.test(String(value))) {
        rec.shift = '';
        rec.inTime = '';
        rec.outTime = '';
        rec.late = '';
        rec.ot = '';
      } else if (field === 'shift') {
        const shiftUpper = String(value || '').trim().toUpperCase();
        if (
          (shiftUpper === 'MO-6' || shiftUpper === 'MO-8') &&
          index > 0 &&
          !isOffOrNonWorkingRow(emp.records[index - 1])
        ) {
          const prevShift = String(emp.records[index - 1].shift || '').trim().toUpperCase();
          if (prevShift === 'NI-8' || prevShift === 'NI-10') {
            showToast(
              `Shift turnaround warning: ${prevShift} cannot be followed the next day by ${shiftUpper}.`,
              'warning'
            );
          }
        }
        applyShiftAutoTimesToRow(rec, true);
        recalculateRowLateAndStatus(rec);
        recalculateRowOTFromSchedule(rec);
      } else if (field === 'inTime') {
        if (!rec.shift && !/^(weekend|weekly\s*off|absent|leave|holiday)/i.test(rec.status || '')) {
          rec.shift = detectShiftFromPunchTimes(rec.inTime, rec.outTime);
        }
        recalculateRowLateAndStatus(rec);
      } else if (field === 'outTime') {
        if (!rec.shift && !/^(weekend|weekly\s*off|absent|leave|holiday)/i.test(rec.status || '')) {
          rec.shift = detectShiftFromPunchTimes(rec.inTime, rec.outTime);
        }
        recalculateRowOTFromSchedule(rec);
      } else if (field === 'ot') {
        adjustOutTimeForTargetOT(rec, Number(val || 0));
      } else if (field === 'late') {
        applyInTimeFromLateDuration(rec, true);
      }
    });
  };

  const handleAddLedgerRow = () => {
    mutateActiveEmployee((emp) => {
      const last = emp.records[emp.records.length - 1];
      let nextDate = '';
      let nextDay = '';
      if (last && last.date) {
        const m = last.date.match(/^(\d{1,2})([\/\-\.])(\d{1,2})\2(\d{2,4})$/);
        if (m) {
          const d = parseInt(m[1], 10);
          const sep = m[2];
          const mo = parseInt(m[3], 10) - 1;
          let yr = parseInt(m[4], 10);
          if (yr < 100) yr += 2000;
          const dt = new Date(yr, mo, d + 1);
          if (!Number.isNaN(dt.getTime())) {
            const dd = String(dt.getDate()).padStart(2, '0');
            const mm = String(dt.getMonth() + 1).padStart(2, '0');
            nextDate = `${dd}${sep}${mm}${sep}${dt.getFullYear()}`;
            nextDay = WEEKDAY_NAMES[dt.getDay()];
          }
        }
      }

      emp.records.push({
        id: `row_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        date: nextDate,
        day: nextDay,
        shift: nextDay === 'Friday' ? '' : last ? last.shift : '',
        inTime: '',
        outTime: '',
        late: '',
        ot: 0,
        status: nextDay === 'Friday' ? 'Weekend' : 'Present',
        remark: '',
      });
    });
    showToast('New attendance row added.', 'success');
  };

  const handleDuplicateRow = (index) => {
    mutateActiveEmployee((emp) => {
      const src = emp.records[index];
      if (!src) return;
      emp.records.splice(index + 1, 0, {
        ...src,
        id: `row_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      });
    });
    showToast('Row duplicated.', 'info');
  };

  const handleDeleteRow = (index) => {
    const targetId = currentEmployee.records[index]?.id;
    mutateActiveEmployee((emp) => {
      emp.records.splice(index, 1);
    });
    if (targetId) {
      setSelectedRows((prev) => {
        const next = new Set(prev);
        next.delete(targetId);
        return next;
      });
    }
    showToast('Row removed.', 'info');
  };

  // =========================================================================
  // TOOLBAR & BATCH AUTOMATION ACTIONS
  // =========================================================================
  const handleFixAllAttendanceIssues = () => {
    const copy = cloneEmployeesSnapshot([currentEmployee])[0];
    const { fixedRows, fixedNightWeeks, cappedOtRows, trimmedMonthlyOt } =
      fixSingleEmployeeRecordSet(copy.records);

    if (fixedRows === 0 && fixedNightWeeks === 0 && cappedOtRows === 0 && trimmedMonthlyOt === 0) {
      showToast('No attendance issues detected — all rows are clean!', 'success');
      return;
    }

    mutateActiveEmployee((emp) => {
      emp.records = copy.records;
    });

    const parts = [];
    if (fixedRows) parts.push(`${fixedRows} row(s) repaired`);
    if (fixedNightWeeks) parts.push(`${fixedNightWeeks} night-shift conflict(s) rotated`);
    if (cappedOtRows) parts.push(`${cappedOtRows} daily OT capped ≤ 2h`);
    if (trimmedMonthlyOt) parts.push(`${trimmedMonthlyOt}h trimmed for ≤ 52h monthly limit`);
    showToast(`Audit complete: ${parts.join(', ')}.`, 'success');
  };

  const handleFixAllEmployeesBatch = () => {
    if (!employees.length) return;
    const cloned = cloneEmployeesSnapshot(employees);
    let totalFixedRows = 0;
    let totalFixedWeeks = 0;
    let totalCappedOt = 0;
    let totalTrimmedMonthly = 0;
    let affectedEmployees = 0;

    cloned.forEach((emp) => {
      const res = fixSingleEmployeeRecordSet(emp.records);
      if (
        res.fixedRows > 0 ||
        res.fixedNightWeeks > 0 ||
        res.cappedOtRows > 0 ||
        res.trimmedMonthlyOt > 0
      ) {
        affectedEmployees++;
        totalFixedRows += res.fixedRows;
        totalFixedWeeks += res.fixedNightWeeks;
        totalCappedOt += res.cappedOtRows;
        totalTrimmedMonthly += res.trimmedMonthlyOt;
      }
      emp.kpis = computeKPIsFromRecords(emp.records);
    });

    if (affectedEmployees === 0) {
      showToast('All uploaded employees are already clean — zero issues found!', 'success');
      return;
    }

    pushUndoSnapshot(employees);
    setEmployees(cloned);
    setIsEdited(true);
    showToast(
      `Batch repaired ${affectedEmployees} employee(s): ${totalFixedRows} row(s) fixed, ${totalFixedWeeks} night conflict(s) rotated, ${totalCappedOt} daily OT capped ≤ 2h, ${totalTrimmedMonthly}h monthly OT trimmed ≤ 52h.`,
      'success'
    );
  };

  const handleCapOvertimeAtTwoHours = () => {
    const copy = cloneEmployeesSnapshot([currentEmployee])[0];
    let cappedDays = 0;
    copy.records.forEach((rec) => {
      if (isOffOrNonWorkingRow(rec)) return;
      if (Number(rec.ot || 0) > 2) {
        adjustOutTimeForTargetOT(rec, 2);
        cappedDays++;
      }
    });
    const trimmedMonthly = enforceMonthlyOtCapOnRecords(copy.records);

    if (cappedDays === 0 && trimmedMonthly === 0) {
      showToast('All days are already ≤ 2h OT and monthly total is ≤ 52h.', 'info');
      return;
    }

    mutateActiveEmployee((emp) => {
      emp.records = copy.records;
    });
    showToast(
      `Enforced OT compliance: capped ${cappedDays} day(s) at 2h and kept monthly total ≤ 52h.`,
      'success'
    );
  };

  const handleCapOvertimeAllEmployeesBatch = () => {
    if (!employees.length) return;
    const cloned = cloneEmployeesSnapshot(employees);
    let totalCapped = 0;
    let totalTrimmedMonthly = 0;
    let affectedEmployees = 0;

    cloned.forEach((emp) => {
      let empCapped = 0;
      emp.records.forEach((rec) => {
        if (isOffOrNonWorkingRow(rec)) return;
        if (Number(rec.ot || 0) > 2) {
          adjustOutTimeForTargetOT(rec, 2);
          empCapped++;
        }
      });
      const empTrimmed = enforceMonthlyOtCapOnRecords(emp.records);
      if (empCapped > 0 || empTrimmed > 0) {
        affectedEmployees++;
        totalCapped += empCapped;
        totalTrimmedMonthly += empTrimmed;
        emp.kpis = computeKPIsFromRecords(emp.records);
      }
    });

    if (totalCapped === 0 && totalTrimmedMonthly === 0) {
      showToast('All employees already have ≤ 2h daily OT and ≤ 52h monthly OT.', 'info');
      return;
    }

    pushUndoSnapshot(employees);
    setEmployees(cloned);
    setIsEdited(true);
    showToast(
      `Enforced OT limits across ${affectedEmployees} employee(s): ${totalCapped} day(s) capped ≤ 2h, ${totalTrimmedMonthly}h trimmed ≤ 52h/month.`,
      'success'
    );
  };

  const handleAutoCalculateOT = (onlySelected = false) => {
    let updated = 0;
    mutateActiveEmployee((emp) => {
      emp.records.forEach((rec) => {
        if (onlySelected && !selectedRows.has(rec.id)) return;
        const st = (rec.status || '').toLowerCase();
        if (
          st.includes('weekend') ||
          st.includes('weekly') ||
          st.includes('absent') ||
          st.includes('leave') ||
          st.includes('holiday')
        ) {
          rec.ot = '';
          return;
        }
        const inMins = parseTimeToMinutes(rec.inTime);
        const outMins = parseTimeToMinutes(rec.outTime);
        const shiftKey = String(rec.shift || '').trim().toUpperCase();
        const sched = SHIFT_SCHEDULE_MINUTES[shiftKey];

        if (sched && outMins !== null) {
          if (inMins !== null && Math.abs(inMins - outMins) < 5) {
            rec.ot = 0;
          } else {
            rec.ot = computeExpectedOtFromOutTime(shiftKey, outMins);
          }
          updated++;
        } else if (inMins !== null && outMins !== null) {
          let worked = outMins - inMins;
          if (worked < 0) worked += 24 * 60;
          rec.ot = Math.max(0, Math.round((worked - 540) / 60));
          updated++;
        }
      });
    });
    showToast(`Calculated integer OT for ${updated} row(s).`, 'success');
  };

  const handleAutoFillMissingShiftTimes = (onlySelected = false) => {
    let updated = 0;
    mutateActiveEmployee((emp) => {
      emp.records.forEach((rec) => {
        if (onlySelected && !selectedRows.has(rec.id)) return;
        const before = `${rec.inTime}|${rec.outTime}|${rec.late}|${rec.status}`;
        applyShiftAutoTimesToRow(rec, false);
        recalculateRowLateAndStatus(rec);
        const after = `${rec.inTime}|${rec.outTime}|${rec.late}|${rec.status}`;
        if (before !== after) updated++;
      });
    });
    showToast(
      updated > 0
        ? `Auto-filled & checked times for ${updated} row(s).`
        : 'All working rows already have valid times.',
      updated > 0 ? 'success' : 'info'
    );
  };

  const handleSetAllFridaysWeekend = () => {
    let updated = 0;
    mutateActiveEmployee((emp) => {
      emp.records.forEach((rec) => {
        if (String(rec.day || '').trim().toLowerCase() === 'friday') {
          rec.status = 'Weekend';
          rec.shift = '';
          rec.inTime = '';
          rec.outTime = '';
          rec.late = '';
          rec.ot = '';
          updated++;
        }
      });
    });
    showToast(`Updated ${updated} Friday row(s) to Weekend.`, 'success');
  };

  const handleSelectFullWeekExceptFriday = (weekNumStr) => {
    const weekNum = parseInt(weekNumStr, 10);
    if (!weekNum) return;
    const weeks = getSplitWorkWeeks(currentEmployee.records);
    const targetWeek = weeks[weekNum - 1];
    if (!targetWeek || !targetWeek.length) {
      setSelectedRows(new Set());
      showToast(`Week ${weekNum} has no working days.`, 'info');
      return;
    }
    setSelectedRows(new Set(targetWeek.map(({ rec }) => rec.id)));
    showToast(
      `Selected ${targetWeek.length} day(s) in Week ${weekNum} (${targetWeek[0].rec.date} – ${
        targetWeek[targetWeek.length - 1].rec.date
      }).`,
      'success'
    );
  };

  const handleToggleWeekSelectionByNumber = (weekNum) => {
    const weeks = getSplitWorkWeeks(currentEmployee.records);
    const targetWeek = weeks[weekNum - 1];
    if (!targetWeek || !targetWeek.length) return;
    const isAllSelected = targetWeek.every(({ rec }) => selectedRows.has(rec.id));
    if (isAllSelected) {
      setSelectedRows(new Set());
      showToast(`Deselected Week ${weekNum}.`, 'info');
    } else {
      setSelectedRows(new Set(targetWeek.map(({ rec }) => rec.id)));
      showToast(
        `Selected Week ${weekNum} (${targetWeek[0].rec.date} – ${
          targetWeek[targetWeek.length - 1].rec.date
        }, ${targetWeek.length}d).`,
        'success'
      );
    }
  };

  const handleApplyShiftFromToolbar = (shiftCode) => {
    if (!shiftCode) return;
    const useSelected = selectedRows.size > 0;
    let updated = 0;
    mutateActiveEmployee((emp) => {
      emp.records.forEach((rec) => {
        if (useSelected && !selectedRows.has(rec.id)) return;
        const st = String(rec.status || '').toLowerCase();
        if (
          !useSelected &&
          (st.includes('weekend') ||
            st.includes('weekly') ||
            st.includes('absent') ||
            st.includes('leave') ||
            st.includes('holiday'))
        ) {
          return;
        }
        rec.shift = shiftCode;
        applyShiftAutoTimesToRow(rec, true);
        recalculateRowLateAndStatus(rec);
        recalculateRowOTFromSchedule(rec);
        updated++;
      });
    });
    showToast(`Applied shift ${shiftCode} to ${updated} row(s).`, 'success');
  };

  const handleBulkSetStatus = (newStatus) => {
    const count = selectedRows.size;
    mutateActiveEmployee((emp) => {
      emp.records.forEach((r) => {
        if (selectedRows.has(r.id)) {
          r.status = newStatus;
          if (/^(weekend|weekly\s*off|holiday|leave|absent)/i.test(newStatus)) {
            r.shift = '';
            r.inTime = '';
            r.outTime = '';
            r.late = '';
            r.ot = '';
          }
        }
      });
    });
    showToast(`Updated ${count} selected row(s) to "${newStatus}".`, 'success');
  };

  const handleBulkDeleteSelected = () => {
    const count = selectedRows.size;
    mutateActiveEmployee((emp) => {
      emp.records = emp.records.filter((r) => !selectedRows.has(r.id));
    });
    setSelectedRows(new Set());
    showToast(`Deleted ${count} selected row(s).`, 'info');
  };

  // =========================================================================
  // EXPORTS: CLASSIC A4 PDF, EXCEL (.XLSX) & FACTORY B&W PRINT
  // =========================================================================
  const renderEmployeeIntoPDFDoc = (doc, emp, isFirstPage) => {
    if (!isFirstPage) doc.addPage();
    const m = emp.meta;
    const k = emp.kpis;
    const pageW = doc.internal.pageSize.getWidth();
    const marginX = 9;
    const usableW = pageW - marginX * 2;
    let y = 10;

    doc.setTextColor(0, 0, 0);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(12);
    doc.text(m.company || 'Company Name', pageW / 2, y, { align: 'center' });
    y += 4.3;

    if (m.address) {
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(8.2);
      doc.text(m.address, pageW / 2, y, { align: 'center' });
      y += 4.3;
    }

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9.5);
    doc.text(m.reportTitle || 'Monthly Individual Attendance', pageW / 2, y, { align: 'center' });
    y += 4.2;

    if (m.period) {
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(8.8);
      doc.text(m.period, pageW / 2, y, { align: 'center' });
      y += 4.5;
    } else {
      y += 1.5;
    }

    const col1X = marginX;
    const col2X = marginX + 68;
    const col3X = marginX + 134;
    const metaRows = [
      [
        ['ID', m.empId],
        ['Department', m.department],
        ['Joining Date', m.joiningDate],
      ],
      [
        ['Card No', m.empCard],
        ['Section', m.section],
        ['Last Day', m.lastDay],
      ],
      [
        ['Emp Type', m.empType],
        ['Line', m.line],
        ['Gen_HD', m.genHd],
      ],
      [
        ['Name', m.empName],
        ['Designation', m.designation],
        ['', ''],
      ],
    ];

    doc.setFontSize(7.8);
    metaRows.forEach((row) => {
      const [c1, c2, c3] = row;
      if (c1[0]) {
        doc.setFont('helvetica', 'bold');
        doc.text(`${c1[0]} : `, col1X, y);
        doc.setFont('helvetica', 'normal');
        doc.text(String(c1[1] || ''), col1X + 18, y);
      }
      if (c2[0]) {
        doc.setFont('helvetica', 'bold');
        doc.text(`${c2[0]} : `, col2X, y);
        doc.setFont('helvetica', 'normal');
        doc.text(String(c2[1] || ''), col2X + 20, y);
      }
      if (c3[0]) {
        doc.setFont('helvetica', 'bold');
        doc.text(`${c3[0]} : `, col3X, y);
        doc.setFont('helvetica', 'normal');
        doc.text(String(c3[1] || ''), col3X + 21, y);
      }
      y += 3.9;
    });

    y += 0.8;

    const fmtMetric = (v) => (v === '' || v === null || v === undefined ? '' : String(v));
    const sumCols = [marginX, marginX + 34, marginX + 64, marginX + 94];

    const row1Pairs = [
      ['Working Days', fmtMetric(k.working)],
      ['Present', fmtMetric(k.present)],
      ['Holiday', fmtMetric(k.holiday)],
      ['Leave', fmtMetric(k.leave)],
    ];
    row1Pairs.forEach(([lbl, val], idx) => {
      const x = sumCols[idx];
      doc.setFont('helvetica', 'bold');
      doc.text(`${lbl} : `, x, y);
      const w = doc.getTextWidth(`${lbl} : `);
      doc.setFont('helvetica', 'normal');
      doc.text(val, x + w, y);
    });
    y += 3.9;

    const row2Pairs = [
      ['Late', fmtMetric(k.late)],
      ['Absent', fmtMetric(k.absent)],
      ['Weekly Off', fmtMetric(k.weekend)],
    ];
    row2Pairs.forEach(([lbl, val], idx) => {
      const x = sumCols[idx];
      doc.setFont('helvetica', 'bold');
      doc.text(`${lbl} : `, x, y);
      const w = doc.getTextWidth(`${lbl} : `);
      doc.setFont('helvetica', 'normal');
      doc.text(val, x + w, y);
    });
    y += 3.2;

    let totalOT = 0;
    const bodyRows = emp.records.map((r, i) => {
      const otNum = Number(r.ot || 0);
      totalOT += otNum;
      const otDisplay =
        r.ot === '' || r.ot === null || r.ot === undefined ? '' : String(Math.round(otNum));
      return [
        String(i + 1),
        r.date || '',
        r.day || '',
        r.shift || '',
        r.inTime || '',
        r.outTime || '',
        r.late || '',
        otDisplay,
        r.status || '',
        r.remark || '',
      ];
    });

    const finalTotalOT = Number(totalOT || k.ot || 0).toFixed(2);
    bodyRows.push([
      { content: 'Total', colSpan: 7, styles: { halign: 'right', fontStyle: 'bold' } },
      { content: finalTotalOT, styles: { halign: 'center', fontStyle: 'bold' } },
      { content: '', colSpan: 2 },
    ]);

    autoTable(doc, {
      startY: y,
      margin: { left: marginX, right: marginX, top: 8, bottom: 8 },
      head: [['SL No', 'Date', 'Day', 'Shift', 'In Time', 'Out Time', 'Late', 'OT', 'Status', 'Remark']],
      body: bodyRows,
      theme: 'grid',
      styles: {
        font: 'helvetica',
        fontSize: 7.3,
        cellPadding: { top: 1.05, right: 1.3, bottom: 1.05, left: 1.3 },
        textColor: [0, 0, 0],
        fillColor: [255, 255, 255],
        lineColor: [0, 0, 0],
        lineWidth: 0.2,
        valign: 'middle',
      },
      headStyles: {
        fillColor: [255, 255, 255],
        textColor: [0, 0, 0],
        fontStyle: 'bold',
        halign: 'center',
        lineColor: [0, 0, 0],
        lineWidth: 0.25,
      },
      columnStyles: {
        0: { cellWidth: 10, halign: 'center' },
        1: { cellWidth: 19, halign: 'center' },
        2: { cellWidth: 18, halign: 'left' },
        3: { cellWidth: 14, halign: 'center' },
        4: { cellWidth: 20, halign: 'center' },
        5: { cellWidth: 20, halign: 'center' },
        6: { cellWidth: 12, halign: 'center' },
        7: { cellWidth: 11, halign: 'center' },
        8: { cellWidth: 20, halign: 'center' },
        9: { cellWidth: usableW - 144, halign: 'left' },
      },
    });
  };

  const handleDownloadSingleEmployeePDF = () => {
    const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
    renderEmployeeIntoPDFDoc(doc, currentEmployee, true);
    const safeName = (
      currentEmployee.meta.empId ||
      currentEmployee.meta.empName ||
      'Attendance_Report'
    ).replace(/[^A-Za-z0-9_\-]/g, '_');
    doc.save(`${safeName}_Attendance.pdf`);
    showToast(`Downloaded single PDF for ${currentEmployee.meta.empName || safeName}.`, 'success');
  };

  const handleDownloadClassicPDF = () => {
    const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
    employees.forEach((emp, idx) => {
      renderEmployeeIntoPDFDoc(doc, emp, idx === 0);
    });
    const firstEmp = employees[0] || currentEmployee;
    const safeName =
      employees.length > 1
        ? `Batch_${employees.length}_Employees`
        : (firstEmp.meta.empId || firstEmp.meta.empName || 'Attendance_Report').replace(
            /[^A-Za-z0-9_\-]/g,
            '_'
          );
    doc.save(`${safeName}_Attendance.pdf`);
    showToast(
      employees.length > 1
        ? `Downloaded multi-page PDF (${employees.length} employees).`
        : `Downloaded ${safeName}_Attendance.pdf`,
      'success'
    );
  };

  const handleExportExcelWorkbook = () => {
    const wb = XLSX.utils.book_new();
    employees.forEach((emp, idx) => {
      const m = emp.meta;
      const k = emp.kpis;
      const aoa = [
        [m.company || 'Company Name'],
        [m.address || ''],
        [m.reportTitle || 'Monthly Individual Attendance'],
        [m.period || ''],
        [],
        ['ID:', m.empId, '', 'Department:', m.department, '', 'Joining Date:', m.joiningDate],
        ['Card No:', m.empCard, '', 'Section:', m.section, '', 'Last Day:', m.lastDay],
        ['Emp Type:', m.empType, '', 'Line:', m.line, '', 'Gen_HD:', m.genHd],
        ['Name:', m.empName, '', 'Designation:', m.designation],
        [],
        ['Working Days:', k.working, 'Present:', k.present, 'Holiday:', k.holiday, 'Leave:', k.leave],
        ['Late:', k.late, 'Absent:', k.absent, 'Weekly Off:', k.weekend, 'Total OT:', k.ot],
        [],
        ['SL No', 'Date', 'Day', 'Shift', 'In Time', 'Out Time', 'Late', 'OT', 'Status', 'Remark'],
      ];

      let totalOT = 0;
      emp.records.forEach((r, i) => {
        const otNum = Number(r.ot || 0);
        totalOT += otNum;
        const otCell = r.ot === '' || r.ot === null || r.ot === undefined ? '' : Math.round(otNum);
        aoa.push([
          i + 1,
          r.date,
          r.day,
          r.shift,
          r.inTime,
          r.outTime,
          r.late,
          otCell,
          r.status,
          r.remark,
        ]);
      });
      aoa.push(['', '', '', '', '', '', 'Total', Number(totalOT || k.ot || 0).toFixed(2), '', '']);

      const ws = XLSX.utils.aoa_to_sheet(aoa);
      const sheetName = (m.empId || m.empName || `Employee_${idx + 1}`)
        .replace(/[\\\/\?\*\[\]:]/g, '_')
        .slice(0, 30);
      XLSX.utils.book_append_sheet(wb, ws, sheetName || `Sheet_${idx + 1}`);
    });

    const firstEmp = employees[0] || currentEmployee;
    const safeName =
      employees.length > 1
        ? `Batch_${employees.length}_Employees`
        : (firstEmp.meta.empId || firstEmp.meta.empName || 'Attendance_Report').replace(
            /[^A-Za-z0-9_\-]/g,
            '_'
          );
    XLSX.writeFile(wb, `${safeName}_Attendance.xlsx`);
    showToast(`Exported ${safeName}_Attendance.xlsx`, 'success');
  };

  // Excel-style Keyboard Navigation inside table cells
  const handleCellKeyNavigation = (event, visRow, colIdx) => {
    const key = event.key;
    const isSelect = event.target && event.target.tagName === 'SELECT';

    let targetRow = visRow;
    let targetCol = colIdx;
    let shouldMove = false;

    if (key === 'Enter') {
      shouldMove = true;
      targetRow = event.shiftKey ? visRow - 1 : visRow + 1;
    } else if (key === 'ArrowDown' && (!isSelect || event.altKey)) {
      shouldMove = true;
      targetRow = visRow + 1;
    } else if (key === 'ArrowUp' && (!isSelect || event.altKey)) {
      shouldMove = true;
      targetRow = visRow - 1;
    } else if (event.altKey && key === 'ArrowRight') {
      shouldMove = true;
      targetCol = Math.min(8, colIdx + 1);
    } else if (event.altKey && key === 'ArrowLeft') {
      shouldMove = true;
      targetCol = Math.max(0, colIdx - 1);
    }

    if (!shouldMove) return;

    const targetEl = document.querySelector(
      `[data-vis-row="${targetRow}"][data-col="${targetCol}"]`
    );
    if (!targetEl) return;

    event.preventDefault();
    event.target.blur();

    requestAnimationFrame(() => {
      const nextEl = document.querySelector(
        `[data-vis-row="${targetRow}"][data-col="${targetCol}"]`
      );
      if (nextEl) {
        nextEl.focus();
        if (typeof nextEl.select === 'function' && nextEl.tagName === 'INPUT') {
          nextEl.select();
        }
      }
    });
  };

  // =========================================================================
  // DERIVED METRICS & AUDIT STATE FOR CURRENT EMPLOYEE & BATCH
  // =========================================================================
  const audit = useMemo(
    () => computeRowAuditState(currentEmployee.records),
    [currentEmployee.records]
  );

  const workWeeks = useMemo(
    () => getSplitWorkWeeks(currentEmployee.records),
    [currentEmployee.records]
  );

  const rowToWeekMeta = useMemo(() => {
    const map = new Map();
    workWeeks.forEach((wk, wIdx) => {
      const allSelected = wk.length > 0 && wk.every(({ rec }) => selectedRows.has(rec.id));
      wk.forEach(({ idx }, pos) => {
        map.set(idx, {
          weekNum: wIdx + 1,
          isFirstInWeek: pos === 0,
          allSelected,
        });
      });
    });
    return map;
  }, [workWeeks, selectedRows]);

  const pillCounts = useMemo(() => {
    let present = 0;
    let absent = 0;
    let leave = 0;
    let weekend = 0;
    let late = 0;
    currentEmployee.records.forEach((r) => {
      const st = (r.status || '').toLowerCase();
      if (st.includes('present')) present++;
      else if (st.includes('absent')) absent++;
      else if (st.includes('leave')) leave++;
      else if (st.includes('weekend') || st.includes('weekly')) weekend++;
      else if (st.includes('late')) {
        present++;
        late++;
      }
      if (!st.includes('late') && r.late && /^0*[1-9]/.test(r.late.replace(/:/g, ''))) {
        late++;
      }
    });
    const highOtRows = currentEmployee.records.filter((r) => Number(r.ot || 0) > 2).length;
    const monthlyOver = Math.max(0, Math.round((audit.totalOt - 52) * 100) / 100);
    return {
      all: currentEmployee.records.length,
      present,
      absent,
      leave,
      weekend,
      late,
      noShift: audit.missingShiftIndices.size,
      nightConflict: audit.nightConflictIndices.size,
      fixable: audit.fixableIndices.size,
      highOtLabel: monthlyOver > 0 ? `${highOtRows}d / +${monthlyOver}h` : String(highOtRows),
    };
  }, [currentEmployee.records, audit]);

  const batchAuditSummary = useMemo(() => {
    let totalBatchIssues = 0;
    let totalBatchHighOT = 0;
    const perEmp = employees.map((e) => {
      const empAudit = computeRowAuditState(e.records || []);
      const empIssues = empAudit.fixableIndices.size + empAudit.missingShiftIndices.size;
      const empHighOT = (e.records || []).filter((r) => Number(r.ot || 0) > 2).length;
      totalBatchIssues += empIssues;
      totalBatchHighOT += empHighOT;
      return { empIssues, empHighOT };
    });
    return { totalBatchIssues, totalBatchHighOT, perEmp };
  }, [employees]);

  const filteredWithIndex = useMemo(() => {
    const query = searchQuery.trim().toLowerCase();
    return currentEmployee.records
      .map((rec, idx) => ({ rec, idx }))
      .filter(({ rec, idx }) => {
        const st = (rec.status || '').toLowerCase();
        if (activeFilter !== 'ALL') {
          if (activeFilter === 'Late') {
            const hasLate =
              st.includes('late') || (rec.late && /^0*[1-9]/.test(rec.late.replace(/:/g, '')));
            if (!hasLate) return false;
          } else if (activeFilter === 'Weekend') {
            if (!st.includes('weekend') && !st.includes('weekly')) return false;
          } else if (activeFilter === 'NoShift') {
            if (!audit.missingShiftIndices.has(idx)) return false;
          } else if (activeFilter === 'NightConflict') {
            if (!audit.nightConflictIndices.has(idx)) return false;
          } else if (!st.includes(activeFilter.toLowerCase())) {
            return false;
          }
        }
        if (query) {
          const hay =
            `${rec.date} ${rec.day} ${rec.shift} ${rec.status} ${rec.remark}`.toLowerCase();
          if (!hay.includes(query)) return false;
        }
        return true;
      });
  }, [currentEmployee.records, activeFilter, searchQuery, audit]);

  const totalOtRounded = Math.round(audit.totalOt * 100) / 100;
  const overMonthlyLimit = totalOtRounded > 52;
  const isWorkspaceActive = employees.length > 0;

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 text-slate-900 font-sans antialiased selection:bg-blue-100 selection:text-blue-900">
      {/* Print-specific CSS */}
      <style>{`
        @media print {
          @page { size: A4 portrait; margin: 8mm 9mm; }
          html, body {
            background: #FFFFFF !important;
            color: #000000 !important;
            font-family: Arial, Helvetica, sans-serif !important;
            font-size: 9px !important;
            line-height: 1.25 !important;
          }
          .no-print { display: none !important; }
          .print-only { display: block !important; }
          .factory-print-table {
            width: 100% !important;
            border-collapse: collapse !important;
            table-layout: fixed !important;
          }
          .factory-print-table th, .factory-print-table td {
            border: 0.6pt solid #000000 !important;
            background-color: #FFFFFF !important;
            padding: 2.1px 4px !important;
            font-size: 8.2px !important;
            color: #000000 !important;
            vertical-align: middle !important;
          }
          .factory-print-table th { font-weight: 700 !important; text-align: center !important; }
          .factory-meta-table {
            width: 100% !important;
            border-collapse: collapse !important;
            margin-bottom: 5px !important;
          }
          .factory-meta-table td {
            padding: 1.5px 4px !important;
            font-size: 8.5px !important;
            color: #000000 !important;
            background-color: #FFFFFF !important;
            border: none !important;
            vertical-align: top !important;
          }
        }
      `}</style>

      {/* Toast Stack */}
      <div className="fixed bottom-5 right-5 z-50 flex flex-col gap-2 max-w-sm w-full pointer-events-none no-print">
        {toasts.map((t) => {
          const styles = {
            success: 'bg-slate-900 text-white border-emerald-500/50',
            error: 'bg-rose-950 text-white border-rose-500/50',
            warning: 'bg-amber-950 text-white border-amber-500/50',
            info: 'bg-slate-900 text-white border-slate-700',
          };
          return (
            <div
              key={t.id}
              className={`pointer-events-auto flex items-center justify-between gap-3 px-4 py-3 rounded-xl border shadow-lg text-xs font-medium ${
                styles[t.type] || styles.info
              }`}
            >
              <span>{t.message}</span>
            </div>
          );
        })}
      </div>

      {/* Hidden File Input */}
      <input
        ref={fileInputRef}
        type="file"
        accept="application/pdf,.pdf"
        multiple
        className="hidden"
        onChange={(e) => {
          const files = e.target.files ? Array.from(e.target.files) : [];
          if (files.length) processUploadedPDFBatch(files, appendNextUploadRef.current);
          appendNextUploadRef.current = false;
        }}
      />

      {/* ===================================================================== */}
      {/* STICKY TOP COMMAND HEADER                                             */}
      {/* ===================================================================== */}
      <header className="sticky top-0 z-30 bg-white/95 backdrop-blur-md border-b border-slate-200/90 no-print">
        <div className="max-w-[1520px] mx-auto px-4 sm:px-6 lg:px-8 min-h-[68px] py-2.5 flex flex-wrap items-center justify-between gap-3">
          {/* Left: Back Link + Brand Identity + Active File Controls */}
          <div className="flex items-center gap-3 min-w-0">
            <Link
              to="/"
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 hover:bg-slate-100 transition shrink-0"
              title="Back to Workspace"
            >
              <ArrowLeft className="w-4 h-4" />
              <span className="hidden sm:inline">Back</span>
            </Link>

            <div className="w-10 h-10 rounded-xl bg-slate-900 text-white flex items-center justify-center shadow-xs shrink-0">
              <Layers className="w-5 h-5 text-blue-400" />
            </div>
            <div className="flex items-center gap-2.5 min-w-0">
              <span className="text-lg sm:text-xl font-extrabold tracking-tight text-slate-900 shrink-0">
                AttendFlow <span className="text-blue-600">Pro</span>
              </span>
              <span className="hidden md:inline-flex items-center px-2.5 py-1 rounded-md text-xs font-semibold bg-slate-100 text-slate-600 border border-slate-200/80">
                HR Attendance Automation
              </span>
            </div>

            {isWorkspaceActive && (
              <div className="flex items-center gap-2 ml-1 sm:ml-2 pl-2 sm:pl-3 border-l border-slate-200 min-w-0">
                <div className="hidden xl:flex items-center gap-2 px-3 py-1.5 rounded-lg bg-slate-50 border border-slate-200/90 text-sm font-medium text-slate-700 max-w-[240px]">
                  <FileText className="w-4 h-4 text-blue-600 shrink-0" />
                  <span className="truncate">{sourceFileName || 'Manual_Sheet.pdf'}</span>
                </div>
                <button
                  type="button"
                  onClick={() => triggerFilePicker(false)}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs sm:text-sm font-semibold bg-blue-50 text-blue-700 border border-blue-200/80 hover:bg-blue-100 transition cursor-pointer shrink-0"
                >
                  <Upload className="w-4 h-4" />
                  <span>Upload PDF</span>
                </button>
                <button
                  type="button"
                  onClick={() => resetToBlankState(true)}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs sm:text-sm font-medium text-slate-600 hover:text-rose-600 hover:bg-rose-50 transition cursor-pointer shrink-0"
                  title="Clear all data and return to upload screen"
                >
                  <RotateCcw className="w-4 h-4" />
                  <span className="hidden sm:inline">Reset</span>
                </button>
              </div>
            )}
          </div>

          {/* Right: Empty-State CTA OR Active Export Command Bar */}
          <div className="flex items-center gap-2 shrink-0 ml-auto">
            {!isWorkspaceActive ? (
              <div className="flex items-center gap-2.5">
                <button
                  type="button"
                  onClick={startBlankManualSheet}
                  className="hidden sm:inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg text-sm font-medium text-slate-600 hover:bg-slate-100 transition cursor-pointer"
                >
                  <FilePlus2 className="w-4 h-4 text-slate-400" />
                  <span>Blank Sheet</span>
                </button>
                <button
                  type="button"
                  onClick={() => triggerFilePicker(false)}
                  className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-semibold bg-blue-600 text-white hover:bg-blue-700 transition shadow-xs cursor-pointer"
                >
                  <UploadCloud className="w-4 h-4" />
                  <span>Upload PDF</span>
                </button>
              </div>
            ) : (
              <div className="flex flex-wrap items-center gap-2">
                <div className="inline-flex items-center rounded-lg border border-slate-200 bg-white overflow-hidden">
                  <button
                    type="button"
                    onClick={handleUndo}
                    disabled={undoStack.length === 0}
                    className="p-2 text-slate-600 hover:bg-slate-50 disabled:opacity-35 disabled:pointer-events-none transition cursor-pointer"
                    title="Undo (Ctrl+Z)"
                  >
                    <Undo2 className="w-4 h-4" />
                  </button>
                  <div className="w-px h-5 bg-slate-200" />
                  <button
                    type="button"
                    onClick={handleRedo}
                    disabled={redoStack.length === 0}
                    className="p-2 text-slate-600 hover:bg-slate-50 disabled:opacity-35 disabled:pointer-events-none transition cursor-pointer"
                    title="Redo (Ctrl+Y)"
                  >
                    <Redo2 className="w-4 h-4" />
                  </button>
                  <div className="w-px h-5 bg-slate-200" />
                  <button
                    type="button"
                    onClick={handleRevertToOriginal}
                    disabled={!originalSnapshot || !isEdited}
                    className="p-2 text-slate-600 hover:bg-slate-50 disabled:opacity-35 disabled:pointer-events-none transition cursor-pointer"
                    title="Revert all changes back to original uploaded PDF"
                  >
                    <History className="w-4 h-4" />
                  </button>
                </div>

                <button
                  type="button"
                  onClick={() => setRawModalOpen(true)}
                  className="hidden lg:inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-medium bg-white text-slate-700 border border-slate-200 hover:bg-slate-50 transition cursor-pointer"
                  title="Inspect extracted raw PDF lines"
                >
                  <Terminal className="w-4 h-4 text-slate-500" />
                  <span>Raw Text</span>
                </button>

                <button
                  type="button"
                  onClick={handleExportExcelWorkbook}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold bg-white text-emerald-700 border border-emerald-200 hover:bg-emerald-50 transition cursor-pointer"
                >
                  <Sheet className="w-4 h-4 text-emerald-600" />
                  <span className="hidden sm:inline">Excel</span>
                </button>

                <button
                  type="button"
                  onClick={() => window.print()}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold bg-white text-slate-700 border border-slate-200 hover:bg-slate-50 transition cursor-pointer"
                >
                  <Printer className="w-4 h-4 text-slate-500" />
                  <span className="hidden sm:inline">Print</span>
                </button>

                {employees.length > 1 && (
                  <button
                    type="button"
                    onClick={handleDownloadSingleEmployeePDF}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold bg-white text-blue-700 border border-blue-200 hover:bg-blue-50 transition cursor-pointer"
                  >
                    <FileDown className="w-4 h-4" />
                    <span>This PDF</span>
                  </button>
                )}

                <button
                  type="button"
                  onClick={handleDownloadClassicPDF}
                  className="inline-flex items-center gap-2 px-4 py-2 rounded-lg text-xs sm:text-sm font-semibold bg-blue-600 text-white hover:bg-blue-700 transition shadow-xs cursor-pointer"
                >
                  <Download className="w-4 h-4" />
                  <span>
                    {employees.length > 1
                      ? `Download All (${employees.length} PDFs)`
                      : 'Download PDF'}
                  </span>
                </button>
              </div>
            )}
          </div>
        </div>
      </header>

      {/* ===================================================================== */}
      {/* MAIN CONTENT AREA                                                     */}
      {/* ===================================================================== */}
      <main className="flex-1 max-w-[1520px] w-full mx-auto px-4 sm:px-6 lg:px-8 py-6 sm:py-8">
        {/* 1. BLANK INITIAL STATE: CENTERED UPLOAD HERO CARD */}
        {!isWorkspaceActive ? (
          <section className="py-6 sm:py-12 no-print">
            <div className="max-w-2xl mx-auto">
              <div
                role="button"
                tabIndex={0}
                onClick={() => triggerFilePicker(false)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    triggerFilePicker(false);
                  }
                }}
                onDragOver={(e) => {
                  e.preventDefault();
                  setDragOver(true);
                }}
                onDragLeave={() => setDragOver(false)}
                onDrop={(e) => {
                  e.preventDefault();
                  setDragOver(false);
                  if (e.dataTransfer?.files?.length) {
                    processUploadedPDFBatch(e.dataTransfer.files, false);
                  }
                }}
                className={`relative rounded-2xl border-2 border-dashed transition-all duration-200 p-8 sm:p-12 text-center shadow-lg cursor-pointer group overflow-hidden ${
                  dragOver
                    ? 'border-blue-500 bg-blue-50/40'
                    : 'border-slate-300 bg-white hover:border-blue-500 hover:bg-blue-50/20'
                }`}
              >
                <div className="relative z-10 flex flex-col items-center">
                  <div className="w-16 h-16 rounded-2xl bg-blue-50 text-blue-600 border border-blue-100 flex items-center justify-center mb-5 group-hover:scale-105 group-hover:bg-blue-600 group-hover:text-white transition-all duration-200 shadow-2xs">
                    <FileUp className="w-8 h-8" />
                  </div>

                  <h1 className="text-2xl sm:text-3xl font-extrabold tracking-tight text-slate-900">
                    Drop your Monthly Attendance PDF(s) here, or click to browse
                  </h1>
                  <p className="text-sm sm:text-base text-slate-600 mt-3 max-w-lg leading-relaxed">
                    Supports single or batch multi-PDF uploads—automatically extracts headers,
                    employee metadata, summary metrics, and daily punch logs with smart shift &amp;
                    OT compliance checks.
                  </p>

                  <div className="flex flex-wrap items-center justify-center gap-2.5 mt-6">
                    <span className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-full text-xs sm:text-sm font-medium bg-slate-100 text-slate-700 border border-slate-200/80">
                      <Sparkles className="w-4 h-4 text-blue-600" />
                      Auto-Detect Layout
                    </span>
                    <span className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-full text-xs sm:text-sm font-medium bg-slate-100 text-slate-700 border border-slate-200/80">
                      <Edit3 className="w-4 h-4 text-blue-600" />
                      Inline Editing
                    </span>
                    <span className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-full text-xs sm:text-sm font-medium bg-slate-100 text-slate-700 border border-slate-200/80">
                      <FileCheck className="w-4 h-4 text-emerald-600" />
                      Direct PDF &amp; Excel Export
                    </span>
                  </div>

                  <div className="mt-8 flex flex-col sm:flex-row items-center justify-center gap-3 w-full sm:w-auto">
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        triggerFilePicker(false);
                      }}
                      className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-6 py-3 rounded-xl text-base font-semibold bg-blue-600 text-white hover:bg-blue-700 transition shadow-xs cursor-pointer"
                    >
                      <FolderOpen className="w-5 h-5" />
                      <span>Select Attendance PDF</span>
                    </button>
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        startBlankManualSheet();
                      }}
                      className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-5 py-3 rounded-xl text-base font-medium bg-white text-slate-700 border border-slate-200 hover:bg-slate-50 hover:text-slate-900 transition cursor-pointer"
                    >
                      <FilePlus2 className="w-5 h-5 text-slate-400" />
                      <span>Start Blank Sheet</span>
                    </button>
                  </div>

                  <p className="mt-6 text-xs sm:text-sm text-slate-500 flex items-center gap-1.5">
                    <Lock className="w-3.5 h-3.5 text-slate-400" />
                    100% client-side browser parsing — your PDF files never leave your device.
                  </p>
                </div>

                {isLoading && (
                  <div className="absolute inset-0 bg-white/95 backdrop-blur-xs z-20 flex flex-col items-center justify-center gap-3 p-6">
                    <div className="w-9 h-9 border-[3px] border-blue-600 border-t-transparent rounded-full animate-spin" />
                    <p className="text-sm font-semibold text-slate-900">{loadingText}</p>
                    <p className="text-xs text-slate-500">
                      Grouping coordinates, detecting columns &amp; syncing metrics
                    </p>
                  </div>
                )}
              </div>
            </div>
          </section>
        ) : (
          /* 2. ACTIVE WORKSPACE VIEW */
          <div className="space-y-6 no-print">
            {/* Multi-Employee Switcher Bar */}
            {employees.length > 1 && (
              <section className="bg-white rounded-2xl border border-slate-200 p-4 shadow-xs flex flex-col lg:flex-row lg:items-center justify-between gap-3.5">
                <div className="flex items-center gap-2.5">
                  <span className="inline-flex items-center justify-center w-7 h-7 rounded-lg bg-blue-50 text-blue-600 text-sm font-bold">
                    <Users className="w-4 h-4" />
                  </span>
                  <span className="text-sm font-bold text-slate-800">
                    Loaded Employees ({employees.length}):
                  </span>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <div className="flex flex-wrap items-center gap-2">
                    {employees.map((e, idx) => {
                      const info = batchAuditSummary.perEmp[idx] || { empIssues: 0 };
                      const isSelected = idx === activeEmployeeIdx;
                      return (
                        <button
                          key={idx}
                          type="button"
                          onClick={() => {
                            setActiveEmployeeIdx(idx);
                            setSelectedRows(new Set());
                          }}
                          className={`inline-flex items-center px-3 py-1 rounded-lg text-xs font-semibold transition cursor-pointer ${
                            isSelected
                              ? 'bg-blue-600 text-white shadow-2xs'
                              : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                          }`}
                        >
                          <span>
                            {e.meta.empId || `#${idx + 1}`} — {e.meta.empName || 'Employee'}
                          </span>
                          {info.empIssues > 0 ? (
                            <span
                              className={`ml-1.5 inline-flex items-center px-1.5 py-0.5 rounded-full text-[10px] font-bold ${
                                isSelected
                                  ? 'bg-amber-400 text-slate-950'
                                  : 'bg-amber-100 text-amber-800'
                              }`}
                            >
                              {info.empIssues}
                            </span>
                          ) : (
                            <span
                              className={`ml-1.5 inline-flex items-center text-[10px] ${
                                isSelected ? 'text-emerald-200' : 'text-emerald-600'
                              }`}
                            >
                              ✓
                            </span>
                          )}
                        </button>
                      );
                    })}
                  </div>

                  <div className="hidden sm:block h-5 w-px bg-slate-200 mx-1" />

                  <button
                    type="button"
                    onClick={handleFixAllEmployeesBatch}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-bold bg-slate-900 text-white hover:bg-slate-800 transition shadow-2xs cursor-pointer"
                  >
                    <Sparkles className="w-4 h-4 text-amber-400" />
                    <span>Fix All Employees ({batchAuditSummary.totalBatchIssues})</span>
                  </button>

                  <button
                    type="button"
                    onClick={handleCapOvertimeAllEmployeesBatch}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold bg-rose-50 text-rose-700 border border-rose-200 hover:bg-rose-100 transition cursor-pointer"
                  >
                    <ShieldAlert className="w-4 h-4" />
                    <span>Cap OT ≤ 2h/52h All ({batchAuditSummary.totalBatchHighOT})</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => triggerFilePicker(true)}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold bg-blue-50 text-blue-700 border border-blue-200 hover:bg-blue-100 transition cursor-pointer"
                  >
                    <Plus className="w-4 h-4" />
                    <span>Add More PDFs</span>
                  </button>
                </div>
              </section>
            )}

            {/* DOCUMENT & EMPLOYEE HEADER CARD */}
            <section className="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
              <div className="px-5 sm:px-6 py-5 border-b border-slate-200 bg-slate-50/70 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
                <div className="space-y-1.5 flex-1 min-w-0">
                  <div className="flex items-center gap-2">
                    <span className="text-xs font-bold uppercase tracking-wider text-slate-500">
                      Organization &amp; Location
                    </span>
                    {isEdited && (
                      <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-xs font-semibold bg-amber-50 text-amber-700 border border-amber-200">
                        Edited
                      </span>
                    )}
                  </div>
                  <input
                    type="text"
                    placeholder="Organization / Company Name"
                    value={currentEmployee.meta.company}
                    onChange={(e) => handleMetaChange('company', e.target.value)}
                    className="w-full text-xl sm:text-2xl font-extrabold tracking-tight text-slate-900 bg-transparent hover:bg-slate-100 focus:bg-white rounded-lg px-2 py-1 -ml-2 focus:outline-none focus:ring-2 focus:ring-blue-500/25"
                  />
                  <input
                    type="text"
                    placeholder="Company Address / Factory Location"
                    value={currentEmployee.meta.address}
                    onChange={(e) => handleMetaChange('address', e.target.value)}
                    className="w-full text-sm sm:text-base text-slate-600 bg-transparent hover:bg-slate-100 focus:bg-white rounded-lg px-2 py-1 -ml-2 focus:outline-none focus:ring-2 focus:ring-blue-500/25"
                  />
                </div>

                <div className="flex flex-col sm:flex-row lg:flex-col items-start sm:items-center lg:items-end justify-between gap-2 shrink-0 bg-white border border-slate-200/90 rounded-xl px-4 py-3 w-full lg:w-auto">
                  <input
                    type="text"
                    placeholder="Report Title"
                    value={currentEmployee.meta.reportTitle}
                    onChange={(e) => handleMetaChange('reportTitle', e.target.value)}
                    className="text-xs sm:text-sm font-bold uppercase tracking-wider text-blue-600 lg:text-right bg-transparent hover:bg-slate-100 focus:bg-white rounded px-2 py-0.5 w-full sm:w-auto focus:outline-none focus:ring-2 focus:ring-blue-500/25"
                  />
                  <div className="flex items-center gap-2">
                    <Calendar className="w-4 h-4 text-slate-400" />
                    <input
                      type="text"
                      placeholder="Month - Year"
                      value={currentEmployee.meta.period}
                      onChange={(e) => handleMetaChange('period', e.target.value)}
                      className="text-base sm:text-lg font-extrabold text-slate-900 w-44 lg:text-right bg-transparent hover:bg-slate-100 focus:bg-white rounded px-2 py-0.5 focus:outline-none focus:ring-2 focus:ring-blue-500/25"
                    />
                  </div>
                </div>
              </div>

              <div className="p-5 sm:p-6">
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-x-6 gap-y-4">
                  <div className="sm:col-span-2">
                    <label className="block text-xs font-semibold text-slate-500 px-2 mb-0.5">
                      Employee Name
                    </label>
                    <input
                      type="text"
                      placeholder="—"
                      value={currentEmployee.meta.empName}
                      onChange={(e) => handleMetaChange('empName', e.target.value)}
                      className="w-full text-base sm:text-lg font-bold text-slate-900 bg-transparent hover:bg-slate-100 focus:bg-white rounded-lg px-2 py-1.5 border border-slate-200/70 focus:outline-none focus:ring-2 focus:ring-blue-500/25"
                    />
                  </div>

                  {[
                    { key: 'empId', label: 'Employee ID', mono: true },
                    { key: 'empCard', label: 'Card No', mono: true },
                    { key: 'empType', label: 'Emp Type' },
                    { key: 'designation', label: 'Designation' },
                    { key: 'department', label: 'Department' },
                    { key: 'section', label: 'Section' },
                    { key: 'line', label: 'Line' },
                    { key: 'joiningDate', label: 'Joining Date', mono: true },
                    { key: 'lastDay', label: 'Last Day', mono: true },
                    { key: 'genHd', label: 'Gen_HD', mono: true },
                  ].map((f) => (
                    <div key={f.key}>
                      <label className="block text-xs font-semibold text-slate-500 px-2 mb-0.5">
                        {f.label}
                      </label>
                      <input
                        type="text"
                        placeholder="—"
                        value={currentEmployee.meta[f.key]}
                        onChange={(e) => handleMetaChange(f.key, e.target.value)}
                        className={`w-full text-sm sm:text-base font-semibold text-slate-800 bg-transparent hover:bg-slate-100 focus:bg-white rounded-lg px-2 py-1.5 border border-slate-200/70 focus:outline-none focus:ring-2 focus:ring-blue-500/25 ${
                          f.mono ? 'font-mono tabular-nums font-bold' : ''
                        }`}
                      />
                    </div>
                  ))}
                </div>
              </div>
            </section>

            {/* REAL-TIME KPI SUMMARY STRIP */}
            <section className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2.5">
                  <h2 className="text-sm font-bold uppercase tracking-wider text-slate-600">
                    Summary Metrics
                  </h2>
                  <span className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-xs font-semibold bg-blue-50 text-blue-700 border border-blue-200/80">
                    <span
                      className={`w-2 h-2 rounded-full ${
                        autoSyncKPIs ? 'bg-blue-600' : 'bg-amber-500'
                      }`}
                    />
                    {autoSyncKPIs ? 'Live Auto-Sync' : 'Manual Override'}
                  </span>
                </div>

                <label className="inline-flex items-center gap-2.5 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={autoSyncKPIs}
                    onChange={(e) => handleAutoSyncToggle(e.target.checked)}
                    className="sr-only peer"
                  />
                  <div className="w-9 h-5 bg-slate-200 rounded-full peer peer-checked:bg-blue-600 relative transition-colors after:content-[''] after:absolute after:top-[2px] after:left-[2px] after:bg-white after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:after:translate-x-4" />
                  <span className="text-sm font-semibold text-slate-700">Auto-Sync KPIs</span>
                </label>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 xl:grid-cols-8 gap-3.5">
                {/* 1. Working */}
                <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-xs">
                  <div className="flex items-center justify-between text-slate-600 mb-1.5">
                    <span className="text-xs font-bold uppercase tracking-wide">Working</span>
                    <CalendarDays className="w-4 h-4 text-slate-400" />
                  </div>
                  <input
                    type="number"
                    value={currentEmployee.kpis.working}
                    onChange={(e) => handleManualKpiEdit('working', e.target.value)}
                    className="w-full font-mono tabular-nums text-2xl font-extrabold text-slate-900 bg-transparent hover:bg-slate-100 focus:bg-white rounded px-1 -ml-1 focus:outline-none"
                  />
                </div>

                {/* 2. Present */}
                <div className="bg-white rounded-xl border border-emerald-200/90 p-4 shadow-xs relative overflow-hidden">
                  <div className="absolute inset-x-0 top-0 h-1 bg-emerald-500" />
                  <div className="flex items-center justify-between text-emerald-700 mb-1.5">
                    <span className="text-xs font-bold uppercase tracking-wide">Present</span>
                    <CheckCircle2 className="w-4 h-4 text-emerald-600" />
                  </div>
                  <input
                    type="number"
                    value={currentEmployee.kpis.present}
                    onChange={(e) => handleManualKpiEdit('present', e.target.value)}
                    className="w-full font-mono tabular-nums text-2xl font-extrabold text-emerald-700 bg-transparent hover:bg-slate-100 focus:bg-white rounded px-1 -ml-1 focus:outline-none"
                  />
                </div>

                {/* 3. Absent */}
                <div className="bg-white rounded-xl border border-rose-200/90 p-4 shadow-xs relative overflow-hidden">
                  <div className="absolute inset-x-0 top-0 h-1 bg-rose-500" />
                  <div className="flex items-center justify-between text-rose-700 mb-1.5">
                    <span className="text-xs font-bold uppercase tracking-wide">Absent</span>
                    <XCircle className="w-4 h-4 text-rose-600" />
                  </div>
                  <input
                    type="number"
                    value={currentEmployee.kpis.absent}
                    onChange={(e) => handleManualKpiEdit('absent', e.target.value)}
                    className="w-full font-mono tabular-nums text-2xl font-extrabold text-rose-700 bg-transparent hover:bg-slate-100 focus:bg-white rounded px-1 -ml-1 focus:outline-none"
                  />
                </div>

                {/* 4. Leave */}
                <div className="bg-white rounded-xl border border-amber-200/90 p-4 shadow-xs relative overflow-hidden">
                  <div className="absolute inset-x-0 top-0 h-1 bg-amber-500" />
                  <div className="flex items-center justify-between text-amber-700 mb-1.5">
                    <span className="text-xs font-bold uppercase tracking-wide">Leave</span>
                    <Briefcase className="w-4 h-4 text-amber-600" />
                  </div>
                  <input
                    type="number"
                    value={currentEmployee.kpis.leave}
                    onChange={(e) => handleManualKpiEdit('leave', e.target.value)}
                    className="w-full font-mono tabular-nums text-2xl font-extrabold text-amber-700 bg-transparent hover:bg-slate-100 focus:bg-white rounded px-1 -ml-1 focus:outline-none"
                  />
                </div>

                {/* 5. Weekly Off */}
                <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-xs relative overflow-hidden">
                  <div className="absolute inset-x-0 top-0 h-1 bg-slate-400" />
                  <div className="flex items-center justify-between text-slate-600 mb-1.5">
                    <span className="text-xs font-bold uppercase tracking-wide">Weekly Off</span>
                    <Coffee className="w-4 h-4 text-slate-400" />
                  </div>
                  <input
                    type="number"
                    value={currentEmployee.kpis.weekend}
                    onChange={(e) => handleManualKpiEdit('weekend', e.target.value)}
                    className="w-full font-mono tabular-nums text-2xl font-extrabold text-slate-700 bg-transparent hover:bg-slate-100 focus:bg-white rounded px-1 -ml-1 focus:outline-none"
                  />
                </div>

                {/* 6. Holiday */}
                <div className="bg-white rounded-xl border border-sky-200/90 p-4 shadow-xs relative overflow-hidden">
                  <div className="absolute inset-x-0 top-0 h-1 bg-sky-500" />
                  <div className="flex items-center justify-between text-sky-700 mb-1.5">
                    <span className="text-xs font-bold uppercase tracking-wide">Holiday</span>
                    <Sun className="w-4 h-4 text-sky-600" />
                  </div>
                  <input
                    type="number"
                    value={currentEmployee.kpis.holiday}
                    onChange={(e) => handleManualKpiEdit('holiday', e.target.value)}
                    className="w-full font-mono tabular-nums text-2xl font-extrabold text-sky-700 bg-transparent hover:bg-slate-100 focus:bg-white rounded px-1 -ml-1 focus:outline-none"
                  />
                </div>

                {/* 7. Late Days */}
                <div className="bg-white rounded-xl border border-orange-200/90 p-4 shadow-xs relative overflow-hidden">
                  <div className="absolute inset-x-0 top-0 h-1 bg-orange-500" />
                  <div className="flex items-center justify-between text-orange-700 mb-1.5">
                    <span className="text-xs font-bold uppercase tracking-wide">Late Days</span>
                    <ClockAlert className="w-4 h-4 text-orange-600" />
                  </div>
                  <input
                    type="number"
                    value={currentEmployee.kpis.late}
                    onChange={(e) => handleManualKpiEdit('late', e.target.value)}
                    className="w-full font-mono tabular-nums text-2xl font-extrabold text-orange-700 bg-transparent hover:bg-slate-100 focus:bg-white rounded px-1 -ml-1 focus:outline-none"
                  />
                </div>

                {/* 8. Total OT Hours */}
                <div
                  className={`rounded-xl border p-4 shadow-xs relative overflow-hidden transition-all ${
                    overMonthlyLimit
                      ? 'border-red-400 bg-red-50/60 ring-2 ring-red-200'
                      : 'border-indigo-200/90 bg-white'
                  }`}
                >
                  <div
                    className={`absolute inset-x-0 top-0 h-1 transition-colors ${
                      overMonthlyLimit ? 'bg-red-600' : 'bg-indigo-600'
                    }`}
                  />
                  <div
                    className={`flex items-center justify-between mb-1.5 ${
                      overMonthlyLimit ? 'text-red-700' : 'text-indigo-700'
                    }`}
                  >
                    <span className="text-xs font-bold uppercase tracking-wide flex items-center gap-1">
                      <span>Total OT</span>
                      {overMonthlyLimit && (
                        <span className="px-1.5 py-0.5 rounded text-[10px] font-extrabold bg-red-600 text-white tracking-normal">
                          &gt;52h
                        </span>
                      )}
                    </span>
                    <Zap
                      className={`w-4 h-4 ${
                        overMonthlyLimit ? 'text-red-600' : 'text-indigo-600'
                      }`}
                    />
                  </div>
                  <input
                    type="number"
                    step="0.5"
                    value={Number(currentEmployee.kpis.ot || 0).toFixed(2)}
                    onChange={(e) => handleManualKpiEdit('ot', e.target.value)}
                    className={`w-full font-mono tabular-nums text-2xl font-extrabold bg-transparent hover:bg-slate-100 focus:bg-white rounded px-1 -ml-1 focus:outline-none ${
                      overMonthlyLimit ? 'text-red-700' : 'text-indigo-700'
                    }`}
                  />
                </div>
              </div>
            </section>

            {/* INTERACTIVE ATTENDANCE LEDGER TABLE CARD */}
            <section className="bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
              <div className="p-4 sm:p-6 border-b border-slate-200 space-y-4">
                <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
                  <div className="flex flex-wrap items-center justify-between sm:justify-start gap-3">
                    <h2 className="text-lg sm:text-xl font-extrabold text-slate-900">
                      Attendance Ledger
                    </h2>
                    <div className="relative flex-1 sm:flex-initial min-w-[220px] sm:w-64">
                      <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                      <input
                        type="text"
                        placeholder="Search date, day, shift..."
                        value={searchQuery}
                        onChange={(e) => setSearchQuery(e.target.value)}
                        className="w-full pl-9 pr-3.5 py-2 rounded-xl text-sm border border-slate-200 bg-slate-50 focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-500 transition"
                      />
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={handleFixAllAttendanceIssues}
                      className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-bold bg-slate-900 text-white hover:bg-slate-800 transition shadow-2xs cursor-pointer shrink-0"
                    >
                      <Wand2 className="w-4 h-4 text-amber-400" />
                      <span>Fix All Issues ({pillCounts.fixable})</span>
                    </button>

                    <button
                      type="button"
                      onClick={handleCapOvertimeAtTwoHours}
                      className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold bg-rose-50 text-rose-700 border border-rose-200/90 hover:bg-rose-100 transition cursor-pointer shrink-0"
                    >
                      <ShieldAlert className="w-4 h-4" />
                      <span>Cap OT ≤ 2h/52h ({pillCounts.highOtLabel})</span>
                    </button>

                    <button
                      type="button"
                      onClick={() => handleAutoCalculateOT(false)}
                      className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs sm:text-sm font-semibold bg-indigo-50 text-indigo-700 border border-indigo-200/90 hover:bg-indigo-100 transition cursor-pointer shrink-0"
                    >
                      <Calculator className="w-4 h-4" />
                      <span>Calc OT</span>
                    </button>

                    <button
                      type="button"
                      onClick={() => handleAutoFillMissingShiftTimes(false)}
                      className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs sm:text-sm font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200/90 hover:bg-emerald-100 transition cursor-pointer shrink-0"
                    >
                      <Clock className="w-4 h-4" />
                      <span>Auto-Fill Times</span>
                    </button>

                    <button
                      type="button"
                      onClick={handleSetAllFridaysWeekend}
                      className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs sm:text-sm font-semibold bg-amber-50 text-amber-800 border border-amber-200/90 hover:bg-amber-100 transition cursor-pointer shrink-0"
                    >
                      <CalendarOff className="w-4 h-4" />
                      <span>Friday → Weekend</span>
                    </button>

                    <div className="inline-flex items-center gap-1.5 bg-sky-50/90 border border-sky-200 rounded-xl px-3 py-2 shrink-0">
                      <CalendarRange className="w-4 h-4 text-sky-600" />
                      <select
                        value=""
                        onChange={(e) => handleSelectFullWeekExceptFriday(e.target.value)}
                        className="text-xs sm:text-sm font-semibold text-sky-900 bg-transparent focus:outline-none cursor-pointer"
                      >
                        <option value="">Select Week (Until Fri)…</option>
                        {workWeeks.map((wk, i) => {
                          const fmt = (d) => {
                            const m = String(d || '').match(/^(\d{1,2}[\/\-]\d{1,2})/);
                            return m ? m[1] : d || '—';
                          };
                          const first = fmt(wk[0]?.rec?.date);
                          const last = fmt(wk[wk.length - 1]?.rec?.date);
                          return (
                            <option key={i} value={i + 1}>
                              Week {i + 1}: {first === last ? first : `${first} – ${last}`} (
                              {wk.length}d)
                            </option>
                          );
                        })}
                      </select>
                    </div>

                    <div className="inline-flex items-center gap-1.5 bg-slate-50 border border-slate-200 rounded-xl px-3 py-2 shrink-0">
                      <Layers className="w-4 h-4 text-slate-500" />
                      <select
                        value=""
                        onChange={(e) => handleApplyShiftFromToolbar(e.target.value)}
                        className="text-xs sm:text-sm font-semibold text-slate-700 bg-transparent focus:outline-none cursor-pointer"
                      >
                        <option value="">Set Shift…</option>
                        <option value="MO-8">MO-8 (8:00 AM – 5:00 PM)</option>
                        <option value="NI-8">NI-8 (8:00 PM – 4:00 AM)</option>
                        <option value="NI-10">NI-10 (10:00 PM – 6:00 AM)</option>
                        <option value="MO-6">MO-6 (6:00 AM – 2:00 PM)</option>
                        <option value="AF-2">AF-2 (2:00 PM – 10:00 PM)</option>
                      </select>
                    </div>

                    <button
                      type="button"
                      onClick={handleAddLedgerRow}
                      className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold bg-blue-600 text-white hover:bg-blue-700 transition shadow-2xs cursor-pointer shrink-0"
                    >
                      <Plus className="w-4 h-4" />
                      <span>Add Row</span>
                    </button>
                  </div>
                </div>

                {/* Quick Filter Pills */}
                <div className="flex flex-wrap items-center gap-2 pt-1">
                  {[
                    { key: 'ALL', label: `All (${pillCounts.all})`, base: 'bg-slate-100 text-slate-700 hover:bg-slate-200' },
                    { key: 'Present', label: `Present (${pillCounts.present})`, base: 'bg-slate-100 text-slate-700 hover:bg-emerald-50 hover:text-emerald-700' },
                    { key: 'Absent', label: `Absent (${pillCounts.absent})`, base: 'bg-slate-100 text-slate-700 hover:bg-rose-50 hover:text-rose-700' },
                    { key: 'Leave', label: `Leave (${pillCounts.leave})`, base: 'bg-slate-100 text-slate-700 hover:bg-amber-50 hover:text-amber-700' },
                    { key: 'Weekend', label: `Weekend (${pillCounts.weekend})`, base: 'bg-slate-100 text-slate-700 hover:bg-slate-200' },
                    { key: 'Late', label: `Late (${pillCounts.late})`, base: 'bg-slate-100 text-slate-700 hover:bg-orange-50 hover:text-orange-700' },
                    { key: 'NoShift', label: `No Shift (${pillCounts.noShift})`, base: 'bg-yellow-100/80 text-yellow-900 hover:bg-yellow-200/80' },
                    { key: 'NightConflict', label: `Night Conflict (${pillCounts.nightConflict})`, base: 'bg-fuchsia-100/80 text-fuchsia-900 hover:bg-fuchsia-200/80' },
                  ].map((pill) => (
                    <button
                      key={pill.key}
                      type="button"
                      onClick={() => setActiveFilter(pill.key)}
                      className={`px-3 py-1.5 rounded-lg text-xs sm:text-sm transition cursor-pointer ${
                        activeFilter === pill.key
                          ? 'font-semibold bg-slate-900 text-white'
                          : `font-medium ${pill.base}`
                      }`}
                    >
                      {pill.label}
                    </button>
                  ))}
                </div>
              </div>

              {/* Contextual Floating Bulk Action Bar */}
              {selectedRows.size > 0 && (
                <div className="fixed bottom-5 left-1/2 -translate-x-1/2 z-40 w-[95vw] max-w-4xl bg-slate-900/95 backdrop-blur-md text-white border border-slate-700/90 rounded-2xl px-4 sm:px-5 py-3 shadow-2xl flex flex-wrap items-center justify-between gap-2.5">
                  <div className="flex items-center gap-2">
                    <span className="inline-flex items-center justify-center px-2.5 py-0.5 rounded-lg text-sm font-extrabold bg-blue-500 text-white tabular-nums">
                      {selectedRows.size}
                    </span>
                    <span className="text-xs sm:text-sm font-semibold text-slate-100">selected</span>
                    <button
                      type="button"
                      onClick={() => setSelectedRows(new Set())}
                      className="ml-1 px-2 py-1 rounded-lg text-xs font-medium text-slate-300 hover:text-white hover:bg-slate-800 transition cursor-pointer"
                    >
                      Clear
                    </button>
                  </div>
                  <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
                    <span className="text-xs text-slate-400 font-semibold hidden md:inline">
                      Status:
                    </span>
                    <button
                      type="button"
                      onClick={() => handleBulkSetStatus('Present')}
                      className="px-2.5 py-1.5 rounded-lg text-xs font-semibold bg-emerald-600 text-white hover:bg-emerald-500 transition cursor-pointer"
                    >
                      Present
                    </button>
                    <button
                      type="button"
                      onClick={() => handleBulkSetStatus('Absent')}
                      className="px-2.5 py-1.5 rounded-lg text-xs font-semibold bg-rose-600 text-white hover:bg-rose-500 transition cursor-pointer"
                    >
                      Absent
                    </button>
                    <button
                      type="button"
                      onClick={() => handleBulkSetStatus('Weekend')}
                      className="px-2.5 py-1.5 rounded-lg text-xs font-semibold bg-slate-700 text-white hover:bg-slate-600 transition cursor-pointer"
                    >
                      Weekend
                    </button>
                    <button
                      type="button"
                      onClick={() => handleBulkSetStatus('Holiday')}
                      className="px-2.5 py-1.5 rounded-lg text-xs font-semibold bg-sky-600 text-white hover:bg-sky-500 transition cursor-pointer"
                    >
                      Holiday
                    </button>
                    <button
                      type="button"
                      onClick={() => handleBulkSetStatus('Leave (SL)')}
                      className="px-2.5 py-1.5 rounded-lg text-xs font-semibold bg-amber-600 text-white hover:bg-amber-500 transition cursor-pointer"
                    >
                      Leave (SL)
                    </button>
                    <button
                      type="button"
                      onClick={() => handleBulkSetStatus('Leave (CL)')}
                      className="px-2.5 py-1.5 rounded-lg text-xs font-semibold bg-amber-700 text-white hover:bg-amber-600 transition cursor-pointer"
                    >
                      Leave (CL)
                    </button>
                    <div className="h-5 w-px bg-slate-700 mx-0.5" />
                    <select
                      value=""
                      onChange={(e) => {
                        if (e.target.value) handleApplyShiftFromToolbar(e.target.value);
                      }}
                      className="px-2.5 py-1.5 rounded-lg text-xs font-semibold bg-slate-800 text-white border border-slate-600 hover:border-blue-400 cursor-pointer focus:outline-none"
                    >
                      <option value="">Set Shift…</option>
                      <option value="MO-8">MO-8 (8AM–5PM)</option>
                      <option value="NI-8">NI-8 (8PM–4AM)</option>
                      <option value="NI-10">NI-10 (10PM–6AM)</option>
                      <option value="MO-6">MO-6 (6AM–2PM)</option>
                      <option value="AF-2">AF-2 (2PM–10PM)</option>
                      <option value="MO-07">MO-07 (7AM–4PM)</option>
                    </select>
                    <button
                      type="button"
                      onClick={() => handleAutoCalculateOT(true)}
                      className="px-2.5 py-1.5 rounded-lg text-xs font-semibold bg-indigo-600 text-white hover:bg-indigo-500 transition cursor-pointer"
                    >
                      Calc OT
                    </button>
                    <button
                      type="button"
                      onClick={handleBulkDeleteSelected}
                      className="px-2.5 py-1.5 rounded-lg text-xs font-semibold bg-rose-950/80 text-rose-300 border border-rose-700/70 hover:bg-rose-900 hover:text-white transition cursor-pointer"
                    >
                      Delete
                    </button>
                  </div>
                </div>
              )}

              {/* Data Table */}
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 text-xs font-bold uppercase tracking-wider text-slate-600">
                      <th className="py-3.5 pl-4 pr-2 w-10">
                        <input
                          type="checkbox"
                          checked={
                            currentEmployee.records.length > 0 &&
                            selectedRows.size === currentEmployee.records.length
                          }
                          onChange={(e) => {
                            if (e.target.checked) {
                              setSelectedRows(new Set(currentEmployee.records.map((r) => r.id)));
                            } else {
                              setSelectedRows(new Set());
                            }
                          }}
                          className="w-4 h-4 rounded border-slate-300 text-blue-600 focus:ring-blue-500 cursor-pointer"
                        />
                      </th>
                      <th className="py-3.5 px-3 w-12">SL</th>
                      <th className="py-3.5 px-3 min-w-[125px]">Date</th>
                      <th className="py-3.5 px-3 min-w-[115px]">Day</th>
                      <th className="py-3.5 px-3 min-w-[100px]">Shift</th>
                      <th className="py-3.5 px-3 min-w-[125px]">In Time</th>
                      <th className="py-3.5 px-3 min-w-[125px]">Out Time</th>
                      <th className="py-3.5 px-3 min-w-[85px]">Late</th>
                      <th className="py-3.5 px-3 min-w-[90px]">OT (hrs)</th>
                      <th className="py-3.5 px-3 min-w-[165px]">Status</th>
                      <th className="py-3.5 px-3 min-w-[160px]">Remark</th>
                      <th className="py-3.5 pl-2 pr-4 w-24 text-right">Actions</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm sm:text-[15px]">
                    {filteredWithIndex.length === 0 ? (
                      <tr>
                        <td colSpan={12} className="py-12 text-center text-slate-400">
                          <p className="text-sm font-medium text-slate-500">
                            No attendance rows match your current filter.
                          </p>
                          <button
                            type="button"
                            onClick={() => {
                              setActiveFilter('ALL');
                              setSearchQuery('');
                            }}
                            className="mt-2 text-xs font-semibold text-blue-600 hover:underline cursor-pointer"
                          >
                            Reset filters
                          </button>
                        </td>
                      </tr>
                    ) : (
                      filteredWithIndex.map(({ rec, idx }, visPos) => {
                        const isSelected = selectedRows.has(rec.id);
                        const stLower = (rec.status || '').toLowerCase();
                        const isWeekend =
                          stLower.includes('weekend') || stLower.includes('weekly');
                        const isOffRow = isOffOrNonWorkingRow(rec);
                        const isNightConflict = audit.nightConflictIndices.has(idx);
                        const isMissingShift = audit.missingShiftIndices.has(idx);

                        const shiftKey = String(rec.shift || '').trim().toUpperCase();
                        const sched = SHIFT_SCHEDULE_MINUTES[shiftKey];
                        const inMins = parseTimeToMinutes(rec.inTime);
                        const outMins = parseTimeToMinutes(rec.outTime);
                        const duplicatePunch =
                          !isOffRow &&
                          inMins !== null &&
                          outMins !== null &&
                          Math.abs(inMins - outMins) < 5;

                        let inOutOfRange = false;
                        let outOutOfRange = false;
                        let outOver15Mins = false;
                        if (!isOffRow && sched && inMins !== null && outMins !== null && !duplicatePunch) {
                          if (sched.overnight) {
                            const normIn = inMins < 720 ? inMins + 1440 : inMins;
                            const normOut = outMins < 720 ? outMins + 1440 : outMins;
                            if (normIn < sched.start - 180 || normIn > sched.start + 360)
                              inOutOfRange = true;
                            if (normOut <= normIn) outOutOfRange = true;
                          } else {
                            if (inMins < sched.start - 180 || inMins > sched.start + 360)
                              inOutOfRange = true;
                            if (outMins <= inMins) outOutOfRange = true;
                          }
                          if (!outOutOfRange) {
                            const outSecsTotal = parseTimeToSeconds(rec.outTime);
                            const normOutSecs =
                              sched.overnight && outSecsTotal < 43200
                                ? outSecsTotal + 86400
                                : outSecsTotal;
                            const otForAllowance = Math.max(
                              0,
                              Math.min(2, Math.round(Number(rec.ot || 0)))
                            );
                            const scheduledEndWithOtSecs =
                              (sched.end + otForAllowance * 60) * 60;
                            if (normOutSecs - scheduledEndWithOtSecs > 900) {
                              outOver15Mins = true;
                            }
                          }
                        }

                        const hasInTimeIssue =
                          !isOffRow && (inMins === null || duplicatePunch || inOutOfRange);
                        const hasOutTimeIssue =
                          !isOffRow &&
                          (outMins === null || duplicatePunch || outOutOfRange || outOver15Mins);
                        const rowOtVal = Number(rec.ot || 0);
                        const expectedOtVal =
                          !isOffRow && sched && inMins !== null && outMins !== null && !duplicatePunch
                            ? computeExpectedOtFromOutTime(shiftKey, outMins)
                            : rowOtVal;
                        const isMonthlyExcessOt =
                          !isOffRow && audit.monthlyExcessOtIndices.has(idx);
                        const hasOtIssue =
                          !isOffRow &&
                          (rowOtVal > 2 ||
                            expectedOtVal > 2 ||
                            Math.round(rowOtVal) !== Math.round(expectedOtVal) ||
                            isMonthlyExcessOt);

                        const shiftCellClass = isNightConflict
                          ? 'bg-fuchsia-100/95 border border-fuchsia-400 text-fuchsia-950 font-bold shadow-2xs ring-1 ring-fuchsia-300/60'
                          : isMissingShift
                          ? 'bg-amber-100/95 border border-amber-400 text-amber-950 font-bold shadow-2xs ring-1 ring-amber-300/60'
                          : 'bg-transparent text-slate-800';

                        const inTimeCellClass = hasInTimeIssue
                          ? 'bg-rose-100/95 border border-rose-400 text-rose-950 font-bold shadow-2xs ring-1 ring-rose-300/60'
                          : 'bg-transparent text-slate-800';

                        const outTimeCellClass = hasOutTimeIssue
                          ? 'bg-rose-100/95 border border-rose-400 text-rose-950 font-bold shadow-2xs ring-1 ring-rose-300/60'
                          : 'bg-transparent text-slate-800';

                        const otCellClass = hasOtIssue
                          ? 'bg-red-100/95 border border-red-400 text-red-950 font-extrabold shadow-2xs ring-1 ring-red-300/60'
                          : 'bg-transparent text-slate-900';

                        const hasAnyIssue =
                          isNightConflict ||
                          isMissingShift ||
                          hasInTimeIssue ||
                          hasOutTimeIssue ||
                          hasOtIssue;
                        const wkMeta = rowToWeekMeta.get(idx);

                        const rowBg = isSelected
                          ? 'bg-blue-50/75 border-l-4 border-l-blue-600'
                          : isNightConflict
                          ? 'bg-fuchsia-50/45 hover:bg-fuchsia-50/80 border-l-4 border-l-fuchsia-500'
                          : isMissingShift
                          ? 'bg-amber-50/45 hover:bg-amber-50/80 border-l-4 border-l-amber-500'
                          : hasAnyIssue
                          ? 'bg-rose-50/40 hover:bg-rose-50/75 border-l-4 border-l-rose-500'
                          : isWeekend
                          ? 'bg-slate-50/85 hover:bg-slate-100/70'
                          : 'hover:bg-slate-50/90';

                        return (
                          <tr
                            key={rec.id}
                            className={`${rowBg} ${
                              wkMeta?.isFirstInWeek && idx > 0
                                ? 'border-t-2 border-t-slate-300/90'
                                : ''
                            } transition-colors group`}
                          >
                            <td className="py-2.5 pl-4 pr-2">
                              <input
                                type="checkbox"
                                checked={isSelected}
                                onChange={(e) => {
                                  const checked = e.target.checked;
                                  setSelectedRows((prev) => {
                                    const next = new Set(prev);
                                    if (checked) next.add(rec.id);
                                    else next.delete(rec.id);
                                    return next;
                                  });
                                }}
                                className="w-4 h-4 rounded border-slate-300 text-blue-600 focus:ring-blue-500 cursor-pointer"
                              />
                            </td>
                            <td className="py-2.5 px-3 font-mono tabular-nums text-sm font-medium text-slate-600">
                              <div className="flex items-center gap-1.5">
                                <span>{idx + 1}</span>
                                {wkMeta?.isFirstInWeek && (
                                  <button
                                    type="button"
                                    onClick={() =>
                                      handleToggleWeekSelectionByNumber(wkMeta.weekNum)
                                    }
                                    className={`px-1.5 py-0.5 rounded text-[10px] font-extrabold transition cursor-pointer ${
                                      wkMeta.allSelected
                                        ? 'bg-sky-600 text-white shadow-2xs ring-2 ring-sky-300'
                                        : 'bg-sky-100 text-sky-800 border border-sky-200/80 hover:bg-sky-200'
                                    }`}
                                  >
                                    W{wkMeta.weekNum}
                                  </button>
                                )}
                              </div>
                            </td>
                            <td className="py-2 px-2">
                              <input
                                type="text"
                                value={rec.date}
                                data-vis-row={visPos}
                                data-col={0}
                                onKeyDown={(e) => handleCellKeyNavigation(e, visPos, 0)}
                                onChange={(e) => handleRowFieldChange(idx, 'date', e.target.value)}
                                className="w-full font-mono tabular-nums text-sm font-medium text-slate-900 bg-transparent hover:bg-slate-100 focus:bg-white rounded-lg px-2 py-1.5 focus:outline-none"
                              />
                            </td>
                            <td className="py-2 px-2">
                              <input
                                type="text"
                                value={rec.day}
                                data-vis-row={visPos}
                                data-col={1}
                                onKeyDown={(e) => handleCellKeyNavigation(e, visPos, 1)}
                                onChange={(e) => handleRowFieldChange(idx, 'day', e.target.value)}
                                className="w-full text-sm font-medium text-slate-700 bg-transparent hover:bg-slate-100 focus:bg-white rounded-lg px-2 py-1.5 focus:outline-none"
                              />
                            </td>
                            <td className="py-2 px-2">
                              <input
                                type="text"
                                value={rec.shift}
                                placeholder="—"
                                data-vis-row={visPos}
                                data-col={2}
                                onKeyDown={(e) => handleCellKeyNavigation(e, visPos, 2)}
                                onChange={(e) => handleRowFieldChange(idx, 'shift', e.target.value)}
                                className={`w-full font-mono text-sm font-semibold rounded-lg px-2 py-1.5 transition-all focus:outline-none ${shiftCellClass}`}
                              />
                            </td>
                            <td className="py-2 px-2">
                              <input
                                type="text"
                                value={rec.inTime}
                                placeholder="—"
                                data-vis-row={visPos}
                                data-col={3}
                                onKeyDown={(e) => handleCellKeyNavigation(e, visPos, 3)}
                                onChange={(e) =>
                                  handleRowFieldChange(idx, 'inTime', e.target.value)
                                }
                                className={`w-full font-mono tabular-nums text-sm rounded-lg px-2 py-1.5 transition-all focus:outline-none ${inTimeCellClass}`}
                              />
                            </td>
                            <td className="py-2 px-2">
                              <input
                                type="text"
                                value={rec.outTime}
                                placeholder="—"
                                data-vis-row={visPos}
                                data-col={4}
                                onKeyDown={(e) => handleCellKeyNavigation(e, visPos, 4)}
                                onChange={(e) =>
                                  handleRowFieldChange(idx, 'outTime', e.target.value)
                                }
                                className={`w-full font-mono tabular-nums text-sm rounded-lg px-2 py-1.5 transition-all focus:outline-none ${outTimeCellClass}`}
                              />
                            </td>
                            <td className="py-2 px-2">
                              <input
                                type="text"
                                value={rec.late}
                                placeholder="00:00"
                                data-vis-row={visPos}
                                data-col={5}
                                onKeyDown={(e) => handleCellKeyNavigation(e, visPos, 5)}
                                onChange={(e) => handleRowFieldChange(idx, 'late', e.target.value)}
                                className="w-full font-mono tabular-nums text-sm text-slate-600 bg-transparent hover:bg-slate-100 focus:bg-white rounded-lg px-2 py-1.5 focus:outline-none"
                              />
                            </td>
                            <td className="py-2 px-2">
                              <input
                                type="number"
                                step="1"
                                min="0"
                                value={rec.ot === '' ? '' : Number(rec.ot || 0)}
                                placeholder="0"
                                data-vis-row={visPos}
                                data-col={6}
                                onKeyDown={(e) => handleCellKeyNavigation(e, visPos, 6)}
                                onChange={(e) => handleRowFieldChange(idx, 'ot', e.target.value)}
                                className={`w-full font-mono tabular-nums text-sm font-bold rounded-lg px-2 py-1.5 transition-all focus:outline-none ${otCellClass}`}
                              />
                            </td>
                            <td className="py-2 px-2">
                              <select
                                value={rec.status}
                                data-vis-row={visPos}
                                data-col={7}
                                onKeyDown={(e) => handleCellKeyNavigation(e, visPos, 7)}
                                onChange={(e) =>
                                  handleRowFieldChange(idx, 'status', e.target.value)
                                }
                                className={`w-full text-xs sm:text-sm font-semibold rounded-lg px-2.5 py-1.5 border cursor-pointer focus:outline-none focus:ring-2 focus:ring-blue-500 ${getStatusBadgeClass(
                                  rec.status
                                )}`}
                              >
                                {STATUS_CHOICES.map((opt) => (
                                  <option key={opt} value={opt}>
                                    {opt}
                                  </option>
                                ))}
                                {!STATUS_CHOICES.includes(rec.status) && rec.status && (
                                  <option value={rec.status}>{rec.status}</option>
                                )}
                              </select>
                            </td>
                            <td className="py-2 px-2">
                              <input
                                type="text"
                                value={rec.remark}
                                placeholder="—"
                                data-vis-row={visPos}
                                data-col={8}
                                onKeyDown={(e) => handleCellKeyNavigation(e, visPos, 8)}
                                onChange={(e) =>
                                  handleRowFieldChange(idx, 'remark', e.target.value)
                                }
                                className="w-full text-sm text-slate-700 bg-transparent hover:bg-slate-100 focus:bg-white rounded-lg px-2 py-1.5 focus:outline-none"
                              />
                            </td>
                            <td className="py-2.5 pl-2 pr-4 text-right">
                              <div className="inline-flex items-center justify-end gap-1 opacity-100 sm:opacity-65 group-hover:opacity-100 transition-opacity">
                                <button
                                  type="button"
                                  onClick={() => handleDuplicateRow(idx)}
                                  title="Duplicate row"
                                  className="p-1.5 rounded-lg text-slate-500 hover:text-blue-600 hover:bg-blue-50 transition cursor-pointer"
                                >
                                  <Copy className="w-4 h-4" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleDeleteRow(idx)}
                                  title="Delete row"
                                  className="p-1.5 rounded-lg text-slate-500 hover:text-rose-600 hover:bg-rose-50 transition cursor-pointer"
                                >
                                  <Trash2 className="w-4 h-4" />
                                </button>
                              </div>
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                  <tfoot>
                    <tr
                      className={`border-t-2 border-slate-200 font-semibold text-slate-900 transition-colors ${
                        overMonthlyLimit ? 'bg-red-50/90' : 'bg-slate-50/95'
                      }`}
                    >
                      <td className="py-3.5 pl-4 pr-2" />
                      <td
                        colSpan={7}
                        className="py-3.5 px-3 text-right text-xs sm:text-sm font-bold uppercase tracking-wider text-slate-600"
                      >
                        Total Overtime Hours (Max 52h / Month):
                      </td>
                      <td
                        className={`py-3.5 px-3 font-mono tabular-nums text-base sm:text-lg font-extrabold ${
                          overMonthlyLimit ? 'text-red-700' : 'text-indigo-700'
                        }`}
                      >
                        {overMonthlyLimit
                          ? `${totalOtRounded.toFixed(2)} (Max 52h!)`
                          : totalOtRounded.toFixed(2)}
                      </td>
                      <td
                        colSpan={3}
                        className="py-3.5 px-3 text-xs sm:text-sm font-medium text-slate-600"
                      >
                        Showing {filteredWithIndex.length} of {currentEmployee.records.length}{' '}
                        entries
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </section>
          </div>
        )}

        {/* 3. DEDICATED PURE BLACK & WHITE A4 FACTORY PRINT VIEW */}
        {isWorkspaceActive && (
          <div className="hidden print-only">
            {employees.map((emp, empIdx) => {
              const m = emp.meta;
              const k = emp.kpis;
              let totalOT = 0;
              emp.records.forEach((r) => {
                totalOT += Number(r.ot || 0);
              });
              const finalTotalOT = Number(totalOT || k.ot || 0).toFixed(2);
              return (
                <div
                  key={empIdx}
                  style={empIdx > 0 ? { pageBreakBefore: 'always' } : undefined}
                >
                  <div style={{ textAlign: 'center', marginBottom: '6px', color: '#000' }}>
                    <div style={{ fontSize: '14px', fontWeight: 700 }}>
                      {m.company || 'Company Name'}
                    </div>
                    {m.address && (
                      <div style={{ fontSize: '9.5px', marginTop: '1px' }}>{m.address}</div>
                    )}
                    <div style={{ fontSize: '11px', fontWeight: 700, marginTop: '2px' }}>
                      {m.reportTitle || 'Monthly Individual Attendance'}
                    </div>
                    {m.period && (
                      <div style={{ fontSize: '10px', fontWeight: 700, marginTop: '1px' }}>
                        {m.period}
                      </div>
                    )}
                  </div>

                  <table className="factory-meta-table">
                    <tbody>
                      <tr>
                        <td style={{ width: '34%' }}>
                          <strong>ID :</strong> {m.empId}
                        </td>
                        <td style={{ width: '33%' }}>
                          <strong>Department :</strong> {m.department}
                        </td>
                        <td style={{ width: '33%' }}>
                          <strong>Joining Date :</strong> {m.joiningDate}
                        </td>
                      </tr>
                      <tr>
                        <td>
                          <strong>Card No :</strong> {m.empCard}
                        </td>
                        <td>
                          <strong>Section :</strong> {m.section}
                        </td>
                        <td>
                          <strong>Last Day :</strong> {m.lastDay}
                        </td>
                      </tr>
                      <tr>
                        <td>
                          <strong>Emp Type :</strong> {m.empType}
                        </td>
                        <td>
                          <strong>Line :</strong> {m.line}
                        </td>
                        <td>
                          <strong>Gen_HD :</strong> {m.genHd}
                        </td>
                      </tr>
                      <tr>
                        <td>
                          <strong>Name :</strong> {m.empName}
                        </td>
                        <td colSpan={2}>
                          <strong>Designation :</strong> {m.designation}
                        </td>
                      </tr>
                    </tbody>
                  </table>

                  <table className="factory-meta-table" style={{ marginBottom: '6px' }}>
                    <tbody>
                      <tr>
                        <td style={{ width: '20%' }}>
                          <strong>Working Days :</strong> {k.working}
                        </td>
                        <td style={{ width: '18%' }}>
                          <strong>Present :</strong> {k.present}
                        </td>
                        <td style={{ width: '18%' }}>
                          <strong>Holiday :</strong> {k.holiday}
                        </td>
                        <td style={{ width: '44%' }}>
                          <strong>Leave :</strong> {k.leave}
                        </td>
                      </tr>
                      <tr>
                        <td>
                          <strong>Late :</strong> {k.late}
                        </td>
                        <td>
                          <strong>Absent :</strong> {k.absent}
                        </td>
                        <td colSpan={2}>
                          <strong>Weekly Off :</strong> {k.weekend}
                        </td>
                      </tr>
                    </tbody>
                  </table>

                  <table className="factory-print-table">
                    <thead>
                      <tr>
                        <th style={{ width: '5.5%' }}>SL No</th>
                        <th style={{ width: '10.5%' }}>Date</th>
                        <th style={{ width: '10%' }}>Day</th>
                        <th style={{ width: '7.5%' }}>Shift</th>
                        <th style={{ width: '11%' }}>In Time</th>
                        <th style={{ width: '11%' }}>Out Time</th>
                        <th style={{ width: '7%' }}>Late</th>
                        <th style={{ width: '6%' }}>OT</th>
                        <th style={{ width: '11.5%' }}>Status</th>
                        <th style={{ width: '20%' }}>Remark</th>
                      </tr>
                    </thead>
                    <tbody>
                      {emp.records.map((r, i) => {
                        const otDisp =
                          r.ot === '' || r.ot === null || r.ot === undefined
                            ? ''
                            : Math.round(Number(r.ot || 0));
                        return (
                          <tr key={r.id || i}>
                            <td style={{ textAlign: 'center' }}>{i + 1}</td>
                            <td style={{ textAlign: 'center' }}>{r.date}</td>
                            <td>{r.day}</td>
                            <td style={{ textAlign: 'center' }}>{r.shift}</td>
                            <td style={{ textAlign: 'center' }}>{r.inTime}</td>
                            <td style={{ textAlign: 'center' }}>{r.outTime}</td>
                            <td style={{ textAlign: 'center' }}>{r.late}</td>
                            <td style={{ textAlign: 'center' }}>{otDisp}</td>
                            <td style={{ textAlign: 'center' }}>{r.status}</td>
                            <td>{r.remark}</td>
                          </tr>
                        );
                      })}
                      <tr>
                        <td colSpan={7} style={{ textAlign: 'right', fontWeight: 700 }}>
                          Total
                        </td>
                        <td style={{ textAlign: 'center', fontWeight: 700 }}>{finalTotalOT}</td>
                        <td colSpan={2} />
                      </tr>
                    </tbody>
                  </table>
                </div>
              );
            })}
          </div>
        )}
      </main>

      {/* RAW PDF TEXT SLIDE-OVER MODAL */}
      {rawModalOpen && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-xs flex items-center justify-end no-print"
          onClick={(e) => {
            if (e.target === e.currentTarget) setRawModalOpen(false);
          }}
        >
          <div className="bg-white w-full max-w-2xl h-full shadow-2xl border-l border-slate-200 flex flex-col">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
              <div className="flex items-center gap-2.5">
                <div className="w-8 h-8 rounded-lg bg-slate-100 text-slate-700 flex items-center justify-center">
                  <FileCode2 className="w-4 h-4" />
                </div>
                <div>
                  <h3 className="text-sm font-bold text-slate-900">Extracted Raw PDF Text</h3>
                  <p className="text-xs text-slate-500">
                    Coordinate-grouped lines extracted directly from your PDF
                  </p>
                </div>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    navigator.clipboard?.writeText(rawExtractedText || '');
                    showToast('Raw extracted text copied to clipboard.', 'success');
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-slate-100 hover:bg-slate-200 text-slate-700 transition cursor-pointer"
                >
                  <Copy className="w-3.5 h-3.5" />
                  <span>Copy</span>
                </button>
                <button
                  type="button"
                  onClick={() => setRawModalOpen(false)}
                  className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100 transition cursor-pointer"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>
            <div className="flex-1 p-5 overflow-y-auto bg-slate-50">
              <pre className="font-mono text-xs text-slate-800 bg-white border border-slate-200 rounded-xl p-4 whitespace-pre-wrap leading-relaxed shadow-2xs">
                {rawExtractedText || 'No PDF uploaded yet.'}
              </pre>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/attendance-automation'],
};