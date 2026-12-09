import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';

export interface StaffDirectoryItem {
  stt: number;
  ho_ten: string;
  cchn: string;
  khoa: string;
}

export interface EvidenceItem {
  row_idx: number;
  ma_lk: string;
  stt_xml: string;
  ten_dich_vu?: string;
  ngay_yl: string;
  roles: string[];
}

export interface RawXml3Row {
  excelRow: number;
  ma_lk: string;
  stt_xml: string;
  ten_dich_vu: string;
  ngay_yl: string;
  ngay_th_yl: string;
  ma_bac_si: string;
  nguoi_thuc_hien: string;
}

export interface UnknownCchnInfo {
  cchn: string;
  count: number;
  roles: string[];
  days: string[];
  sampleRows: {
    excelRow: number;
    ma_lk: string;
    ngay_yl: string;
    role: string;
  }[];
}

export interface InvalidDateRowInfo {
  excelRow: number;
  ma_lk: string;
  raw_ngay_yl: string;
  reason: string;
}

export interface MonthAttendanceData {
  key: string; // e.g. "11_2026"
  sheet_name: string; // e.g. "Cham_cong_T11_2026"
  label: string; // e.g. "Tháng 11/2026"
  year: number;
  month: number;
  days_in_month: number;
  xml3_rows_count: number;
  active_staff_count: number;
  total_work_days_x: number;
  active_date_range: string;
  // cchn -> sorted array of active days (1..31)
  staffDays: Record<string, number[]>;
  // cchn -> day (string) -> EvidenceItem[]
  staffEvidence: Record<string, Record<string, EvidenceItem[]>>;
}

export interface ReconciliationResult {
  sourceFileName: string;
  cchnSourceFileName: string;
  totalXml3Rows: number;
  validXml3Rows: number;
  dateMin: string;
  dateMax: string;
  uniqueCchnInXml3: number;
  unknownCchnList: UnknownCchnInfo[];
  invalidDateRows: InvalidDateRowInfo[];
  duplicateNameWarnings: { ho_ten: string; entries: { stt: number; cchn: string; khoa?: string }[] }[];
  ngayYlVsThDiffCount: number;
  blankNguoiThucHienCount: number;
  repeatedInSameCellCount: number;
  months: MonthAttendanceData[];
  hasSuspiciousPoints: boolean;
}

export function normalizeCchn(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  return String(raw).replace(/\s+/g, '').toUpperCase();
}

function normalizeHeader(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  return String(raw)
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/Đ/g, 'D')
    .replace(/[^A-Z0-9_]/g, '_');
}

function normalizeNgayYlString(val: unknown): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number') {
    return Math.trunc(val).toString();
  }
  const s = String(val).trim();
  return s.replace(/^'+/, '').replace(/\.0+$/, '').trim();
}

export function getDaysInMonth(year: number, month: number): number {
  return new Date(year, month, 0).getDate();
}

/**
 * Parse uploaded Excel/CSV file for Danh mục nhân sự (STT, Họ và tên, Số CCHN, Khoa/Phòng)
 */
export async function parseCchnExcelFile(file: File): Promise<{
  staff: StaffDirectoryItem[];
  sheetName: string;
}> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array', raw: false });

  const targetSheetName =
    wb.SheetNames.find((n) => n.toLowerCase().includes('cchn') || n.toLowerCase().includes('danh_muc')) ||
    wb.SheetNames[0];

  const ws = wb.Sheets[targetSheetName];
  const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });

  if (!rows || rows.length === 0) {
    throw new Error('File Excel Danh mục nhân sự đang trống.');
  }

  let headerRowIdx = -1;
  let sttCol = -1;
  let nameCol = -1;
  let cchnCol = -1;
  let khoaCol = -1;

  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;
    let foundName = -1;
    let foundCchn = -1;
    let foundStt = -1;
    let foundKhoa = -1;

    row.forEach((cell, cIdx) => {
      const h = normalizeHeader(cell);
      if (h === 'STT' || h.includes('SO_THU_TU')) foundStt = cIdx;
      else if (h.includes('HO_VA_TEN') || h.includes('HO_TEN') || h === 'TEN' || h.includes('NHAN_VIEN')) foundName = cIdx;
      else if (
        h.includes('CCHN') ||
        h.includes('GPHN') ||
        h.includes('CHUNG_CHI') ||
        h.includes('GIAY_PHEP') ||
        h.includes('MA_BAC_SI')
      ) {
        foundCchn = cIdx;
      } else if (h.includes('KHOA') || h.includes('PHONG') || h.includes('BO_PHAN') || h.includes('DON_VI')) {
        foundKhoa = cIdx;
      }
    });

    if (foundName !== -1 && foundCchn !== -1) {
      headerRowIdx = r;
      sttCol = foundStt;
      nameCol = foundName;
      cchnCol = foundCchn;
      khoaCol = foundKhoa;
      break;
    }
  }

  if (headerRowIdx === -1) {
    headerRowIdx = 0;
    sttCol = 0;
    nameCol = 1;
    cchnCol = 2;
    khoaCol = 3;
  } else if (khoaCol === -1 && Array.isArray(rows[headerRowIdx]) && rows[headerRowIdx].length >= 4) {
    // Check if column 3 exists and wasn't assigned
    if (![sttCol, nameCol, cchnCol].includes(3)) {
      khoaCol = 3;
    }
  }

  const staffMap = new Map<string, StaffDirectoryItem>();
  const staffList: StaffDirectoryItem[] = [];

  for (let r = headerRowIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;

    const rawName = String(row[nameCol] ?? '').trim();
    const rawCchn = normalizeCchn(row[cchnCol]);
    const rawKhoa = khoaCol !== -1 ? String(row[khoaCol] ?? '').trim() : '';

    if (!rawName && !rawCchn) continue;
    if (normalizeHeader(rawName).includes('HO_VA_TEN') || normalizeHeader(rawCchn).includes('CHUNG_CHI')) {
      continue;
    }
    if (!rawCchn) continue;

    const rawStt = sttCol !== -1 ? Number(row[sttCol]) : NaN;
    const stt = !Number.isNaN(rawStt) && rawStt > 0 ? rawStt : staffList.length + 1;

    if (!staffMap.has(rawCchn)) {
      const item: StaffDirectoryItem = {
        stt,
        ho_ten: rawName || `(Chưa rõ tên - ${rawCchn})`,
        cchn: rawCchn,
        khoa: rawKhoa || 'Chưa phân khoa',
      };
      staffMap.set(rawCchn, item);
      staffList.push(item);
    }
  }

  if (staffList.length === 0) {
    throw new Error(
      'Không tìm thấy dữ liệu nhân sự hợp lệ trong file. Vui lòng đảm bảo file có các cột: STT, Họ và tên, Số chứng chỉ hành nghề (CCHN/GPHN).'
    );
  }

  return { staff: staffList, sheetName: targetSheetName };
}

/**
 * Parse uploaded Excel/CSV file for XML3 data (NGAY_YL, MA_BAC_SI, NGUOI_THUC_HIEN)
 */
export async function parseXml3ExcelFile(file: File): Promise<{
  rows: RawXml3Row[];
  sheetName: string;
}> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array', raw: false });

  let chosenSheet = '';
  let headerRowIdx = -1;
  let colNgayYl = -1;
  let colMaBacSi = -1;
  let colNguoiThucHien = -1;
  let colMaLk = -1;
  let colStt = -1;
  let colTenDichVu = -1;
  let colNgayThYl = -1;

  for (const sName of wb.SheetNames) {
    const ws = wb.Sheets[sName];
    const grid = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
    for (let r = 0; r < Math.min(grid.length, 20); r++) {
      const row = grid[r];
      if (!Array.isArray(row)) continue;

      let fNgayYl = -1;
      let fMaBs = -1;
      let fNguoiTh = -1;
      let fMaLk = -1;
      let fStt = -1;
      let fTenDv = -1;
      let fNgayThYl = -1;

      row.forEach((cell, cIdx) => {
        const h = normalizeHeader(cell);
        if (h === 'NGAY_YL') fNgayYl = cIdx;
        else if (h === 'MA_BAC_SI') fMaBs = cIdx;
        else if (h === 'NGUOI_THUC_HIEN') fNguoiTh = cIdx;
        else if (h === 'MA_LK') fMaLk = cIdx;
        else if (h === 'STT') fStt = cIdx;
        else if (h === 'TEN_DICH_VU' || h === 'TEN_VAT_TU') {
          if (fTenDv === -1) fTenDv = cIdx;
        } else if (h === 'NGAY_TH_YL') fNgayThYl = cIdx;
      });

      if (fNgayYl !== -1 && (fMaBs !== -1 || fNguoiTh !== -1)) {
        chosenSheet = sName;
        headerRowIdx = r;
        colNgayYl = fNgayYl;
        colMaBacSi = fMaBs;
        colNguoiThucHien = fNguoiTh;
        colMaLk = fMaLk;
        colStt = fStt;
        colTenDichVu = fTenDv;
        colNgayThYl = fNgayThYl;
        break;
      }
    }
    if (chosenSheet) break;
  }

  if (!chosenSheet || colNgayYl === -1) {
    throw new Error(
      'Không tìm thấy các cột bắt buộc (NGAY_YL, MA_BAC_SI, NGUOI_THUC_HIEN) trong file Excel XML3 tải lên. Vui lòng kiểm tra lại tiêu đề cột trong file Excel.'
    );
  }

  const ws = wb.Sheets[chosenSheet];
  const grid = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  const extractedRows: RawXml3Row[] = [];

  for (let r = headerRowIdx + 1; r < grid.length; r++) {
    const row = grid[r];
    if (!Array.isArray(row)) continue;

    const rawNgayYl = normalizeNgayYlString(row[colNgayYl]);
    const rawMaBs = colMaBacSi !== -1 ? String(row[colMaBacSi] ?? '').trim() : '';
    const rawNguoiTh = colNguoiThucHien !== -1 ? String(row[colNguoiThucHien] ?? '').trim() : '';
    const rawMaLk = colMaLk !== -1 ? String(row[colMaLk] ?? '').trim() : '';
    const rawStt = colStt !== -1 ? String(row[colStt] ?? '').trim() : '';
    const rawTenDv = colTenDichVu !== -1 ? String(row[colTenDichVu] ?? '').trim() : '';
    const rawNgayThYl = colNgayThYl !== -1 ? normalizeNgayYlString(row[colNgayThYl]) : '';

    if (!rawNgayYl && !rawMaBs && !rawNguoiTh && !rawMaLk) continue;
    if (rawNgayYl.toUpperCase() === 'NGAY_YL') continue;

    extractedRows.push({
      excelRow: r + 1,
      ma_lk: rawMaLk || `Dòng ${r + 1}`,
      stt_xml: rawStt || String(extractedRows.length + 1),
      ten_dich_vu: rawTenDv,
      ngay_yl: rawNgayYl,
      ngay_th_yl: rawNgayThYl,
      ma_bac_si: rawMaBs,
      nguoi_thuc_hien: rawNguoiTh,
    });
  }

  if (extractedRows.length === 0) {
    throw new Error('File Excel XML3 có tiêu đề cột nhưng không có dòng dữ liệu nào.');
  }

  return { rows: extractedRows, sheetName: chosenSheet };
}

/**
 * Core deterministic reconciliation engine (100% accuracy, zero guessing)
 */
export function runXml3Reconciliation(
  xml3Rows: RawXml3Row[],
  staffDirectory: StaffDirectoryItem[],
  sourceFileName: string,
  cchnSourceFileName: string
): ReconciliationResult {
  const cchnToStaff = new Map<string, StaffDirectoryItem>();
  staffDirectory.forEach((s) => {
    cchnToStaff.set(normalizeCchn(s.cchn), {
      ...s,
      cchn: normalizeCchn(s.cchn),
    });
  });

  const nameGroups = new Map<string, { stt: number; cchn: string; khoa?: string; originalName: string }[]>();
  staffDirectory.forEach((s) => {
    const key = s.ho_ten.trim().toLowerCase();
    const list = nameGroups.get(key) || [];
    list.push({ stt: s.stt, cchn: s.cchn, khoa: s.khoa, originalName: s.ho_ten });
    nameGroups.set(key, list);
  });

  const duplicateNameWarnings: { ho_ten: string; entries: { stt: number; cchn: string; khoa?: string }[] }[] = [];
  nameGroups.forEach((entries) => {
    if (entries.length > 1) {
      duplicateNameWarnings.push({
        ho_ten: entries[0].originalName,
        entries: entries.map((e) => ({ stt: e.stt, cchn: e.cchn, khoa: e.khoa })),
      });
    }
  });

  const invalidDateRows: InvalidDateRowInfo[] = [];
  const unknownCchnMap = new Map<
    string,
    {
      count: number;
      roles: Set<string>;
      days: Set<string>;
      sampleRows: { excelRow: number; ma_lk: string; ngay_yl: string; role: string }[];
    }
  >();

  const allXmlCchns = new Set<string>();
  const monthRowsCount = new Map<string, number>();
  const monthMinDate = new Map<string, string>();
  const monthMaxDate = new Map<string, string>();
  const attendanceDays = new Map<string, Map<string, Set<number>>>();
  const attendanceEvidence = new Map<string, Map<string, Map<number, EvidenceItem[]>>>();

  let validXml3Rows = 0;
  let globalMinTimestamp = '';
  let globalMaxTimestamp = '';
  let ngayYlVsThDiffCount = 0;
  let blankNguoiThucHienCount = 0;
  let repeatedInSameCellCount = 0;

  for (const r of xml3Rows) {
    const rawNgay = r.ngay_yl.trim();
    if (rawNgay.length < 8 || !/^\d{8}/.test(rawNgay)) {
      invalidDateRows.push({
        excelRow: r.excelRow,
        ma_lk: r.ma_lk,
        raw_ngay_yl: rawNgay || '(Trống)',
        reason: 'NGAY_YL không đủ 8 ký tự số đầu tiên (YYYYMMDD)',
      });
      continue;
    }

    const ymd = rawNgay.slice(0, 8);
    const year = Number(ymd.slice(0, 4));
    const month = Number(ymd.slice(4, 6));
    const day = Number(ymd.slice(6, 8));

    if (year < 1990 || year > 2100 || month < 1 || month > 12) {
      invalidDateRows.push({
        excelRow: r.excelRow,
        ma_lk: r.ma_lk,
        raw_ngay_yl: rawNgay,
        reason: `Năm (${year}) hoặc Tháng (${month}) không hợp lệ`,
      });
      continue;
    }

    const maxDays = getDaysInMonth(year, month);
    if (day < 1 || day > maxDays) {
      invalidDateRows.push({
        excelRow: r.excelRow,
        ma_lk: r.ma_lk,
        raw_ngay_yl: rawNgay,
        reason: `Ngày ${day} không tồn tại trong tháng ${month}/${year} (tối đa ${maxDays} ngày)`,
      });
      continue;
    }

    validXml3Rows++;
    if (!globalMinTimestamp || rawNgay < globalMinTimestamp) globalMinTimestamp = rawNgay;
    if (!globalMaxTimestamp || rawNgay > globalMaxTimestamp) globalMaxTimestamp = rawNgay;

    if (r.ngay_th_yl && r.ngay_th_yl.length >= 8 && r.ngay_th_yl.slice(0, 8) !== ymd) {
      ngayYlVsThDiffCount++;
    }

    if (!r.nguoi_thuc_hien) {
      blankNguoiThucHienCount++;
    } else {
      const nthParts = r.nguoi_thuc_hien
        .split(/[;,]/)
        .map((p) => normalizeCchn(p))
        .filter(Boolean);
      if (nthParts.length !== new Set(nthParts).size) {
        repeatedInSameCellCount++;
      }
    }

    const monthKey = `${month < 10 ? '0' + month : month}_${year}`;
    monthRowsCount.set(monthKey, (monthRowsCount.get(monthKey) || 0) + 1);

    const formattedDayStr = `${day < 10 ? '0' + day : day}/${month < 10 ? '0' + month : month}/${year}`;
    const curMin = monthMinDate.get(monthKey);
    const curMax = monthMaxDate.get(monthKey);
    if (!curMin || ymd < curMin) monthMinDate.set(monthKey, ymd);
    if (!curMax || ymd > curMax) monthMaxDate.set(monthKey, ymd);

    const rolesByCode = new Map<string, string[]>();

    const processColumnCodes = (rawVal: string, colName: 'MA_BAC_SI' | 'NGUOI_THUC_HIEN') => {
      if (!rawVal) return;
      const parts = rawVal.split(/[;,]/);
      for (const part of parts) {
        const code = normalizeCchn(part);
        if (!code) continue;
        allXmlCchns.add(code);
        const existingRoles = rolesByCode.get(code) || [];
        if (!existingRoles.includes(colName)) {
          existingRoles.push(colName);
          rolesByCode.set(code, existingRoles);
        }
      }
    };

    processColumnCodes(r.ma_bac_si, 'MA_BAC_SI');
    processColumnCodes(r.nguoi_thuc_hien, 'NGUOI_THUC_HIEN');

    rolesByCode.forEach((roles, code) => {
      if (!cchnToStaff.has(code)) {
        let info = unknownCchnMap.get(code);
        if (!info) {
          info = { count: 0, roles: new Set(), days: new Set(), sampleRows: [] };
          unknownCchnMap.set(code, info);
        }
        info.count++;
        roles.forEach((rl) => info!.roles.add(rl));
        info.days.add(formattedDayStr);
        if (info.sampleRows.length < 5) {
          info.sampleRows.push({
            excelRow: r.excelRow,
            ma_lk: r.ma_lk,
            ngay_yl: rawNgay,
            role: roles.join(' + '),
          });
        }
      } else {
        if (!attendanceDays.has(monthKey)) {
          attendanceDays.set(monthKey, new Map());
          attendanceEvidence.set(monthKey, new Map());
        }
        const mDays = attendanceDays.get(monthKey)!;
        const mEv = attendanceEvidence.get(monthKey)!;

        if (!mDays.has(code)) {
          mDays.set(code, new Set());
          mEv.set(code, new Map());
        }
        mDays.get(code)!.add(day);

        const dayEvMap = mEv.get(code)!;
        const evList = dayEvMap.get(day) || [];
        if (evList.length < 6) {
          evList.push({
            row_idx: r.excelRow,
            ma_lk: r.ma_lk,
            stt_xml: r.stt_xml,
            ten_dich_vu: r.ten_dich_vu,
            ngay_yl: rawNgay,
            roles,
          });
          dayEvMap.set(day, evList);
        }
      }
    });
  }

  const sortedMonthKeys = Array.from(monthRowsCount.keys()).sort((a, b) => {
    const [mA, yA] = a.split('_').map(Number);
    const [mB, yB] = b.split('_').map(Number);
    return yA !== yB ? yA - yB : mA - mB;
  });

  const formatYmd = (ymd?: string) => {
    if (!ymd || ymd.length < 8) return '-';
    return `${ymd.slice(6, 8)}/${ymd.slice(4, 6)}/${ymd.slice(0, 4)}`;
  };

  const months: MonthAttendanceData[] = sortedMonthKeys.map((mKey) => {
    const [mNum, yNum] = mKey.split('_').map(Number);
    const mStr = mNum < 10 ? `0${mNum}` : `${mNum}`;
    const maxDays = getDaysInMonth(yNum, mNum);

    const mDaysMap = attendanceDays.get(mKey) || new Map<string, Set<number>>();
    const mEvMap = attendanceEvidence.get(mKey) || new Map<string, Map<number, EvidenceItem[]>>();

    const staffDays: Record<string, number[]> = {};
    const staffEvidence: Record<string, Record<string, EvidenceItem[]>> = {};

    let activeStaffCount = 0;
    let totalWorkDaysX = 0;

    staffDirectory.forEach((s) => {
      const code = normalizeCchn(s.cchn);
      const daySet = mDaysMap.get(code);
      const daysArr = daySet ? Array.from(daySet).sort((a, b) => a - b) : [];
      staffDays[code] = daysArr;

      if (daysArr.length > 0) {
        activeStaffCount++;
        totalWorkDaysX += daysArr.length;
      }

      const evObj: Record<string, EvidenceItem[]> = {};
      const codeEvMap = mEvMap.get(code);
      if (codeEvMap) {
        codeEvMap.forEach((evItems, d) => {
          evObj[String(d)] = evItems;
        });
      }
      staffEvidence[code] = evObj;
    });

    return {
      key: mKey,
      sheet_name: `Cham_cong_T${mStr}_${yNum}`,
      label: `Tháng ${mStr}/${yNum}`,
      year: yNum,
      month: mNum,
      days_in_month: maxDays,
      xml3_rows_count: monthRowsCount.get(mKey) || 0,
      active_staff_count: activeStaffCount,
      total_work_days_x: totalWorkDaysX,
      active_date_range: `${formatYmd(monthMinDate.get(mKey))} – ${formatYmd(monthMaxDate.get(mKey))}`,
      staffDays,
      staffEvidence,
    };
  });

  const unknownCchnList: UnknownCchnInfo[] = Array.from(unknownCchnMap.entries())
    .map(([cchn, info]) => ({
      cchn,
      count: info.count,
      roles: Array.from(info.roles),
      days: Array.from(info.days).sort(),
      sampleRows: info.sampleRows,
    }))
    .sort((a, b) => b.count - a.count);

  const formatFullTimestamp = (ts: string) => {
    if (!ts || ts.length < 8) return '-';
    const d = `${ts.slice(6, 8)}/${ts.slice(4, 6)}/${ts.slice(0, 4)}`;
    return `${d} (${ts})`;
  };

  return {
    sourceFileName,
    cchnSourceFileName,
    totalXml3Rows: xml3Rows.length,
    validXml3Rows,
    dateMin: formatFullTimestamp(globalMinTimestamp),
    dateMax: formatFullTimestamp(globalMaxTimestamp),
    uniqueCchnInXml3: allXmlCchns.size,
    unknownCchnList,
    invalidDateRows,
    duplicateNameWarnings,
    ngayYlVsThDiffCount,
    blankNguoiThucHienCount,
    repeatedInSameCellCount,
    months,
    hasSuspiciousPoints: unknownCchnList.length > 0 || invalidDateRows.length > 0,
  };
}

/**
 * Generate and download styled .xlsx file matching "file mẫu chấm công" 100%,
 * optionally filtered by a specific Khoa/Phòng.
 */
export async function exportAttendanceWorkbookToExcel(
  result: ReconciliationResult,
  staffDirectory: StaffDirectoryItem[],
  selectedKhoaFilter: string = 'ALL'
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Hệ Thống Đối Soát Chấm Công Y Tế XML3';
  wb.created = new Date();

  const targetStaff =
    selectedKhoaFilter === 'ALL'
      ? staffDirectory
      : staffDirectory.filter((s) => s.khoa === selectedKhoaFilter);

  const dowLabels = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];

  const nameCounts = new Map<string, number>();
  staffDirectory.forEach((s) => {
    const k = s.ho_ten.trim().toLowerCase();
    nameCounts.set(k, (nameCounts.get(k) || 0) + 1);
  });

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FF808080' } },
    left: { style: 'thin', color: { argb: 'FF808080' } },
    bottom: { style: 'thin', color: { argb: 'FF808080' } },
    right: { style: 'thin', color: { argb: 'FF808080' } },
  };

  // 1. Create monthly sheets: Cham_cong_TMM_YYYY
  for (const m of result.months) {
    const ws = wb.addWorksheet(m.sheet_name, {
      views: [{ state: 'frozen', xSplit: 2, ySplit: 3 }],
    });

    ws.mergeCells(1, 1, 1, 38);
    const titleCell = ws.getCell(1, 1);
    const mStr = m.month < 10 ? `0${m.month}` : `${m.month}`;
    const khoaSuffix = selectedKhoaFilter === 'ALL' ? '' : ` - ${selectedKhoaFilter.toUpperCase()}`;
    titleCell.value = `BẢNG CHẤM CÔNG THÁNG ${mStr} NĂM ${m.year}${khoaSuffix}`;
    titleCell.font = { name: 'Times New Roman', size: 13, bold: true, color: { argb: 'FF1E3A5F' } };
    titleCell.alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getRow(1).height = 24;

    const headers = [
      'STT',
      'Họ và tên',
      ...Array.from({ length: 31 }, (_, i) => String(i + 1)),
      'Ngày có\nđi làm',
      'Ngày không\nđi làm',
      'Tổng ngày\ncông',
      'GHI CHÚ - CÓ ĐI LÀM',
      'GHI CHÚ - KHÔNG ĐI LÀM',
    ];

    ws.getRow(2).height = 28;
    ws.getRow(3).height = 18;

    headers.forEach((hText, idx) => {
      const col = idx + 1;
      const cell = ws.getCell(2, col);
      cell.value = hText;
      cell.font = { name: 'Times New Roman', size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.border = thinBorder;
    });

    for (const col of [1, 2, 34, 35, 36, 37, 38]) {
      ws.mergeCells(2, col, 3, col);
      ws.getCell(3, col).border = thinBorder;
    }

    for (let d = 1; d <= 31; d++) {
      const col = 2 + d;
      const dowCell = ws.getCell(3, col);
      if (d <= m.days_in_month) {
        const wd = new Date(m.year, m.month - 1, d).getDay();
        dowCell.value = dowLabels[wd];
        dowCell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: wd === 0 || wd === 6 ? 'FFFDE68A' : 'FFD9E1F2' },
        };
      } else {
        dowCell.value = '-';
        dowCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE5E7EB' } };
      }
      dowCell.font = { name: 'Times New Roman', size: 8, bold: true, color: { argb: 'FF1E3A5F' } };
      dowCell.alignment = { horizontal: 'center', vertical: 'middle' };
      dowCell.border = thinBorder;
    }

    const startRow = 4;
    targetStaff.forEach((s, idx) => {
      const rNum = startRow + idx;
      const row = ws.getRow(rNum);
      row.height = 17;

      const cStt = ws.getCell(rNum, 1);
      cStt.value = selectedKhoaFilter === 'ALL' ? s.stt : idx + 1;
      cStt.font = { name: 'Times New Roman', size: 9 };
      cStt.alignment = { horizontal: 'center', vertical: 'middle' };
      cStt.border = thinBorder;

      const cName = ws.getCell(rNum, 2);
      cName.value = s.ho_ten;
      cName.font = { name: 'Times New Roman', size: 9 };
      cName.alignment = { horizontal: 'left', vertical: 'middle' };
      cName.border = thinBorder;

      const code = normalizeCchn(s.cchn);
      const activeDays = m.staffDays[code] || [];
      const activeSet = new Set(activeDays);

      for (let d = 1; d <= 31; d++) {
        const col = 2 + d;
        const cDay = ws.getCell(rNum, col);
        if (activeSet.has(d)) {
          cDay.value = 'X';
          cDay.font = { name: 'Times New Roman', size: 9, bold: true };
        } else {
          cDay.value = null;
          cDay.font = { name: 'Times New Roman', size: 9 };
        }

        if (d <= m.days_in_month) {
          const wd = new Date(m.year, m.month - 1, d).getDay();
          if (wd === 0 || wd === 6) {
            cDay.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F4F8' } };
          }
        } else {
          cDay.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE5E7EB' } };
        }
        cDay.alignment = { horizontal: 'center', vertical: 'middle' };
        cDay.border = thinBorder;
      }

      const cWork = ws.getCell(rNum, 34);
      cWork.value = {
        formula: `COUNTIF(C${rNum}:AG${rNum},"X")+COUNTIF(C${rNum}:AG${rNum},"CT")`,
        result: activeDays.length,
      };
      cWork.font = { name: 'Times New Roman', size: 9 };
      cWork.alignment = { horizontal: 'center', vertical: 'middle' };
      cWork.border = thinBorder;

      const cOff = ws.getCell(rNum, 35);
      cOff.value = {
        formula: `COUNTIF(C${rNum}:AG${rNum},"P")+COUNTIF(C${rNum}:AG${rNum},"Ô")+COUNTIF(C${rNum}:AG${rNum},"K")+COUNTIF(C${rNum}:AG${rNum},"L")`,
        result: 0,
      };
      cOff.font = { name: 'Times New Roman', size: 9 };
      cOff.alignment = { horizontal: 'center', vertical: 'middle' };
      cOff.border = thinBorder;

      const cTotal = ws.getCell(rNum, 36);
      cTotal.value = {
        formula: `AH${rNum}`,
        result: activeDays.length,
      };
      cTotal.font = { name: 'Times New Roman', size: 9, bold: true };
      cTotal.alignment = { horizontal: 'center', vertical: 'middle' };
      cTotal.border = thinBorder;

      const isDupName = (nameCounts.get(s.ho_ten.trim().toLowerCase()) || 0) > 1;
      const cNote1 = ws.getCell(rNum, 37);
      cNote1.value = isDupName ? `${s.khoa} (CCHN: ${code})` : s.khoa || null;
      cNote1.font = { name: 'Times New Roman', size: 9 };
      cNote1.alignment = { horizontal: 'left', vertical: 'middle' };
      cNote1.border = thinBorder;

      const cNote2 = ws.getCell(rNum, 38);
      cNote2.value = null;
      cNote2.font = { name: 'Times New Roman', size: 9 };
      cNote2.alignment = { horizontal: 'left', vertical: 'middle' };
      cNote2.border = thinBorder;
    });

    const footerStart = startRow + targetStaff.length + 1;
    const legendCell = ws.getCell(footerStart, 1);
    legendCell.value =
      'KÝ HIỆU: X - Có đi làm; CT - Công tác; P - Nghỉ phép; Ô - Nghỉ ốm; K - Nghỉ không phép; L - Nghỉ lễ, Tết.';
    legendCell.font = { name: 'Times New Roman', size: 10, italic: true };

    const signRow = footerStart + 2;
    ws.mergeCells(signRow, 2, signRow, 10);
    const s1 = ws.getCell(signRow, 2);
    s1.value = 'NGƯỜI CHẤM CÔNG';
    s1.font = { name: 'Times New Roman', size: 11, bold: true };
    s1.alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells(signRow, 25, signRow, 36);
    const s2 = ws.getCell(signRow, 25);
    s2.value = 'THỦ TRƯỞNG ĐƠN VỊ';
    s2.font = { name: 'Times New Roman', size: 11, bold: true };
    s2.alignment = { horizontal: 'center', vertical: 'middle' };

    const noteRow = signRow + 4;
    ws.mergeCells(noteRow, 2, noteRow, 10);
    const n1 = ws.getCell(noteRow, 2);
    n1.value = '(Ký, ghi rõ họ tên)';
    n1.font = { name: 'Calibri', size: 11 };
    n1.alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells(noteRow, 25, noteRow, 36);
    const n2 = ws.getCell(noteRow, 25);
    n2.value = '(Ký, ghi rõ họ tên)';
    n2.font = { name: 'Calibri', size: 11 };
    n2.alignment = { horizontal: 'center', vertical: 'middle' };

    ws.getColumn(1).width = 6;
    ws.getColumn(2).width = 26;
    for (let d = 1; d <= 31; d++) {
      ws.getColumn(2 + d).width = 3.8;
    }
    ws.getColumn(34).width = 10;
    ws.getColumn(35).width = 11;
    ws.getColumn(36).width = 10;
    ws.getColumn(37).width = 24;
    ws.getColumn(38).width = 24;
  }

  // 2. Create Danh_muc_CCHN sheet (STT | Họ và tên | Số CCHN | khoa)
  const wsDm = wb.addWorksheet('Danh_muc_CCHN');
  const dmHeaders = ['STT', 'Họ và tên', 'Số giấy phép hành nghề / số chứng chỉ hành nghề', 'khoa'];
  wsDm.getRow(1).height = 26;
  dmHeaders.forEach((hText, idx) => {
    const col = idx + 1;
    const cell = wsDm.getCell(1, col);
    cell.value = hText;
    cell.font = { name: 'Times New Roman', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = thinBorder;
  });

  targetStaff.forEach((s, idx) => {
    const rNum = idx + 2;
    wsDm.getRow(rNum).height = 18;

    const c1 = wsDm.getCell(rNum, 1);
    c1.value = selectedKhoaFilter === 'ALL' ? s.stt : idx + 1;
    c1.font = { name: 'Times New Roman', size: 10 };
    c1.alignment = { horizontal: 'center', vertical: 'middle' };
    c1.border = thinBorder;

    const c2 = wsDm.getCell(rNum, 2);
    c2.value = s.ho_ten;
    c2.font = { name: 'Times New Roman', size: 10, bold: true };
    c2.alignment = { horizontal: 'left', vertical: 'middle' };
    c2.border = thinBorder;

    const c3 = wsDm.getCell(rNum, 3);
    c3.value = normalizeCchn(s.cchn);
    c3.font = { name: 'Times New Roman', size: 10 };
    c3.alignment = { horizontal: 'center', vertical: 'middle' };
    c3.border = thinBorder;

    const c4 = wsDm.getCell(rNum, 4);
    c4.value = s.khoa || '';
    c4.font = { name: 'Times New Roman', size: 10 };
    c4.alignment = { horizontal: 'center', vertical: 'middle' };
    c4.border = thinBorder;
  });

  wsDm.getColumn(1).width = 8;
  wsDm.getColumn(2).width = 30;
  wsDm.getColumn(3).width = 28;
  wsDm.getColumn(4).width = 24;

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const monthSuffix = result.months.map((m) => `T${m.month < 10 ? '0' + m.month : m.month}_${m.year}`).join('_');
  const cleanKhoaSlug =
    selectedKhoaFilter === 'ALL'
      ? ''
      : '_' +
        selectedKhoaFilter
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '')
          .replace(/Đ/g, 'D')
          .replace(/đ/g, 'd')
          .replace(/[^a-zA-Z0-9]+/g, '_');
  a.href = url;
  a.download = `Bang_cham_cong_XML3_${monthSuffix || 'Ket_qua'}${cleanKhoaSlug}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
