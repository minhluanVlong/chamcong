import React, { useState, useMemo, useRef } from 'react';
import {
  FileSpreadsheet,
  Search,
  AlertTriangle,
  CheckCircle2,
  Calendar,
  Users,
  Download,
  Plus,
  Trash2,
  Eye,
  X,
  ClipboardCheck,
  ShieldCheck,
  Upload,
  RefreshCw,
  FileCheck2,
  AlertOctagon,
  UserPlus,
  Building2,
  Filter
} from 'lucide-react';
import rawReconciliationData from './data/reconciliationData.json';
import {
  StaffDirectoryItem,
  EvidenceItem,
  RawXml3Row,
  ReconciliationResult,
  MonthAttendanceData,
  parseCchnExcelFile,
  parseXml3ExcelFile,
  runXml3Reconciliation,
  exportAttendanceWorkbookToExcel,
  normalizeCchn,
} from './utils/excelProcessor';

const DOW_LABELS = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];

function getDayOfWeekLabel(
  year: number,
  month: number,
  day: number,
  maxDays: number
): { label: string; isWeekend: boolean; isInvalid: boolean } {
  if (day > maxDays) {
    return { label: '-', isWeekend: false, isInvalid: true };
  }
  const date = new Date(year, month - 1, day);
  const wd = date.getDay();
  return {
    label: DOW_LABELS[wd],
    isWeekend: wd === 0 || wd === 6,
    isInvalid: false,
  };
}

function formatNgayYL(raw: string): string {
  if (!raw || raw.length < 8) return raw;
  const y = raw.slice(0, 4);
  const m = raw.slice(4, 6);
  const d = raw.slice(6, 8);
  if (raw.length >= 12) {
    const hh = raw.slice(8, 10);
    const mm = raw.slice(10, 12);
    return `${d}/${m}/${y} ${hh}:${mm}`;
  }
  return `${d}/${m}/${y}`;
}

function buildInitialReconciliationResult(): {
  initialStaff: StaffDirectoryItem[];
  initialResult: ReconciliationResult;
} {
  const initialStaff: StaffDirectoryItem[] = rawReconciliationData.staff.map((s) => ({
    stt: s.stt,
    ho_ten: s.ho_ten,
    cchn: s.cchn,
    khoa: (s as { khoa?: string }).khoa || 'Chưa phân khoa',
  }));

  const staffDays11: Record<string, number[]> = {};
  const staffDays12: Record<string, number[]> = {};
  const staffEv11: Record<string, Record<string, EvidenceItem[]>> = {};
  const staffEv12: Record<string, Record<string, EvidenceItem[]>> = {};

  rawReconciliationData.staff.forEach((s) => {
    staffDays11[s.cchn] = s.days_11_2026;
    staffDays12[s.cchn] = s.days_12_2026;
    const ev11: Record<string, EvidenceItem[]> = {};
    Object.entries(s.evidence_11_2026 || {}).forEach(([k, v]) => {
      if (v) ev11[k] = v as EvidenceItem[];
    });
    const ev12: Record<string, EvidenceItem[]> = {};
    Object.entries(s.evidence_12_2026 || {}).forEach(([k, v]) => {
      if (v) ev12[k] = v as EvidenceItem[];
    });
    staffEv11[s.cchn] = ev11;
    staffEv12[s.cchn] = ev12;
  });

  const months: MonthAttendanceData[] = [
    {
      key: '11_2026',
      sheet_name: 'Cham_cong_T11_2026',
      label: 'Tháng 11/2026',
      year: 2026,
      month: 11,
      days_in_month: 30,
      xml3_rows_count: 974,
      active_staff_count: 47,
      total_work_days_x: 157,
      active_date_range: '20/11/2026 – 30/11/2026',
      staffDays: staffDays11,
      staffEvidence: staffEv11,
    },
    {
      key: '12_2026',
      sheet_name: 'Cham_cong_T12_2026',
      label: 'Tháng 12/2026',
      year: 2026,
      month: 12,
      days_in_month: 31,
      xml3_rows_count: 1280,
      active_staff_count: 51,
      total_work_days_x: 197,
      active_date_range: '01/12/2026 – 09/12/2026',
      staffDays: staffDays12,
      staffEvidence: staffEv12,
    },
  ];

  const initialResult: ReconciliationResult = {
    sourceFileName: 'XML3 MẪU (Dữ liệu mẫu đã nạp sẵn - 2.254 dòng)',
    cchnSourceFileName: 'SỐ CCHN-GPHN (1) (82 nhân sự - 7 Khoa/Phòng)',
    totalXml3Rows: 2254,
    validXml3Rows: 2254,
    dateMin: '20/11/2026 (202611200742)',
    dateMax: '09/12/2026 (202612090943)',
    uniqueCchnInXml3: 52,
    unknownCchnList: [],
    invalidDateRows: [],
    duplicateNameWarnings: [
      {
        ho_ten: 'Nguyễn Thị Hồng Cẩm',
        entries: [
          { stt: 3, cchn: '0002668/BTR-CCHN', khoa: 'Phòng KHTH' },
          { stt: 35, cchn: '0006593/BTR-CCHN', khoa: 'Khoa Nội Nhi Nhiễm' },
        ],
      },
    ],
    ngayYlVsThDiffCount: 197,
    blankNguoiThucHienCount: 1365,
    repeatedInSameCellCount: 308,
    months,
    hasSuspiciousPoints: false,
  };

  return { initialStaff, initialResult };
}

export default function App() {
  const { initialStaff, initialResult } = useMemo(() => buildInitialReconciliationResult(), []);

  // Navigation: 'report' | 'cchn' | monthKey (e.g. '11_2026')
  const [activeView, setActiveView] = useState<string>('report');
  const [staffDirectory, setStaffDirectory] = useState<StaffDirectoryItem[]>(initialStaff);
  const [uploadedXml3Rows, setUploadedXml3Rows] = useState<RawXml3Row[] | null>(null);
  const [xml3FileName, setXml3FileName] = useState<string>(initialResult.sourceFileName);
  const [cchnFileName, setCchnFileName] = useState<string>(initialResult.cchnSourceFileName);
  const [reconciliationResult, setReconciliationResult] = useState<ReconciliationResult>(initialResult);

  // Department (Khoa/Phòng) filter state ('ALL' or specific department name)
  const [selectedKhoa, setSelectedKhoa] = useState<string>('ALL');

  // Loading / error states
  const [isProcessing, setIsProcessing] = useState(false);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [uploadSuccessBanner, setUploadSuccessBanner] = useState<string | null>(null);

  // Approval gate when anomalies / unknown CCHN codes are detected
  const [anomalyConfirmed, setAnomalyConfirmed] = useState<boolean>(false);
  const [quickAddNames, setQuickAddNames] = useState<Record<string, string>>({});
  const [quickAddKhoas, setQuickAddKhoas] = useState<Record<string, string>>({});

  // Search & filter in sheets
  const [searchQuery, setSearchQuery] = useState('');
  const [filterMode, setFilterMode] = useState<'all' | 'active' | 'inactive'>('all');

  // Manual add/remove in Danh_muc_CCHN
  const [newName, setNewName] = useState('');
  const [newCchn, setNewCchn] = useState('');
  const [newKhoa, setNewKhoa] = useState('KB HSCC');
  const [directoryMessage, setDirectoryMessage] = useState<string | null>(null);

  // Selected cell evidence modal
  const [selectedCell, setSelectedCell] = useState<{
    staff: StaffDirectoryItem;
    monthLabel: string;
    day: number;
    evidence: EvidenceItem[];
  } | null>(null);

  const xml3InputRef = useRef<HTMLInputElement | null>(null);
  const cchnInputRef = useRef<HTMLInputElement | null>(null);

  // Distinct Khoa/Phòng list preserving appearance order
  const khoaList = useMemo(() => {
    const seen = new Set<string>();
    const list: { name: string; count: number }[] = [];
    const counts: Record<string, number> = {};
    staffDirectory.forEach((s) => {
      const k = s.khoa || 'Chưa phân khoa';
      counts[k] = (counts[k] || 0) + 1;
      if (!seen.has(k)) {
        seen.add(k);
        list.push({ name: k, count: 0 });
      }
    });
    return list.map((item) => ({ ...item, count: counts[item.name] || 0 }));
  }, [staffDirectory]);

  const recomputeWithDirectory = (newDirectory: StaffDirectoryItem[], newCchnLabel?: string) => {
    const cchnLabel = newCchnLabel || cchnFileName;
    if (uploadedXml3Rows && uploadedXml3Rows.length > 0) {
      const res = runXml3Reconciliation(uploadedXml3Rows, newDirectory, xml3FileName, cchnLabel);
      setReconciliationResult(res);
      setAnomalyConfirmed(!res.hasSuspiciousPoints);
    } else {
      const updatedMonths = reconciliationResult.months.map((m) => {
        let activeCount = 0;
        let totalX = 0;
        const nextStaffDays = { ...m.staffDays };
        newDirectory.forEach((s) => {
          const code = normalizeCchn(s.cchn);
          const dArr = nextStaffDays[code] || [];
          nextStaffDays[code] = dArr;
          if (dArr.length > 0) {
            activeCount++;
            totalX += dArr.length;
          }
        });
        return {
          ...m,
          active_staff_count: activeCount,
          total_work_days_x: totalX,
          staffDays: nextStaffDays,
        };
      });
      setReconciliationResult({
        ...reconciliationResult,
        cchnSourceFileName: cchnLabel,
        months: updatedMonths,
      });
    }
  };

  // Handle XML3 Excel Upload
  const handleXml3FileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsProcessing(true);
    setUploadError(null);
    setUploadSuccessBanner(null);

    try {
      const { rows, sheetName } = await parseXml3ExcelFile(file);
      const label = `${file.name} (Sheet: ${sheetName} - ${rows.length.toLocaleString('vi-VN')} dòng)`;
      setUploadedXml3Rows(rows);
      setXml3FileName(label);

      const res = runXml3Reconciliation(rows, staffDirectory, label, cchnFileName);
      setReconciliationResult(res);
      setAnomalyConfirmed(!res.hasSuspiciousPoints);
      setActiveView('report');
      setUploadSuccessBanner(
        `Đã đọc và đối soát thành công ${rows.length.toLocaleString('vi-VN')} dòng từ file Excel "${file.name}"! Phát hiện ${res.months.length} tháng dữ liệu (${res.months.map((m) => m.sheet_name).join(', ')}).`
      );
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Lỗi không xác định khi đọc file Excel XML3.');
    } finally {
      setIsProcessing(false);
      if (xml3InputRef.current) xml3InputRef.current.value = '';
    }
  };

  // Handle CCHN Directory Excel Upload
  const handleCchnFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsProcessing(true);
    setUploadError(null);
    setUploadSuccessBanner(null);

    try {
      const { staff, sheetName } = await parseCchnExcelFile(file);
      const label = `${file.name} (Sheet: ${sheetName} - ${staff.length} nhân sự)`;
      setStaffDirectory(staff);
      setCchnFileName(label);
      setSelectedKhoa('ALL');
      recomputeWithDirectory(staff, label);
      setUploadSuccessBanner(
        `Đã nạp thành công danh mục ${staff.length} nhân sự từ file Excel "${file.name}" và cập nhật lại toàn bộ bảng đối soát!`
      );
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Lỗi không xác định khi đọc file Excel Danh mục CCHN.');
    } finally {
      setIsProcessing(false);
      if (cchnInputRef.current) cchnInputRef.current.value = '';
    }
  };

  // Quick-add an unknown CCHN found in XML3
  const handleQuickAddUnknownCchn = (cchnCode: string) => {
    const inputName = (quickAddNames[cchnCode] || '').trim();
    const inputKhoa = (quickAddKhoas[cchnCode] || 'KB HSCC').trim();
    if (!inputName) {
      setUploadError(`Vui lòng nhập Họ và tên cho mã CCHN "${cchnCode}" trước khi bấm Bổ sung.`);
      return;
    }
    setUploadError(null);
    const nextStt = staffDirectory.length > 0 ? Math.max(...staffDirectory.map((s) => s.stt)) + 1 : 1;
    const updatedDir: StaffDirectoryItem[] = [
      ...staffDirectory,
      { stt: nextStt, ho_ten: inputName, cchn: normalizeCchn(cchnCode), khoa: inputKhoa },
    ];
    setStaffDirectory(updatedDir);
    recomputeWithDirectory(updatedDir, `${cchnFileName} (+Bổ sung)`);
    setQuickAddNames((prev) => {
      const copy = { ...prev };
      delete copy[cchnCode];
      return copy;
    });
  };

  // Export .xlsx (either ALL or filtered by selectedKhoa)
  const handleExportExcel = async (khoaFilterToExport: string = 'ALL') => {
    if (reconciliationResult.hasSuspiciousPoints && !anomalyConfirmed) {
      setActiveView('report');
      setUploadError(
        'Phát hiện mã CCHN lạ hoặc dòng sai định dạng ngày! Vui lòng kiểm tra mục Cảnh Báo bên dưới và bấm "Xác nhận & Cho phép xuất file Excel" hoặc bổ sung mã CCHN còn thiếu.'
      );
      return;
    }
    setIsProcessing(true);
    try {
      await exportAttendanceWorkbookToExcel(reconciliationResult, staffDirectory, khoaFilterToExport);
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Lỗi khi tạo file Excel.');
    } finally {
      setIsProcessing(false);
    }
  };

  const duplicateNames = useMemo(() => {
    const counts: Record<string, number> = {};
    staffDirectory.forEach((s) => {
      const key = s.ho_ten.trim().toLowerCase();
      counts[key] = (counts[key] || 0) + 1;
    });
    return counts;
  }, [staffDirectory]);

  const activeMonthData = useMemo(() => {
    return reconciliationResult.months.find((m) => m.key === activeView) || null;
  }, [reconciliationResult.months, activeView]);

  // Staff filtered by Khoa/Phòng first
  const khoaFilteredStaff = useMemo(() => {
    if (selectedKhoa === 'ALL') return staffDirectory;
    return staffDirectory.filter((s) => s.khoa === selectedKhoa);
  }, [staffDirectory, selectedKhoa]);

  // Then filtered by search query and active/inactive mode
  const filteredStaff = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return khoaFilteredStaff.filter((s) => {
      const matchQuery =
        !q ||
        s.ho_ten.toLowerCase().includes(q) ||
        s.cchn.toLowerCase().includes(q) ||
        s.khoa.toLowerCase().includes(q) ||
        String(s.stt) === q;

      if (!matchQuery) return false;

      if (activeMonthData) {
        const days = activeMonthData.staffDays[normalizeCchn(s.cchn)] || [];
        if (filterMode === 'active') return days.length > 0;
        if (filterMode === 'inactive') return days.length === 0;
      } else if (activeView === 'cchn') {
        const totalAllMonths = reconciliationResult.months.reduce((acc, m) => {
          return acc + (m.staffDays[normalizeCchn(s.cchn)]?.length || 0);
        }, 0);
        if (filterMode === 'active') return totalAllMonths > 0;
        if (filterMode === 'inactive') return totalAllMonths === 0;
      }
      return true;
    });
  }, [khoaFilteredStaff, searchQuery, filterMode, activeMonthData, activeView, reconciliationResult.months]);

  // Statistics for the current month & current Khoa/Phòng filter
  const currentMonthKhoaStats = useMemo(() => {
    if (!activeMonthData) return { totalStaff: khoaFilteredStaff.length, activeStaff: 0, totalWorkDays: 0 };
    let activeStaff = 0;
    let totalWorkDays = 0;
    khoaFilteredStaff.forEach((s) => {
      const d = activeMonthData.staffDays[normalizeCchn(s.cchn)] || [];
      if (d.length > 0) {
        activeStaff++;
        totalWorkDays += d.length;
      }
    });
    return { totalStaff: khoaFilteredStaff.length, activeStaff, totalWorkDays };
  }, [activeMonthData, khoaFilteredStaff]);

  const handleAddStaffManual = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanName = newName.trim();
    const cleanCchn = normalizeCchn(newCchn);
    const cleanKhoa = newKhoa.trim() || 'Chưa phân khoa';
    if (!cleanName || !cleanCchn) return;

    if (staffDirectory.some((s) => normalizeCchn(s.cchn) === cleanCchn)) {
      setDirectoryMessage(`Mã CCHN "${cleanCchn}" đã tồn tại trong danh mục!`);
      return;
    }

    const nextStt = staffDirectory.length > 0 ? Math.max(...staffDirectory.map((s) => s.stt)) + 1 : 1;
    const updated = [...staffDirectory, { stt: nextStt, ho_ten: cleanName, cchn: cleanCchn, khoa: cleanKhoa }];
    setStaffDirectory(updated);
    recomputeWithDirectory(updated);
    setNewName('');
    setNewCchn('');
    setDirectoryMessage(
      `Đã thêm nhân sự: STT ${nextStt} - ${cleanName} (${cleanCchn}) thuộc [${cleanKhoa}] và cập nhật đối soát.`
    );
  };

  const handleRemoveStaffManual = (cchnToRemove: string, name: string) => {
    const updated = staffDirectory.filter((s) => normalizeCchn(s.cchn) !== normalizeCchn(cchnToRemove));
    setStaffDirectory(updated);
    recomputeWithDirectory(updated);
    setDirectoryMessage(`Đã xóa nhân sự "${name}" (${cchnToRemove}) khỏi danh mục và cập nhật bảng đối soát.`);
  };

  const handleResetToUpdated82Staff = () => {
    setStaffDirectory(initialStaff);
    setSelectedKhoa('ALL');
    recomputeWithDirectory(initialStaff, initialResult.cchnSourceFileName);
    setDirectoryMessage('Đã khôi phục danh mục chuẩn 82 nhân sự (7 Khoa/Phòng) từ file SỐ CCHN-GPHN (1).pdf.');
  };

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 text-slate-900">
      {/* Top Header Bar */}
      <header className="h-14 bg-white border-b border-slate-200 px-6 flex items-center justify-between sticky top-0 z-30">
        <div className="flex items-center gap-3 min-w-0">
          <div className="w-8 h-8 bg-[#1F4E78] text-white flex items-center justify-center font-mono font-bold text-xs tracking-wider shrink-0">
            XML3
          </div>
          <nav className="flex items-center gap-2 text-sm truncate">
            <span className="text-slate-500 font-medium">Chấm Công Y Tế</span>
            <span className="text-slate-300">/</span>
            <span className="text-slate-500 font-medium">
              {selectedKhoa === 'ALL' ? `Toàn Viện (${staffDirectory.length} nhân sự)` : selectedKhoa}
            </span>
            <span className="text-slate-300">/</span>
            <span className="text-slate-900 font-semibold truncate">{xml3FileName}</span>
          </nav>
        </div>

        <div className="flex items-center gap-2.5 shrink-0">
          <button
            onClick={() => xml3InputRef.current?.click()}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Upload className="w-3.5 h-3.5 text-[#1F4E78]" />
            Tải Lên File Excel XML3
          </button>

          {selectedKhoa !== 'ALL' && (
            <button
              onClick={() => handleExportExcel(selectedKhoa)}
              disabled={isProcessing}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 bg-emerald-700 hover:bg-emerald-800 disabled:opacity-50 text-white text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              Xuất Excel Khoa: {selectedKhoa}
            </button>
          )}

          <button
            onClick={() => handleExportExcel('ALL')}
            disabled={isProcessing}
            className="inline-flex items-center gap-2 px-4 py-2 bg-[#1F4E78] hover:bg-[#163A5B] disabled:opacity-50 text-white text-xs font-semibold tracking-wide transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="w-4 h-4" />
            Xuất Excel Toàn Viện (.xlsx)
          </button>
        </div>
      </header>

      {/* Main Workspace */}
      <div className="flex-1 flex overflow-hidden">
        {/* Left Sidebar Navigation (264px) */}
        <aside className="w-66 bg-white border-r border-slate-200 flex flex-col justify-between shrink-0 select-none overflow-y-auto">
          <div className="p-4 space-y-5">
            <div>
              <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-400 px-3 mb-2">
                Nhập Liệu & Đối Soát
              </div>
              <button
                onClick={() => setActiveView('report')}
                className={`w-full flex items-center justify-between px-3 py-2.5 text-xs font-medium transition-colors cursor-pointer ${
                  activeView === 'report' ? 'bg-slate-900 text-white' : 'text-slate-700 hover:bg-slate-100'
                }`}
              >
                <span className="flex items-center gap-2.5">
                  <ClipboardCheck className="w-4 h-4" />
                  Tải File Excel & Báo Cáo
                </span>
                {reconciliationResult.hasSuspiciousPoints && !anomalyConfirmed ? (
                  <span className="font-mono text-[10px] bg-amber-500 text-slate-950 font-bold px-1.5 py-0.5">
                    CẦN DUYỆT
                  </span>
                ) : (
                  <span className="font-mono text-[11px] opacity-80">100%</span>
                )}
              </button>
            </div>

            <div>
              <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-400 px-3 mb-2">
                Các Sheet Chấm Công ({reconciliationResult.months.length})
              </div>
              <div className="space-y-1">
                {reconciliationResult.months.map((m) => (
                  <button
                    key={m.key}
                    onClick={() => setActiveView(m.key)}
                    className={`w-full flex items-center justify-between px-3 py-2.5 text-xs font-medium transition-colors cursor-pointer ${
                      activeView === m.key ? 'bg-[#1F4E78] text-white' : 'text-slate-700 hover:bg-slate-100'
                    }`}
                  >
                    <span className="flex items-center gap-2.5 truncate">
                      <FileSpreadsheet className="w-4 h-4 shrink-0" />
                      <span className="truncate">{m.sheet_name}</span>
                    </span>
                    <span className="font-mono text-[11px] opacity-90 shrink-0">
                      {m.active_staff_count}/{staffDirectory.length}
                    </span>
                  </button>
                ))}
              </div>
            </div>

            <div>
              <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-400 px-3 mb-2">
                Sheet Danh Mục Đi Kèm
              </div>
              <button
                onClick={() => setActiveView('cchn')}
                className={`w-full flex items-center justify-between px-3 py-2.5 text-xs font-medium transition-colors cursor-pointer ${
                  activeView === 'cchn' ? 'bg-[#1F4E78] text-white' : 'text-slate-700 hover:bg-slate-100'
                }`}
              >
                <span className="flex items-center gap-2.5">
                  <Users className="w-4 h-4" />
                  Danh_muc_CCHN
                </span>
                <span className="font-mono text-[11px] opacity-90">{staffDirectory.length}</span>
              </button>
            </div>

            {/* Sidebar Quick Filter by Khoa / Phòng */}
            <div className="pt-2 border-t border-slate-200">
              <div className="flex items-center justify-between px-3 mb-2">
                <span className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                  Lọc Theo Khoa / Phòng
                </span>
                {selectedKhoa !== 'ALL' && (
                  <button
                    onClick={() => setSelectedKhoa('ALL')}
                    className="text-[10px] font-semibold text-[#1F4E78] hover:underline cursor-pointer"
                  >
                    Bỏ lọc
                  </button>
                )}
              </div>
              <div className="space-y-0.5">
                <button
                  onClick={() => setSelectedKhoa('ALL')}
                  className={`w-full flex items-center justify-between px-3 py-1.5 text-xs transition-colors cursor-pointer ${
                    selectedKhoa === 'ALL'
                      ? 'bg-sky-50 text-[#1F4E78] font-bold border-l-2 border-[#1F4E78]'
                      : 'text-slate-600 hover:bg-slate-100'
                  }`}
                >
                  <span className="truncate">Tất cả Khoa/Phòng</span>
                  <span className="font-mono text-[11px]">{staffDirectory.length}</span>
                </button>
                {khoaList.map((k) => (
                  <button
                    key={k.name}
                    onClick={() => {
                      setSelectedKhoa(k.name);
                      if (activeView === 'report' && reconciliationResult.months.length > 0) {
                        setActiveView(reconciliationResult.months[0].key);
                      }
                    }}
                    className={`w-full flex items-center justify-between px-3 py-1.5 text-xs transition-colors cursor-pointer ${
                      selectedKhoa === k.name
                        ? 'bg-sky-50 text-[#1F4E78] font-bold border-l-2 border-[#1F4E78]'
                        : 'text-slate-600 hover:bg-slate-100'
                    }`}
                  >
                    <span className="truncate">{k.name}</span>
                    <span className="font-mono text-[11px]">{k.count}</span>
                  </button>
                ))}
              </div>
            </div>
          </div>

          <div className="p-4 border-t border-slate-200 bg-slate-50/70 space-y-1.5">
            <div className="flex items-center gap-2 text-xs font-semibold text-slate-800">
              <ShieldCheck className="w-4 h-4 text-emerald-700 shrink-0" />
              Đã Cập Nhật 82 Nhân Sự
            </div>
            <p className="text-[11px] text-slate-600 leading-relaxed">
              Đã nạp file <code className="font-mono">SỐ CCHN-GPHN (1)</code> gồm 82 nhân sự chia theo 7 Khoa/Phòng.
            </p>
          </div>
        </aside>

        {/* Main Content Viewport */}
        <main className="flex-1 overflow-y-auto p-6 space-y-6">
          {/* Hidden File Inputs */}
          <input
            ref={xml3InputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleXml3FileUpload}
            className="hidden"
          />
          <input
            ref={cchnInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleCchnFileUpload}
            className="hidden"
          />

          {/* Alerts */}
          {uploadError && (
            <div className="max-w-6xl bg-red-50 border border-red-300 p-4 flex items-start justify-between gap-3 text-xs text-red-900">
              <div className="flex items-start gap-2.5">
                <AlertOctagon className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
                <div>
                  <div className="font-bold">Thông báo kiểm tra dữ liệu:</div>
                  <div className="mt-0.5">{uploadError}</div>
                </div>
              </div>
              <button onClick={() => setUploadError(null)} className="text-red-700 hover:text-red-950 cursor-pointer">
                <X className="w-4 h-4" />
              </button>
            </div>
          )}

          {uploadSuccessBanner && (
            <div className="max-w-6xl bg-emerald-50 border border-emerald-300 p-4 flex items-start justify-between gap-3 text-xs text-emerald-950">
              <div className="flex items-start gap-2.5">
                <FileCheck2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
                <div>
                  <div className="font-bold">Đã xử lý file Excel tải lên thành công:</div>
                  <div className="mt-0.5">{uploadSuccessBanner}</div>
                </div>
              </div>
              <button
                onClick={() => setUploadSuccessBanner(null)}
                className="text-emerald-700 hover:text-emerald-950 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          )}

          {/* VIEW 1: EXCEL UPLOAD & RECONCILIATION REPORT */}
          {activeView === 'report' && (
            <div className="max-w-6xl space-y-6">
              {/* EXCEL UPLOAD PANEL */}
              <div className="bg-white border border-slate-200 p-5 space-y-4">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b border-slate-200 pb-3.5">
                  <div>
                    <h1 className="text-base font-bold text-slate-900 flex items-center gap-2">
                      <Upload className="w-4 h-4 text-[#1F4E78]" />
                      Tải Lên File Excel Dữ Liệu Đầu Vào (.xlsx, .xls, .csv)
                    </h1>
                    <p className="text-xs text-slate-600 mt-0.5">
                      Danh mục hiện tại đã được cập nhật theo file <strong>SỐ CCHN-GPHN (1)</strong> (82 nhân sự kèm cột{' '}
                      <code className="font-mono font-semibold">khoa</code>). Hãy tải lên file Excel XML3 của bạn để chạy đối soát.
                    </p>
                  </div>
                  {isProcessing && (
                    <div className="inline-flex items-center gap-2 text-xs font-semibold text-[#1F4E78]">
                      <RefreshCw className="w-4 h-4 animate-spin" />
                      Đang xử lý dữ liệu Excel...
                    </div>
                  )}
                </div>

                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  {/* Card 1: Upload XML3 Excel */}
                  <div
                    onClick={() => xml3InputRef.current?.click()}
                    className="border-2 border-dashed border-sky-300 hover:border-[#1F4E78] bg-sky-50/40 hover:bg-sky-50/80 p-5 transition-colors cursor-pointer flex flex-col justify-between gap-3"
                  >
                    <div className="space-y-1.5">
                      <div className="flex items-center justify-between">
                        <span className="text-xs font-mono font-bold uppercase text-[#1F4E78]">
                          1. FILE DỮ LIỆU KCB XML3 (BẮT BUỘC)
                        </span>
                        <span className="text-[11px] font-mono text-slate-500">.xlsx / .xls / .csv</span>
                      </div>
                      <div className="text-sm font-bold text-slate-900">
                        Bấm vào đây để chọn file Excel XML3 từ máy tính
                      </div>
                      <p className="text-xs text-slate-600">
                        Tự động đọc 3 cột <code className="font-mono font-semibold">NGAY_YL</code>,{' '}
                        <code className="font-mono font-semibold">MA_BAC_SI</code>,{' '}
                        <code className="font-mono font-semibold">NGUOI_THUC_HIEN</code> và tách sheet theo từng tháng.
                      </p>
                    </div>
                    <div className="pt-2 border-t border-sky-200/80 flex items-center justify-between text-xs">
                      <span className="text-slate-600 truncate max-w-[70%]">
                        Đang nạp: <strong className="text-slate-900">{xml3FileName}</strong>
                      </span>
                      <span className="font-semibold text-[#1F4E78] underline shrink-0">Chọn file XML3 khác</span>
                    </div>
                  </div>

                  {/* Card 2: Upload Danh mục CCHN Excel */}
                  <div
                    onClick={() => cchnInputRef.current?.click()}
                    className="border-2 border-dashed border-slate-300 hover:border-[#1F4E78] bg-slate-50/60 hover:bg-slate-100/70 p-5 transition-colors cursor-pointer flex flex-col justify-between gap-3"
                  >
                    <div className="space-y-1.5">
                      <div className="flex items-center justify-between">
                        <span className="text-xs font-mono font-bold uppercase text-slate-700">
                          2. FILE DANH MỤC NHÂN SỰ CCHN & KHOA (TÙY CHỌN)
                        </span>
                        <span className="text-[11px] font-mono text-slate-500">.xlsx / .xls / .csv</span>
                      </div>
                      <div className="text-sm font-bold text-slate-900">
                        Đã nạp sẵn 82 nhân sự & 7 Khoa/Phòng (Bấm nếu muốn thay bằng file Excel khác)
                      </div>
                      <p className="text-xs text-slate-600">
                        Tự động nhận diện các cột: <code className="font-mono font-semibold">STT</code>,{' '}
                        <code className="font-mono font-semibold">Họ và tên</code>,{' '}
                        <code className="font-mono font-semibold">Số CCHN</code>, và{' '}
                        <code className="font-mono font-semibold">khoa</code>.
                      </p>
                    </div>
                    <div className="pt-2 border-t border-slate-200 flex items-center justify-between text-xs">
                      <span className="text-slate-600 truncate max-w-[70%]">
                        Đang nạp: <strong className="text-slate-900">{cchnFileName}</strong>
                      </span>
                      <span className="font-semibold text-[#1F4E78] underline shrink-0">Thay file danh mục</span>
                    </div>
                  </div>
                </div>
              </div>

              {/* STOP-AND-ASK GATE WHEN UNKNOWN CCHN OR INVALID DATE IS DETECTED */}
              {reconciliationResult.hasSuspiciousPoints && (
                <div className="bg-amber-50 border-2 border-amber-400 p-5 space-y-4">
                  <div className="flex flex-col md:flex-row md:items-center justify-between gap-3 border-b border-amber-300 pb-3">
                    <div className="flex items-start gap-3">
                      <AlertTriangle className="w-6 h-6 text-amber-700 shrink-0 mt-0.5" />
                      <div>
                        <div className="text-xs font-mono font-bold uppercase text-amber-900">
                          TẠM DỪNG ĐỂ XÁC NHẬN THEO ĐÚNG QUY TẮC ĐỐI SOÁT
                        </div>
                        <h2 className="text-base font-bold text-slate-900">
                          Phát Hiện {reconciliationResult.unknownCchnList.length} Mã CCHN Lạ Chưa Có Trong Danh Mục &{' '}
                          {reconciliationResult.invalidDateRows.length} Dòng Lỗi Ngày
                        </h2>
                        <p className="text-xs text-slate-700 mt-0.5">
                          Vui lòng kiểm tra danh sách chi tiết bên dưới. Bạn có thể nhập Họ tên + Khoa/Phòng để bổ sung ngay mã CCHN thiếu vào danh mục, hoặc bấm xác nhận để xuất file Excel.
                        </p>
                      </div>
                    </div>

                    <button
                      onClick={() => {
                        setAnomalyConfirmed(true);
                        setUploadError(null);
                      }}
                      className={`px-4 py-2 text-xs font-bold shrink-0 cursor-pointer transition-colors ${
                        anomalyConfirmed
                          ? 'bg-emerald-700 text-white'
                          : 'bg-amber-700 hover:bg-amber-800 text-white'
                      }`}
                    >
                      {anomalyConfirmed
                        ? 'Đã Xác Nhận (Có Thể Xuất File)'
                        : 'Xác Nhận Bỏ Qua Mã Lạ & Cho Phép Xuất File'}
                    </button>
                  </div>

                  {reconciliationResult.unknownCchnList.length > 0 && (
                    <div className="space-y-2">
                      <div className="text-xs font-bold text-slate-900">
                        Danh sách mã CCHN xuất hiện trong file Excel XML3 nhưng chưa có trong Danh mục nhân sự:
                      </div>
                      <div className="bg-white border border-amber-300 overflow-x-auto">
                        <table className="w-full text-left border-collapse text-xs">
                          <thead>
                            <tr className="bg-amber-100/80 border-b border-amber-300 text-slate-800 font-semibold">
                              <th className="py-2 px-3">Mã CCHN Lạ Trong XML3</th>
                              <th className="py-2 px-3 text-right">Số Lần Xuất Hiện</th>
                              <th className="py-2 px-3">Cột Xuất Hiện</th>
                              <th className="py-2 px-3">Các Ngày Phát Sinh</th>
                              <th className="py-2 px-3">Bổ Sung Nhanh Vào Danh Mục</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-amber-200">
                            {reconciliationResult.unknownCchnList.map((u) => (
                              <tr key={u.cchn} className="hover:bg-amber-50/40">
                                <td className="py-2 px-3 font-mono font-bold text-red-700">{u.cchn}</td>
                                <td className="py-2 px-3 text-right font-mono tabular-nums font-bold">{u.count} dòng</td>
                                <td className="py-2 px-3 font-mono text-[11px]">{u.roles.join(', ')}</td>
                                <td className="py-2 px-3 font-mono text-[11px] max-w-xs truncate" title={u.days.join(', ')}>
                                  {u.days.join(', ')}
                                </td>
                                <td className="py-2 px-3">
                                  <div className="flex items-center gap-1.5">
                                    <input
                                      type="text"
                                      value={quickAddNames[u.cchn] || ''}
                                      onChange={(e) =>
                                        setQuickAddNames((prev) => ({ ...prev, [u.cchn]: e.target.value }))
                                      }
                                      placeholder="Nhập Họ và tên..."
                                      className="px-2 py-1 text-xs border border-slate-300 bg-white w-36 focus:outline-none focus:border-[#1F4E78]"
                                    />
                                    <input
                                      type="text"
                                      value={quickAddKhoas[u.cchn] ?? 'KB HSCC'}
                                      onChange={(e) =>
                                        setQuickAddKhoas((prev) => ({ ...prev, [u.cchn]: e.target.value }))
                                      }
                                      placeholder="Khoa/Phòng..."
                                      className="px-2 py-1 text-xs border border-slate-300 bg-white w-32 focus:outline-none focus:border-[#1F4E78]"
                                    />
                                    <button
                                      onClick={() => handleQuickAddUnknownCchn(u.cchn)}
                                      className="inline-flex items-center gap-1 px-2.5 py-1 bg-[#1F4E78] text-white text-[11px] font-semibold whitespace-nowrap cursor-pointer"
                                    >
                                      <UserPlus className="w-3 h-3" />
                                      Thêm & Chấm lại
                                    </button>
                                  </div>
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}
                </div>
              )}

              {/* 4 Key Metric Cards */}
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 bg-white border border-slate-200 divide-y sm:divide-y-0 sm:divide-x divide-slate-200">
                <div className="p-5 space-y-1">
                  <div className="text-xs font-medium text-slate-500">Tổng Số Dòng XML3 Đã Quét</div>
                  <div className="text-2xl font-bold font-mono tabular-nums text-slate-900">
                    {reconciliationResult.totalXml3Rows.toLocaleString('vi-VN')}{' '}
                    <span className="text-xs font-normal text-slate-500">dòng</span>
                  </div>
                  <div className="text-[11px] text-slate-500 font-mono">
                    Hợp lệ: {reconciliationResult.validXml3Rows.toLocaleString('vi-VN')} dòng
                  </div>
                </div>

                <div className="p-5 space-y-1">
                  <div className="text-xs font-medium text-slate-500">Danh Mục Nhân Sự & Khoa Phòng</div>
                  <div className="text-2xl font-bold font-mono tabular-nums text-slate-900">
                    {staffDirectory.length}{' '}
                    <span className="text-xs font-normal text-slate-500">nhân sự</span>
                  </div>
                  <div className="text-[11px] text-slate-500 font-mono">
                    Phân bổ trên {khoaList.length} Khoa / Phòng
                  </div>
                </div>

                <div className="p-5 space-y-1">
                  <div className="text-xs font-medium text-slate-500">Nhân Sự Có Ngày Công "X"</div>
                  <div className="text-xl font-bold font-mono tabular-nums text-[#1F4E78]">
                    {reconciliationResult.months
                      .map((m) => `T${m.month < 10 ? '0' + m.month : m.month}: ${m.active_staff_count}`)
                      .join(' | ')}
                  </div>
                  <div className="text-[11px] text-slate-500 font-mono">
                    Trên tổng {staffDirectory.length} nhân sự trong danh mục
                  </div>
                </div>

                <div className="p-5 space-y-1">
                  <div className="text-xs font-medium text-slate-500">Mã CCHN Lạ Chưa Có Trong Danh Mục</div>
                  <div
                    className={`text-2xl font-bold font-mono tabular-nums ${
                      reconciliationResult.unknownCchnList.length === 0 ? 'text-emerald-700' : 'text-amber-700'
                    }`}
                  >
                    {reconciliationResult.unknownCchnList.length}{' '}
                    <span className="text-xs font-normal text-slate-500">mã lạ</span>
                  </div>
                  <div className="text-[11px] text-emerald-700 font-medium">
                    100% ({reconciliationResult.uniqueCchnInXml3}/{reconciliationResult.uniqueCchnInXml3} mã) khớp danh mục
                  </div>
                </div>
              </div>

              {/* Department (Khoa / Phòng) Breakdown Table */}
              <div className="bg-white border border-slate-200">
                <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
                  <h2 className="text-sm font-bold text-slate-900 flex items-center gap-2">
                    <Building2 className="w-4 h-4 text-[#1F4E78]" />
                    1. Thống Kê & Lọc Nhanh Bảng Chấm Công Theo Khoa / Phòng ({khoaList.length} Khoa/Phòng)
                  </h2>
                  <span className="text-xs text-slate-500">
                    Bấm "Xem bảng chấm công khoa" hoặc "Xuất Excel riêng khoa" ở từng dòng
                  </span>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="border-b border-slate-200 bg-slate-50 text-slate-600 font-semibold">
                        <th className="py-3 px-4">Khoa / Phòng</th>
                        <th className="py-3 px-4 text-right">Tổng Nhân Sự</th>
                        {reconciliationResult.months.map((m) => (
                          <th key={m.key} className="py-3 px-4 text-right">
                            Có Công {m.label} (Tổng Công)
                          </th>
                        ))}
                        <th className="py-3 px-4 text-center">Lọc Bảng Chấm Công</th>
                        <th className="py-3 px-4 text-center">Xuất Excel Riêng Khoa</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {khoaList.map((k) => {
                        const deptStaff = staffDirectory.filter((s) => s.khoa === k.name);
                        return (
                          <tr key={k.name} className="hover:bg-slate-50/80">
                            <td className="py-2.5 px-4 font-bold text-slate-900">{k.name}</td>
                            <td className="py-2.5 px-4 text-right font-mono tabular-nums font-semibold">
                              {deptStaff.length} người
                            </td>
                            {reconciliationResult.months.map((m) => {
                              let activeInDept = 0;
                              let totalXInDept = 0;
                              deptStaff.forEach((s) => {
                                const d = m.staffDays[normalizeCchn(s.cchn)] || [];
                                if (d.length > 0) {
                                  activeInDept++;
                                  totalXInDept += d.length;
                                }
                              });
                              return (
                                <td key={m.key} className="py-2.5 px-4 text-right font-mono tabular-nums">
                                  <span className="font-bold text-[#1F4E78]">{activeInDept}</span>/{deptStaff.length} người{' '}
                                  <span className="text-slate-500">({totalXInDept} công)</span>
                                </td>
                              );
                            })}
                            <td className="py-2.5 px-4 text-center">
                              <button
                                onClick={() => {
                                  setSelectedKhoa(k.name);
                                  if (reconciliationResult.months.length > 0) {
                                    setActiveView(reconciliationResult.months[0].key);
                                  }
                                }}
                                className="inline-flex items-center gap-1 text-xs font-semibold text-[#1F4E78] hover:underline cursor-pointer"
                              >
                                <Filter className="w-3.5 h-3.5" />
                                Xem chấm công khoa
                              </button>
                            </td>
                            <td className="py-2.5 px-4 text-center">
                              <button
                                onClick={() => handleExportExcel(k.name)}
                                className="inline-flex items-center gap-1 text-xs font-semibold text-emerald-700 hover:underline cursor-pointer"
                              >
                                <Download className="w-3.5 h-3.5" />
                                Tải .xlsx khoa
                              </button>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Monthly Breakdown Table */}
              <div className="bg-white border border-slate-200">
                <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
                  <h2 className="text-sm font-bold text-slate-900 flex items-center gap-2">
                    <Calendar className="w-4 h-4 text-[#1F4E78]" />
                    2. Thống Kê Chấm Công Theo Từng Tháng (Tự Động Tách Sheet Cham_cong_TMM_YYYY)
                  </h2>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="border-b border-slate-200 bg-slate-50 text-slate-600 font-semibold">
                        <th className="py-3 px-4">Tên Sheet Excel</th>
                        <th className="py-3 px-4">Tháng / Năm</th>
                        <th className="py-3 px-4">Phạm Vi Ngày Có Y Lệnh</th>
                        <th className="py-3 px-4 text-right">Số Dòng XML3</th>
                        <th className="py-3 px-4 text-right">Nhân Sự Có Công "X"</th>
                        <th className="py-3 px-4 text-right">Tổng Lượt Ngày Công "X"</th>
                        <th className="py-3 px-4 text-center">Thao Tác</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {reconciliationResult.months.map((m) => (
                        <tr key={m.key} className="hover:bg-slate-50/80">
                          <td className="py-3 px-4 font-mono font-semibold text-[#1F4E78]">{m.sheet_name}</td>
                          <td className="py-3 px-4 font-medium text-slate-900">{m.label}</td>
                          <td className="py-3 px-4 font-mono text-slate-700">{m.active_date_range}</td>
                          <td className="py-3 px-4 text-right font-mono tabular-nums">
                            {m.xml3_rows_count.toLocaleString('vi-VN')}
                          </td>
                          <td className="py-3 px-4 text-right font-mono tabular-nums font-bold text-emerald-700">
                            {m.active_staff_count} / {staffDirectory.length} người
                          </td>
                          <td className="py-3 px-4 text-right font-mono tabular-nums font-bold text-slate-900">
                            {m.total_work_days_x} công
                          </td>
                          <td className="py-3 px-4 text-center">
                            <button
                              onClick={() => setActiveView(m.key)}
                              className="inline-flex items-center gap-1 text-xs font-semibold text-[#1F4E78] hover:underline cursor-pointer"
                            >
                              <Eye className="w-3.5 h-3.5" />
                              Mở bảng
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* VIEW 2: DYNAMIC MONTHLY ATTENDANCE SHEET (WITH DEPARTMENT FILTER BAR) */}
          {activeMonthData && (
            <div className="space-y-4">
              {/* Department (Khoa / Phòng) Quick Filter Bar */}
              <div className="bg-white border border-slate-200 p-3.5 flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap items-center gap-1.5">
                  <span className="text-xs font-bold text-slate-700 mr-1.5 flex items-center gap-1.5">
                    <Building2 className="w-4 h-4 text-[#1F4E78]" />
                    Khoa / Phòng:
                  </span>
                  <button
                    onClick={() => setSelectedKhoa('ALL')}
                    className={`px-3 py-1.5 text-xs font-semibold transition-colors cursor-pointer ${
                      selectedKhoa === 'ALL'
                        ? 'bg-[#1F4E78] text-white'
                        : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
                    }`}
                  >
                    Tất cả ({staffDirectory.length})
                  </button>
                  {khoaList.map((k) => (
                    <button
                      key={k.name}
                      onClick={() => setSelectedKhoa(k.name)}
                      className={`px-3 py-1.5 text-xs font-semibold transition-colors cursor-pointer ${
                        selectedKhoa === k.name
                          ? 'bg-[#1F4E78] text-white'
                          : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
                      }`}
                    >
                      {k.name} ({k.count})
                    </button>
                  ))}
                </div>

                {selectedKhoa !== 'ALL' && (
                  <button
                    onClick={() => handleExportExcel(selectedKhoa)}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-emerald-700 hover:bg-emerald-800 text-white text-xs font-semibold cursor-pointer shrink-0"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Tải Excel Riêng {selectedKhoa} (.xlsx)
                  </button>
                )}
              </div>

              {/* Sheet Title & Search/Status Controls */}
              <div className="bg-white border border-slate-200 p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
                <div>
                  <div className="flex items-center gap-2">
                    <span className="font-mono text-xs font-bold text-[#1F4E78] uppercase">
                      Sheet: {activeMonthData.sheet_name}
                    </span>
                    <span className="text-slate-300">|</span>
                    <span className="text-xs font-semibold text-emerald-800">
                      Đang hiển thị:{' '}
                      {selectedKhoa === 'ALL' ? 'Toàn viện' : selectedKhoa} ({currentMonthKhoaStats.activeStaff}/
                      {currentMonthKhoaStats.totalStaff} người có công — Tổng {currentMonthKhoaStats.totalWorkDays} ngày công)
                    </span>
                  </div>
                  <h1 className="text-lg font-bold text-slate-900 mt-0.5">
                    BẢNG CHẤM CÔNG {activeMonthData.label.toUpperCase()}
                    {selectedKhoa !== 'ALL' ? ` — ${selectedKhoa.toUpperCase()}` : ''}
                  </h1>
                </div>

                <div className="flex flex-wrap items-center gap-3">
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="Tìm họ tên, mã CCHN, STT..."
                      className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 bg-white focus:outline-none focus:border-[#1F4E78] w-56"
                    />
                  </div>

                  <div className="inline-flex border border-slate-300 bg-slate-100 p-0.5 text-xs">
                    <button
                      onClick={() => setFilterMode('all')}
                      className={`px-2.5 py-1 font-medium cursor-pointer ${
                        filterMode === 'all' ? 'bg-white text-slate-900 shadow-2xs' : 'text-slate-600'
                      }`}
                    >
                      Tất cả ({currentMonthKhoaStats.totalStaff})
                    </button>
                    <button
                      onClick={() => setFilterMode('active')}
                      className={`px-2.5 py-1 font-medium cursor-pointer ${
                        filterMode === 'active'
                          ? 'bg-white text-[#1F4E78] font-semibold shadow-2xs'
                          : 'text-slate-600'
                      }`}
                    >
                      Có đi làm "X" ({currentMonthKhoaStats.activeStaff})
                    </button>
                    <button
                      onClick={() => setFilterMode('inactive')}
                      className={`px-2.5 py-1 font-medium cursor-pointer ${
                        filterMode === 'inactive' ? 'bg-white text-slate-900 shadow-2xs' : 'text-slate-600'
                      }`}
                    >
                      0 ngày công ({currentMonthKhoaStats.totalStaff - currentMonthKhoaStats.activeStaff})
                    </button>
                  </div>
                </div>
              </div>

              {/* Spreadsheet Table */}
              <div className="bg-white border border-slate-300 overflow-x-auto">
                <table className="w-full border-collapse text-[11px] select-none">
                  <thead>
                    <tr className="bg-[#1F4E78] text-white font-semibold">
                      <th
                        rowSpan={2}
                        className="border border-slate-400 px-2 py-2 text-center w-10 sticky left-0 z-20 bg-[#1F4E78]"
                      >
                        STT
                      </th>
                      <th
                        rowSpan={2}
                        className="border border-slate-400 px-3 py-2 text-left min-w-[200px] sticky left-10 z-20 bg-[#1F4E78]"
                      >
                        Họ và tên
                      </th>
                      {Array.from({ length: 31 }, (_, i) => i + 1).map((day) => (
                        <th
                          key={day}
                          className="border border-slate-400 w-7 min-w-[28px] py-1.5 text-center font-mono tabular-nums"
                        >
                          {day}
                        </th>
                      ))}
                      <th rowSpan={2} className="border border-slate-400 px-2 py-1.5 text-center min-w-[64px]">
                        Ngày có
                        <br />
                        đi làm
                      </th>
                      <th rowSpan={2} className="border border-slate-400 px-2 py-1.5 text-center min-w-[70px]">
                        Ngày không
                        <br />
                        đi làm
                      </th>
                      <th rowSpan={2} className="border border-slate-400 px-2 py-1.5 text-center min-w-[64px]">
                        Tổng ngày
                        <br />
                        công
                      </th>
                      <th rowSpan={2} className="border border-slate-400 px-3 py-1.5 text-left min-w-[170px]">
                        GHI CHÚ - CÓ ĐI LÀM (KHOA)
                      </th>
                      <th rowSpan={2} className="border border-slate-400 px-3 py-1.5 text-left min-w-[145px]">
                        GHI CHÚ - KHÔNG ĐI LÀM
                      </th>
                    </tr>

                    <tr className="bg-[#D9E1F2] text-[#1E3A5F] font-mono text-[10px] font-bold">
                      {Array.from({ length: 31 }, (_, i) => i + 1).map((day) => {
                        const dow = getDayOfWeekLabel(
                          activeMonthData.year,
                          activeMonthData.month,
                          day,
                          activeMonthData.days_in_month
                        );
                        return (
                          <th
                            key={day}
                            className={`border border-slate-400 py-1 text-center ${
                              dow.isInvalid
                                ? 'bg-slate-300 text-slate-500'
                                : dow.isWeekend
                                ? 'bg-amber-100/80 text-amber-900'
                                : ''
                            }`}
                          >
                            {dow.label}
                          </th>
                        );
                      })}
                    </tr>
                  </thead>

                  <tbody className="divide-y divide-slate-300">
                    {filteredStaff.map((s, rowIdx) => {
                      const code = normalizeCchn(s.cchn);
                      const activeDays = activeMonthData.staffDays[code] || [];
                      const evidenceMap = activeMonthData.staffEvidence[code] || {};
                      const isDupName = duplicateNames[s.ho_ten.trim().toLowerCase()] > 1;

                      return (
                        <tr key={code} className="hover:bg-sky-50/60 group">
                          <td className="border border-slate-300 px-2 py-1.5 text-center font-mono tabular-nums text-slate-700 sticky left-0 z-10 bg-white group-hover:bg-sky-50">
                            {selectedKhoa === 'ALL' ? s.stt : rowIdx + 1}
                          </td>
                          <td className="border border-slate-300 px-3 py-1.5 font-medium text-slate-900 whitespace-nowrap sticky left-10 z-10 bg-white group-hover:bg-sky-50">
                            <div className="flex items-center justify-between gap-2">
                              <span>{s.ho_ten}</span>
                              <span className="font-mono text-[10px] text-slate-400">{code}</span>
                            </div>
                          </td>

                          {Array.from({ length: 31 }, (_, i) => i + 1).map((day) => {
                            const hasX = activeDays.includes(day);
                            const dow = getDayOfWeekLabel(
                              activeMonthData.year,
                              activeMonthData.month,
                              day,
                              activeMonthData.days_in_month
                            );

                            return (
                              <td
                                key={day}
                                onClick={() => {
                                  if (hasX) {
                                    const dStr = day < 10 ? `0${day}` : `${day}`;
                                    const mStr =
                                      activeMonthData.month < 10
                                        ? `0${activeMonthData.month}`
                                        : `${activeMonthData.month}`;
                                    setSelectedCell({
                                      staff: s,
                                      monthLabel: `${dStr}/${mStr}/${activeMonthData.year}`,
                                      day,
                                      evidence: evidenceMap[String(day)] || [],
                                    });
                                  }
                                }}
                                title={
                                  hasX
                                    ? `${s.ho_ten} (${code} - ${s.khoa}) - Ngày ${day}/${activeMonthData.month}/${activeMonthData.year}: Có đi làm "X" (Bấm để xem dòng XML3)`
                                    : undefined
                                }
                                className={`border border-slate-300 text-center font-mono font-bold transition-colors ${
                                  dow.isInvalid
                                    ? 'bg-slate-200/70'
                                    : hasX
                                    ? 'bg-emerald-50/90 hover:bg-emerald-200 text-emerald-950 cursor-pointer'
                                    : dow.isWeekend
                                    ? 'bg-slate-100/70'
                                    : ''
                                }`}
                              >
                                {hasX ? 'X' : ''}
                              </td>
                            );
                          })}

                          <td className="border border-slate-300 px-2 py-1.5 text-center font-mono tabular-nums font-semibold text-slate-900 bg-slate-50/50">
                            {activeDays.length}
                          </td>
                          <td className="border border-slate-300 px-2 py-1.5 text-center font-mono tabular-nums text-slate-500 bg-slate-50/50">
                            0
                          </td>
                          <td className="border border-slate-300 px-2 py-1.5 text-center font-mono tabular-nums font-bold text-[#1F4E78] bg-slate-50/80">
                            {activeDays.length}
                          </td>
                          <td className="border border-slate-300 px-2.5 py-1.5 text-left text-[11px] text-slate-700 whitespace-nowrap">
                            {s.khoa}
                            {isDupName ? ` (CCHN: ${code})` : ''}
                          </td>
                          <td className="border border-slate-300 px-2.5 py-1.5 text-left text-slate-500"></td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              <div className="bg-white border border-slate-200 p-5 space-y-6 text-xs">
                <p className="italic text-slate-700 font-serif text-sm">
                  KÝ HIỆU: X - Có đi làm; CT - Công tác; P - Nghỉ phép; Ô - Nghỉ ốm; K - Nghỉ không phép; L - Nghỉ lễ, Tết.
                </p>
                <div className="grid grid-cols-2 max-w-3xl mx-auto text-center pt-2 pb-6">
                  <div className="space-y-10">
                    <div className="font-bold text-slate-900 uppercase tracking-wide">NGƯỜI CHẤM CÔNG</div>
                    <div className="text-slate-500">(Ký, ghi rõ họ tên)</div>
                  </div>
                  <div className="space-y-10">
                    <div className="font-bold text-slate-900 uppercase tracking-wide">THỦ TRƯỞNG ĐƠN VỊ</div>
                    <div className="text-slate-500">(Ký, ghi rõ họ tên)</div>
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* VIEW 3: DANH_MUC_CCHN */}
          {activeView === 'cchn' && (
            <div className="max-w-6xl space-y-5">
              <div className="bg-white border border-slate-200 p-5 flex flex-col md:flex-row md:items-center justify-between gap-4">
                <div>
                  <div className="text-xs font-mono font-bold text-[#1F4E78] uppercase">
                    Sheet: Danh_muc_CCHN (Cập Nhật Theo File SỐ CCHN-GPHN (1) — 82 Nhân Sự & Khoa/Phòng)
                  </div>
                  <h1 className="text-lg font-bold text-slate-900 mt-0.5">
                    Danh Mục Nhân Sự, Số Chứng Chỉ Hành Nghề & Khoa / Phòng
                  </h1>
                  <p className="text-xs text-slate-600 mt-0.5">
                    Đã cập nhật danh sách 82 nhân sự (loại bỏ 3 nhân sự không còn trong danh sách cũ là Nguyễn Quốc Phong, Lê Thị Thúy Lan, Trần Ngọc Lá) và bổ sung cột <strong>khoa</strong>.
                  </p>
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  <button
                    onClick={handleResetToUpdated82Staff}
                    className="px-3 py-2 border border-slate-300 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700 cursor-pointer"
                  >
                    Khôi Phục 82 Nhân Sự Chuẩn
                  </button>
                  <button
                    onClick={() => cchnInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 px-3 py-2 bg-[#1F4E78] text-white text-xs font-semibold cursor-pointer"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    Tải Lên File Excel Danh Mục
                  </button>
                </div>
              </div>

              {/* Filter by Khoa/Phòng in Danh_muc_CCHN */}
              <div className="bg-white border border-slate-200 p-3.5 flex flex-wrap items-center gap-1.5">
                <span className="text-xs font-bold text-slate-700 mr-1.5 flex items-center gap-1.5">
                  <Building2 className="w-4 h-4 text-[#1F4E78]" />
                  Lọc Khoa / Phòng:
                </span>
                <button
                  onClick={() => setSelectedKhoa('ALL')}
                  className={`px-3 py-1.5 text-xs font-semibold transition-colors cursor-pointer ${
                    selectedKhoa === 'ALL'
                      ? 'bg-[#1F4E78] text-white'
                      : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
                  }`}
                >
                  Tất cả ({staffDirectory.length})
                </button>
                {khoaList.map((k) => (
                  <button
                    key={k.name}
                    onClick={() => setSelectedKhoa(k.name)}
                    className={`px-3 py-1.5 text-xs font-semibold transition-colors cursor-pointer ${
                      selectedKhoa === k.name
                        ? 'bg-[#1F4E78] text-white'
                        : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
                    }`}
                  >
                    {k.name} ({k.count})
                  </button>
                ))}
              </div>

              <form onSubmit={handleAddStaffManual} className="bg-white border border-slate-200 p-4 space-y-3">
                <div className="text-xs font-bold text-slate-900 flex items-center gap-2">
                  <Plus className="w-4 h-4 text-[#1F4E78]" />
                  Cập Nhật Bổ Sung Nhân Sự Mới Kèm Khoa / Phòng
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-4 gap-3">
                  <input
                    type="text"
                    value={newName}
                    onChange={(e) => setNewName(e.target.value)}
                    placeholder="Họ và tên nhân sự mới..."
                    className="px-3 py-2 text-xs border border-slate-300 bg-white focus:outline-none focus:border-[#1F4E78]"
                  />
                  <input
                    type="text"
                    value={newCchn}
                    onChange={(e) => setNewCchn(e.target.value)}
                    placeholder="Số CCHN/GPHN (VD: 000999/BTR-CCHN)"
                    className="px-3 py-2 text-xs font-mono border border-slate-300 bg-white focus:outline-none focus:border-[#1F4E78]"
                  />
                  <input
                    type="text"
                    list="khoa-options"
                    value={newKhoa}
                    onChange={(e) => setNewKhoa(e.target.value)}
                    placeholder="Khoa / Phòng..."
                    className="px-3 py-2 text-xs border border-slate-300 bg-white focus:outline-none focus:border-[#1F4E78]"
                  />
                  <datalist id="khoa-options">
                    {khoaList.map((k) => (
                      <option key={k.name} value={k.name} />
                    ))}
                  </datalist>
                  <button
                    type="submit"
                    className="px-4 py-2 bg-[#1F4E78] hover:bg-[#163A5B] text-white text-xs font-semibold transition-colors cursor-pointer"
                  >
                    + Thêm Nhân Sự Vào Danh Mục
                  </button>
                </div>
                {directoryMessage && (
                  <div className="text-xs text-[#1F4E78] bg-sky-50 border border-sky-200 px-3 py-2 font-medium">
                    {directoryMessage}
                  </div>
                )}
              </form>

              <div className="bg-white border border-slate-200">
                <div className="p-4 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
                  <div className="text-xs font-bold text-slate-900">
                    Đang hiển thị: <span className="font-mono">{filteredStaff.length}</span> / {staffDirectory.length} nhân sự
                    {selectedKhoa !== 'ALL' && <span className="text-[#1F4E78]"> (Khoa: {selectedKhoa})</span>}
                  </div>
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="Tìm theo tên, mã CCHN, khoa..."
                      className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 bg-white focus:outline-none focus:border-[#1F4E78] w-64"
                    />
                  </div>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="bg-[#1F4E78] text-white font-semibold">
                        <th className="py-2.5 px-4 w-16 text-center border-r border-slate-500">STT</th>
                        <th className="py-2.5 px-4 border-r border-slate-500">Họ và tên</th>
                        <th className="py-2.5 px-4 border-r border-slate-500">
                          Số giấy phép hành nghề / số chứng chỉ hành nghề
                        </th>
                        <th className="py-2.5 px-4 border-r border-slate-500">khoa</th>
                        <th className="py-2.5 px-4 text-right border-r border-slate-500">Tổng Công Các Tháng</th>
                        <th className="py-2.5 px-4 text-center">Xóa</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {filteredStaff.map((s) => {
                        const code = normalizeCchn(s.cchn);
                        const isDup = duplicateNames[s.ho_ten.trim().toLowerCase()] > 1;
                        const totalDays = reconciliationResult.months.reduce(
                          (acc, m) => acc + (m.staffDays[code]?.length || 0),
                          0
                        );
                        return (
                          <tr key={code} className="hover:bg-slate-50">
                            <td className="py-2.5 px-4 text-center font-mono tabular-nums text-slate-600">{s.stt}</td>
                            <td className="py-2.5 px-4 font-semibold text-slate-900">
                              {s.ho_ten}
                              {isDup && (
                                <span className="ml-2 text-[10px] font-mono text-amber-800 bg-amber-100 px-1.5 py-0.5 border border-amber-300">
                                  Trùng họ tên (Phân biệt bằng CCHN)
                                </span>
                              )}
                            </td>
                            <td className="py-2.5 px-4 font-mono font-medium text-[#1F4E78]">{code}</td>
                            <td className="py-2.5 px-4 font-medium text-slate-800">{s.khoa}</td>
                            <td className="py-2.5 px-4 text-right font-mono tabular-nums">
                              {totalDays > 0 ? (
                                <span className="font-bold text-emerald-700">{totalDays} ngày</span>
                              ) : (
                                <span className="text-slate-400">0</span>
                              )}
                            </td>
                            <td className="py-2.5 px-4 text-center">
                              <button
                                onClick={() => handleRemoveStaffManual(code, s.ho_ten)}
                                title="Xóa nhân sự nghỉ việc / chuyển công tác"
                                className="inline-flex items-center gap-1 text-slate-400 hover:text-red-600 transition-colors cursor-pointer"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}
        </main>
      </div>

      {/* XML3 Evidence Inspector Modal */}
      {selectedCell && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4">
          <div className="bg-white border border-slate-300 max-w-2xl w-full shadow-xl overflow-hidden">
            <div className="bg-[#1F4E78] text-white px-5 py-3.5 flex items-center justify-between">
              <div>
                <div className="text-[11px] font-mono uppercase opacity-80">
                  Bằng Chứng Đối Soát Dữ Liệu XML3 ({selectedCell.staff.khoa})
                </div>
                <div className="text-sm font-bold mt-0.5">
                  {selectedCell.staff.ho_ten} — Mã CCHN: <span className="font-mono">{selectedCell.staff.cchn}</span>
                </div>
              </div>
              <button
                onClick={() => setSelectedCell(null)}
                className="p-1 text-white/80 hover:text-white cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-5 space-y-4 text-xs">
              <div className="flex items-center justify-between bg-emerald-50 border border-emerald-200 px-3.5 py-2.5 text-emerald-950">
                <span>
                  Ngày chấm công: <strong className="font-mono">{selectedCell.monthLabel}</strong> — Khoa:{' '}
                  <strong>{selectedCell.staff.khoa}</strong>
                </span>
                <span className="font-mono font-bold">Ký hiệu: "X" (Có đi làm)</span>
              </div>

              <div className="space-y-2">
                <div className="font-bold text-slate-800">
                  Các dòng y lệnh XML3 phát sinh trong ngày {selectedCell.monthLabel}:
                </div>
                <div className="border border-slate-200 overflow-x-auto">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-100 border-b border-slate-200 text-slate-700 font-semibold">
                        <th className="py-2 px-3">Dòng XML3</th>
                        <th className="py-2 px-3">MA_LK (Mã Liên Kết)</th>
                        <th className="py-2 px-3 text-center">STT</th>
                        <th className="py-2 px-3">NGAY_YL</th>
                        <th className="py-2 px-3">Cột Khớp Mã</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {selectedCell.evidence.map((ev, i) => (
                        <tr key={i} className="hover:bg-slate-50">
                          <td className="py-2 px-3 font-mono font-semibold text-[#1F4E78]">#{ev.row_idx}</td>
                          <td className="py-2 px-3 font-mono text-[11px] text-slate-800">{ev.ma_lk}</td>
                          <td className="py-2 px-3 text-center font-mono">{ev.stt_xml}</td>
                          <td className="py-2 px-3 font-mono text-slate-700">
                            {ev.ngay_yl}{' '}
                            <span className="text-slate-400">({formatNgayYL(ev.ngay_yl)})</span>
                          </td>
                          <td className="py-2 px-3 font-mono font-semibold text-emerald-800">
                            {ev.roles.join(' + ')}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="flex justify-end pt-2">
                <button
                  onClick={() => setSelectedCell(null)}
                  className="px-4 py-2 bg-slate-900 text-white text-xs font-semibold cursor-pointer"
                >
                  Đóng
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
