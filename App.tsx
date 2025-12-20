
import React, { useState, useRef, useMemo } from 'react';
import { 
  FileUp, Save, FileSpreadsheet, Settings, ImageIcon, Printer, Layout, Info, 
  CheckCircle2, XCircle, Download, User, MapPin, Sparkles, TrendingUp, 
  Trash2, Layers
} from 'lucide-react';
import { parseExcel } from './utils/excelParser';
import { EvaluationData, TableHeaderConfig, ActivityRow, ReportLayoutType } from './types';
import { GoogleGenAI } from "@google/genai";
import ExcelJS from 'exceljs';

declare var html2pdf: any;

interface Toast {
  message: string;
  type: 'error' | 'success' | 'info';
  id: number;
}

const DEFAULT_HEADER_CONFIG: TableHeaderConfig = {
  activity: { label: 'أنشطة القسم', color: '#00B0F0', textColor: '#000000' },
  max: { label: 'القصوى', color: '#000000', textColor: '#ffffff' },
  excellent: { label: 'ممتاز', color: '#92D050', textColor: '#000000' },
  good: { label: 'جيد', color: '#7030A0', textColor: '#ffffff' },
  low: { label: 'منخفض', color: '#FF0000', textColor: '#ffffff' },
  bad: { label: 'سيء', color: '#A6A6A6', textColor: '#ffffff' },
  awarded: { label: 'الممنوحة', color: '#C4D79B', textColor: '#000000' },
  days: { label: '', color: '#003366', textColor: '#ffffff' },
};

const STATIC_SCORES = [
  { max: 6, exc: 6, good: 4, low: 2, bad: 0 },
  { max: 6, exc: 6, good: 4, low: 2, bad: 0 },
  { max: 12, exc: 12, good: 8, low: 4, bad: 0 },
  { max: 12, exc: 12, good: 8, low: 4, bad: 0 },
  { max: 6, exc: 6, good: 4, low: 2, bad: 0 },
  { max: 5, exc: 5, good: 3, low: 2, bad: 0 },
  { max: 6, exc: 6, good: 4, low: 2, bad: 0 },
  { max: 7, exc: 7, good: 5, low: 3, bad: 0 },
  { max: 10, exc: 10, good: 7, low: 3, bad: 0 },
  { max: 7, exc: 7, good: 5, low: 2, bad: 0 },
  { max: 5, exc: 5, good: 3, low: 2, bad: 0 },
  { max: 4, exc: 4, good: 3, low: 1, bad: 0 },
  { max: 5, exc: 5, good: 3, low: 2, bad: 0 },
  { max: 5, exc: 5, good: 3, low: 2, bad: 0 },
  { max: 4, exc: 4, good: 3, low: 1, bad: 0 },
  // إضافة قيم افتراضية للأنشطة من 16 إلى 20
  { max: 5, exc: 5, good: 3, low: 2, bad: 0 },
  { max: 5, exc: 5, good: 3, low: 2, bad: 0 },
  { max: 5, exc: 5, good: 3, low: 2, bad: 0 },
  { max: 5, exc: 5, good: 3, low: 2, bad: 0 },
  { max: 5, exc: 5, good: 3, low: 2, bad: 0 }
];

const App: React.FC = () => {
  const [reports, setReports] = useState<EvaluationData[]>([]);
  const [activeTab, setActiveTab] = useState(0);
  const [loading, setLoading] = useState(false);
  const [isSaving, setIsSaving] = useState(false);
  const [showSettings, setShowSettings] = useState(false);
  const [logo, setLogo] = useState<string | null>(null);
  const [toasts, setToasts] = useState<Toast[]>([]);
  const [aiAnalysis, setAiAnalysis] = useState<string | null>(null);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [reportLayout, setReportLayout] = useState<ReportLayoutType>('horizontal');
  
  const [headerConfig] = useState<TableHeaderConfig>(DEFAULT_HEADER_CONFIG);
  const [customRegion, setCustomRegion] = useState("");
  const [customDate, setCustomDate] = useState("١٨ ديسمبر ٢٠٢٥");
  const [customPreparedBy, setCustomPreparedBy] = useState("ليلى العتيبي");
  const [customTime, setCustomTime] = useState("08:00 AM");

  const [sigLeft, setSigLeft] = useState("OPERATIONS MANAGER");
  const [sigMid, setSigMid] = useState("SUPERVISOR SIGN");
  const [sigRight, setSigRight] = useState("INSPECTED BY");
  const [footerCopy] = useState("LAYLA ALOTAIBI - Audit Format");
  const [showPageNum] = useState(true);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const logoInputRef = useRef<HTMLInputElement>(null);
  const reportRef = useRef<HTMLDivElement>(null);

  const addToast = (message: string, type: 'error' | 'success' | 'info' = 'info') => {
    const id = Date.now();
    setToasts(prev => [...prev, { id, message, type }]);
    setTimeout(() => {
      setToasts(prev => prev.filter(t => t.id !== id));
    }, 5000);
  };

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    setReports([]);
    setAiAnalysis(null);
    try {
      const buffer = await file.arrayBuffer();
      const parsedReports = parseExcel(buffer);
      if (!parsedReports || parsedReports.length === 0) throw new Error("لم يتم العثور على بيانات.");
      setReports(parsedReports);
      setActiveTab(0);
      if (parsedReports[0].metadata.region) setCustomRegion(parsedReports[0].metadata.region);
      if (parsedReports[0].metadata.date) setCustomDate(parsedReports[0].metadata.date);
      if (parsedReports[0].metadata.supervisor) setCustomPreparedBy(parsedReports[0].metadata.supervisor);
      addToast(`تم تحميل البيانات بنجاح.`, "success");
    } catch (err: any) {
      addToast(err.message || "فشل في قراءة ملف الإكسل.", "error");
    } finally {
      setLoading(false);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const handleLogoUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onload = (readerEvent) => {
        setLogo(readerEvent.target?.result as string);
        addToast("تم تحديث الشعار بنجاح.", "success");
      };
      reader.readAsDataURL(file);
    }
  };

  const handleCellChange = (reportIdx: number, activityIdx: number, field: keyof ActivityRow, value: any) => {
    const newReports = [...reports];
    const report = newReports[reportIdx];
    const activity = report.activities[activityIdx];
    
    if (field === 'awardedScore') {
      activity[field] = parseFloat(value) || 0;
      report.totalAwarded = report.activities.reduce((sum, a) => sum + (parseFloat(a.awardedScore as any) || 0), 0);
    } else {
      (activity as any)[field] = value;
    }
    
    setReports(newReports);
  };

  const generateAiInsight = async () => {
    if (reports.length === 0) return;
    setIsAnalyzing(true);
    addToast("جاري تحليل التقرير بواسطة الذكاء الاصطناعي...", "info");
    
    try {
      const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });
      const currentReport = reports[activeTab];
      const activitiesData = currentReport.activities.slice(0, 20).map(a => `${a.activity}: ${a.awardedScore}`).join('\n');
      
      const prompt = `أنت خبير في إدارة الخدمات البيئية والجودة. حلل بيانات تقرير التدقيق التالي (HRA) وقدم ملخصاً مهنياً باللغة العربية يشمل:
      1. تقييم عام للأداء (ممتاز، جيد، يحتاج تحسين).
      2. أهم 3 نقاط قوة.
      3. أهم 3 توصيات للتحسين.
      البيانات:
      المنطقة: ${customRegion}
      إجمالي الدرجة: ${currentReport.totalAwarded} من 100
      الأنشطة والنتائج:
      ${activitiesData}`;

      const response = await ai.models.generateContent({
        model: 'gemini-3-flash-preview',
        contents: prompt,
      });

      setAiAnalysis(response.text);
      addToast("تم التحليل بنجاح.", "success");
    } catch (err) {
      addToast("فشل التحليل الذكي.", "error");
    } finally {
      setIsAnalyzing(false);
    }
  };

  const stats = useMemo(() => {
    if (reports.length === 0) return null;
    const current = reports[activeTab];
    const activities = current.activities.slice(0, 20);
    
    const sorted = [...activities].sort((a, b) => b.awardedScore - a.awardedScore);
    return {
      top: sorted[0],
      bottom: sorted[sorted.length - 1],
      avg: (current.totalAwarded / Math.max(activities.length, 1)).toFixed(1)
    };
  }, [reports, activeTab]);

  const handleDownloadPDF = async () => {
    if (!reportRef.current || reports.length === 0) return;
    setIsSaving(true);
    addToast("جاري تحضير PDF...", "info");
    const element = reportRef.current;
    const opt = {
      margin: 0,
      filename: `HRA_Report_${reports[activeTab].sheetName}.pdf`,
      image: { type: 'jpeg', quality: 1.0 },
      html2canvas: { scale: 3, useCORS: true, logging: false },
      jsPDF: { unit: 'mm', format: 'a4', orientation: 'landscape' },
    };
    try {
      await html2pdf().set(opt).from(element).save();
      addToast("تم التصدير بنجاح.", "success");
    } catch (err) {
      addToast("خطأ في التصدير.", "error");
    } finally {
      setIsSaving(false);
    }
  };

  const handleExportExcel = async () => {
    if (reports.length === 0) return;
    addToast("جاري إنشاء ملف إكسل منسق...", "info");

    const data = reports[activeTab];
    const workbook = new ExcelJS.Workbook();
    const colors = {
      headerBlue: 'FF002060', activityBlue: 'FF00B0F0', black: 'FF000000', white: 'FFFFFFFF',
      excellentGreen: 'FF92D050', goodPurple: 'FF7030A0', lowRed: 'FFFF0000', badGray: 'FFA6A6A6',
      awardedYellow: 'FFC4D79B', daysBlue: 'FF003366', activityBg: 'FFE3F2FD', excellentBg: 'FFF1F8E9',
      goodBg: 'FFE8EAF6', lowBg: 'FFFFEBEE', badBg: 'FFFAFAFA', awardedBg: 'FFDCE775'
    };

    if (reportLayout === 'horizontal') {
      for (let p = 0; p < 4; p++) {
        const sheet = workbook.addWorksheet(`Page ${p + 1}`, {
          views: [{ rightToLeft: true }],
          pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 1 }
        });
        sheet.columns = [{ width: 5 }, { width: 45 }, { width: 8 }, { width: 8 }, { width: 8 }, { width: 8 }, { width: 8 }, { width: 10 }, ...Array(10).fill({ width: 4 })];
        
        // Header Setup
        sheet.mergeCells('A1:B1'); sheet.getCell('A1').value = 'Support Services Division\nEnvironmental Services';
        sheet.mergeCells('C1:I1'); sheet.getCell('C1').value = 'KINGDOM OF SAUDI ARABIA\nNational Guard Health Affairs\nKing Abdul Aziz Medical City - Jeddah';
        sheet.mergeCells('J1:R1'); sheet.getCell('J1').value = 'LOGO';
        sheet.mergeCells('A2:R2'); sheet.getCell('A2').value = 'MONTHLY INSPECTION & AUDIT REPORT HRA';
        
        const infoRowStart = 3;
        sheet.getCell(`A${infoRowStart}`).value = `AREA / ROOM#: ${customRegion || 'N/A'}`;
        sheet.getCell(`H${infoRowStart}`).value = `DATE: ${customDate}`;
        sheet.getCell(`N${infoRowStart}`).value = `TIME: ${customTime}`;
        sheet.getCell(`A${infoRowStart+1}`).value = `INSPECTED BY: ${customPreparedBy}`;

        const tableHeaderRow = 6;
        const dayStart = p * 10 + 1;
        const headers = [{ v: 'م', bg: 'FFF8FAFC' }, { v: 'أنشطة القسم', bg: colors.activityBlue }, { v: 'القصوى', bg: colors.black, c: 'FFFFFFFF' }, { v: 'ممتاز', bg: colors.excellentGreen }, { v: 'جيد', bg: colors.goodPurple, c: 'FFFFFFFF' }, { v: 'منخفض', bg: colors.lowRed, c: 'FFFFFFFF' }, { v: 'سيء', bg: colors.badGray, c: 'FFFFFFFF' }, { v: 'الممنوحة', bg: colors.awardedYellow }];
        for (let i = 0; i < 10; i++) headers.push({ v: String(dayStart + i).padStart(2, '0'), bg: colors.daysBlue, c: 'FFFFFFFF' });
        
        headers.forEach((h, idx) => {
          const cell = sheet.getRow(tableHeaderRow).getCell(idx + 1);
          cell.value = h.v; cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: h.bg } };
          cell.font = { bold: true, color: { argb: (h as any).c || 'FF000000' } };
          cell.alignment = { horizontal: 'center' };
          cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
        });

        const activities = data.activities.slice(0, 20);
        activities.forEach((act, idx) => {
          const rIdx = tableHeaderRow + 1 + idx;
          const scores = STATIC_SCORES[idx] || { max: 0, exc: 0, good: 0, low: 0, bad: 0 };
          const rowData = [idx + 1, act.activity, scores.max, scores.exc, scores.good, scores.low, scores.bad, act.awardedScore];
          for (let i = 0; i < 10; i++) rowData.push(act.dailyScores[dayStart + i - 1] || "");
          const row = sheet.getRow(rIdx);
          rowData.forEach((val, cIdx) => {
            const cell = row.getCell(cIdx + 1);
            cell.value = val;
            cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
            cell.alignment = { horizontal: cIdx === 1 ? 'right' : 'center' };
          });
        });
        sheet.showGridLines = false;
      }
    } else {
      const activities = data.activities.slice(0, 20);
      const totalPages = 4;
      for (let p = 0; p < totalPages; p++) {
        const sheet = workbook.addWorksheet(`Vertical Page ${p + 1}`, {
          views: [{ rightToLeft: true }],
          pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 1 }
        });

        sheet.columns = [{ width: 5 }, { width: 12 }, { width: 12 }, ...Array(activities.length).fill({ width: 10 }), { width: 12 }];
        sheet.mergeCells('A1:B1'); sheet.getCell('A1').value = 'Support Services Division\nEnvironmental Services';
        sheet.mergeCells('C1:I1'); sheet.getCell('C1').value = 'KINGDOM OF SAUDI ARABIA\nNational Guard Health Affairs\nKing Abdul Aziz Medical City - Jeddah';
        sheet.mergeCells('A2:R2'); sheet.getCell('A2').value = 'MONTHLY INSPECTION & AUDIT REPORT HRA (VERTICAL)';

        const tableStart = 5;
        const numRow = sheet.getRow(tableStart);
        numRow.getCell(1).value = 'م'; numRow.getCell(2).value = 'التاريخ'; numRow.getCell(3).value = 'المنطقة';
        activities.forEach((a, i) => {
          numRow.getCell(4 + i).value = i + 1;
          numRow.getCell(4 + i).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: colors.daysBlue } };
          numRow.getCell(4 + i).font = { color: { argb: 'FFFFFFFF' }, bold: true };
          numRow.getCell(4 + i).alignment = { horizontal: 'center' };
        });

        const nameRow = sheet.getRow(tableStart + 1);
        sheet.mergeCells(`A${tableStart+1}:C${tableStart+1}`); nameRow.getCell(1).value = 'أنشطة القسم';
        activities.forEach((a, i) => {
          nameRow.getCell(4 + i).value = a.activity;
          nameRow.getCell(4 + i).alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
        });
        nameRow.height = 60;

        const types = [
          { label: 'القصوى', field: 'max', bg: colors.black, c: 'FFFFFFFF' },
          { label: 'ممتاز', field: 'exc', bg: colors.excellentGreen, c: 'FF000000' },
          { label: 'جيد', field: 'good', bg: colors.goodPurple, c: 'FFFFFFFF' },
          { label: 'منخفض', field: 'low', bg: colors.lowRed, c: 'FFFFFFFF' },
          { label: 'سيء', field: 'bad', bg: colors.badGray, c: 'FFFFFFFF' },
          { label: 'الممنوحة', field: 'awarded', bg: colors.awardedYellow, c: 'FF000000' },
        ];

        types.forEach((t, tidx) => {
          const row = sheet.getRow(tableStart + 2 + tidx);
          sheet.mergeCells(`A${tableStart + 2 + tidx}:C${tableStart + 2 + tidx}`);
          row.getCell(1).value = t.label;
          activities.forEach((a, i) => {
            const scores = STATIC_SCORES[i] || { max: 0, exc: 0, good: 0, low: 0, bad: 0 };
            let val = (t.field === 'awarded') ? a.awardedScore : (scores as any)[t.field];
            row.getCell(4 + i).value = val;
            row.getCell(4 + i).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: t.bg } };
            row.getCell(4 + i).font = { color: { argb: t.c }, bold: true };
            row.getCell(4 + i).alignment = { horizontal: 'center' };
          });
        });

        const dayOffset = p * 10;
        for (let d = 0; d < 10; d++) {
          const dayNum = dayOffset + d + 1;
          if (dayNum > 40) break;
          const rowIdx = tableStart + 8 + d;
          const row = sheet.getRow(rowIdx);
          row.getCell(1).value = String(dayNum).padStart(2, '0');
          row.getCell(2).value = customDate;
          row.getCell(3).value = customRegion;
          activities.forEach((a, i) => {
            row.getCell(4 + i).value = a.dailyScores[dayNum - 1] || "";
            row.getCell(4 + i).border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
            row.getCell(4 + i).alignment = { horizontal: 'center' };
          });
        }
        sheet.showGridLines = false;
      }
    }

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = window.URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = `HRA_Report_${data.sheetName}_${reportLayout}.xlsx`;
    anchor.click();
    window.URL.revokeObjectURL(url);
    addToast("تم تصدير ملف الإكسل بنجاح.", "success");
  };

  const RenderHorizontalPage: React.FC<{ data: EvaluationData, pageIndex: number, config: TableHeaderConfig, totalPages: number }> = ({ data, pageIndex, config, totalPages }) => {
    const chunkSize = 10;
    const startNumber = pageIndex * chunkSize + 1;
    const dayColumns = Array.from({ length: chunkSize }, (_, i) => startNumber + i);
    // التحديث هنا لاستيعاب حتى 20 نشاطاً
    const displayedActivities = data.activities.slice(0, 20);

    return (
      <div className="page-container">
        <div className="pdf-export-content">
          <div className="formal-header">
            <div className="formal-header-left">
              <p className="text-[10px] font-bold text-slate-700 leading-tight">Support Services Division</p>
              <p className="text-[12px] font-black text-black leading-tight">Environmental Services</p>
              <p className="text-[14px] font-black text-[#002060]">إدارة الخدمات البيئية الصحية</p>
            </div>
            <div className="formal-header-center">
              <p className="text-[10px] font-bold uppercase leading-tight">KINGDOM OF SAUDI ARABIA</p>
              <p className="text-[10px] font-bold leading-tight">National Guard Health Affairs</p>
              <p className="text-[8px] text-slate-500 leading-tight">King Abdul Aziz Medical City - Jeddah</p>
            </div>
            <div className="formal-header-right">
              {logo ? <img src={logo} alt="Logo" /> : <div className="text-[10px] text-slate-300 font-bold uppercase">LOGO</div>}
            </div>
          </div>
          <div className="h-[2px] bg-black my-1"></div>
          <h2 className="report-title-centered">MONTHLY INSPECTION & AUDIT REPORT HRA</h2>
          <div className="inspection-info-box">
            <div className="info-row">
              <div className="info-field" style={{ flex: 3 }}>
                <span className="info-label">AREA / ROOM#</span>
                <span className="info-value">{customRegion || 'N/A'}</span>
              </div>
              <div className="info-field" style={{ flex: 2 }}>
                <span className="info-label text-center">DATE</span>
                <span className="info-value text-center">{customDate}</span>
              </div>
              <div className="info-field" style={{ flex: 1 }}>
                <span className="info-label text-center">TIME</span>
                <span className="info-value text-center">{customTime}</span>
              </div>
            </div>
            <div className="info-row">
              <div className="info-field">
                <span className="info-label">INSPECTED BY</span>
                <span className="info-value">{customPreparedBy}</span>
              </div>
            </div>
          </div>
          <div className="pdf-container">
            <table>
              <thead>
                <tr>
                  <th className="w-serial" style={{ backgroundColor: '#f8fafc', color: '#000' }}>م</th>
                  <th className="w-activity" style={{ backgroundColor: config.activity.color, color: config.activity.textColor }}>{config.activity.label}</th>
                  <th className="w-stat" style={{ backgroundColor: config.max.color, color: config.max.textColor }}>{config.max.label}</th>
                  <th className="w-stat" style={{ backgroundColor: config.excellent.color, color: config.excellent.textColor }}>{config.excellent.label}</th>
                  <th className="w-stat" style={{ backgroundColor: config.good.color, color: config.good.textColor }}>{config.good.label}</th>
                  <th className="w-stat" style={{ backgroundColor: config.low.color, color: config.low.textColor }}>{config.low.label}</th>
                  <th className="w-stat" style={{ backgroundColor: config.bad.color, color: config.bad.textColor }}>{config.bad.label}</th>
                  <th className="w-awarded" style={{ backgroundColor: config.awarded.color, color: config.awarded.textColor }}>{config.awarded.label}</th>
                  {dayColumns.map(d => (
                    <th key={d} className="w-day num-cell" style={{ backgroundColor: config.days.color, color: config.days.textColor }}>{String(d).padStart(2, '0')}</th>
                  ))}
                  <th className="bg-slate-800" style={{ width: '5px' }}></th>
                </tr>
              </thead>
              <tbody>
                {displayedActivities.map((act, idx) => {
                  const scores = STATIC_SCORES[idx] || { max: 0, exc: 0, good: 0, low: 0, bad: 0 };
                  return (
                    <tr key={idx}>
                      <td className="w-serial text-center font-bold text-[9px] bg-white num-cell" style={{ padding: '1px' }}>{idx + 1}</td>
                      <td className="bg-[#E3F2FD] activity-cell" style={{ padding: '1px 4px' }}><span className="text-[10px] block leading-tight">{act.activity}</span></td>
                      <td className="bg-black text-white font-black text-[9px] num-cell">{scores.max}</td>
                      <td className="bg-[#F1F8E9] font-bold text-[8px] num-cell">{scores.exc}</td>
                      <td className="bg-[#E8EAF6] font-bold text-[8px] num-cell">{scores.good}</td>
                      <td className="bg-[#FFEBEE] font-bold text-[8px] num-cell">{scores.low}</td>
                      <td className="bg-[#FAFAFA] font-bold text-[8px] num-cell">{scores.bad}</td>
                      <td className="bg-[#DCE775] font-black text-[9px] num-cell relative">
                        <input type="number" value={act.awardedScore} onChange={(e) => handleCellChange(activeTab, idx, 'awardedScore', e.target.value)} className="w-full h-full bg-transparent border-none text-center outline-none focus:ring-1 ring-black/10 rounded" />
                      </td>
                      {dayColumns.map(d => {
                        const val = act.dailyScores[d - 1];
                        return <td key={d} className={`text-[8px] font-black num-cell ${!val || val === "0" ? 'text-slate-100' : 'text-slate-900'}`}>{val}</td>;
                      })}
                      <td className="bg-slate-200"></td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr className="bg-[#002060] text-white font-black">
                  <td colSpan={2} className="text-[10px] p-1 text-center uppercase">MONTHLY PERFORMANCE TOTAL</td>
                  <td className="text-[10px] num-cell">100</td>
                  <td colSpan={4}></td>
                  <td className="bg-[#AFB42B] text-black text-[10px] p-1 num-cell">{data.totalAwarded}</td>
                  <td colSpan={dayColumns.length + 1}></td>
                </tr>
              </tfoot>
            </table>
          </div>
          <div className="signatures-section">
            <div className="sig-block"><span className="sig-label">{sigLeft}</span></div>
            <div className="sig-block"><span className="sig-label">{sigMid}</span></div>
            <div className="sig-block"><span className="sig-label">{sigRight}</span><div className="mt-1 font-black text-[11px]">{customPreparedBy}</div></div>
          </div>
          <div className="page-footer">
             <span>{showPageNum ? `Page (${pageIndex + 1}) of (${totalPages})` : ""}</span>
             <span>{footerCopy}</span>
          </div>
        </div>
      </div>
    );
  };

  const RenderVerticalPage: React.FC<{ data: EvaluationData, pageIndex: number, config: TableHeaderConfig, totalPages: number }> = ({ data, pageIndex, config, totalPages }) => {
    // التحديث هنا لاستيعاب حتى 20 نشاطاً
    const activities = data.activities.slice(0, 20);
    const dayRowsPerPage = 10;
    const startDay = pageIndex * dayRowsPerPage + 1;
    const dayRange = Array.from({ length: dayRowsPerPage }, (_, i) => startDay + i).filter(d => d <= 40);

    return (
      <div className="page-container">
        <div className="pdf-export-content">
          <div className="formal-header">
            <div className="formal-header-left">
              <p className="text-[10px] font-bold text-slate-700">Support Services Division</p>
              <p className="text-[12px] font-black text-black">Environmental Services</p>
              <p className="text-[14px] font-black text-[#002060]">إدارة الخدمات البيئية الصحية</p>
            </div>
            <div className="formal-header-center">
              <p className="text-[10px] font-bold uppercase">KINGDOM OF SAUDI ARABIA</p>
              <p className="text-[10px] font-bold">National Guard Health Affairs</p>
              <p className="text-[8px] text-slate-500">King Abdul Aziz Medical City - Jeddah</p>
            </div>
            <div className="formal-header-right">
              {logo ? <img src={logo} alt="Logo" /> : <div className="text-[10px] text-slate-300 font-bold uppercase">LOGO</div>}
            </div>
          </div>
          <div className="h-[2px] bg-black my-1"></div>
          <h2 className="report-title-centered">MONTHLY INSPECTION & AUDIT REPORT HRA (VERTICAL)</h2>
          
          <div className="pdf-container mt-2">
            <table className="text-[8px] w-full border-2 border-black">
              <thead>
                <tr className="bg-[#002060] text-white">
                  <th style={{ width: '40px' }} className="border-white border">م</th>
                  <th style={{ width: '80px' }} className="border-white border">التاريخ</th>
                  <th style={{ width: '120px' }} className="border-white border">المنطقة</th>
                  {activities.map((_, i) => (
                    <th key={i} className="text-white font-black text-center border-white border text-[10px]">{i + 1}</th>
                  ))}
                  <th className="bg-slate-800 text-white border-white border" style={{ width: '60px' }}>المجموع</th>
                </tr>
                <tr className="bg-slate-50">
                  <th colSpan={3} className="text-center px-1 py-2 font-black text-[10px] bg-slate-200 border-black border">أنشطة القسم (Activity Legend)</th>
                  {activities.map((a, i) => (
                    <th key={i} className="p-1 text-center align-middle bg-white border-black border" style={{ height: 'auto', minHeight: '80px' }}>
                      <div className="text-[7px] font-black leading-tight break-words text-slate-900" style={{ width: '100%', wordBreak: 'break-word', whiteSpace: 'normal', direction: 'rtl' }}>
                        {a.activity}
                      </div>
                    </th>
                  ))}
                  <th className="bg-slate-200 border-black border">---</th>
                </tr>
                {[
                  { label: 'القصوى', field: 'max', color: '#000', text: '#fff' },
                  { label: 'ممتاز', field: 'exc', color: '#92D050', text: '#000' },
                  { label: 'جيد', field: 'good', color: '#7030A0', text: '#fff' },
                  { label: 'منخفض', field: 'low', color: '#FF0000', text: '#fff' },
                  { label: 'سيء', field: 'bad', color: '#A6A6A6', text: '#fff' },
                  { label: 'الممنوحة', field: 'awarded', color: '#C4D79B', text: '#000' }
                ].map((t, tidx) => (
                  <tr key={tidx}>
                    <th colSpan={3} className="text-center px-1 font-black border-black border text-[9px]" style={{ backgroundColor: t.color, color: t.text }}>{t.label}</th>
                    {activities.map((a, i) => {
                      const s = STATIC_SCORES[i] || { max: 0, exc: 0, good: 0, low: 0, bad: 0 };
                      const val = (t.field === 'awarded') ? a.awardedScore : (s as any)[t.field];
                      return <td key={i} className="text-center font-black border-black border text-[9px]" style={{ backgroundColor: t.color, color: t.text }}>{val}</td>;
                    })}
                    <td style={{ backgroundColor: t.color, color: t.text }} className="text-center font-black border-black border text-[9px]">
                      {t.field === 'max' ? '100' : (t.field === 'awarded' ? data.totalAwarded : '')}
                    </td>
                  </tr>
                ))}
              </thead>
              <tbody>
                {dayRange.map(d => {
                  let daySum = 0;
                  activities.forEach(a => daySum += (parseFloat(String(a.dailyScores[d-1])) || 0));
                  return (
                    <tr key={d} className="h-6">
                      <td className="text-center font-black bg-slate-50 border-black border text-[10px]">{String(d).padStart(2, '0')}</td>
                      <td className="text-center text-[8px] border-black border font-bold">{customDate}</td>
                      <td className="text-center text-[8px] border-black border font-bold">{customRegion}</td>
                      {activities.map((a, i) => (
                        <td key={i} className="text-center num-cell border-black border font-black text-[10px]">{a.dailyScores[d-1] || ""}</td>
                      ))}
                      <td className="bg-slate-50 text-center font-black border-black border text-[10px]">{daySum > 0 ? daySum.toFixed(1) : ""}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          
          <div className="signatures-section mt-auto">
            <div className="sig-block"><span className="sig-label">{sigLeft}</span></div>
            <div className="sig-block"><span className="sig-label">{sigMid}</span></div>
            <div className="sig-block"><span className="sig-label">{sigRight}</span><div className="mt-1 font-black text-[11px]">{customPreparedBy}</div></div>
          </div>
          <div className="page-footer">
             <span>{showPageNum ? `Page (${pageIndex + 1}) of (${totalPages})` : ""}</span>
             <span>{footerCopy}</span>
          </div>
        </div>
      </div>
    );
  };

  return (
    <div className="min-h-screen bg-[#f1f5f9] p-4 md:p-8 rtl font-['Cairo'] pb-32">
      <div className="max-w-[1350px] mx-auto">
        <div className="fixed top-6 left-1/2 -translate-x-1/2 z-[9999] flex flex-col gap-2 w-full max-w-md no-print px-4">
          {toasts.map(toast => (
            <div key={toast.id} className={`flex items-center gap-3 p-4 rounded-2xl shadow-2xl border animate-in slide-in-from-top-4 duration-300 ${
              toast.type === 'error' ? 'bg-red-50 border-red-200 text-red-800' : 
              toast.type === 'success' ? 'bg-emerald-50 border-emerald-200 text-emerald-800' : 
              'bg-blue-50 border-blue-200 text-blue-800'
            }`}>
              {toast.type === 'error' && <XCircle className="w-5 h-5 flex-shrink-0" />}
              {toast.type === 'success' && <CheckCircle2 className="w-5 h-5 flex-shrink-0" />}
              {toast.type === 'info' && <Info className="w-5 h-5 flex-shrink-0" />}
              <p className="text-sm font-bold flex-1 leading-tight">{toast.message}</p>
            </div>
          ))}
        </div>
        
        <header className="mb-8 flex flex-col md:flex-row justify-between items-center no-print gap-4 bg-white p-6 rounded-[2.5rem] shadow-xl border border-white">
          <div className="flex items-center gap-4">
            <div className="bg-gradient-to-br from-[#003366] to-[#001f3f] p-4 rounded-3xl shadow-lg rotate-3"><FileSpreadsheet className="text-white w-8 h-8" /></div>
            <div>
              <h1 className="text-3xl font-black text-slate-900 leading-none mb-1 tracking-tighter">AuditPro HRA <span className="text-blue-600">v2.6</span></h1>
              <p className="text-slate-400 font-bold text-[12px] uppercase tracking-widest">إدارة الخدمات البيئية الصحية</p>
            </div>
          </div>
          <div className="flex flex-wrap justify-center gap-2">
            {reports.length > 0 && (
              <div className="flex items-center bg-slate-100 p-1 rounded-2xl border border-slate-200 ml-2">
                <button onClick={() => setReportLayout('horizontal')} className={`px-4 py-2 rounded-xl font-bold text-xs transition-all flex items-center gap-2 ${reportLayout === 'horizontal' ? 'bg-[#003366] text-white shadow-md' : 'text-slate-500 hover:text-[#003366]'}`}><Layout className="w-4 h-4" /> أفقي</button>
                <button onClick={() => setReportLayout('vertical')} className={`px-4 py-2 rounded-xl font-bold text-xs transition-all flex items-center gap-2 ${reportLayout === 'vertical' ? 'bg-[#003366] text-white shadow-md' : 'text-slate-500 hover:text-[#003366]'}`}><Layers className="w-4 h-4" /> نمط رأسي</button>
              </div>
            )}
            <button onClick={() => logoInputRef.current?.click()} className="p-3 bg-white text-emerald-600 border border-emerald-100 rounded-2xl hover:bg-emerald-50 transition-all shadow-sm"><ImageIcon className="w-6 h-6" /></button>
            <button onClick={() => setShowSettings(!showSettings)} className={`p-3 rounded-2xl transition-all shadow-sm ${showSettings ? 'bg-[#003366] text-white' : 'bg-white text-slate-600 border border-slate-100'}`}><Settings className="w-6 h-6" /></button>
            <button onClick={() => fileInputRef.current?.click()} className="bg-slate-900 text-white px-6 py-3 rounded-2xl font-black text-sm flex items-center gap-2 hover:bg-black shadow-lg transition-transform hover:scale-105 active:scale-95"><FileUp className="w-5 h-5" /> رفع الملف</button>
            
            {reports.length > 0 && (
              <div className="flex gap-2">
                <button onClick={generateAiInsight} disabled={isAnalyzing} className="bg-gradient-to-r from-purple-600 to-indigo-600 text-white px-6 py-3 rounded-2xl font-black text-sm flex items-center gap-2 hover:shadow-purple-200 shadow-lg disabled:opacity-50"><Sparkles className={`w-5 h-5 ${isAnalyzing ? 'animate-pulse' : ''}`} /> {isAnalyzing ? 'جاري التحليل...' : 'تحليل AI'}</button>
                <button onClick={handleDownloadPDF} disabled={isSaving} className="bg-[#003366] text-white px-6 py-3 rounded-2xl font-black text-sm flex items-center gap-2 hover:bg-[#002244] shadow-lg"><Save className="w-5 h-5" /> PDF</button>
                <button onClick={handleExportExcel} className="bg-emerald-700 text-white px-6 py-3 rounded-2xl font-black text-sm flex items-center gap-2 hover:bg-emerald-800 shadow-lg"><Download className="w-5 h-5" /> Excel</button>
                <button onClick={() => window.print()} className="bg-emerald-600 text-white p-3 rounded-2xl hover:bg-emerald-700 shadow-lg"><Printer className="w-5 h-5" /></button>
              </div>
            )}
          </div>
          <input type="file" ref={fileInputRef} onChange={handleFileUpload} accept=".xlsx, .xls" className="hidden" />
          <input type="file" ref={logoInputRef} onChange={handleLogoUpload} accept="image/*" className="hidden" />
        </header>

        {showSettings && (
          <div className="no-print bg-white p-8 rounded-[3rem] shadow-2xl border-4 border-slate-50 mb-8 animate-in slide-in-from-top duration-500">
             <div className="grid grid-cols-1 lg:grid-cols-2 gap-10">
              <div className="space-y-6">
                <div className="flex items-center gap-2 text-[#003366] mb-4"><Layout className="w-5 h-5" /><h3 className="font-black text-xl">إعدادات التقرير</h3></div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  <div className="space-y-2">
                    <label className="flex items-center gap-2 text-[11px] font-black text-slate-500 uppercase"><MapPin className="w-3 h-3"/> المنطقة</label>
                    <input type="text" value={customRegion} onChange={(e) => setCustomRegion(e.target.value)} className="w-full px-4 py-3 rounded-xl border border-slate-200 bg-slate-50 font-bold text-sm focus:ring-2 ring-blue-500 outline-none" />
                  </div>
                  <div className="space-y-2">
                    <label className="flex items-center gap-2 text-[11px] font-black text-slate-500 uppercase"><User className="w-3 h-3"/> المفتش</label>
                    <input type="text" value={customPreparedBy} onChange={(e) => setCustomPreparedBy(e.target.value)} className="w-full px-4 py-3 rounded-xl border border-slate-200 bg-slate-50 font-bold text-sm focus:ring-2 ring-blue-500 outline-none" />
                  </div>
                </div>
              </div>
              <div className="bg-slate-50 p-6 rounded-[2rem] border border-slate-100">
                <h4 className="font-black text-sm mb-4 text-slate-500 uppercase flex items-center gap-2"><TrendingUp className="w-4 h-4" /> ملخص سريع للأداء</h4>
                {stats ? (
                  <div className="grid grid-cols-3 gap-4">
                    <div className="bg-white p-4 rounded-2xl shadow-sm border border-slate-100">
                      <p className="text-[10px] font-black text-slate-400">المتوسط</p>
                      <p className="text-xl font-black text-blue-600">{stats.avg}</p>
                    </div>
                    <div className="bg-white p-4 rounded-2xl shadow-sm border border-slate-100">
                      <p className="text-[10px] font-black text-slate-400">أعلى أداء</p>
                      <p className="text-sm font-black text-emerald-600 truncate">{stats.top.awardedScore}</p>
                    </div>
                    <div className="bg-white p-4 rounded-2xl shadow-sm border border-slate-100">
                      <p className="text-[10px] font-black text-slate-400">أقل أداء</p>
                      <p className="text-sm font-black text-red-600 truncate">{stats.bottom.awardedScore}</p>
                    </div>
                  </div>
                ) : <p className="text-xs text-slate-400 text-center py-4">ارفع ملفاً لعرض الإحصائيات</p>}
              </div>
            </div>
          </div>
        )}

        {reports.length > 0 && (
          <div className="space-y-8 animate-in fade-in duration-700">
            {aiAnalysis && (
              <div className="no-print bg-gradient-to-r from-blue-50 to-indigo-50 p-8 rounded-[3rem] border-2 border-white shadow-xl relative overflow-hidden group">
                <div className="absolute top-0 right-0 p-8 opacity-5 group-hover:scale-110 transition-transform"><Sparkles className="w-32 h-32" /></div>
                <div className="flex items-center gap-3 mb-4 text-indigo-700">
                  <Sparkles className="w-6 h-6 animate-pulse" />
                  <h3 className="text-xl font-black">التحليل الذكي للتقرير</h3>
                </div>
                <div className="prose prose-slate max-w-none">
                  <div className="text-slate-700 font-bold leading-relaxed whitespace-pre-wrap text-sm md:text-base">{aiAnalysis}</div>
                </div>
                <button onClick={() => setAiAnalysis(null)} className="absolute top-4 left-4 p-2 text-slate-400 hover:text-red-500"><Trash2 className="w-5 h-5" /></button>
              </div>
            )}

            <div className="no-print flex gap-2 overflow-x-auto pb-4 scrollbar-hide">
              {reports.map((r, i) => (
                <button key={i} onClick={() => setActiveTab(i)} className={`whitespace-nowrap px-8 py-4 rounded-[2rem] font-black text-xs border-2 transition-all ${activeTab === i ? 'bg-[#003366] text-white border-[#003366] shadow-xl scale-105' : 'bg-white text-slate-400 border-slate-100 hover:border-slate-300'}`}>{r.sheetName}</button>
              ))}
            </div>

            <div className="flex flex-col items-center bg-slate-100/80 p-6 md:p-12 rounded-[5rem] shadow-inner gap-4 overflow-x-auto border-8 border-white">
              <div ref={reportRef} className="pdf-export-content-wrapper flex flex-col gap-0 shadow-[0_30px_60px_-15px_rgba(0,0,0,0.3)] origin-top scale-[0.55] lg:scale-100 transition-transform bg-white">
                {reportLayout === 'horizontal' ? (
                  [0, 1, 2, 3].map((idx) => <RenderHorizontalPage key={idx} data={reports[activeTab]} pageIndex={idx} config={headerConfig} totalPages={4} />)
                ) : (
                  [0, 1, 2, 3].map((idx) => <RenderVerticalPage key={idx} data={reports[activeTab]} pageIndex={idx} config={headerConfig} totalPages={4} />)
                )}
              </div>
            </div>
          </div>
        )}

        {loading && (
          <div className="flex flex-col items-center justify-center py-40 bg-white rounded-[5rem] shadow-2xl max-w-2xl mx-auto border-4 border-slate-50">
            <div className="relative w-24 h-24 mb-8">
              <div className="absolute inset-0 border-[12px] border-slate-50 rounded-full"></div>
              <div className="absolute inset-0 border-[12px] border-t-blue-600 rounded-full animate-spin"></div>
            </div>
            <p className="font-black text-2xl text-slate-900 tracking-tight">جاري معالجة بيانات الإكسل...</p>
            <p className="text-slate-400 font-bold mt-2">لحظات ويصبح تقريرك جاهزاً</p>
          </div>
        )}

        {!reports.length && !loading && (
          <div className="bg-white border-8 border-dashed border-slate-100 rounded-[6rem] p-40 text-center shadow-sm max-w-4xl mx-auto group">
            <div className="bg-slate-50 w-32 h-32 rounded-[3rem] flex items-center justify-center mx-auto mb-10 group-hover:rotate-12 transition-transform duration-500"><FileUp className="w-16 h-16 text-blue-300" /></div>
            <h2 className="text-5xl font-black text-slate-900 mb-6 tracking-tight">ابدأ تجربتك الاحترافية</h2>
            <p className="text-slate-400 text-xl font-bold mb-12 max-w-md mx-auto">ارفع ملف الإكسل وسنقوم بالباقي من تنسيق، تحليل إحصائي، وتقارير PDF ذكية.</p>
            <button onClick={() => fileInputRef.current?.click()} className="bg-gradient-to-br from-[#003366] to-blue-900 text-white px-20 py-8 rounded-[3rem] font-black text-2xl shadow-[0_20px_40px_-10px_rgba(0,51,102,0.4)] hover:scale-105 transition-all active:scale-95">اختر الملف الآن</button>
          </div>
        )}
      </div>
    </div>
  );
};

export default App;
