
import * as XLSX from 'xlsx';
import { EvaluationData, ActivityRow, EvaluationMetadata } from '../types';

/**
 * تنظيف النص بشكل عميق جداً للتعامل مع كافة أشكال الكتابة العربية
 */
const cleanStr = (s: any) => {
  if (!s) return "";
  return String(s)
    .replace(/[\s\:\-\_\.\(\)\[\]\/\\]/g, "")
    .replace(/[أإآ]/g, "ا")
    .replace(/[ة]/g, "ه")
    .replace(/[ى]/g, "ي")
    .trim();
};

const findMetadataValue = (data: any[][], label: string): string => {
  const target = cleanStr(label);
  for (let r = 0; r < Math.min(data.length, 50); r++) {
    const row = data[r] || [];
    for (let c = 0; c < row.length; c++) {
      const cellVal = cleanStr(row[c]);
      if (cellVal && cellVal.includes(target)) {
        if (row[c + 1] && String(row[c + 1]).trim() !== "" && cleanStr(row[c + 1]) !== target) {
          return String(row[c + 1]).trim();
        }
        if (data[r + 1] && data[r + 1][c] && String(data[r + 1][c]).trim() !== "" && cleanStr(data[r + 1][c]) !== target) {
          return String(data[r + 1][c]).trim();
        }
      }
    }
  }
  return "";
};

export const parseExcel = (buffer: ArrayBuffer): EvaluationData[] => {
  const workbook = XLSX.read(buffer, { type: 'array' });
  const allReports: EvaluationData[] = [];

  workbook.SheetNames.forEach(sheetName => {
    const worksheet = workbook.Sheets[sheetName];
    const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, raw: false, defval: "" }) as any[][];

    if (jsonData.length < 5) return;

    const metadata: EvaluationMetadata = {
      category: sheetName,
      region: findMetadataValue(jsonData, "المنطقة"),
      month: findMetadataValue(jsonData, "الشهر"),
      date: findMetadataValue(jsonData, "التاريخ"),
      supervisor: findMetadataValue(jsonData, "المراقب") || findMetadataValue(jsonData, "المشرف"),
      reportCount: findMetadataValue(jsonData, "العدد"),
    };

    let headerRowIndex = -1;
    let colIndices = { activity: -1, max: -1, exc: -1, good: -1, low: -1, bad: -1, awarded: -1, daysStart: -1 };

    for (let i = 0; i < Math.min(jsonData.length, 120); i++) {
      const row = jsonData[i].map(c => cleanStr(c));
      const dayOneIdx = row.findIndex(c => c === '1' || c === '01');
      const hasDays = dayOneIdx !== -1 && (row[dayOneIdx + 1] === '2' || row[dayOneIdx + 1] === '02');
      const hasKeywords = row.some(c => c.includes('انشطه') || c.includes('البيان') || c.includes('المهمه') || c.includes('النشاط') || c.includes('العمل'));

      if (hasKeywords || hasDays) {
        headerRowIndex = i;
        if (hasDays && colIndices.daysStart === -1) colIndices.daysStart = dayOneIdx;
        
        jsonData[i].forEach((rawCell, idx) => {
          const cell = cleanStr(rawCell);
          if (cell.includes('انشطه') || cell.includes('البيان') || cell.includes('المهمه')) colIndices.activity = idx;
          if (cell.includes('القصوى')) colIndices.max = idx;
          if (cell.includes('ممتاز')) colIndices.exc = idx;
          if (cell.includes('جيد')) colIndices.good = idx;
          if (cell.includes('منخفض')) colIndices.low = idx;
          if (cell.includes('سي')) colIndices.bad = idx;
          if (cell.includes('الممنوحه')) colIndices.awarded = idx;
          if ((cell === '1' || cell === '01') && colIndices.daysStart === -1) colIndices.daysStart = idx;
        });
        
        if (colIndices.activity !== -1 || colIndices.daysStart !== -1) break;
      }
    }

    if (headerRowIndex === -1) {
       for (let i = 5; i < Math.min(jsonData.length, 50); i++) {
         const row = jsonData[i];
         if (row.length > 10 && String(row[1] || "").length > 5 && !isNaN(parseFloat(String(row[2])))) {
            headerRowIndex = i - 1;
            colIndices.activity = 1;
            colIndices.max = 2;
            colIndices.daysStart = 8;
            break;
         }
       }
    }

    if (headerRowIndex === -1) return;

    const activities: ActivityRow[] = [];
    const parseNum = (val: any) => {
      if (val === undefined || val === null || val === "") return 0;
      const n = parseFloat(String(val).replace(/[^\d.-]/g, ''));
      return isNaN(n) ? 0 : n;
    };

    for (let i = headerRowIndex + 1; i < jsonData.length; i++) {
      const row = jsonData[i];
      if (!row || row.length < 5) continue;

      const activityText = String(row[colIndices.activity !== -1 ? colIndices.activity : 1] || "").trim();
      if (!activityText || cleanStr(activityText).includes('مجموع') || cleanStr(activityText).includes('الاجمالي')) {
        if (activities.length > 0) break; else continue;
      }
      if (cleanStr(activityText).includes('انشطهالقسم') || cleanStr(activityText) === 'البيان') continue;

      const dStart = colIndices.daysStart !== -1 ? colIndices.daysStart : 8;
      // سحب حتى 45 يوماً
      const dailyScores = row.slice(dStart, dStart + 45).map(v => String(v !== undefined && v !== null ? v : "").trim());

      const numericScores = dailyScores
        .map(s => parseFloat(s.replace(/[^\d.-]/g, '')))
        .filter(n => !isNaN(n));
      
      const avg = numericScores.length > 0 ? numericScores.reduce((a, b) => a + b, 0) / numericScores.length : 0;

      activities.push({
        index: (activities.length + 1),
        activity: activityText,
        maxScore: colIndices.max !== -1 ? parseNum(row[colIndices.max]) : parseNum(row[2]),
        excellent: colIndices.exc !== -1 ? parseNum(row[colIndices.exc]) : 0,
        good: colIndices.good !== -1 ? parseNum(row[colIndices.good]) : 0,
        low: colIndices.low !== -1 ? parseNum(row[colIndices.low]) : 0,
        bad: colIndices.bad !== -1 ? parseNum(row[colIndices.bad]) : 0,
        awardedScore: Number(avg.toFixed(2)),
        dailyScores: dailyScores
      });
    }

    if (activities.length > 0) {
      const total = activities.reduce((sum, act) => sum + act.awardedScore, 0);
      allReports.push({
        sheetName,
        metadata,
        activities,
        totalAwarded: Number(total.toFixed(2)),
        notes: ""
      });
    }
  });

  return allReports;
};
