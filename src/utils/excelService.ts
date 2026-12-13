import * as XLSX from 'xlsx';
import {
  CellPatch,
  CellValue,
  ColumnOption,
  SheetData,
  SheetMapping,
  SheetProtectionMeta,
} from '../types';
import {
  colIndexToLetter,
  inspectXlsxProtection,
  patchXlsxPreservingOriginal,
} from './ooxmlPreserve';
import { parseNumericCell } from './ruleEngine';

export const columnIndexToLetter = colIndexToLetter;

export function emptyProtectionMeta(): SheetProtectionMeta {
  return {
    isProtected: false,
    unlockedCells: new Set<string>(),
    formulaCells: new Set<string>(),
    unlockedColumns: new Set<number>(),
  };
}

export function isCellUnlocked(
  sheet: SheetData,
  rowIdx: number,
  colIdx: number
): boolean {
  const ref = `${colIndexToLetter(colIdx)}${rowIdx + 1}`.toUpperCase();
  if (sheet.protection.formulaCells.has(ref)) {
    return false;
  }
  if (sheet.protection.isProtected) {
    return sheet.protection.unlockedCells.has(ref);
  }
  return true;
}

export interface ParsedWorkbookResult {
  fileName: string;
  isXlsx: boolean;
  rawBuffer: ArrayBuffer | null;
  workbook: XLSX.WorkBook;
  sheets: SheetData[];
}

export async function parseExcelFile(file: File): Promise<ParsedWorkbookResult> {
  const buffer = await file.arrayBuffer();
  const isXlsx = /\.xlsx$/i.test(file.name);
  const workbook = XLSX.read(buffer, { type: 'array' });

  const protectionMap = isXlsx ? await inspectXlsxProtection(buffer) : {};

  const sheets: SheetData[] = workbook.SheetNames.map((name) => {
    const ws = workbook.Sheets[name];
    const refStr = ws['!ref'] || 'A1';
    const decoded = XLSX.utils.decode_range(refStr);
    const anchoredRange = {
      s: { r: 0, c: 0 },
      e: { r: Math.max(0, decoded.e.r), c: Math.max(0, decoded.e.c) },
    };

    const rows = XLSX.utils.sheet_to_json<CellValue[]>(ws, {
      header: 1,
      defval: '',
      blankrows: true,
      range: anchoredRange,
    });
    const maxCols = Math.max(
      anchoredRange.e.c + 1,
      rows.reduce((max, r) => Math.max(max, r.length), 0)
    );
    const normalized = rows.map((r) => {
      const copy = [...r];
      while (copy.length < maxCols) copy.push('');
      return copy;
    });
    const merges = (ws['!merges'] || []).map((m) => ({
      s: { r: m.s.r, c: m.s.c },
      e: { r: m.e.r, c: m.e.c },
    }));
    return {
      name,
      rows: normalized,
      protection: protectionMap[name] || emptyProtectionMeta(),
      merges,
    };
  });

  return {
    fileName: file.name,
    isXlsx,
    rawBuffer: isXlsx ? buffer : null,
    workbook,
    sheets,
  };
}

export function createSampleWorkbook(): ParsedWorkbookResult {
  const wb = XLSX.utils.book_new();
  wb.Workbook = { Views: [{ RTL: true }] };

  const sheet1Data: CellValue[][] = [
    ['الجمهورية الجزائرية الديمقراطية الشعبية — وزارة التربية الوطنية'],
    ['كشف نقاط الفصل الأول — المادة: الرياضيات — الأستاذ: نموذج تجريبي'],
    [
      'الرقم',
      'الاسم واللقب',
      'تاريخ الميلاد',
      'القسم',
      'التقويم (E)',
      'النشاط',
      'الفرض (G)',
      'الاختبار (H)',
      'التقديرات (I)',
      'الإرشادات (J)',
    ],
    [1, 'أمين بن علي', '2011-03-14', '1 م 1', 18, 'نشيط', 17, 17.5, '', ''],
    [2, 'سارة منصوري', '2011-06-22', '1 م 1', 15, 'مشاركة جيدة', 14, 14.5, '', ''],
    [3, 'يوسف بوزيد', '2011-01-09', '1 م 1', 12, 'متوسط', 11, 11.5, '', ''],
    [4, 'مريم قاسمي', '2011-09-30', '1 م 1', 10, 'هادئة', 9, 8.5, '', ''],
    [5, 'عمر درويش', '2011-05-11', '1 م 1', 7, 'يحتاج تركيز', 6.5, 6.0, '', ''],
    [6, 'نور الهدى خالدي', '2011-11-02', '1 م 1', 19, 'ممتازة', 18.5, 18.0, '', ''],
    [7, 'إسلام رحماني', '2011-04-18', '1 م 1', 13, 'منضبط', 12.5, 13.0, '', ''],
    [8, 'آية سليماني', '2011-08-25', '1 م 1', 11, 'مجتهدة', 9.0, 9.5, '', ''],
    [9, 'كريم بلحاج', '2011-02-19', '1 م 1', 8, 'قليل الانتباه', 7.0, 6.5, '', ''],
    [10, 'فاطمة الزهراء', '2011-12-05', '1 م 1', 16, 'متفوقة', 15.0, 15.5, '', ''],
    [11, 'هبة الله عيساوي', '2011-07-12', '1 م 1', '', '', '', '', '', ''],
  ];

  const sheet2Data: CellValue[][] = [
    ['الجمهورية الجزائرية الديمقراطية الشعبية — وزارة التربية الوطنية'],
    ['كشف نقاط الفصل الأول — المادة: الرياضيات — القسم 1 م 2'],
    [
      'الرقم',
      'الاسم واللقب',
      'تاريخ الميلاد',
      'القسم',
      'التقويم (E)',
      'النشاط',
      'الفرض (G)',
      'الاختبار (H)',
      'التقديرات (I)',
      'الإرشادات (J)',
    ],
    [1, 'زكرياء طاهري', '2011-04-01', '1 م 2', 16.5, 'ممتاز', 16, 15.5, '', ''],
    [2, 'إيمان جابري', '2011-09-14', '1 م 2', 12.5, 'حسنة', 11.5, 12.0, '', ''],
    [3, 'رياض مقداد', '2011-10-08', '1 م 2', 8.5, 'بطيء', 7.5, 7.0, '', ''],
    [4, 'شيماء بن يوسف', '2011-01-27', '1 م 2', 14.0, 'مجتهدة', 13.5, 14.5, '', ''],
  ];

  const ws1 = XLSX.utils.aoa_to_sheet(sheet1Data);
  const ws2 = XLSX.utils.aoa_to_sheet(sheet2Data);
  ws1['!views'] = [{ rightToLeft: true }];
  ws2['!views'] = [{ rightToLeft: true }];

  XLSX.utils.book_append_sheet(wb, ws1, 'القسم 1 م 1');
  XLSX.utils.book_append_sheet(wb, ws2, 'القسم 1 م 2');

  const outArray = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;

  return {
    fileName: 'نموذج_كشف_النقاط.xlsx',
    isXlsx: true,
    rawBuffer: outArray,
    workbook: wb,
    sheets: [
      { name: 'القسم 1 م 1', rows: sheet1Data, protection: emptyProtectionMeta(), merges: [] },
      { name: 'القسم 1 م 2', rows: sheet2Data, protection: emptyProtectionMeta(), merges: [] },
    ],
  };
}

export function downloadBlankTemplate(): void {
  const wb = XLSX.utils.book_new();
  wb.Workbook = { Views: [{ RTL: true }] };
  const rows: CellValue[][] = [
    ['كشف نقاط الفصل — نموذج فارغ'],
    [
      'الرقم',
      'الاسم واللقب',
      'تاريخ الميلاد',
      'القسم',
      'التقويم (E)',
      'النشاط',
      'الفرض (G)',
      'الاختبار (H)',
      'التقديرات (I)',
      'الإرشادات (J)',
    ],
    [1, 'مثال: تلميذ أول', '2011-05-10', '1 م 1', 15, '', 14, 14.5, '', ''],
    [2, 'مثال: تلميذ ثاني', '2011-08-21', '1 م 1', 9.5, '', 8.5, 9, '', ''],
    [3, 'مثال: تلميذ ثالث', '2011-02-17', '1 م 1', 7, '', 6.5, 6, '', ''],
  ];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!views'] = [{ rightToLeft: true }];
  ws['!cols'] = [
    { wch: 7 },
    { wch: 22 },
    { wch: 14 },
    { wch: 10 },
    { wch: 12 },
    { wch: 12 },
    { wch: 12 },
    { wch: 12 },
    { wch: 16 },
    { wch: 30 },
  ];
  XLSX.utils.book_append_sheet(wb, ws, 'قائمة التلاميذ');
  XLSX.writeFile(wb, 'نموذج_كشف_النقاط_E_G_H.xlsx');
}

function normalizeHeaderText(val: CellValue): string {
  return String(val ?? '')
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '')
    .replace(/[أإآ]/g, 'ا')
    .replace(/ة/g, 'ه')
    .replace(/ى/g, 'ي')
    .trim()
    .toLowerCase();
}

function getEffectiveHeaderText(
  rows: CellValue[][],
  merges: SheetData['merges'],
  rowIdx: number,
  colIdx: number
): string {
  const direct = rows[rowIdx]?.[colIdx];
  const directStr = direct !== undefined && direct !== null ? String(direct).trim() : '';
  if (directStr) return directStr;
  if (!merges || merges.length === 0) return '';

  for (const m of merges) {
    if (
      rowIdx >= m.s.r &&
      rowIdx <= m.e.r &&
      colIdx >= m.s.c &&
      colIdx <= m.e.c
    ) {
      const origin = rows[m.s.r]?.[m.s.c];
      const originStr = origin !== undefined && origin !== null ? String(origin).trim() : '';
      if (originStr) return originStr;
    }
  }
  return '';
}

export function getColumnOptions(
  rows: CellValue[][],
  headerRowIndex: number,
  protection?: SheetProtectionMeta,
  merges?: SheetData['merges']
): ColumnOption[] {
  const maxCols = rows.reduce((max, r) => Math.max(max, r.length), 0);
  const options: ColumnOption[] = [];
  for (let i = 0; i < maxCols; i++) {
    const letter = colIndexToLetter(i);
    const clean = getEffectiveHeaderText(rows, merges, headerRowIndex, i);
    const hasUnlockedCells = protection?.isProtected
      ? protection.unlockedColumns.has(i)
      : undefined;
    options.push({
      index: i,
      letter,
      label: clean ? `${letter} — ${clean}` : `العمود ${letter} (عمود ${i + 1})`,
      hasUnlockedCells,
    });
  }
  return options;
}

export function detectSheetMapping(sheet: SheetData): SheetMapping {
  const { rows, merges } = sheet;
  const maxCols = rows.reduce((max, r) => Math.max(max, r.length), 0);

  if (rows.length === 0) {
    return {
      headerRowIndex: 0,
      startRowIndex: 1,
      endRowIndex: 0,
      sourceMode: 'formula',
      sourceColIndex: 4,
      formula: {
        col1Index: 4,
        weight1: 1,
        col2Index: 6,
        weight2: 1,
        col3Index: 7,
        weight3: 2,
        divisor: 4,
        treatEmptyAsZero: false,
      },
      appreciationColIndex: 8,
      guidanceColIndex: 9,
      overwriteExisting: true,
    };
  }

  const headerKeywords = [
    'الرقم',
    'الاسم',
    'اللقب',
    'التلميذ',
    'المعدل',
    'التقويم',
    'الفرض',
    'الاختبار',
    'الملاحظ',
    'التقدير',
    'تقدير',
    'الارشاد',
    'توجيه',
    'النقطه',
    'nom',
    'prenom',
    'moy',
    'note',
    'observation',
    'appreciation',
    'name',
    'average',
    'grade',
  ];

  let headerRowIndex = 0;
  let bestScore = -1;
  for (let r = 0; r < Math.min(rows.length, 30); r++) {
    const effectiveCells = Array.from({ length: maxCols }, (_, c) =>
      getEffectiveHeaderText(rows, merges, r, c)
    );
    const nonEmpty = effectiveCells.filter((c) => c !== '');
    const numericCount = effectiveCells.filter((c) => parseNumericCell(c) !== null).length;
    const textCells = nonEmpty.length - numericCount;
    if (nonEmpty.length < 2 || textCells === 0) continue;

    const rowText = normalizeHeaderText(nonEmpty.join(' '));
    const keywordHits = headerKeywords.filter((kw) => rowText.includes(kw)).length;

    const nextRow = rows[r + 1] || [];
    const nextNumeric = nextRow.filter((c) => parseNumericCell(c) !== null).length;

    const score = keywordHits * 10 + textCells * 2 + (nextNumeric >= 1 ? 4 : 0);
    if (score > bestScore) {
      bestScore = score;
      headerRowIndex = r;
    }
  }

  // Advance startRowIndex past any vertical merges extending down from headerRowIndex
  let headerBlockEndRow = headerRowIndex;
  if (merges && merges.length > 0) {
    for (const m of merges) {
      if (m.s.r === headerRowIndex && m.e.r > headerBlockEndRow && m.e.r <= headerRowIndex + 2) {
        headerBlockEndRow = m.e.r;
      }
    }
  }

  const startRowIndex = Math.min(headerBlockEndRow + 1, Math.max(0, rows.length - 1));
  let endRowIndex = rows.length - 1;
  while (
    endRowIndex > startRowIndex &&
    rows[endRowIndex].every((c) => String(c ?? '').trim() === '')
  ) {
    endRowIndex--;
  }

  const clampCol = (preferred: number) =>
    maxCols > 0 ? Math.min(preferred, maxCols - 1) : preferred;

  // Default exact mapping: E (4), G (6), H (7) -> I (8) التقديرات, J (9) الإرشادات
  const hasStandardCols = maxCols >= 8;
  const col1Index = clampCol(4);
  const col2Index = clampCol(6);
  const col3Index = clampCol(7);

  let appreciationColIndex = maxCols >= 9 ? 8 : clampCol(Math.max(0, maxCols - 2));
  let guidanceColIndex = maxCols >= 10 ? 9 : clampCol(Math.max(0, maxCols - 1));

  let explicitAppreciationCol: number | null = null;
  let explicitGuidanceCol: number | null = null;

  for (let c = 0; c < maxCols; c++) {
    const txt = normalizeHeaderText(getEffectiveHeaderText(rows, merges, headerRowIndex, c));
    if (!txt) continue;

    if (
      txt.includes('تقدير') ||
      txt.includes('تقييم') ||
      txt.includes('appreciation') ||
      txt.includes('mention') ||
      txt.includes('assessment')
    ) {
      explicitAppreciationCol = c;
    } else if (
      txt.includes('ارشاد') ||
      txt.includes('توجيه') ||
      txt.includes('guidance') ||
      txt.includes('ملاحظ')
    ) {
      explicitGuidanceCol = c;
    }
  }

  if (explicitAppreciationCol !== null) {
    appreciationColIndex = explicitAppreciationCol;
  }
  if (explicitGuidanceCol !== null && explicitGuidanceCol !== appreciationColIndex) {
    guidanceColIndex = explicitGuidanceCol;
  } else if (guidanceColIndex === appreciationColIndex && maxCols > appreciationColIndex + 1) {
    guidanceColIndex = appreciationColIndex + 1;
  }

  return {
    headerRowIndex,
    startRowIndex,
    endRowIndex,
    sourceMode: hasStandardCols ? 'formula' : 'single',
    sourceColIndex: clampCol(4),
    formula: {
      col1Index,
      weight1: 1,
      col2Index,
      weight2: 1,
      col3Index,
      weight3: 2,
      divisor: 4,
      treatEmptyAsZero: false,
    },
    appreciationColIndex,
    guidanceColIndex,
    overwriteExisting: true,
  };
}

function triggerBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

export async function exportWorkbookFile(
  rawBuffer: ArrayBuffer | null,
  baseWorkbook: XLSX.WorkBook,
  patchesBySheet: Record<string, CellPatch[]>,
  updatedSheetsForCsv: Record<string, CellValue[][]>,
  originalFileName: string,
  format: 'xlsx' | 'csv',
  activeSheetName: string
): Promise<void> {
  const cleanBase = originalFileName.replace(/\.(xlsx|xls|csv)$/i, '');
  const exportName = `${cleanBase}_مع_التقديرات_والإرشادات`;

  if (format === 'csv') {
    const rows = updatedSheetsForCsv[activeSheetName] || [];
    const ws = XLSX.utils.aoa_to_sheet(rows);
    const csvContent = '\uFEFF' + XLSX.utils.sheet_to_csv(ws);
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    triggerBlobDownload(blob, `${exportName}.csv`);
    return;
  }

  if (rawBuffer) {
    const patchedBlob = await patchXlsxPreservingOriginal(rawBuffer, patchesBySheet);
    triggerBlobDownload(patchedBlob, `${exportName}.xlsx`);
    return;
  }

  const outWb = XLSX.utils.book_new();
  outWb.Workbook = baseWorkbook.Workbook
    ? { ...baseWorkbook.Workbook }
    : { Views: [{ RTL: true }] };

  for (const sheetName of baseWorkbook.SheetNames) {
    const origWs = baseWorkbook.Sheets[sheetName];
    const patches = patchesBySheet[sheetName] || [];
    const newWs: XLSX.WorkSheet = { ...origWs };

    for (const p of patches) {
      const addr = XLSX.utils.encode_cell({ r: p.row, c: p.col });
      const existing = newWs[addr];
      if (existing && existing.f) continue;

      if (p.value === '' || p.value === null || p.value === undefined) {
        if (existing) newWs[addr] = { ...existing, v: '', t: 's' };
      } else if (typeof p.value === 'number') {
        newWs[addr] = existing
          ? { ...existing, v: p.value, t: 'n' }
          : { v: p.value, t: 'n' };
      } else {
        newWs[addr] = existing
          ? { ...existing, v: String(p.value), t: 's' }
          : { v: String(p.value), t: 's' };
      }
    }

    XLSX.utils.book_append_sheet(outWb, newWs, sheetName);
  }

  XLSX.writeFile(outWb, `${exportName}.xlsx`);
}
