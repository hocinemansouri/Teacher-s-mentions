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
    const rows = XLSX.utils.sheet_to_json<CellValue[]>(ws, {
      header: 1,
      defval: '',
      blankrows: true,
    });
    const maxCols = rows.reduce((max, r) => Math.max(max, r.length), 0);
    const normalized = rows.map((r) => {
      const copy = [...r];
      while (copy.length < maxCols) copy.push('');
      return copy;
    });
    return {
      name,
      rows: normalized,
      protection: protectionMap[name] || emptyProtectionMeta(),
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
    ['الرقم', 'الاسم واللقب', 'التقويم', 'الفرض', 'المعدل', 'الملاحظة'],
    [1, 'أمين بن علي', 17.5, 16.5, 17.0, ''],
    [2, 'سارة منصوري', 14.0, 15.0, 14.5, ''],
    [3, 'يوسف بوزيد', 11.5, 10.5, 11.0, ''],
    [4, 'مريم قاسمي', 9.0, 8.5, 8.75, ''],
    [5, 'عمر درويش', 6.5, 7.0, 6.75, ''],
    [6, 'نور الهدى خالدي', 18.5, 18.0, 18.25, ''],
    [7, 'إسلام رحماني', 12.5, 13.0, 12.75, ''],
    [8, 'آية سليماني', 9.5, 9.5, 9.5, ''],
    [9, 'كريم بلحاج', 7.5, 6.0, 6.75, ''],
    [10, 'فاطمة الزهراء', 15.0, 15.5, 15.25, ''],
    [11, 'ياسين مرابط', 10.5, 11.5, 11.0, ''],
    [12, 'هبة الله عيساوي', '', '', '', ''],
  ];

  const sheet2Data: CellValue[][] = [
    ['الرقم', 'الاسم واللقب', 'التقويم', 'الفرض', 'المعدل', 'الملاحظة'],
    [1, 'زكرياء طاهري', 16.0, 15.5, 15.75, ''],
    [2, 'إيمان جابري', 12.0, 11.5, 11.75, ''],
    [3, 'رياض مقداد', 8.0, 7.5, 7.75, ''],
    [4, 'شيماء بن يوسف', 13.5, 14.5, 14.0, ''],
    [5, 'بلال شرقي', 9.0, 9.5, 9.25, ''],
  ];

  const ws1 = XLSX.utils.aoa_to_sheet(sheet1Data);
  const ws2 = XLSX.utils.aoa_to_sheet(sheet2Data);
  ws1['!views'] = [{ rightToLeft: true }];
  ws2['!views'] = [{ rightToLeft: true }];

  XLSX.utils.book_append_sheet(wb, ws1, 'القسم 1 م 1');
  XLSX.utils.book_append_sheet(wb, ws2, 'القسم 1 م 2');

  const outArray = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;

  return {
    fileName: 'نموذج_نقاط_التلاميذ.xlsx',
    isXlsx: true,
    rawBuffer: outArray,
    workbook: wb,
    sheets: [
      { name: 'القسم 1 م 1', rows: sheet1Data, protection: emptyProtectionMeta() },
      { name: 'القسم 1 م 2', rows: sheet2Data, protection: emptyProtectionMeta() },
    ],
  };
}

export function downloadBlankTemplate(): void {
  const wb = XLSX.utils.book_new();
  wb.Workbook = { Views: [{ RTL: true }] };
  const rows: CellValue[][] = [
    ['الرقم', 'الاسم واللقب', 'التقويم المستمر', 'الفرض', 'المعدل', 'ملاحظة الأستاذ'],
    [1, 'مثال: تلميذ أول', 14, 15, 14.5, ''],
    [2, 'مثال: تلميذ ثاني', 9, 8.5, 8.75, ''],
    [3, 'مثال: تلميذ ثالث', 7, 6.5, 6.75, ''],
  ];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!views'] = [{ rightToLeft: true }];
  ws['!cols'] = [
    { wch: 8 },
    { wch: 24 },
    { wch: 16 },
    { wch: 12 },
    { wch: 12 },
    { wch: 28 },
  ];
  XLSX.utils.book_append_sheet(wb, ws, 'قائمة التلاميذ');
  XLSX.writeFile(wb, 'نموذج_كشف_النقاط.xlsx');
}

export function getColumnOptions(
  rows: CellValue[][],
  headerRowIndex: number,
  protection?: SheetProtectionMeta
): ColumnOption[] {
  const maxCols = rows.reduce((max, r) => Math.max(max, r.length), 0);
  const headerRow = rows[headerRowIndex] || [];
  const options: ColumnOption[] = [];
  for (let i = 0; i < maxCols; i++) {
    const letter = colIndexToLetter(i);
    const rawLabel = headerRow[i];
    const clean = rawLabel !== undefined && rawLabel !== null ? String(rawLabel).trim() : '';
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
  const { rows, protection } = sheet;
  if (rows.length === 0) {
    return {
      headerRowIndex: 0,
      startRowIndex: 1,
      endRowIndex: 0,
      sourceColIndex: 0,
      targetColIndex: 1,
      newTargetHeader: 'ملاحظة الأستاذ',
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
    'النقطة',
    'nom',
    'prenom',
    'moy',
    'note',
    'observation',
    'name',
    'average',
    'grade',
  ];

  let headerRowIndex = 0;
  let bestScore = -1;
  for (let r = 0; r < Math.min(rows.length, 25); r++) {
    const nonEmpty = rows[r].filter((c) => String(c ?? '').trim() !== '');
    const numericCount = rows[r].filter((c) => parseNumericCell(c) !== null).length;
    const textCells = nonEmpty.length - numericCount;
    if (nonEmpty.length < 2 || textCells === 0) continue;

    const rowText = nonEmpty.map((c) => String(c ?? '').toLowerCase()).join(' ');
    const keywordHits = headerKeywords.filter((kw) => rowText.includes(kw)).length;

    // Bonus if the following row looks like a student data row (has numeric marks)
    const nextRow = rows[r + 1] || [];
    const nextNumeric = nextRow.filter((c) => parseNumericCell(c) !== null).length;

    const score = keywordHits * 10 + textCells * 2 + (nextNumeric >= 1 ? 4 : 0);
    if (score > bestScore) {
      bestScore = score;
      headerRowIndex = r;
    }
  }

  const startRowIndex = Math.min(headerRowIndex + 1, Math.max(0, rows.length - 1));
  let endRowIndex = rows.length - 1;
  while (
    endRowIndex > startRowIndex &&
    rows[endRowIndex].every((c) => String(c ?? '').trim() === '')
  ) {
    endRowIndex--;
  }

  const headerRow = rows[headerRowIndex] || [];
  const maxCols = rows.reduce((max, r) => Math.max(max, r.length), 0);

  const sourceKeywords = [
    'المعدل',
    'معدل',
    'المتوسط',
    'النقطة',
    'العلامة',
    'المجموع',
    'moy',
    'avg',
    'average',
    'grade',
    'score',
    'mark',
  ];
  let sourceColIndex = -1;

  for (let c = 0; c < headerRow.length; c++) {
    const text = String(headerRow[c] ?? '').toLowerCase();
    if (sourceKeywords.some((kw) => text.includes(kw))) {
      sourceColIndex = c;
      break;
    }
  }

  if (sourceColIndex === -1) {
    for (let c = maxCols - 1; c >= 0; c--) {
      let numHits = 0;
      for (let r = startRowIndex; r <= Math.min(endRowIndex, startRowIndex + 8); r++) {
        if (parseNumericCell(rows[r]?.[c]) !== null) numHits++;
      }
      if (numHits >= 1) {
        sourceColIndex = c;
        break;
      }
    }
  }
  if (sourceColIndex === -1) sourceColIndex = Math.min(4, Math.max(0, maxCols - 1));

  const targetKeywords = [
    'ملاحظ',
    'تقدير',
    'التقييم',
    'observation',
    'remark',
    'comment',
    'note',
    'appreciation',
  ];
  let targetColIndex = -1;
  for (let c = 0; c < headerRow.length; c++) {
    if (c === sourceColIndex) continue;
    const text = String(headerRow[c] ?? '').toLowerCase();
    if (targetKeywords.some((kw) => text.includes(kw))) {
      targetColIndex = c;
      break;
    }
  }

  // On a protected sheet, prefer an unlocked column for target if keyword wasn't matched
  if (targetColIndex === -1 && protection.isProtected && protection.unlockedColumns.size > 0) {
    const unlockedList = Array.from(protection.unlockedColumns).sort((a, b) => a - b);
    const candidate = unlockedList.find((c) => c !== sourceColIndex);
    if (candidate !== undefined) {
      targetColIndex = candidate;
    }
  }

  if (targetColIndex === -1) {
    const nextCol = sourceColIndex + 1;
    if (nextCol < maxCols) {
      targetColIndex = nextCol;
    } else if (protection.isProtected) {
      targetColIndex = Math.max(0, maxCols - 1);
    } else {
      targetColIndex = maxCols;
    }
  }

  return {
    headerRowIndex,
    startRowIndex,
    endRowIndex,
    sourceColIndex,
    targetColIndex,
    newTargetHeader: 'ملاحظة الأستاذ',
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
  const exportName = `${cleanBase}_مع_الملاحظات`;

  if (format === 'csv') {
    const rows = updatedSheetsForCsv[activeSheetName] || [];
    const ws = XLSX.utils.aoa_to_sheet(rows);
    const csvContent = '\uFEFF' + XLSX.utils.sheet_to_csv(ws);
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    triggerBlobDownload(blob, `${exportName}.csv`);
    return;
  }

  // Primary lossless path for .xlsx: surgically patch ONLY allowed/target cells in original ZIP
  if (rawBuffer) {
    const patchedBlob = await patchXlsxPreservingOriginal(rawBuffer, patchesBySheet);
    triggerBlobDownload(patchedBlob, `${exportName}.xlsx`);
    return;
  }

  // Fallback for legacy .xls / .csv imported files exported as .xlsx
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
      if (existing && existing.f) continue; // never overwrite formulas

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
