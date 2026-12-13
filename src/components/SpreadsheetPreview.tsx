import React, { useMemo, useState } from 'react';
import {
  Check,
  Edit3,
  FileSpreadsheet,
  FileUp,
  Lock,
  RotateCcw,
  Search,
  Sparkles,
} from 'lucide-react';
import { CellValue, RowEvaluation, SheetData, SheetMapping } from '../types';
import { columnIndexToLetter, isCellUnlocked } from '../utils/excelService';

interface SpreadsheetPreviewProps {
  fileName: string | null;
  sheetNames: string[];
  activeSheetName: string;
  activeSheet: SheetData | null;
  mapping: SheetMapping;
  evaluations: Map<number, RowEvaluation>;
  onSelectSheet: (name: string) => void;
  onUploadFile: (file: File) => void;
  onLoadSample: () => void;
  onDownloadTemplate: () => void;
  onManualOverride: (rowIndex: number, target: 'appreciation' | 'guidance', value: string) => void;
  onClearManualOverride: (rowIndex: number, target: 'appreciation' | 'guidance') => void;
  onEditCell: (rowIndex: number, colIndex: number, value: string) => void;
}

export const SpreadsheetPreview: React.FC<SpreadsheetPreviewProps> = ({
  fileName,
  sheetNames,
  activeSheetName,
  activeSheet,
  mapping,
  evaluations,
  onSelectSheet,
  onUploadFile,
  onLoadSample,
  onDownloadTemplate,
  onManualOverride,
  onClearManualOverride,
  onEditCell,
}) => {
  const rows = activeSheet?.rows || [];
  const isProtected = activeSheet?.protection.isProtected ?? false;

  const [searchQuery, setSearchQuery] = useState('');
  const [filterMode, setFilterMode] = useState<'all' | 'attention' | 'overridden'>('all');
  const [editingCell, setEditingCell] = useState<{
    row: number;
    col: number;
    targetType?: 'appreciation' | 'guidance';
  } | null>(null);
  const [editValue, setEditValue] = useState('');
  const [isDragging, setIsDragging] = useState(false);

  const maxCols = useMemo(() => {
    return rows.reduce((max, r) => Math.max(max, r.length), 0);
  }, [rows]);

  const formulaInputCols = useMemo(() => {
    if (mapping.sourceMode === 'formula') {
      return new Set([
        mapping.formula.col1Index,
        mapping.formula.col2Index,
        mapping.formula.col3Index,
      ]);
    }
    return new Set([mapping.sourceColIndex]);
  }, [mapping]);

  // Show the virtual calculated average column right before the Appreciation column (I)
  const insertAvgBeforeCol = mapping.appreciationColIndex;
  const showVirtualAvg = mapping.sourceMode === 'formula';

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) onUploadFile(file);
  };

  const filteredRowIndices = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const indices: number[] = [];

    const startPreviewRow = Math.max(0, Math.min(mapping.headerRowIndex, rows.length - 1));
    for (let r = startPreviewRow; r < rows.length; r++) {
      const evalInfo = evaluations.get(r);
      const isDataRow = r >= mapping.startRowIndex && r <= mapping.endRowIndex;

      if (filterMode === 'attention') {
        if (!isDataRow || !evalInfo) continue;
        if (evalInfo.tone !== 'rose' && evalInfo.tone !== 'amber') continue;
      } else if (filterMode === 'overridden') {
        if (
          !isDataRow ||
          (!evalInfo?.isManualAppreciation && !evalInfo?.isManualGuidance)
        ) {
          continue;
        }
      }

      if (q) {
        const rowMatches = rows[r].some((cell) =>
          String(cell ?? '').toLowerCase().includes(q)
        );
        const appMatches = String(evalInfo?.finalAppreciation ?? '')
          .toLowerCase()
          .includes(q);
        const guidMatches = String(evalInfo?.finalGuidance ?? '')
          .toLowerCase()
          .includes(q);
        if (!rowMatches && !appMatches && !guidMatches && r !== mapping.headerRowIndex) {
          continue;
        }
      }

      indices.push(r);
    }
    return indices;
  }, [rows, evaluations, searchQuery, filterMode, mapping]);

  const startEditing = (
    rowIdx: number,
    colIdx: number,
    currentVal: CellValue,
    targetType?: 'appreciation' | 'guidance'
  ) => {
    setEditingCell({ row: rowIdx, col: colIdx, targetType });
    setEditValue(String(currentVal ?? ''));
  };

  const commitEdit = () => {
    if (!editingCell) return;
    if (editingCell.targetType) {
      onManualOverride(editingCell.row, editingCell.targetType, editValue);
    } else {
      onEditCell(editingCell.row, editingCell.col, editValue);
    }
    setEditingCell(null);
  };

  const toneTextClass = (tone?: string) => {
    switch (tone) {
      case 'rose':
        return 'text-rose-700';
      case 'amber':
        return 'text-amber-700';
      case 'sky':
        return 'text-sky-800';
      case 'emerald':
        return 'text-emerald-800';
      default:
        return 'text-slate-700';
    }
  };

  if (!fileName || rows.length === 0) {
    return (
      <section
        aria-label="استيراد ملف Excel"
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragging(true);
        }}
        onDragLeave={() => setIsDragging(false)}
        onDrop={handleDrop}
        className={`flex min-h-[440px] flex-col items-center justify-center rounded-xl border-2 border-dashed p-8 text-center transition-colors ${
          isDragging
            ? 'border-emerald-600 bg-emerald-50/70'
            : 'border-slate-300 bg-white'
        }`}
      >
        <div className="flex h-14 w-14 items-center justify-center rounded-xl border border-emerald-200 bg-emerald-50 text-emerald-700">
          <FileSpreadsheet className="h-7 w-7" aria-hidden="true" />
        </div>
        <h2 className="mt-4 text-xl font-bold text-slate-900">
          استورد ملف Excel لنقاط التلاميذ
        </h2>
        <p className="mt-2 max-w-md text-sm leading-relaxed text-slate-600">
          اسحب وأفلت ملف <span className="font-mono-num font-semibold">.xlsx</span> أو{' '}
          <span className="font-mono-num font-semibold">.xls</span> أو{' '}
          <span className="font-mono-num font-semibold">.csv</span> هنا. يحسب التطبيق المعدل من{' '}
          <span className="font-mono-num font-semibold">(E + G + 2×H) ÷ 4</span> دون إضافته
          للملف، ويملأ التقديرات (<span className="font-mono-num font-semibold">I</span>) والإرشادات
          (<span className="font-mono-num font-semibold">J</span>).
        </p>

        <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
          <label className="inline-flex h-11 cursor-pointer items-center gap-2 rounded-lg bg-emerald-700 px-5 text-sm font-semibold text-white transition-colors hover:bg-emerald-800 whitespace-nowrap shrink-0">
            <FileUp className="h-4 w-4" aria-hidden="true" />
            <span>اختيار ملف Excel</span>
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              className="sr-only"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) onUploadFile(f);
                e.target.value = '';
              }}
            />
          </label>

          <button
            type="button"
            onClick={onLoadSample}
            className="inline-flex h-11 items-center gap-2 rounded-lg border border-slate-200 bg-white px-4 text-sm font-semibold text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
          >
            <Sparkles className="h-4 w-4 text-emerald-700" aria-hidden="true" />
            <span>تجربة ملف نموذجي جاهز</span>
          </button>

          <button
            type="button"
            onClick={onDownloadTemplate}
            className="inline-flex h-11 items-center gap-2 rounded-lg border border-slate-200 bg-slate-50 px-4 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-100 whitespace-nowrap shrink-0"
          >
            <span>تنزيل نموذج Excel فارغ</span>
          </button>
        </div>
      </section>
    );
  }

  const renderTargetCell = (
    rowIdx: number,
    colIdx: number,
    targetType: 'appreciation' | 'guidance',
    evalInfo: RowEvaluation | undefined,
    rawCell: CellValue
  ) => {
    const isLocked =
      targetType === 'appreciation'
        ? evalInfo?.isAppreciationLocked ?? false
        : evalInfo?.isGuidanceLocked ?? false;
    const isManual =
      targetType === 'appreciation'
        ? evalInfo?.isManualAppreciation ?? false
        : evalInfo?.isManualGuidance ?? false;
    const displayVal =
      targetType === 'appreciation'
        ? evalInfo?.finalAppreciation ?? rawCell ?? ''
        : evalInfo?.finalGuidance ?? rawCell ?? '';

    const isEditing =
      editingCell?.row === rowIdx &&
      editingCell?.col === colIdx &&
      editingCell?.targetType === targetType;

    return (
      <td
        key={`col-${colIdx}`}
        className={`${
          targetType === 'guidance' ? 'min-w-[200px]' : 'min-w-[120px]'
        } border-l border-slate-100 px-2.5 py-1.5 ${
          isLocked ? 'bg-slate-50/80' : 'bg-emerald-50/20'
        }`}
      >
        {isLocked ? (
          <div
            className="flex items-center justify-between gap-2 text-xs text-slate-500"
            title="هذه الخلية مقفلة في ملف Excel ولن يتم تعديلها"
          >
            <span>{String(rawCell || '—')}</span>
            <Lock className="h-3.5 w-3.5 shrink-0 text-slate-400" />
          </div>
        ) : isEditing ? (
          <div className="flex items-center gap-1">
            <input
              type="text"
              autoFocus
              value={editValue}
              onChange={(e) => setEditValue(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') commitEdit();
                if (e.key === 'Escape') setEditingCell(null);
              }}
              className="h-8 flex-1 rounded border border-emerald-500 bg-white px-2 text-xs text-slate-900 focus:outline-none"
            />
            <button
              type="button"
              onClick={commitEdit}
              aria-label="حفظ التعديل"
              className="flex h-8 w-8 items-center justify-center rounded bg-emerald-700 text-white hover:bg-emerald-800"
            >
              <Check className="h-3.5 w-3.5" />
            </button>
          </div>
        ) : (
          <div className="group flex items-center justify-between gap-2">
            <span
              className={`text-xs font-semibold ${
                displayVal ? toneTextClass(evalInfo?.tone) : 'text-slate-400'
              }`}
            >
              {String(displayVal || '—')}
              {isManual && (
                <span className="mr-1.5 text-[10px] font-medium text-slate-400">(يدوي)</span>
              )}
            </span>

            <div className="flex items-center gap-1 opacity-70 transition-opacity group-hover:opacity-100">
              {isManual && (
                <button
                  type="button"
                  onClick={() => onClearManualOverride(rowIdx, targetType)}
                  title="إرجاع للقيمة التلقائية"
                  aria-label="إرجاع للقيمة التلقائية"
                  className="rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700"
                >
                  <RotateCcw className="h-3 w-3" />
                </button>
              )}
              <button
                type="button"
                onClick={() => startEditing(rowIdx, colIdx, displayVal, targetType)}
                title="تعديل يدوياً"
                aria-label="تعديل الخلية يدوياً"
                className="rounded p-1 text-slate-500 hover:bg-slate-200 hover:text-slate-900"
              >
                <Edit3 className="h-3.5 w-3.5" />
              </button>
            </div>
          </div>
        )}
      </td>
    );
  };

  return (
    <section
      aria-label="معاينة جدول النقاط والتقديرات والإرشادات"
      onDragOver={(e) => {
        e.preventDefault();
        setIsDragging(true);
      }}
      onDragLeave={() => setIsDragging(false)}
      onDrop={handleDrop}
      className={`overflow-hidden rounded-xl border bg-white transition-colors ${
        isDragging ? 'border-emerald-500 ring-2 ring-emerald-200' : 'border-slate-200'
      }`}
    >
      {/* Toolbar */}
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-slate-50/70 px-4 py-3">
        <div className="flex flex-wrap items-center gap-3">
          <div className="flex items-center gap-2 text-sm font-bold text-slate-900">
            <FileSpreadsheet className="h-4 w-4 text-emerald-700" aria-hidden="true" />
            <span className="max-w-[200px] truncate">{fileName}</span>
            {isProtected && (
              <span className="inline-flex items-center gap-1 text-xs font-medium text-amber-700">
                <Lock className="h-3.5 w-3.5" aria-hidden="true" />
                <span>محمي</span>
              </span>
            )}
          </div>

          {sheetNames.length > 0 && (
            <div className="flex items-center gap-1 rounded-lg bg-slate-200/70 p-1">
              {sheetNames.map((name) => (
                <button
                  key={name}
                  type="button"
                  onClick={() => onSelectSheet(name)}
                  className={`rounded-md px-2.5 py-1 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                    name === activeSheetName
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {name}
                </button>
              ))}
            </div>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="relative">
            <Search
              className="pointer-events-none absolute right-2.5 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400"
              aria-hidden="true"
            />
            <input
              type="search"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="بحث في الجدول..."
              className="h-9 w-48 rounded-lg border border-slate-200 bg-white pr-8 pl-3 text-xs text-slate-900 placeholder:text-slate-400 focus:border-emerald-600 focus:outline-none"
            />
          </div>

          <div className="flex items-center gap-1 rounded-lg bg-slate-200/70 p-1">
            <button
              type="button"
              onClick={() => setFilterMode('all')}
              className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                filterMode === 'all'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              الكل
            </button>
            <button
              type="button"
              onClick={() => setFilterMode('attention')}
              className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                filterMode === 'attention'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              يحتاج متابعة
            </button>
            <button
              type="button"
              onClick={() => setFilterMode('overridden')}
              className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                filterMode === 'overridden'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              معدل يدوياً
            </button>
          </div>
        </div>
      </div>

      {/* Spreadsheet Grid */}
      <div className="max-h-[540px] overflow-auto">
        <table className="w-full border-collapse text-right text-sm">
          <thead className="sticky top-0 z-10 bg-slate-100 text-xs font-semibold text-slate-600">
            <tr>
              <th className="w-12 border-b border-l border-slate-200 bg-slate-100 px-2 py-2 text-center font-mono-num">
                #
              </th>
              {Array.from({ length: maxCols }).map((_, colIdx) => {
                const isFormulaInput = formulaInputCols.has(colIdx);
                const isAppreciation = colIdx === mapping.appreciationColIndex;
                const isGuidance = colIdx === mapping.guidanceColIndex;

                return (
                  <React.Fragment key={colIdx}>
                    {showVirtualAvg && colIdx === insertAvgBeforeCol && (
                      <th className="min-w-[115px] border-b border-l border-amber-200 bg-amber-50 px-3 py-2 text-center text-amber-900">
                        <div className="text-[11px] font-bold">المعدل المحسوب</div>
                        <div className="text-[10px] font-medium text-amber-700">
                          (للمعاينة فقط)
                        </div>
                      </th>
                    )}
                    <th
                      className={`min-w-[96px] border-b border-l border-slate-200 px-2.5 py-2 text-center font-mono-num ${
                        isFormulaInput
                          ? 'bg-sky-50 text-sky-900'
                          : isAppreciation || isGuidance
                          ? 'bg-emerald-50 text-emerald-900'
                          : 'bg-slate-100 text-slate-600'
                      }`}
                    >
                      <div className="flex items-center justify-center gap-1">
                        <span>{columnIndexToLetter(colIdx)}</span>
                        {isFormulaInput && (
                          <span className="font-sans text-[10px] font-bold text-sky-700">
                            (نقطة)
                          </span>
                        )}
                        {isAppreciation && (
                          <span className="font-sans text-[10px] font-bold text-emerald-700">
                            (التقدير)
                          </span>
                        )}
                        {isGuidance && (
                          <span className="font-sans text-[10px] font-bold text-emerald-700">
                            (الإرشاد)
                          </span>
                        )}
                      </div>
                    </th>
                  </React.Fragment>
                );
              })}
            </tr>
          </thead>

          <tbody className="divide-y divide-slate-100">
            {filteredRowIndices.length === 0 ? (
              <tr>
                <td
                  colSpan={maxCols + (showVirtualAvg ? 2 : 1)}
                  className="py-12 text-center text-sm text-slate-500"
                >
                  لا توجد صفوف مطابقة لخيارات البحث أو التصفية الحالية.
                </td>
              </tr>
            ) : (
              filteredRowIndices.map((rowIdx) => {
                const row = rows[rowIdx];
                const isHeader = rowIdx === mapping.headerRowIndex;
                const isData =
                  rowIdx >= mapping.startRowIndex && rowIdx <= mapping.endRowIndex;
                const evalInfo = evaluations.get(rowIdx);

                return (
                  <tr
                    key={rowIdx}
                    className={
                      isHeader
                        ? 'bg-slate-50 font-bold text-slate-900'
                        : isData
                        ? 'hover:bg-slate-50/80'
                        : 'bg-slate-50/30 text-slate-400'
                    }
                  >
                    <td className="border-l border-slate-200 bg-slate-50/80 px-2 py-2 text-center font-mono-num text-xs text-slate-500">
                      {rowIdx + 1}
                    </td>

                    {Array.from({ length: maxCols }).map((_, colIdx) => {
                      const isFormulaInput = formulaInputCols.has(colIdx);
                      const isAppreciation = colIdx === mapping.appreciationColIndex;
                      const isGuidance = colIdx === mapping.guidanceColIndex;

                      const avgCell =
                        showVirtualAvg && colIdx === insertAvgBeforeCol ? (
                          <td
                            key={`avg-${rowIdx}`}
                            className={`border-l border-amber-100 px-3 py-2 text-center font-mono-num text-xs ${
                              isHeader
                                ? 'bg-amber-50/70 font-bold text-amber-900'
                                : isData
                                ? 'bg-amber-50/30 font-bold text-slate-900'
                                : 'bg-slate-50/40 text-slate-400'
                            }`}
                          >
                            {isHeader
                              ? 'المعدل'
                              : isData
                              ? evalInfo?.calculatedAverage !== null &&
                                evalInfo?.calculatedAverage !== undefined
                                ? evalInfo.calculatedAverage.toFixed(2)
                                : '—'
                              : ''}
                          </td>
                        ) : null;

                      if (isData && isAppreciation) {
                        return (
                          <React.Fragment key={colIdx}>
                            {avgCell}
                            {renderTargetCell(
                              rowIdx,
                              colIdx,
                              'appreciation',
                              evalInfo,
                              row[colIdx]
                            )}
                          </React.Fragment>
                        );
                      }

                      if (isData && isGuidance) {
                        return (
                          <React.Fragment key={colIdx}>
                            {avgCell}
                            {renderTargetCell(
                              rowIdx,
                              colIdx,
                              'guidance',
                              evalInfo,
                              row[colIdx]
                            )}
                          </React.Fragment>
                        );
                      }

                      const cellUnlocked = activeSheet
                        ? isCellUnlocked(activeSheet, rowIdx, colIdx)
                        : false;
                      const cellRef = `${columnIndexToLetter(colIdx)}${rowIdx + 1}`.toUpperCase();
                      const isFormula = activeSheet?.protection.formulaCells.has(cellRef) ?? false;
                      const cellVal = row[colIdx];
                      const isNumeric = typeof cellVal === 'number';
                      const canEditThisCell = isData && cellUnlocked && !isFormula;
                      const isEditingThis =
                        editingCell?.row === rowIdx &&
                        editingCell?.col === colIdx &&
                        !editingCell.targetType;

                      return (
                        <React.Fragment key={colIdx}>
                          {avgCell}
                          <td
                            className={`border-l border-slate-100 px-3 py-2 ${
                              isFormulaInput && isData
                                ? 'bg-sky-50/30 font-mono-num font-semibold text-slate-900'
                                : isNumeric
                                ? 'font-mono-num text-slate-800'
                                : 'text-slate-700'
                            }`}
                          >
                            {isEditingThis ? (
                              <div className="flex items-center gap-1">
                                <input
                                  type="text"
                                  dir="ltr"
                                  autoFocus
                                  value={editValue}
                                  onChange={(e) => setEditValue(e.target.value)}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter') commitEdit();
                                    if (e.key === 'Escape') setEditingCell(null);
                                  }}
                                  className="font-mono-num h-7 w-16 rounded border border-emerald-500 bg-white px-1.5 text-center text-xs text-slate-900 focus:outline-none"
                                />
                                <button
                                  type="button"
                                  onClick={commitEdit}
                                  aria-label="حفظ النقطة"
                                  className="flex h-7 w-7 items-center justify-center rounded bg-emerald-700 text-white hover:bg-emerald-800"
                                >
                                  <Check className="h-3 w-3" />
                                </button>
                              </div>
                            ) : (
                              <div className="group flex items-center justify-between gap-1.5">
                                <span>
                                  {cellVal !== undefined && cellVal !== null && cellVal !== ''
                                    ? String(cellVal)
                                    : ''}
                                </span>
                                {canEditThisCell && (
                                  <button
                                    type="button"
                                    onClick={() => startEditing(rowIdx, colIdx, cellVal)}
                                    title="تعديل النقطة المسموح بها"
                                    aria-label="تعديل الخلية"
                                    className="rounded p-0.5 text-slate-400 opacity-0 transition-opacity hover:bg-slate-200 hover:text-slate-800 group-hover:opacity-100"
                                  >
                                    <Edit3 className="h-3 w-3" />
                                  </button>
                                )}
                              </div>
                            )}
                          </td>
                        </React.Fragment>
                      );
                    })}
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>

      {/* Footer note */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-200 bg-slate-50 px-4 py-2.5 text-xs text-slate-500">
        <span>
          إجمالي الصفوف المعروضة:{' '}
          <strong className="font-mono-num text-slate-800">{filteredRowIndices.length}</strong>
        </span>
        <span>
          المعدل المحسوب للمعاينة فقط ولا يُضاف إلى ملف Excel؛ يُعدَّل فقط التقدير (I) والإرشاد (J)
          والنقاط المسموح بها.
        </span>
      </div>
    </section>
  );
};
