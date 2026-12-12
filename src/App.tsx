import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  BookOpen,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FileUp,
  Layers,
  Printer,
  Trash2,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { ColumnMapper } from './components/ColumnMapper';
import { OfflineIndicator } from './components/OfflineIndicator';
import { PWAInstallButton } from './components/PWAInstallButton';
import { RuleBuilder } from './components/RuleBuilder';
import { SpreadsheetPreview } from './components/SpreadsheetPreview';
import { StatsSummary } from './components/StatsSummary';
import {
  CellPatch,
  CellValue,
  GradingRule,
  RowEvaluation,
  RulePreset,
  SemanticTone,
  SheetData,
  SheetMapping,
} from './types';
import {
  columnIndexToLetter,
  createSampleWorkbook,
  detectSheetMapping,
  downloadBlankTemplate,
  exportWorkbookFile,
  getColumnOptions,
  isCellUnlocked,
  parseExcelFile,
  ParsedWorkbookResult,
} from './utils/excelService';
import {
  BUILTIN_PRESETS,
  evaluateRules,
  isCellEmpty,
  loadCustomPresets,
  loadSavedActiveRules,
  parseNumericCell,
  saveActiveRules,
  saveCustomPresets,
  TONE_STYLES,
} from './utils/ruleEngine';

type ActiveView = 'workspace' | 'presets' | 'guide';

export default function App() {
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [activeView, setActiveView] = useState<ActiveView>('workspace');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [toastMsg, setToastMsg] = useState<string | null>(null);

  // Workbook state
  const [fileName, setFileName] = useState<string | null>(null);
  const [rawBuffer, setRawBuffer] = useState<ArrayBuffer | null>(null);
  const [workbook, setWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [sheets, setSheets] = useState<SheetData[]>([]);
  const [activeSheetName, setActiveSheetName] = useState<string>('');
  const [mappingsBySheet, setMappingsBySheet] = useState<Record<string, SheetMapping>>({});
  const [applyToAllSheets, setApplyToAllSheets] = useState<boolean>(true);
  const [manualOverrides, setManualOverrides] = useState<Record<string, Record<number, string>>>(
    {}
  );
  // Tracks explicit user edits to unlocked cells (like marks cells): sheetName -> "row:col" -> value
  const [editedCells, setEditedCells] = useState<
    Record<string, Record<string, CellValue>>
  >({});

  // Rules & Presets state
  const [customPresets, setCustomPresets] = useState<RulePreset[]>(() => loadCustomPresets());
  const [rules, setRules] = useState<GradingRule[]>(() => {
    const saved = loadSavedActiveRules();
    return saved ? saved.rules : BUILTIN_PRESETS[0].rules;
  });
  const [fallbackRemark, setFallbackRemark] = useState<string>(() => {
    const saved = loadSavedActiveRules();
    return saved ? saved.fallbackRemark : BUILTIN_PRESETS[0].fallbackRemark;
  });
  const [fallbackTone, setFallbackTone] = useState<SemanticTone>(() => {
    const saved = loadSavedActiveRules();
    return saved ? saved.fallbackTone : BUILTIN_PRESETS[0].fallbackTone;
  });
  const [passThreshold, setPassThreshold] = useState<number>(10);

  const allPresets = useMemo(() => [...BUILTIN_PRESETS, ...customPresets], [customPresets]);

  useEffect(() => {
    saveActiveRules({ rules, fallbackRemark, fallbackTone });
  }, [rules, fallbackRemark, fallbackTone]);

  const showToast = useCallback((msg: string) => {
    setToastMsg(msg);
    window.setTimeout(() => {
      setToastMsg((prev) => (prev === msg ? null : prev));
    }, 3200);
  }, []);

  const loadParsedResult = useCallback((parsed: ParsedWorkbookResult) => {
    if (parsed.sheets.length === 0) {
      setErrorMsg('الملف المستورد فارغ ولا يحتوي على أوراق عمل صالحة.');
      return;
    }
    const nextMappings: Record<string, SheetMapping> = {};
    for (const s of parsed.sheets) {
      nextMappings[s.name] = detectSheetMapping(s);
    }
    setFileName(parsed.fileName);
    setRawBuffer(parsed.rawBuffer);
    setWorkbook(parsed.workbook);
    setSheets(parsed.sheets);
    setActiveSheetName(parsed.sheets[0].name);
    setMappingsBySheet(nextMappings);
    setManualOverrides({});
    setEditedCells({});
    setErrorMsg(null);
    setActiveView('workspace');
  }, []);

  const handleUploadFile = async (file: File) => {
    const validExt = /\.(xlsx|xls|csv)$/i.test(file.name);
    if (!validExt) {
      setErrorMsg('يرجى اختيار ملف بصيغة Excel صالحة (.xlsx أو .xls أو .csv).');
      return;
    }
    try {
      const parsed = await parseExcelFile(file);
      loadParsedResult(parsed);
      const anyProtected = parsed.sheets.some((s) => s.protection.isProtected);
      showToast(
        anyProtected
          ? `تم استيراد "${file.name}" (ملف محمي — سيتم تعديل الخلايا المسموح بها فقط)`
          : `تم استيراد "${file.name}" بنجاح`
      );
    } catch {
      setErrorMsg('تعذر قراءة الملف. تأكد من أنه ملف Excel غير تالف وغير محمي بكلمة مرور.');
    }
  };

  const handleLoadSample = () => {
    const sample = createSampleWorkbook();
    loadParsedResult(sample);
    showToast('تم تحميل الملف التجريبي (قسمين)');
  };

  const activeSheet = useMemo(
    () => sheets.find((s) => s.name === activeSheetName) || null,
    [sheets, activeSheetName]
  );

  const activeMapping = useMemo<SheetMapping>(() => {
    if (activeSheetName && mappingsBySheet[activeSheetName]) {
      return mappingsBySheet[activeSheetName];
    }
    return {
      headerRowIndex: 0,
      startRowIndex: 1,
      endRowIndex: 0,
      sourceColIndex: 0,
      targetColIndex: 1,
      newTargetHeader: 'ملاحظة الأستاذ',
      overwriteExisting: true,
    };
  }, [activeSheetName, mappingsBySheet]);

  const updateActiveMapping = (patch: Partial<SheetMapping>) => {
    if (!activeSheetName) return;
    setMappingsBySheet((prev) => {
      if (applyToAllSheets) {
        const updated: Record<string, SheetMapping> = {};
        for (const s of sheets) {
          const base = prev[s.name] || activeMapping;
          updated[s.name] = { ...base, ...patch };
        }
        return updated;
      }
      return {
        ...prev,
        [activeSheetName]: { ...activeMapping, ...patch },
      };
    });
  };

  const maxCols = useMemo(() => {
    if (!activeSheet) return 0;
    return activeSheet.rows.reduce((max, r) => Math.max(max, r.length), 0);
  }, [activeSheet]);

  const columnOptions = useMemo(() => {
    if (!activeSheet) return [];
    return getColumnOptions(
      activeSheet.rows,
      activeMapping.headerRowIndex,
      activeSheet.protection
    );
  }, [activeSheet, activeMapping.headerRowIndex]);

  const evaluateSheetRows = useCallback(
    (sheet: SheetData, mapping: SheetMapping, sheetOverrides: Record<number, string>) => {
      const evalMap = new Map<number, RowEvaluation>();
      const start = Math.max(0, mapping.startRowIndex);
      const end = Math.min(sheet.rows.length - 1, mapping.endRowIndex);

      for (let r = start; r <= end; r++) {
        const row = sheet.rows[r] || [];
        const sourceRaw = row[mapping.sourceColIndex];
        const existingTarget = row[mapping.targetColIndex];
        const sourceNumeric = parseNumericCell(sourceRaw);

        const targetRef = `${columnIndexToLetter(mapping.targetColIndex)}${r + 1}`.toUpperCase();
        const isFormulaTarget = sheet.protection.formulaCells.has(targetRef);
        const isTargetLocked =
          isFormulaTarget ||
          (sheet.protection.isProtected && !sheet.protection.unlockedCells.has(targetRef));

        const evaluated = evaluateRules(sourceRaw, rules, fallbackRemark, fallbackTone);
        const hasManual = Object.prototype.hasOwnProperty.call(sheetOverrides, r);
        const manualVal = hasManual ? sheetOverrides[r] : undefined;

        let finalRemark: CellValue = existingTarget;
        if (!isTargetLocked) {
          if (hasManual) {
            finalRemark = manualVal;
          } else if (mapping.overwriteExisting || isCellEmpty(existingTarget)) {
            finalRemark = evaluated.remark !== null ? evaluated.remark : existingTarget;
          }
        }

        evalMap.set(r, {
          rowIndex: r,
          sourceRaw,
          sourceNumeric,
          computedRemark: evaluated.remark,
          tone: evaluated.tone,
          matchedRuleId: evaluated.ruleId,
          isManualOverride: hasManual && !isTargetLocked,
          finalRemark,
          isTargetLocked,
        });
      }
      return evalMap;
    },
    [rules, fallbackRemark, fallbackTone]
  );

  const activeEvaluations = useMemo(() => {
    if (!activeSheet) return new Map<number, RowEvaluation>();
    return evaluateSheetRows(
      activeSheet,
      activeMapping,
      manualOverrides[activeSheet.name] || {}
    );
  }, [activeSheet, activeMapping, manualOverrides, evaluateSheetRows]);

  const activeEvalList = useMemo(
    () => Array.from(activeEvaluations.values()),
    [activeEvaluations]
  );

  const buildSurgicalPatchesAndCsv = useCallback((): {
    patchesBySheet: Record<string, CellPatch[]>;
    updatedSheetsForCsv: Record<string, CellValue[][]>;
  } => {
    const patchesBySheet: Record<string, CellPatch[]> = {};
    const updatedSheetsForCsv: Record<string, CellValue[][]> = {};

    for (const sheet of sheets) {
      const shouldProcess = applyToAllSheets || sheet.name === activeSheetName;
      const mapping = mappingsBySheet[sheet.name] || activeMapping;
      const clonedRows = sheet.rows.map((r) => [...r]);
      const patches: CellPatch[] = [];
      const seenCoords = new Set<string>();

      // Include any explicitly edited unlocked cells (e.g. marks cells)
      const sheetCellEdits = editedCells[sheet.name] || {};
      for (const [key, val] of Object.entries(sheetCellEdits)) {
        const [rStr, cStr] = key.split(':');
        const r = Number(rStr);
        const c = Number(cStr);
        if (Number.isFinite(r) && Number.isFinite(c) && isCellUnlocked(sheet, r, c)) {
          patches.push({ row: r, col: c, value: val });
          seenCoords.add(`${r}:${c}`);
        }
      }

      if (shouldProcess) {
        const evals = evaluateSheetRows(sheet, mapping, manualOverrides[sheet.name] || {});
        const targetCol = mapping.targetColIndex;

        for (let r = 0; r < clonedRows.length; r++) {
          while (clonedRows[r].length <= targetCol) {
            clonedRows[r].push('');
          }
        }

        // Only write a new column header if sheet is unlocked AND user added a brand-new column
        const sheetMaxCols = sheet.rows.reduce((max, r) => Math.max(max, r.length), 0);
        if (
          !sheet.protection.isProtected &&
          targetCol >= sheetMaxCols &&
          clonedRows[mapping.headerRowIndex]
        ) {
          const headerVal = mapping.newTargetHeader.trim() || 'ملاحظة الأستاذ';
          clonedRows[mapping.headerRowIndex][targetCol] = headerVal;
          patches.push({ row: mapping.headerRowIndex, col: targetCol, value: headerVal });
        }

        evals.forEach((ev, rowIdx) => {
          if (ev.isTargetLocked) return; // Never touch locked or formula cells

          const origVal = sheet.rows[rowIdx]?.[targetCol] ?? '';
          const nextVal = ev.finalRemark ?? '';
          clonedRows[rowIdx][targetCol] = nextVal;

          // Only queue patch if value changed or manual override was applied
          if (String(origVal) !== String(nextVal) || ev.isManualOverride) {
            const coord = `${rowIdx}:${targetCol}`;
            if (!seenCoords.has(coord)) {
              patches.push({ row: rowIdx, col: targetCol, value: nextVal });
              seenCoords.add(coord);
            }
          }
        });
      }

      patchesBySheet[sheet.name] = patches;
      updatedSheetsForCsv[sheet.name] = clonedRows;
    }

    return { patchesBySheet, updatedSheetsForCsv };
  }, [
    sheets,
    applyToAllSheets,
    activeSheetName,
    mappingsBySheet,
    activeMapping,
    editedCells,
    evaluateSheetRows,
    manualOverrides,
  ]);

  const handleExport = async (format: 'xlsx' | 'csv') => {
    if (!workbook || !fileName) return;
    try {
      const { patchesBySheet, updatedSheetsForCsv } = buildSurgicalPatchesAndCsv();
      await exportWorkbookFile(
        rawBuffer,
        workbook,
        patchesBySheet,
        updatedSheetsForCsv,
        fileName,
        format,
        activeSheetName
      );
      showToast(
        format === 'xlsx'
          ? 'تم تصدير ملف Excel بنفس التنسيق والأقفال الأصلية'
          : 'تم تصدير ملف CSV بنجاح'
      );
    } catch {
      setErrorMsg('حدث خطأ أثناء تصدير الملف. يرجى المحاولة مرة أخرى.');
    }
  };

  const handleApplyPreset = (preset: RulePreset) => {
    setRules(preset.rules.map((r) => ({ ...r, id: `${r.id}-${Date.now()}` })));
    setFallbackRemark(preset.fallbackRemark);
    setFallbackTone(preset.fallbackTone);
    if (preset.scaleLabel.includes('100')) setPassThreshold(50);
    else if (preset.scaleLabel.includes('10')) setPassThreshold(5);
    else setPassThreshold(10);
    showToast(`تم تطبيق قالب "${preset.name}"`);
  };

  const handleSaveCustomPreset = (name: string) => {
    const newPreset: RulePreset = {
      id: `custom-${Date.now()}`,
      name,
      description: `قالب مخصص يحتوي على ${rules.length} شروط`,
      scaleLabel: 'مخصص',
      rules: rules.map((r) => ({ ...r })),
      fallbackRemark,
      fallbackTone,
      isCustom: true,
    };
    const next = [...customPresets, newPreset];
    setCustomPresets(next);
    saveCustomPresets(next);
    showToast(`تم حفظ القالب "${name}"`);
  };

  const handleDeleteCustomPreset = (id: string) => {
    const next = customPresets.filter((p) => p.id !== id);
    setCustomPresets(next);
    saveCustomPresets(next);
    showToast('تم حذف القالب');
  };

  const handleManualOverride = (rowIndex: number, value: string) => {
    if (!activeSheetName) return;
    setManualOverrides((prev) => ({
      ...prev,
      [activeSheetName]: {
        ...(prev[activeSheetName] || {}),
        [rowIndex]: value,
      },
    }));
  };

  const handleClearManualOverride = (rowIndex: number) => {
    if (!activeSheetName) return;
    setManualOverrides((prev) => {
      const sheetMap = { ...(prev[activeSheetName] || {}) };
      delete sheetMap[rowIndex];
      return {
        ...prev,
        [activeSheetName]: sheetMap,
      };
    });
  };

  const handleEditUnlockedCell = (rowIndex: number, colIndex: number, rawInput: string) => {
    if (!activeSheet || !isCellUnlocked(activeSheet, rowIndex, colIndex)) return;
    const trimmed = rawInput.trim();
    const numericCandidate = parseNumericCell(trimmed);
    const finalVal: CellValue =
      trimmed === '' ? '' : numericCandidate !== null ? numericCandidate : rawInput;

    setSheets((prev) =>
      prev.map((s) => {
        if (s.name !== activeSheet.name) return s;
        const nextRows = s.rows.map((r, rIdx) => {
          if (rIdx !== rowIndex) return r;
          const copy = [...r];
          copy[colIndex] = finalVal;
          return copy;
        });
        return { ...s, rows: nextRows };
      })
    );

    setEditedCells((prev) => ({
      ...prev,
      [activeSheet.name]: {
        ...(prev[activeSheet.name] || {}),
        [`${rowIndex}:${colIndex}`]: finalVal,
      },
    }));
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        className="sr-only"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) handleUploadFile(f);
          e.target.value = '';
        }}
      />

      {/* Strict 3-Zone Top Bar */}
      <header className="no-print sticky top-0 z-30 border-b border-slate-200 bg-white/95 backdrop-blur-xs">
        <div className="mx-auto flex max-w-[1440px] items-center justify-between gap-8 px-4 py-3 sm:px-6">
          {/* Zone 1: Brand Wordmark */}
          <a
            href="#top"
            onClick={(e) => {
              e.preventDefault();
              setActiveView('workspace');
            }}
            className="flex items-center gap-2.5 text-lg font-extrabold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
          >
            <img
              src="/icon.svg"
              alt=""
              width={28}
              height={28}
              className="h-7 w-7 rounded-md shrink-0"
            />
            <span>ملاحظات الاستاذ</span>
          </a>

          {/* Zone 2: Concise single-line nav links */}
          <nav
            aria-label="التنقل الرئيسي"
            className="hidden md:flex items-center gap-6 text-sm font-semibold"
          >
            <button
              type="button"
              onClick={() => setActiveView('workspace')}
              className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
                activeView === 'workspace'
                  ? 'border-emerald-700 text-emerald-800'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              مساحة العمل
            </button>
            <button
              type="button"
              onClick={() => setActiveView('presets')}
              className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
                activeView === 'presets'
                  ? 'border-emerald-700 text-emerald-800'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              القوالب الجاهزة
            </button>
            <button
              type="button"
              onClick={() => setActiveView('guide')}
              className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
                activeView === 'guide'
                  ? 'border-emerald-700 text-emerald-800'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              دليل الاستخدام
            </button>
          </nav>

          {/* Zone 3: Install CTA + Primary CTA */}
          <div className="flex items-center gap-2.5 shrink-0">
            <PWAInstallButton />
            {fileName ? (
              <button
                type="button"
                onClick={() => handleExport('xlsx')}
                className="inline-flex h-10 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-sm font-semibold text-white transition-colors hover:bg-emerald-800 whitespace-nowrap shrink-0"
              >
                <Download className="h-4 w-4" aria-hidden="true" />
                <span>تصدير Excel</span>
              </button>
            ) : (
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex h-10 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-sm font-semibold text-white transition-colors hover:bg-emerald-800 whitespace-nowrap shrink-0"
              >
                <FileUp className="h-4 w-4" aria-hidden="true" />
                <span>استيراد ملف</span>
              </button>
            )}
          </div>
        </div>

        {/* Mobile navigation row */}
        <div className="flex items-center gap-4 border-t border-slate-100 px-4 py-2 md:hidden overflow-x-auto">
          <button
            type="button"
            onClick={() => setActiveView('workspace')}
            className={`text-xs font-semibold whitespace-nowrap shrink-0 ${
              activeView === 'workspace' ? 'text-emerald-800' : 'text-slate-600'
            }`}
          >
            مساحة العمل
          </button>
          <button
            type="button"
            onClick={() => setActiveView('presets')}
            className={`text-xs font-semibold whitespace-nowrap shrink-0 ${
              activeView === 'presets' ? 'text-emerald-800' : 'text-slate-600'
            }`}
          >
            القوالب الجاهزة
          </button>
          <button
            type="button"
            onClick={() => setActiveView('guide')}
            className={`text-xs font-semibold whitespace-nowrap shrink-0 ${
              activeView === 'guide' ? 'text-emerald-800' : 'text-slate-600'
            }`}
          >
            دليل الاستخدام
          </button>
        </div>
      </header>

      {/* Main Viewport */}
      <main id="top" className="mx-auto max-w-[1440px] px-4 py-6 sm:px-6">
        {errorMsg && (
          <div
            role="alert"
            className="mb-5 flex items-center justify-between gap-3 rounded-xl border border-rose-200 bg-rose-50 px-4 py-3 text-sm font-medium text-rose-900"
          >
            <div className="flex items-center gap-2">
              <AlertCircle className="h-4 w-4 shrink-0 text-rose-700" aria-hidden="true" />
              <span>{errorMsg}</span>
            </div>
            <button
              type="button"
              onClick={() => setErrorMsg(null)}
              className="text-xs font-bold text-rose-700 hover:underline"
            >
              إغلاق
            </button>
          </div>
        )}

        {toastMsg && (
          <div
            role="status"
            aria-live="polite"
            className="no-print fixed bottom-4 right-4 z-50 flex items-center gap-2 rounded-lg border border-emerald-200 bg-emerald-800 px-4 py-2.5 text-xs font-semibold text-white shadow-lg"
          >
            <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-200" aria-hidden="true" />
            <span>{toastMsg}</span>
          </div>
        )}

        {activeView === 'workspace' && (
          <div className="space-y-6">
            <div className="no-print flex flex-wrap items-end justify-between gap-4 border-b border-slate-200 pb-4">
              <div>
                <h1 className="text-2xl font-extrabold text-slate-900 sm:text-3xl">
                  توليد ملاحظات التلاميذ تلقائياً
                </h1>
                <p className="mt-1 text-sm text-slate-600">
                  استورد كشف النقاط، حدد عمود المعدل وعمود الملاحظة، وسيتم ملء الخلايا المسموح بها
                  مع الحفاظ الكامل على تنسيق الملف وأقفاله.
                </p>
              </div>

              {fileName && (
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => fileInputRef.current?.click()}
                    className="inline-flex h-10 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
                  >
                    <FileUp className="h-4 w-4" aria-hidden="true" />
                    <span>تغيير الملف</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => handleExport('csv')}
                    className="inline-flex h-10 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
                  >
                    <Download className="h-4 w-4" aria-hidden="true" />
                    <span>تصدير CSV</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => window.print()}
                    className="inline-flex h-10 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
                  >
                    <Printer className="h-4 w-4" aria-hidden="true" />
                    <span>طباعة</span>
                  </button>
                </div>
              )}
            </div>

            <div className="grid grid-cols-1 items-start gap-6 lg:grid-cols-12">
              <div className="no-print space-y-6 lg:col-span-5">
                {activeSheet && (
                  <ColumnMapper
                    totalRows={activeSheet.rows.length}
                    maxCols={maxCols}
                    columnOptions={columnOptions}
                    mapping={activeMapping}
                    sheetCount={sheets.length}
                    isProtected={activeSheet.protection.isProtected}
                    applyToAllSheets={applyToAllSheets}
                    onChangeMapping={updateActiveMapping}
                    onToggleAllSheets={setApplyToAllSheets}
                  />
                )}

                <RuleBuilder
                  rules={rules}
                  fallbackRemark={fallbackRemark}
                  fallbackTone={fallbackTone}
                  presets={allPresets}
                  onChangeRules={setRules}
                  onChangeFallback={(remark, tone) => {
                    setFallbackRemark(remark);
                    setFallbackTone(tone);
                  }}
                  onApplyPreset={handleApplyPreset}
                  onSaveCustomPreset={handleSaveCustomPreset}
                />
              </div>

              <div className="space-y-6 lg:col-span-7">
                <SpreadsheetPreview
                  fileName={fileName}
                  sheetNames={sheets.map((s) => s.name)}
                  activeSheetName={activeSheetName}
                  activeSheet={activeSheet}
                  mapping={activeMapping}
                  evaluations={activeEvaluations}
                  onSelectSheet={setActiveSheetName}
                  onUploadFile={handleUploadFile}
                  onLoadSample={handleLoadSample}
                  onDownloadTemplate={downloadBlankTemplate}
                  onManualOverride={handleManualOverride}
                  onClearManualOverride={handleClearManualOverride}
                  onEditCell={handleEditUnlockedCell}
                />

                {activeSheet && (
                  <StatsSummary
                    evaluations={activeEvalList}
                    passThreshold={passThreshold}
                    onChangePassThreshold={setPassThreshold}
                  />
                )}
              </div>
            </div>
          </div>
        )}

        {activeView === 'presets' && (
          <div className="space-y-6">
            <div className="border-b border-slate-200 pb-4">
              <h1 className="text-2xl font-extrabold text-slate-900">
                القوالب الجاهزة وقوالبك المحفوظة
              </h1>
              <p className="mt-1 text-sm text-slate-600">
                اختر أحد سلالم التنقيط الجاهزة لتطبيقه فوراً في مساحة العمل، أو أدر قوالبك
                المخصصة المحفوظة على جهازك.
              </p>
            </div>

            <div className="grid grid-cols-1 gap-5 md:grid-cols-2">
              {allPresets.map((preset) => (
                <article
                  key={preset.id}
                  className="flex flex-col justify-between rounded-xl border border-slate-200 bg-white p-5"
                >
                  <div>
                    <div className="flex items-start justify-between gap-3">
                      <div>
                        <div className="flex items-center gap-2 text-xs text-slate-500">
                          <span>سلم {preset.scaleLabel}</span>
                          <span aria-hidden="true">·</span>
                          <span>{preset.rules.length} شروط</span>
                          {preset.isCustom && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span className="font-semibold text-emerald-700">قالب شخصي</span>
                            </>
                          )}
                        </div>
                        <h2 className="mt-1 text-lg font-bold text-slate-900">{preset.name}</h2>
                        <p className="mt-1 text-xs text-slate-600">{preset.description}</p>
                      </div>

                      {preset.isCustom && (
                        <button
                          type="button"
                          onClick={() => handleDeleteCustomPreset(preset.id)}
                          aria-label={`حذف قالب ${preset.name}`}
                          className="rounded-lg p-2 text-rose-600 hover:bg-rose-50"
                        >
                          <Trash2 className="h-4 w-4" />
                        </button>
                      )}
                    </div>

                    <div className="mt-4 divide-y divide-slate-100 rounded-lg border border-slate-100 bg-slate-50/60">
                      {preset.rules.map((r) => (
                        <div
                          key={r.id}
                          className="flex items-center justify-between gap-3 px-3 py-2 text-xs"
                        >
                          <span className="font-mono-num font-semibold text-slate-700">
                            {r.operator === 'empty'
                              ? 'خلية فارغة'
                              : r.operator === 'between'
                              ? `${r.value1} — ${r.value2}`
                              : `${
                                  r.operator === 'lt'
                                    ? '<'
                                    : r.operator === 'lte'
                                    ? '≤'
                                    : r.operator === 'gt'
                                    ? '>'
                                    : r.operator === 'gte'
                                    ? '≥'
                                    : r.operator === 'eq'
                                    ? '='
                                    : '≠'
                                } ${r.value1}`}
                          </span>
                          <span className="flex items-center gap-2 font-medium text-slate-900">
                            <span
                              className={`h-2 w-2 rounded-full ${TONE_STYLES[r.tone].dot}`}
                              aria-hidden="true"
                            />
                            <span>{r.remark}</span>
                          </span>
                        </div>
                      ))}
                      {preset.fallbackRemark && (
                        <div className="flex items-center justify-between gap-3 px-3 py-2 text-xs">
                          <span className="font-semibold text-slate-500">وإلا</span>
                          <span className="font-medium text-slate-900">
                            {preset.fallbackRemark}
                          </span>
                        </div>
                      )}
                    </div>
                  </div>

                  <div className="mt-5 flex items-center justify-end">
                    <button
                      type="button"
                      onClick={() => {
                        handleApplyPreset(preset);
                        setActiveView('workspace');
                      }}
                      className="inline-flex h-10 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-sm font-semibold text-white transition-colors hover:bg-emerald-800 whitespace-nowrap shrink-0"
                    >
                      <Layers className="h-4 w-4" aria-hidden="true" />
                      <span>اعتماد هذا القالب</span>
                    </button>
                  </div>
                </article>
              ))}
            </div>
          </div>
        )}

        {activeView === 'guide' && (
          <div className="mx-auto max-w-3xl space-y-6">
            <div className="border-b border-slate-200 pb-4">
              <h1 className="text-2xl font-extrabold text-slate-900">
                دليل استخدام تطبيق ملاحظات الاستاذ
              </h1>
              <p className="mt-1 text-sm text-slate-600">
                خطوات سريعة لإدخال ملف النقاط وتصدير الملاحظات مع الحفاظ الكامل على الملف الأصلي.
              </p>
            </div>

            <div className="space-y-4">
              <section className="rounded-xl border border-slate-200 bg-white p-5">
                <div className="flex items-center gap-2.5 text-base font-bold text-slate-900">
                  <FileSpreadsheet className="h-5 w-5 text-emerald-700" aria-hidden="true" />
                  <h2>01. الحفاظ على أقفال الملف وتنسيقاته</h2>
                </div>
                <p className="mt-2 text-sm leading-relaxed text-slate-600">
                  عند استيراد ملف <span className="font-mono-num">.xlsx</span> محمي (مثل كشوف
                  النقاط الرسمية)، يكتشف التطبيق الخلايا المقفلة والصيغ الحسابية ولا يلمسها إطلاقاً،
                  ويعدّل فقط خلايا النقاط والملاحظات المسموح بتعديلها مع إبقاء كافة الألوان
                  والحدود وإعدادات الطباعة والاتجاه كما هي عند التصدير.
                </p>
              </section>

              <section className="rounded-xl border border-slate-200 bg-white p-5">
                <div className="flex items-center gap-2.5 text-base font-bold text-slate-900">
                  <BookOpen className="h-5 w-5 text-emerald-700" aria-hidden="true" />
                  <h2>02. ضبط الأعمدة والشروط</h2>
                </div>
                <p className="mt-2 text-sm leading-relaxed text-slate-600">
                  حدد العمود المصدري الذي يضم النقطة أو المعدل (مثلاً العمود{' '}
                  <span className="font-mono-num font-bold">E</span>)، ثم حدد العمود الهدف الذي
                  ستُكتب فيه الملاحظة (مثلاً العمود{' '}
                  <span className="font-mono-num font-bold">F</span>). تُقرأ الشروط بالترتيب من
                  الأعلى للأسفل، وبإمكانك النقر على أي خلية مسموح بها لتعديلها يدوياً عند الحاجة.
                </p>
              </section>

              <section className="rounded-xl border border-slate-200 bg-white p-5">
                <div className="flex items-center gap-2.5 text-base font-bold text-slate-900">
                  <Download className="h-5 w-5 text-emerald-700" aria-hidden="true" />
                  <h2>03. التثبيت والعمل دون اتصال بالإنترنت (PWA)</h2>
                </div>
                <ul className="mt-2 space-y-2 text-sm leading-relaxed text-slate-600">
                  <li>
                    <strong>على الكمبيوتر وAndroid:</strong> اضغط على زر{' '}
                    <strong>تثبيت التطبيق</strong> في الشريط العلوي أو من قائمة المتصفح لتثبيته
                    كتطبيق مستقل يعمل بدون إنترنت.
                  </li>
                  <li>
                    <strong>على iPhone وiPad:</strong> افتح التطبيق في متصفح Safari ثم اضغط على زر{' '}
                    <strong>مشاركة</strong> واختر <strong>إضافة إلى الشاشة الرئيسية</strong>.
                  </li>
                </ul>
              </section>
            </div>
          </div>
        )}
      </main>

      <footer className="no-print mt-12 border-t border-slate-200 bg-white py-5">
        <div className="mx-auto flex max-w-[1440px] flex-wrap items-center justify-between gap-3 px-4 text-xs text-slate-500 sm:px-6">
          <span>ملاحظات الاستاذ — أداة مساعدة للمعلمين والأساتذة، تعمل محلياً دون إنترنت.</span>
          <button
            type="button"
            onClick={downloadBlankTemplate}
            className="font-semibold text-emerald-700 hover:underline"
          >
            تنزيل نموذج Excel فارغ
          </button>
        </div>
      </footer>

      <OfflineIndicator />
    </div>
  );
}
