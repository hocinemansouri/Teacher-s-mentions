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
  computeRowFormulaAverage,
  evaluateRules,
  isCellEmpty,
  isPureNumericText,
  loadCustomPresets,
  loadSavedActiveRules,
  parseNumericCell,
  saveActiveRules,
  saveCustomPresets,
  TONE_STYLES,
} from './utils/ruleEngine';

type ActiveView = 'workspace' | 'presets' | 'guide';

interface SheetOverrides {
  appreciation: Record<number, string>;
  guidance: Record<number, string>;
}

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
  const [manualOverrides, setManualOverrides] = useState<Record<string, SheetOverrides>>({});
  const [editedCells, setEditedCells] = useState<
    Record<string, Record<string, CellValue>>
  >({});

  // Rules & Presets state
  const [customPresets, setCustomPresets] = useState<RulePreset[]>(() => loadCustomPresets());
  const [rules, setRules] = useState<GradingRule[]>(() => {
    const saved = loadSavedActiveRules();
    return saved ? saved.rules : BUILTIN_PRESETS[0].rules;
  });
  const [fallbackAppreciation, setFallbackAppreciation] = useState<string>(() => {
    const saved = loadSavedActiveRules();
    return saved ? saved.fallbackAppreciation : BUILTIN_PRESETS[0].fallbackAppreciation;
  });
  const [fallbackGuidance, setFallbackGuidance] = useState<string>(() => {
    const saved = loadSavedActiveRules();
    return saved ? saved.fallbackGuidance : BUILTIN_PRESETS[0].fallbackGuidance;
  });
  const [fallbackTone, setFallbackTone] = useState<SemanticTone>(() => {
    const saved = loadSavedActiveRules();
    return saved ? saved.fallbackTone : BUILTIN_PRESETS[0].fallbackTone;
  });
  const [passThreshold, setPassThreshold] = useState<number>(10);

  const allPresets = useMemo(() => [...BUILTIN_PRESETS, ...customPresets], [customPresets]);

  useEffect(() => {
    saveActiveRules({
      rules,
      fallbackAppreciation,
      fallbackGuidance,
      fallbackTone,
    });
  }, [rules, fallbackAppreciation, fallbackGuidance, fallbackTone]);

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
    showToast('تم تحميل الملف التجريبي (الأعمدة E و G و H -> التقديرات I والإرشادات J)');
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

  const columnOptions = useMemo(() => {
    if (!activeSheet) return [];
    return getColumnOptions(
      activeSheet.rows,
      activeMapping.headerRowIndex,
      activeSheet.protection,
      activeSheet.merges
    );
  }, [activeSheet, activeMapping.headerRowIndex]);

  const evaluateSheetRows = useCallback(
    (sheet: SheetData, mapping: SheetMapping, overrides?: SheetOverrides) => {
      const evalMap = new Map<number, RowEvaluation>();
      const start = Math.max(0, mapping.startRowIndex);
      const end = Math.min(sheet.rows.length - 1, mapping.endRowIndex);
      const appOv = overrides?.appreciation || {};
      const guidOv = overrides?.guidance || {};

      for (let r = start; r <= end; r++) {
        const row = sheet.rows[r] || [];
        const isEntireRowBlank = row.every((cell) => isCellEmpty(cell));

        const calculatedAverage =
          mapping.sourceMode === 'formula'
            ? computeRowFormulaAverage(row, mapping.formula)
            : parseNumericCell(row[mapping.sourceColIndex]);

        const evalInput: CellValue =
          mapping.sourceMode === 'formula'
            ? calculatedAverage
            : calculatedAverage !== null
            ? calculatedAverage
            : row[mapping.sourceColIndex];

        const evaluated = isEntireRowBlank
          ? {
              appreciation: null,
              guidance: null,
              tone: 'slate' as SemanticTone,
              ruleId: null,
            }
          : evaluateRules(
              evalInput,
              rules,
              fallbackAppreciation,
              fallbackGuidance,
              fallbackTone
            );

        const appCol = mapping.appreciationColIndex;
        const guidCol = mapping.guidanceColIndex;

        const existingApp = row[appCol];
        const existingGuid = row[guidCol];

        const appRef = `${columnIndexToLetter(appCol)}${r + 1}`.toUpperCase();
        const guidRef = `${columnIndexToLetter(guidCol)}${r + 1}`.toUpperCase();

        const isAppreciationLocked =
          sheet.protection.formulaCells.has(appRef) ||
          (sheet.protection.isProtected && !sheet.protection.unlockedCells.has(appRef));

        const isGuidanceLocked =
          sheet.protection.formulaCells.has(guidRef) ||
          (sheet.protection.isProtected && !sheet.protection.unlockedCells.has(guidRef));

        const hasManualApp = Object.prototype.hasOwnProperty.call(appOv, r);
        const hasManualGuid = Object.prototype.hasOwnProperty.call(guidOv, r);

        let finalAppreciation: CellValue = existingApp;
        if (!isAppreciationLocked) {
          const safeComputedApp =
            evaluated.appreciation !== null && !isPureNumericText(evaluated.appreciation)
              ? evaluated.appreciation
              : null;
          const existingAppIsNumeric = isPureNumericText(existingApp);

          if (hasManualApp) {
            finalAppreciation = appOv[r];
          } else if (
            mapping.overwriteExisting ||
            isCellEmpty(existingApp) ||
            existingAppIsNumeric
          ) {
            finalAppreciation =
              safeComputedApp !== null
                ? safeComputedApp
                : existingAppIsNumeric
                ? ''
                : existingApp;
          }
        }

        let finalGuidance: CellValue = existingGuid;
        if (!isGuidanceLocked) {
          if (hasManualGuid) {
            finalGuidance = guidOv[r];
          } else if (mapping.overwriteExisting || isCellEmpty(existingGuid)) {
            finalGuidance =
              evaluated.guidance !== null ? evaluated.guidance : existingGuid;
          }
        }

        evalMap.set(r, {
          rowIndex: r,
          calculatedAverage,
          computedAppreciation: evaluated.appreciation,
          computedGuidance: evaluated.guidance,
          tone: evaluated.tone,
          matchedRuleId: evaluated.ruleId,
          isManualAppreciation: hasManualApp && !isAppreciationLocked,
          isManualGuidance: hasManualGuid && !isGuidanceLocked,
          finalAppreciation,
          finalGuidance,
          isAppreciationLocked,
          isGuidanceLocked,
        });
      }
      return evalMap;
    },
    [rules, fallbackAppreciation, fallbackGuidance, fallbackTone]
  );

  const activeEvaluations = useMemo(() => {
    if (!activeSheet) return new Map<number, RowEvaluation>();
    return evaluateSheetRows(
      activeSheet,
      activeMapping,
      manualOverrides[activeSheet.name]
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

      // Include any explicitly edited unlocked mark cells (never target appreciation/guidance columns here)
      const sheetCellEdits = editedCells[sheet.name] || {};
      for (const [key, val] of Object.entries(sheetCellEdits)) {
        const [rStr, cStr] = key.split(':');
        const r = Number(rStr);
        const c = Number(cStr);
        if (
          Number.isFinite(r) &&
          Number.isFinite(c) &&
          c !== mapping.appreciationColIndex &&
          c !== mapping.guidanceColIndex &&
          isCellUnlocked(sheet, r, c)
        ) {
          patches.push({ row: r, col: c, value: val });
          seenCoords.add(`${r}:${c}`);
        }
      }

      if (shouldProcess) {
        const evals = evaluateSheetRows(sheet, mapping, manualOverrides[sheet.name]);
        const appCol = mapping.appreciationColIndex;
        const guidCol = mapping.guidanceColIndex;

        evals.forEach((ev, rowIdx) => {
          if (!clonedRows[rowIdx]) return;

          // Patch Appreciation column (I) — strictly textual notes, NEVER numerical average
          if (!ev.isAppreciationLocked) {
            const origApp = sheet.rows[rowIdx]?.[appCol] ?? '';
            const rawNextApp = ev.finalAppreciation ?? '';
            const nextApp =
              typeof rawNextApp === 'number' || isPureNumericText(rawNextApp)
                ? ev.computedAppreciation && !isPureNumericText(ev.computedAppreciation)
                  ? ev.computedAppreciation
                  : ''
                : String(rawNextApp);

            clonedRows[rowIdx][appCol] = nextApp;
            if (String(origApp) !== nextApp || ev.isManualAppreciation) {
              const coord = `${rowIdx}:${appCol}`;
              if (!seenCoords.has(coord)) {
                patches.push({ row: rowIdx, col: appCol, value: nextApp });
                seenCoords.add(coord);
              }
            }
          }

          // Patch Guidance column (J) — only if distinct from Appreciation column
          if (!ev.isGuidanceLocked && guidCol !== appCol) {
            const origGuid = sheet.rows[rowIdx]?.[guidCol] ?? '';
            const nextGuid = ev.finalGuidance ?? '';
            clonedRows[rowIdx][guidCol] = nextGuid;
            if (String(origGuid) !== String(nextGuid) || ev.isManualGuidance) {
              const coord = `${rowIdx}:${guidCol}`;
              if (!seenCoords.has(coord)) {
                patches.push({ row: rowIdx, col: guidCol, value: nextGuid });
                seenCoords.add(coord);
              }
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
          ? 'تم تصدير ملف Excel بالتقديرات والإرشادات مع الحفاظ على التنسيق والأقفال'
          : 'تم تصدير ملف CSV بنجاح'
      );
    } catch {
      setErrorMsg('حدث خطأ أثناء تصدير الملف. يرجى المحاولة مرة أخرى.');
    }
  };

  const handleApplyPreset = (preset: RulePreset) => {
    setRules(preset.rules.map((r) => ({ ...r, id: `${r.id}-${Date.now()}` })));
    setFallbackAppreciation(preset.fallbackAppreciation);
    setFallbackGuidance(preset.fallbackGuidance);
    setFallbackTone(preset.fallbackTone);
    if (preset.scaleLabel.includes('100')) setPassThreshold(50);
    else if (preset.scaleLabel.includes('10')) setPassThreshold(5);
    else setPassThreshold(10);
    showToast(`تم تطبيق نموذج "${preset.name}"`);
  };

  const handleSaveCustomPreset = (name: string) => {
    const newPreset: RulePreset = {
      id: `custom-${Date.now()}`,
      name,
      description: `نموذج مخصص يحتوي على ${rules.length} شروط للتقديرات والإرشادات`,
      scaleLabel: 'مخصص',
      rules: rules.map((r) => ({ ...r })),
      fallbackAppreciation,
      fallbackGuidance,
      fallbackTone,
      isCustom: true,
    };
    const next = [...customPresets, newPreset];
    setCustomPresets(next);
    saveCustomPresets(next);
    showToast(`تم حفظ النموذج "${name}"`);
  };

  const handleDeleteCustomPreset = (id: string) => {
    const next = customPresets.filter((p) => p.id !== id);
    setCustomPresets(next);
    saveCustomPresets(next);
    showToast('تم حذف النموذج');
  };

  const handleManualOverride = (
    rowIndex: number,
    target: 'appreciation' | 'guidance',
    value: string
  ) => {
    if (!activeSheetName) return;
    setManualOverrides((prev) => {
      const current = prev[activeSheetName] || { appreciation: {}, guidance: {} };
      return {
        ...prev,
        [activeSheetName]: {
          ...current,
          [target]: {
            ...current[target],
            [rowIndex]: value,
          },
        },
      };
    });
  };

  const handleClearManualOverride = (
    rowIndex: number,
    target: 'appreciation' | 'guidance'
  ) => {
    if (!activeSheetName) return;
    setManualOverrides((prev) => {
      const current = prev[activeSheetName] || { appreciation: {}, guidance: {} };
      const nextTargetMap = { ...current[target] };
      delete nextTargetMap[rowIndex];
      return {
        ...prev,
        [activeSheetName]: {
          ...current,
          [target]: nextTargetMap,
        },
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
              النماذج المحفوظة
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
            النماذج المحفوظة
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
                  حساب المعدل وتوليد التقديرات والإرشادات
                </h1>
                <p className="mt-1 text-sm text-slate-600">
                  يحسب التطبيق المعدل من <span className="font-mono-num font-bold">(E + G + 2×H) ÷ 4</span>{' '}
                  للمعاينة فقط دون إضافته لملف Excel، ويملأ عمود التقديرات (
                  <span className="font-mono-num font-bold">I</span>) وعمود الإرشادات (
                  <span className="font-mono-num font-bold">J</span>).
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
                    columnOptions={columnOptions}
                    mapping={activeMapping}
                    sheetCount={sheets.length}
                    isProtected={activeSheet.protection.isProtected}
                    applyToAllSheets={applyToAllSheets}
                    sampleEvaluation={activeEvalList[0] || null}
                    onChangeMapping={updateActiveMapping}
                    onToggleAllSheets={setApplyToAllSheets}
                  />
                )}

                <RuleBuilder
                  rules={rules}
                  fallbackAppreciation={fallbackAppreciation}
                  fallbackGuidance={fallbackGuidance}
                  fallbackTone={fallbackTone}
                  presets={allPresets}
                  onChangeRules={setRules}
                  onChangeFallback={(app, guid, tone) => {
                    setFallbackAppreciation(app);
                    setFallbackGuidance(guid);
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
                النماذج الجاهزة ونماذجك المحفوظة
              </h1>
              <p className="mt-1 text-sm text-slate-600">
                اختر أحد نماذج التقديرات والإرشادات الجاهزة لتطبيقه فوراً في مساحة العمل، أو أدر
                نماذجك المخصصة المحفوظة على جهازك.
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
                              <span className="font-semibold text-emerald-700">نموذج شخصي</span>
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
                          aria-label={`حذف نموذج ${preset.name}`}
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
                          className="grid grid-cols-12 items-center gap-2 px-3 py-2 text-xs"
                        >
                          <span className="col-span-3 font-mono-num font-semibold text-slate-700">
                            {r.operator === 'empty'
                              ? 'فارغة'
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
                          <span className="col-span-3 flex items-center gap-1.5 font-bold text-slate-900">
                            <span
                              className={`h-2 w-2 shrink-0 rounded-full ${TONE_STYLES[r.tone].dot}`}
                              aria-hidden="true"
                            />
                            <span>{r.appreciation}</span>
                          </span>
                          <span className="col-span-6 text-slate-600">{r.guidance}</span>
                        </div>
                      ))}
                      {(preset.fallbackAppreciation || preset.fallbackGuidance) && (
                        <div className="grid grid-cols-12 items-center gap-2 px-3 py-2 text-xs">
                          <span className="col-span-3 font-semibold text-slate-500">وإلا</span>
                          <span className="col-span-3 font-bold text-slate-900">
                            {preset.fallbackAppreciation}
                          </span>
                          <span className="col-span-6 text-slate-600">
                            {preset.fallbackGuidance}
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
                      <span>اعتماد هذا النموذج</span>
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
                شرح طريقة حساب المعدل تلقائياً وتوليد التقديرات والإرشادات مع الحفاظ الكامل على
                الملف الأصلي.
              </p>
            </div>

            <div className="space-y-4">
              <section className="rounded-xl border border-slate-200 bg-white p-5">
                <div className="flex items-center gap-2.5 text-base font-bold text-slate-900">
                  <FileSpreadsheet className="h-5 w-5 text-emerald-700" aria-hidden="true" />
                  <h2>01. حساب المعدل دون تعديل بنية Excel</h2>
                </div>
                <p className="mt-2 text-sm leading-relaxed text-slate-600">
                  يقوم التطبيق بحساب المعدل لكل تلميذ وفق الصيغة:{' '}
                  <span className="font-mono-num font-bold">(E + G + 2×H) ÷ 4</span> داخل واجهة
                  المعاينة فقط، ولا يُكتب هذا المعدل في ملف Excel إطلاقاً. كما يحافظ التطبيق عند
                  التصدير على جميع أقفال الحماية والألوان والترويسات العليا للملف.
                </p>
              </section>

              <section className="rounded-xl border border-slate-200 bg-white p-5">
                <div className="flex items-center gap-2.5 text-base font-bold text-slate-900">
                  <BookOpen className="h-5 w-5 text-emerald-700" aria-hidden="true" />
                  <h2>02. تعبئة التقديرات (I) والإرشادات (J)</h2>
                </div>
                <p className="mt-2 text-sm leading-relaxed text-slate-600">
                  لكل شرط على المعدل، يمكنك تخصيص التقدير المناسب (مثل: حسن، جيد، ضعيف) لعمود{' '}
                  <span className="font-mono-num font-bold">I</span>، والإرشاد التربوي (مثل: واصل
                  أحسنت، عمل ممتاز، عليك بالاجتهاد أكثر) لعمود{' '}
                  <span className="font-mono-num font-bold">J</span>، مع إمكانية حفظ إعداداتك
                  كنموذج لإعادة استخدامه لاحقاً دون اتصال بالإنترنت.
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
                    <strong>تثبيت التطبيق</strong> في الشريط العلوي لتثبيته والعمل دون إنترنت.
                  </li>
                  <li>
                    <strong>على iPhone وiPad:</strong> افتح التطبيق في Safari واضغط{' '}
                    <strong>مشاركة</strong> ثم <strong>إضافة إلى الشاشة الرئيسية</strong>.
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
