import React from 'react';
import { Calculator, Lock } from 'lucide-react';
import {
  AverageFormulaConfig,
  ColumnOption,
  RowEvaluation,
  SheetMapping,
  SourceMode,
} from '../types';

interface ColumnMapperProps {
  totalRows: number;
  columnOptions: ColumnOption[];
  mapping: SheetMapping;
  sheetCount: number;
  isProtected: boolean;
  applyToAllSheets: boolean;
  sampleEvaluation?: RowEvaluation | null;
  onChangeMapping: (patch: Partial<SheetMapping>) => void;
  onToggleAllSheets: (value: boolean) => void;
}

export const ColumnMapper: React.FC<ColumnMapperProps> = ({
  totalRows,
  columnOptions,
  mapping,
  sheetCount,
  isProtected,
  applyToAllSheets,
  sampleEvaluation,
  onChangeMapping,
  onToggleAllSheets,
}) => {
  const updateFormula = (patch: Partial<AverageFormulaConfig>) => {
    onChangeMapping({
      formula: {
        ...mapping.formula,
        ...patch,
      },
    });
  };

  const setSourceMode = (mode: SourceMode) => {
    onChangeMapping({ sourceMode: mode });
  };

  return (
    <section
      aria-labelledby="mapping-heading"
      className="rounded-xl border border-slate-200 bg-white p-5"
    >
      <div className="border-b border-slate-100 pb-3.5">
        <div className="flex items-center justify-between gap-2">
          <h2 id="mapping-heading" className="text-base font-bold text-slate-900">
            حساب المعدل وتحديد الأعمدة
          </h2>
          {isProtected && (
            <span className="inline-flex items-center gap-1 text-xs font-semibold text-amber-700">
              <Lock className="h-3.5 w-3.5" aria-hidden="true" />
              <span>ورقة محمية</span>
            </span>
          )}
        </div>
        <p className="mt-0.5 text-xs text-slate-500">
          يُحسب المعدل داخل التطبيق فقط ولا يُكتب في ملف Excel؛ ويُملأ كل من عمود التقديرات
          وعمود الإرشادات.
        </p>
      </div>

      {/* Mode Switch */}
      <div className="mt-4">
        <div className="grid grid-cols-2 gap-1 rounded-lg bg-slate-100 p-1">
          <button
            type="button"
            onClick={() => setSourceMode('formula')}
            className={`flex items-center justify-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
              mapping.sourceMode === 'formula'
                ? 'bg-white text-emerald-800 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <Calculator className="h-3.5 w-3.5" aria-hidden="true" />
            <span>حساب المعدل (E + G + 2×H) ÷ 4</span>
          </button>
          <button
            type="button"
            onClick={() => setSourceMode('single')}
            className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
              mapping.sourceMode === 'single'
                ? 'bg-white text-emerald-800 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            قراءة من عمود واحد جاهز
          </button>
        </div>
      </div>

      {/* Formula or Single Source Configuration */}
      {mapping.sourceMode === 'formula' ? (
        <div className="mt-3.5 space-y-3 rounded-lg border border-slate-200 bg-slate-50/70 p-3.5">
          <div className="flex items-center justify-between gap-2 text-xs">
            <span className="font-bold text-slate-800">معادلة حساب المعدل (للمعاينة والتقييم)</span>
            <span className="font-mono-num text-[11px] font-semibold text-emerald-800">
              ({columnOptions[mapping.formula.col1Index]?.letter || 'E'}×{mapping.formula.weight1} +{' '}
              {columnOptions[mapping.formula.col2Index]?.letter || 'G'}×{mapping.formula.weight2} +{' '}
              {columnOptions[mapping.formula.col3Index]?.letter || 'H'}×{mapping.formula.weight3}) ÷{' '}
              {mapping.formula.divisor}
            </span>
          </div>

          <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-3">
            <div>
              <label className="block text-[11px] font-semibold text-slate-600">
                العمود الأول (E)
              </label>
              <div className="mt-1 flex gap-1.5">
                <select
                  aria-label="العمود الأول في المعادلة"
                  value={mapping.formula.col1Index}
                  onChange={(e) => updateFormula({ col1Index: Number(e.target.value) })}
                  className="h-9 min-w-0 flex-1 rounded-lg border border-slate-200 bg-white px-2 text-xs font-medium text-slate-900 focus:border-emerald-600 focus:outline-none"
                >
                  {columnOptions.map((col) => (
                    <option key={col.index} value={col.index}>
                      {col.label}
                    </option>
                  ))}
                </select>
                <input
                  type="number"
                  min={0}
                  step="0.5"
                  aria-label="معامل العمود الأول"
                  value={mapping.formula.weight1}
                  onChange={(e) =>
                    updateFormula({ weight1: Math.max(0, Number(e.target.value) || 0) })
                  }
                  className="font-mono-num h-9 w-12 rounded-lg border border-slate-200 bg-white px-1 text-center text-xs font-semibold text-slate-900 focus:border-emerald-600 focus:outline-none"
                />
              </div>
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-slate-600">
                العمود الثاني (G)
              </label>
              <div className="mt-1 flex gap-1.5">
                <select
                  aria-label="العمود الثاني في المعادلة"
                  value={mapping.formula.col2Index}
                  onChange={(e) => updateFormula({ col2Index: Number(e.target.value) })}
                  className="h-9 min-w-0 flex-1 rounded-lg border border-slate-200 bg-white px-2 text-xs font-medium text-slate-900 focus:border-emerald-600 focus:outline-none"
                >
                  {columnOptions.map((col) => (
                    <option key={col.index} value={col.index}>
                      {col.label}
                    </option>
                  ))}
                </select>
                <input
                  type="number"
                  min={0}
                  step="0.5"
                  aria-label="معامل العمود الثاني"
                  value={mapping.formula.weight2}
                  onChange={(e) =>
                    updateFormula({ weight2: Math.max(0, Number(e.target.value) || 0) })
                  }
                  className="font-mono-num h-9 w-12 rounded-lg border border-slate-200 bg-white px-1 text-center text-xs font-semibold text-slate-900 focus:border-emerald-600 focus:outline-none"
                />
              </div>
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-slate-600">
                العمود الثالث (H)
              </label>
              <div className="mt-1 flex gap-1.5">
                <select
                  aria-label="العمود الثالث في المعادلة"
                  value={mapping.formula.col3Index}
                  onChange={(e) => updateFormula({ col3Index: Number(e.target.value) })}
                  className="h-9 min-w-0 flex-1 rounded-lg border border-slate-200 bg-white px-2 text-xs font-medium text-slate-900 focus:border-emerald-600 focus:outline-none"
                >
                  {columnOptions.map((col) => (
                    <option key={col.index} value={col.index}>
                      {col.label}
                    </option>
                  ))}
                </select>
                <input
                  type="number"
                  min={0}
                  step="0.5"
                  aria-label="معامل العمود الثالث"
                  value={mapping.formula.weight3}
                  onChange={(e) =>
                    updateFormula({ weight3: Math.max(0, Number(e.target.value) || 0) })
                  }
                  className="font-mono-num h-9 w-12 rounded-lg border border-slate-200 bg-white px-1 text-center text-xs font-semibold text-slate-900 focus:border-emerald-600 focus:outline-none"
                />
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
            <label className="flex items-center gap-2 text-xs font-medium text-slate-700">
              <span>القسمة على:</span>
              <input
                type="number"
                min={1}
                step="0.5"
                value={mapping.formula.divisor}
                onChange={(e) =>
                  updateFormula({ divisor: Math.max(1, Number(e.target.value) || 1) })
                }
                className="font-mono-num h-8 w-16 rounded-lg border border-slate-200 bg-white px-2 text-center text-xs font-semibold text-slate-900 focus:border-emerald-600 focus:outline-none"
              />
            </label>

            <label className="flex cursor-pointer items-center gap-2 text-xs text-slate-700">
              <input
                type="checkbox"
                checked={mapping.formula.treatEmptyAsZero}
                onChange={(e) => updateFormula({ treatEmptyAsZero: e.target.checked })}
                className="h-4 w-4 rounded border-slate-300 text-emerald-700 focus:ring-emerald-600"
              />
              <span>اعتبار النقطة الفارغة صفراً (0)</span>
            </label>
          </div>
        </div>
      ) : (
        <div className="mt-3.5">
          <label
            htmlFor="source-col-select"
            className="block text-xs font-semibold text-slate-700"
          >
            العمود المصدري (النقطة / المعدل)
          </label>
          <select
            id="source-col-select"
            value={mapping.sourceColIndex}
            onChange={(e) => onChangeMapping({ sourceColIndex: Number(e.target.value) })}
            className="mt-1.5 h-10 w-full rounded-lg border border-slate-200 bg-slate-50 px-3 text-sm font-medium text-slate-900 focus:border-emerald-600 focus:bg-white focus:outline-none"
          >
            {columnOptions.map((col) => (
              <option key={col.index} value={col.index}>
                {col.label}
              </option>
            ))}
          </select>
        </div>
      )}

      {/* Output Columns: Appreciation (I) & Guidance (J) */}
      <div className="mt-4 grid grid-cols-1 gap-3.5 sm:grid-cols-2">
        <div>
          <label
            htmlFor="appreciation-col-select"
            className="block text-xs font-semibold text-slate-700"
          >
            عمود التقديرات (الافتراضي I)
          </label>
          <select
            id="appreciation-col-select"
            value={mapping.appreciationColIndex}
            onChange={(e) =>
              onChangeMapping({ appreciationColIndex: Number(e.target.value) })
            }
            className="mt-1.5 h-10 w-full rounded-lg border border-slate-200 bg-slate-50 px-3 text-sm font-medium text-slate-900 focus:border-emerald-600 focus:bg-white focus:outline-none"
          >
            {columnOptions.map((col) => (
              <option key={col.index} value={col.index}>
                {col.label}
                {col.hasUnlockedCells ? ' — (قابل للتعديل)' : ''}
              </option>
            ))}
          </select>
        </div>

        <div>
          <label
            htmlFor="guidance-col-select"
            className="block text-xs font-semibold text-slate-700"
          >
            عمود الإرشادات (الافتراضي J)
          </label>
          <select
            id="guidance-col-select"
            value={mapping.guidanceColIndex}
            onChange={(e) => onChangeMapping({ guidanceColIndex: Number(e.target.value) })}
            className="mt-1.5 h-10 w-full rounded-lg border border-slate-200 bg-slate-50 px-3 text-sm font-medium text-slate-900 focus:border-emerald-600 focus:bg-white focus:outline-none"
          >
            {columnOptions.map((col) => (
              <option key={col.index} value={col.index}>
                {col.label}
                {col.hasUnlockedCells ? ' — (قابل للتعديل)' : ''}
              </option>
            ))}
          </select>
        </div>

        <div>
          <label
            htmlFor="header-row-input"
            className="block text-xs font-semibold text-slate-700"
          >
            رقم صف العناوين
          </label>
          <input
            id="header-row-input"
            type="number"
            min={1}
            max={Math.max(1, totalRows)}
            value={mapping.headerRowIndex + 1}
            onChange={(e) => {
              const val = Math.max(1, Math.min(totalRows, Number(e.target.value) || 1));
              const nextHeaderIdx = val - 1;
              onChangeMapping({
                headerRowIndex: nextHeaderIdx,
                startRowIndex: Math.max(mapping.startRowIndex, nextHeaderIdx + 1),
              });
            }}
            className="font-mono-num mt-1.5 h-10 w-full rounded-lg border border-slate-200 bg-white px-3 text-sm text-slate-900 focus:border-emerald-600 focus:outline-none"
          />
        </div>

        <div className="grid grid-cols-2 gap-2">
          <div>
            <label
              htmlFor="start-row-input"
              className="block text-xs font-semibold text-slate-700"
            >
              من الصف
            </label>
            <input
              id="start-row-input"
              type="number"
              min={1}
              max={Math.max(1, totalRows)}
              value={mapping.startRowIndex + 1}
              onChange={(e) => {
                const val = Math.max(1, Math.min(totalRows, Number(e.target.value) || 1));
                onChangeMapping({ startRowIndex: val - 1 });
              }}
              className="font-mono-num mt-1.5 h-10 w-full rounded-lg border border-slate-200 bg-white px-3 text-sm text-slate-900 focus:border-emerald-600 focus:outline-none"
            />
          </div>

          <div>
            <label
              htmlFor="end-row-input"
              className="block text-xs font-semibold text-slate-700"
            >
              إلى الصف
            </label>
            <input
              id="end-row-input"
              type="number"
              min={1}
              max={Math.max(1, totalRows)}
              value={mapping.endRowIndex + 1}
              onChange={(e) => {
                const val = Math.max(1, Math.min(totalRows, Number(e.target.value) || 1));
                onChangeMapping({ endRowIndex: val - 1 });
              }}
              className="font-mono-num mt-1.5 h-10 w-full rounded-lg border border-slate-200 bg-white px-3 text-sm text-slate-900 focus:border-emerald-600 focus:outline-none"
            />
          </div>
        </div>
      </div>

      <div className="mt-4 space-y-2.5 border-t border-slate-100 pt-3.5">
        <label className="flex cursor-pointer items-center gap-2.5 text-sm text-slate-700">
          <input
            type="checkbox"
            checked={mapping.overwriteExisting}
            onChange={(e) => onChangeMapping({ overwriteExisting: e.target.checked })}
            className="h-4 w-4 rounded border-slate-300 text-emerald-700 focus:ring-emerald-600"
          />
          <span>تحديث خلايا التقديرات والإرشادات الممتلئة مسبقاً</span>
        </label>

        {sheetCount > 1 && (
          <label className="flex cursor-pointer items-center gap-2.5 text-sm text-slate-700">
            <input
              type="checkbox"
              checked={applyToAllSheets}
              onChange={(e) => onToggleAllSheets(e.target.checked)}
              className="h-4 w-4 rounded border-slate-300 text-emerald-700 focus:ring-emerald-600"
            />
            <span>تطبيق نفس القواعد على جميع أوراق الملف ({sheetCount} أوراق)</span>
          </label>
        )}

        {sampleEvaluation && (
          <div className="mt-2 rounded-lg border border-emerald-200 bg-emerald-50/60 p-3 text-xs text-slate-800">
            <div className="font-bold text-emerald-900">
              معاينة النتيجة (الصف {sampleEvaluation.rowIndex + 1}):
            </div>
            <div className="mt-1 flex flex-wrap items-center gap-x-3 gap-y-1">
              <span>
                المعدل المحسوب:{' '}
                <strong className="font-mono-num text-amber-800">
                  {sampleEvaluation.calculatedAverage !== null
                    ? sampleEvaluation.calculatedAverage.toFixed(2)
                    : '—'}
                </strong>
              </span>
              <span aria-hidden="true">·</span>
              <span>
                العمود {columnOptions[mapping.appreciationColIndex]?.letter || 'I'} (التقدير):{' '}
                <strong className="text-emerald-800">
                  {String(sampleEvaluation.finalAppreciation || '—')}
                </strong>
              </span>
              <span aria-hidden="true">·</span>
              <span>
                العمود {columnOptions[mapping.guidanceColIndex]?.letter || 'J'} (الإرشاد):{' '}
                <strong className="text-slate-900">
                  {String(sampleEvaluation.finalGuidance || '—')}
                </strong>
              </span>
            </div>
          </div>
        )}
      </div>
    </section>
  );
};
