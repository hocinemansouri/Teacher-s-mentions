import React from 'react';
import { Lock } from 'lucide-react';
import { ColumnOption, SheetMapping } from '../types';
import { columnIndexToLetter } from '../utils/excelService';

interface ColumnMapperProps {
  totalRows: number;
  maxCols: number;
  columnOptions: ColumnOption[];
  mapping: SheetMapping;
  sheetCount: number;
  isProtected: boolean;
  applyToAllSheets: boolean;
  onChangeMapping: (patch: Partial<SheetMapping>) => void;
  onToggleAllSheets: (value: boolean) => void;
}

export const ColumnMapper: React.FC<ColumnMapperProps> = ({
  totalRows,
  maxCols,
  columnOptions,
  mapping,
  sheetCount,
  isProtected,
  applyToAllSheets,
  onChangeMapping,
  onToggleAllSheets,
}) => {
  const newColLetter = columnIndexToLetter(maxCols);

  return (
    <section
      aria-labelledby="mapping-heading"
      className="rounded-xl border border-slate-200 bg-white p-5"
    >
      <div className="border-b border-slate-100 pb-3.5">
        <div className="flex items-center justify-between gap-2">
          <h2 id="mapping-heading" className="text-base font-bold text-slate-900">
            تحديد الأعمدة والصفوف
          </h2>
          {isProtected && (
            <span className="inline-flex items-center gap-1 text-xs font-semibold text-amber-700">
              <Lock className="h-3.5 w-3.5" aria-hidden="true" />
              <span>ورقة محمية</span>
            </span>
          )}
        </div>
        <p className="mt-0.5 text-xs text-slate-500">
          {isProtected
            ? 'يحتفظ التطبيق ببنية الملف المحمي وأقفاله، ويعدّل فقط الخلايا المسموح بها (النقاط والملاحظات).'
            : 'اختر عمود النقطة أو المعدل الذي يُقرأ منه، والعمود الذي تُكتب فيه الملاحظة مع الحفاظ على تنسيق الملف الأصلي.'}
        </p>
      </div>

      <div className="mt-4 grid grid-cols-1 gap-3.5 sm:grid-cols-2">
        <div>
          <label
            htmlFor="source-col-select"
            className="block text-xs font-semibold text-slate-700"
          >
            العمود المصدري (المعدل / النقطة)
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

        <div>
          <label
            htmlFor="target-col-select"
            className="block text-xs font-semibold text-slate-700"
          >
            العمود الهدف (ملاحظة الأستاذ)
          </label>
          <select
            id="target-col-select"
            value={mapping.targetColIndex}
            onChange={(e) => onChangeMapping({ targetColIndex: Number(e.target.value) })}
            className="mt-1.5 h-10 w-full rounded-lg border border-slate-200 bg-slate-50 px-3 text-sm font-medium text-slate-900 focus:border-emerald-600 focus:bg-white focus:outline-none"
          >
            {columnOptions.map((col) => (
              <option key={col.index} value={col.index}>
                {col.label}
                {col.hasUnlockedCells ? ' — (قابل للتعديل)' : ''}
              </option>
            ))}
            {!isProtected && (
              <option value={maxCols}>+ إنشاء عمود جديد ({newColLetter})</option>
            )}
          </select>
        </div>

        {!isProtected && mapping.targetColIndex >= maxCols && (
          <div className="sm:col-span-2">
            <label
              htmlFor="new-col-header"
              className="block text-xs font-semibold text-slate-700"
            >
              عنوان العمود الجديد
            </label>
            <input
              id="new-col-header"
              type="text"
              value={mapping.newTargetHeader}
              onChange={(e) => onChangeMapping({ newTargetHeader: e.target.value })}
              placeholder="ملاحظة الأستاذ"
              className="mt-1.5 h-10 w-full rounded-lg border border-slate-200 bg-white px-3 text-sm text-slate-900 focus:border-emerald-600 focus:outline-none"
            />
          </div>
        )}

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
          <span>تحديث الخلايا المسموح بها التي تحتوي مسبقاً على ملاحظة</span>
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
      </div>
    </section>
  );
};
