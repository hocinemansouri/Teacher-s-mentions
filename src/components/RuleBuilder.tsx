import React, { useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  BookmarkPlus,
  Plus,
  RotateCcw,
  Trash2,
} from 'lucide-react';
import { ConditionOperator, GradingRule, RulePreset, SemanticTone } from '../types';
import { isPureNumericText, OPERATOR_LABELS, TONE_STYLES } from '../utils/ruleEngine';

interface RuleBuilderProps {
  rules: GradingRule[];
  fallbackAppreciation: string;
  fallbackGuidance: string;
  fallbackTone: SemanticTone;
  presets: RulePreset[];
  onChangeRules: (rules: GradingRule[]) => void;
  onChangeFallback: (appreciation: string, guidance: string, tone: SemanticTone) => void;
  onApplyPreset: (preset: RulePreset) => void;
  onSaveCustomPreset: (name: string) => void;
}

const TONE_OPTIONS: SemanticTone[] = ['emerald', 'sky', 'amber', 'rose', 'slate'];

export const RuleBuilder: React.FC<RuleBuilderProps> = ({
  rules,
  fallbackAppreciation,
  fallbackGuidance,
  fallbackTone,
  presets,
  onChangeRules,
  onChangeFallback,
  onApplyPreset,
  onSaveCustomPreset,
}) => {
  const [showSaveForm, setShowSaveForm] = useState(false);
  const [presetName, setPresetName] = useState('');

  const addRule = () => {
    const newRule: GradingRule = {
      id: `rule-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      operator: 'lt',
      value1: '10',
      value2: '',
      appreciation: 'ناقص',
      guidance: 'عليك بالاجتهاد أكثر',
      tone: 'amber',
    };
    onChangeRules([...rules, newRule]);
  };

  const updateRule = (id: string, patch: Partial<GradingRule>) => {
    onChangeRules(rules.map((r) => (r.id === id ? { ...r, ...patch } : r)));
  };

  const deleteRule = (id: string) => {
    onChangeRules(rules.filter((r) => r.id !== id));
  };

  const moveRule = (index: number, direction: -1 | 1) => {
    const target = index + direction;
    if (target < 0 || target >= rules.length) return;
    const copy = [...rules];
    const [item] = copy.splice(index, 1);
    copy.splice(target, 0, item);
    onChangeRules(copy);
  };

  const handleSavePresetSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = presetName.trim();
    if (!trimmed) return;
    onSaveCustomPreset(trimmed);
    setPresetName('');
    setShowSaveForm(false);
  };

  return (
    <section
      aria-labelledby="rules-heading"
      className="rounded-xl border border-slate-200 bg-white p-5"
    >
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4">
        <div>
          <h2 id="rules-heading" className="text-base font-bold text-slate-900">
            شروط التقديرات والإرشادات
          </h2>
          <p className="mt-0.5 text-xs text-slate-500">
            لكل شرط على المعدل: حدد <strong>التقدير</strong> (العمود I) و<strong>الإرشاد</strong>{' '}
            (العمود J) المخصص لك.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <select
            aria-label="اختيار نموذج محفوظ"
            value=""
            onChange={(e) => {
              const found = presets.find((p) => p.id === e.target.value);
              if (found) onApplyPreset(found);
            }}
            className="h-9 rounded-lg border border-slate-200 bg-slate-50 px-3 text-xs font-medium text-slate-700 transition-colors hover:border-slate-300 focus:border-emerald-600 focus:outline-none"
          >
            <option value="" disabled>
              استيراد نموذج جاهز...
            </option>
            {presets.map((p) => (
              <option key={p.id} value={p.id}>
                {p.name} ({p.scaleLabel})
              </option>
            ))}
          </select>

          <button
            type="button"
            onClick={() => setShowSaveForm((s) => !s)}
            className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
          >
            <BookmarkPlus className="h-3.5 w-3.5 text-emerald-700" aria-hidden="true" />
            <span>حفظ كنموذج</span>
          </button>
        </div>
      </div>

      {showSaveForm && (
        <form
          onSubmit={handleSavePresetSubmit}
          className="mt-3 flex flex-wrap items-center gap-2 rounded-lg border border-emerald-200 bg-emerald-50/60 p-3"
        >
          <input
            type="text"
            value={presetName}
            onChange={(e) => setPresetName(e.target.value)}
            placeholder="اسم النموذج (مثلاً: سلم تقديرات الرياضيات)"
            className="h-9 min-w-[200px] flex-1 rounded-lg border border-slate-200 bg-white px-3 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-600 focus:outline-none"
          />
          <button
            type="submit"
            className="h-9 rounded-lg bg-emerald-700 px-4 text-xs font-semibold text-white transition-colors hover:bg-emerald-800 whitespace-nowrap shrink-0"
          >
            حفظ النموذج
          </button>
          <button
            type="button"
            onClick={() => setShowSaveForm(false)}
            className="h-9 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-600 hover:bg-slate-50 whitespace-nowrap shrink-0"
          >
            إلغاء
          </button>
        </form>
      )}

      <div className="mt-4 space-y-2.5">
        {rules.length === 0 ? (
          <div className="rounded-lg border border-dashed border-slate-200 bg-slate-50/70 py-6 text-center text-sm text-slate-500">
            لا توجد شروط حالياً. أضف أول شرط لتحديد التقديرات والإرشادات تلقائياً.
          </div>
        ) : (
          rules.map((rule, index) => {
            const isEmptyOp = rule.operator === 'empty';
            const isBetweenOp = rule.operator === 'between';

            return (
              <div
                key={rule.id}
                className="flex flex-col gap-2.5 rounded-lg border border-slate-200 bg-slate-50/50 p-3 transition-colors hover:border-slate-300"
              >
                <div className="flex flex-wrap items-center gap-2">
                  <span className="min-w-[50px] text-xs font-bold text-emerald-800">
                    {index === 0 ? 'إذا' : 'وإلا إذا'}
                  </span>

                  <select
                    aria-label={`نوع الشرط رقم ${index + 1}`}
                    value={rule.operator}
                    onChange={(e) =>
                      updateRule(rule.id, { operator: e.target.value as ConditionOperator })
                    }
                    className="h-9 rounded-lg border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-800 focus:border-emerald-600 focus:outline-none"
                  >
                    {(Object.keys(OPERATOR_LABELS) as ConditionOperator[]).map((op) => (
                      <option key={op} value={op}>
                        {OPERATOR_LABELS[op]}
                      </option>
                    ))}
                  </select>

                  {!isEmptyOp && (
                    <div className="flex items-center gap-1.5">
                      <input
                        type="text"
                        dir="ltr"
                        aria-label="القيمة"
                        value={rule.value1}
                        onChange={(e) => updateRule(rule.id, { value1: e.target.value })}
                        placeholder={isBetweenOp ? 'من' : 'القيمة'}
                        className="font-mono-num h-9 w-20 rounded-lg border border-slate-200 bg-white px-2.5 text-center text-sm font-medium text-slate-900 focus:border-emerald-600 focus:outline-none"
                      />
                      {isBetweenOp && (
                        <>
                          <span className="text-xs text-slate-500">إلى</span>
                          <input
                            type="text"
                            dir="ltr"
                            aria-label="القيمة الثانية"
                            value={rule.value2}
                            onChange={(e) => updateRule(rule.id, { value2: e.target.value })}
                            placeholder="إلى"
                            className="font-mono-num h-9 w-20 rounded-lg border border-slate-200 bg-white px-2.5 text-center text-sm font-medium text-slate-900 focus:border-emerald-600 focus:outline-none"
                          />
                        </>
                      )}
                    </div>
                  )}

                  <div className="mr-auto flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() => moveRule(index, -1)}
                      disabled={index === 0}
                      title="تحريك للأعلى"
                      aria-label="تحريك للأعلى"
                      className="flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 hover:bg-slate-100 disabled:opacity-35"
                    >
                      <ArrowUp className="h-3.5 w-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => moveRule(index, 1)}
                      disabled={index === rules.length - 1}
                      title="تحريك للأسفل"
                      aria-label="تحريك للأسفل"
                      className="flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 hover:bg-slate-100 disabled:opacity-35"
                    >
                      <ArrowDown className="h-3.5 w-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => deleteRule(rule.id)}
                      title="حذف الشرط"
                      aria-label="حذف الشرط"
                      className="flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 bg-white text-rose-600 hover:bg-rose-50"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>

                {/* Dual output fields: Appreciation (I) + Guidance (J) */}
                <div className="grid grid-cols-1 gap-2 sm:grid-cols-12">
                  <div className="sm:col-span-4">
                    <label className="mb-1 block text-[11px] font-semibold text-slate-600">
                      التقدير النصي (العمود I)
                    </label>
                    <input
                      type="text"
                      value={rule.appreciation}
                      onChange={(e) => updateRule(rule.id, { appreciation: e.target.value })}
                      placeholder="ممتاز، جيد جداً، جيد، حسن، متوسط..."
                      className={`h-9 w-full rounded-lg border bg-white px-2.5 text-xs font-semibold text-slate-900 placeholder:text-slate-400 focus:outline-none ${
                        isPureNumericText(rule.appreciation)
                          ? 'border-amber-500 focus:border-amber-600'
                          : 'border-slate-200 focus:border-emerald-600'
                      }`}
                    />
                    {isPureNumericText(rule.appreciation) && (
                      <p className="mt-1 text-[10px] font-medium text-amber-700">
                        العمود I مخصص للتقديرات النصية (ممتاز، جيد...) وليس للأرقام
                      </p>
                    )}
                  </div>

                  <div className="sm:col-span-6">
                    <label className="mb-1 block text-[11px] font-semibold text-slate-600">
                      الإرشاد (العمود J)
                    </label>
                    <input
                      type="text"
                      value={rule.guidance}
                      onChange={(e) => updateRule(rule.id, { guidance: e.target.value })}
                      placeholder="واصل أحسنت، عليك بالاجتهاد أكثر..."
                      className="h-9 w-full rounded-lg border border-slate-200 bg-white px-2.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-emerald-600 focus:outline-none"
                    />
                  </div>

                  <div className="sm:col-span-2">
                    <span className="mb-1 block text-[11px] font-semibold text-slate-600">
                      اللون
                    </span>
                    <div className="flex h-9 items-center justify-center gap-1 rounded-lg border border-slate-200 bg-white px-1.5">
                      {TONE_OPTIONS.map((t) => (
                        <button
                          key={t}
                          type="button"
                          onClick={() => updateRule(rule.id, { tone: t })}
                          title={TONE_STYLES[t].label}
                          aria-label={`تصنيف ${TONE_STYLES[t].label}`}
                          className={`flex h-5 w-5 items-center justify-center rounded-full transition-transform ${
                            rule.tone === t
                              ? 'ring-2 ring-slate-900 ring-offset-1'
                              : 'opacity-50 hover:opacity-100'
                          }`}
                        >
                          <span className={`h-3 w-3 rounded-full ${TONE_STYLES[t].dot}`} />
                        </button>
                      ))}
                    </div>
                  </div>
                </div>
              </div>
            );
          })
        )}

        {/* Fallback Else Row */}
        <div className="rounded-lg border border-slate-200 bg-slate-50 p-3">
          <div className="mb-2 text-xs font-bold text-slate-700">
            وإلا (عند عدم تحقق أي شرط من الأعلى)
          </div>
          <div className="grid grid-cols-1 gap-2 sm:grid-cols-12">
            <div className="sm:col-span-4">
              <input
                type="text"
                aria-label="التقدير الافتراضي"
                value={fallbackAppreciation}
                onChange={(e) =>
                  onChangeFallback(e.target.value, fallbackGuidance, fallbackTone)
                }
                placeholder="التقدير (مثلاً: ممتاز)"
                className={`h-9 w-full rounded-lg border bg-white px-2.5 text-xs font-semibold text-slate-900 placeholder:text-slate-400 focus:outline-none ${
                  isPureNumericText(fallbackAppreciation)
                    ? 'border-amber-500 focus:border-amber-600'
                    : 'border-slate-200 focus:border-emerald-600'
                }`}
              />
              {isPureNumericText(fallbackAppreciation) && (
                <p className="mt-1 text-[10px] font-medium text-amber-700">
                  أدخل تقديراً نصياً (مثل: ممتاز) وليس رقماً
                </p>
              )}
            </div>
            <div className="sm:col-span-6">
              <input
                type="text"
                aria-label="الإرشاد الافتراضي"
                value={fallbackGuidance}
                onChange={(e) =>
                  onChangeFallback(fallbackAppreciation, e.target.value, fallbackTone)
                }
                placeholder="الإرشاد (مثلاً: عمل ممتاز، أحسنت)"
                className="h-9 w-full rounded-lg border border-slate-200 bg-white px-2.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-emerald-600 focus:outline-none"
              />
            </div>
            <div className="sm:col-span-2">
              <div className="flex h-9 items-center justify-center gap-1 rounded-lg border border-slate-200 bg-white px-1.5">
                {TONE_OPTIONS.map((t) => (
                  <button
                    key={t}
                    type="button"
                    onClick={() =>
                      onChangeFallback(fallbackAppreciation, fallbackGuidance, t)
                    }
                    title={TONE_STYLES[t].label}
                    aria-label={`تصنيف ${TONE_STYLES[t].label}`}
                    className={`flex h-5 w-5 items-center justify-center rounded-full transition-transform ${
                      fallbackTone === t
                        ? 'ring-2 ring-slate-900 ring-offset-1'
                        : 'opacity-50 hover:opacity-100'
                    }`}
                  >
                    <span className={`h-3 w-3 rounded-full ${TONE_STYLES[t].dot}`} />
                  </button>
                ))}
              </div>
            </div>
          </div>
        </div>
      </div>

      <div className="mt-4 flex flex-wrap items-center justify-between gap-2 pt-1">
        <button
          type="button"
          onClick={addRule}
          className="inline-flex h-10 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-sm font-semibold text-white transition-colors hover:bg-emerald-800 whitespace-nowrap shrink-0"
        >
          <Plus className="h-4 w-4" aria-hidden="true" />
          <span>إضافة شرط جديد</span>
        </button>

        <button
          type="button"
          onClick={() => onApplyPreset(presets[0])}
          className="inline-flex h-10 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
        >
          <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
          <span>استعادة النموذج الأساسي</span>
        </button>
      </div>
    </section>
  );
};
