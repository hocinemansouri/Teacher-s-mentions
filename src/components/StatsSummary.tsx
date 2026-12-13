import React, { useMemo } from 'react';
import { RowEvaluation, SemanticTone } from '../types';
import { TONE_STYLES } from '../utils/ruleEngine';

interface StatsSummaryProps {
  evaluations: RowEvaluation[];
  passThreshold: number;
  onChangePassThreshold: (val: number) => void;
}

export const StatsSummary: React.FC<StatsSummaryProps> = ({
  evaluations,
  passThreshold,
  onChangePassThreshold,
}) => {
  const stats = useMemo(() => {
    const total = evaluations.length;
    const nums = evaluations
      .map((e) => e.calculatedAverage)
      .filter((n): n is number => n !== null);
    const countNum = nums.length;
    const avg = countNum > 0 ? nums.reduce((a, b) => a + b, 0) / countNum : null;
    const max = countNum > 0 ? Math.max(...nums) : null;
    const min = countNum > 0 ? Math.min(...nums) : null;
    const passed = nums.filter((n) => n >= passThreshold).length;
    const passRate = countNum > 0 ? (passed / countNum) * 100 : null;

    const appMap = new Map<
      string,
      { text: string; count: number; tone: SemanticTone }
    >();

    for (const ev of evaluations) {
      const txt = String(ev.finalAppreciation ?? '').trim() || 'بدون تقدير';
      const existing = appMap.get(txt);
      if (existing) {
        existing.count += 1;
      } else {
        appMap.set(txt, { text: txt, count: 1, tone: ev.tone });
      }
    }

    const breakdown = Array.from(appMap.values()).sort((a, b) => b.count - a.count);

    return { total, countNum, avg, max, min, passRate, passed, breakdown };
  }, [evaluations, passThreshold]);

  if (stats.total === 0) return null;

  return (
    <section
      aria-labelledby="stats-heading"
      className="rounded-xl border border-slate-200 bg-white p-5"
    >
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3.5">
        <div>
          <h2 id="stats-heading" className="text-base font-bold text-slate-900">
            ملخص النتائج والإحصائيات
          </h2>
          <p className="mt-0.5 text-xs text-slate-500">
            توزيع التلاميذ ومؤشرات الأداء استناداً إلى المعدل المحسوب
          </p>
        </div>

        <label className="flex items-center gap-2 text-xs font-medium text-slate-600">
          <span>عتبة النجاح:</span>
          <input
            type="number"
            step="0.5"
            value={passThreshold}
            onChange={(e) => onChangePassThreshold(Number(e.target.value) || 0)}
            className="font-mono-num h-8 w-16 rounded-lg border border-slate-200 bg-slate-50 px-2 text-center text-xs font-semibold text-slate-900 focus:border-emerald-600 focus:bg-white focus:outline-none"
          />
        </label>
      </div>

      {/* KPI Row */}
      <div className="mt-4 grid grid-cols-2 gap-3 sm:grid-cols-5">
        <div className="rounded-lg border border-slate-100 bg-slate-50/70 p-3">
          <div className="text-xs text-slate-500">عدد التلاميذ</div>
          <div className="font-mono-num mt-1 text-xl font-bold text-slate-900">
            {stats.total}
          </div>
        </div>
        <div className="rounded-lg border border-slate-100 bg-slate-50/70 p-3">
          <div className="text-xs text-slate-500">معدل القسم</div>
          <div className="font-mono-num mt-1 text-xl font-bold text-slate-900">
            {stats.avg !== null ? stats.avg.toFixed(2) : '—'}
          </div>
        </div>
        <div className="rounded-lg border border-slate-100 bg-slate-50/70 p-3">
          <div className="text-xs text-slate-500">أعلى معدل</div>
          <div className="font-mono-num mt-1 text-xl font-bold text-emerald-700">
            {stats.max !== null ? stats.max.toFixed(2) : '—'}
          </div>
        </div>
        <div className="rounded-lg border border-slate-100 bg-slate-50/70 p-3">
          <div className="text-xs text-slate-500">أدنى معدل</div>
          <div className="font-mono-num mt-1 text-xl font-bold text-rose-700">
            {stats.min !== null ? stats.min.toFixed(2) : '—'}
          </div>
        </div>
        <div className="col-span-2 rounded-lg border border-slate-100 bg-slate-50/70 p-3 sm:col-span-1">
          <div className="text-xs text-slate-500">نسبة النجاح</div>
          <div className="font-mono-num mt-1 text-xl font-bold text-emerald-800">
            {stats.passRate !== null ? `${stats.passRate.toFixed(1)}%` : '—'}
          </div>
        </div>
      </div>

      {/* Distribution Bars */}
      <div className="mt-5 space-y-2.5">
        {stats.breakdown.map((item) => {
          const pct = Math.round((item.count / stats.total) * 100);
          const barClass = TONE_STYLES[item.tone].bar;
          return (
            <div key={item.text} className="space-y-1">
              <div className="flex items-center justify-between gap-2 text-xs">
                <span className="font-semibold text-slate-800">{item.text}</span>
                <span className="font-mono-num text-slate-500">
                  {item.count} تلميذ ({pct}%)
                </span>
              </div>
              <div className="h-2 w-full overflow-hidden rounded-full bg-slate-100">
                <div
                  className={`h-full rounded-full transition-all duration-200 ${barClass}`}
                  style={{ width: `${pct}%` }}
                />
              </div>
            </div>
          );
        })}
      </div>
    </section>
  );
};
