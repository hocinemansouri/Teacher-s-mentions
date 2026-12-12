import {
  CellValue,
  ConditionOperator,
  GradingRule,
  RulePreset,
  SemanticTone,
} from '../types';

export const OPERATOR_LABELS: Record<ConditionOperator, string> = {
  lt: 'أصغر من (<)',
  lte: 'أصغر من أو يساوي (≤)',
  gt: 'أكبر من (>)',
  gte: 'أكبر من أو يساوي (≥)',
  between: 'محصور بين',
  eq: 'يساوي (=)',
  neq: 'لا يساوي (≠)',
  empty: 'خلية فارغة',
};

export const TONE_STYLES: Record<
  SemanticTone,
  { badge: string; dot: string; label: string; bar: string }
> = {
  emerald: {
    badge: 'bg-emerald-50 text-emerald-800 border-emerald-200',
    dot: 'bg-emerald-600',
    label: 'ممتاز / متفوق',
    bar: 'bg-emerald-600',
  },
  sky: {
    badge: 'bg-sky-50 text-sky-800 border-sky-200',
    dot: 'bg-sky-600',
    label: 'جيد / حسن',
    bar: 'bg-sky-600',
  },
  amber: {
    badge: 'bg-amber-50 text-amber-800 border-amber-200',
    dot: 'bg-amber-500',
    label: 'يحتاج لمجهود',
    bar: 'bg-amber-500',
  },
  rose: {
    badge: 'bg-rose-50 text-rose-800 border-rose-200',
    dot: 'bg-rose-600',
    label: 'ضعيف / متعثر',
    bar: 'bg-rose-600',
  },
  slate: {
    badge: 'bg-slate-100 text-slate-700 border-slate-200',
    dot: 'bg-slate-500',
    label: 'محايد',
    bar: 'bg-slate-500',
  },
};

export const BUILTIN_PRESETS: RulePreset[] = [
  {
    id: 'preset-20-standard',
    name: 'سلم التنقيط على 20 (الأساسي)',
    description: 'توزيع متوازن للملاحظات من أقل من 8 إلى 20',
    scaleLabel: '0 — 20',
    fallbackRemark: 'ممتاز، نتائج مشرفة',
    fallbackTone: 'emerald',
    rules: [
      {
        id: 'r1',
        operator: 'empty',
        value1: '',
        value2: '',
        remark: 'غائب / نقطة غير مسجلة',
        tone: 'slate',
      },
      {
        id: 'r2',
        operator: 'lt',
        value1: '8',
        value2: '',
        remark: 'ضعيف، يحتاج إلى مراجعة ومتابعة',
        tone: 'rose',
      },
      {
        id: 'r3',
        operator: 'lt',
        value1: '10',
        value2: '',
        remark: 'ابذل مجهوداً أكبر',
        tone: 'amber',
      },
      {
        id: 'r4',
        operator: 'lt',
        value1: '12',
        value2: '',
        remark: 'حسن، واصل الاجتهاد',
        tone: 'sky',
      },
      {
        id: 'r5',
        operator: 'lt',
        value1: '14',
        value2: '',
        remark: 'قريب من الجيد',
        tone: 'sky',
      },
      {
        id: 'r6',
        operator: 'lt',
        value1: '16',
        value2: '',
        remark: 'جيد جداً، عمل منتظم',
        tone: 'emerald',
      },
    ],
  },
  {
    id: 'preset-20-short',
    name: 'سلم 20 (ملاحظات مختصرة)',
    description: 'تقديرات موجزة ومباشرة لكشوف النقاط الرسمية',
    scaleLabel: '0 — 20',
    fallbackRemark: 'ممتاز',
    fallbackTone: 'emerald',
    rules: [
      {
        id: 's1',
        operator: 'lt',
        value1: '8',
        value2: '',
        remark: 'ضعيف',
        tone: 'rose',
      },
      {
        id: 's2',
        operator: 'lt',
        value1: '10',
        value2: '',
        remark: 'عمل ناقص',
        tone: 'amber',
      },
      {
        id: 's3',
        operator: 'lt',
        value1: '12',
        value2: '',
        remark: 'مقبول',
        tone: 'sky',
      },
      {
        id: 's4',
        operator: 'lt',
        value1: '14',
        value2: '',
        remark: 'جيد',
        tone: 'sky',
      },
      {
        id: 's5',
        operator: 'lt',
        value1: '16',
        value2: '',
        remark: 'جيد جداً',
        tone: 'emerald',
      },
    ],
  },
  {
    id: 'preset-10-primary',
    name: 'سلم التنقيط على 10 (الابتدائي)',
    description: 'مناسب لتلاميذ التعليم الابتدائي وتقييمات المعدل من 10',
    scaleLabel: '0 — 10',
    fallbackRemark: 'ممتاز، أحسنت يا بطل',
    fallbackTone: 'emerald',
    rules: [
      {
        id: 'p1',
        operator: 'lt',
        value1: '4',
        value2: '',
        remark: 'ضعيف، يحتاج إلى دعم ومرافقة',
        tone: 'rose',
      },
      {
        id: 'p2',
        operator: 'lt',
        value1: '5',
        value2: '',
        remark: 'نتائج غير كافية، ابذل مجهوداً أكبر',
        tone: 'amber',
      },
      {
        id: 'p3',
        operator: 'lt',
        value1: '7',
        value2: '',
        remark: 'حسن، في تحسن مستمر',
        tone: 'sky',
      },
      {
        id: 'p4',
        operator: 'lt',
        value1: '8.5',
        value2: '',
        remark: 'جيد جداً، واصل التألق',
        tone: 'emerald',
      },
    ],
  },
  {
    id: 'preset-100-percent',
    name: 'النسبة المئوية (من 100)',
    description: 'لتقييم الاختبارات والدرجات من 100 نقطة',
    scaleLabel: '0 — 100',
    fallbackRemark: 'ممتاز',
    fallbackTone: 'emerald',
    rules: [
      {
        id: 'c1',
        operator: 'lt',
        value1: '50',
        value2: '',
        remark: 'دون المستوى المطلوب',
        tone: 'rose',
      },
      {
        id: 'c2',
        operator: 'lt',
        value1: '65',
        value2: '',
        remark: 'مقبول، يمكنك تحقيق الأفضل',
        tone: 'amber',
      },
      {
        id: 'c3',
        operator: 'lt',
        value1: '75',
        value2: '',
        remark: 'جيد',
        tone: 'sky',
      },
      {
        id: 'c4',
        operator: 'lt',
        value1: '85',
        value2: '',
        remark: 'جيد جداً',
        tone: 'emerald',
      },
    ],
  },
];

/**
 * Normalizes Eastern Arabic numerals (٠-٩) and Arabic decimal comma (، or ,)
 * into a standard JavaScript number if parseable.
 */
export function parseNumericCell(raw: CellValue): number | null {
  if (raw === null || raw === undefined || typeof raw === 'boolean') return null;
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : null;
  }
  const str = String(raw)
    .trim()
    .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
    .replace(/[۰-۹]/g, (d) => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)))
    .replace(/[،,]/g, '.')
    .replace(/%$/, '')
    .trim();
  if (!str) return null;
  const num = Number(str);
  return Number.isFinite(num) ? num : null;
}

export function isCellEmpty(raw: CellValue): boolean {
  if (raw === null || raw === undefined) return true;
  if (typeof raw === 'string' && raw.trim() === '') return true;
  return false;
}

export function evaluateRules(
  rawValue: CellValue,
  rules: GradingRule[],
  fallbackRemark: string,
  fallbackTone: SemanticTone
): { remark: string | null; tone: SemanticTone; ruleId: string | null } {
  const empty = isCellEmpty(rawValue);
  const numericVal = parseNumericCell(rawValue);
  const textVal = empty ? '' : String(rawValue).trim();

  for (const rule of rules) {
    if (rule.operator === 'empty') {
      if (empty) {
        return { remark: rule.remark, tone: rule.tone, ruleId: rule.id };
      }
      continue;
    }

    if (empty) {
      continue;
    }

    if (rule.operator === 'eq') {
      const targetNum = parseNumericCell(rule.value1);
      if (numericVal !== null && targetNum !== null) {
        if (numericVal === targetNum) {
          return { remark: rule.remark, tone: rule.tone, ruleId: rule.id };
        }
      } else if (textVal.toLowerCase() === rule.value1.trim().toLowerCase()) {
        return { remark: rule.remark, tone: rule.tone, ruleId: rule.id };
      }
      continue;
    }

    if (rule.operator === 'neq') {
      const targetNum = parseNumericCell(rule.value1);
      if (numericVal !== null && targetNum !== null) {
        if (numericVal !== targetNum) {
          return { remark: rule.remark, tone: rule.tone, ruleId: rule.id };
        }
      } else if (textVal.toLowerCase() !== rule.value1.trim().toLowerCase()) {
        return { remark: rule.remark, tone: rule.tone, ruleId: rule.id };
      }
      continue;
    }

    // Numeric comparison operators
    if (numericVal === null) continue;
    const v1 = parseNumericCell(rule.value1);
    if (v1 === null) continue;

    switch (rule.operator) {
      case 'lt':
        if (numericVal < v1) {
          return { remark: rule.remark, tone: rule.tone, ruleId: rule.id };
        }
        break;
      case 'lte':
        if (numericVal <= v1) {
          return { remark: rule.remark, tone: rule.tone, ruleId: rule.id };
        }
        break;
      case 'gt':
        if (numericVal > v1) {
          return { remark: rule.remark, tone: rule.tone, ruleId: rule.id };
        }
        break;
      case 'gte':
        if (numericVal >= v1) {
          return { remark: rule.remark, tone: rule.tone, ruleId: rule.id };
        }
        break;
      case 'between': {
        const v2 = parseNumericCell(rule.value2);
        if (v2 !== null) {
          const min = Math.min(v1, v2);
          const max = Math.max(v1, v2);
          if (numericVal >= min && numericVal <= max) {
            return { remark: rule.remark, tone: rule.tone, ruleId: rule.id };
          }
        }
        break;
      }
    }
  }

  if (fallbackRemark.trim() !== '' && !empty) {
    return { remark: fallbackRemark, tone: fallbackTone, ruleId: 'fallback' };
  }

  return { remark: null, tone: 'slate', ruleId: null };
}

const CUSTOM_PRESETS_KEY = 'ostad_remarks_custom_presets_v1';
const ACTIVE_CONFIG_KEY = 'ostad_remarks_active_rules_v1';

export function loadCustomPresets(): RulePreset[] {
  try {
    const raw = localStorage.getItem(CUSTOM_PRESETS_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function saveCustomPresets(presets: RulePreset[]): void {
  try {
    localStorage.setItem(CUSTOM_PRESETS_KEY, JSON.stringify(presets));
  } catch {
    // Ignore storage quota errors
  }
}

export function loadSavedActiveRules(): {
  rules: GradingRule[];
  fallbackRemark: string;
  fallbackTone: SemanticTone;
} | null {
  try {
    const raw = localStorage.getItem(ACTIVE_CONFIG_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed?.rules)) {
      return parsed;
    }
    return null;
  } catch {
    return null;
  }
}

export function saveActiveRules(data: {
  rules: GradingRule[];
  fallbackRemark: string;
  fallbackTone: SemanticTone;
}): void {
  try {
    localStorage.setItem(ACTIVE_CONFIG_KEY, JSON.stringify(data));
  } catch {
    // Ignore storage quota errors
  }
}
