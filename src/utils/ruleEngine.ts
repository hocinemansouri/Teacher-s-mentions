import {
  AverageFormulaConfig,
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
  empty: 'خلية فارغة / ناقصة',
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
    label: 'متوسط / تنبيه',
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
    name: 'النموذج الأساسي (سلم 20 — تقديرات وإرشادات)',
    description: 'حساب المعدل وتوزيع التقديرات (العمود I) والإرشادات التربوية (العمود J)',
    scaleLabel: '0 — 20',
    fallbackAppreciation: 'ممتاز',
    fallbackGuidance: 'عمل ممتاز، أحسنت وواصل هذا التألق',
    fallbackTone: 'emerald',
    rules: [
      {
        id: 'r1',
        operator: 'empty',
        value1: '',
        value2: '',
        appreciation: 'غائب',
        guidance: 'نقاط غير مكتملة، يرجى التحقق من الغياب',
        tone: 'slate',
      },
      {
        id: 'r2',
        operator: 'lt',
        value1: '8',
        value2: '',
        appreciation: 'ضعيف',
        guidance: 'نتائج دون المطلوب، عليك بالمراجعة الجادة والتركيز أكثر',
        tone: 'rose',
      },
      {
        id: 'r3',
        operator: 'lt',
        value1: '10',
        value2: '',
        appreciation: 'ناقص',
        guidance: 'عليك بالاجتهاد أكثر وبذل مجهود إضافي',
        tone: 'amber',
      },
      {
        id: 'r4',
        operator: 'lt',
        value1: '12',
        value2: '',
        appreciation: 'متوسط',
        guidance: 'نتائج متوسطة، بإمكانك تحقيق الأفضل بالمثابرة',
        tone: 'sky',
      },
      {
        id: 'r5',
        operator: 'lt',
        value1: '14',
        value2: '',
        appreciation: 'حسن',
        guidance: 'عمل حسن، واصل الاجتهاد على نفس الوتيرة',
        tone: 'sky',
      },
      {
        id: 'r6',
        operator: 'lt',
        value1: '16',
        value2: '',
        appreciation: 'جيد',
        guidance: 'نتائج جيدة، أحسنت وواصل العمل',
        tone: 'emerald',
      },
      {
        id: 'r7',
        operator: 'lt',
        value1: '18',
        value2: '',
        appreciation: 'جيد جداً',
        guidance: 'أحسنت، نتائج جيدة جداً ومشرفة',
        tone: 'emerald',
      },
    ],
  },
  {
    id: 'preset-20-concise',
    name: 'سلم 20 (تقديرات وإرشادات مختصرة)',
    description: 'عبارات موجزة ومباشرة لكشوف النقاط الرسمية',
    scaleLabel: '0 — 20',
    fallbackAppreciation: 'ممتاز',
    fallbackGuidance: 'أحسنت، واصل التميز',
    fallbackTone: 'emerald',
    rules: [
      {
        id: 's1',
        operator: 'empty',
        value1: '',
        value2: '',
        appreciation: 'غير مقيم',
        guidance: 'نقطة ناقصة',
        tone: 'slate',
      },
      {
        id: 's2',
        operator: 'lt',
        value1: '8',
        value2: '',
        appreciation: 'ضعيف',
        guidance: 'تحتاج إلى متابعة ومراجعة',
        tone: 'rose',
      },
      {
        id: 's3',
        operator: 'lt',
        value1: '10',
        value2: '',
        appreciation: 'متوسط',
        guidance: 'عليك بالاجتهاد أكثر',
        tone: 'amber',
      },
      {
        id: 's4',
        operator: 'lt',
        value1: '12',
        value2: '',
        appreciation: 'حسن',
        guidance: 'واصل العمل',
        tone: 'sky',
      },
      {
        id: 's5',
        operator: 'lt',
        value1: '15',
        value2: '',
        appreciation: 'جيد',
        guidance: 'عمل جيد، أحسنت',
        tone: 'emerald',
      },
    ],
  },
  {
    id: 'preset-10-primary',
    name: 'سلم التنقيط على 10 (الابتدائي)',
    description: 'تقديرات وإرشادات تشجيعية لتلاميذ التعليم الابتدائي',
    scaleLabel: '0 — 10',
    fallbackAppreciation: 'ممتاز',
    fallbackGuidance: 'عمل رائع، أحسنت يا بطل وواصل التفوق',
    fallbackTone: 'emerald',
    rules: [
      {
        id: 'p1',
        operator: 'empty',
        value1: '',
        value2: '',
        appreciation: 'غائب',
        guidance: 'لم يجرِ التقييم',
        tone: 'slate',
      },
      {
        id: 'p2',
        operator: 'lt',
        value1: '4',
        value2: '',
        appreciation: 'ضعيف',
        guidance: 'تحتاج إلى دعم ومراجعة الدروس بانتظام',
        tone: 'rose',
      },
      {
        id: 'p3',
        operator: 'lt',
        value1: '5',
        value2: '',
        appreciation: 'ناقص',
        guidance: 'عليك بالاجتهاد أكثر، أنت قادر على الأفضل',
        tone: 'amber',
      },
      {
        id: 'p4',
        operator: 'lt',
        value1: '7',
        value2: '',
        appreciation: 'حسن',
        guidance: 'عمل حسن، واصل الانتباه في القسم',
        tone: 'sky',
      },
      {
        id: 'p5',
        operator: 'lt',
        value1: '8.5',
        value2: '',
        appreciation: 'جيد',
        guidance: 'نتائج جيدة جداً، بارك الله فيك',
        tone: 'emerald',
      },
    ],
  },
  {
    id: 'preset-20-english',
    name: 'سلم 20 بالإنجليزية (Excellent / Very Good / Good)',
    description: 'تقديرات نصية باللغة الإنجليزية مع إرشادات مناسبة',
    scaleLabel: '0 — 20',
    fallbackAppreciation: 'Excellent',
    fallbackGuidance: 'Outstanding work, keep it up!',
    fallbackTone: 'emerald',
    rules: [
      {
        id: 'e1',
        operator: 'empty',
        value1: '',
        value2: '',
        appreciation: 'Absent',
        guidance: 'Missing grades',
        tone: 'slate',
      },
      {
        id: 'e2',
        operator: 'lt',
        value1: '8',
        value2: '',
        appreciation: 'Weak',
        guidance: 'Needs serious revision and follow-up',
        tone: 'rose',
      },
      {
        id: 'e3',
        operator: 'lt',
        value1: '10',
        value2: '',
        appreciation: 'Insufficient',
        guidance: 'Make more effort to improve',
        tone: 'amber',
      },
      {
        id: 'e4',
        operator: 'lt',
        value1: '12',
        value2: '',
        appreciation: 'Average',
        guidance: 'Acceptable work, you can do better',
        tone: 'sky',
      },
      {
        id: 'e5',
        operator: 'lt',
        value1: '14',
        value2: '',
        appreciation: 'Fairly Good',
        guidance: 'Good progress, keep working',
        tone: 'sky',
      },
      {
        id: 'e6',
        operator: 'lt',
        value1: '16',
        value2: '',
        appreciation: 'Good',
        guidance: 'Good results, well done',
        tone: 'emerald',
      },
      {
        id: 'e7',
        operator: 'lt',
        value1: '18',
        value2: '',
        appreciation: 'Very Good',
        guidance: 'Very good performance, keep going',
        tone: 'emerald',
      },
    ],
  },
  {
    id: 'preset-20-french',
    name: 'سلم 20 بالفرنسية (Très bien / Bien / Passable)',
    description: 'تقديرات نصية باللغة الفرنسية (Mention) مع إرشادات تربوية',
    scaleLabel: '0 — 20',
    fallbackAppreciation: 'Excellent',
    fallbackGuidance: 'Excellent travail, continue ainsi',
    fallbackTone: 'emerald',
    rules: [
      {
        id: 'f1',
        operator: 'empty',
        value1: '',
        value2: '',
        appreciation: 'Absent',
        guidance: 'Notes manquantes',
        tone: 'slate',
      },
      {
        id: 'f2',
        operator: 'lt',
        value1: '8',
        value2: '',
        appreciation: 'Faible',
        guidance: 'Résultats faibles, redoublez d’efforts',
        tone: 'rose',
      },
      {
        id: 'f3',
        operator: 'lt',
        value1: '10',
        value2: '',
        appreciation: 'Insuffisant',
        guidance: 'Doit travailler davantage',
        tone: 'amber',
      },
      {
        id: 'f4',
        operator: 'lt',
        value1: '12',
        value2: '',
        appreciation: 'Passable',
        guidance: 'Travail moyen, peut mieux faire',
        tone: 'sky',
      },
      {
        id: 'f5',
        operator: 'lt',
        value1: '14',
        value2: '',
        appreciation: 'Assez bien',
        guidance: 'Résultats satisfaisants, continuez',
        tone: 'sky',
      },
      {
        id: 'f6',
        operator: 'lt',
        value1: '16',
        value2: '',
        appreciation: 'Bien',
        guidance: 'Bon travail, félicitations',
        tone: 'emerald',
      },
      {
        id: 'f7',
        operator: 'lt',
        value1: '18',
        value2: '',
        appreciation: 'Très bien',
        guidance: 'Très bons résultats, continuez ainsi',
        tone: 'emerald',
      },
    ],
  },
];

export function parseNumericCell(raw: CellValue): number | null {
  if (raw === null || raw === undefined || typeof raw === 'boolean') return null;
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : null;
  }
  const str = String(raw)
    .trim()
    .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
    .replace(/[۰-۹]/g, (d) => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)))
    .replace(/[،,٫]/g, '.')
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

export function isPureNumericText(raw: CellValue): boolean {
  if (isCellEmpty(raw)) return false;
  return parseNumericCell(raw) !== null;
}

/**
 * Computes student's average from row cells: (E*1 + G*1 + H*2) / 4
 */
export function computeRowFormulaAverage(
  row: CellValue[],
  formula: AverageFormulaConfig
): number | null {
  const raw1 = row[formula.col1Index];
  const raw2 = row[formula.col2Index];
  const raw3 = row[formula.col3Index];

  const n1 = parseNumericCell(raw1);
  const n2 = parseNumericCell(raw2);
  const n3 = parseNumericCell(raw3);

  // If all three cells are empty/non-numeric, return null
  if (n1 === null && n2 === null && n3 === null) {
    return null;
  }

  if (!formula.treatEmptyAsZero) {
    if (n1 === null || n2 === null || n3 === null) {
      return null;
    }
  }

  const v1 = n1 ?? 0;
  const v2 = n2 ?? 0;
  const v3 = n3 ?? 0;
  const div = formula.divisor > 0 ? formula.divisor : 4;

  const avg = (v1 * formula.weight1 + v2 * formula.weight2 + v3 * formula.weight3) / div;
  return Math.round(avg * 100) / 100;
}

export function evaluateRules(
  rawValue: CellValue,
  rules: GradingRule[],
  fallbackAppreciation: string,
  fallbackGuidance: string,
  fallbackTone: SemanticTone
): {
  appreciation: string | null;
  guidance: string | null;
  tone: SemanticTone;
  ruleId: string | null;
} {
  const empty = isCellEmpty(rawValue);
  const numericVal = parseNumericCell(rawValue);
  const textVal = empty ? '' : String(rawValue).trim();

  for (const rule of rules) {
    if (rule.operator === 'empty') {
      if (empty) {
        return {
          appreciation: rule.appreciation,
          guidance: rule.guidance,
          tone: rule.tone,
          ruleId: rule.id,
        };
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
          return {
            appreciation: rule.appreciation,
            guidance: rule.guidance,
            tone: rule.tone,
            ruleId: rule.id,
          };
        }
      } else if (textVal.toLowerCase() === rule.value1.trim().toLowerCase()) {
        return {
          appreciation: rule.appreciation,
          guidance: rule.guidance,
          tone: rule.tone,
          ruleId: rule.id,
        };
      }
      continue;
    }

    if (rule.operator === 'neq') {
      const targetNum = parseNumericCell(rule.value1);
      if (numericVal !== null && targetNum !== null) {
        if (numericVal !== targetNum) {
          return {
            appreciation: rule.appreciation,
            guidance: rule.guidance,
            tone: rule.tone,
            ruleId: rule.id,
          };
        }
      } else if (textVal.toLowerCase() !== rule.value1.trim().toLowerCase()) {
        return {
          appreciation: rule.appreciation,
          guidance: rule.guidance,
          tone: rule.tone,
          ruleId: rule.id,
        };
      }
      continue;
    }

    if (numericVal === null) continue;
    const v1 = parseNumericCell(rule.value1);
    if (v1 === null) continue;

    switch (rule.operator) {
      case 'lt':
        if (numericVal < v1) {
          return {
            appreciation: rule.appreciation,
            guidance: rule.guidance,
            tone: rule.tone,
            ruleId: rule.id,
          };
        }
        break;
      case 'lte':
        if (numericVal <= v1) {
          return {
            appreciation: rule.appreciation,
            guidance: rule.guidance,
            tone: rule.tone,
            ruleId: rule.id,
          };
        }
        break;
      case 'gt':
        if (numericVal > v1) {
          return {
            appreciation: rule.appreciation,
            guidance: rule.guidance,
            tone: rule.tone,
            ruleId: rule.id,
          };
        }
        break;
      case 'gte':
        if (numericVal >= v1) {
          return {
            appreciation: rule.appreciation,
            guidance: rule.guidance,
            tone: rule.tone,
            ruleId: rule.id,
          };
        }
        break;
      case 'between': {
        const v2 = parseNumericCell(rule.value2);
        if (v2 !== null) {
          const min = Math.min(v1, v2);
          const max = Math.max(v1, v2);
          if (numericVal >= min && numericVal <= max) {
            return {
              appreciation: rule.appreciation,
              guidance: rule.guidance,
              tone: rule.tone,
              ruleId: rule.id,
            };
          }
        }
        break;
      }
    }
  }

  if (
    (fallbackAppreciation.trim() !== '' || fallbackGuidance.trim() !== '') &&
    !empty
  ) {
    return {
      appreciation: fallbackAppreciation,
      guidance: fallbackGuidance,
      tone: fallbackTone,
      ruleId: 'fallback',
    };
  }

  return { appreciation: null, guidance: null, tone: 'slate', ruleId: null };
}

const CUSTOM_PRESETS_KEY = 'ostad_remarks_custom_presets_v2';
const ACTIVE_CONFIG_KEY = 'ostad_remarks_active_rules_v3';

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
  fallbackAppreciation: string;
  fallbackGuidance: string;
  fallbackTone: SemanticTone;
} | null {
  try {
    const raw = localStorage.getItem(ACTIVE_CONFIG_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed?.rules)) {
      const hasNumericAppreciation = parsed.rules.some(
        (r: GradingRule) => isPureNumericText(r?.appreciation)
      );
      if (hasNumericAppreciation || isPureNumericText(parsed?.fallbackAppreciation)) {
        return null;
      }
      return parsed;
    }
    return null;
  } catch {
    return null;
  }
}

export function saveActiveRules(data: {
  rules: GradingRule[];
  fallbackAppreciation: string;
  fallbackGuidance: string;
  fallbackTone: SemanticTone;
}): void {
  try {
    localStorage.setItem(ACTIVE_CONFIG_KEY, JSON.stringify(data));
  } catch {
    // Ignore storage quota errors
  }
}
