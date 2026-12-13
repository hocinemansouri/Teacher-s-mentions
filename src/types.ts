export type ConditionOperator =
  | 'lt'
  | 'lte'
  | 'gt'
  | 'gte'
  | 'between'
  | 'eq'
  | 'neq'
  | 'empty';

export type SemanticTone = 'emerald' | 'sky' | 'amber' | 'rose' | 'slate';

export interface GradingRule {
  id: string;
  operator: ConditionOperator;
  value1: string;
  value2: string; // used for 'between'
  appreciation: string; // Column I (التقدير: حسن، جيد، ضعيف...)
  guidance: string; // Column J (الإرشاد: واصل، أحسنت، عليك بالاجتهاد أكثر...)
  tone: SemanticTone;
}

export interface RulePreset {
  id: string;
  name: string;
  description: string;
  scaleLabel: string;
  rules: GradingRule[];
  fallbackAppreciation: string;
  fallbackGuidance: string;
  fallbackTone: SemanticTone;
  isCustom?: boolean;
}

export type CellValue = string | number | boolean | null | undefined;

export interface SheetProtectionMeta {
  isProtected: boolean;
  unlockedCells: Set<string>; // e.g. "E5", "I5", "J5"
  formulaCells: Set<string>;
  unlockedColumns: Set<number>;
}

export interface SheetMergeRange {
  s: { r: number; c: number };
  e: { r: number; c: number };
}

export interface SheetData {
  name: string;
  rows: CellValue[][];
  protection: SheetProtectionMeta;
  merges?: SheetMergeRange[];
}

export interface ColumnOption {
  index: number;
  letter: string;
  label: string;
  hasUnlockedCells?: boolean;
}

export type SourceMode = 'formula' | 'single';

export interface AverageFormulaConfig {
  col1Index: number; // default E (4)
  weight1: number; // default 1
  col2Index: number; // default G (6)
  weight2: number; // default 1
  col3Index: number; // default H (7)
  weight3: number; // default 2
  divisor: number; // default 4
  treatEmptyAsZero: boolean;
}

export interface SheetMapping {
  headerRowIndex: number; // 0-based
  startRowIndex: number; // 0-based
  endRowIndex: number; // 0-based inclusive
  sourceMode: SourceMode;
  sourceColIndex: number; // used when sourceMode === 'single'
  formula: AverageFormulaConfig; // used when sourceMode === 'formula'
  appreciationColIndex: number; // default I (8)
  guidanceColIndex: number; // default J (9)
  overwriteExisting: boolean;
}

export interface RowEvaluation {
  rowIndex: number;
  calculatedAverage: number | null; // Computed in-app only; never exported to Excel
  computedAppreciation: string | null;
  computedGuidance: string | null;
  tone: SemanticTone;
  matchedRuleId: string | null;
  isManualAppreciation: boolean;
  isManualGuidance: boolean;
  finalAppreciation: CellValue;
  finalGuidance: CellValue;
  isAppreciationLocked: boolean;
  isGuidanceLocked: boolean;
}

export interface CellPatch {
  row: number; // 0-based
  col: number; // 0-based
  value: CellValue;
}
