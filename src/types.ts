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
  remark: string;
  tone: SemanticTone;
}

export interface RulePreset {
  id: string;
  name: string;
  description: string;
  scaleLabel: string;
  rules: GradingRule[];
  fallbackRemark: string;
  fallbackTone: SemanticTone;
  isCustom?: boolean;
}

export type CellValue = string | number | boolean | null | undefined;

export interface SheetProtectionMeta {
  isProtected: boolean;
  unlockedCells: Set<string>; // e.g. "E5", "F5"
  formulaCells: Set<string>; // e.g. "E5"
  unlockedColumns: Set<number>; // 0-based col indices that have at least one unlocked cell
}

export interface SheetData {
  name: string;
  rows: CellValue[][];
  protection: SheetProtectionMeta;
}

export interface ColumnOption {
  index: number;
  letter: string;
  label: string;
  hasUnlockedCells?: boolean;
}

export interface SheetMapping {
  headerRowIndex: number; // 0-based
  startRowIndex: number; // 0-based
  endRowIndex: number; // 0-based inclusive
  sourceColIndex: number; // 0-based
  targetColIndex: number; // 0-based (can equal maxCols to create new column if unlocked)
  newTargetHeader: string;
  overwriteExisting: boolean;
}

export interface RowEvaluation {
  rowIndex: number;
  sourceRaw: CellValue;
  sourceNumeric: number | null;
  computedRemark: string | null;
  tone: SemanticTone;
  matchedRuleId: string | null;
  isManualOverride: boolean;
  finalRemark: CellValue;
  isTargetLocked: boolean;
}

export interface CellPatch {
  row: number; // 0-based
  col: number; // 0-based
  value: CellValue;
}
