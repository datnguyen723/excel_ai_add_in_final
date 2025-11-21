export interface DataRangeMetadata {
  sheetName?: string;
  rangeAddress?: string;
  headerRowCount: number;
  dataStartRow: number;
  dataRowCount: number;
  columnRangeMap: Record<string, string>;
  useHierarchicalHeaders?: boolean;
}

export interface ParsedDataObject {
  fullHeader: string;
  rows: Record<string, string>[];
  metadata?: DataRangeMetadata;
}

export interface ChartData {
  type: 'bar' | 'line' | 'pie';
  data: any[];
  categoryKey: string;
  dataKeys: string[];
}

export interface AnalysisResult {
  summary: string;
  chart?: ChartData;
}

export type SupportedActionType = 'setRangeValues' | 'setFormula' | 'manualInstruction';

export interface ActionStepPayload {
  values?: (string | number | boolean | null)[][];
  formula?: string;
  notes?: string;
}

export interface ActionStep {
  id: string;
  title: string;
  actionType: SupportedActionType;
  targetRange?: string;
  rationale: string;
  autoExecutable: boolean;
  instructions?: string;
  cautionLevel?: 'low' | 'medium' | 'high';
  payload?: ActionStepPayload | null;
}

export interface ActionPlanResult {
  summary: string;
  warnings?: string[];
  autoRunRecommended: boolean;
  steps: ActionStep[];
}

export interface ActionExecutionLog {
  stepId: string;
  status: 'pending' | 'success' | 'skipped' | 'failed';
  detail: string;
}

export interface ActionExecutionResult {
  success: boolean;
  logs: ActionExecutionLog[];
  error?: string;
}
