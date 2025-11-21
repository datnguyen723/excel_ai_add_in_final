// Declare global Excel object (injected by office-js runtime)
declare const Excel: any;

import type {
  ActionPlanResult,
  ActionExecutionResult,
  ActionExecutionLog,
  ActionStep,
  SupportedActionType,
  DataRangeMetadata,
} from '../types';

export const SUPPORTED_AUTOMATION_TYPES: SupportedActionType[] = ['setRangeValues', 'setFormula'];

interface ExecuteOptions {
  stopOnFirstFailure?: boolean;
}

const hasExcelRuntime = () => typeof Excel !== 'undefined' && typeof Excel.run === 'function';

const ensureMatrix = (values?: (string | number | boolean | null)[][]) => {
  if (!Array.isArray(values) || values.length === 0) {
    return null;
  }
  return values.map((row) => (Array.isArray(row) ? row.map((cell) => (cell === undefined ? null : cell)) : [row]));
};

const stripQuotes = (value: string) => value.replace(/^['"]+|['"]+$/g, '');

const parseRangeAddress = (rangeAddress: string) => {
  const trimmed = rangeAddress.trim();
  const bangIndex = trimmed.indexOf('!');
  if (bangIndex === -1) {
    return { sheetName: undefined, address: trimmed };
  }
  const sheetName = stripQuotes(trimmed.slice(0, bangIndex).trim());
  const address = trimmed.slice(bangIndex + 1).trim();
  return { sheetName: sheetName || undefined, address };
};

const resolveRange = async (context: any, rangeAddress?: string) => {
  if (!rangeAddress) {
    throw new Error('Không có targetRange cho bước này.');
  }

  const { sheetName, address } = parseRangeAddress(rangeAddress);
  if (!address) {
    throw new Error(`Địa chỉ phạm vi không hợp lệ: ${rangeAddress}`);
  }

  const workbook = context.workbook;
  if (!sheetName) {
    return workbook.worksheets.getActiveWorksheet().getRange(address);
  }

  const sheet = workbook.worksheets.getItemOrNullObject(sheetName);
  sheet.load('isNullObject');
  await context.sync();

  if (sheet.isNullObject) {
    console.warn(`Worksheet "${sheetName}" không tồn tại. Sử dụng trang tính đang hoạt động thay thế.`);
    return workbook.worksheets.getActiveWorksheet().getRange(address);
  }

  return sheet.getRange(address);
};

const runSetRangeValues = async (step: ActionStep) => {
  const matrix = ensureMatrix(step.payload?.values || null);
  if (!matrix) {
    throw new Error('Thiếu payload.values để ghi dữ liệu.');
  }

  await Excel.run(async (context: any) => {
    const range = await resolveRange(context, step.targetRange);
    range.values = matrix;
    await context.sync();
  });
};

const runSetFormula = async (step: ActionStep) => {
  const formula = step.payload?.formula;
  if (!formula) {
    throw new Error('Thiếu payload.formula cho hành động setFormula.');
  }

  await Excel.run(async (context: any) => {
    const range = await resolveRange(context, step.targetRange);
    range.formulas = [[formula]];
    await context.sync();
  });
};

const executorMap: Record<SupportedActionType, (step: ActionStep) => Promise<void>> = {
  setRangeValues: runSetRangeValues,
  setFormula: runSetFormula,
  manualInstruction: async () => {
    throw new Error('manualInstruction không thể chạy tự động.');
  },
};

export const executeActionPlan = async (
  plan: ActionPlanResult,
  _dataMetadata?: DataRangeMetadata,
  options: ExecuteOptions = {}
): Promise<ActionExecutionResult> => {
  if (!hasExcelRuntime()) {
    throw new Error('Không tìm thấy Excel runtime. Hãy mở add-in trong Excel và thử lại.');
  }

  const logs: ActionExecutionLog[] = [];

  for (const step of plan.steps) {
    if (!step.autoExecutable) {
      logs.push({
        stepId: step.id,
        status: 'skipped',
        detail: 'Bước này yêu cầu người dùng thực hiện thủ công.',
      });
      continue;
    }

    if (!SUPPORTED_AUTOMATION_TYPES.includes(step.actionType)) {
      logs.push({
        stepId: step.id,
        status: 'skipped',
        detail: `Loại hành động ${step.actionType} chưa được hỗ trợ tự động.`,
      });
      continue;
    }

    try {
      const executor = executorMap[step.actionType];
      await executor(step);
      logs.push({
        stepId: step.id,
        status: 'success',
        detail: `Đã thực thi: ${step.title}`,
      });
    } catch (error: any) {
      const message = error?.message || String(error);
      logs.push({
        stepId: step.id,
        status: 'failed',
        detail: message,
      });

      if (options.stopOnFirstFailure !== false) {
        return {
          success: false,
          logs,
          error: message,
        };
      }
    }
  }

  const success = logs.every((log) => log.status === 'success' || log.status === 'skipped');
  const errorLog = logs.find((log) => log.status === 'failed');

  return {
    success,
    logs,
    error: errorLog?.detail,
  };
};
