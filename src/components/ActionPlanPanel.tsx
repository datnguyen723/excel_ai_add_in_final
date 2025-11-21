import React from 'react';
import type { ActionPlanResult, ActionExecutionResult, ActionStep } from '../types';
import { SUPPORTED_AUTOMATION_TYPES } from '../services/excelActionExecutor';

interface ActionPlanPanelProps {
  plan: ActionPlanResult;
  executionResult: ActionExecutionResult | null;
  isExecuting: boolean;
  onExecute: () => void;
  onResetPlan: () => void;
}

const StepBadge: React.FC<{ step: ActionStep }> = ({ step }) => {
  const autoText = step.autoExecutable && SUPPORTED_AUTOMATION_TYPES.includes(step.actionType)
    ? 'Tự động'
    : 'Thủ công';

  const badgeColor = step.autoExecutable && SUPPORTED_AUTOMATION_TYPES.includes(step.actionType)
    ? 'bg-green-100 text-green-800 border-green-200'
    : 'bg-yellow-100 text-yellow-800 border-yellow-200';

  return (
    <span className={`inline-flex items-center px-2 py-0.5 text-xs font-medium border rounded-full ${badgeColor}`}>
      {autoText}
    </span>
  );
};

export const ActionPlanPanel: React.FC<ActionPlanPanelProps> = ({
  plan,
  executionResult,
  isExecuting,
  onExecute,
  onResetPlan,
}) => {
  const supportedAutoSteps = plan.steps.filter(
    (step) => step.autoExecutable && SUPPORTED_AUTOMATION_TYPES.includes(step.actionType)
  );

  const hasRunnableSteps = supportedAutoSteps.length > 0;

  const findLog = (stepId: string) =>
    executionResult?.logs.find((log) => log.stepId === stepId);

  return (
    <div className="mt-6 border border-blue-100 rounded-lg p-5 bg-blue-50/60">
      <div className="flex flex-col md:flex-row md:items-start md:justify-between gap-3">
        <div>
          <h3 className="text-lg font-semibold text-gray-800">Kế hoạch thay đổi dữ liệu</h3>
          <p className="mt-1 text-sm text-gray-600">{plan.summary}</p>
          {plan.warnings && plan.warnings.length > 0 && (
            <ul className="mt-2 text-sm text-yellow-700 list-disc list-inside">
              {plan.warnings.map((warning, idx) => (
                <li key={idx}>{warning}</li>
              ))}
            </ul>
          )}
        </div>
        <div className="flex gap-2">
          <button
            onClick={onResetPlan}
            className="px-3 py-1.5 text-sm border rounded-md border-gray-300 text-gray-700 hover:bg-white transition"
          >
            Tạo kế hoạch mới
          </button>
          <button
            onClick={onExecute}
            disabled={!hasRunnableSteps || isExecuting}
            className="px-4 py-1.5 text-sm font-semibold rounded-md text-white bg-blue-600 disabled:bg-blue-300 hover:bg-blue-700 transition"
          >
            {isExecuting ? 'Đang thực thi...' : 'Thực thi tự động'}
          </button>
        </div>
      </div>

      <div className="mt-4 space-y-4">
        {plan.steps.map((step) => {
          const log = findLog(step.id);
          const statusText = log
            ? log.status === 'success'
              ? 'Hoàn tất'
              : log.status === 'failed'
              ? 'Thất bại'
              : log.status === 'skipped'
              ? 'Bỏ qua'
              : 'Đang xử lý'
            : null;

          return (
            <div key={step.id} className="bg-white border border-gray-200 rounded-md p-4 shadow-sm">
              <div className="flex flex-wrap items-center gap-2">
                <h4 className="font-medium text-gray-800 flex-1">{step.title}</h4>
                <StepBadge step={step} />
                {statusText && (
                  <span className="text-xs text-gray-500 font-medium uppercase tracking-wide">
                    {statusText}
                  </span>
                )}
              </div>
              <p className="mt-2 text-sm text-gray-600">{step.rationale}</p>
              {step.targetRange && (
                <p className="mt-1 text-xs text-gray-500">Phạm vi: {step.targetRange}</p>
              )}
              {step.instructions && (
                <div className="mt-2 text-sm text-gray-700 bg-gray-50 border border-dashed border-gray-200 p-2 rounded-md whitespace-pre-wrap">
                  {step.instructions}
                </div>
              )}
              {log?.detail && (
                <p className="mt-2 text-xs text-gray-500">
                  Ghi chú: {log.detail}
                </p>
              )}
            </div>
          );
        })}
      </div>

      {!hasRunnableSteps && (
        <p className="mt-4 text-sm text-gray-500">
          Kế hoạch hiện không có bước nào có thể tự động thực thi. Vui lòng làm theo hướng dẫn thủ công hoặc tạo lại yêu cầu chi tiết hơn.
        </p>
      )}
    </div>
  );
};
