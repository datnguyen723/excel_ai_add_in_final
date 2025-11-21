import React, { useState } from 'react';
import type { ParsedDataObject, AnalysisResult, ActionPlanResult, ActionExecutionResult } from '../types';
import { askGemini, requestDataChangePlan } from '../services/geminiService';
import { ResultCard } from './ResultCard';
import { SendIcon } from './icons';
import { ActionPlanPanel } from './ActionPlanPanel';
import { executeActionPlan } from '../services/excelActionExecutor';
import { refreshDataFromMetadata } from '../services/dataRefreshService';

interface AnalysisStepProps {
  parsedData: ParsedDataObject;
  onReset: () => void;
  onDataUpdated: (data: ParsedDataObject) => void;
}

export const AnalysisStep: React.FC<AnalysisStepProps> = ({ parsedData, onReset, onDataUpdated }) => {
  const [mode, setMode] = useState<'analysis' | 'action'>('analysis');
  const [query, setQuery] = useState('');
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [result, setResult] = useState<AnalysisResult | null>(null);
  const [actionPlan, setActionPlan] = useState<ActionPlanResult | null>(null);
  const [executionResult, setExecutionResult] = useState<ActionExecutionResult | null>(null);
  const [isExecutingPlan, setIsExecutingPlan] = useState(false);

  const handleModeChange = (nextMode: 'analysis' | 'action') => {
    setMode(nextMode);
    setResult(null);
    setActionPlan(null);
    setExecutionResult(null);
    setError(null);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!query.trim() || isLoading) return;

    setIsLoading(true);
    setError(null);
    setResult(null);
    if (mode === 'action') {
      setActionPlan(null);
      setExecutionResult(null);
    }

    try {
      if (mode === 'analysis') {
        const geminiResult = await askGemini(parsedData, query);
        setResult(geminiResult);
      } else {
        const plan = await requestDataChangePlan(parsedData, query);
        setActionPlan(plan);
      }
    } catch (err: any) {
      setError(err.message || 'Đã xảy ra lỗi không xác định.');
    } finally {
      setIsLoading(false);
    }
  };

  const handleExecutePlan = async () => {
    if (!actionPlan || isExecutingPlan) return;
    setIsExecutingPlan(true);
    setExecutionResult(null);
    setError(null);
    try {
      const execution = await executeActionPlan(actionPlan, parsedData.metadata);
      setExecutionResult(execution);
      if (!execution.success) {
        setError(execution.error || 'Một số bước không thực thi được.');
      } else if (parsedData.metadata) {
        try {
          const refreshed = await refreshDataFromMetadata(parsedData.metadata);
          onDataUpdated(refreshed);
        } catch (refreshError: any) {
          setError(refreshError?.message || 'Đã cập nhật dữ liệu nhưng không thể tải lại kết quả mới.');
        }
      } else {
        console.warn('Không có metadata để tải lại dữ liệu sau khi thực thi.');
      }
    } catch (err: any) {
      const message = err?.message || 'Không thể thực thi kế hoạch.';
      setExecutionResult({
        success: false,
        logs: [],
        error: message,
      });
      setError(message);
    } finally {
      setIsExecutingPlan(false);
    }
  };

  const handleResetPlan = () => {
    setActionPlan(null);
    setExecutionResult(null);
    setError(null);
  };

  const placeholder =
    mode === 'analysis'
      ? "ví dụ: 'Doanh thu trung bình là bao nhiêu?'"
      : "ví dụ: 'Tăng giá trị cột B thêm 10% và điền vào cột C'";


  return (
    <div>
      <div className="flex justify-between items-start">
        <div>
          <h2 className="text-xl font-semibold text-gray-700">
            {mode === 'analysis' ? 'Đặt Câu Hỏi' : 'Yêu cầu thay đổi dữ liệu'}
          </h2>
          <p className="mt-1 text-sm text-gray-500">
            {mode === 'analysis'
              ? 'Dữ liệu của bạn đã sẵn sàng. Hãy hỏi bất cứ điều gì về nó.'
              : 'Mô tả rõ thay đổi bạn muốn add-in thực hiện. Chúng tôi sẽ tạo kế hoạch chi tiết và có thể tự động thực thi.'}
          </p>
        </div>
        <button
          onClick={onReset}
          className="px-4 py-1.5 bg-gray-200 text-gray-700 text-sm font-medium rounded-md hover:bg-gray-300 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-gray-400 transition-colors"
        >
          Nhập Lại Dữ Liệu
        </button>
      </div>

      <div className="mt-4 flex gap-2">
        <button
          type="button"
          onClick={() => handleModeChange('analysis')}
          className={`flex-1 px-4 py-2 rounded-md border text-sm font-medium ${
            mode === 'analysis'
              ? 'bg-blue-600 text-white border-blue-600'
              : 'bg-white text-gray-700 border-gray-300'
          }`}
        >
          Phân tích
        </button>
        <button
          type="button"
          onClick={() => handleModeChange('action')}
          className={`flex-1 px-4 py-2 rounded-md border text-sm font-medium ${
            mode === 'action'
              ? 'bg-blue-600 text-white border-blue-600'
              : 'bg-white text-gray-700 border-gray-300'
          }`}
        >
          Thay đổi dữ liệu
        </button>
      </div>

      <form onSubmit={handleSubmit} className="mt-5 flex items-center gap-2">
        <input
          type="text"
          value={query}
          onChange={(e) => setQuery(e.target.value)}
          placeholder={placeholder}
          className="flex-grow p-3 border border-gray-300 rounded-md shadow-sm focus:ring-blue-500 focus:border-blue-500"
          disabled={isLoading}
        />
        <button
          type="submit"
          disabled={isLoading || !query.trim()}
          className="px-5 py-3 bg-blue-600 text-white font-semibold rounded-md shadow-sm hover:bg-blue-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-blue-500 disabled:bg-blue-300 disabled:cursor-not-allowed transition-colors flex items-center justify-center"
        >
            {isLoading ? (
                <div className="w-5 h-5 border-2 border-white border-t-transparent rounded-full animate-spin"></div>
            ) : (
                <SendIcon className="w-5 h-5" />
            )}
        </button>
      </form>
      
      {error && (
        <div className="mt-4 p-3 bg-red-100 border border-red-300 text-red-800 rounded-md text-sm">
          <strong>Lỗi API:</strong> {error}
        </div>
      )}
      
      <div className="mt-6">
        {isLoading && <div className="text-center text-gray-500">Đang xử lý...</div>}
        {mode === 'analysis' && result && <ResultCard result={result} />}
        {mode === 'action' && actionPlan && (
          <ActionPlanPanel
            plan={actionPlan}
            executionResult={executionResult}
            isExecuting={isExecutingPlan}
            onExecute={handleExecutePlan}
            onResetPlan={handleResetPlan}
          />
        )}
      </div>
    </div>
  );
};
