import React from 'react';
import type { AnalysisResult } from '../types';
import { ChartRenderer } from './ChartRenderer';

interface ResultCardProps {
  result: AnalysisResult;
}

export const ResultCard: React.FC<ResultCardProps> = ({ result }) => {
  return (
    <div className="bg-gray-50 p-5 rounded-lg border border-gray-200 animate-fade-in">
      <h3 className="text-lg font-semibold text-gray-800">Kết Quả Phân Tích</h3>
      <p className="mt-2 text-gray-600 whitespace-pre-wrap">{result.summary}</p>
      
      {result.chart && (
        <div className="mt-6">
          <ChartRenderer chartData={result.chart} />
        </div>
      )}
    </div>
  );
};