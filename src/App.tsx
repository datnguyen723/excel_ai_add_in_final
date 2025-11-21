import React, { useState } from 'react';
import { DataInputStep } from './components/DataInputStep';
import { AnalysisStep } from './components/AnalysisStep';
import type { ParsedDataObject } from './types';
import { Header } from './components/Header';

const App: React.FC = () => {
  const [step, setStep] = useState<'input' | 'analysis'>('input');
  const [data, setData] = useState<ParsedDataObject | null>(null);

  const handleDataAnalyzed = (analyzedData: ParsedDataObject) => {
    setData(analyzedData);
    setStep('analysis');
  };

  const handleDataUpdated = (updatedData: ParsedDataObject) => {
    setData(updatedData);
  };

  const handleReset = () => {
    setData(null);
    setStep('input');
  };

  return (
    <div className="min-h-screen bg-gray-50 font-sans text-gray-800">
      <div className="container mx-auto p-4 max-w-4xl">
        <Header />
        <main className="mt-6 bg-white p-6 rounded-xl shadow-lg border border-gray-200">
          {step === 'input' && <DataInputStep onDataAnalyzed={handleDataAnalyzed} />}
          {step === 'analysis' && data && (
            <AnalysisStep parsedData={data} onReset={handleReset} onDataUpdated={handleDataUpdated} />
          )}
        </main>
      </div>
    </div>
  );
};

export default App;
