import React from 'react';
import { SparklesIcon } from './icons';

export const Header: React.FC = () => {
  return (
    <header className="text-center">
      <div className="flex items-center justify-center gap-3">
        <SparklesIcon className="w-8 h-8 text-blue-600" />
        <h1 className="text-3xl font-bold text-gray-800">Chuyên Gia Phân Tích Dữ Liệu AI</h1>
      </div>
      <p className="mt-2 text-md text-gray-500">
        Sử dụng dữ liệu Excel đã chọn để phân tích, tạo biểu đồ và câu trả lời tức thì.
      </p>
    </header>
  );
};