// Fix: Declared Excel global to resolve type errors. The root cause is likely a missing @types/office-js package.
declare const Excel: any;

import React, { useState } from 'react';
import type { ParsedDataObject } from '../types';
import { TableIcon } from './icons';
import { buildParsedDataObject } from '../utils/parsedDataBuilder';
 
interface DataInputStepProps {
  onDataAnalyzed: (data: ParsedDataObject) => void;
}

interface ImportedData {
  preview: string;
  payload: ParsedDataObject;
}

export const DataInputStep: React.FC<DataInputStepProps> = ({ onDataAnalyzed }) => {
  const [headerRowCount, setHeaderRowCount] = useState(1);
  // Input mode: select range in Excel or enter address manually
  const [inputMode, setInputMode] = useState<'select' | 'address'>('select');
  const [rangeAddressInput, setRangeAddressInput] = useState('');
  const [importedData, setImportedData] = useState<ImportedData | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [useHierarchicalHeaders, setUseHierarchicalHeaders] = useState(false);

  async function processImported(values: (string | number | boolean)[][], rangeAddress: string, mergedArray: any[] | null) {
    const parsed = buildParsedDataObject(values, {
      rangeAddress,
      headerRowCount,
      useHierarchicalHeaders,
      mergedRanges: mergedArray || undefined,
    });

    const columnCount = parsed.metadata
      ? Object.keys(parsed.metadata.columnRangeMap).length
      : (parsed.rows[0] ? Object.keys(parsed.rows[0]).length : 0);

    setImportedData({
      preview: `Đã nhập ${parsed.rows.length} hàng và ${columnCount} cột từ ${rangeAddress}.`,
      payload: parsed
    });

    console.log('Imported data preview:', {
      rowsCount: parsed.rows.length,
      columnCount,
      columnKeys: parsed.metadata ? Object.keys(parsed.metadata.columnRangeMap) : [],
      fullHeader: parsed.fullHeader,
      sampleRow: parsed.rows[0] || null,
      rangeAddress
    });
  }

  const handleImportClick = async () => {
    setError(null);
    setIsLoading(true);
    setImportedData(null);
    try {
      await Excel.run(async (context) => {
          let range: any;
          if (inputMode === 'address' && rangeAddressInput.trim()) {
            const raw = rangeAddressInput.trim();
            // Support 'Sheet1!A1:C10' or 'A1:C10'
            if (raw.includes('!')) {
              const [sheetName, addr] = raw.split('!');
              // Use getItemOrNullObject to avoid throwing when sheet doesn't exist
              const ws = context.workbook.worksheets.getItemOrNullObject(sheetName);
              try { ws.load(); } catch (e) { /* ignore */ }
              await context.sync();
              if ((ws as any).isNullObject) {
                throw new Error(`Sheet "${sheetName}" không tồn tại.`);
              }
              range = ws.getRange(addr);
            } else {
              const ws = context.workbook.worksheets.getActiveWorksheet();
              range = ws.getRange(raw);
            }
          } else {
            range = context.workbook.getSelectedRange();
          }

          range.load(["values", "address", "rowCount", "columnCount"]);
          const mergedAreas = range.getMergedAreas();
          try { (mergedAreas as any).load(); } catch (e) { }
          await context.sync();

          if (range.rowCount <= headerRowCount) {
            throw new Error("Vùng chọn phải có nhiều hàng hơn số hàng tiêu đề đã chỉ định.");
          }

          const values = range.values as (string | number | boolean)[][];

          // Attempt to load merged areas' items and their properties
          let mergedArray: any[] = [];
          if ((mergedAreas as any) && (mergedAreas as any).areas) {
            try {
              (mergedAreas as any).areas.load();
              await context.sync();
              const items = (mergedAreas as any).areas && (mergedAreas as any).areas.items;
              if (Array.isArray(items)) {
                for (const mr of items) {
                  try { mr.load(["values", "rowIndex", "columnIndex", "rowCount", "columnCount"]); } catch (e) { }
                }
                await context.sync();
                mergedArray = items;
              }
            } catch (e) {
              // ignore merged area loading errors
            }
          }

          await processImported(values, range.address, mergedArray.length ? mergedArray : null);
        });
    
    } catch (e: any) {
      setError(e.message || "Không thể đọc dữ liệu từ vùng chọn. Hãy chắc chắn rằng bạn đã chọn một vùng hợp lệ.");
    } finally {
      setIsLoading(false);
    }
  };
  const handleAnalyzeClick = () => {
    if (importedData) {
      onDataAnalyzed(importedData.payload);
    } else {
        setError("Vui lòng nhập dữ liệu từ vùng chọn của bạn trước.");
    }
  };

  return (
    <div>
      <h2 className="text-xl font-semibold text-gray-700">Nhập Dữ Liệu</h2>
      <p className="mt-1 text-sm text-gray-500">Chọn một vùng dữ liệu trong trang tính của bạn, bao gồm cả tiêu đề, sau đó nhấp vào nút nhập.</p>
      
      {error && (
        <div className="mt-4 p-3 bg-red-100 border border-red-300 text-red-800 rounded-md text-sm">
          <strong>Lỗi:</strong> {error}
        </div>
      )}

      <div className="mt-4 p-4 border border-dashed border-gray-300 rounded-lg bg-gray-50">
          <div className="mb-3">
            <label className="block text-sm font-medium text-gray-700">Chế độ nhập dữ liệu</label>
            <div className="mt-2 flex items-center gap-4 text-sm">
              <label className="inline-flex items-center">
                <input type="radio" name="inputMode" value="select" checked={inputMode === 'select'} onChange={() => setInputMode('select')} className="form-radio" />
                <span className="ml-2">Chọn trên Excel</span>
              </label>
              <label className="inline-flex items-center">
                <input type="radio" name="inputMode" value="address" checked={inputMode === 'address'} onChange={() => setInputMode('address')} className="form-radio" />
                <span className="ml-2">Nhập địa chỉ vùng (vd: Sheet1!A1:C10)</span>
              </label>
            </div>

            {inputMode === 'address' && (
              <input
                type="text"
                placeholder="Sheet1!A1:C10 or A1:C10"
                value={rangeAddressInput}
                onChange={(e) => setRangeAddressInput(e.target.value)}
                className="mt-2 w-full p-2 border border-gray-300 rounded-md text-sm"
              />
            )}

            {/* Paste mode removed - only select or address are supported now */}
          </div>
          <div className="flex flex-col sm:flex-row items-center gap-4">
              <div className="flex-shrink-0">
                  <label htmlFor="header-rows" className="block text-sm font-medium text-gray-700">
                      Số Hàng Tiêu Đề
                  </label>
                  <input
                      type="number"
                      id="header-rows"
                      value={headerRowCount}
                      onChange={(e) => setHeaderRowCount(Math.max(1, parseInt(e.target.value, 10) || 1))}
                      min="1"
                      className="mt-1 w-24 p-2 border border-gray-300 rounded-md shadow-sm focus:ring-blue-500 focus:border-blue-500 text-sm"
                  />
              </div>
                {headerRowCount > 1 && (
                  <div className="flex-shrink-0">
                    <label className="block text-sm font-medium text-gray-700">
                      Kiểu Tiêu Đề
                    </label>
                    <div className="mt-1">
                      <label className="inline-flex items-center">
                        <input
                          type="checkbox"
                          checked={useHierarchicalHeaders}
                          onChange={(e) => setUseHierarchicalHeaders(e.target.checked)}
                          className="rounded border-gray-300 text-blue-600 shadow-sm focus:border-blue-500 focus:ring focus:ring-blue-500 focus:ring-opacity-50"
                        />
                        <span className="ml-2 text-sm text-gray-600">Tiêu đề phân cấp</span>
                      </label>
                    </div>
                  </div>
                )}
              <div className="flex-grow">
                  <button
                      onClick={handleImportClick}
                      disabled={isLoading}
                      className="w-full px-4 py-2.5 bg-white text-blue-600 font-semibold rounded-md border border-blue-600 shadow-sm hover:bg-blue-50 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-blue-500 transition-colors disabled:bg-gray-100 disabled:text-gray-400 disabled:border-gray-300 flex items-center justify-center gap-2"
                  >
                      {isLoading ? (
                          <div className="w-5 h-5 border-2 border-blue-500 border-t-transparent rounded-full animate-spin"></div>
                      ) : (
                          <>
                            <TableIcon className="w-5 h-5" />
                            Nhập từ Vùng Chọn
                          </>
                      )}
                  </button>
              </div>
          </div>
          {importedData && !error && (
            <div className="mt-3 p-2.5 bg-green-100 border border-green-300 text-green-800 rounded-md text-sm transition-all animate-fade-in">
              <strong>Thành công:</strong> {importedData.preview}
            </div>
          )}
      </div>

      <div className="mt-6 text-right">
        <button
          onClick={handleAnalyzeClick}
          disabled={!importedData}
          className="px-6 py-2 bg-blue-600 text-white font-semibold rounded-md shadow-sm hover:bg-blue-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-blue-500 transition-colors disabled:bg-gray-300 disabled:cursor-not-allowed"
        >
          Phân Tích Dữ Liệu
        </button>
      </div>
    </div>
  );
};
