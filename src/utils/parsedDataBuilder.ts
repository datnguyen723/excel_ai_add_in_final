import type { ParsedDataObject } from '../types';
import { buildDataRangeMetadata } from './excelRangeUtils';

interface BuildOptions {
  rangeAddress: string;
  headerRowCount: number;
  useHierarchicalHeaders: boolean;
  mergedRanges?: any[] | null;
}

const cloneHeaderRow = (row: any) => (Array.isArray(row) ? [...row] : [String(row ?? '')]);

const normalizeCellValue = (value: any) => (value === null || value === undefined ? '' : String(value));

export const buildParsedDataObject = (
  values: (string | number | boolean | null)[][],
  options: BuildOptions
): ParsedDataObject => {
  const { rangeAddress, headerRowCount, useHierarchicalHeaders, mergedRanges } = options;
  if (!values || values.length === 0) {
    throw new Error('Không tìm thấy dữ liệu nào trong phạm vi đã chọn.');
  }

  if (values.length <= headerRowCount) {
    throw new Error('Vùng dữ liệu phải có nhiều hàng hơn số hàng tiêu đề.');
  }

  const headerValues = values.slice(0, headerRowCount);
  const dataValues = values.slice(headerRowCount);

  let columnKeys: string[] = [];
  let fullHeader = '';

  if (useHierarchicalHeaders && headerRowCount > 1) {
    const lastRowKeys = headerValues[headerValues.length - 1] || [];
    const parentKeys = headerValues[headerValues.length - 2] || [];
    let nearestParent = '';
    columnKeys = lastRowKeys.map((child, index) => {
      let parent = normalizeCellValue(parentKeys[index]).trim();
      if (parent) {
        nearestParent = parent;
      }
      const effectiveParent = nearestParent;
      const childStr = normalizeCellValue(child).trim();
      if (effectiveParent) {
        return childStr ? `${effectiveParent} - ${childStr}` : effectiveParent;
      }
      return childStr || `Column${index + 1}`;
    });
    fullHeader = headerValues
      .map((row) => (Array.isArray(row) ? row.map(normalizeCellValue).join('\t') : normalizeCellValue(row)))
      .join('\n');
  } else {
    const processedHeaders = headerValues.map(cloneHeaderRow);

    if (Array.isArray(mergedRanges)) {
      for (const mergedRange of mergedRanges) {
        const vals = (mergedRange && mergedRange.values) || [[mergedRange?.value]];
        const firstValue = vals && vals[0] && vals[0][0] ? vals[0][0] : '';
        const startRow = typeof mergedRange?.rowIndex === 'number' ? mergedRange.rowIndex : 0;
        const startCol = typeof mergedRange?.columnIndex === 'number' ? mergedRange.columnIndex : 0;
        const rowCount = typeof mergedRange?.rowCount === 'number' ? mergedRange.rowCount : 1;
        const colCount = typeof mergedRange?.columnCount === 'number'
          ? mergedRange.columnCount
          : (processedHeaders[0] ? processedHeaders[0].length : 0);

        if (startRow < headerRowCount) {
          for (let i = 0; i < rowCount; i++) {
            const targetRow = startRow + i;
            if (targetRow >= headerRowCount) break;
            for (let j = 0; j < colCount; j++) {
              const targetCol = startCol + j;
              if (!processedHeaders[targetRow]) processedHeaders[targetRow] = [];
              processedHeaders[targetRow][targetCol] = firstValue;
            }
          }
        }
      }
    }

    const lastHeaderRow = processedHeaders[headerRowCount - 1] || [];
    columnKeys = lastHeaderRow.map((key: any, index: number) => {
      const normalized = normalizeCellValue(key).trim();
      return normalized || `Column${index + 1}`;
    });
    fullHeader = processedHeaders
      .map((row) => (Array.isArray(row) ? row.map(normalizeCellValue).join('\t') : normalizeCellValue(row)))
      .join('\n');
  }

  const parsedRows = dataValues.map((row, rowIndex) => {
    if (row.length !== columnKeys.length) {
      throw new Error(`Hàng dữ liệu ${rowIndex + 1} có số cột khác với tiêu đề. Vui lòng kiểm tra lại vùng chọn của bạn.`);
    }
    return columnKeys.reduce((obj, key, index) => {
      const safeKey = key || `Column${index + 1}`;
      obj[safeKey] = normalizeCellValue(row[index]).trim();
      return obj;
    }, {} as Record<string, string>);
  });

  const metadata = buildDataRangeMetadata(
    rangeAddress,
    headerRowCount,
    dataValues.length,
    columnKeys,
    useHierarchicalHeaders
  );

  return {
    fullHeader,
    rows: parsedRows,
    metadata,
  };
};
