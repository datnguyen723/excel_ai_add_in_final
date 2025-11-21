import type { DataRangeMetadata } from '../types';

const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';

export const columnLetterToNumber = (letters: string) => {
  let result = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    const charCode = upper.charCodeAt(i) - 64;
    if (charCode < 1 || charCode > 26) {
      return NaN;
    }
    result = result * 26 + charCode;
  }
  return result;
};

export const numberToColumnLetter = (num: number) => {
  if (num <= 0) return '';
  let result = '';
  let current = num;
  while (current > 0) {
    current--;
    result = LETTERS[current % 26] + result;
    current = Math.floor(current / 26);
  }
  return result;
};

export const parseCellRef = (cell: string) => {
  const clean = cell.replace(/\$/g, '');
  const match = clean.match(/^([A-Za-z]+)(\d+)$/);
  if (!match) return null;
  const column = columnLetterToNumber(match[1]);
  const row = parseInt(match[2], 10);
  if (!column || !row) return null;
  return { column, row };
};

export const unquoteSheetName = (sheet?: string) => {
  if (!sheet) return undefined;
  const trimmed = sheet.trim();
  if (trimmed.startsWith("'") && trimmed.endsWith("'")) {
    return trimmed.slice(1, -1).replace(/''/g, "'");
  }
  return trimmed;
};

export const quoteSheetName = (sheet?: string) => {
  if (!sheet) return '';
  const needsQuotes = /\s/.test(sheet) || /[!]/.test(sheet) || /'/.test(sheet);
  const safeName = sheet.replace(/'/g, "''");
  return needsQuotes ? `'${safeName}'!` : `${safeName}!`;
};

export interface ParsedRangeAddress {
  sheetName?: string;
  startColumn: number;
  endColumn: number;
  startRow: number;
  endRow: number;
}

export const parseRangeAddress = (address: string): ParsedRangeAddress | null => {
  if (!address) return null;
  const trimmed = address.trim();
  const bangIndex = trimmed.lastIndexOf('!');
  let sheetName: string | undefined;
  let rangePart = trimmed;
  if (bangIndex !== -1) {
    sheetName = unquoteSheetName(trimmed.slice(0, bangIndex));
    rangePart = trimmed.slice(bangIndex + 1);
  }
  rangePart = rangePart.replace(/\$/g, '');
  const parts = rangePart.split(':');
  const startCell = parseCellRef(parts[0]);
  const endCell = parseCellRef(parts[1] || parts[0]);
  if (!startCell || !endCell) return null;
  return {
    sheetName,
    startColumn: Math.min(startCell.column, endCell.column),
    endColumn: Math.max(startCell.column, endCell.column),
    startRow: Math.min(startCell.row, endCell.row),
    endRow: Math.max(startCell.row, endCell.row),
  };
};

export const composeRangeAddress = (info: ParsedRangeAddress | null) => {
  if (!info) return undefined;
  const sheetPrefix = quoteSheetName(info.sheetName);
  const startCol = numberToColumnLetter(info.startColumn);
  const endCol = numberToColumnLetter(info.endColumn);
  if (!startCol || !endCol) return undefined;
  return `${sheetPrefix}${startCol}${info.startRow}:${endCol}${info.endRow}`;
};

export const buildColumnRangeMap = (
  info: ParsedRangeAddress | null,
  headerRowCount: number,
  dataRowCount: number,
  columnKeys: string[]
) => {
  if (!info) return {};
  const { sheetName, startColumn, startRow } = info;
  const sheetPrefix = quoteSheetName(sheetName);
  const columnMap: Record<string, string> = {};
  const dataStartRow = startRow + headerRowCount;
  const dataEndRow = dataStartRow + Math.max(dataRowCount - 1, 0);
  columnKeys.forEach((key, index) => {
    const columnLetter = numberToColumnLetter(startColumn + index);
    if (!columnLetter || !key) return;
    columnMap[key] = `${sheetPrefix}${columnLetter}${dataStartRow}:${columnLetter}${dataEndRow}`;
  });
  return columnMap;
};

export const buildDataRangeMetadata = (
  rangeAddress: string,
  headerRowCount: number,
  dataRowCount: number,
  columnKeys: string[],
  useHierarchicalHeaders: boolean
): DataRangeMetadata | undefined => {
  const parsed = parseRangeAddress(rangeAddress);
  if (!parsed) return undefined;
  return {
    sheetName: parsed.sheetName,
    rangeAddress: composeRangeAddress(parsed),
    headerRowCount,
    dataStartRow: parsed.startRow + headerRowCount,
    dataRowCount,
    columnRangeMap: buildColumnRangeMap(parsed, headerRowCount, dataRowCount, columnKeys),
    useHierarchicalHeaders,
  };
};
