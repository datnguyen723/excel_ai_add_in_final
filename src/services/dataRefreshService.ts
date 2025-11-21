// eslint-disable-next-line @typescript-eslint/no-explicit-any
declare const Excel: any;

import type { DataRangeMetadata, ParsedDataObject } from '../types';
import { buildParsedDataObject } from '../utils/parsedDataBuilder';

const stripQuotes = (value: string) => value.replace(/^['"]+|['"]+$/g, '');

const parseRangeTarget = (rangeAddress: string) => {
  const trimmed = rangeAddress.trim();
  const bangIndex = trimmed.indexOf('!');
  if (bangIndex === -1) {
    return { sheetName: undefined, address: trimmed };
  }
  const sheetName = stripQuotes(trimmed.slice(0, bangIndex).trim());
  const address = trimmed.slice(bangIndex + 1).trim();
  return { sheetName: sheetName || undefined, address };
};

const resolveRangeFromMetadata = async (context: any, metadata: DataRangeMetadata) => {
  if (!metadata.rangeAddress) {
    throw new Error('Không tìm thấy địa chỉ phạm vi để tải lại dữ liệu.');
  }

  const { sheetName, address } = parseRangeTarget(metadata.rangeAddress);
  if (!address) {
    throw new Error(`Địa chỉ phạm vi không hợp lệ: ${metadata.rangeAddress}`);
  }

  const workbook = context.workbook;
  if (!sheetName) {
    return workbook.worksheets.getActiveWorksheet().getRange(address);
  }

  const sheet = workbook.worksheets.getItemOrNullObject(sheetName);
  sheet.load('isNullObject');
  await context.sync();

  if (sheet.isNullObject) {
    console.warn(`Worksheet "${sheetName}" không tồn tại khi refresh dữ liệu. Dùng worksheet hiện tại thay thế.`);
    return workbook.worksheets.getActiveWorksheet().getRange(address);
  }

  return sheet.getRange(address);
};

export const refreshDataFromMetadata = async (metadata: DataRangeMetadata): Promise<ParsedDataObject> => {
  if (!metadata) {
    throw new Error('Không có metadata để tải lại dữ liệu.');
  }

  const headerRowCount = Math.max(1, metadata.headerRowCount ?? 1);
  const useHierarchicalHeaders = Boolean(metadata.useHierarchicalHeaders && headerRowCount > 1);

  return Excel.run(async (context: any) => {
    const range = await resolveRangeFromMetadata(context, metadata);
    range.load(['values', 'address', 'rowCount', 'columnCount']);

    const mergedAreas = range.getMergedAreas();
    try {
      (mergedAreas as any).load();
    } catch (e) {
      // ignore
    }
    await context.sync();

    let mergedArray: any[] = [];
    if ((mergedAreas as any)?.areas) {
      try {
        (mergedAreas as any).areas.load();
        await context.sync();
        const items = (mergedAreas as any).areas.items;
        if (Array.isArray(items)) {
          for (const mr of items) {
            try {
              mr.load(['values', 'rowIndex', 'columnIndex', 'rowCount', 'columnCount']);
            } catch (e) {
              // ignore
            }
          }
          await context.sync();
          mergedArray = items;
        }
      } catch (e) {
        // ignore merged area errors
      }
    }

    const values = range.values as (string | number | boolean | null)[][];
    return buildParsedDataObject(values, {
      rangeAddress: range.address,
      headerRowCount,
      useHierarchicalHeaders,
      mergedRanges: mergedArray.length ? mergedArray : undefined,
    });
  });
};
