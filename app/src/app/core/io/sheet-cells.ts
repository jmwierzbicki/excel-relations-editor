import type ExcelJS from 'exceljs';
import type { CellValue } from '../model/workbook-state.types';

/** Buduje mapę nagłówek (wiersz 1) -> numer kolumny (1-based). */
export function buildHeaderMap(worksheet: ExcelJS.Worksheet): Map<string, number> {
  const map = new Map<string, number>();
  const headerRow = worksheet.getRow(1);
  headerRow.eachCell({ includeEmpty: false }, (cell, colNumber) => {
    const text = cellTextValue(cell.value);
    if (text) map.set(text, colNumber);
  });
  return map;
}

/** Rozwija wartość komórki exceljs (formuła -> wynik z cache, rich text -> tekst) do wartości domenowej. */
export function unwrapCellValue(value: ExcelJS.CellValue): CellValue {
  if (value === null || value === undefined) return null;
  if (value instanceof Date) return value;

  if (typeof value === 'object') {
    if ('richText' in value) {
      return value.richText.map((part) => part.text).join('');
    }
    if ('formula' in value || 'sharedFormula' in value) {
      const result = (value as ExcelJS.CellFormulaValue).result;
      if (result !== undefined && typeof result === 'object' && 'error' in result) return null;
      return unwrapCellValue((result as ExcelJS.CellValue) ?? null);
    }
    if ('hyperlink' in value && 'text' in value) {
      return String(value.text);
    }
    if ('error' in value) return null;
    return null;
  }

  return value;
}

/** Jak {@link unwrapCellValue}, ale zawsze zwraca przyciętego stringa (lub null dla pustej komórki). */
export function cellTextValue(value: ExcelJS.CellValue): string | null {
  const unwrapped = unwrapCellValue(value);
  if (unwrapped === null || unwrapped === undefined) return null;
  const text = unwrapped instanceof Date ? unwrapped.toISOString() : String(unwrapped);
  const trimmed = text.trim();
  return trimmed === '' ? null : trimmed;
}

/** Czy wszystkie kolumny treści w danym wierszu są puste (wiersz do pominięcia). */
export function isContentRowEmpty(
  row: ExcelJS.Row,
  contentColumns: string[],
  headerMap: Map<string, number>
): boolean {
  for (const column of contentColumns) {
    const colIndex = headerMap.get(column);
    if (!colIndex) continue;
    if (cellTextValue(row.getCell(colIndex).value) !== null) return false;
  }
  return true;
}
