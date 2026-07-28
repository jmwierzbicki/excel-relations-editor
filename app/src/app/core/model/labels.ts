import type { TableDef } from '../../schema/schema.types';
import type { CellValue, RowRecord } from './workbook-state.types';

function formatValue(value: CellValue): string {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) return value.toLocaleDateString('pl-PL');
  return String(value);
}

/** Podstawia treść wiersza do `labelTemplate` (placeholdery = nagłówki kolumn treści). */
export function formatLabel(labelTemplate: string, content: Record<string, CellValue>): string {
  return labelTemplate
    .replace(/\{([^}]+)\}/g, (_match, key: string) => formatValue(content[key]))
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Buduje mapę rowId -> etykieta dla wszystkich wierszy arkusza. Gdy kilka
 * wierszy ma identyczną etykietę „surową”, każda z nich zostaje rozróżniona
 * dopiskiem identyfikatora rekordu.
 */
export function buildLabelIndex(tableDef: TableDef, rows: RowRecord[]): Map<string, string> {
  const rawLabels = new Map<string, string>();
  for (const row of rows) {
    const raw = formatLabel(tableDef.labelTemplate, row.content);
    rawLabels.set(row.id, raw || row.id);
  }

  const counts = new Map<string, number>();
  for (const label of rawLabels.values()) {
    counts.set(label, (counts.get(label) ?? 0) + 1);
  }

  const result = new Map<string, string>();
  for (const row of rows) {
    const raw = rawLabels.get(row.id) ?? row.id;
    result.set(row.id, (counts.get(raw) ?? 0) > 1 ? `${raw} (${row.id})` : raw);
  }
  return result;
}
