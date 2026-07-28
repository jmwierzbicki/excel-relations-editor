import { Component, computed, inject, input } from '@angular/core';
import { WorkbookStore } from '../../core/store/workbook.store';
import type { CellValue } from '../../core/model/workbook-state.types';
import { SHOP_SCHEMA } from '../../schema/shop-schema';

interface PreviewLine {
  column: string;
  value: string;
}

interface PreviewData {
  label: string;
  lines: PreviewLine[];
}

function formatCellValue(value: CellValue): string {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) return value.toLocaleDateString('pl-PL');
  return String(value);
}

/**
 * Współdzielona, kompaktowa karta podglądu rekordu tylko-do-odczytu — używana
 * w hoverowych popoverach komórek relacji (hasOne/manyToMany) oraz w panelu
 * podglądu pickera relacji. Nigdy nie mutuje store'a.
 */
@Component({
  selector: 'app-record-preview',
  imports: [],
  templateUrl: './record-preview.html',
})
export class RecordPreview {
  private readonly store = inject(WorkbookStore);

  sheetName = input.required<string>();
  rowId = input.required<string>();

  /** `null`, gdy wiersz nie istnieje (np. usunięty w międzyczasie) — wtedy nic się nie renderuje. */
  protected readonly data = computed<PreviewData | null>(() => {
    const sheetName = this.sheetName();
    const rowId = this.rowId();
    const record = this.store.tables()[sheetName]?.rows[rowId];
    if (!record) return null;

    const columns = SHOP_SCHEMA.tables.find((t) => t.sheetName === sheetName)?.contentColumns ?? [];
    const lines = columns
      .map((column) => ({ column, value: formatCellValue(record.content[column]) }))
      .filter((line) => line.value !== '');

    return { label: this.store.labelFor(sheetName, rowId), lines };
  });
}
