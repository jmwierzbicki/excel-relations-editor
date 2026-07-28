import { Component, ElementRef, computed, inject, input, output, viewChild } from '@angular/core';
import { WorkbookStore } from '../../../core/store/workbook.store';
import type { RelationDef } from '../../../schema/schema.types';
import { RelationPickerService, type SelectOption } from '../../../shared/relation-picker/relation-picker.service';
import { RecordPreviewHoverDirective } from '../../../shared/record-preview/record-preview-hover.directive';

/**
 * Przycisk-komórka relacji hasOne/oneToOne dla pojedynczego wiersza: pokazuje
 * aktualnego rodzica (lub „Nie powiązano”) i pozwala go odpiąć. Zmiana
 * powiązania otwiera współdzieloną modalną wyszukiwarkę (RelationPickerModal)
 * przez RelationPickerService — dropdown w komórce byłby przycinany przez
 * kontener wirtualnego przewijania siatki. Etykieta rodzica ma podgląd rekordu
 * na hover/focus, a ikona „↗” pozwala przejść do powiązanego rekordu.
 */
@Component({
  selector: 'app-has-one-cell',
  imports: [RecordPreviewHoverDirective],
  templateUrl: './has-one-cell.html',
})
export class HasOneCell {
  relation = input.required<RelationDef>();
  rowId = input.required<string>();

  navigateToRecord = output<{ sheetName: string; rowId: string }>();

  private readonly store = inject(WorkbookStore);
  private readonly pickerService = inject(RelationPickerService);

  private readonly triggerButton = viewChild<ElementRef<HTMLButtonElement>>('triggerButton');

  protected readonly currentParentId = computed<string | null>(
    () => this.store.hasOneRelations()[this.relation().name]?.links[this.rowId()] ?? null
  );

  protected readonly currentLabel = computed<string | null>(() => {
    const parentId = this.currentParentId();
    return parentId ? this.store.labelFor(this.relation().toSheet, parentId) : null;
  });

  protected readonly targetOptions = computed<SelectOption[]>(() => {
    const toSheet = this.relation().toSheet;
    const table = this.store.tables()[toSheet];
    if (!table) return [];
    return table.order.map((id) => ({ id, label: this.store.labelFor(toSheet, id) }));
  });

  protected open(): void {
    const trigger = this.triggerButton()?.nativeElement;
    if (!trigger) return;
    this.pickerService.open({
      mode: 'hasOne',
      relationName: this.relation().name,
      sourceRowIds: [this.rowId()],
      triggerElement: trigger,
    });
  }

  protected unlink(event: Event): void {
    event.stopPropagation();
    this.store.setHasOne(this.relation().name, this.rowId(), null);
  }

  protected navigate(parentId: string): void {
    this.navigateToRecord.emit({ sheetName: this.relation().toSheet, rowId: parentId });
  }
}
