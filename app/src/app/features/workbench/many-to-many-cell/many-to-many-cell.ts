import { Component, ElementRef, computed, inject, input, output, viewChild } from '@angular/core';
import { WorkbookStore } from '../../../core/store/workbook.store';
import type { RelationDef } from '../../../schema/schema.types';
import { RelationPickerService, type SelectOption } from '../../../shared/relation-picker/relation-picker.service';
import { RecordPreviewHoverDirective } from '../../../shared/record-preview/record-preview-hover.directive';

/**
 * Kontrolka relacji manyToMany dla pojedynczego wiersza: chipsy z aktualnymi
 * powiązaniami (z możliwością usunięcia i podglądem/przejściem do rekordu na
 * hover/focus) + przycisk „+ dodaj”, który otwiera współdzieloną modalną
 * wyszukiwarkę (RelationPickerModal) przez RelationPickerService.
 */
@Component({
  selector: 'app-many-to-many-cell',
  imports: [RecordPreviewHoverDirective],
  templateUrl: './many-to-many-cell.html',
})
export class ManyToManyCell {
  relation = input.required<RelationDef>();
  rowId = input.required<string>();

  navigateToRecord = output<{ sheetName: string; rowId: string }>();

  private readonly store = inject(WorkbookStore);
  private readonly pickerService = inject(RelationPickerService);

  private readonly triggerButton = viewChild<ElementRef<HTMLButtonElement>>('triggerButton');

  private readonly linkedIds = computed<string[]>(
    () => this.store.manyToManyRelations()[this.relation().name]?.fromToSet[this.rowId()] ?? []
  );

  protected readonly linkedOptions = computed<SelectOption[]>(() => {
    const toSheet = this.relation().toSheet;
    return this.linkedIds().map((id) => ({ id, label: this.store.labelFor(toSheet, id) }));
  });

  protected readonly targetTableEmpty = computed<boolean>(() => {
    const table = this.store.tables()[this.relation().toSheet];
    return !table || table.order.length === 0;
  });

  protected open(): void {
    const trigger = this.triggerButton()?.nativeElement;
    if (!trigger) return;
    this.pickerService.open({
      mode: 'manyToMany',
      relationName: this.relation().name,
      sourceRowIds: [this.rowId()],
      triggerElement: trigger,
    });
  }

  protected remove(toId: string): void {
    this.store.unlinkManyToMany(this.relation().name, this.rowId(), toId);
  }
}
