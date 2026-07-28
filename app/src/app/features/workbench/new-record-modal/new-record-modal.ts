import { Component, ElementRef, afterRenderEffect, computed, inject, input, output, signal, viewChild } from '@angular/core';
import { WorkbookStore } from '../../../core/store/workbook.store';
import type { CellValue } from '../../../core/model/workbook-state.types';
import type { RelationDef, TableDef } from '../../../schema/schema.types';
import { SHOP_SCHEMA } from '../../../schema/shop-schema';
import { RelationPickerService, type SelectOption } from '../../../shared/relation-picker/relation-picker.service';

/**
 * Modal tworzenia nowego rekordu w arkuszu `sheetName` (`null` = zamknięty).
 * Pola treści w kolejności schematu + kontrolki relacji (fromSheet === sheetName)
 * reużywające współdzielony RelationPickerModal w trybie 'select' — wybór jest
 * lokalny (PENDING) aż do zatwierdzenia, żeby nie mutować store'a dla wiersza,
 * który jeszcze nie istnieje. Zapis: JEDNO wywołanie `store.createRow` z treścią
 * i relacjami naraz (jeden wpis undo). Walidacja jest celowo nieblokująca —
 * pusty rekord i nieustawione relacje trafiają do Szuflady problemów.
 */
@Component({
  selector: 'app-new-record-modal',
  imports: [],
  templateUrl: './new-record-modal.html',
})
export class NewRecordModal {
  sheetName = input<string | null>(null);
  closed = output<void>();
  /** Emitowane po pomyślnym utworzeniu rekordu — id nowego wiersza, żeby rodzic mógł przewinąć/podświetlić go w siatce. */
  created = output<string>();

  private readonly store = inject(WorkbookStore);
  private readonly pickerService = inject(RelationPickerService);

  private readonly dialogEl = viewChild<ElementRef<HTMLDialogElement>>('dialogEl');
  private readonly firstFieldEl = viewChild<ElementRef<HTMLInputElement>>('firstFieldEl');
  /** Element, do którego wraca fokus po zamknięciu (brak triggera w kontrakcie wejść — łapiemy go sami przy otwarciu). */
  private lastTrigger: HTMLElement | null = null;

  protected readonly content = signal<Record<string, CellValue>>({});
  protected readonly pendingRelations = signal<Record<string, string[]>>({});
  protected readonly confirmEmptyArmed = signal(false);
  protected readonly duplicateMatch = signal<{ id: string; label: string } | null>(null);
  protected readonly toastMessage = signal<string | null>(null);
  private toastTimeoutId: ReturnType<typeof setTimeout> | null = null;

  protected readonly tableDef = computed<TableDef | null>(() => {
    const sheet = this.sheetName();
    return SHOP_SCHEMA.tables.find((t) => t.sheetName === sheet) ?? null;
  });

  protected readonly relationsForSheet = computed<RelationDef[]>(() => {
    const sheet = this.sheetName();
    if (!sheet) return [];
    return SHOP_SCHEMA.relations.filter((r) => r.fromSheet === sheet);
  });

  protected readonly isEmpty = computed<boolean>(() => {
    const content = this.content();
    return Object.values(content).every((v) => v === undefined || v === null || String(v).trim() === '');
  });

  constructor() {
    // Otwiera natywny dialog i resetuje formularz dopiero, gdy DOM (w tym
    // pierwsze pole treści) jest już wyrenderowany dla nowego arkusza.
    afterRenderEffect(() => {
      const sheet = this.sheetName();
      const dialog = this.dialogEl()?.nativeElement;
      if (!dialog) return;
      if (sheet && !dialog.open) {
        this.resetForm();
        this.lastTrigger = document.activeElement as HTMLElement | null;
        dialog.showModal();
        this.firstFieldEl()?.nativeElement.focus();
      } else if (!sheet && dialog.open) {
        dialog.close();
      }
    });
  }

  private resetForm(): void {
    this.content.set({});
    this.pendingRelations.set({});
    this.confirmEmptyArmed.set(false);
    this.duplicateMatch.set(null);
  }

  protected onFieldInput(column: string, value: string): void {
    this.content.update((c) => ({ ...c, [column]: value }));
    this.duplicateMatch.set(null);
  }

  protected selectedIdsFor(relation: RelationDef): string[] {
    return this.pendingRelations()[relation.name] ?? [];
  }

  protected selectedOptionsFor(relation: RelationDef): SelectOption[] {
    return this.selectedIdsFor(relation).map((id) => ({ id, label: this.store.labelFor(relation.toSheet, id) }));
  }

  protected targetEmpty(relation: RelationDef): boolean {
    const table = this.store.tables()[relation.toSheet];
    return !table || table.order.length === 0;
  }

  /** Otwiera współdzielony picker w trybie 'select' — bez zapisu do store'a, wynik trafia do `pendingRelations`. */
  protected openRelationPicker(relation: RelationDef, event: Event): void {
    const trigger = event.currentTarget as HTMLElement;
    this.pickerService.open({
      mode: 'select',
      relationName: relation.name,
      sourceRowIds: [],
      triggerElement: trigger,
      selection: {
        selectedIds: this.selectedIdsFor(relation),
        onChange: (ids) => {
          this.pendingRelations.update((pr) => ({ ...pr, [relation.name]: ids }));
        },
      },
    });
  }

  protected removeRelationOption(relation: RelationDef, id: string): void {
    this.pendingRelations.update((pr) => ({
      ...pr,
      [relation.name]: (pr[relation.name] ?? []).filter((existing) => existing !== id),
    }));
  }

  protected onSubmit(): void {
    const sheet = this.sheetName();
    if (!sheet) return;

    if (this.isEmpty() && !this.confirmEmptyArmed()) {
      // Pierwsze kliknięcie na pustym formularzu tylko pokazuje ostrzeżenie — nigdy twardy blok.
      this.confirmEmptyArmed.set(true);
      return;
    }

    if (!this.duplicateMatch()) {
      const dup = this.store.findDuplicate(sheet, this.content());
      if (dup) {
        this.duplicateMatch.set(dup);
        return;
      }
    }

    this.createRecord(sheet);
  }

  protected forceCreate(): void {
    const sheet = this.sheetName();
    if (!sheet) return;
    this.createRecord(sheet);
  }

  protected editAgain(): void {
    this.duplicateMatch.set(null);
  }

  private createRecord(sheet: string): void {
    const relations: { hasOne?: Record<string, string>; manyToMany?: Record<string, string[]> } = {};
    for (const relation of this.relationsForSheet()) {
      const ids = this.pendingRelations()[relation.name] ?? [];
      if (ids.length === 0) continue;
      if (relation.type === 'manyToMany') {
        relations.manyToMany = { ...relations.manyToMany, [relation.name]: ids };
      } else {
        relations.hasOne = { ...relations.hasOne, [relation.name]: ids[0] };
      }
    }

    // JEDNO wywołanie createRow (treść + relacje naraz) => jeden wpis undo.
    const rowId = this.store.createRow(sheet, this.content(), relations);
    const label = this.store.labelFor(sheet, rowId);
    this.showToast(`Dodano rekord: ${label}`);
    this.created.emit(rowId);
    this.dialogEl()?.nativeElement.close();
  }

  private showToast(message: string): void {
    this.toastMessage.set(message);
    if (this.toastTimeoutId) clearTimeout(this.toastTimeoutId);
    this.toastTimeoutId = setTimeout(() => this.toastMessage.set(null), 6000);
  }

  protected dismissToast(): void {
    if (this.toastTimeoutId) clearTimeout(this.toastTimeoutId);
    this.toastTimeoutId = null;
    this.toastMessage.set(null);
  }

  /** Odpala się dla KAŻDEGO zamknięcia dialogu (ESC, backdrop, „Anuluj”, zapis) — jedno miejsce na powiadomienie rodzica i zwrot fokusu. */
  protected onDialogClose(): void {
    this.closed.emit();
    this.lastTrigger?.focus();
    this.lastTrigger = null;
  }
}
