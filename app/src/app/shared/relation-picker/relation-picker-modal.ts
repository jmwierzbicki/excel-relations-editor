import { Component, ElementRef, afterRenderEffect, computed, inject, signal, viewChild } from '@angular/core';
import { WorkbookStore } from '../../core/store/workbook.store';
import type { RelationDef } from '../../schema/schema.types';
import { SHOP_SCHEMA } from '../../schema/shop-schema';
import { RecordPreview } from '../record-preview/record-preview';
import { RelationPickerService, type SelectOption } from './relation-picker.service';

/**
 * Jedyna instancja modala wyboru powiązania (hasOne/oneToOne/manyToMany/
 * bulk), hostowana raz na poziomie workbench-page. Otwierana/zamykana przez
 * `RelationPickerService`; sama wykonuje mutacje przez metody store'a.
 * Natywny `<dialog>` w konwencji modala DaisyUI — daje za darmo focus trap,
 * ESC oraz blokadę interakcji z resztą strony.
 */
@Component({
  selector: 'app-relation-picker-modal',
  imports: [RecordPreview],
  templateUrl: './relation-picker-modal.html',
})
export class RelationPickerModal {
  private readonly store = inject(WorkbookStore);
  private readonly pickerService = inject(RelationPickerService);

  private readonly dialogEl = viewChild<ElementRef<HTMLDialogElement>>('dialogEl');
  private readonly searchInputEl = viewChild<ElementRef<HTMLInputElement>>('searchInputEl');

  protected readonly request = this.pickerService.request;

  protected readonly query = signal('');
  private readonly debouncedQuery = signal('');
  private debounceHandle?: ReturnType<typeof setTimeout>;
  protected readonly activeIndex = signal(0);

  protected readonly relation = computed<RelationDef | null>(() => {
    const req = this.request();
    return req ? (SHOP_SCHEMA.relations.find((r) => r.name === req.relationName) ?? null) : null;
  });

  protected readonly title = computed<string>(() => {
    const req = this.request();
    const relation = this.relation();
    if (!req || !relation) return '';
    if (req.mode === 'select') {
      return `Wybierz: ${relation.toSheet}`;
    }
    if (req.mode === 'bulk') {
      return `Przypisz: Zaznaczono ${req.sourceRowIds.length} pozycji → ${relation.toSheet}`;
    }
    const label = this.store.labelFor(relation.fromSheet, req.sourceRowIds[0]);
    return `Przypisz: ${label} → ${relation.toSheet}`;
  });

  protected readonly targetTableEmpty = computed<boolean>(() => {
    const relation = this.relation();
    if (!relation) return true;
    const table = this.store.tables()[relation.toSheet];
    return !table || table.order.length === 0;
  });

  protected readonly currentParentId = computed<string | null>(() => {
    const req = this.request();
    const relation = this.relation();
    if (!req || !relation) return null;
    if (req.mode === 'select') {
      if (relation.type === 'manyToMany') return null;
      return req.selection?.selectedIds[0] ?? null;
    }
    if (req.mode !== 'hasOne') return null;
    return this.store.hasOneRelations()[relation.name]?.links[req.sourceRowIds[0]] ?? null;
  });

  protected readonly linkedIds = computed<ReadonlySet<string>>(() => {
    const req = this.request();
    const relation = this.relation();
    if (!req || !relation) return new Set<string>();
    if (req.mode === 'select') {
      if (relation.type !== 'manyToMany') return new Set<string>();
      return new Set(req.selection?.selectedIds ?? []);
    }
    if (req.mode !== 'manyToMany') return new Set<string>();
    return new Set(this.store.manyToManyRelations()[relation.name]?.fromToSet[req.sourceRowIds[0]] ?? []);
  });

  /** Czy w bieżącym żądaniu lista celów pokazuje zaznaczenie wieloelementowe (checkmarki + „Gotowe”). */
  protected readonly isMultiSelectUi = computed<boolean>(() => {
    const req = this.request();
    const relation = this.relation();
    if (!req || !relation) return false;
    return req.mode === 'manyToMany' || (req.mode === 'select' && relation.type === 'manyToMany');
  });

  private readonly allOptions = computed<SelectOption[]>(() => {
    const relation = this.relation();
    if (!relation) return [];
    const table = this.store.tables()[relation.toSheet];
    if (!table) return [];
    return table.order.map((id) => ({ id, label: this.store.labelFor(relation.toSheet, id) }));
  });

  protected readonly filteredOptions = computed<SelectOption[]>(() => {
    const q = this.debouncedQuery().trim().toLowerCase();
    const opts = this.allOptions();
    if (!q) return opts;
    return opts.filter((option) => option.label.toLowerCase().includes(q));
  });

  /** Opcja aktualnie podświetlona klawiaturą (ArrowUp/Down) lub najechana myszą — zasila panel podglądu. */
  protected readonly highlightedOption = computed<SelectOption | null>(() => {
    return this.filteredOptions()[this.activeIndex()] ?? null;
  });

  constructor() {
    // Otwiera natywny dialog i ustawia autofokus dopiero, gdy DOM (w tym pole
    // wyszukiwania) jest już wyrenderowany dla nowego żądania.
    afterRenderEffect(() => {
      const req = this.request();
      const dialog = this.dialogEl()?.nativeElement;
      if (!dialog || !req || dialog.open) return;
      this.query.set('');
      this.debouncedQuery.set('');
      this.activeIndex.set(0);
      dialog.showModal();
      this.searchInputEl()?.nativeElement.focus();
    });
  }

  protected onQueryInput(value: string): void {
    this.query.set(value);
    clearTimeout(this.debounceHandle);
    this.debounceHandle = setTimeout(() => {
      this.debouncedQuery.set(value);
      this.activeIndex.set(0);
    }, 200);
  }

  protected onKeydown(event: KeyboardEvent): void {
    const options = this.filteredOptions();
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      this.activeIndex.update((i) => Math.min(i + 1, options.length - 1));
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      this.activeIndex.update((i) => Math.max(i - 1, 0));
    } else if (event.key === 'Enter') {
      event.preventDefault();
      const option = options[this.activeIndex()];
      if (option) this.choose(option);
    }
  }

  protected choose(option: SelectOption): void {
    const req = this.request();
    const relation = this.relation();
    if (!req || !relation) return;

    if (req.mode === 'select') {
      // Tryb wyboru bez zapisu do store'a — wynik trafia tylko do wywołującego.
      if (relation.type === 'manyToMany') {
        const current = req.selection?.selectedIds ?? [];
        const next = current.includes(option.id)
          ? current.filter((id) => id !== option.id)
          : [...current, option.id];
        req.selection?.onChange(next);
      } else {
        req.selection?.onChange([option.id]);
        this.finish();
      }
      return;
    }

    if (req.mode === 'manyToMany') {
      // Wiele-do-wielu: każdy wybór aplikowany natychmiast, modal zostaje otwarty.
      if (this.linkedIds().has(option.id)) {
        this.store.unlinkManyToMany(relation.name, req.sourceRowIds[0], option.id);
      } else {
        this.store.linkManyToMany(relation.name, req.sourceRowIds[0], option.id);
      }
      return;
    }

    if (req.mode === 'bulk') {
      this.store.bulkSetHasOne(relation.name, req.sourceRowIds, option.id);
    } else {
      this.store.setHasOne(relation.name, req.sourceRowIds[0], option.id);
    }
    req.onPicked?.(option.id);
    this.finish();
  }

  protected unlink(): void {
    const req = this.request();
    const relation = this.relation();
    if (!req || !relation) return;
    if (req.mode === 'select') {
      req.selection?.onChange([]);
    } else {
      this.store.setHasOne(relation.name, req.sourceRowIds[0], null);
    }
    this.finish();
  }

  /** Zamyka natywny dialog programowo — właściwe czyszczenie stanu i przywrócenie
   * fokusu dzieje się jednolicie w `onDialogClose` (event `close` dialogu). */
  protected finish(): void {
    this.dialogEl()?.nativeElement.close();
  }

  /** Odpala się dla KAŻDEGO zamknięcia natywnego dialogu: ESC, backdrop, X,
   * „Anuluj”/„Gotowe” oraz programowego `finish()` — jedno miejsce na
   * czyszczenie stanu żądania i zwrot fokusu do przycisku-triggera (UX-MUST 3). */
  protected onDialogClose(): void {
    const req = this.request();
    this.pickerService.close();
    req?.triggerElement.focus();
  }
}
