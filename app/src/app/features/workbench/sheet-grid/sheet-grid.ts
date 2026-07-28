import { ScrollingModule, CdkVirtualScrollViewport } from '@angular/cdk/scrolling';
import { CdkAutoSizeVirtualScroll } from '@angular/cdk-experimental/scrolling';
import { Component, computed, effect, inject, input, output, signal, viewChild } from '@angular/core';
import { WorkbookStore } from '../../../core/store/workbook.store';
import type { CellValue, RowRecord } from '../../../core/model/workbook-state.types';
import type { RelationDef, TableDef } from '../../../schema/schema.types';
import type { Issue } from '../../../core/validation/validation.types';
import { SHOP_SCHEMA } from '../../../schema/shop-schema';
import { RelationPickerService } from '../../../shared/relation-picker/relation-picker.service';
import { HasOneCell } from '../has-one-cell/has-one-cell';
import { ManyToManyCell } from '../many-to-many-cell/many-to-many-cell';

type GridColumn =
  | { kind: 'content'; header: string }
  | { kind: 'hasOne'; header: string; relation: RelationDef }
  | { kind: 'manyToMany'; header: string; relation: RelationDef };

function formatCellValue(value: CellValue): string {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) return value.toLocaleDateString('pl-PL');
  return String(value);
}

type Density = 'compact' | 'comfortable';

const DENSITY_STORAGE_KEY = 'xr-density';

function hiddenColsStorageKey(sheetName: string): string {
  return `xr-hidden-cols:${sheetName}`;
}

/**
 * Siatka wierszy jednego arkusza z wirtualnym przewijaniem: kolumny treści
 * tylko-do-odczytu + kolumny relacji wychodzących z tego arkusza (fromSheet),
 * zaznaczanie wierszy i pasek akcji zbiorczych.
 */
@Component({
  selector: 'app-sheet-grid',
  imports: [ScrollingModule, CdkAutoSizeVirtualScroll, HasOneCell, ManyToManyCell],
  templateUrl: './sheet-grid.html',
})
export class SheetGrid {
  sheetName = input.required<string>();

  /** Emitowane po kliknięciu „+ Nowy rekord” — rodzic otwiera modal tworzenia rekordu dla aktywnego arkusza. */
  newRecord = output<void>();

  /** Emitowane po kliknięciu docelowego rekordu w komórce relacji (hasOne/manyToMany) — rodzic nawiguje do arkusza docelowego. */
  navigateToRecord = output<{ sheetName: string; rowId: string }>();

  private readonly store = inject(WorkbookStore);
  private readonly pickerService = inject(RelationPickerService);
  private readonly viewport = viewChild(CdkVirtualScrollViewport);

  protected readonly tableDef = computed<TableDef | undefined>(() =>
    SHOP_SCHEMA.tables.find((t) => t.sheetName === this.sheetName())
  );

  protected readonly rows = computed<RowRecord[]>(() => {
    const table = this.store.tables()[this.sheetName()];
    if (!table) return [];
    return table.order.map((id) => table.rows[id]).filter((row): row is RowRecord => !!row);
  });

  private readonly outgoingRelations = computed<RelationDef[]>(() =>
    SHOP_SCHEMA.relations.filter((r) => r.fromSheet === this.sheetName())
  );

  protected readonly hasOneRelations = computed<RelationDef[]>(() =>
    this.outgoingRelations().filter((r) => r.type === 'hasOne' || r.type === 'oneToOne')
  );

  protected readonly manyToManyRelations = computed<RelationDef[]>(() =>
    this.outgoingRelations().filter((r) => r.type === 'manyToMany')
  );

  protected readonly columns = computed<GridColumn[]>(() => [
    ...(this.tableDef()?.contentColumns ?? []).map((header): GridColumn => ({ kind: 'content', header })),
    ...this.hasOneRelations().map((relation): GridColumn => ({ kind: 'hasOne', header: relation.toSheet, relation })),
    ...this.manyToManyRelations().map(
      (relation): GridColumn => ({ kind: 'manyToMany', header: relation.toSheet, relation })
    ),
  ]);

  protected readonly hiddenColumns = signal<ReadonlySet<string>>(new Set());

  /** Kolumny do wyrenderowania: relacje zawsze widoczne, kolumny treści filtrowane wg preferencji użytkownika. */
  protected readonly visibleColumns = computed<GridColumn[]>(() =>
    this.columns().filter((column) => column.kind !== 'content' || !this.hiddenColumns().has(column.header))
  );

  protected readonly searchTerm = signal('');

  /** Filtry per kolumna (treść lub relacja), klucz = `${kind}:${header}`; resetowane przy zmianie arkusza. */
  protected readonly columnFilters = signal<Record<string, string>>({});

  protected readonly hasActiveColumnFilters = computed(() => Object.keys(this.columnFilters()).length > 0);

  /** Wiersze przefiltrowane wg globalnego wyszukiwania (kolumny treści) ORAZ wszystkich aktywnych filtrów kolumn. */
  protected readonly filteredRows = computed<RowRecord[]>(() => {
    const term = this.searchTerm().trim().toLowerCase();
    const contentColumns = this.tableDef()?.contentColumns ?? [];
    const filters = this.columnFilters();
    const activeFilters = this.columns()
      .map((column) => ({ column, value: (filters[this.columnFilterKey(column)] ?? '').trim().toLowerCase() }))
      .filter((entry) => entry.value !== '');

    return this.rows().filter((row) => {
      if (term && !contentColumns.some((column) => this.formatCell(row.content[column]).toLowerCase().includes(term))) {
        return false;
      }
      return activeFilters.every((entry) => this.rowMatchesColumnFilter(row, entry.column, entry.value));
    });
  });

  private columnFilterKey(column: GridColumn): string {
    return `${column.kind}:${column.header}`;
  }

  private rowMatchesColumnFilter(row: RowRecord, column: GridColumn, value: string): boolean {
    if (column.kind === 'content') {
      return this.formatCell(row.content[column.header]).toLowerCase().includes(value);
    }
    if (column.kind === 'hasOne') {
      const parentId = this.store.hasOneRelations()[column.relation.name]?.links[row.id];
      return !!parentId && this.store.labelFor(column.relation.toSheet, parentId).toLowerCase().includes(value);
    }
    const linkedIds = this.store.manyToManyRelations()[column.relation.name]?.fromToSet[row.id] ?? [];
    return linkedIds.some((id) => this.store.labelFor(column.relation.toSheet, id).toLowerCase().includes(value));
  }

  protected columnFilterValue(column: GridColumn): string {
    return this.columnFilters()[this.columnFilterKey(column)] ?? '';
  }

  protected onColumnFilterInput(column: GridColumn, value: string): void {
    const next = { ...this.columnFilters() };
    const key = this.columnFilterKey(column);
    if (value) next[key] = value;
    else delete next[key];
    this.columnFilters.set(next);
  }

  protected clearColumnFilter(column: GridColumn): void {
    this.onColumnFilterInput(column, '');
  }

  protected clearAllColumnFilters(): void {
    this.columnFilters.set({});
  }

  /** Ustawia filtr kolumny treści na wartość klikniętej komórki (przycisk lejka przy komórce). */
  protected filterByCellValue(column: string, value: string): void {
    this.onColumnFilterInput({ kind: 'content', header: column }, value);
  }

  /** Problemy z `store.issues()` pogrupowane po wierszu bieżącego arkusza (klucz = rowId). */
  protected readonly issuesByRow = computed<Map<string, Issue[]>>(() => {
    const map = new Map<string, Issue[]>();
    const sheet = this.sheetName();
    for (const issue of this.store.issues()) {
      if (issue.sheet !== sheet || !issue.rowId) continue;
      const list = map.get(issue.rowId) ?? [];
      list.push(issue);
      map.set(issue.rowId, list);
    }
    return map;
  });

  protected rowIssues(rowId: string): Issue[] {
    return this.issuesByRow().get(rowId) ?? [];
  }

  /** Klasa lewego obramowania wiersza — czerwona przy błędzie, żółta gdy tylko ostrzeżenia, brak gdy brak problemów. */
  protected rowIssueBorderClass(rowId: string): string {
    const issues = this.rowIssues(rowId);
    if (issues.length === 0) return '';
    return issues.some((issue) => issue.severity === 'error') ? 'border-l-2 border-l-error' : 'border-l-2 border-l-warning';
  }

  protected rowIssueStatusClass(rowId: string): string {
    return this.rowIssues(rowId).some((issue) => issue.severity === 'error') ? 'status-error' : 'status-warning';
  }

  /** Treść dymka statusu: do 3 komunikatów, przy większej liczbie — skrót „… i N innych”. */
  protected rowIssueTooltip(rowId: string): string {
    const issues = this.rowIssues(rowId);
    const messages = issues.slice(0, 3).map((issue) => issue.message);
    if (issues.length > 3) messages.push(`… i ${issues.length - 3} innych`);
    return messages.join('\n');
  }

  protected readonly density = signal<Density>(SheetGrid.loadDensity());

  protected readonly selected = signal<ReadonlySet<string>>(new Set());
  protected readonly allSelected = computed(
    () => this.rows().length > 0 && this.rows().every((row) => this.selected().has(row.id))
  );

  protected readonly highlightedRowId = signal<string | null>(null);
  private highlightTimer?: ReturnType<typeof setTimeout>;

  /** Komórka treści aktualnie edytowana inline (`null` = brak edycji). */
  protected readonly editingCell = signal<{ rowId: string; column: string } | null>(null);
  protected readonly editingValue = signal('');

  /** Wiersz, dla którego otwarty jest modal potwierdzenia usunięcia (`null` = zamknięty). */
  protected readonly deleteTarget = signal<RowRecord | null>(null);
  protected readonly deleteTargetLabel = computed(() => {
    const row = this.deleteTarget();
    return row ? this.store.labelFor(this.sheetName(), row.id) : '';
  });
  protected readonly deleteDependentsCount = computed(() => {
    const row = this.deleteTarget();
    return row ? this.store.dependentsCount(this.sheetName(), row.id) : 0;
  });

  /** Nieblokujące ostrzeżenie (np. wykryty duplikat po edycji) — lokalny odpowiednik toastu z workbench-page. */
  protected readonly warningMessage = signal<string | null>(null);
  private warningTimer?: ReturnType<typeof setTimeout>;

  /** Poziome przewinięcie viewportu (px) — nagłówek jest poza viewportem, więc synchronizujemy go transformem. */
  protected readonly headerScrollLeftPx = signal(0);

  constructor() {
    // Reset zaznaczenia, filtrów kolumn i wczytanie preferencji widoczności kolumn przy zmianie aktywnego arkusza.
    effect(() => {
      const sheet = this.sheetName();
      this.selected.set(new Set());
      this.hiddenColumns.set(SheetGrid.loadHiddenColumns(sheet));
      this.columnFilters.set({});

      // Zmiana arkusza może wymieniać zawartość viewportu — resetujemy poziome przewinięcie nagłówka.
      const viewport = this.viewport();
      if (viewport) viewport.elementRef.nativeElement.scrollLeft = 0;
      this.headerScrollLeftPx.set(0);
    });

    // Synchronizacja poziomego przewinięcia nagłówka z viewportem (nagłówek renderowany poza cdk-virtual-scroll-viewport).
    effect((onCleanup) => {
      const viewport = this.viewport();
      if (!viewport) return;

      const element = viewport.elementRef.nativeElement;
      const updateHeaderScroll = () => this.headerScrollLeftPx.set(element.scrollLeft);
      updateHeaderScroll();

      // elementScrolled() emituje poza strefą Angulara — zdarzenia scroll nie wymagają dodatkowej detekcji zmian dla samego DOM-u.
      const subscription = viewport.elementScrolled().subscribe(updateHeaderScroll);
      onCleanup(() => subscription.unsubscribe());
    });
  }

  protected formatCell(value: CellValue): string {
    return formatCellValue(value);
  }

  protected onSearchInput(value: string): void {
    this.searchTerm.set(value);
  }

  protected clearSearch(): void {
    this.searchTerm.set('');
  }

  /** Czy wiersz został utworzony w tej aplikacji (jeszcze poza plikiem Excel) — do odznaki „Nowy”. */
  protected isNewRow(rowId: string): boolean {
    return !!this.store.sessionCreatedIds()[rowId];
  }

  /** Szerokość kolumny wg podpowiedzi schematu (tylko kolumny treści); kolumny relacji mają stałą szerokość. */
  protected columnWidthClass(column: GridColumn): string {
    if (column.kind !== 'content') return 'w-56';
    const hint = this.tableDef()?.columnHints?.[column.header];
    if (hint === 'short') return 'w-28';
    if (hint === 'long') return 'w-80';
    return 'w-56';
  }

  protected rowPaddingClass(): string {
    return this.density() === 'compact' ? 'py-1 text-xs' : 'py-2';
  }

  protected toggleDensity(): void {
    const next: Density = this.density() === 'compact' ? 'comfortable' : 'compact';
    this.density.set(next);
    try {
      localStorage.setItem(DENSITY_STORAGE_KEY, next);
    } catch {
      // localStorage niedostępny (np. tryb prywatny) — pomijamy zapamiętanie.
    }
  }

  protected toggleColumnVisibility(header: string, visible: boolean): void {
    const next = new Set(this.hiddenColumns());
    if (visible) next.delete(header);
    else next.add(header);
    this.hiddenColumns.set(next);
    SheetGrid.saveHiddenColumns(this.sheetName(), next);
  }

  protected resetColumnVisibility(): void {
    this.hiddenColumns.set(new Set());
    SheetGrid.saveHiddenColumns(this.sheetName(), new Set());
  }

  /** Wywołane przy focusie dowolnego elementu w wierszu — utrzymuje wiersz w widocznym obszarze przy nawigacji Tab. */
  protected onRowFocusIn(event: FocusEvent): void {
    (event.currentTarget as HTMLElement).scrollIntoView({ block: 'nearest' });
  }

  protected isEditing(rowId: string, column: string): boolean {
    const editing = this.editingCell();
    return !!editing && editing.rowId === rowId && editing.column === column;
  }

  /** Rozpoczyna edycję komórki treści: klik albo Enter na skupionej komórce. */
  protected startEdit(row: RowRecord, column: string): void {
    this.editingCell.set({ rowId: row.id, column });
    this.editingValue.set(this.formatCell(row.content[column]));
  }

  protected onEditInput(value: string): void {
    this.editingValue.set(value);
  }

  protected cancelEdit(): void {
    this.editingCell.set(null);
  }

  /** Zatwierdza edycję: JEDEN zapis do store (blur/Enter), potem sprawdzenie duplikatu treści wiersza. */
  protected commitEdit(row: RowRecord, column: string): void {
    const editing = this.editingCell();
    if (!editing || editing.rowId !== row.id || editing.column !== column) return;
    this.editingCell.set(null);

    const value = this.parseEditValue(this.editingValue(), row.content[column]);
    if (value === (row.content[column] ?? null)) return;

    this.store.updateCell(this.sheetName(), row.id, column, value);

    const updatedContent = { ...row.content, [column]: value };
    const duplicate = this.store.findDuplicate(this.sheetName(), updatedContent);
    if (duplicate && duplicate.id !== row.id) {
      this.showWarning(`Uwaga: rekord wygląda identycznie jak ${duplicate.label}`);
    }
  }

  /** Próbuje zachować typ oryginalnej wartości (liczba/logiczna) przy konwersji z tekstu wpisanego w polu. */
  private parseEditValue(raw: string, original: CellValue): CellValue {
    const trimmed = raw.trim();
    if (trimmed === '') return null;
    if (typeof original === 'number') {
      const parsed = Number(trimmed.replace(',', '.'));
      return Number.isNaN(parsed) ? raw : parsed;
    }
    if (typeof original === 'boolean') {
      return trimmed.toLowerCase() === 'true' || trimmed === '1';
    }
    return raw;
  }

  protected openDeleteConfirm(row: RowRecord): void {
    this.deleteTarget.set(row);
  }

  protected cancelDelete(): void {
    this.deleteTarget.set(null);
  }

  protected confirmDelete(): void {
    const row = this.deleteTarget();
    if (!row) return;
    this.store.deleteRow(this.sheetName(), row.id);
    this.deleteTarget.set(null);
  }

  private showWarning(message: string): void {
    this.warningMessage.set(message);
    clearTimeout(this.warningTimer);
    this.warningTimer = setTimeout(() => this.warningMessage.set(null), 6000);
  }

  protected dismissWarning(): void {
    clearTimeout(this.warningTimer);
    this.warningMessage.set(null);
  }

  private static loadDensity(): Density {
    try {
      return localStorage.getItem(DENSITY_STORAGE_KEY) === 'compact' ? 'compact' : 'comfortable';
    } catch {
      return 'comfortable';
    }
  }

  private static loadHiddenColumns(sheetName: string): Set<string> {
    try {
      const raw = localStorage.getItem(hiddenColsStorageKey(sheetName));
      if (!raw) return new Set();
      const parsed: unknown = JSON.parse(raw);
      return Array.isArray(parsed) ? new Set(parsed.filter((v): v is string => typeof v === 'string')) : new Set();
    } catch {
      return new Set();
    }
  }

  private static saveHiddenColumns(sheetName: string, hidden: ReadonlySet<string>): void {
    try {
      localStorage.setItem(hiddenColsStorageKey(sheetName), JSON.stringify(Array.from(hidden)));
    } catch {
      // localStorage niedostępny (np. tryb prywatny) — pomijamy zapamiętanie.
    }
  }

  protected trackByRowId(_index: number, row: RowRecord): string {
    return row.id;
  }

  /**
   * Klasa tła wiersza: podświetlenie (przewinięcie z szuflady problemów) ma
   * priorytet nad zebrą. Zebra liczona po indeksie danych (nie CSS nth-child),
   * bo wirtualne przewijanie recykluje węzły DOM i nth-child nie odpowiadałby
   * parzystości wiersza w danych.
   */
  protected rowStateClass(rowId: string, index: number): string {
    if (this.highlightedRowId() === rowId) return 'bg-warning/30';
    return index % 2 === 1 ? 'bg-base-200/40' : '';
  }

  protected toggleRow(rowId: string, checked: boolean): void {
    const next = new Set(this.selected());
    if (checked) next.add(rowId);
    else next.delete(rowId);
    this.selected.set(next);
  }

  protected toggleAll(checked: boolean): void {
    this.selected.set(checked ? new Set(this.rows().map((row) => row.id)) : new Set());
  }

  protected clearSelection(): void {
    this.selected.set(new Set());
  }

  protected openBulkPicker(relation: RelationDef, event: Event): void {
    const childIds = Array.from(this.selected());
    if (childIds.length === 0) return;
    const trigger = event.currentTarget as HTMLElement;
    this.pickerService.open({
      mode: 'bulk',
      relationName: relation.name,
      sourceRowIds: childIds,
      triggerElement: trigger,
      onPicked: () => this.clearSelection(),
    });
  }

  private static readonly DEFAULT_ROW_HEIGHT_PX = 48;

  /** Przewija do wiersza i podświetla go chwilowo (użycie przez szufladę problemów). */
  scrollToRow(rowId: string): void {
    // Czyścimy filtr wyszukiwania — wiersz mógłby być odfiltrowany i niewidoczny w viewporcie.
    this.searchTerm.set('');
    const index = this.filteredRows().findIndex((row) => row.id === rowId);
    if (index < 0) return;

    this.highlightedRowId.set(rowId);
    clearTimeout(this.highlightTimer);
    this.highlightTimer = setTimeout(() => this.highlightedRowId.set(null), 4000);

    const viewport = this.viewport();
    if (!viewport) return;

    // ponytail: autosize nie wspiera scrollToIndex — offset estymowany + scrollIntoView domyka precyzję
    const estimatedOffset = index * this.estimateRowHeight(viewport);
    viewport.scrollToOffset(estimatedOffset);

    requestAnimationFrame(() => {
      if (this.focusRowElement(viewport, rowId)) return;

      // Oszacowanie chybiło (wiersz poza zbuforowanym zakresem) — jedna korekta na
      // podstawie różnicy między oczekiwanym a rzeczywistym offsetem, potem ponowna próba.
      const actualOffset = viewport.measureScrollOffset();
      const correction = estimatedOffset - actualOffset;
      viewport.scrollToOffset(estimatedOffset + correction);

      requestAnimationFrame(() => {
        this.focusRowElement(viewport, rowId);
      });
    });
  }

  /** Średnia wysokość aktualnie wyrenderowanych wierszy albo stałe oszacowanie awaryjne. */
  private estimateRowHeight(viewport: CdkVirtualScrollViewport): number {
    const range = viewport.getRenderedRange();
    const renderedCount = range.end - range.start;
    if (renderedCount <= 0) return SheetGrid.DEFAULT_ROW_HEIGHT_PX;
    const renderedSize = viewport.measureRenderedContentSize();
    return renderedSize > 0 ? renderedSize / renderedCount : SheetGrid.DEFAULT_ROW_HEIGHT_PX;
  }

  /** Szuka wyrenderowanego elementu wiersza po `data-row-id` i domyka precyzyjnie scroll. */
  private focusRowElement(viewport: CdkVirtualScrollViewport, rowId: string): boolean {
    const element = viewport.elementRef.nativeElement.querySelector(`[data-row-id="${rowId}"]`);
    if (!element) return false;
    element.scrollIntoView({ block: 'center', behavior: 'smooth' });
    return true;
  }
}
