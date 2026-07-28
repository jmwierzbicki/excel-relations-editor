import { Component, HostListener, computed, effect, inject, signal, viewChild } from '@angular/core';
import { WorkbookStore } from '../../../core/store/workbook.store';
import type { Issue } from '../../../core/validation/validation.types';
import { SHOP_SCHEMA } from '../../../schema/shop-schema';
import { RelationPickerModal } from '../../../shared/relation-picker/relation-picker-modal';
import { AutoMatchReviewModal } from '../auto-match-review-modal/auto-match-review-modal';
import { ExportModal } from '../export-modal/export-modal';
import { IssuesDrawer } from '../issues-drawer/issues-drawer';
import { NewRecordModal } from '../new-record-modal/new-record-modal';
import { OnboardingOverlay } from '../onboarding-overlay/onboarding-overlay';
import { SheetGrid } from '../sheet-grid/sheet-grid';

interface TabIssueCount {
  errors: number;
  warnings: number;
}

/** Wpis stosu nawigacji cross-sheet — arkusz, do którego wraca „← Wróć”. */
interface NavStackEntry {
  sheetName: string;
  label: string;
}

/** Maksymalna liczba wpisów pamiętanych na stosie nawigacji. */
const NAV_STACK_LIMIT = 20;

/**
 * Ekran roboczy: zakładki arkuszy + wysuwana szuflada problemów + pasek
 * górny (nazwa pliku, undo, eksport). Otwiera szufladę problemów od razu po
 * wejściu (raport zdrowia pliku).
 */
@Component({
  selector: 'app-workbench-page',
  imports: [
    SheetGrid,
    IssuesDrawer,
    ExportModal,
    RelationPickerModal,
    NewRecordModal,
    AutoMatchReviewModal,
    OnboardingOverlay,
  ],
  templateUrl: './workbench-page.html',
})
export class WorkbenchPage {
  protected readonly store = inject(WorkbookStore);
  protected readonly sheets = SHOP_SCHEMA.tables.map((t) => t.sheetName);

  protected readonly activeSheet = signal(this.sheets[0]);
  protected readonly issuesOpen = signal(true);
  protected readonly exportModalOpen = signal(false);
  protected readonly toastMessage = signal<string | null>(null);
  protected readonly isMerging = signal(false);
  /** Arkusz, dla którego otwarty jest modal nowego rekordu — `null` = zamknięty. */
  protected readonly newRecordSheet = signal<string | null>(null);
  protected readonly autoMatchReviewOpen = signal(false);

  /** Stos arkuszy, z których nawigowano do rekordu w innym arkuszu (przycisk „← Wróć”). */
  protected readonly navStack = signal<NavStackEntry[]>([]);
  protected readonly autoMatchPromptOpen = signal(false);

  private readonly grid = viewChild(SheetGrid);
  private toastTimeoutId: ReturnType<typeof setTimeout> | null = null;
  /**
   * `store.loadCount()`, dla którego prompt auto-dopasowania już został
   * rozpatrzony (raz na wczytanie). W przeciwieństwie do nazwy pliku, licznik
   * rośnie przy KAŻDYM wczytaniu — także ponownym wczytaniu pliku o tej samej
   * nazwie — więc porównanie po nazwie fałszywie „pamiętałoby" prompt jako
   * pokazany.
   */
  private lastProcessedLoadCount = 0;

  protected readonly exportBlockingErrors = computed<Issue[]>(() =>
    this.store.issues().filter((i) => i.severity === 'error')
  );

  protected readonly tabIssueCounts = computed<Map<string, TabIssueCount>>(() => {
    const counts = new Map<string, TabIssueCount>();
    for (const issue of this.store.issues()) {
      const entry = counts.get(issue.sheet) ?? { errors: 0, warnings: 0 };
      if (issue.severity === 'error') entry.errors++;
      else entry.warnings++;
      counts.set(issue.sheet, entry);
    }
    return counts;
  });

  /** Ostatni wpis stosu nawigacji — arkusz, do którego wróci „← Wróć” (`null` = stos pusty). */
  protected readonly navStackTop = computed<NavStackEntry | null>(() => {
    const stack = this.navStack();
    return stack.length > 0 ? stack[stack.length - 1] : null;
  });

  /**
   * Czy plik zawiera niewykorzystane tekstowe podpowiedzi powiązań: relacja ma
   * `sourceColumn`, a przynajmniej jeden wiersz jej arkusza-dziecka nie ma
   * jeszcze wpisu w `hasOneRelations()[relation.name].links`.
   */
  protected readonly hasUnmatchedHints = computed<boolean>(() => {
    const tables = this.store.tables();
    const hasOneRelations = this.store.hasOneRelations();
    return SHOP_SCHEMA.relations.some((relation) => {
      if (!relation.sourceColumn) return false;
      const table = tables[relation.fromSheet];
      if (!table) return false;
      const links = hasOneRelations[relation.name]?.links;
      return table.order.some((rowId) => (links?.[rowId] ?? null) === null);
    });
  });

  constructor() {
    // Po KAŻDYM wczytaniu pliku (loadCount), gdy zawiera niewykorzystane podpowiedzi
    // tekstowe, pytamy raz o auto-dopasowanie — także przy ponownym wczytaniu pliku
    // o tej samej nazwie. Znacznik „rozpatrzono" ustawiamy natychmiast po wykryciu
    // nowego wczytania (przed odczytem hasUnmatchedHints), żeby późniejsze zmiany
    // stanu w tej samej sesji (np. ręczna edycja) nie otwierały prompta ponownie.
    effect(() => {
      const loadCount = this.store.loadCount();
      if (loadCount === this.lastProcessedLoadCount) return;
      this.lastProcessedLoadCount = loadCount;
      if (loadCount > 0 && this.hasUnmatchedHints()) {
        this.autoMatchPromptOpen.set(true);
      }
    });
  }

  protected selectSheet(sheet: string): void {
    this.activeSheet.set(sheet);
  }

  /** Otwiera modal nowego rekordu dla aktywnego arkusza (przycisk „+ Nowy rekord” w siatce). */
  protected onNewRecord(): void {
    this.newRecordSheet.set(this.activeSheet());
  }

  protected onIssueClick(issue: Issue): void {
    if (this.sheets.includes(issue.sheet) && issue.sheet !== this.activeSheet()) {
      this.pushNavStack();
      this.activeSheet.set(issue.sheet);
    }
    const rowId = issue.rowId;
    if (rowId) {
      setTimeout(() => this.grid()?.scrollToRow(rowId), 0);
    }
  }

  /** Po utworzeniu rekordu w modalu — wiersz jest zawsze w aktywnym arkuszu, więc od razu przewijamy/podświetlamy go w siatce. */
  protected onRecordCreated(rowId: string): void {
    setTimeout(() => this.grid()?.scrollToRow(rowId), 0);
  }

  /** Nawigacja z komórki relacji (hasOne/M:N) do docelowego rekordu — zapamiętuje bieżący arkusz na stosie „← Wróć”. */
  protected onNavigateToRecord(event: { sheetName: string; rowId: string }): void {
    if (event.sheetName !== this.activeSheet()) {
      this.pushNavStack();
      this.activeSheet.set(event.sheetName);
    }
    setTimeout(() => this.grid()?.scrollToRow(event.rowId), 0);
  }

  /** Cofa się do arkusza sprzed ostatniego skoku (przywraca tylko zakładkę, bez przewijania do konkretnego wiersza). */
  protected onBack(): void {
    const stack = this.navStack();
    if (stack.length === 0) return;
    const top = stack[stack.length - 1];
    this.navStack.set(stack.slice(0, -1));
    this.activeSheet.set(top.sheetName);
  }

  private pushNavStack(): void {
    const entry: NavStackEntry = { sheetName: this.activeSheet(), label: this.activeSheet() };
    this.navStack.update((stack) => [...stack, entry].slice(-NAV_STACK_LIMIT));
  }

  /** Potwierdzenie w promptcie auto-dopasowania po wczytaniu pliku. */
  protected onAutoMatchPromptConfirm(): void {
    this.autoMatchPromptOpen.set(false);
    this.onAutoMatch();
  }

  protected onAutoMatchPromptDismiss(): void {
    this.autoMatchPromptOpen.set(false);
  }

  protected onExportClick(): void {
    if (this.exportBlockingErrors().length > 0) {
      this.exportModalOpen.set(true);
    } else {
      void this.doExport();
    }
  }

  protected async doExport(): Promise<void> {
    const blob = await this.store.exportWorkbook();
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    const baseName = (this.store.fileName() ?? 'workbook').replace(/\.xlsx$/i, '');
    anchor.href = url;
    anchor.download = `${baseName}-naprawiony.xlsx`;
    anchor.click();
    URL.revokeObjectURL(url);
    this.store.markSaved();
    this.exportModalOpen.set(false);
  }

  protected onUndo(): void {
    this.store.undo();
  }

  /** Uruchamia auto-dopasowanie, pokazuje toast z podsumowaniem i — gdy zostały jakieś wątpliwości — otwiera panel problemów. */
  protected onAutoMatch(): void {
    const { matched, uncertain, unresolved } = this.store.autoMatchFromText();
    this.showToast(`Dopasowano ${matched}, do sprawdzenia ${uncertain}, nie rozpoznano ${unresolved}`);
    if (uncertain + unresolved > 0) {
      this.issuesOpen.set(true);
    }
  }

  /** Handler zmiany ukrytego inputu pliku „Dodaj plik” — reset wartości, żeby ten sam plik dało się wybrać ponownie. */
  protected onMergeFileSelected(event: Event): void {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    input.value = '';
    if (file) void this.handleMergeFile(file);
  }

  /** Scala dołączony plik z bieżącym stanem, pokazuje podsumowanie i — gdy są duplikaty/ostrzeżenia — otwiera panel problemów. */
  private async handleMergeFile(file: File): Promise<void> {
    if (!file.name.toLowerCase().endsWith('.xlsx')) {
      this.showToast('Obsługiwane są wyłącznie pliki .xlsx.');
      return;
    }
    this.isMerging.set(true);
    try {
      const { added, updated, skippedDuplicates } = await this.store.mergeFile(file);
      const hint = added > 0 ? ' Nowe wiersze nie mają jeszcze relacji — kliknij „Dopasuj automatycznie”.' : '';
      this.showToast(
        `Dodano ${added}, zaktualizowano ${updated}, pominięto ${skippedDuplicates} duplikatów.${hint}`
      );
      if (skippedDuplicates > 0 || this.store.mergeIssues().length > 0) {
        this.issuesOpen.set(true);
      }
    } catch (error) {
      this.showToast(error instanceof Error ? error.message : 'Nie udało się dołączyć pliku.');
    } finally {
      this.isMerging.set(false);
    }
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

  @HostListener('window:keydown', ['$event'])
  protected onKeydown(event: KeyboardEvent): void {
    const target = event.target as HTMLElement | null;
    const tag = target?.tagName?.toLowerCase();
    if (tag === 'input' || tag === 'textarea') return;
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'z') {
      event.preventDefault();
      if (this.store.canUndo()) this.store.undo();
    }
  }

  @HostListener('window:beforeunload', ['$event'])
  protected onBeforeUnload(event: BeforeUnloadEvent): void {
    if (this.store.isDirty()) {
      event.preventDefault();
      event.returnValue = '';
    }
  }
}
