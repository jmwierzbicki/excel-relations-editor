import { Component, computed, inject, input, output } from '@angular/core';
import { WorkbookStore } from '../../../core/store/workbook.store';
import type { Issue } from '../../../core/validation/validation.types';

interface IssueGroup {
  sheet: string;
  errors: Issue[];
  warnings: Issue[];
}

/**
 * Wysuwana szuflada problemów: `issues` pogrupowane per arkusz, błędy nad
 * ostrzeżeniami, liczniki przy grupach (UX-MUST 2). Klik pozycji z rowId
 * powiadamia rodzica (workbench-page), który przełącza zakładkę i przewija.
 */
@Component({
  selector: 'app-issues-drawer',
  imports: [],
  templateUrl: './issues-drawer.html',
})
export class IssuesDrawer {
  isOpen = input(false);

  closed = output<void>();
  issueClick = output<Issue>();

  private readonly store = inject(WorkbookStore);

  protected readonly totalErrors = computed(
    () => this.store.issues().filter((i) => i.severity === 'error').length
  );
  protected readonly totalWarnings = computed(
    () => this.store.issues().filter((i) => i.severity === 'warning').length
  );

  protected readonly groups = computed<IssueGroup[]>(() => {
    const bySheet = new Map<string, Issue[]>();
    for (const issue of this.store.issues()) {
      const list = bySheet.get(issue.sheet) ?? [];
      list.push(issue);
      bySheet.set(issue.sheet, list);
    }
    return Array.from(bySheet.entries())
      .map(([sheet, list]) => ({
        sheet,
        errors: list.filter((i) => i.severity === 'error'),
        warnings: list.filter((i) => i.severity === 'warning'),
      }))
      .sort((a, b) => b.errors.length - a.errors.length || b.warnings.length - a.warnings.length);
  });

  /** Na wąskich ekranach panel (w-96) zasłania podświetlony wiersz — po nawigacji zamykamy szufladę. */
  protected onIssueClick(issue: Issue): void {
    this.issueClick.emit(issue);
    if (window.innerWidth < 1280) {
      this.close();
    }
  }

  protected close(): void {
    this.closed.emit();
  }
}
