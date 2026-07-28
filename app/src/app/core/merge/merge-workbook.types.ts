import type { HasOneRelationState, ManyToManyRelationState, TableState } from '../model/workbook-state.types';
import type { Issue } from '../validation/validation.types';

/** Fragment stanu skoroszytu potrzebny do scalania (podzbiór stanu store'a). */
export interface MergeWorkbookState {
  tables: Record<string, TableState>;
  hasOneRelations: Record<string, HasOneRelationState>;
  manyToManyRelations: Record<string, ManyToManyRelationState>;
}

export interface MergeSummary {
  added: number;
  updated: number;
  skippedDuplicates: number;
}

export interface MergeWorkbookResult {
  /** Nowy stan po scaleniu — do wpięcia w store przez patchState. */
  state: MergeWorkbookState;
  summary: MergeSummary;
  /** Ostrzeżenia ze scalania (duplikaty, nieznane arkusze, przeniesione problemy parsowania inkrementu). */
  issues: Issue[];
}
