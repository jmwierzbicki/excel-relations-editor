import type { WorkbookSchema } from '../../schema/schema.types';
import type { HasOneRelationState, ManyToManyRelationState, TableState } from '../model/workbook-state.types';

export interface AutoMatchInput {
  schema: WorkbookSchema;
  tables: Record<string, TableState>;
  hasOneRelations: Record<string, HasOneRelationState>;
  manyToManyRelations: Record<string, ManyToManyRelationState>;
}

export interface AutoMatchConfident {
  relationName: string;
  childRowId: string;
  parentRowId: string;
}

export interface AutoMatchM2mConfident {
  relationName: string;
  fromRowId: string;
  toRowId: string;
}

export interface AutoMatchUncertain {
  relationName: string;
  sheet: string;
  rowId: string;
  rawValue: string;
  suggestionRowId?: string;
  suggestionLabel?: string;
}

export interface AutoMatchUnresolved {
  relationName: string;
  sheet: string;
  rowId: string;
  rawValue: string;
}

export interface AutoMatchResult {
  confident: AutoMatchConfident[];
  m2mConfident: AutoMatchM2mConfident[];
  uncertain: AutoMatchUncertain[];
  unresolved: AutoMatchUnresolved[];
}

/**
 * Wynik oceny POJEDYNCZEJ podpowiedzi tekstowej (jeden wiersz `fromSheet`
 * dla danej relacji) względem BIEŻĄCEGO stanu arkuszy — używany zarówno
 * przez `autoMatch` (hasOne/oneToOne), jak i do reaktywnego przeliczania
 * ostrzeżeń w store (patrz `evaluateHint`).
 *
 * Dla `manyToMany` pole źródłowe może zawierać kilka tokenów rozdzielonych
 * przecinkami — wynik jest wtedy zagregowany: pierwszy niepewny token wygrywa,
 * w razie braku niepewnych pierwszy nierozpoznany, a `confident` oznacza, że
 * WSZYSTKIE tokeny dają się teraz jednoznacznie dopasować (nie jest to pełna
 * gwarancja poprawności per token — patrz komentarz przy `evaluateHint`).
 */
export type HintOutcome =
  | { kind: 'confident'; parentId: string }
  | { kind: 'uncertain'; rawValue: string; suggestionRowId?: string; suggestionLabel?: string }
  | { kind: 'unresolved'; rawValue: string }
  | { kind: 'empty' };
