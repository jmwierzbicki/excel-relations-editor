import type { RelationDef, TableDef, WorkbookSchema } from '../../schema/schema.types';
import { buildLabelIndex, formatLabel } from '../model/labels';
import type {
  HasOneRelationState,
  ManyToManyRelationState,
  RowRecord,
  TableState,
} from '../model/workbook-state.types';
import type { AutoMatchInput, AutoMatchResult, HintOutcome } from './auto-match.types';
import { editDistance } from './levenshtein';
import { normalize } from './normalize';

/** Indeks etykiet arkusza docelowego, budowany raz na relację. */
interface TargetIndex {
  /** znormalizowana etykieta -> lista rowId (>1 element = duplikat etykiety) */
  byNormalized: Map<string, string[]>;
  /** rowId -> etykieta do wyświetlenia (z dopiskiem ID przy duplikatach) */
  displayLabel: Map<string, string>;
}

function buildTargetIndex(toTableDef: TableDef | undefined, toTable: TableState | undefined): TargetIndex {
  const rows: RowRecord[] = toTable ? Object.values(toTable.rows) : [];
  const byNormalized = new Map<string, string[]>();

  if (toTableDef) {
    for (const row of rows) {
      const raw = formatLabel(toTableDef.labelTemplate, row.content);
      const norm = normalize(raw);
      const list = byNormalized.get(norm) ?? [];
      list.push(row.id);
      byNormalized.set(norm, list);
    }
  }

  const displayLabel = toTableDef ? buildLabelIndex(toTableDef, rows) : new Map<string, string>();
  return { byNormalized, displayLabel };
}

function matchThreshold(normalizedInput: string): number {
  return Math.max(2, Math.round(0.2 * normalizedInput.length));
}

interface MatchOutcome {
  kind: 'confident' | 'uncertain' | 'unresolved';
  rowId?: string;
  suggestionRowId?: string;
  suggestionLabel?: string;
}

/** Dopasowuje pojedynczą surową wartość tekstową do indeksu etykiet celu. */
function matchValue(rawValue: string, index: TargetIndex): MatchOutcome {
  const normalized = normalize(rawValue);
  const exact = index.byNormalized.get(normalized) ?? [];

  if (exact.length === 1) {
    return { kind: 'confident', rowId: exact[0] };
  }
  if (exact.length > 1) {
    return { kind: 'uncertain' };
  }

  let bestDistance = Infinity;
  let bestKey: string | null = null;
  for (const key of index.byNormalized.keys()) {
    const distance = editDistance(normalized, key);
    if (distance < bestDistance) {
      bestDistance = distance;
      bestKey = key;
    }
  }

  if (bestKey !== null && bestDistance <= matchThreshold(normalized)) {
    const suggestionRowId = index.byNormalized.get(bestKey)![0];
    return {
      kind: 'uncertain',
      suggestionRowId,
      suggestionLabel: index.displayLabel.get(suggestionRowId) ?? suggestionRowId,
    };
  }

  return { kind: 'unresolved' };
}

function toHintOutcome(outcome: MatchOutcome, rawValue: string): HintOutcome {
  if (outcome.kind === 'confident') return { kind: 'confident', parentId: outcome.rowId! };
  if (outcome.kind === 'uncertain') {
    return {
      kind: 'uncertain',
      rawValue,
      suggestionRowId: outcome.suggestionRowId,
      suggestionLabel: outcome.suggestionLabel,
    };
  }
  return { kind: 'unresolved', rawValue };
}

/**
 * Ocenia POJEDYNCZĄ podpowiedź tekstową (jeden wiersz `relation.fromSheet`)
 * względem BIEŻĄCEGO stanu arkuszy — czysta funkcja, niezależna od tego,
 * czy relacja jest już ustawiona (tę kontrolę robi wywołujący, patrz
 * `matchHasOne` oraz store). Reużywana przez `autoMatch` (hasOne/oneToOne)
 * i przez store do reaktywnego przeliczania ostrzeżeń po zmianie stanu.
 *
 * Dla `manyToMany` pole źródłowe bywa listą tokenów rozdzielonych przecinkami
 * — wynik jest wtedy zagregowany per wiersz (pierwszy niepewny token wygrywa,
 * potem pierwszy nierozpoznany, `confident` gdy wszystkie tokeny są teraz
 * jednoznaczne). To celowe uproszczenie: pełna precyzja per token nie jest
 * tu wymagana, bo `autoMatch.matchManyToMany` liczy wynik per token osobno.
 */
export function evaluateHint(
  relation: RelationDef,
  childRow: RowRecord,
  tables: Record<string, TableState>,
  schema: WorkbookSchema
): HintOutcome {
  const sourceColumn = relation.sourceColumn;
  if (!sourceColumn) return { kind: 'empty' };

  const toTableDef = schema.tables.find((t) => t.sheetName === relation.toSheet);
  const toTable = tables[relation.toSheet];
  const index = buildTargetIndex(toTableDef, toTable);

  const raw = childRow.content[sourceColumn];
  const fieldValue = raw === null || raw === undefined ? '' : String(raw).trim();

  if (relation.type === 'hasOne' || relation.type === 'oneToOne') {
    if (!fieldValue) return { kind: 'empty' };
    return toHintOutcome(matchValue(fieldValue, index), fieldValue);
  }

  // manyToMany: pole może zawierać kilka wartości rozdzielonych przecinkami.
  const tokens = fieldValue
    .split(',')
    .map((t) => t.trim())
    .filter((t) => t.length > 0);
  if (tokens.length === 0) return { kind: 'empty' };

  let firstUncertain: { outcome: MatchOutcome; token: string } | null = null;
  let firstUnresolvedToken: string | null = null;
  let lastConfidentRowId: string | null = null;

  for (const token of tokens) {
    const outcome = matchValue(token, index);
    if (outcome.kind === 'confident') {
      lastConfidentRowId = outcome.rowId ?? lastConfidentRowId;
    } else if (outcome.kind === 'uncertain') {
      firstUncertain = { outcome, token };
      break; // niepewność ma priorytet nad nierozpoznaniem
    } else if (firstUnresolvedToken === null) {
      firstUnresolvedToken = token;
    }
  }

  if (firstUncertain) return toHintOutcome(firstUncertain.outcome, firstUncertain.token);
  if (firstUnresolvedToken !== null) return { kind: 'unresolved', rawValue: firstUnresolvedToken };
  return { kind: 'confident', parentId: lastConfidentRowId ?? '' };
}

function matchHasOne(
  relation: RelationDef,
  fromTable: TableState,
  relState: HasOneRelationState | undefined,
  tables: Record<string, TableState>,
  schema: WorkbookSchema,
  result: AutoMatchResult
): void {
  for (const childId of fromTable.order) {
    const currentParent = relState?.links[childId] ?? null;
    if (currentParent !== null) continue; // relacja już ustawiona — nie nadpisuj

    const childRow = fromTable.rows[childId];
    if (!childRow) continue;

    const outcome = evaluateHint(relation, childRow, tables, schema);
    if (outcome.kind === 'empty') continue;

    if (outcome.kind === 'confident') {
      result.confident.push({ relationName: relation.name, childRowId: childId, parentRowId: outcome.parentId });
    } else if (outcome.kind === 'uncertain') {
      result.uncertain.push({
        relationName: relation.name,
        sheet: relation.fromSheet,
        rowId: childId,
        rawValue: outcome.rawValue,
        suggestionRowId: outcome.suggestionRowId,
        suggestionLabel: outcome.suggestionLabel,
      });
    } else {
      result.unresolved.push({
        relationName: relation.name,
        sheet: relation.fromSheet,
        rowId: childId,
        rawValue: outcome.rawValue,
      });
    }
  }
}

function matchManyToMany(
  relation: RelationDef,
  fromTable: TableState,
  relState: ManyToManyRelationState | undefined,
  index: TargetIndex,
  result: AutoMatchResult
): void {
  const sourceColumn = relation.sourceColumn!;

  for (const fromId of fromTable.order) {
    const existingLinks = relState?.fromToSet[fromId] ?? [];
    if (existingLinks.length > 0) continue; // relacja już ustawiona — nie nadpisuj

    const raw = fromTable.rows[fromId]?.content[sourceColumn];
    const rawValue = raw === null || raw === undefined ? '' : String(raw);
    const tokens = rawValue
      .split(',')
      .map((t) => t.trim())
      .filter((t) => t.length > 0);

    for (const token of tokens) {
      const outcome = matchValue(token, index);
      if (outcome.kind === 'confident') {
        result.m2mConfident.push({ relationName: relation.name, fromRowId: fromId, toRowId: outcome.rowId! });
      } else if (outcome.kind === 'uncertain') {
        result.uncertain.push({
          relationName: relation.name,
          sheet: relation.fromSheet,
          rowId: fromId,
          rawValue: token,
          suggestionRowId: outcome.suggestionRowId,
          suggestionLabel: outcome.suggestionLabel,
        });
      } else {
        result.unresolved.push({ relationName: relation.name, sheet: relation.fromSheet, rowId: fromId, rawValue: token });
      }
    }
  }
}

/**
 * Czysta funkcja auto-dopasowania: dla każdej relacji z `sourceColumn`
 * próbuje dopasować tekstową podpowiedź do etykiety rekordu docelowego.
 * Pomija wiersze, w których relacja jest już ustawiona.
 */
export function autoMatch(input: AutoMatchInput): AutoMatchResult {
  const { schema, tables, hasOneRelations, manyToManyRelations } = input;
  const result: AutoMatchResult = { confident: [], m2mConfident: [], uncertain: [], unresolved: [] };

  for (const relation of schema.relations) {
    if (!relation.sourceColumn) continue;
    const fromTable = tables[relation.fromSheet];
    if (!fromTable) continue;

    if (relation.type === 'hasOne' || relation.type === 'oneToOne') {
      matchHasOne(relation, fromTable, hasOneRelations[relation.name], tables, schema, result);
    } else {
      const toTableDef = schema.tables.find((t) => t.sheetName === relation.toSheet);
      const toTable = tables[relation.toSheet];
      const index = buildTargetIndex(toTableDef, toTable);
      matchManyToMany(relation, fromTable, manyToManyRelations[relation.name], index, result);
    }
  }

  return result;
}
