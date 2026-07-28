import type { WorkbookSchema } from '../../schema/schema.types';
import { formatLabel } from '../model/labels';
import { addPair } from '../model/many-to-many';
import type { HasOneRelationState, ManyToManyRelationState, TableState } from '../model/workbook-state.types';
import { contentEquals } from '../parser/parse-workbook';
import type { ParsedWorkbookPayload } from '../parser/parser.types';

// Re-eksport, żeby konsumenci spoza `parser` (np. store) nie musieli znać
// wewnętrznej lokalizacji `contentEquals` — logicznie należy do warstwy scalania/porównywania treści.
export { contentEquals };
import type { Issue } from '../validation/validation.types';
import type { MergeSummary, MergeWorkbookResult, MergeWorkbookState } from './merge-workbook.types';

/**
 * Scala sparsowany plik przyrostowy (`incoming`) z bieżącym stanem
 * (`current`) wg reguł:
 * - wiersz o `_id` już obecnym w arkuszu -> UPSERT treści; relacje sesji dla
 *   tego wiersza pozostają nietknięte (nie nadpisujemy ich z pliku);
 * - wiersz o `_id` nieobecnym w arkuszu, dla którego w arkuszu nie ma już
 *   rekordu o identycznej treści -> DODANIE nowego rekordu (pod tym samym
 *   `_id` co w pliku — parser nadaje ID przez `generateRowId` już podczas
 *   parsowania każdego pliku, więc `row.id` jest zawsze świeże i wolne od
 *   kolizji) wraz z relacjami, które plik dla niego niósł;
 * - wiersz, dla którego w arkuszu istnieje już rekord o identycznej treści
 *   -> pominięcie jako duplikat (ostrzeżenie `MERGE_DUPLICATE`).
 *
 * Czysta funkcja — nie mutuje wejścia, nie zna store'a ani historii undo.
 */
export function mergeWorkbook(
  current: MergeWorkbookState,
  incoming: ParsedWorkbookPayload,
  schema: WorkbookSchema
): MergeWorkbookResult {
  const tables: Record<string, TableState> = { ...current.tables };
  const hasOneRelations: Record<string, HasOneRelationState> = { ...current.hasOneRelations };
  const manyToManyRelations: Record<string, ManyToManyRelationState> = { ...current.manyToManyRelations };

  const summary: MergeSummary = { added: 0, updated: 0, skippedDuplicates: 0 };
  const issues: Issue[] = [];

  for (const sheetName of Object.keys(incoming.tables)) {
    const tableDef = schema.tables.find((t) => t.sheetName === sheetName);
    if (!tableDef) {
      issues.push({
        severity: 'warning',
        code: 'MERGE_UNKNOWN_SHEET',
        sheet: sheetName,
        message: `Arkusz „${sheetName}” z dołączanego pliku nie jest częścią schematu danych i został pominięty.`,
      });
      continue;
    }

    const incomingTable = incoming.tables[sheetName];
    const existingTable = tables[sheetName] ?? { sheetName, rows: {}, order: [] };
    const rows = { ...existingTable.rows };
    const order = [...existingTable.order];
    const addedIds: string[] = [];

    for (const rowId of incomingTable.order) {
      const incomingRow = incomingTable.rows[rowId];
      if (!incomingRow) continue;

      if (rows[rowId]) {
        // UPSERT: podmieniamy tylko treść; relacje sesji dla tego wiersza zostawiamy bez zmian.
        rows[rowId] = { ...rows[rowId], content: { ...incomingRow.content } };
        summary.updated++;
        continue;
      }

      const duplicateOf = order.find((id) => contentEquals(rows[id].content, incomingRow.content));
      if (duplicateOf) {
        summary.skippedDuplicates++;
        const label = formatLabel(tableDef.labelTemplate, rows[duplicateOf].content) || duplicateOf;
        issues.push({
          severity: 'warning',
          code: 'MERGE_DUPLICATE',
          sheet: sheetName,
          rowId: duplicateOf,
          message: `Pominięto zduplikowany rekord „${label}” w arkuszu „${sheetName}” (identyczna treść).`,
        });
        continue;
      }

      rows[rowId] = { id: rowId, sheetName, content: { ...incomingRow.content } };
      order.push(rowId);
      addedIds.push(rowId);
      summary.added++;
    }

    tables[sheetName] = { sheetName, rows, order };

    // Relacje z tego arkusza (hasOne/oneToOne/manyToMany) — dociągamy je z pliku
    // wyłącznie dla wierszy nowo dodanych (nowy rekord = brak kolizji z sesją).
    for (const relation of schema.relations) {
      if (relation.fromSheet !== sheetName || addedIds.length === 0) continue;

      if (relation.type === 'hasOne' || relation.type === 'oneToOne') {
        const incomingLinks = incoming.hasOneRelations[relation.name]?.links ?? {};
        const links = { ...(hasOneRelations[relation.name]?.links ?? {}) };
        for (const childId of addedIds) {
          if (childId in incomingLinks) links[childId] = incomingLinks[childId];
        }
        hasOneRelations[relation.name] = { links };
      } else {
        const incomingFromToSet = incoming.manyToManyRelations[relation.name]?.fromToSet ?? {};
        let relState = manyToManyRelations[relation.name];
        for (const fromId of addedIds) {
          for (const toId of incomingFromToSet[fromId] ?? []) {
            relState = addPair(relState, fromId, toId);
          }
        }
        if (relState) manyToManyRelations[relation.name] = relState;
      }
    }
  }

  // Istotne problemy z parsowania inkrementu (np. brakująca kolumna/arkusz) przenosimy
  // do wyniku jako ostrzeżenia — nie blokują scalenia pozostałych arkuszy.
  for (const issue of incoming.issues) {
    issues.push({
      ...issue,
      code: issue.code === 'UNKNOWN_SHEET' ? 'MERGE_UNKNOWN_SHEET' : issue.code,
      severity: 'warning',
    });
  }

  return {
    state: { tables, hasOneRelations, manyToManyRelations },
    summary,
    issues,
  };
}
