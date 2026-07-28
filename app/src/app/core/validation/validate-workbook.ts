import type { WorkbookSchema } from '../../schema/schema.types';
import { buildLabelIndex } from '../model/labels';
import type { HasOneRelationState, ManyToManyRelationState, TableState } from '../model/workbook-state.types';
import type { Issue } from './validation.types';

export interface ValidationInput {
  schema: WorkbookSchema;
  tables: Record<string, TableState>;
  hasOneRelations: Record<string, HasOneRelationState>;
  manyToManyRelations: Record<string, ManyToManyRelationState>;
}

/**
 * Silnik walidacji — czysta funkcja bez zależności od Angulara. Sprawdza
 * bieżący stan relacyjny skoroszytu (nie sprawdza spraw parsowania pliku,
 * takich jak MISSING_SHEET/MISSING_COLUMN/UNKNOWN_SHEET/DUPLICATE_ROW/
 * DUPLICATE_ID — te zgłasza parser w momencie wczytania pliku).
 */
export function validateWorkbook(input: ValidationInput): Issue[] {
  const { schema, tables, hasOneRelations, manyToManyRelations } = input;
  const issues: Issue[] = [];

  const labelIndexBySheet = new Map<string, Map<string, string>>();
  const labelFor = (sheet: string, rowId: string): string => {
    let index = labelIndexBySheet.get(sheet);
    if (!index) {
      const tableDef = schema.tables.find((t) => t.sheetName === sheet);
      const table = tables[sheet];
      index = tableDef && table ? buildLabelIndex(tableDef, Object.values(table.rows)) : new Map();
      labelIndexBySheet.set(sheet, index);
    }
    return index.get(rowId) ?? rowId;
  };

  for (const relation of schema.relations) {
    const fromTable = tables[relation.fromSheet];
    const toTable = tables[relation.toSheet];

    if (relation.type === 'hasOne' || relation.type === 'oneToOne') {
      const relState = hasOneRelations[relation.name];
      if (!fromTable || !relState) continue;

      const parentToChildren = new Map<string, string[]>();

      for (const childId of fromTable.order) {
        const parentId = relState.links[childId] ?? null;

        if (parentId === null) {
          if (relation.required) {
            issues.push({
              severity: 'error',
              code: 'MISSING_REQUIRED_REL',
              sheet: relation.fromSheet,
              rowId: childId,
              message: `${labelFor(relation.fromSheet, childId)} w arkuszu „${relation.fromSheet}” nie ma wskazanego wymaganego rekordu w arkuszu „${relation.toSheet}”.`,
            });
          }
          continue;
        }

        if (!toTable?.rows[parentId]) {
          issues.push({
            severity: 'error',
            code: 'DANGLING_FK',
            sheet: relation.fromSheet,
            rowId: childId,
            message: `${labelFor(relation.fromSheet, childId)} w arkuszu „${relation.fromSheet}” wskazuje na rekord w arkuszu „${relation.toSheet}”, którego już nie ma.`,
          });
          continue;
        }

        if (relation.type === 'oneToOne') {
          const siblings = parentToChildren.get(parentId) ?? [];
          siblings.push(childId);
          parentToChildren.set(parentId, siblings);
        }
      }

      if (relation.type === 'oneToOne') {
        for (const [parentId, childIds] of parentToChildren) {
          if (childIds.length <= 1) continue;
          const parentLabel = labelFor(relation.toSheet, parentId);
          for (const childId of childIds) {
            const otherLabels = childIds
              .filter((id) => id !== childId)
              .map((id) => labelFor(relation.fromSheet, id))
              .join(', ');
            issues.push({
              severity: 'error',
              code: 'ONE_TO_ONE_VIOLATION',
              sheet: relation.fromSheet,
              rowId: childId,
              message: `${labelFor(relation.fromSheet, childId)} nie może zostać przypisany do „${parentLabel}” w arkuszu „${relation.toSheet}”, ponieważ ten rekord jest już przypisany do: ${otherLabels}.`,
            });
          }
        }
      }
    } else {
      const relState = manyToManyRelations[relation.name];
      if (!relState) continue;

      for (const [fromId, toIds] of Object.entries(relState.fromToSet)) {
        const fromExists = !!fromTable?.rows[fromId];
        if (!fromExists) {
          if (toIds.length > 0) {
            issues.push({
              severity: 'error',
              code: 'DANGLING_JUNCTION',
              sheet: relation.fromSheet,
              rowId: fromId,
              message: `Rekord ${fromId} w arkuszu „${relation.fromSheet}” jest połączony z rekordami w arkuszu „${relation.toSheet}”, ale sam już nie istnieje.`,
            });
          }
          continue;
        }

        for (const toId of toIds) {
          if (!toTable?.rows[toId]) {
            issues.push({
              severity: 'error',
              code: 'DANGLING_JUNCTION',
              sheet: relation.fromSheet,
              rowId: fromId,
              message: `${labelFor(relation.fromSheet, fromId)} w arkuszu „${relation.fromSheet}” jest połączony z rekordem w arkuszu „${relation.toSheet}”, którego już nie ma.`,
            });
          }
        }
      }

      if (relation.required && fromTable) {
        for (const fromId of fromTable.order) {
          const links = relState.fromToSet[fromId];
          if (!links || links.length === 0) {
            issues.push({
              severity: 'error',
              code: 'MISSING_REQUIRED_REL',
              sheet: relation.fromSheet,
              rowId: fromId,
              message: `${labelFor(relation.fromSheet, fromId)} w arkuszu „${relation.fromSheet}” nie ma wskazanego wymaganego rekordu w arkuszu „${relation.toSheet}”.`,
            });
          }
        }
      }
    }
  }

  return issues;
}
