import ExcelJS from 'exceljs';
import type { WorkbookSchema } from '../../schema/schema.types';
import { generateRowId } from '../id/generate-id';
import { addPair } from '../model/many-to-many';
import type {
  CellValue,
  HasOneRelationState,
  ManyToManyRelationState,
  RowRecord,
  TableState,
} from '../model/workbook-state.types';
import type { Issue } from '../validation/validation.types';
import { buildHeaderMap, cellTextValue, unwrapCellValue } from '../io/sheet-cells';

export interface ParsedWorkbook {
  tables: Record<string, TableState>;
  hasOneRelations: Record<string, HasOneRelationState>;
  manyToManyRelations: Record<string, ManyToManyRelationState>;
  issues: Issue[];
}

export function contentEquals(a: Record<string, CellValue>, b: Record<string, CellValue>): boolean {
  const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
  for (const key of keys) {
    const av = a[key];
    const bv = b[key];
    const at = av instanceof Date ? av.getTime() : av;
    const bt = bv instanceof Date ? bv.getTime() : bv;
    if (at !== bt) return false;
  }
  return true;
}

/** Parsuje bajty pliku xlsx zgodnie ze schematem. Czyste (poza generowaniem ID) — używane wewnątrz Web Workera. */
export async function parseWorkbookBuffer(buffer: ArrayBuffer, schema: WorkbookSchema): Promise<ParsedWorkbook> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);

  const issues: Issue[] = [];
  const tables: Record<string, TableState> = {};
  const hasOneRelations: Record<string, HasOneRelationState> = {};
  let manyToManyRelations: Record<string, ManyToManyRelationState> = {};

  for (const relation of schema.relations) {
    if (relation.type === 'hasOne' || relation.type === 'oneToOne') {
      hasOneRelations[relation.name] = { links: {} };
    } else {
      manyToManyRelations[relation.name] = { fromToSet: {}, toFromSet: {} };
    }
  }

  const knownSheetNames = new Set(schema.tables.map((t) => t.sheetName));
  const junctionSheetNames = new Set(
    schema.relations
      .filter((r) => r.type === 'manyToMany' && r.junctionSheetName)
      .map((r) => r.junctionSheetName as string)
  );

  for (const worksheet of workbook.worksheets) {
    if (!knownSheetNames.has(worksheet.name) && !junctionSheetNames.has(worksheet.name)) {
      issues.push({
        severity: 'warning',
        code: 'UNKNOWN_SHEET',
        sheet: worksheet.name,
        message: `Arkusz „${worksheet.name}” nie jest częścią schematu danych i został pominięty.`,
      });
    }
  }

  for (const tableDef of schema.tables) {
    const worksheet = workbook.getWorksheet(tableDef.sheetName);
    if (!worksheet) {
      issues.push({
        severity: 'error',
        code: 'MISSING_SHEET',
        sheet: tableDef.sheetName,
        message: `W pliku brakuje wymaganego arkusza „${tableDef.sheetName}”.`,
      });
      continue;
    }

    const headerMap = buildHeaderMap(worksheet);

    let hasMissingColumn = false;
    for (const column of tableDef.contentColumns) {
      if (!headerMap.has(column)) {
        issues.push({
          severity: 'error',
          code: 'MISSING_COLUMN',
          sheet: tableDef.sheetName,
          message: `W arkuszu „${tableDef.sheetName}” brakuje wymaganej kolumny „${column}”.`,
        });
        hasMissingColumn = true;
      }
    }
    if (hasMissingColumn) continue;

    const idColIndex = headerMap.get('_id');
    const relationsFromThisSheet = schema.relations.filter(
      (r) => r.fromSheet === tableDef.sheetName && (r.type === 'hasOne' || r.type === 'oneToOne')
    );

    const rows: Record<string, RowRecord> = {};
    const order: string[] = [];
    const idsUsedThisSheet = new Map<string, RowRecord>();

    worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return;

      const content: Record<string, CellValue> = {};
      let isEmpty = true;
      for (const column of tableDef.contentColumns) {
        const colIndex = headerMap.get(column) as number;
        const value = unwrapCellValue(row.getCell(colIndex).value);
        content[column] = value;
        if (value !== null && value !== '') isEmpty = false;
      }
      if (isEmpty) return;

      let id = idColIndex ? cellTextValue(row.getCell(idColIndex).value) : null;

      if (id && idsUsedThisSheet.has(id)) {
        const existing = idsUsedThisSheet.get(id) as RowRecord;
        if (contentEquals(existing.content, content)) {
          issues.push({
            severity: 'warning',
            code: 'DUPLICATE_ROW',
            sheet: tableDef.sheetName,
            rowId: id,
            message: `W arkuszu „${tableDef.sheetName}” wiersz o identyfikatorze ${id} powtarza się z identyczną treścią; duplikat pominięto.`,
          });
          return;
        }
        const freshId = generateRowId(tableDef.idPrefix);
        issues.push({
          severity: 'warning',
          code: 'DUPLICATE_ID',
          sheet: tableDef.sheetName,
          rowId: freshId,
          message: `W arkuszu „${tableDef.sheetName}” identyfikator ${id} był użyty dla różnych rekordów; jednemu z nich nadano nowy identyfikator ${freshId}.`,
        });
        id = freshId;
      } else if (!id) {
        id = generateRowId(tableDef.idPrefix);
      }

      const rowRecord: RowRecord = { id, sheetName: tableDef.sheetName, content };
      rows[id] = rowRecord;
      order.push(id);
      idsUsedThisSheet.set(id, rowRecord);

      for (const relation of relationsFromThisSheet) {
        const colIndex = relation.fkColumnHeader ? headerMap.get(relation.fkColumnHeader) : undefined;
        const value = colIndex ? cellTextValue(row.getCell(colIndex).value) : null;
        hasOneRelations[relation.name].links[id as string] = value;
      }
    });

    tables[tableDef.sheetName] = { sheetName: tableDef.sheetName, rows, order };
  }

  for (const relation of schema.relations) {
    if (relation.type !== 'manyToMany' || !relation.junctionSheetName) continue;
    const worksheet = workbook.getWorksheet(relation.junctionSheetName);
    if (!worksheet) continue;

    const headerMap = buildHeaderMap(worksheet);
    const fromColIndex = headerMap.get('_from_id');
    const toColIndex = headerMap.get('_to_id');
    if (!fromColIndex || !toColIndex) continue;

    let state = manyToManyRelations[relation.name];
    worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return;
      const fromId = cellTextValue(row.getCell(fromColIndex).value);
      const toId = cellTextValue(row.getCell(toColIndex).value);
      if (!fromId || !toId) return;
      state = addPair(state, fromId, toId);
    });
    manyToManyRelations = { ...manyToManyRelations, [relation.name]: state };
  }

  return { tables, hasOneRelations, manyToManyRelations, issues };
}
