import ExcelJS from 'exceljs';
import type { RelationDef, WorkbookSchema } from '../../schema/schema.types';
import { buildHeaderMap, isContentRowEmpty } from '../io/sheet-cells';
import type { HasOneRelationState, ManyToManyRelationState, TableState } from '../model/workbook-state.types';

/** Mapa komórek treści edytowanych w aplikacji: arkusz -> wiersz (_id) -> nagłówek kolumny -> true. */
export type EditedContentMap = Record<string, Record<string, Record<string, true>>>;

export interface WriteWorkbookInput {
  originalBytes: ArrayBuffer;
  schema: WorkbookSchema;
  tables: Record<string, TableState>;
  hasOneRelations: Record<string, HasOneRelationState>;
  manyToManyRelations: Record<string, ManyToManyRelationState>;
  /** Komórki treści zmienione w aplikacji — dla wierszy istniejących w oryginalnym pliku ich bieżąca wartość ze stanu jest wpisywana do eksportu. */
  editedContent?: EditedContentMap;
}

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/**
 * Zapisuje bieżący stan na kopii oryginalnych bajtów pliku (writer nie
 * buduje pliku od zera — dla wierszy z oryginału aktualizuje jedynie
 * kolumny systemowe `_id`/`_fk_*`, arkusze `_rel_*` oraz komórki treści
 * oznaczone jako edytowane w `editedContent`; pozostałe komórki treści
 * pozostają nietknięte).
 */
export async function writeWorkbook(input: WriteWorkbookInput): Promise<Blob> {
  const { originalBytes, schema, tables, hasOneRelations, manyToManyRelations, editedContent = {} } = input;

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(originalBytes.slice(0));

  for (const tableDef of schema.tables) {
    const worksheet = workbook.getWorksheet(tableDef.sheetName);
    const table = tables[tableDef.sheetName];
    if (!worksheet || !table) continue;

    const fkRelations = schema.relations.filter(
      (r): r is RelationDef & { fkColumnHeader: string } =>
        (r.type === 'hasOne' || r.type === 'oneToOne') && r.fromSheet === tableDef.sheetName && !!r.fkColumnHeader
    );

    const headerMap = buildHeaderMap(worksheet);
    const headerRow = worksheet.getRow(1);

    let nextColIndex = Math.max(headerMap.size, worksheet.columnCount, tableDef.contentColumns.length) + 1;
    const systemHeaders = ['_id', ...fkRelations.map((r) => r.fkColumnHeader)];
    for (const header of systemHeaders) {
      if (!headerMap.has(header)) {
        headerRow.getCell(nextColIndex).value = header;
        headerMap.set(header, nextColIndex);
        nextColIndex++;
      }
    }
    headerRow.commit();

    const idColIndex = headerMap.get('_id') as number;
    const rowIds = table.order;
    let cursor = 0;
    const presentIds = new Set<string>();

    worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return;
      if (isContentRowEmpty(row, tableDef.contentColumns, headerMap)) return;

      const rowId = rowIds[cursor];
      cursor++;
      if (!rowId) return;

      row.getCell(idColIndex).value = rowId;
      for (const relation of fkRelations) {
        const colIndex = headerMap.get(relation.fkColumnHeader) as number;
        const parentId = hasOneRelations[relation.name]?.links[rowId] ?? null;
        row.getCell(colIndex).value = parentId;
      }

      // Komórki treści edytowane w aplikacji — wpisujemy bieżącą wartość ze
      // stanu (nie z parsowanego oryginału), pozostałe komórki treści
      // pozostają nietknięte.
      const editedColumns = editedContent[tableDef.sheetName]?.[rowId];
      if (editedColumns) {
        const record = table.rows[rowId];
        if (record) {
          for (const column of Object.keys(editedColumns)) {
            const colIndex = headerMap.get(column);
            if (colIndex) row.getCell(colIndex).value = record.content[column] ?? null;
          }
        }
      }

      row.commit();
      presentIds.add(rowId);
    });

    // Wiersze ze stanu (np. dołożone scaleniem), których nie ma w bajtach
    // pliku bazowego — dopasowanie po `_id`, dopisywane na końcu arkusza z
    // pełną treścią, żeby export nie gubił rekordów spoza originalBytes.
    const missingIds = rowIds.filter((id) => !presentIds.has(id));
    if (missingIds.length > 0) {
      let appendRowNumber = (worksheet.lastRow?.number ?? 1) + 1;
      for (const rowId of missingIds) {
        const record = table.rows[rowId];
        if (!record) continue;

        const row = worksheet.getRow(appendRowNumber);
        for (const column of tableDef.contentColumns) {
          const colIndex = headerMap.get(column);
          if (colIndex) row.getCell(colIndex).value = record.content[column] ?? null;
        }
        row.getCell(idColIndex).value = rowId;
        for (const relation of fkRelations) {
          const colIndex = headerMap.get(relation.fkColumnHeader) as number;
          const parentId = hasOneRelations[relation.name]?.links[rowId] ?? null;
          row.getCell(colIndex).value = parentId;
        }
        row.commit();
        appendRowNumber++;
      }
    }

    for (const header of systemHeaders) {
      const colIndex = headerMap.get(header) as number;
      worksheet.getColumn(colIndex).hidden = false; // ponytail: POC — kolumny/arkusze systemowe celowo widoczne; przywrócić ukrywanie przed produkcją
    }

    ensureContentTable(worksheet, tableDef.sheetName, tableDef.contentColumns.length + systemHeaders.length);
  }

  for (const relation of schema.relations) {
    if (relation.type !== 'manyToMany' || !relation.junctionSheetName) continue;

    const existing = workbook.getWorksheet(relation.junctionSheetName);
    if (existing) workbook.removeWorksheet(existing.id);

    const worksheet = workbook.addWorksheet(relation.junctionSheetName); // ponytail: POC — kolumny/arkusze systemowe celowo widoczne; przywrócić ukrywanie przed produkcją
    worksheet.getRow(1).values = ['_from_id', '_to_id'];

    const state = manyToManyRelations[relation.name];
    let rowIndex = 2;
    for (const [fromId, toIds] of Object.entries(state?.fromToSet ?? {})) {
      for (const toId of toIds) {
        worksheet.getRow(rowIndex).values = [fromId, toId];
        rowIndex++;
      }
    }
  }

  const buffer = await workbook.xlsx.writeBuffer();
  return new Blob([buffer], { type: XLSX_MIME });
}

function tableNameFor(sheetName: string): string {
  const diacritics: Record<string, string> = {
    ą: 'a',
    ć: 'c',
    ę: 'e',
    ł: 'l',
    ń: 'n',
    ó: 'o',
    ś: 's',
    ź: 'z',
    ż: 'z',
  };
  const ascii = sheetName
    .split('')
    .map((ch) => diacritics[ch.toLowerCase()] ?? ch)
    .join('');
  return `tbl_${ascii.replace(/[^A-Za-z0-9_]/g, '_')}`;
}

/** Zamienia zakres danych arkusza na Tabelę Excela, o ile jeszcze jej tam nie ma. */
function ensureContentTable(worksheet: ExcelJS.Worksheet, sheetName: string, columnCount: number): void {
  if (worksheet.getTables().length > 0) return;

  const lastRowNumber = worksheet.lastRow?.number ?? 1;
  if (lastRowNumber < 2) return;

  const headerRow = worksheet.getRow(1);
  const columns = [];
  for (let c = 1; c <= columnCount; c++) {
    columns.push({ name: String(headerRow.getCell(c).value ?? `Kolumna${c}`) });
  }

  const rows: ExcelJS.CellValue[][] = [];
  for (let r = 2; r <= lastRowNumber; r++) {
    const row = worksheet.getRow(r);
    const values: ExcelJS.CellValue[] = [];
    for (let c = 1; c <= columnCount; c++) values.push(row.getCell(c).value);
    rows.push(values);
  }

  worksheet.addTable({
    name: tableNameFor(sheetName),
    ref: 'A1',
    headerRow: true,
    style: { theme: 'TableStyleMedium2', showRowStripes: true },
    columns,
    rows,
  });
}
