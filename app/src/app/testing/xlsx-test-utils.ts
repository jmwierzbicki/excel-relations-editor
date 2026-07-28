/// <reference types="node" />
import ExcelJS from 'exceljs';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import type { CellValue, ManyToManyRelationState, TableState } from '../core/model/workbook-state.types';
import type { WorkbookSchema } from '../schema/schema.types';

/** Definicja jednego arkusza do zbudowania w pamięci na potrzeby testów parsera. */
export interface TestSheetDef {
  name: string;
  headers: string[];
  rows: Array<Array<string | number | null>>;
}

/**
 * Kopiuje bajty Uint8Array/Buffer do "czystego" ArrayBuffer utworzonego przez
 * konstruktor `ArrayBuffer` dostępny w bieżącym module (środowisko testowe —
 * jsdom — ma własny realm; `Buffer.buffer` pochodzi z realmu Node, więc
 * `instanceof ArrayBuffer` po stronie jszip/exceljs by zawiódł, gdybyśmy
 * przekazali go bez przepisania).
 */
function toCleanArrayBuffer(buf: Uint8Array): ArrayBuffer {
  const out = new ArrayBuffer(buf.byteLength);
  new Uint8Array(out).set(buf);
  return out;
}

/** Buduje plik xlsx w pamięci (bez zapisu na dysk) i zwraca jego bajty jako ArrayBuffer. */
export async function buildTestWorkbookBuffer(sheets: TestSheetDef[]): Promise<ArrayBuffer> {
  const workbook = new ExcelJS.Workbook();
  for (const sheet of sheets) {
    const worksheet = workbook.addWorksheet(sheet.name);
    worksheet.addRow(sheet.headers);
    for (const row of sheet.rows) worksheet.addRow(row);
  }
  const buffer = await workbook.xlsx.writeBuffer();
  return toCleanArrayBuffer(buffer as unknown as Uint8Array);
}

/**
 * Wczytuje bajty pliku `playground/sklep.xlsx` z dysku. Ścieżka jest liczona
 * względem cwd procesu testowego (`ng test` uruchamiane z katalogu `app/`) —
 * `import.meta.url` w module współdzielonym między kilkoma spec-ami bywa
 * przepisywane przez bundler testowy na lokalizację chunku, nie źródła.
 */
export async function readPlaygroundWorkbookBytes(): Promise<{ bytes: ArrayBuffer; filePath: string }> {
  const filePath = path.resolve(process.cwd(), '../playground/sklep.xlsx');
  const buf = await readFile(filePath);
  return { bytes: toCleanArrayBuffer(buf), filePath };
}

/** Konwertuje Blob na ArrayBuffer. `Blob.arrayBuffer()` nie działa w jsdom, więc używamy FileReadera. */
export async function blobToArrayBuffer(blob: Blob): Promise<ArrayBuffer> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.onerror = () => reject(reader.error);
    reader.readAsArrayBuffer(blob);
  });
}

/** Buduje TableState z mapy id -> treść wiersza (do testów walidacji/store). */
export function buildTableState(sheetName: string, rows: Record<string, Record<string, CellValue>>): TableState {
  return {
    sheetName,
    rows: Object.fromEntries(Object.entries(rows).map(([id, content]) => [id, { id, sheetName, content }])),
    order: Object.keys(rows),
  };
}

/** Buduje puste stany manyToMany dla wszystkich relacji tego typu w schemacie. */
export function emptyManyToManyRelations(schema: WorkbookSchema): Record<string, ManyToManyRelationState> {
  return Object.fromEntries(
    schema.relations.filter((r) => r.type === 'manyToMany').map((r) => [r.name, { fromToSet: {}, toFromSet: {} }])
  );
}
