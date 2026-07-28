/// <reference types="node" />
import { TestBed } from '@angular/core/testing';
import { patchState } from '@ngrx/signals';
import ExcelJS from 'exceljs';
import { readFile } from 'node:fs/promises';
import { parseWorkbookBuffer, type ParsedWorkbook } from '../core/parser/parse-workbook';
import { WorkbookStore } from '../core/store/workbook.store';
import { SHOP_SCHEMA } from '../schema/shop-schema';
import { blobToArrayBuffer, readPlaygroundWorkbookBytes } from './xlsx-test-utils';

const ID_ALPHABET = '23456789abcdefghjkmnpqrstuvwxyz';

const EXPECTED_ROW_COUNTS: Record<string, number> = {
  Kategorie: 6,
  Tagi: 8,
  Produkty: 20,
  Klienci: 12,
  KartyLojalnościowe: 9,
  Zamówienia: 15,
  PozycjeZamówień: 40,
};

/**
 * Test integracyjny na prawdziwym pliku `playground/sklep.xlsx` (tylko
 * odczyt z dysku — nigdy nie zapisujemy do niego). Sprawdza pełen cykl:
 * parse -> zbudowanie relacji (przez store) -> write -> ponowny parse.
 */
describe('round-trip: parse-workbook -> relacje -> write-workbook -> parse-workbook (playground/sklep.xlsx)', () => {
  let originalBytes: ArrayBuffer;
  let filePath: string;
  let parsed1: ParsedWorkbook;
  let parsed2: ParsedWorkbook;
  let exportedBytes: ArrayBuffer;

  let productA: string;
  let productB: string;
  let categoryX: string;
  let orderA: string;
  let customerX: string;
  let cardA: string;
  let customerY: string;
  let tagA: string;
  let tagB: string;

  beforeAll(async () => {
    const playground = await readPlaygroundWorkbookBytes();
    originalBytes = playground.bytes;
    filePath = playground.filePath;

    parsed1 = await parseWorkbookBuffer(originalBytes, SHOP_SCHEMA);

    TestBed.configureTestingModule({});
    const store = TestBed.inject(WorkbookStore);
    // Poza withMethods() TS zawęża typ store do StateSource (bez zapisu) — to
    // celowe ograniczenie API sklepu; test musi jawnie obejść je rzutowaniem,
    // by zaseedować stan bez przechodzenia przez Web Worker (loadFile).
    patchState(store as Parameters<typeof patchState>[0], {
      fileName: 'sklep.xlsx',
      originalBytes,
      tables: parsed1.tables,
      hasOneRelations: parsed1.hasOneRelations,
      manyToManyRelations: parsed1.manyToManyRelations,
      parseIssues: parsed1.issues,
      history: [],
      isDirty: false,
      isLoading: false,
    });

    productA = parsed1.tables['Produkty'].order[0];
    productB = parsed1.tables['Produkty'].order[1];
    categoryX = parsed1.tables['Kategorie'].order[2];
    orderA = parsed1.tables['Zamówienia'].order[0];
    customerX = parsed1.tables['Klienci'].order[3];
    cardA = parsed1.tables['KartyLojalnościowe'].order[0];
    customerY = parsed1.tables['Klienci'].order[4];
    tagA = parsed1.tables['Tagi'].order[0];
    tagB = parsed1.tables['Tagi'].order[1];

    // 2x hasOne
    store.setHasOne('produkt-kategoria', productA, categoryX);
    store.setHasOne('zamówienie-klient', orderA, customerX);
    // 1x oneToOne
    store.setHasOne('karta-klient', cardA, customerY);
    // 2x powiązanie manyToMany
    store.linkManyToMany('produkt-tagi', productB, tagA);
    store.linkManyToMany('produkt-tagi', productB, tagB);

    const blob = await store.exportWorkbook();
    exportedBytes = await blobToArrayBuffer(blob);
    parsed2 = await parseWorkbookBuffer(exportedBytes, SHOP_SCHEMA);
  });

  it('parsuje wszystkie 7 arkuszy z oczekiwaną liczbą wierszy, bez błędów/ostrzeżeń parsera, każdy wiersz ma poprawny _id', () => {
    expect(parsed1.issues).toEqual([]);

    for (const [sheetName, expectedCount] of Object.entries(EXPECTED_ROW_COUNTS)) {
      const tableDef = SHOP_SCHEMA.tables.find((t) => t.sheetName === sheetName);
      expect(tableDef).toBeDefined();
      const tableState = parsed1.tables[sheetName];
      expect(tableState.order.length).toBe(expectedCount);

      const idPattern = new RegExp(`^${tableDef!.idPrefix}-[${ID_ALPHABET}]{6}$`);
      for (const id of tableState.order) {
        expect(id).toMatch(idPattern);
      }
    }
  });

  it('po zapisie i ponownym odczycie liczba wierszy per arkusz się nie zmienia', () => {
    for (const [sheetName, expectedCount] of Object.entries(EXPECTED_ROW_COUNTS)) {
      expect(parsed2.tables[sheetName].order.length).toBe(expectedCount);
    }
  });

  it('nadane identyfikatory są stabilne (te same _id, w tej samej kolejności, po zapisie i ponownym odczycie)', () => {
    for (const tableDef of SHOP_SCHEMA.tables) {
      expect(parsed2.tables[tableDef.sheetName].order).toEqual(parsed1.tables[tableDef.sheetName].order);
    }
  });

  it('każda komórka treści pozostaje wartościowo identyczna z oryginałem we wszystkich 7 arkuszach', () => {
    for (const tableDef of SHOP_SCHEMA.tables) {
      const before = parsed1.tables[tableDef.sheetName];
      const after = parsed2.tables[tableDef.sheetName];
      expect(after.order.length).toBe(before.order.length);

      for (let i = 0; i < before.order.length; i++) {
        const beforeRow = before.rows[before.order[i]];
        const afterRow = after.rows[after.order[i]];
        for (const column of tableDef.contentColumns) {
          const beforeValue = beforeRow.content[column];
          const afterValue = afterRow.content[column];
          const bt = beforeValue instanceof Date ? beforeValue.getTime() : beforeValue;
          const at = afterValue instanceof Date ? afterValue.getTime() : afterValue;
          expect(at).toEqual(bt);
        }
      }
    }
  });

  it('kolumny systemowe _id/_fk_* są obecne i widoczne w wynikowym pliku', async () => {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(exportedBytes.slice(0));

    for (const tableDef of SHOP_SCHEMA.tables) {
      const worksheet = workbook.getWorksheet(tableDef.sheetName);
      expect(worksheet).toBeDefined();

      const headers = new Map<string, number>();
      worksheet!.getRow(1).eachCell({ includeEmpty: false }, (cell, colNumber) => {
        headers.set(String(cell.value), colNumber);
      });

      expect(headers.has('_id')).toBe(true);
      expect(worksheet!.getColumn(headers.get('_id')!).hidden).toBe(false);

      const fkRelations = SHOP_SCHEMA.relations.filter(
        (r) => (r.type === 'hasOne' || r.type === 'oneToOne') && r.fromSheet === tableDef.sheetName && r.fkColumnHeader
      );
      for (const relation of fkRelations) {
        expect(headers.has(relation.fkColumnHeader!)).toBe(true);
        expect(worksheet!.getColumn(headers.get(relation.fkColumnHeader!)!).hidden).toBe(false);
      }
    }
  });

  it('ustawione powiązania hasOne/oneToOne są zapisane pod kolumnami _fk_* i odczytywalne po ponownym parsowaniu', () => {
    expect(parsed2.hasOneRelations['produkt-kategoria'].links[productA]).toBe(categoryX);
    expect(parsed2.hasOneRelations['zamówienie-klient'].links[orderA]).toBe(customerX);
    expect(parsed2.hasOneRelations['karta-klient'].links[cardA]).toBe(customerY);
  });

  it('arkusz _rel_Produkty_Tagi istnieje, jest widoczny i zawiera poprawne pary ID', async () => {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(exportedBytes.slice(0));

    const worksheet = workbook.getWorksheet('_rel_Produkty_Tagi');
    expect(worksheet).toBeDefined();
    expect(worksheet!.state).not.toBe('hidden');

    const pairs: Array<[string, string]> = [];
    worksheet!.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return;
      pairs.push([String(row.getCell(1).value), String(row.getCell(2).value)]);
    });

    expect(pairs).toContainEqual([productB, tagA]);
    expect(pairs).toContainEqual([productB, tagB]);
    expect(pairs.length).toBe(2);

    expect([...parsed2.manyToManyRelations['produkt-tagi'].fromToSet[productB]].sort()).toEqual(
      [tagA, tagB].sort()
    );
  });

  it('plik na dysku pozostaje niezmieniony (odczyt po teście identyczny bajt-w-bajt z odczytem przed)', async () => {
    const before = Buffer.from(originalBytes);
    const after = await readFile(filePath);

    expect(after.length).toBe(before.length);
    expect(after.equals(before)).toBe(true);
  });
});
