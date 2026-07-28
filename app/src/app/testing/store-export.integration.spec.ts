/// <reference types="node" />
import { TestBed } from '@angular/core/testing';
import { patchState } from '@ngrx/signals';
import { parseWorkbookBuffer, type ParsedWorkbook } from '../core/parser/parse-workbook';
import { WorkbookStore } from '../core/store/workbook.store';
import { SHOP_SCHEMA } from '../schema/shop-schema';
import { blobToArrayBuffer, readPlaygroundWorkbookBytes } from './xlsx-test-utils';

/**
 * Test integracyjny szwu store -> eksport: wczytuje prawdziwy plik
 * `playground/sklep.xlsx`, dodaje nowy rekord (`createRow`) i edytuje
 * komórkę istniejącego rekordu (`updateCell`), zapisuje wynik PRAWDZIWYM
 * writerem (`store.exportWorkbook()`, bez mocków) i ponownie parsuje
 * wynikowe bajty, by potwierdzić że obie zmiany faktycznie trafiają do
 * pobieranego pliku xlsx.
 */
describe('szew store -> eksport (createRow + updateCell -> exportWorkbook -> parseWorkbookBuffer, playground/sklep.xlsx)', () => {
  const NEW_CONTENT = {
    Nazwa: 'Zupełnie Nowy Produkt Testowy',
    Cena: 42.5,
    Opis: 'Opis nowego produktu testowego',
    Kategoria: 'TestKategoria',
    Tagi: 'test',
  };
  const EDITED_NAME = 'Nazwa Zmieniona Testowo';

  let parsed1: ParsedWorkbook;
  let reparsed: ParsedWorkbook;
  let editedProductId: string;

  beforeAll(async () => {
    const playground = await readPlaygroundWorkbookBytes();
    const originalBytes = playground.bytes;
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

    editedProductId = parsed1.tables['Produkty'].order[0];

    store.createRow('Produkty', NEW_CONTENT);
    store.updateCell('Produkty', editedProductId, 'Nazwa', EDITED_NAME);

    const blob = await store.exportWorkbook();
    const exportedBytes = await blobToArrayBuffer(blob);
    reparsed = await parseWorkbookBuffer(exportedBytes, SHOP_SCHEMA);
  });

  it('wyeksportowany plik zawiera o jeden produkt więcej niż oryginał', () => {
    expect(reparsed.tables['Produkty'].order.length).toBe(parsed1.tables['Produkty'].order.length + 1);
  });

  it('nowo utworzony rekord jest obecny w eksporcie z pełną treścią', () => {
    const found = reparsed.tables['Produkty'].order.some((id) => {
      const content = reparsed.tables['Produkty'].rows[id].content;
      return Object.entries(NEW_CONTENT).every(([column, value]) => content[column] === value);
    });
    expect(found).toBe(true);
  });

  it('edytowana komórka istniejącego rekordu ma nową wartość w eksporcie', () => {
    const row = reparsed.tables['Produkty'].rows[editedProductId];
    expect(row).toBeDefined();
    expect(row.content['Nazwa']).toBe(EDITED_NAME);
  });
});
