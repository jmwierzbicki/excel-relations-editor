/// <reference types="node" />
import { SHOP_SCHEMA } from '../../schema/shop-schema';
import { readPlaygroundWorkbookBytes } from '../../testing/xlsx-test-utils';
import type { CellValue, TableState } from '../model/workbook-state.types';
import { parseWorkbookBuffer, type ParsedWorkbook } from '../parser/parse-workbook';
import { autoMatch } from './auto-match';
import type { AutoMatchInput, AutoMatchResult } from './auto-match.types';

function findRowIdWhere(table: TableState, predicate: (content: Record<string, CellValue>) => boolean): string {
  const id = table.order.find((rowId) => predicate(table.rows[rowId].content));
  if (!id) throw new Error(`Nie znaleziono pasującego wiersza w arkuszu ${table.sheetName}`);
  return id;
}

function findRowId(table: TableState, column: string, value: string): string {
  return findRowIdWhere(table, (content) => content[column] === value);
}

/**
 * Testy `autoMatch` (core/matching/auto-match.ts) na PRAWDZIWYM pliku
 * `playground/sklep.xlsx`, wczytanym przez rzeczywisty `parseWorkbookBuffer`
 * — te same drogi co w `testing/roundtrip.integration.spec.ts`. Liczności
 * per relacja (patrz test „dokładne liczności...") zostały zweryfikowane
 * niezależnym przeliczeniem tej samej treści arkuszy poza tym testem.
 */
describe('autoMatch — dane realne z playground/sklep.xlsx', () => {
  let parsed: ParsedWorkbook;
  let baseInput: AutoMatchInput;
  let result: AutoMatchResult;

  beforeAll(async () => {
    const { bytes } = await readPlaygroundWorkbookBytes();
    parsed = await parseWorkbookBuffer(bytes, SHOP_SCHEMA);
    baseInput = {
      schema: SHOP_SCHEMA,
      tables: parsed.tables,
      hasOneRelations: {},
      manyToManyRelations: {},
    };
    result = autoMatch(baseInput);
  });

  it('pułapka wielkości liter: pozycja zamówienia Z-2006 "mysz bezprzewodowa optic pro" trafia do confident z poprawnym produktem', () => {
    const pozycjeTable = parsed.tables['PozycjeZamówień'];
    const produktyTable = parsed.tables['Produkty'];
    const pozycjaId = findRowIdWhere(
      pozycjeTable,
      (c) => c['Zamówienie'] === 'Z-2006' && c['Produkt'] === 'mysz bezprzewodowa optic pro'
    );
    const produktId = findRowId(produktyTable, 'Nazwa', 'Mysz bezprzewodowa Optic Pro');

    const match = result.confident.find((c) => c.relationName === 'pozycja-produkt' && c.childRowId === pozycjaId);
    expect(match).toBeDefined();
    expect(match!.parentRowId).toBe(produktId);
  });

  it('pułapka literówki: zamówienie Z-2005 "Anna Kowalksa" trafia do uncertain z podpowiedzią "Anna Kowalska"', () => {
    const orderId = findRowId(parsed.tables['Zamówienia'], 'NumerZamówienia', 'Z-2005');

    const match = result.uncertain.find((u) => u.relationName === 'zamówienie-klient' && u.rowId === orderId);
    expect(match).toBeDefined();
    expect(match!.rawValue).toBe('Anna Kowalksa');
    expect(match!.suggestionLabel).toBe('Anna Kowalska');
  });

  it('pułapka braku: zamówienie Z-2013 "Robert Adamczyk" trafia do unresolved (brak takiego klienta w arkuszu Klienci)', () => {
    const orderId = findRowId(parsed.tables['Zamówienia'], 'NumerZamówienia', 'Z-2013');

    const match = result.unresolved.find((u) => u.relationName === 'zamówienie-klient' && u.rowId === orderId);
    expect(match).toBeDefined();
    expect(match!.rawValue).toBe('Robert Adamczyk');
  });

  it('większość jednoznacznych podpowiedzi trafia do confident — dokładne liczności per relacja i grupa', () => {
    expect(result.confident.length).toBe(122);
    expect(result.m2mConfident.length).toBe(31);
    expect(result.uncertain.length).toBe(1);
    expect(result.unresolved.length).toBe(1);

    const byRelation = (name: string) => result.confident.filter((c) => c.relationName === name).length;
    expect(byRelation('produkt-kategoria')).toBe(20);
    expect(byRelation('zamówienie-klient')).toBe(13);
    expect(byRelation('pozycja-zamówienie')).toBe(40);
    expect(byRelation('pozycja-produkt')).toBe(40);
    expect(byRelation('karta-klient')).toBe(9);
  });

  it('konkretna jednoznaczna para trafia do confident: „Mysz bezprzewodowa Optic Pro” -> kategoria „Elektronika”', () => {
    const produktId = findRowId(parsed.tables['Produkty'], 'Nazwa', 'Mysz bezprzewodowa Optic Pro');
    const kategoriaId = findRowId(parsed.tables['Kategorie'], 'Nazwa', 'Elektronika');

    const match = result.confident.find((c) => c.relationName === 'produkt-kategoria' && c.childRowId === produktId);
    expect(match).toBeDefined();
    expect(match!.parentRowId).toBe(kategoriaId);
  });

  it('pomijanie już ustawionych: wiersz z uprzednio ustawioną relacją nie pojawia się w żadnej grupie wyniku', () => {
    const pozycjeTable = parsed.tables['PozycjeZamówień'];
    const pozycjaId = findRowIdWhere(
      pozycjeTable,
      (c) => c['Zamówienie'] === 'Z-2006' && c['Produkt'] === 'mysz bezprzewodowa optic pro'
    );
    const anyProductId = parsed.tables['Produkty'].order[0];

    const inputWithLink: AutoMatchInput = {
      ...baseInput,
      hasOneRelations: {
        ...baseInput.hasOneRelations,
        'pozycja-produkt': { links: { [pozycjaId]: anyProductId } },
      },
    };

    const resultWithLink = autoMatch(inputWithLink);

    expect(
      resultWithLink.confident.some((c) => c.relationName === 'pozycja-produkt' && c.childRowId === pozycjaId)
    ).toBe(false);
    expect(resultWithLink.uncertain.some((u) => u.relationName === 'pozycja-produkt' && u.rowId === pozycjaId)).toBe(
      false
    );
    expect(
      resultWithLink.unresolved.some((u) => u.relationName === 'pozycja-produkt' && u.rowId === pozycjaId)
    ).toBe(false);

    const before = result.confident.filter((c) => c.relationName === 'pozycja-produkt').length;
    const after = resultWithLink.confident.filter((c) => c.relationName === 'pozycja-produkt').length;
    expect(after).toBe(before - 1);
  });

  it('M:N Produkty→Tagi: tagi „promocja” i „nowość” produktu „Mysz bezprzewodowa Optic Pro” trafiają do m2mConfident', () => {
    const produktId = findRowId(parsed.tables['Produkty'], 'Nazwa', 'Mysz bezprzewodowa Optic Pro');
    const promocjaId = findRowId(parsed.tables['Tagi'], 'Nazwa', 'promocja');
    const nowoscId = findRowId(parsed.tables['Tagi'], 'Nazwa', 'nowość');

    expect(result.m2mConfident.length).toBeGreaterThan(0);
    expect(result.m2mConfident).toContainEqual({
      relationName: 'produkt-tagi',
      fromRowId: produktId,
      toRowId: promocjaId,
    });
    expect(result.m2mConfident).toContainEqual({
      relationName: 'produkt-tagi',
      fromRowId: produktId,
      toRowId: nowoscId,
    });
  });
});
