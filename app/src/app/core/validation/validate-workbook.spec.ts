import { SHOP_SCHEMA } from '../../schema/shop-schema';
import type {
  CellValue,
  HasOneRelationState,
  ManyToManyRelationState,
  TableState,
} from '../model/workbook-state.types';
import { validateWorkbook } from './validate-workbook';

function table(sheetName: string, rows: Record<string, Record<string, CellValue>>): TableState {
  return {
    sheetName,
    rows: Object.fromEntries(
      Object.entries(rows).map(([id, content]) => [id, { id, sheetName, content }])
    ),
    order: Object.keys(rows),
  };
}

function emptyManyToMany(): Record<string, ManyToManyRelationState> {
  return Object.fromEntries(
    SHOP_SCHEMA.relations
      .filter((r) => r.type === 'manyToMany')
      .map((r) => [r.name, { fromToSet: {}, toFromSet: {} }])
  );
}

describe('validateWorkbook', () => {
  it('happy path: nie zgłasza problemów, gdy wszystkie wymagane powiązania są spójne', () => {
    const tables: Record<string, TableState> = {
      Kategorie: table('Kategorie', { 'KAT-1': { Nazwa: 'Elektronika' } }),
      Tagi: table('Tagi', {}),
      Produkty: table('Produkty', { 'PRO-1': { Nazwa: 'Słuchawki' } }),
      Klienci: table('Klienci', { 'KLI-1': { Imię: 'Jan', Nazwisko: 'Kowalski' } }),
      KartyLojalnościowe: table('KartyLojalnościowe', { 'KRT-1': { NumerKarty: '001' } }),
      Zamówienia: table('Zamówienia', { 'ZAM-1': { NumerZamówienia: 'ZK-2024-001' } }),
      PozycjeZamówień: table('PozycjeZamówień', { 'POZ-1': { Ilość: 2 } }),
    };

    const hasOneRelations: Record<string, HasOneRelationState> = {
      'produkt-kategoria': { links: { 'PRO-1': 'KAT-1' } },
      'zamówienie-klient': { links: { 'ZAM-1': 'KLI-1' } },
      'pozycja-zamówienie': { links: { 'POZ-1': 'ZAM-1' } },
      'pozycja-produkt': { links: { 'POZ-1': 'PRO-1' } },
      'karta-klient': { links: { 'KRT-1': 'KLI-1' } },
    };

    const issues = validateWorkbook({
      schema: SHOP_SCHEMA,
      tables,
      hasOneRelations,
      manyToManyRelations: emptyManyToMany(),
    });

    expect(issues).toEqual([]);
  });

  it('zgłasza DANGLING_FK, gdy zamówienie wskazuje klienta, którego już nie ma', () => {
    const tables: Record<string, TableState> = {
      Kategorie: table('Kategorie', { 'KAT-1': { Nazwa: 'Elektronika' } }),
      Tagi: table('Tagi', {}),
      Produkty: table('Produkty', { 'PRO-1': { Nazwa: 'Słuchawki' } }),
      Klienci: table('Klienci', {}),
      KartyLojalnościowe: table('KartyLojalnościowe', {}),
      Zamówienia: table('Zamówienia', { 'ZAM-1': { NumerZamówienia: 'ZK-2024-003' } }),
      PozycjeZamówień: table('PozycjeZamówień', {}),
    };

    const hasOneRelations: Record<string, HasOneRelationState> = {
      'produkt-kategoria': { links: { 'PRO-1': 'KAT-1' } },
      'zamówienie-klient': { links: { 'ZAM-1': 'KLI-999' } },
      'pozycja-zamówienie': { links: {} },
      'pozycja-produkt': { links: {} },
      'karta-klient': { links: {} },
    };

    const issues = validateWorkbook({
      schema: SHOP_SCHEMA,
      tables,
      hasOneRelations,
      manyToManyRelations: emptyManyToMany(),
    });

    const danglingFk = issues.find((issue) => issue.code === 'DANGLING_FK');
    expect(danglingFk).toBeDefined();
    expect(danglingFk?.sheet).toBe('Zamówienia');
    expect(danglingFk?.rowId).toBe('ZAM-1');
    expect(danglingFk?.severity).toBe('error');
    expect(danglingFk?.message).toContain('ZK-2024-003');
  });
});
