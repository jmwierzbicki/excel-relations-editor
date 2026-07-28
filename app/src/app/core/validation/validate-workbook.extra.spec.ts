import { SHOP_SCHEMA } from '../../schema/shop-schema';
import { buildTableState, emptyManyToManyRelations } from '../../testing/xlsx-test-utils';
import type { HasOneRelationState, ManyToManyRelationState, TableState } from '../model/workbook-state.types';
import { validateWorkbook } from './validate-workbook';

/**
 * Testy uzupełniające do validate-workbook.spec.ts: po jednym teście na
 * ONE_TO_ONE_VIOLATION, MISSING_REQUIRED_REL i DANGLING_JUNCTION
 * (DANGLING_FK jest już pokryty w istniejącym spec-u).
 */
describe('validateWorkbook — dodatkowe kody', () => {
  it('ONE_TO_ONE_VIOLATION: dwie karty lojalnościowe przypisane do tego samego klienta', () => {
    const tables: Record<string, TableState> = {
      Kategorie: buildTableState('Kategorie', {}),
      Tagi: buildTableState('Tagi', {}),
      Produkty: buildTableState('Produkty', {}),
      Klienci: buildTableState('Klienci', { 'KLI-1': { Imię: 'Jan', Nazwisko: 'Kowalski' } }),
      KartyLojalnościowe: buildTableState('KartyLojalnościowe', {
        'KRT-1': { NumerKarty: '001' },
        'KRT-2': { NumerKarty: '002' },
      }),
      Zamówienia: buildTableState('Zamówienia', {}),
      PozycjeZamówień: buildTableState('PozycjeZamówień', {}),
    };

    const hasOneRelations: Record<string, HasOneRelationState> = {
      'produkt-kategoria': { links: {} },
      'zamówienie-klient': { links: {} },
      'pozycja-zamówienie': { links: {} },
      'pozycja-produkt': { links: {} },
      'karta-klient': { links: { 'KRT-1': 'KLI-1', 'KRT-2': 'KLI-1' } },
    };

    const issues = validateWorkbook({
      schema: SHOP_SCHEMA,
      tables,
      hasOneRelations,
      manyToManyRelations: emptyManyToManyRelations(SHOP_SCHEMA),
    });

    const violations = issues.filter((issue) => issue.code === 'ONE_TO_ONE_VIOLATION');
    expect(violations.length).toBe(2);
    for (const violation of violations) {
      expect(violation.severity).toBe('error');
      expect(violation.sheet).toBe('KartyLojalnościowe');
      expect(violation.message).toContain('Jan Kowalski');
      expect(violation.message).not.toMatch(/\bFK\b/i);
      expect(violation.message).not.toMatch(/GUID/i);
    }
  });

  it('MISSING_REQUIRED_REL: produkt bez wskazanej (wymaganej) kategorii', () => {
    const tables: Record<string, TableState> = {
      Kategorie: buildTableState('Kategorie', {}),
      Tagi: buildTableState('Tagi', {}),
      Produkty: buildTableState('Produkty', { 'PRO-1': { Nazwa: 'Słuchawki bezprzewodowe' } }),
      Klienci: buildTableState('Klienci', {}),
      KartyLojalnościowe: buildTableState('KartyLojalnościowe', {}),
      Zamówienia: buildTableState('Zamówienia', {}),
      PozycjeZamówień: buildTableState('PozycjeZamówień', {}),
    };

    const hasOneRelations: Record<string, HasOneRelationState> = {
      'produkt-kategoria': { links: { 'PRO-1': null } },
      'zamówienie-klient': { links: {} },
      'pozycja-zamówienie': { links: {} },
      'pozycja-produkt': { links: {} },
      'karta-klient': { links: {} },
    };

    const issues = validateWorkbook({
      schema: SHOP_SCHEMA,
      tables,
      hasOneRelations,
      manyToManyRelations: emptyManyToManyRelations(SHOP_SCHEMA),
    });

    expect(issues.length).toBe(1);
    const [issue] = issues;
    expect(issue.code).toBe('MISSING_REQUIRED_REL');
    expect(issue.severity).toBe('error');
    expect(issue.sheet).toBe('Produkty');
    expect(issue.rowId).toBe('PRO-1');
    expect(issue.message).toContain('Słuchawki bezprzewodowe');
    expect(issue.message).not.toMatch(/\bFK\b/i);
    expect(issue.message).not.toMatch(/GUID/i);
  });

  it('DANGLING_JUNCTION: produkt połączony z tagiem, którego już nie ma', () => {
    const tables: Record<string, TableState> = {
      Kategorie: buildTableState('Kategorie', { 'KAT-1': { Nazwa: 'Elektronika' } }),
      Tagi: buildTableState('Tagi', {}),
      Produkty: buildTableState('Produkty', { 'PRO-1': { Nazwa: 'Klawiatura mechaniczna' } }),
      Klienci: buildTableState('Klienci', {}),
      KartyLojalnościowe: buildTableState('KartyLojalnościowe', {}),
      Zamówienia: buildTableState('Zamówienia', {}),
      PozycjeZamówień: buildTableState('PozycjeZamówień', {}),
    };

    const hasOneRelations: Record<string, HasOneRelationState> = {
      'produkt-kategoria': { links: { 'PRO-1': 'KAT-1' } },
      'zamówienie-klient': { links: {} },
      'pozycja-zamówienie': { links: {} },
      'pozycja-produkt': { links: {} },
      'karta-klient': { links: {} },
    };

    const manyToManyRelations: Record<string, ManyToManyRelationState> = {
      'produkt-tagi': { fromToSet: { 'PRO-1': ['TAG-999'] }, toFromSet: { 'TAG-999': ['PRO-1'] } },
    };

    const issues = validateWorkbook({ schema: SHOP_SCHEMA, tables, hasOneRelations, manyToManyRelations });

    expect(issues.length).toBe(1);
    const [issue] = issues;
    expect(issue.code).toBe('DANGLING_JUNCTION');
    expect(issue.severity).toBe('error');
    expect(issue.sheet).toBe('Produkty');
    expect(issue.rowId).toBe('PRO-1');
    expect(issue.message).toContain('Klawiatura mechaniczna');
    expect(issue.message).not.toMatch(/\bFK\b/i);
    expect(issue.message).not.toMatch(/GUID/i);
  });
});
