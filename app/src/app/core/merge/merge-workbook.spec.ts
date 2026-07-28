import type { WorkbookSchema } from '../../schema/schema.types';
import { buildTableState } from '../../testing/xlsx-test-utils';
import type { HasOneRelationState, ManyToManyRelationState } from '../model/workbook-state.types';
import type { Issue } from '../validation/validation.types';
import { mergeWorkbook } from './merge-workbook';
import type { MergeWorkbookState } from './merge-workbook.types';
import type { ParsedWorkbookPayload } from '../parser/parser.types';

/** Mały, samodzielny schemat (dwa arkusze + hasOne + manyToMany) do izolowanego testowania mergeWorkbook. */
const TEST_SCHEMA: WorkbookSchema = {
  tables: [
    { sheetName: 'Kategorie', idPrefix: 'KAT', labelTemplate: '{Nazwa}', contentColumns: ['Nazwa'] },
    { sheetName: 'Tagi', idPrefix: 'TAG', labelTemplate: '{Nazwa}', contentColumns: ['Nazwa'] },
    { sheetName: 'Rzeczy', idPrefix: 'RZ', labelTemplate: '{Nazwa}', contentColumns: ['Nazwa', 'Opis'] },
  ],
  relations: [
    {
      name: 'rzecz-kategoria',
      type: 'hasOne',
      fromSheet: 'Rzeczy',
      toSheet: 'Kategorie',
      fkColumnHeader: '_fk_kategoria',
      required: false,
      sourceColumn: 'Kategoria',
    },
    {
      name: 'rzecz-tagi',
      type: 'manyToMany',
      fromSheet: 'Rzeczy',
      toSheet: 'Tagi',
      junctionSheetName: '_rel_Rzeczy_Tagi',
      sourceColumn: 'Tagi',
    },
  ],
};

/** Buduje pusty ParsedWorkbookPayload (bez danych), do rozszerzania w poszczególnych testach. */
function emptyIncoming(): ParsedWorkbookPayload {
  return {
    tables: {},
    hasOneRelations: { 'rzecz-kategoria': { links: {} } },
    manyToManyRelations: { 'rzecz-tagi': { fromToSet: {}, toFromSet: {} } },
    issues: [],
    originalBytes: new ArrayBuffer(0),
  };
}

function emptyCurrent(): MergeWorkbookState {
  return {
    tables: {
      Kategorie: buildTableState('Kategorie', {}),
      Tagi: buildTableState('Tagi', {}),
      Rzeczy: buildTableState('Rzeczy', {}),
    },
    hasOneRelations: { 'rzecz-kategoria': { links: {} } },
    manyToManyRelations: { 'rzecz-tagi': { fromToSet: {}, toFromSet: {} } },
  };
}

describe('mergeWorkbook — upsert po _id', () => {
  it('istniejący _id: treść wiersza jest podmieniona, a relacja hasOne z bieżącej sesji pozostaje nietknięta', () => {
    const current = emptyCurrent();
    current.tables['Rzeczy'] = buildTableState('Rzeczy', {
      'RZ-001': { Nazwa: 'Stary', Opis: 'A' },
    });
    current.hasOneRelations['rzecz-kategoria'] = { links: { 'RZ-001': 'KAT-sesja' } };

    const incoming = emptyIncoming();
    incoming.tables['Rzeczy'] = buildTableState('Rzeczy', {
      'RZ-001': { Nazwa: 'Nowy', Opis: 'B' },
    });
    // Plik przyrostowy "próbuje" nadpisać relację innym rodzicem — ma być zignorowane dla wiersza już obecnego w sesji.
    incoming.hasOneRelations['rzecz-kategoria'] = { links: { 'RZ-001': 'KAT-z-pliku' } };

    const result = mergeWorkbook(current, incoming, TEST_SCHEMA);

    expect(result.state.tables['Rzeczy'].rows['RZ-001'].content).toEqual({ Nazwa: 'Nowy', Opis: 'B' });
    expect(result.state.tables['Rzeczy'].order).toEqual(['RZ-001']);
    expect(result.state.hasOneRelations['rzecz-kategoria'].links['RZ-001']).toBe('KAT-sesja');
    expect(result.summary).toEqual({ added: 0, updated: 1, skippedDuplicates: 0 });
    expect(result.issues).toEqual([]);
  });
});

describe('mergeWorkbook — dodanie nowego wiersza', () => {
  it('nieznany _id, brak duplikatu treści: wiersz dochodzi do rows/order wraz z relacjami niesionymi przez plik', () => {
    const current = emptyCurrent();
    current.tables['Rzeczy'] = buildTableState('Rzeczy', {
      'RZ-001': { Nazwa: 'Istniejący', Opis: 'X' },
    });

    const incoming = emptyIncoming();
    incoming.tables['Rzeczy'] = buildTableState('Rzeczy', {
      'RZ-002': { Nazwa: 'Świeży', Opis: 'Y' },
    });
    incoming.hasOneRelations['rzecz-kategoria'] = { links: { 'RZ-002': 'KAT-nowa' } };
    incoming.manyToManyRelations['rzecz-tagi'] = {
      fromToSet: { 'RZ-002': ['TAG-1', 'TAG-2'] },
      toFromSet: { 'TAG-1': ['RZ-002'], 'TAG-2': ['RZ-002'] },
    };

    const result = mergeWorkbook(current, incoming, TEST_SCHEMA);

    expect(result.state.tables['Rzeczy'].rows['RZ-002'].content).toEqual({ Nazwa: 'Świeży', Opis: 'Y' });
    expect(result.state.tables['Rzeczy'].order).toEqual(['RZ-001', 'RZ-002']);
    expect(result.state.hasOneRelations['rzecz-kategoria'].links['RZ-002']).toBe('KAT-nowa');
    expect([...result.state.manyToManyRelations['rzecz-tagi'].fromToSet['RZ-002']].sort()).toEqual([
      'TAG-1',
      'TAG-2',
    ]);
    expect(result.summary).toEqual({ added: 1, updated: 0, skippedDuplicates: 0 });
    expect(result.issues).toEqual([]);
  });
});

describe('mergeWorkbook — duplikat treści', () => {
  it('wiersz bez odpowiednika po _id, ale identyczny treścią z istniejącym -> pominięty, issue MERGE_DUPLICATE, stan bez zmian', () => {
    const current = emptyCurrent();
    current.tables['Rzeczy'] = buildTableState('Rzeczy', {
      'RZ-001': { Nazwa: 'Stół', Opis: 'Okrągły' },
    });

    const incoming = emptyIncoming();
    incoming.tables['Rzeczy'] = buildTableState('Rzeczy', {
      'RZ-999': { Nazwa: 'Stół', Opis: 'Okrągły' },
    });

    const result = mergeWorkbook(current, incoming, TEST_SCHEMA);

    expect(result.state.tables['Rzeczy'].order).toEqual(['RZ-001']);
    expect(result.state.tables['Rzeczy'].rows['RZ-999']).toBeUndefined();
    expect(result.summary).toEqual({ added: 0, updated: 0, skippedDuplicates: 1 });

    const duplicateIssue = result.issues.find((issue: Issue) => issue.code === 'MERGE_DUPLICATE');
    expect(duplicateIssue).toBeDefined();
    expect(duplicateIssue?.severity).toBe('warning');
    expect(duplicateIssue?.sheet).toBe('Rzeczy');
    expect(duplicateIssue?.rowId).toBe('RZ-001');
  });
});

describe('mergeWorkbook — arkusz spoza schematu', () => {
  it('arkusz, którego nie ma w schema.tables -> issue MERGE_UNKNOWN_SHEET, brak zmian w stanie', () => {
    const current = emptyCurrent();

    const incoming = emptyIncoming();
    incoming.tables['Nieznany'] = buildTableState('Nieznany', {
      'X-001': { Cokolwiek: 'wartość' },
    });

    const result = mergeWorkbook(current, incoming, TEST_SCHEMA);

    expect(result.state.tables['Nieznany']).toBeUndefined();
    expect(result.summary).toEqual({ added: 0, updated: 0, skippedDuplicates: 0 });

    const unknownIssue = result.issues.find((issue: Issue) => issue.code === 'MERGE_UNKNOWN_SHEET');
    expect(unknownIssue).toBeDefined();
    expect(unknownIssue?.severity).toBe('warning');
    expect(unknownIssue?.sheet).toBe('Nieznany');
  });
});

describe('mergeWorkbook — brak naruszeń poza inkrementem', () => {
  it('wiersze i relacje spoza inkrementu (inny arkusz) pozostają nietknięte', () => {
    const current = emptyCurrent();
    current.tables['Kategorie'] = buildTableState('Kategorie', {
      'KAT-001': { Nazwa: 'Meble' },
    });
    current.tables['Rzeczy'] = buildTableState('Rzeczy', {
      'RZ-001': { Nazwa: 'Krzesło', Opis: 'Drewniane' },
    });
    current.hasOneRelations['rzecz-kategoria'] = { links: { 'RZ-001': 'KAT-001' } };
    const originalKategorieTable = current.tables['Kategorie'];
    const originalHasOneState = current.hasOneRelations['rzecz-kategoria'];

    const incoming = emptyIncoming();
    incoming.tables['Rzeczy'] = buildTableState('Rzeczy', {
      'RZ-002': { Nazwa: 'Stół', Opis: 'Okrągły' },
    });

    const result = mergeWorkbook(current, incoming, TEST_SCHEMA);

    // Arkusz Kategorie w ogóle nie występuje w inkremencie -> obiekt tabeli powinien pozostać tym samym stanem.
    expect(result.state.tables['Kategorie']).toBe(originalKategorieTable);
    expect(result.state.tables['Kategorie'].rows['KAT-001'].content).toEqual({ Nazwa: 'Meble' });
    // Relacja hasOne nie miała nowo dodanych wierszy w Rzeczy dotyczących RZ-001 -> jej wpis pozostaje.
    expect(result.state.hasOneRelations['rzecz-kategoria'].links['RZ-001']).toBe('KAT-001');
    expect(result.state.hasOneRelations['rzecz-kategoria']).not.toBe(originalHasOneState); // nowy obiekt (dopisano RZ-002=null), ale bez utraty istniejącego wpisu
    expect(result.state.tables['Rzeczy'].order).toEqual(['RZ-001', 'RZ-002']);
  });
});
