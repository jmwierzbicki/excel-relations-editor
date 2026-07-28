import type { WorkbookSchema } from '../../schema/schema.types';
import { buildTestWorkbookBuffer } from '../../testing/xlsx-test-utils';
import { parseWorkbookBuffer } from './parse-workbook';

const ID_ALPHABET = '23456789abcdefghjkmnpqrstuvwxyz';

/** Mały, samodzielny schemat (jeden arkusz, bez relacji) do izolowanego testowania reguł ID/parsera. */
const RZECZY_SCHEMA: WorkbookSchema = {
  tables: [
    {
      sheetName: 'Rzeczy',
      idPrefix: 'RZ',
      labelTemplate: '{Nazwa}',
      contentColumns: ['Nazwa', 'Opis'],
    },
  ],
  relations: [],
};

describe('parseWorkbookBuffer — reguły ID', () => {
  it('wiersz bez _id dostaje nadany identyfikator w formacie PREFIKS-xxxxxx z bezpiecznego alfabetu', async () => {
    const buffer = await buildTestWorkbookBuffer([
      {
        name: 'Rzeczy',
        headers: ['Nazwa', 'Opis'],
        rows: [
          ['Krzesło', 'Drewniane'],
          ['Stół', 'Okrągły'],
        ],
      },
    ]);

    const parsed = await parseWorkbookBuffer(buffer, RZECZY_SCHEMA);

    expect(parsed.issues).toEqual([]);
    const table = parsed.tables['Rzeczy'];
    expect(table.order.length).toBe(2);
    const idPattern = new RegExp(`^RZ-[${ID_ALPHABET}]{6}$`);
    for (const id of table.order) {
      expect(id).toMatch(idPattern);
    }
    // dwa różne wiersze -> dwa różne identyfikatory
    expect(new Set(table.order).size).toBe(2);
  });

  it('duplikat _id z identyczną treścią -> ostrzeżenie DUPLICATE_ROW, duplikat pominięty', async () => {
    const buffer = await buildTestWorkbookBuffer([
      {
        name: 'Rzeczy',
        headers: ['_id', 'Nazwa', 'Opis'],
        rows: [
          ['RZ-abc234', 'Krzesło', 'Drewniane'],
          ['RZ-abc234', 'Krzesło', 'Drewniane'],
        ],
      },
    ]);

    const parsed = await parseWorkbookBuffer(buffer, RZECZY_SCHEMA);

    const table = parsed.tables['Rzeczy'];
    expect(table.order).toEqual(['RZ-abc234']);

    const duplicate = parsed.issues.find((issue) => issue.code === 'DUPLICATE_ROW');
    expect(duplicate).toBeDefined();
    expect(duplicate?.severity).toBe('warning');
    expect(duplicate?.sheet).toBe('Rzeczy');
    expect(duplicate?.rowId).toBe('RZ-abc234');
  });

  it('duplikat _id z różną treścią -> drugie wystąpienie dostaje świeży ID i ostrzeżenie DUPLICATE_ID', async () => {
    const buffer = await buildTestWorkbookBuffer([
      {
        name: 'Rzeczy',
        headers: ['_id', 'Nazwa', 'Opis'],
        rows: [
          ['RZ-abc234', 'Krzesło', 'Drewniane'],
          ['RZ-abc234', 'Stół', 'Okrągły'],
        ],
      },
    ]);

    const parsed = await parseWorkbookBuffer(buffer, RZECZY_SCHEMA);

    const table = parsed.tables['Rzeczy'];
    expect(table.order.length).toBe(2);
    expect(table.order[0]).toBe('RZ-abc234');
    const freshId = table.order[1];
    expect(freshId).not.toBe('RZ-abc234');
    expect(freshId).toMatch(new RegExp(`^RZ-[${ID_ALPHABET}]{6}$`));
    expect(table.rows[freshId].content['Nazwa']).toBe('Stół');

    const dupIdIssue = parsed.issues.find((issue) => issue.code === 'DUPLICATE_ID');
    expect(dupIdIssue).toBeDefined();
    expect(dupIdIssue?.severity).toBe('warning');
    expect(dupIdIssue?.sheet).toBe('Rzeczy');
    expect(dupIdIssue?.rowId).toBe(freshId);
    expect(dupIdIssue?.message).toContain('RZ-abc234');
    expect(dupIdIssue?.message).toContain(freshId);
  });

  it('arkusz spoza schematu -> ostrzeżenie UNKNOWN_SHEET, reszta plików parsowana normalnie', async () => {
    const buffer = await buildTestWorkbookBuffer([
      { name: 'Rzeczy', headers: ['Nazwa', 'Opis'], rows: [['Krzesło', 'Drewniane']] },
      { name: 'Losowy', headers: ['Foo'], rows: [['bar']] },
    ]);

    const parsed = await parseWorkbookBuffer(buffer, RZECZY_SCHEMA);

    const unknown = parsed.issues.find((issue) => issue.code === 'UNKNOWN_SHEET');
    expect(unknown).toBeDefined();
    expect(unknown?.severity).toBe('warning');
    expect(unknown?.sheet).toBe('Losowy');
    expect(parsed.tables['Rzeczy'].order.length).toBe(1);
  });

  it('brakująca wymagana kolumna -> błąd MISSING_COLUMN, wiersze arkusza pominięte', async () => {
    const buffer = await buildTestWorkbookBuffer([
      { name: 'Rzeczy', headers: ['Nazwa'], rows: [['Krzesło']] },
    ]);

    const parsed = await parseWorkbookBuffer(buffer, RZECZY_SCHEMA);

    const missingColumn = parsed.issues.find((issue) => issue.code === 'MISSING_COLUMN');
    expect(missingColumn).toBeDefined();
    expect(missingColumn?.severity).toBe('error');
    expect(missingColumn?.sheet).toBe('Rzeczy');
    expect(missingColumn?.message).toContain('Opis');
    expect(parsed.tables['Rzeczy']).toBeUndefined();
  });

  it('brakujący wymagany arkusz -> błąd MISSING_SHEET', async () => {
    const buffer = await buildTestWorkbookBuffer([{ name: 'Inny', headers: ['X'], rows: [] }]);

    const parsed = await parseWorkbookBuffer(buffer, RZECZY_SCHEMA);

    const missingSheet = parsed.issues.find((issue) => issue.code === 'MISSING_SHEET');
    expect(missingSheet).toBeDefined();
    expect(missingSheet?.severity).toBe('error');
    expect(missingSheet?.sheet).toBe('Rzeczy');
    expect(parsed.tables['Rzeczy']).toBeUndefined();

    // arkusz "Inny" nie jest znany schematowi -> osobne ostrzeżenie UNKNOWN_SHEET
    const unknown = parsed.issues.find((issue) => issue.code === 'UNKNOWN_SHEET');
    expect(unknown?.sheet).toBe('Inny');
  });
});
