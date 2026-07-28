/// <reference types="node" />
import { mergeWorkbook } from '../core/merge/merge-workbook';
import type { MergeWorkbookState } from '../core/merge/merge-workbook.types';
import { parseWorkbookBuffer, type ParsedWorkbook } from '../core/parser/parse-workbook';
import type { ParsedWorkbookPayload } from '../core/parser/parser.types';
import { writeWorkbook } from '../core/writer/write-workbook';
import { SHOP_SCHEMA } from '../schema/shop-schema';
import { blobToArrayBuffer, buildTestWorkbookBuffer, readPlaygroundWorkbookBytes } from './xlsx-test-utils';

/**
 * Test integracyjny szwu scalanie -> eksport: wczytuje prawdziwy plik
 * `playground/sklep.xlsx`, scala go z inkrementem (2 nowe produkty + 1
 * duplikat treściowy istniejącego produktu) przez `mergeWorkbook`, zapisuje
 * scalony stan PRAWDZIWYM writerem (`writeWorkbook`, bez mocków) i ponownie
 * parsuje wynikowe bajty, by potwierdzić że dołożone wiersze faktycznie
 * wychodzą w pobieranym pliku xlsx.
 */
describe('szew scalanie -> eksport (mergeWorkbook -> writeWorkbook -> parseWorkbookBuffer, playground/sklep.xlsx)', () => {
  const PRODUKTY_COLUMNS = SHOP_SCHEMA.tables.find((t) => t.sheetName === 'Produkty')!.contentColumns;

  const NOWE_PRODUKTY: Array<Record<string, string | number | null>> = [
    {
      Nazwa: 'Nowy Produkt Testowy 1',
      Cena: 9.99,
      Opis: 'Opis testowy 1',
      Kategoria: 'TestKategoria',
      Tagi: 'test',
    },
    {
      Nazwa: 'Nowy Produkt Testowy 2',
      Cena: 19.99,
      Opis: 'Opis testowy 2',
      Kategoria: 'TestKategoria',
      Tagi: 'test',
    },
  ];

  let originalBytes: ArrayBuffer;
  let currentState: MergeWorkbookState;
  let baseOrder: string[];
  let duplicateOfId: string;
  let mergeResult: ReturnType<typeof mergeWorkbook>;
  let reparsed: ParsedWorkbook;

  beforeAll(async () => {
    const playground = await readPlaygroundWorkbookBytes();
    originalBytes = playground.bytes;

    const parsed1 = await parseWorkbookBuffer(originalBytes, SHOP_SCHEMA);
    currentState = {
      tables: parsed1.tables,
      hasOneRelations: parsed1.hasOneRelations,
      manyToManyRelations: parsed1.manyToManyRelations,
    };
    baseOrder = [...parsed1.tables['Produkty'].order];

    // Duplikat treściowy: kopiujemy dokładną treść istniejącego produktu (bez _id) — tak
    // wygląda typowy plik przyrostowy przygotowany ręcznie przez użytkownika.
    duplicateOfId = baseOrder[0];
    const duplicateContent = parsed1.tables['Produkty'].rows[duplicateOfId].content;
    const duplicateRow = PRODUKTY_COLUMNS.map((col) => duplicateContent[col] as string | number | null);

    const incrementBuffer = await buildTestWorkbookBuffer([
      {
        name: 'Produkty',
        headers: PRODUKTY_COLUMNS,
        rows: [...NOWE_PRODUKTY.map((row) => PRODUKTY_COLUMNS.map((col) => row[col] ?? null)), duplicateRow],
      },
    ]);

    const parsedIncrement = await parseWorkbookBuffer(incrementBuffer, SHOP_SCHEMA);
    const incomingPayload: ParsedWorkbookPayload = {
      ...parsedIncrement,
      originalBytes: incrementBuffer,
    };

    mergeResult = mergeWorkbook(currentState, incomingPayload, SHOP_SCHEMA);

    const blob = await writeWorkbook({
      originalBytes,
      schema: SHOP_SCHEMA,
      tables: mergeResult.state.tables,
      hasOneRelations: mergeResult.state.hasOneRelations,
      manyToManyRelations: mergeResult.state.manyToManyRelations,
    });
    const exportedBytes = await blobToArrayBuffer(blob);
    reparsed = await parseWorkbookBuffer(exportedBytes, SHOP_SCHEMA);
  });

  it('fixture: playground/sklep.xlsx ma 20 produktów bazowych (sanity dla dalszych asercji)', () => {
    expect(baseOrder.length).toBe(20);
  });

  it('mergeWorkbook: 2 nowe produkty dodane, 1 duplikat treściowy pominięty (summary + issue MERGE_DUPLICATE)', () => {
    expect(mergeResult.summary.added).toBe(2);
    expect(mergeResult.summary.skippedDuplicates).toBe(1);
    expect(mergeResult.summary.updated).toBe(0);

    const duplicateIssue = mergeResult.issues.find((issue) => issue.code === 'MERGE_DUPLICATE');
    expect(duplicateIssue).toBeDefined();
    expect(duplicateIssue?.sheet).toBe('Produkty');
    expect(duplicateIssue?.rowId).toBe(duplicateOfId);

    expect(mergeResult.state.tables['Produkty'].order.length).toBe(baseOrder.length + 2);
  });

  it('wyeksportowany plik zawiera arkusz Produkty z 22 wierszami (20 bazowych + 2 nowe)', () => {
    expect(reparsed.tables['Produkty'].order.length).toBe(22);
  });

  it('oba nowe produkty są obecne w wyeksportowanym arkuszu Produkty (po treści)', () => {
    const exportedContents = reparsed.tables['Produkty'].order.map(
      (id) => reparsed.tables['Produkty'].rows[id].content
    );
    for (const nowy of NOWE_PRODUKTY) {
      const found = exportedContents.some((content) =>
        PRODUKTY_COLUMNS.every((col) => content[col] === (nowy[col] ?? null))
      );
      expect(found).toBe(true);
    }
  });

  it('pominięty duplikat nie zdublował rekordu — w wyeksportowanym pliku treść istnieje dokładnie raz', () => {
    const duplicateContent = mergeResult.state.tables['Produkty'].rows[duplicateOfId].content;
    const matches = reparsed.tables['Produkty'].order.filter((id) => {
      const content = reparsed.tables['Produkty'].rows[id].content;
      return PRODUKTY_COLUMNS.every((col) => {
        const a = content[col];
        const b = duplicateContent[col];
        const at = a instanceof Date ? a.getTime() : a;
        const bt = b instanceof Date ? b.getTime() : b;
        return at === bt;
      });
    });
    expect(matches.length).toBe(1);
    expect(matches[0]).toBe(duplicateOfId);
  });

  it('istniejące wiersze i ich _id pozostają nietknięte (kolejność i treść pierwszych 20 produktów niezmienione)', () => {
    expect(reparsed.tables['Produkty'].order.slice(0, baseOrder.length)).toEqual(baseOrder);

    for (const id of baseOrder) {
      for (const col of PRODUKTY_COLUMNS) {
        const before = currentState.tables['Produkty'].rows[id].content[col];
        const after = reparsed.tables['Produkty'].rows[id].content[col];
        const bt = before instanceof Date ? before.getTime() : before;
        const at = after instanceof Date ? after.getTime() : after;
        expect(at).toEqual(bt);
      }
    }
  });
});
