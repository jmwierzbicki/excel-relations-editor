import type { WorkbookSchema } from './schema.types';

/**
 * Schemat danych przykładowego sklepu. Kolumny „Kategoria”, „Tagi”, „Klient”,
 * „Zamówienie” i „Produkt" w treści arkuszy to zwykłe, ręcznie wpisywane przez
 * użytkownika podpowiedzi tekstowe — rdzeń domenowy ich nie interpretuje jako
 * powiązań; jedynymi nośnikami powiązań są kolumny systemowe `_fk_*` oraz
 * arkusze `_rel_*` opisane w `relations`.
 */
export const SHOP_SCHEMA: WorkbookSchema = {
  tables: [
    {
      sheetName: 'Kategorie',
      idPrefix: 'KAT',
      labelTemplate: '{Nazwa}',
      contentColumns: ['Nazwa', 'Opis'],
      columnHints: { Opis: 'long' },
    },
    {
      sheetName: 'Tagi',
      idPrefix: 'TAG',
      labelTemplate: '{Nazwa}',
      contentColumns: ['Nazwa', 'Opis'],
      columnHints: { Opis: 'long' },
    },
    {
      sheetName: 'Produkty',
      idPrefix: 'PRO',
      labelTemplate: '{Nazwa}',
      contentColumns: ['Nazwa', 'Cena', 'Opis', 'Kategoria', 'Tagi'],
      columnHints: { Cena: 'short', Opis: 'long' },
    },
    {
      sheetName: 'Klienci',
      idPrefix: 'KLI',
      labelTemplate: '{Imię} {Nazwisko}',
      contentColumns: ['Imię', 'Nazwisko', 'Email', 'Telefon', 'Miasto'],
    },
    {
      sheetName: 'KartyLojalnościowe',
      idPrefix: 'KRT',
      labelTemplate: '{NumerKarty}',
      contentColumns: ['NumerKarty', 'Punkty', 'DataWydania', 'Klient'],
      columnHints: { Punkty: 'short', DataWydania: 'short' },
    },
    {
      sheetName: 'Zamówienia',
      idPrefix: 'ZAM',
      labelTemplate: '{NumerZamówienia}',
      contentColumns: ['NumerZamówienia', 'DataZłożenia', 'Status', 'Klient', 'Uwagi'],
      columnHints: { DataZłożenia: 'short', Status: 'short', Uwagi: 'long' },
    },
    {
      sheetName: 'PozycjeZamówień',
      idPrefix: 'POZ',
      labelTemplate: '{Ilość} × {Produkt}',
      contentColumns: ['Zamówienie', 'Produkt', 'Ilość', 'CenaJednostkowa'],
      columnHints: { Ilość: 'short', CenaJednostkowa: 'short' },
    },
  ],
  relations: [
    {
      name: 'produkt-kategoria',
      type: 'hasOne',
      fromSheet: 'Produkty',
      toSheet: 'Kategorie',
      fkColumnHeader: '_fk_kategoria',
      required: true,
      sourceColumn: 'Kategoria',
    },
    {
      name: 'zamówienie-klient',
      type: 'hasOne',
      fromSheet: 'Zamówienia',
      toSheet: 'Klienci',
      fkColumnHeader: '_fk_klient',
      required: true,
      sourceColumn: 'Klient',
    },
    {
      name: 'pozycja-zamówienie',
      type: 'hasOne',
      fromSheet: 'PozycjeZamówień',
      toSheet: 'Zamówienia',
      fkColumnHeader: '_fk_zamówienie',
      required: true,
      sourceColumn: 'Zamówienie',
    },
    {
      name: 'pozycja-produkt',
      type: 'hasOne',
      fromSheet: 'PozycjeZamówień',
      toSheet: 'Produkty',
      fkColumnHeader: '_fk_produkt',
      required: true,
      sourceColumn: 'Produkt',
    },
    {
      name: 'karta-klient',
      type: 'oneToOne',
      fromSheet: 'KartyLojalnościowe',
      toSheet: 'Klienci',
      fkColumnHeader: '_fk_klient',
      required: true,
      sourceColumn: 'Klient',
    },
    {
      name: 'produkt-tagi',
      type: 'manyToMany',
      fromSheet: 'Produkty',
      toSheet: 'Tagi',
      junctionSheetName: '_rel_Produkty_Tagi',
      sourceColumn: 'Tagi',
    },
  ],
};
