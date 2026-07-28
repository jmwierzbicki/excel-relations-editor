export interface WorkbookSchema {
  tables: TableDef[];
  relations: RelationDef[];
}

export interface TableDef {
  sheetName: string; // np. 'Produkty'
  idPrefix: string; // np. 'PRO'
  labelTemplate: string; // np. '{Imię} {Nazwisko}' — placeholdery = nagłówki kolumn treści
  contentColumns: string[]; // nagłówki treści z wiersza 1, w kolejności
  /**
   * Podpowiedź szerokości pola w UI dla wybranych kolumn treści (klucz =
   * nagłówek). Brak wpisu dla kolumny = normalna szerokość.
   */
  columnHints?: Record<string, 'short' | 'long'>;
}

export type RelationType = 'hasOne' | 'oneToOne' | 'manyToMany';

export interface RelationDef {
  name: string; // np. 'produkt-kategoria'
  type: RelationType;
  fromSheet: string; // strona-dziecko (nosiciel FK) lub pierwsza strona M:N
  toSheet: string;
  fkColumnHeader?: string; // dla hasOne/oneToOne, np. '_fk_kategoria'
  junctionSheetName?: string; // dla manyToMany, np. '_rel_Produkty_Tagi'
  required?: boolean;
  /**
   * Nagłówek kolumny treści niosącej ręczną podpowiedź tekstową do
   * auto-dopasowania: po stronie dziecka (fromSheet) dla hasOne/oneToOne;
   * po stronie fromSheet, wartości rozdzielone przecinkami, dla manyToMany.
   * Rdzeń domenowy jej nie interpretuje jako powiązania — to tylko wejście
   * dla `core/matching`.
   */
  sourceColumn?: string;
}
