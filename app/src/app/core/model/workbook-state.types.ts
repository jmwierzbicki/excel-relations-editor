/**
 * Modele stanu skoroszytu. Rdzeń traktuje je jako niemutowalne — każda
 * mutacja tworzy nowe obiekty/tablice zamiast modyfikować istniejące
 * (dzięki temu snapshoty użyte przez undo pozostają wiarygodne).
 */

export type CellValue = string | number | boolean | Date | null;

export interface RowRecord {
  id: string;
  sheetName: string;
  /** Treść wiersza, klucz = nagłówek kolumny treści (z TableDef.contentColumns). */
  content: Record<string, CellValue>;
}

export interface TableState {
  sheetName: string;
  /** Wiersze arkusza, klucz = `_id`. */
  rows: Record<string, RowRecord>;
  /** Kolejność wierszy w pliku (m.in. do zapisu pozycyjnego przez writer). */
  order: string[];
}

export interface HasOneRelationState {
  /** childRowId -> parentRowId (lub null, gdy nie przypisano). */
  links: Record<string, string | null>;
}

export interface ManyToManyRelationState {
  /** fromRowId -> lista powiązanych toRowId. */
  fromToSet: Record<string, string[]>;
  /** toRowId -> lista powiązanych fromRowId (indeks odwrotny). */
  toFromSet: Record<string, string[]>;
}
