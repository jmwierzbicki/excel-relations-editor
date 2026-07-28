import { Injectable, signal } from '@angular/core';

export interface SelectOption {
  id: string;
  label: string;
}

export type RelationPickerMode = 'hasOne' | 'manyToMany' | 'bulk' | 'select';

/** Kontekst żądania otwarcia współdzielonego modala wyboru powiązania. */
export interface RelationPickerRequest {
  mode: RelationPickerMode;
  relationName: string;
  /** Wiersze źródłowe: jeden dla hasOne/manyToMany, wiele dla akcji zbiorczej, puste dla 'select'. */
  sourceRowIds: string[];
  /** Element (zwykle przycisk komórki), do którego wraca fokus po zamknięciu. */
  triggerElement: HTMLElement;
  /** Wywoływane po udanym przypisaniu (hasOne/bulk), np. czyszczenie zaznaczenia w siatce. */
  onPicked?: (optionId: string) => void;
  /**
   * Tylko dla `mode: 'select'` — tryb wyboru BEZ zapisu do store'a, dla
   * formularzy tworzących jeszcze nieistniejący wiersz (np. nowy rekord):
   * `selectedIds` to aktualne zaznaczenie trzymane lokalnie przez wywołującego
   * (0..1 dla hasOne/oneToOne, 0..n dla manyToMany), `onChange` jest wołany po
   * KAŻDEJ zmianie zaznaczenia — modal nigdy nie mutuje store'a w tym trybie.
   */
  selection?: {
    selectedIds: string[];
    onChange: (ids: string[]) => void;
  };
}

/**
 * Jedna współdzielona instancja modala pickera relacji, hostowana raz na
 * poziomie workbench-page (a nie po jednym `<dialog>` per komórka — wirtualne
 * przewijanie recykluje komórki siatki, więc dropdown przycinany przez
 * viewport nie działa, a tysiące instancji dialogów per komórka byłoby
 * proszeniem się o kłopoty). Komórki i pasek akcji zbiorczych otwierają
 * modal przez ten serwis; mutacje wykonuje sam modal istniejącymi metodami
 * store'a (etykiety undo działają bez zmian).
 */
@Injectable({ providedIn: 'root' })
export class RelationPickerService {
  private readonly _request = signal<RelationPickerRequest | null>(null);
  readonly request = this._request.asReadonly();

  open(request: RelationPickerRequest): void {
    this._request.set(request);
  }

  close(): void {
    this._request.set(null);
  }
}
