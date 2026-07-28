import { TestBed } from '@angular/core/testing';
import { patchState } from '@ngrx/signals';
import { SHOP_SCHEMA } from '../../schema/shop-schema';
import { buildTableState, emptyManyToManyRelations } from '../../testing/xlsx-test-utils';
import { WorkbookStore } from './workbook.store';

function seedState(store: InstanceType<typeof WorkbookStore>): void {
  // Poza withMethods() TS zawęża typ store do StateSource (bez zapisu) — to
  // celowe ograniczenie API sklepu; testy muszą jawnie obejść je rzutowaniem,
  // by zaseedować stan bez przechodzenia przez Web Worker (loadFile).
  patchState(store as Parameters<typeof patchState>[0], {
    fileName: 'test.xlsx',
    originalBytes: new ArrayBuffer(0),
    tables: {
      Kategorie: buildTableState('Kategorie', {
        'KAT-1': { Nazwa: 'Elektronika' },
        'KAT-2': { Nazwa: 'Elektronika' }, // celowy duplikat etykiety
      }),
      Tagi: buildTableState('Tagi', {}),
      Produkty: buildTableState('Produkty', {
        'PRO-1': { Nazwa: 'Słuchawki' },
        'PRO-2': { Nazwa: 'Klawiatura' },
      }),
      Klienci: buildTableState('Klienci', { 'KLI-1': { Imię: 'Jan', Nazwisko: 'Kowalski' } }),
      KartyLojalnościowe: buildTableState('KartyLojalnościowe', {
        'KRT-1': { NumerKarty: '001' },
        'KRT-2': { NumerKarty: '002' },
      }),
      Zamówienia: buildTableState('Zamówienia', {}),
      PozycjeZamówień: buildTableState('PozycjeZamówień', {}),
    },
    hasOneRelations: {
      'produkt-kategoria': { links: { 'PRO-1': null, 'PRO-2': null } },
      'zamówienie-klient': { links: {} },
      'pozycja-zamówienie': { links: {} },
      'pozycja-produkt': { links: {} },
      'karta-klient': { links: { 'KRT-1': 'KLI-1', 'KRT-2': null } },
    },
    manyToManyRelations: emptyManyToManyRelations(SHOP_SCHEMA),
    parseIssues: [],
    history: [],
    isDirty: false,
    isLoading: false,
  });
}

describe('WorkbookStore', () => {
  let store: InstanceType<typeof WorkbookStore>;

  beforeEach(() => {
    TestBed.configureTestingModule({});
    store = TestBed.inject(WorkbookStore);
    seedState(store);
  });

  it('setHasOne przypisuje rodzica, a undo przywraca poprzedni stan i undoLabel jest po polsku', () => {
    expect(store.hasOneRelations()['produkt-kategoria'].links['PRO-1']).toBeNull();

    store.setHasOne('produkt-kategoria', 'PRO-1', 'KAT-1');

    expect(store.hasOneRelations()['produkt-kategoria'].links['PRO-1']).toBe('KAT-1');
    expect(store.canUndo()).toBe(true);
    expect(store.undoLabel()).toContain('Słuchawki');
    expect(store.undoLabel()).toContain('Elektronika');
    expect(store.undoLabel()).not.toMatch(/\bFK\b/i);

    store.undo();

    expect(store.hasOneRelations()['produkt-kategoria'].links['PRO-1']).toBeNull();
    expect(store.canUndo()).toBe(false);
    expect(store.isDirty()).toBe(false);
  });

  it('oneToOne: przypisanie nowego dziecka odpina poprzednie dziecko tego samego rodzica (kaskadowo)', () => {
    expect(store.hasOneRelations()['karta-klient'].links['KRT-1']).toBe('KLI-1');
    expect(store.hasOneRelations()['karta-klient'].links['KRT-2']).toBeNull();

    store.setHasOne('karta-klient', 'KRT-2', 'KLI-1');

    expect(store.hasOneRelations()['karta-klient'].links['KRT-2']).toBe('KLI-1');
    expect(store.hasOneRelations()['karta-klient'].links['KRT-1']).toBeNull();
  });

  it('bulkSetHasOne przypisuje jednego rodzica wielu dzieciom naraz w jednej pozycji historii', () => {
    store.bulkSetHasOne('produkt-kategoria', ['PRO-1', 'PRO-2'], 'KAT-1');

    expect(store.hasOneRelations()['produkt-kategoria'].links['PRO-1']).toBe('KAT-1');
    expect(store.hasOneRelations()['produkt-kategoria'].links['PRO-2']).toBe('KAT-1');
    expect(store.history().length).toBe(1);
    expect(store.undoLabel()).toContain('2');

    store.undo();

    expect(store.hasOneRelations()['produkt-kategoria'].links['PRO-1']).toBeNull();
    expect(store.hasOneRelations()['produkt-kategoria'].links['PRO-2']).toBeNull();
  });

  it('markSaved zeruje isDirty, nie ruszając historii undo', () => {
    store.setHasOne('produkt-kategoria', 'PRO-1', 'KAT-1');
    expect(store.isDirty()).toBe(true);

    store.markSaved();

    expect(store.isDirty()).toBe(false);
    expect(store.canUndo()).toBe(true);
  });

  it('labelFor rozróżnia rekordy o identycznej etykiecie dopiskiem identyfikatora', () => {
    expect(store.labelFor('Kategorie', 'KAT-1')).toBe('Elektronika (KAT-1)');
    expect(store.labelFor('Kategorie', 'KAT-2')).toBe('Elektronika (KAT-2)');
  });

  describe('createRow', () => {
    it('nadaje _id z prefiksem arkusza, dokłada wiersz na koniec i zapisuje treść', () => {
      const content = { Nazwa: 'Nowy Produkt', Cena: 9.99, Opis: 'Opis', Kategoria: 'Elektronika', Tagi: '' };
      const newId = store.createRow('Produkty', content);

      expect(newId).toMatch(/^PRO-[a-z0-9]{6}$/);
      expect(store.tables()['Produkty'].order.at(-1)).toBe(newId);
      expect(store.tables()['Produkty'].rows[newId].content).toEqual(content);
    });

    it('stosuje od razu relacje przekazane przy tworzeniu (hasOne i manyToMany)', () => {
      const tagId = store.createRow('Tagi', { Nazwa: 'Nowy Tag', Opis: '' });
      const productId = store.createRow(
        'Produkty',
        { Nazwa: 'Powiązany Produkt', Cena: 1, Opis: '', Kategoria: 'Elektronika', Tagi: 'Nowy Tag' },
        { hasOne: { 'produkt-kategoria': 'KAT-1' }, manyToMany: { 'produkt-tagi': [tagId] } }
      );

      expect(store.hasOneRelations()['produkt-kategoria'].links[productId]).toBe('KAT-1');
      expect(store.manyToManyRelations()['produkt-tagi'].fromToSet[productId]).toEqual([tagId]);
    });

    it('zapisuje dokładnie jeden wpis w historii i oznacza wiersz jako utworzony w sesji', () => {
      const newId = store.createRow('Produkty', { Nazwa: 'X', Cena: 1, Opis: '', Kategoria: '', Tagi: '' });

      expect(store.history().length).toBe(1);
      expect(store.sessionCreatedIds()[newId]).toBe(true);
    });

    it('undo usuwa nowy wiersz oraz nadane mu relacje i cofa wpis w sessionCreatedIds', () => {
      const productId = store.createRow(
        'Produkty',
        { Nazwa: 'Do cofnięcia', Cena: 1, Opis: '', Kategoria: 'Elektronika', Tagi: '' },
        { hasOne: { 'produkt-kategoria': 'KAT-1' } }
      );
      expect(store.sessionCreatedIds()[productId]).toBe(true);

      store.undo();

      expect(store.tables()['Produkty'].rows[productId]).toBeUndefined();
      expect(store.tables()['Produkty'].order).not.toContain(productId);
      expect(store.hasOneRelations()['produkt-kategoria'].links[productId]).toBeUndefined();
      expect(store.sessionCreatedIds()[productId]).toBeUndefined();
      expect(store.canUndo()).toBe(false);
    });
  });

  describe('updateCell', () => {
    it('aktualizuje wartość komórki, oznacza ją jako edytowaną i zapisuje jeden wpis historii', () => {
      store.updateCell('Produkty', 'PRO-1', 'Nazwa', 'Nowa Nazwa');

      expect(store.tables()['Produkty'].rows['PRO-1'].content['Nazwa']).toBe('Nowa Nazwa');
      expect(store.editedContent()['Produkty']?.['PRO-1']?.['Nazwa']).toBe(true);
      expect(store.history().length).toBe(1);
    });

    it('undo przywraca poprzednią wartość komórki i cofa flagę editedContent', () => {
      store.updateCell('Produkty', 'PRO-1', 'Nazwa', 'Nowa Nazwa');

      store.undo();

      expect(store.tables()['Produkty'].rows['PRO-1'].content['Nazwa']).toBe('Słuchawki');
      expect(store.editedContent()['Produkty']?.['PRO-1']?.['Nazwa']).toBeUndefined();
      expect(store.canUndo()).toBe(false);
    });
  });

  describe('deleteRow', () => {
    it('usuwa wiersz-dziecko: znika z rows/order, traci relację hasOne i pary M:N; dependentsCount liczy poprawnie przed usunięciem; jeden wpis historii; undo przywraca wszystko', () => {
      store.setHasOne('produkt-kategoria', 'PRO-1', 'KAT-1');
      const tagId = store.createRow('Tagi', { Nazwa: 'Sport', Opis: '' });
      store.linkManyToMany('produkt-tagi', 'PRO-1', tagId);

      expect(store.dependentsCount('Kategorie', 'KAT-1')).toBe(1);
      expect(store.dependentsCount('Produkty', 'PRO-1')).toBe(1);

      const historyBefore = store.history().length;
      store.deleteRow('Produkty', 'PRO-1');

      expect(store.history().length).toBe(historyBefore + 1);
      expect(store.tables()['Produkty'].rows['PRO-1']).toBeUndefined();
      expect(store.tables()['Produkty'].order).not.toContain('PRO-1');
      expect(store.hasOneRelations()['produkt-kategoria'].links['PRO-1']).toBeUndefined();
      expect(store.manyToManyRelations()['produkt-tagi'].fromToSet['PRO-1']).toEqual([]);
      expect(store.manyToManyRelations()['produkt-tagi'].toFromSet[tagId]).toEqual([]);

      store.undo();

      expect(store.tables()['Produkty'].rows['PRO-1']).toBeDefined();
      expect(store.tables()['Produkty'].order).toContain('PRO-1');
      expect(store.hasOneRelations()['produkt-kategoria'].links['PRO-1']).toBe('KAT-1');
      expect(store.manyToManyRelations()['produkt-tagi'].fromToSet['PRO-1']).toEqual([tagId]);
      expect(store.manyToManyRelations()['produkt-tagi'].toFromSet[tagId]).toEqual(['PRO-1']);
    });

    it('usunięcie wiersza-rodzica zeruje powiązanie hasOne u dzieci (dziecko nie znika); undo przywraca powiązanie', () => {
      store.setHasOne('produkt-kategoria', 'PRO-2', 'KAT-2');

      store.deleteRow('Kategorie', 'KAT-2');

      expect(store.tables()['Kategorie'].rows['KAT-2']).toBeUndefined();
      expect(store.tables()['Kategorie'].order).not.toContain('KAT-2');
      expect(store.tables()['Produkty'].rows['PRO-2']).toBeDefined();
      expect(store.hasOneRelations()['produkt-kategoria'].links['PRO-2']).toBeNull();

      store.undo();

      expect(store.tables()['Kategorie'].rows['KAT-2']).toBeDefined();
      expect(store.hasOneRelations()['produkt-kategoria'].links['PRO-2']).toBe('KAT-2');
    });
  });

  describe('findDuplicate', () => {
    it('wykrywa wiersz o identycznej treści (pierwszy w kolejności arkusza)', () => {
      const result = store.findDuplicate('Kategorie', { Nazwa: 'Elektronika' });

      expect(result?.id).toBe('KAT-1');
      expect(result?.label).toContain('Elektronika');
    });

    it('ignoruje treść całkowicie pustą, nawet jeśli identyczny pusty wiersz istnieje', () => {
      store.createRow('Kategorie', { Nazwa: '', Opis: null });

      expect(store.findDuplicate('Kategorie', { Nazwa: '', Opis: null })).toBeNull();
    });

    it('zwraca null dla treści unikalnej', () => {
      expect(store.findDuplicate('Kategorie', { Nazwa: 'Zupełnie nowa kategoria, nigdzie indziej' })).toBeNull();
    });
  });
});
