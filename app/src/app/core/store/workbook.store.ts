import { computed } from '@angular/core';
import { patchState, signalStore, withComputed, withMethods, withState } from '@ngrx/signals';
import { SHOP_SCHEMA } from '../../schema/shop-schema';
import type { RelationDef, TableDef } from '../../schema/schema.types';
import { generateRowId } from '../id/generate-id';
import { buildLabelIndex, formatLabel } from '../model/labels';
import { addPair, removePair } from '../model/many-to-many';
import type {
  CellValue,
  HasOneRelationState,
  ManyToManyRelationState,
  TableState,
} from '../model/workbook-state.types';
import { autoMatch, evaluateHint } from '../matching/auto-match';
import { contentEquals, mergeWorkbook } from '../merge/merge-workbook';
import type { MergeSummary } from '../merge/merge-workbook.types';
import { parseWorkbookInWorker } from '../parser/parser-client';
import type { Issue } from '../validation/validation.types';
import { validateWorkbook } from '../validation/validate-workbook';
import { writeWorkbook } from '../writer/write-workbook';

/**
 * Część stanu, która wchodzi w skład snapshotu undo — czyli wszystko, co
 * zmieniają mutacje domenowe (bez historii i flagi isDirty, które są
 * pochodną samej listy snapshotów).
 */
interface WorkbookSnapshot {
  fileName: string | null;
  originalBytes: ArrayBuffer | null;
  tables: Record<string, TableState>;
  hasOneRelations: Record<string, HasOneRelationState>;
  manyToManyRelations: Record<string, ManyToManyRelationState>;
  parseIssues: Issue[];
  /** Identyfikatory wierszy utworzonych w aplikacji (nie z pliku) w bieżącej sesji. */
  sessionCreatedIds: Record<string, true>;
  /** sheetName -> rowId -> nagłówek kolumny treści edytowanej w aplikacji -> true. */
  editedContent: Record<string, Record<string, Record<string, true>>>;
}

interface HistoryEntry {
  /** Nazwa akcji do cofnięcia, po polsku (wymaganie UX). */
  label: string;
  snapshot: WorkbookSnapshot;
}

interface WorkbookStoreState extends WorkbookSnapshot {
  history: HistoryEntry[];
  isDirty: boolean;
  isLoading: boolean;
  /**
   * Licznik zakończonych wczytań pliku (`loadFile`), inkrementowany przy
   * każdym wczytaniu — również ponownym wczytaniu pliku o tej samej nazwie.
   * Celowo poza `WorkbookSnapshot` (undo go nie dotyczy). Używany przez UI
   * (np. prompt auto-dopasowania) do wykrycia „nowego wczytania” niezależnie
   * od tego, czy nazwa pliku się zmieniła.
   */
  loadCount: number;
  /**
   * Komórki zgłoszone do ręcznego przeglądu przez ostatnie uruchomienie
   * auto-dopasowania (niepewne/nierozpoznane — pewne i puste nigdy tu nie
   * trafiają). Celowo poza `WorkbookSnapshot` — to wynik analizy, nie stan
   * domenowy, więc undo go nie przywraca. Same przez się NIE są ostrzeżeniami:
   * `issues` computed przelicza je na bieżąco względem aktualnego stanu
   * (patrz `autoMatchIssues` w `withComputed`), więc znikają automatycznie,
   * gdy użytkownik ustawi relację ręcznie albo dopasowanie stanie się
   * jednoznaczne (np. po dołączeniu brakującego rekordu).
   */
  autoMatchFlagged: { relationName: string; childRowId: string }[];
  /**
   * Ostrzeżenia z ostatniego dołączenia pliku (`mergeFile`) — pominięte
   * duplikaty, nieznane arkusze, przeniesione problemy parsowania
   * inkrementu. Tak jak `autoMatchFlagged`, celowo poza `WorkbookSnapshot`.
   */
  mergeIssues: Issue[];
  /**
   * Podsumowanie ostatniej akcji zbiorczej (dołączenie pliku / auto-
   * dopasowanie) do wyświetlenia użytkownikowi. Celowo poza
   * `WorkbookSnapshot` — to komunikat UI, nie stan domenowy, więc undo go
   * nie przywraca.
   */
  lastActionSummary: { kind: 'merge' | 'autoMatch'; lines: string[] } | null;
}

const initialState: WorkbookStoreState = {
  fileName: null,
  originalBytes: null,
  tables: {},
  hasOneRelations: {},
  manyToManyRelations: {},
  parseIssues: [],
  sessionCreatedIds: {},
  editedContent: {},
  history: [],
  isDirty: false,
  isLoading: false,
  loadCount: 0,
  autoMatchFlagged: [],
  mergeIssues: [],
  lastActionSummary: null,
};

const relationDefOf = (relationName: string): RelationDef => {
  const relation = SHOP_SCHEMA.relations.find((r) => r.name === relationName);
  if (!relation) throw new Error(`Nieznana relacja: ${relationName}`);
  return relation;
};

const tableDefOf = (sheetName: string): TableDef | undefined =>
  SHOP_SCHEMA.tables.find((t) => t.sheetName === sheetName);

const labelForRowOf = (tables: Record<string, TableState>, sheetName: string, rowId: string): string => {
  const def = tableDefOf(sheetName);
  const table = tables[sheetName];
  if (!def || !table?.rows[rowId]) return rowId;
  return buildLabelIndex(def, Object.values(table.rows)).get(rowId) ?? rowId;
};

/** Czy treść wiersza jest całkowicie pusta (jak przy pomijaniu pustych wierszy w parserze). */
const isContentEmpty = (content: Record<string, CellValue>): boolean =>
  Object.values(content).every((value) => value === null || value === '');

/**
 * Czy relacja dla danego wiersza `fromSheet` jest już ustawiona? Dla hasOne/
 * oneToOne jednoznaczne (link != null); dla manyToMany traktujemy „istnieje
 * jakiekolwiek powiązanie tego wiersza” jako rozwiązane (patrz uwaga o M:N
 * w treści zadania — pełna precyzja per token nie jest tu wymagana).
 */
const isRelationResolvedFor = (
  relation: RelationDef,
  childRowId: string,
  hasOneRelations: Record<string, HasOneRelationState>,
  manyToManyRelations: Record<string, ManyToManyRelationState>
): boolean => {
  if (relation.type === 'hasOne' || relation.type === 'oneToOne') {
    return (hasOneRelations[relation.name]?.links[childRowId] ?? null) !== null;
  }
  return (manyToManyRelations[relation.name]?.fromToSet[childRowId] ?? []).length > 0;
};

export const WorkbookStore = signalStore(
  { providedIn: 'root' },
  withState(initialState),
  withComputed((store) => {
    /**
     * Ostrzeżenia auto-dopasowania przeliczane REAKTYWNIE z `autoMatchFlagged`
     * względem bieżącego stanu (relacji i treści arkuszy) — nie są zamrożoną
     * migawką z momentu kliknięcia „Dopasuj automatycznie”. Wiersz znika z
     * listy, gdy relacja została ustawiona ręcznie ALBO gdy `evaluateHint`
     * uzna teraz podpowiedź za jednoznaczną (np. po dołączeniu brakującego
     * rekordu przez scalanie).
     */
    const autoMatchIssues = computed<Issue[]>(() => {
      const tables = store.tables();
      const hasOneRelations = store.hasOneRelations();
      const manyToManyRelations = store.manyToManyRelations();
      const issues: Issue[] = [];

      for (const { relationName, childRowId } of store.autoMatchFlagged()) {
        const relation = relationDefOf(relationName);
        if (isRelationResolvedFor(relation, childRowId, hasOneRelations, manyToManyRelations)) continue;

        const childRow = tables[relation.fromSheet]?.rows[childRowId];
        if (!childRow) continue; // wiersz usunięty w międzyczasie

        const hint = evaluateHint(relation, childRow, tables, SHOP_SCHEMA);
        if (hint.kind === 'confident' || hint.kind === 'empty') continue;

        const rowLabel = labelForRowOf(tables, relation.fromSheet, childRowId);

        if (hint.kind === 'uncertain') {
          const message = hint.suggestionLabel
            ? `Pole „${relation.sourceColumn}” = „${hint.rawValue}” w rekordzie „${rowLabel}” (arkusz „${relation.fromSheet}”) — czy chodziło o „${hint.suggestionLabel}”? Ustaw ręcznie.`
            : `Pole „${relation.sourceColumn}” = „${hint.rawValue}” w rekordzie „${rowLabel}” (arkusz „${relation.fromSheet}”) pasuje do kilku rekordów w arkuszu „${relation.toSheet}”. Ustaw ręcznie.`;
          issues.push({
            severity: 'warning',
            code: 'AUTO_MATCH_UNCERTAIN',
            sheet: relation.fromSheet,
            rowId: childRowId,
            message,
          });
        } else {
          issues.push({
            severity: 'warning',
            code: 'AUTO_MATCH_UNRESOLVED',
            sheet: relation.fromSheet,
            rowId: childRowId,
            message: `Nie znaleziono rekordu „${hint.rawValue}” dla pola „${relation.sourceColumn}” w rekordzie „${rowLabel}” (arkusz „${relation.fromSheet}”).`,
          });
        }
      }

      return issues;
    });

    return {
      autoMatchIssues,
      /**
       * Wszystkie problemy: błędy/ostrzeżenia z parsowania + przeliczone na
       * bieżąco relacyjne + ostrzeżenia z ostatniego auto-dopasowania
       * (przeliczone reaktywnie, patrz `autoMatchIssues` wyżej) + ostrzeżenia
       * z ostatniego dołączenia pliku.
       */
      issues: computed<Issue[]>(() => [
        ...store.parseIssues(),
        ...validateWorkbook({
          schema: SHOP_SCHEMA,
          tables: store.tables(),
          hasOneRelations: store.hasOneRelations(),
          manyToManyRelations: store.manyToManyRelations(),
        }),
        ...autoMatchIssues(),
        ...store.mergeIssues(),
      ]),
      canUndo: computed(() => store.history().length > 0),
      undoLabel: computed(() => store.history().at(-1)?.label ?? null),
      /** Liczba wpisów w historii undo (do wskazania „ile kroków wstecz” w UI). */
      undoDepth: computed(() => store.history().length),
    };
  }),
  withMethods((store) => {
    const snapshotOf = (): WorkbookSnapshot => ({
      fileName: store.fileName(),
      originalBytes: store.originalBytes(),
      tables: store.tables(),
      hasOneRelations: store.hasOneRelations(),
      manyToManyRelations: store.manyToManyRelations(),
      parseIssues: store.parseIssues(),
      sessionCreatedIds: store.sessionCreatedIds(),
      editedContent: store.editedContent(),
    });

    const pushHistory = (label: string): void => {
      patchState(store, (state) => ({
        history: [...state.history, { label, snapshot: snapshotOf() }],
        isDirty: true,
      }));
    };

    const relationDef = relationDefOf;

    const labelForRow = (sheetName: string, rowId: string): string => labelForRowOf(store.tables(), sheetName, rowId);

    return {
      /** Parsuje plik w Web Workerze, wypełnia stan i uruchamia walidację. */
      async loadFile(file: File): Promise<void> {
        patchState(store, { isLoading: true });
        try {
          const buffer = await file.arrayBuffer();
          const parsed = await parseWorkbookInWorker(buffer);
          patchState(store, (state) => ({
            fileName: file.name,
            originalBytes: parsed.originalBytes,
            tables: parsed.tables,
            hasOneRelations: parsed.hasOneRelations,
            manyToManyRelations: parsed.manyToManyRelations,
            parseIssues: parsed.issues,
            sessionCreatedIds: {},
            editedContent: {},
            history: [],
            isDirty: false,
            isLoading: false,
            loadCount: state.loadCount + 1,
            autoMatchFlagged: [],
            mergeIssues: [],
            lastActionSummary: null,
          }));
        } catch (error) {
          patchState(store, { isLoading: false });
          throw error;
        }
      },

      /**
       * Dokłada plik przyrostowy do bieżącego stanu (NIE zastępuje go, w
       * przeciwieństwie do `loadFile`): wiersze o `_id` już obecnym w
       * arkuszu są aktualizowane treściowo (relacje sesji nietknięte),
       * wiersze o nowym `_id` są dodawane wraz z relacjami z pliku, a
       * wiersze treściowo identyczne z już istniejącymi są pomijane jako
       * duplikaty. Cały efekt to JEDEN wpis w historii undo.
       */
      async mergeFile(file: File): Promise<MergeSummary> {
        patchState(store, { mergeIssues: [] });
        const buffer = await file.arrayBuffer();
        const parsed = await parseWorkbookInWorker(buffer);

        pushHistory(`Dodano plik: ${file.name}`);

        const result = mergeWorkbook(
          {
            tables: store.tables(),
            hasOneRelations: store.hasOneRelations(),
            manyToManyRelations: store.manyToManyRelations(),
          },
          parsed,
          SHOP_SCHEMA
        );

        patchState(store, {
          tables: result.state.tables,
          hasOneRelations: result.state.hasOneRelations,
          manyToManyRelations: result.state.manyToManyRelations,
          mergeIssues: result.issues,
          lastActionSummary: {
            kind: 'merge',
            lines: [
              `Dodano ${result.summary.added}, zaktualizowano ${result.summary.updated}, pominięto ${result.summary.skippedDuplicates} duplikatów.`,
            ],
          },
        });

        return result.summary;
      },

      /** Etykieta rekordu wyliczona z labelTemplate (duplikaty rozróżnione dopiskiem ID). */
      labelFor(sheetName: string, rowId: string): string {
        return labelForRow(sheetName, rowId);
      },

      /** Ustawia (lub czyści, gdy parentRowId===null) powiązanie hasOne/oneToOne. */
      setHasOne(relationName: string, childRowId: string, parentRowId: string | null): void {
        const relation = relationDef(relationName);
        const childLabel = labelForRow(relation.fromSheet, childRowId);
        pushHistory(
          parentRowId
            ? `Przypisano „${childLabel}” do „${labelForRow(relation.toSheet, parentRowId)}”`
            : `Usunięto przypisanie „${childLabel}”`
        );

        patchState(store, (state) => {
          const current = state.hasOneRelations[relationName] ?? { links: {} };
          const links = { ...current.links, [childRowId]: parentRowId };

          if (relation.type === 'oneToOne' && parentRowId) {
            for (const [otherChildId, otherParentId] of Object.entries(current.links)) {
              if (otherChildId !== childRowId && otherParentId === parentRowId) {
                links[otherChildId] = null;
              }
            }
          }

          return {
            hasOneRelations: { ...state.hasOneRelations, [relationName]: { links } },
          };
        });
      },

      /** Przypisuje jednego rodzica do wielu dzieci naraz (jedna pozycja w historii undo). */
      bulkSetHasOne(relationName: string, childRowIds: string[], parentRowId: string): void {
        const relation = relationDef(relationName);
        const parentLabel = labelForRow(relation.toSheet, parentRowId);
        pushHistory(`Przypisano ${childRowIds.length} rekordów w „${relation.fromSheet}” do „${parentLabel}”`);

        patchState(store, (state) => {
          const current = state.hasOneRelations[relationName] ?? { links: {} };
          const links = { ...current.links };
          for (const childId of childRowIds) links[childId] = parentRowId;

          if (relation.type === 'oneToOne') {
            for (const [otherChildId, otherParentId] of Object.entries(current.links)) {
              if (!childRowIds.includes(otherChildId) && otherParentId === parentRowId) {
                links[otherChildId] = null;
              }
            }
          }

          return {
            hasOneRelations: { ...state.hasOneRelations, [relationName]: { links } },
          };
        });
      },

      /** Dodaje powiązanie manyToMany (idempotentnie). */
      linkManyToMany(relationName: string, fromRowId: string, toRowId: string): void {
        const relation = relationDef(relationName);
        pushHistory(
          `Połączono „${labelForRow(relation.fromSheet, fromRowId)}” z „${labelForRow(relation.toSheet, toRowId)}”`
        );
        patchState(store, (state) => ({
          manyToManyRelations: {
            ...state.manyToManyRelations,
            [relationName]: addPair(state.manyToManyRelations[relationName], fromRowId, toRowId),
          },
        }));
      },

      /** Usuwa powiązanie manyToMany. */
      unlinkManyToMany(relationName: string, fromRowId: string, toRowId: string): void {
        const relation = relationDef(relationName);
        pushHistory(
          `Rozłączono „${labelForRow(relation.fromSheet, fromRowId)}” i „${labelForRow(relation.toSheet, toRowId)}”`
        );
        patchState(store, (state) => ({
          manyToManyRelations: {
            ...state.manyToManyRelations,
            [relationName]: removePair(state.manyToManyRelations[relationName], fromRowId, toRowId),
          },
        }));
      },

      /**
       * Uruchamia auto-dopasowanie relacji z istniejących kolumn tekstowych
       * (`RelationDef.sourceColumn`). Pewne dopasowania wpina wsadowo jako
       * JEDEN wpis undo (bez wywoływania setHasOne/linkManyToMany w pętli —
       * każde z nich robiłoby własny snapshot); niepewne i nierozpoznane
       * zapisuje jako `autoMatchFlagged` — listę komórek do przeglądu, z
       * której `issues` (computed) reaktywnie przelicza ostrzeżenia względem
       * bieżącego stanu (patrz `withComputed`). Nie nadpisuje relacji już
       * ustawionych i nie jest wywoływana automatycznie przy wczytaniu pliku.
       */
      autoMatchFromText(): { matched: number; uncertain: number; unresolved: number } {
        const result = autoMatch({
          schema: SHOP_SCHEMA,
          tables: store.tables(),
          hasOneRelations: store.hasOneRelations(),
          manyToManyRelations: store.manyToManyRelations(),
        });

        const matched = result.confident.length + result.m2mConfident.length;
        if (matched > 0) {
          pushHistory(`Auto-dopasowano ${matched} relacji`);
        }

        const flagged: { relationName: string; childRowId: string }[] = [];
        const seenFlags = new Set<string>();
        const addFlag = (relationName: string, childRowId: string): void => {
          const key = `${relationName}::${childRowId}`;
          if (seenFlags.has(key)) return;
          seenFlags.add(key);
          flagged.push({ relationName, childRowId });
        };
        for (const item of result.uncertain) addFlag(item.relationName, item.rowId);
        for (const item of result.unresolved) addFlag(item.relationName, item.rowId);

        patchState(store, (state) => {
          const hasOneRelations = { ...state.hasOneRelations };
          for (const { relationName, childRowId, parentRowId } of result.confident) {
            const current = hasOneRelations[relationName] ?? { links: {} };
            hasOneRelations[relationName] = { links: { ...current.links, [childRowId]: parentRowId } };
          }

          const manyToManyRelations = { ...state.manyToManyRelations };
          for (const { relationName, fromRowId, toRowId } of result.m2mConfident) {
            manyToManyRelations[relationName] = addPair(manyToManyRelations[relationName], fromRowId, toRowId);
          }

          return {
            hasOneRelations,
            manyToManyRelations,
            autoMatchFlagged: flagged,
            lastActionSummary: {
              kind: 'autoMatch' as const,
              lines: [
                `Dopasowano ${matched} powiązań.`,
                `Niepewne: ${result.uncertain.length}, nierozpoznane: ${result.unresolved.length}.`,
              ],
            },
          };
        });

        return { matched, uncertain: result.uncertain.length, unresolved: result.unresolved.length };
      },

      /**
       * Tworzy nowy rekord w arkuszu `sheetName` z podaną treścią i (opcjonalnie)
       * relacjami ustawionymi od razu. Nadaje `_id`, dokłada wiersz na koniec
       * arkusza, oznacza go jako utworzony w tej sesji i zapisuje JEDEN wpis w
       * historii undo. Zwraca nowo nadany identyfikator.
       */
      createRow(
        sheetName: string,
        content: Record<string, CellValue>,
        relations?: { hasOne?: Record<string, string>; manyToMany?: Record<string, string[]> }
      ): string {
        const def = tableDefOf(sheetName);
        if (!def) throw new Error(`Nieznany arkusz: ${sheetName}`);

        const rowId = generateRowId(def.idPrefix);
        const label = formatLabel(def.labelTemplate, content) || rowId;
        pushHistory(`Dodano rekord: ${label}`);

        patchState(store, (state) => {
          const table = state.tables[sheetName] ?? { sheetName, rows: {}, order: [] };
          const rows = { ...table.rows, [rowId]: { id: rowId, sheetName, content: { ...content } } };
          const order = [...table.order, rowId];

          const hasOneRelations = { ...state.hasOneRelations };
          for (const [relationName, parentRowId] of Object.entries(relations?.hasOne ?? {})) {
            const relation = relationDef(relationName);
            const current = hasOneRelations[relationName] ?? { links: {} };
            const links = { ...current.links, [rowId]: parentRowId };
            if (relation.type === 'oneToOne') {
              for (const [otherChildId, otherParentId] of Object.entries(current.links)) {
                if (otherChildId !== rowId && otherParentId === parentRowId) links[otherChildId] = null;
              }
            }
            hasOneRelations[relationName] = { links };
          }

          const manyToManyRelations = { ...state.manyToManyRelations };
          for (const [relationName, toIds] of Object.entries(relations?.manyToMany ?? {})) {
            let relState = manyToManyRelations[relationName];
            for (const toId of toIds) relState = addPair(relState, rowId, toId);
            if (relState) manyToManyRelations[relationName] = relState;
          }

          const sessionCreatedIds: Record<string, true> = { ...state.sessionCreatedIds, [rowId]: true };

          return {
            tables: { ...state.tables, [sheetName]: { sheetName, rows, order } },
            hasOneRelations,
            manyToManyRelations,
            sessionCreatedIds,
          };
        });

        return rowId;
      },

      /** Aktualizuje jedną komórkę treści, oznacza ją jako edytowaną w sesji i zapisuje JEDEN wpis w historii undo. */
      updateCell(sheetName: string, rowId: string, column: string, value: CellValue): void {
        pushHistory(`Edytowano ${column}`);

        patchState(store, (state) => {
          const table = state.tables[sheetName];
          const row = table.rows[rowId];
          const rows = { ...table.rows, [rowId]: { ...row, content: { ...row.content, [column]: value } } };

          const editedForSheet = state.editedContent[sheetName] ?? {};
          const editedForRow = editedForSheet[rowId] ?? {};
          const updatedForRow: Record<string, true> = { ...editedForRow, [column]: true };
          const editedContent: Record<string, Record<string, Record<string, true>>> = {
            ...state.editedContent,
            [sheetName]: { ...editedForSheet, [rowId]: updatedForRow },
          };

          return {
            tables: { ...state.tables, [sheetName]: { ...table, rows } },
            editedContent,
          };
        });
      },

      /**
       * Usuwa rekord: sam wiersz oraz wszystkie powiązania, w których brał
       * udział (jako dziecko lub rodzic hasOne/oneToOne, jako którakolwiek
       * strona manyToMany). Nie „zatyka” dziur specjalnym kodem — jeśli po
       * usunięciu inne rekordy zostają bez wymaganego powiązania albo z
       * powiązaniem donikąd, ujawni to zwykła walidacja (`MISSING_REQUIRED_REL`
       * / `DANGLING_*`). Zapisuje JEDEN wpis w historii undo.
       */
      deleteRow(sheetName: string, rowId: string): void {
        const label = labelForRow(sheetName, rowId);
        pushHistory(`Usunięto rekord: ${label}`);

        patchState(store, (state) => {
          const table = state.tables[sheetName];
          const rows = { ...table.rows };
          delete rows[rowId];
          const order = table.order.filter((id) => id !== rowId);

          const hasOneRelations = { ...state.hasOneRelations };
          for (const relation of SHOP_SCHEMA.relations) {
            if (relation.type === 'manyToMany') continue;

            if (relation.fromSheet === sheetName) {
              const current = hasOneRelations[relation.name];
              if (current && rowId in current.links) {
                const links = { ...current.links };
                delete links[rowId];
                hasOneRelations[relation.name] = { links };
              }
            }

            if (relation.toSheet === sheetName) {
              const current = hasOneRelations[relation.name];
              if (current) {
                let changed = false;
                const links = { ...current.links };
                for (const [childId, parentId] of Object.entries(links)) {
                  if (parentId === rowId) {
                    links[childId] = null;
                    changed = true;
                  }
                }
                if (changed) hasOneRelations[relation.name] = { links };
              }
            }
          }

          let manyToManyRelations = state.manyToManyRelations;
          for (const relation of SHOP_SCHEMA.relations) {
            if (relation.type !== 'manyToMany') continue;
            let relState = manyToManyRelations[relation.name];
            if (!relState) continue;

            if (relation.fromSheet === sheetName) {
              for (const toId of relState.fromToSet[rowId] ?? []) relState = removePair(relState, rowId, toId);
            }
            if (relation.toSheet === sheetName) {
              for (const fromId of relState.toFromSet[rowId] ?? []) relState = removePair(relState, fromId, rowId);
            }

            manyToManyRelations = { ...manyToManyRelations, [relation.name]: relState };
          }

          const sessionCreatedIds = { ...state.sessionCreatedIds };
          delete sessionCreatedIds[rowId];

          const editedContent = { ...state.editedContent };
          if (editedContent[sheetName]) {
            const editedForSheet = { ...editedContent[sheetName] };
            delete editedForSheet[rowId];
            editedContent[sheetName] = editedForSheet;
          }

          return {
            tables: { ...state.tables, [sheetName]: { sheetName, rows, order } },
            hasOneRelations,
            manyToManyRelations,
            sessionCreatedIds,
            editedContent,
          };
        });
      },

      /**
       * Liczba INNYCH rekordów aktualnie powiązanych z tym wierszem: dzieci
       * hasOne/oneToOne, dla których ten wiersz jest rodzicem, plus partnerzy
       * manyToMany po dowolnej stronie relacji. Czyste zapytanie — bez mutacji.
       */
      dependentsCount(sheetName: string, rowId: string): number {
        const hasOneRelations = store.hasOneRelations();
        const manyToManyRelations = store.manyToManyRelations();
        let count = 0;

        for (const relation of SHOP_SCHEMA.relations) {
          if (relation.type !== 'manyToMany') {
            if (relation.toSheet !== sheetName) continue;
            const links = hasOneRelations[relation.name]?.links ?? {};
            for (const parentId of Object.values(links)) {
              if (parentId === rowId) count++;
            }
          } else {
            if (relation.fromSheet === sheetName) {
              count += manyToManyRelations[relation.name]?.fromToSet[rowId]?.length ?? 0;
            }
            if (relation.toSheet === sheetName) {
              count += manyToManyRelations[relation.name]?.toFromSet[rowId]?.length ?? 0;
            }
          }
        }

        return count;
      },

      /**
       * Szuka w arkuszu wiersza o treści identycznej jak `content` (ta sama
       * logika porównania, co przy scalaniu plików). Pomija wiersze o
       * całkowicie pustej treści. Czyste zapytanie — bez mutacji.
       */
      findDuplicate(sheetName: string, content: Record<string, CellValue>): { id: string; label: string } | null {
        if (isContentEmpty(content)) return null;
        const table = store.tables()[sheetName];
        if (!table) return null;

        const duplicateId = table.order.find((id) => contentEquals(table.rows[id].content, content));
        if (!duplicateId) return null;

        return { id: duplicateId, label: labelForRow(sheetName, duplicateId) };
      },

      /** Usuwa jedną flagę auto-dopasowania do ręcznego przeglądu (bez wpisu w historii undo). */
      dismissAutoMatchFlag(relationName: string, childRowId: string): void {
        patchState(store, (state) => ({
          autoMatchFlagged: state.autoMatchFlagged.filter(
            (f) => !(f.relationName === relationName && f.childRowId === childRowId)
          ),
        }));
      },

      /** Chowa panel podsumowania ostatniej akcji zbiorczej (bez wpisu w historii undo). */
      dismissSummary(): void {
        patchState(store, { lastActionSummary: null });
      },

      /** Cofa ostatnią akcję (przywraca snapshot sprzed niej). */
      undo(): void {
        const history = store.history();
        const last = history.at(-1);
        if (!last) return;
        patchState(store, {
          ...last.snapshot,
          history: history.slice(0, -1),
          isDirty: history.length - 1 > 0,
        });
      },

      /** Zapisuje bieżący stan na kopii oryginalnego pliku i zwraca gotowy do pobrania Blob. */
      async exportWorkbook(): Promise<Blob> {
        const originalBytes = store.originalBytes();
        if (!originalBytes) throw new Error('Nie wczytano żadnego pliku.');
        return writeWorkbook({
          originalBytes,
          schema: SHOP_SCHEMA,
          tables: store.tables(),
          hasOneRelations: store.hasOneRelations(),
          manyToManyRelations: store.manyToManyRelations(),
          editedContent: store.editedContent(),
        });
      },

      /**
       * Oznacza bieżący stan jako zapisany (np. po udanym eksporcie), nie
       * naruszając historii undo — czysto addytywna metoda UI (ochrona przed
       * utratą pracy poza store nie jest jej rolą).
       */
      markSaved(): void {
        patchState(store, { isDirty: false });
      },
    };
  })
);
