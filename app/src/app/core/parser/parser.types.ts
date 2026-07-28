import type { Issue } from '../validation/validation.types';
import type { HasOneRelationState, ManyToManyRelationState, TableState } from '../model/workbook-state.types';

export interface ParserWorkerRequest {
  buffer: ArrayBuffer;
}

export interface ParsedWorkbookPayload {
  tables: Record<string, TableState>;
  hasOneRelations: Record<string, HasOneRelationState>;
  manyToManyRelations: Record<string, ManyToManyRelationState>;
  issues: Issue[];
  /** Oryginalne bajty pliku — writer modyfikuje ich kopię zamiast budować plik od zera. */
  originalBytes: ArrayBuffer;
}

export type ParserWorkerResponse =
  | { type: 'success'; result: ParsedWorkbookPayload }
  | { type: 'error'; message: string };
