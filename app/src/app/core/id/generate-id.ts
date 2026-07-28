import { customAlphabet } from 'nanoid';

// Bez znaków mylących (brak 0/O/1/l/i itp.).
const ALPHABET = '23456789abcdefghjkmnpqrstuvwxyz';
const SUFFIX_LENGTH = 6;

const nextSuffix = customAlphabet(ALPHABET, SUFFIX_LENGTH);

/** Generuje nowy identyfikator rekordu w formacie `PREFIKS-xxxxxx`. */
export function generateRowId(idPrefix: string): string {
  return `${idPrefix}-${nextSuffix()}`;
}
