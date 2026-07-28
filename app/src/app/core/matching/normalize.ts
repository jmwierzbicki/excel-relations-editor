/**
 * Normalizuje tekst do porównań auto-dopasowania: przycina, zwija białe
 * znaki do pojedynczej spacji, sprowadza do małych liter i usuwa diakrytyki.
 */
export function normalize(s: string): string {
  return s
    .trim()
    .replace(/\s+/g, ' ')
    .toLowerCase()
    .normalize('NFD')
    .replace(/\p{Diacritic}/gu, '')
    .replace(/ł/gi, 'l'); // ł/Ł nie mają rozkładu NFD — trzeba je podmienić jawnie
}
