import { editDistance } from './levenshtein';

describe('editDistance', () => {
  it('ciągi identyczne mają odległość 0', () => {
    expect(editDistance('kowalska', 'kowalska')).toBe(0);
    expect(editDistance('', '')).toBe(0);
  });

  it('pojedyncza substytucja liter daje odległość 1', () => {
    expect(editDistance('kowalska', 'kowalsku')).toBe(1);
  });

  it("'Kowalksa' vs 'Kowalska' (przestawione litery) = 2", () => {
    expect(editDistance('Kowalksa', 'Kowalska')).toBe(2);
  });

  it('różna długość ciągów — wstawienia/usunięcia', () => {
    expect(editDistance('kot', 'kotek')).toBe(2);
    expect(editDistance('', 'abc')).toBe(3);
    expect(editDistance('abc', '')).toBe(3);
  });
});
