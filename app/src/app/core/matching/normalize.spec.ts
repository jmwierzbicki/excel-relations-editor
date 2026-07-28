import { normalize } from './normalize';

describe('normalize', () => {
  it('usuwa polskie znaki diakrytyczne dekomponowalne w Unicode NFD (ą,ć,ę,ń,ó,ś,ż,ź)', () => {
    expect(normalize('Kraków')).toBe('krakow');
    expect(normalize('Gdańsk')).toBe('gdansk');
    expect(normalize('Wiśniewska')).toBe('wisniewska');
    expect(normalize('Żaba')).toBe('zaba');
  });

  it('usuwa "ł" tak jak inne diakrytyki', () => {
    expect(normalize('Łódź')).toBe('lodz');
  });

  it('sprowadza do małych liter', () => {
    expect(normalize('WARSZAWA')).toBe('warszawa');
    expect(normalize('Mysz bezprzewodowa Optic Pro')).toBe('mysz bezprzewodowa optic pro');
  });

  it('zwija zwielokrotnione spacje do pojedynczej i przycina brzegi', () => {
    expect(normalize('  Anna   Kowalska  ')).toBe('anna kowalska');
    expect(normalize('a\t\tb\n\nc')).toBe('a b c');
  });

  it('łączy wszystkie reguły naraz', () => {
    expect(normalize('  ŚWIĘTO   Narodowe ')).toBe('swieto narodowe');
  });

  it('pusty ciąg pozostaje pusty', () => {
    expect(normalize('   ')).toBe('');
  });
});
