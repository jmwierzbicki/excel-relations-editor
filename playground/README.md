# playground/sklep.xlsx — dziewicza baza danych sklepu internetowego

Plik `sklep.xlsx` symuluje arkusz kalkulacyjny prowadzony ręcznie przez
nietechnicznego użytkownika. Relacje między arkuszami są zapisane
**nieformalnie**, jako tekstowe kolumny-podpowiedzi (nazwa/numer powiązanego
rekordu wpisany ręcznie) — celowo **brak** kolumn ID, kluczy obcych czy
jakichkolwiek pól systemowych. To ma być surowy materiał testowy dla
aplikacji, która dopiero ma te relacje rozpoznać i sformalizować.

## Struktura arkuszy

| Arkusz | Kolumny | Liczba wierszy danych |
|---|---|---|
| `Kategorie` | Nazwa, Opis | 6 |
| `Tagi` | Nazwa, Opis | 8 |
| `Produkty` | Nazwa, Cena, Opis, Kategoria, Tagi | 20 |
| `Klienci` | Imię, Nazwisko, Email, Telefon, Miasto | 12 |
| `KartyLojalnościowe` | NumerKarty, Punkty, DataWydania, Klient | 9 |
| `Zamówienia` | NumerZamówienia, DataZłożenia, Status, Klient, Uwagi | 15 |
| `PozycjeZamówień` | Zamówienie, Produkt, Ilość, CenaJednostkowa | 40 |

Wiersz 1 każdego arkusza to nagłówek (pogrubiony, z tłem); dane zaczynają
się od wiersza 2. Kolumny mają ustawione rozsądne szerokości.

Statusy w `Zamówienia` pochodzą z puli: `Nowe`, `Opłacone`, `Wysłane`,
`Dostarczone`, `Anulowane`.

## Relacje docelowe (do sformalizowania przez aplikację)

- `Kategorie` 1 → N `Produkty` (kolumna `Produkty.Kategoria` = nazwa kategorii)
- `Klienci` 1 → N `Zamówienia` (kolumna `Zamówienia.Klient` = imię i nazwisko)
- `Zamówienia` 1 → N `PozycjeZamówień` (kolumna `PozycjeZamówień.Zamówienie` = numer zamówienia)
- `Produkty` 1 → N `PozycjeZamówień` (kolumna `PozycjeZamówień.Produkt` = nazwa produktu)
- `Klienci` 1 ↔ 1 `KartyLojalnościowe` (opcjonalna; kolumna `KartyLojalnościowe.Klient` = imię i nazwisko)
- `Produkty` N ↔ M `Tagi` (kolumna `Produkty.Tagi` = nazwy tagów rozdzielone przecinkami)

## Celowe pułapki

Arkusz zawiera trzy celowo wplecione, subtelne niespójności symulujące
błędy ręcznej edycji:

1. **Literówka w nazwisku klienta** — zamówienie `Z-2005` wskazuje klienta
   „Anna Kowalksa" zamiast poprawnego „Anna Kowalska".
2. **Inna wielkość liter w nazwie produktu** — pozycja zamówienia `Z-2006`
   odwołuje się do produktu „mysz bezprzewodowa optic pro" zamiast
   poprawnego „Mysz bezprzewodowa Optic Pro".
3. **Zamówienie od nieistniejącego klienta** — zamówienie `Z-2013` wskazuje
   klienta „Robert Adamczyk", którego nie ma w arkuszu `Klienci`.

Dodatkowo: karty lojalnościowe ma tylko 9 z 12 klientów (Marcin Wójcik,
Krzysztof Zieliński i Michał Woźniak nie mają karty) — to zamierzona,
opcjonalna relacja 1↔1, a nie błąd.

## Jak zregenerować plik

```bash
cd playground
npm install
npm run generate   # lub: node generate.mjs
```

Skrypt `generate.mjs` zawiera wszystkie dane zahardkodowane w kodzie i jest
w pełni deterministyczny (brak losowości) — każde uruchomienie nadpisuje
`sklep.xlsx` identyczną zawartością.

## Plik inkrementu (increment.xlsx)

Plik `increment.xlsx` symuluje kolejny, ręcznie przygotowany eksport
danych, który użytkownik chce **domerge'ować** do istniejącej bazy
`sklep.xlsx` (test scalania przyrostowego). Jest równie „dziewiczy" jak
baza: te same nazwy arkuszy i nagłówki (wiersz 1), zero kolumn
ID/systemowych, dane od wiersza 2, relacje zapisane nieformalnie tekstem.

To celowo **scalanie częściowe** — plik zawiera tylko wybrane arkusze:
`Produkty`, `Klienci`, `Zamówienia`, `PozycjeZamówień`. Arkuszy
`Kategorie`, `Tagi` i `KartyLojalnościowe` nie ma w ogóle.

| Arkusz | Kolumny | Liczba wierszy danych |
|---|---|---|
| `Produkty` | Nazwa, Cena, Opis, Kategoria, Tagi | 5 |
| `Klienci` | Imię, Nazwisko, Email, Telefon, Miasto | 3 |
| `Zamówienia` | NumerZamówienia, DataZłożenia, Status, Klient, Uwagi | 3 |
| `PozycjeZamówień` | Zamówienie, Produkt, Ilość, CenaJednostkowa | 6 |

### Co testuje

- **Nowe rekordy** — 4 nowe produkty (odwołujące się tekstem do istniejących
  kategorii i tagów z `sklep.xlsx`), 3 nowi klienci, 3 nowe zamówienia
  (numery `Z-3001`–`Z-3003`, spoza puli bazowej) i 6 nowych pozycji zamówień.
- **Odsiew duplikatu treści** — ostatni wiersz arkusza `Produkty` to wierny
  duplikat (wszystkie kolumny identyczne) produktu „Słuchawki bezprzewodowe
  AirSound" z `generate.mjs`. Ponieważ nie ma kolumny `_id`, scalanie
  powinno rozpoznać go po treści i **pominąć** jako duplikat, a nie dodać
  drugi raz.
- **Relację do istniejącego rekordu z bazy** — zamówienie `Z-3003` wskazuje
  klienta „Anna Kowalska" (istnieje już w `sklep.xlsx`), podczas gdy
  `Z-3001` i `Z-3002` wskazują nowych klientów dodanych w tym samym pliku
  (test dopasowania „w locie" do rekordów dodanych w tej samej operacji).

### Pułapka

Ostatnia pozycja zamówienia `Z-3003` w arkuszu `PozycjeZamówień` wskazuje
produkt „Klawiatura mechniczna RGB" (literówka: brakuje „a" w
„mechaniczna") zamiast poprawnego „Klawiatura mechaniczna RGB" z bazy.
Przycisk „Dopasuj automatycznie" **nie powinien** dopasować tego wiersza
do żadnego istniejącego produktu — to celowy test na fałszywe pozytywy
przy dopasowywaniu fuzzy/dokładnym.

### Jak zregenerować plik

```bash
cd playground
npm install
npm run generate:increment   # lub: node generate-increment.mjs
```

Skrypt `generate-increment.mjs` jest wzorowany na `generate.mjs`: dane są
w pełni zahardkodowane i deterministyczne — każde uruchomienie nadpisuje
`increment.xlsx` identyczną zawartością.

### Jak przetestować scalanie

1. Wczytaj `sklep.xlsx` jako bazę w aplikacji.
2. Użyj „Dodaj plik" i wskaż `increment.xlsx`.
3. Oczekiwany wynik scalania arkusza `Produkty`: **dodano 4, pominięto 1
   duplikat**. Pozostałe arkusze (`Klienci`, `Zamówienia`,
   `PozycjeZamówień`) powinny dodać odpowiednio wszystkie swoje nowe
   wiersze (3, 3, 6) — nie zawierają duplikatów treści.
4. Po scaleniu użyj „Dopasuj automatycznie" i sprawdź, że wszystkie nowe
   relacje tekstowe (Kategoria/Klient/Zamówienie/Produkt) podłączają się
   poprawnie — **poza** celową pułapką opisaną wyżej.
