// generate.mjs
// Generuje "dziewiczą" bazę danych sklepu internetowego jako plik Excel.
// Dane są w pełni zahardkodowane i deterministyczne (bez losowości) -
// każde uruchomienie daje identyczny wynik.
//
// Relacje między arkuszami są zapisane NIEFORMALNIE, tekstem (tak jak
// robiłby to nietechniczny użytkownik prowadzący arkusz ręcznie) -
// brak kolumn ID/systemowych. Zob. README.md po szczegóły relacji
// docelowych i celowo wplecionych niespójności.

import ExcelJS from "exceljs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const OUTPUT_PATH = path.join(__dirname, "sklep.xlsx");

const HEADER_FILL = {
  type: "pattern",
  pattern: "solid",
  fgColor: { argb: "FFD9E1F2" },
};

/**
 * Dodaje arkusz z nagłówkiem (wiersz 1, pogrubiony, wypełnienie tła),
 * ustawia rozsądne szerokości kolumn i wypełnia dane od wiersza 2.
 */
function addSheet(workbook, name, columns, rows) {
  const sheet = workbook.addWorksheet(name);
  sheet.columns = columns.map((col) => ({
    header: col.header,
    key: col.key,
    width: col.width,
  }));

  const headerRow = sheet.getRow(1);
  headerRow.font = { bold: true };
  headerRow.eachCell((cell) => {
    cell.fill = HEADER_FILL;
  });

  rows.forEach((row) => sheet.addRow(row));

  return sheet;
}

async function main() {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "excel-relations playground";
  workbook.created = new Date("2026-07-15T00:00:00Z");

  // ------------------------------------------------------------------
  // 1. Kategorie (6 wierszy)
  // ------------------------------------------------------------------
  const kategorie = [
    { Nazwa: "Elektronika", Opis: "Sprzęt elektroniczny i akcesoria komputerowe" },
    { Nazwa: "Dom i ogród", Opis: "Artykuły wyposażenia wnętrz oraz ogrodnicze" },
    { Nazwa: "Sport", Opis: "Sprzęt sportowy i odzież treningowa" },
    { Nazwa: "Uroda", Opis: "Kosmetyki i akcesoria do pielęgnacji" },
    { Nazwa: "Książki", Opis: "Literatura piękna, poradniki i podręczniki" },
    { Nazwa: "Zabawki", Opis: "Zabawki i gry dla dzieci w każdym wieku" },
  ];

  addSheet(
    workbook,
    "Kategorie",
    [
      { header: "Nazwa", key: "Nazwa", width: 22 },
      { header: "Opis", key: "Opis", width: 50 },
    ],
    kategorie
  );

  // ------------------------------------------------------------------
  // 2. Tagi (8 wierszy)
  // ------------------------------------------------------------------
  const tagi = [
    { Nazwa: "promocja", Opis: "Produkt objęty aktualną promocją cenową" },
    { Nazwa: "nowość", Opis: "Produkt wprowadzony do oferty w ostatnim miesiącu" },
    { Nazwa: "bestseller", Opis: "Jeden z najczęściej kupowanych produktów" },
    { Nazwa: "eko", Opis: "Produkt wykonany z materiałów przyjaznych środowisku" },
    { Nazwa: "premium", Opis: "Produkt z wyższej półki cenowej i jakościowej" },
    { Nazwa: "wyprzedaż", Opis: "Produkt sprzedawany po obniżonej cenie z uwagi na koniec sezonu" },
    { Nazwa: "polski produkt", Opis: "Produkt wyprodukowany w Polsce" },
    { Nazwa: "prezent", Opis: "Produkt polecany jako pomysł na prezent" },
  ];

  addSheet(
    workbook,
    "Tagi",
    [
      { header: "Nazwa", key: "Nazwa", width: 18 },
      { header: "Opis", key: "Opis", width: 55 },
    ],
    tagi
  );

  // ------------------------------------------------------------------
  // 3. Produkty (20 wierszy)
  // ------------------------------------------------------------------
  const produkty = [
    { Nazwa: "Słuchawki bezprzewodowe AirSound", Cena: 249.99, Opis: "Słuchawki nauszne z redukcją szumów", Kategoria: "Elektronika", Tagi: "nowość, bestseller" },
    { Nazwa: "Powerbank 20000mAh", Cena: 129.5, Opis: "Przenośna ładowarka do urządzeń mobilnych", Kategoria: "Elektronika", Tagi: "promocja" },
    { Nazwa: "Klawiatura mechaniczna RGB", Cena: 319.0, Opis: "Klawiatura dla graczy z podświetleniem RGB", Kategoria: "Elektronika", Tagi: "premium, bestseller" },
    { Nazwa: "Mysz bezprzewodowa Optic Pro", Cena: 89.9, Opis: "Ergonomiczna mysz komputerowa", Kategoria: "Elektronika", Tagi: "promocja, nowość" },
    { Nazwa: "Doniczka ceramiczna Terra", Cena: 39.99, Opis: "Doniczka ceramiczna do roślin doniczkowych", Kategoria: "Dom i ogród", Tagi: "eko" },
    { Nazwa: "Zestaw narzędzi ogrodowych", Cena: 159.0, Opis: "Komplet podstawowych narzędzi do ogrodu", Kategoria: "Dom i ogród", Tagi: "polski produkt" },
    { Nazwa: "Koc pled bawełniany", Cena: 79.9, Opis: "Miękki koc bawełniany na kanapę", Kategoria: "Dom i ogród", Tagi: "eko, prezent" },
    { Nazwa: "Lampka biurkowa LED", Cena: 99.0, Opis: "Regulowana lampka biurkowa z funkcją ściemniania", Kategoria: "Dom i ogród", Tagi: "nowość" },
    { Nazwa: "Mata do jogi antypoślizgowa", Cena: 69.99, Opis: "Mata do ćwiczeń z antypoślizgową powierzchnią", Kategoria: "Sport", Tagi: "eko, bestseller" },
    { Nazwa: "Hantle regulowane 2x10kg", Cena: 249.0, Opis: "Zestaw hantli z regulacją obciążenia", Kategoria: "Sport", Tagi: "premium" },
    { Nazwa: "Rower treningowy X200", Cena: 1499.0, Opis: "Rower stacjonarny do treningu w domu", Kategoria: "Sport", Tagi: "premium, wyprzedaż" },
    { Nazwa: "Bidon sportowy 750ml", Cena: 24.99, Opis: "Bidon na wodę z odporną na uderzenia obudową", Kategoria: "Sport", Tagi: "eko" },
    { Nazwa: "Krem nawilżający do twarzy", Cena: 49.9, Opis: "Krem nawilżający na dzień i noc", Kategoria: "Uroda", Tagi: "eko, premium" },
    { Nazwa: "Zestaw pędzli do makijażu", Cena: 89.0, Opis: "Komplet pędzli kosmetycznych 12 sztuk", Kategoria: "Uroda", Tagi: "prezent" },
    { Nazwa: "Perfumy Kwiatowa Nuta 50ml", Cena: 189.0, Opis: "Perfumy damskie o kwiatowym zapachu", Kategoria: "Uroda", Tagi: "premium, prezent" },
    { Nazwa: "Suszarka do włosów ProDry", Cena: 159.9, Opis: "Suszarka jonizująca o mocy 2200W", Kategoria: "Uroda", Tagi: "bestseller" },
    { Nazwa: "Powieść Cienie nad Wisłą", Cena: 34.9, Opis: "Powieść obyczajowa osadzona w Warszawie", Kategoria: "Książki", Tagi: "polski produkt, nowość" },
    { Nazwa: "Podręcznik do programowania w Pythonie", Cena: 79.0, Opis: "Kompendium wiedzy o języku Python dla początkujących", Kategoria: "Książki", Tagi: "bestseller" },
    { Nazwa: "Klocki konstrukcyjne 500 elementów", Cena: 129.0, Opis: "Zestaw klocków rozwijających kreatywność", Kategoria: "Zabawki", Tagi: "prezent, bestseller" },
    { Nazwa: "Pluszowy miś Bruno", Cena: 59.9, Opis: "Pluszowa maskotka wykonana z hipoalergicznych materiałów", Kategoria: "Zabawki", Tagi: "eko, prezent" },
  ];

  addSheet(
    workbook,
    "Produkty",
    [
      { header: "Nazwa", key: "Nazwa", width: 36 },
      { header: "Cena", key: "Cena", width: 12 },
      { header: "Opis", key: "Opis", width: 48 },
      { header: "Kategoria", key: "Kategoria", width: 18 },
      { header: "Tagi", key: "Tagi", width: 28 },
    ],
    produkty
  );

  // ------------------------------------------------------------------
  // 4. Klienci (12 wierszy)
  // ------------------------------------------------------------------
  const klienci = [
    { Imię: "Anna", Nazwisko: "Kowalska", Email: "anna.kowalska@example.com", Telefon: "601-234-567", Miasto: "Warszawa" },
    { Imię: "Piotr", Nazwisko: "Nowak", Email: "piotr.nowak@example.com", Telefon: "602-345-678", Miasto: "Kraków" },
    { Imię: "Katarzyna", Nazwisko: "Wiśniewska", Email: "katarzyna.wisniewska@example.com", Telefon: "603-456-789", Miasto: "Łódź" },
    { Imię: "Marcin", Nazwisko: "Wójcik", Email: "marcin.wojcik@example.com", Telefon: "604-567-890", Miasto: "Wrocław" },
    { Imię: "Magdalena", Nazwisko: "Kamińska", Email: "magdalena.kaminska@example.com", Telefon: "605-678-901", Miasto: "Poznań" },
    { Imię: "Tomasz", Nazwisko: "Lewandowski", Email: "tomasz.lewandowski@example.com", Telefon: "606-789-012", Miasto: "Gdańsk" },
    { Imię: "Agnieszka", Nazwisko: "Dąbrowska", Email: "agnieszka.dabrowska@example.com", Telefon: "607-890-123", Miasto: "Szczecin" },
    { Imię: "Krzysztof", Nazwisko: "Zieliński", Email: "krzysztof.zielinski@example.com", Telefon: "608-901-234", Miasto: "Bydgoszcz" },
    { Imię: "Ewa", Nazwisko: "Szymańska", Email: "ewa.szymanska@example.com", Telefon: "609-012-345", Miasto: "Lublin" },
    { Imię: "Michał", Nazwisko: "Woźniak", Email: "michal.wozniak@example.com", Telefon: "510-123-456", Miasto: "Białystok" },
    { Imię: "Joanna", Nazwisko: "Kozłowska", Email: "joanna.kozlowska@example.com", Telefon: "511-234-567", Miasto: "Katowice" },
    { Imię: "Paweł", Nazwisko: "Jankowski", Email: "pawel.jankowski@example.com", Telefon: "512-345-678", Miasto: "Rzeszów" },
  ];

  addSheet(
    workbook,
    "Klienci",
    [
      { header: "Imię", key: "Imię", width: 16 },
      { header: "Nazwisko", key: "Nazwisko", width: 18 },
      { header: "Email", key: "Email", width: 34 },
      { header: "Telefon", key: "Telefon", width: 16 },
      { header: "Miasto", key: "Miasto", width: 16 },
    ],
    klienci
  );

  // ------------------------------------------------------------------
  // 5. KartyLojalnościowe (9 wierszy) - nie każdy klient ma kartę
  // ------------------------------------------------------------------
  const kartyLojalnosciowe = [
    { NumerKarty: "KL-1001", Punkty: 320, DataWydania: "2024-02-10", Klient: "Anna Kowalska" },
    { NumerKarty: "KL-1002", Punkty: 150, DataWydania: "2024-03-22", Klient: "Piotr Nowak" },
    { NumerKarty: "KL-1003", Punkty: 890, DataWydania: "2024-01-15", Klient: "Katarzyna Wiśniewska" },
    { NumerKarty: "KL-1004", Punkty: 45, DataWydania: "2024-05-30", Klient: "Magdalena Kamińska" },
    { NumerKarty: "KL-1005", Punkty: 610, DataWydania: "2024-04-18", Klient: "Tomasz Lewandowski" },
    { NumerKarty: "KL-1006", Punkty: 205, DataWydania: "2024-06-01", Klient: "Agnieszka Dąbrowska" },
    { NumerKarty: "KL-1007", Punkty: 1020, DataWydania: "2023-11-09", Klient: "Ewa Szymańska" },
    { NumerKarty: "KL-1008", Punkty: 75, DataWydania: "2024-06-20", Klient: "Joanna Kozłowska" },
    { NumerKarty: "KL-1009", Punkty: 430, DataWydania: "2024-02-28", Klient: "Paweł Jankowski" },
  ];

  addSheet(
    workbook,
    "KartyLojalnościowe",
    [
      { header: "NumerKarty", key: "NumerKarty", width: 16 },
      { header: "Punkty", key: "Punkty", width: 10 },
      { header: "DataWydania", key: "DataWydania", width: 16 },
      { header: "Klient", key: "Klient", width: 26 },
    ],
    kartyLojalnosciowe
  );

  // ------------------------------------------------------------------
  // 6. Zamówienia (15 wierszy)
  // PUŁAPKA (a): wiersz Z-2005 zawiera literówkę w nazwisku klienta
  //              ("Kowalksa" zamiast "Kowalska").
  // PUŁAPKA (c): wiersz Z-2013 wskazuje klienta spoza arkusza Klienci
  //              ("Robert Adamczyk").
  // ------------------------------------------------------------------
  const statusy = ["Nowe", "Opłacone", "Wysłane", "Dostarczone", "Anulowane"];

  const zamowienia = [
    { NumerZamówienia: "Z-2001", DataZłożenia: "2024-06-01", Status: "Dostarczone", Klient: "Anna Kowalska", Uwagi: "" },
    { NumerZamówienia: "Z-2002", DataZłożenia: "2024-06-02", Status: "Wysłane", Klient: "Piotr Nowak", Uwagi: "Prośba o dostawę po 16:00" },
    { NumerZamówienia: "Z-2003", DataZłożenia: "2024-06-03", Status: "Opłacone", Klient: "Katarzyna Wiśniewska", Uwagi: "" },
    { NumerZamówienia: "Z-2004", DataZłożenia: "2024-06-04", Status: "Nowe", Klient: "Marcin Wójcik", Uwagi: "Zamówienie firmowe" },
    { NumerZamówienia: "Z-2005", DataZłożenia: "2024-06-05", Status: "Dostarczone", Klient: "Anna Kowalksa", Uwagi: "" }, // (a) literówka w nazwisku
    { NumerZamówienia: "Z-2006", DataZłożenia: "2024-06-06", Status: "Anulowane", Klient: "Magdalena Kamińska", Uwagi: "Klient zrezygnował" },
    { NumerZamówienia: "Z-2007", DataZłożenia: "2024-06-07", Status: "Wysłane", Klient: "Tomasz Lewandowski", Uwagi: "" },
    { NumerZamówienia: "Z-2008", DataZłożenia: "2024-06-08", Status: "Dostarczone", Klient: "Agnieszka Dąbrowska", Uwagi: "Prezent, proszę o ładne opakowanie" },
    { NumerZamówienia: "Z-2009", DataZłożenia: "2024-06-09", Status: "Opłacone", Klient: "Krzysztof Zieliński", Uwagi: "" },
    { NumerZamówienia: "Z-2010", DataZłożenia: "2024-06-10", Status: "Nowe", Klient: "Ewa Szymańska", Uwagi: "" },
    { NumerZamówienia: "Z-2011", DataZłożenia: "2024-06-11", Status: "Wysłane", Klient: "Michał Woźniak", Uwagi: "Zmiana adresu dostawy" },
    { NumerZamówienia: "Z-2012", DataZłożenia: "2024-06-12", Status: "Dostarczone", Klient: "Joanna Kozłowska", Uwagi: "" },
    { NumerZamówienia: "Z-2013", DataZłożenia: "2024-06-13", Status: "Opłacone", Klient: "Robert Adamczyk", Uwagi: "Nowy klient" }, // (c) klient spoza arkusza Klienci
    { NumerZamówienia: "Z-2014", DataZłożenia: "2024-06-14", Status: "Nowe", Klient: "Paweł Jankowski", Uwagi: "" },
    { NumerZamówienia: "Z-2015", DataZłożenia: "2024-06-15", Status: "Wysłane", Klient: "Piotr Nowak", Uwagi: "Druga dostawa w tym miesiącu" },
  ];

  // sanity check dla wewnętrznej spójności listy statusów (nieużywane w arkuszu, tylko kontrola generatora)
  zamowienia.forEach((z) => {
    if (!statusy.includes(z.Status)) {
      throw new Error(`Nieznany status zamówienia: ${z.Status}`);
    }
  });

  addSheet(
    workbook,
    "Zamówienia",
    [
      { header: "NumerZamówienia", key: "NumerZamówienia", width: 18 },
      { header: "DataZłożenia", key: "DataZłożenia", width: 16 },
      { header: "Status", key: "Status", width: 14 },
      { header: "Klient", key: "Klient", width: 26 },
      { header: "Uwagi", key: "Uwagi", width: 34 },
    ],
    zamowienia
  );

  // ------------------------------------------------------------------
  // 7. PozycjeZamówień (40 wierszy)
  // PUŁAPKA (b): wiersz z Z-2006 zawiera nazwę produktu zapisaną inną
  //              wielkością liter ("mysz bezprzewodowa optic pro").
  // ------------------------------------------------------------------
  const pozycjeZamowien = [
    { Zamówienie: "Z-2001", Produkt: "Słuchawki bezprzewodowe AirSound", Ilość: 1, CenaJednostkowa: 249.99 },
    { Zamówienie: "Z-2001", Produkt: "Powerbank 20000mAh", Ilość: 2, CenaJednostkowa: 129.5 },
    { Zamówienie: "Z-2002", Produkt: "Klawiatura mechaniczna RGB", Ilość: 1, CenaJednostkowa: 319.0 },
    { Zamówienie: "Z-2002", Produkt: "Mysz bezprzewodowa Optic Pro", Ilość: 1, CenaJednostkowa: 89.9 },
    { Zamówienie: "Z-2003", Produkt: "Doniczka ceramiczna Terra", Ilość: 3, CenaJednostkowa: 39.99 },
    { Zamówienie: "Z-2003", Produkt: "Zestaw narzędzi ogrodowych", Ilość: 1, CenaJednostkowa: 159.0 },
    { Zamówienie: "Z-2004", Produkt: "Koc pled bawełniany", Ilość: 2, CenaJednostkowa: 79.9 },
    { Zamówienie: "Z-2004", Produkt: "Lampka biurkowa LED", Ilość: 1, CenaJednostkowa: 99.0 },
    { Zamówienie: "Z-2005", Produkt: "Mata do jogi antypoślizgowa", Ilość: 1, CenaJednostkowa: 69.99 },
    { Zamówienie: "Z-2005", Produkt: "Bidon sportowy 750ml", Ilość: 2, CenaJednostkowa: 24.99 },
    { Zamówienie: "Z-2006", Produkt: "mysz bezprzewodowa optic pro", Ilość: 1, CenaJednostkowa: 89.9 }, // (b) inna wielkość liter
    { Zamówienie: "Z-2006", Produkt: "Hantle regulowane 2x10kg", Ilość: 1, CenaJednostkowa: 249.0 },
    { Zamówienie: "Z-2007", Produkt: "Rower treningowy X200", Ilość: 1, CenaJednostkowa: 1499.0 },
    { Zamówienie: "Z-2007", Produkt: "Bidon sportowy 750ml", Ilość: 1, CenaJednostkowa: 24.99 },
    { Zamówienie: "Z-2008", Produkt: "Krem nawilżający do twarzy", Ilość: 2, CenaJednostkowa: 49.9 },
    { Zamówienie: "Z-2008", Produkt: "Zestaw pędzli do makijażu", Ilość: 1, CenaJednostkowa: 89.0 },
    { Zamówienie: "Z-2009", Produkt: "Perfumy Kwiatowa Nuta 50ml", Ilość: 1, CenaJednostkowa: 189.0 },
    { Zamówienie: "Z-2009", Produkt: "Suszarka do włosów ProDry", Ilość: 1, CenaJednostkowa: 159.9 },
    { Zamówienie: "Z-2010", Produkt: "Powieść Cienie nad Wisłą", Ilość: 2, CenaJednostkowa: 34.9 },
    { Zamówienie: "Z-2010", Produkt: "Podręcznik do programowania w Pythonie", Ilość: 1, CenaJednostkowa: 79.0 },
    { Zamówienie: "Z-2011", Produkt: "Klocki konstrukcyjne 500 elementów", Ilość: 1, CenaJednostkowa: 129.0 },
    { Zamówienie: "Z-2011", Produkt: "Pluszowy miś Bruno", Ilość: 2, CenaJednostkowa: 59.9 },
    { Zamówienie: "Z-2012", Produkt: "Słuchawki bezprzewodowe AirSound", Ilość: 1, CenaJednostkowa: 249.99 },
    { Zamówienie: "Z-2012", Produkt: "Klawiatura mechaniczna RGB", Ilość: 1, CenaJednostkowa: 319.0 },
    { Zamówienie: "Z-2013", Produkt: "Powerbank 20000mAh", Ilość: 1, CenaJednostkowa: 129.5 },
    { Zamówienie: "Z-2013", Produkt: "Mysz bezprzewodowa Optic Pro", Ilość: 1, CenaJednostkowa: 89.9 },
    { Zamówienie: "Z-2014", Produkt: "Doniczka ceramiczna Terra", Ilość: 4, CenaJednostkowa: 39.99 },
    { Zamówienie: "Z-2014", Produkt: "Koc pled bawełniany", Ilość: 1, CenaJednostkowa: 79.9 },
    { Zamówienie: "Z-2015", Produkt: "Lampka biurkowa LED", Ilość: 2, CenaJednostkowa: 99.0 },
    { Zamówienie: "Z-2015", Produkt: "Mata do jogi antypoślizgowa", Ilość: 1, CenaJednostkowa: 69.99 },
    { Zamówienie: "Z-2001", Produkt: "Hantle regulowane 2x10kg", Ilość: 1, CenaJednostkowa: 249.0 },
    { Zamówienie: "Z-2002", Produkt: "Rower treningowy X200", Ilość: 1, CenaJednostkowa: 1499.0 },
    { Zamówienie: "Z-2003", Produkt: "Bidon sportowy 750ml", Ilość: 3, CenaJednostkowa: 24.99 },
    { Zamówienie: "Z-2004", Produkt: "Krem nawilżający do twarzy", Ilość: 1, CenaJednostkowa: 49.9 },
    { Zamówienie: "Z-2007", Produkt: "Zestaw pędzli do makijażu", Ilość: 2, CenaJednostkowa: 89.0 },
    { Zamówienie: "Z-2008", Produkt: "Perfumy Kwiatowa Nuta 50ml", Ilość: 1, CenaJednostkowa: 189.0 },
    { Zamówienie: "Z-2009", Produkt: "Suszarka do włosów ProDry", Ilość: 1, CenaJednostkowa: 159.9 },
    { Zamówienie: "Z-2010", Produkt: "Powieść Cienie nad Wisłą", Ilość: 1, CenaJednostkowa: 34.9 },
    { Zamówienie: "Z-2011", Produkt: "Podręcznik do programowania w Pythonie", Ilość: 1, CenaJednostkowa: 79.0 },
    { Zamówienie: "Z-2012", Produkt: "Klocki konstrukcyjne 500 elementów", Ilość: 1, CenaJednostkowa: 129.0 },
  ];

  if (pozycjeZamowien.length !== 40) {
    throw new Error(
      `Oczekiwano 40 pozycji zamówień, jest ${pozycjeZamowien.length}`
    );
  }

  addSheet(
    workbook,
    "PozycjeZamówień",
    [
      { header: "Zamówienie", key: "Zamówienie", width: 16 },
      { header: "Produkt", key: "Produkt", width: 40 },
      { header: "Ilość", key: "Ilość", width: 10 },
      { header: "CenaJednostkowa", key: "CenaJednostkowa", width: 18 },
    ],
    pozycjeZamowien
  );

  await workbook.xlsx.writeFile(OUTPUT_PATH);
  console.log(`Zapisano plik: ${OUTPUT_PATH}`);
}

main().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
