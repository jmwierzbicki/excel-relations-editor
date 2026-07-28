// generate-increment.mjs
// Generuje "dziewiczy" plik przyrostu (increment.xlsx) do testowania
// scalania przyrostowego z istniejącą bazą sklep.xlsx.
// Dane są w pełni zahardkodowane i deterministyczne (bez losowości) -
// każde uruchomienie daje identyczny wynik.
//
// Plik zawiera TYLKO wybrane arkusze (Produkty, Klienci, Zamówienia,
// PozycjeZamówień) - to celowy test scalania częściowego. Nagłówki
// (wiersz 1) są identyczne jak w sklep.xlsx, ale bez żadnych kolumn
// ID/systemowych - dane od wiersza 2, relacje zapisane nieformalnie
// tekstem, tak jak w bazie. Zob. README.md po szczegóły duplikatu
// i celowo wplecionej pułapki.

import ExcelJS from "exceljs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const OUTPUT_PATH = path.join(__dirname, "increment.xlsx");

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
  workbook.created = new Date("2026-07-16T00:00:00Z");

  // ------------------------------------------------------------------
  // 1. Produkty (5 wierszy: 4 nowe + 1 wierny duplikat treści istniejącego
  //    produktu z generate.mjs, do testu odsiewu duplikatów)
  // ------------------------------------------------------------------
  const produkty = [
    { Nazwa: "Stacja dokująca USB-C Hub", Cena: 149.0, Opis: "Hub USB-C z wieloma portami do laptopa", Kategoria: "Elektronika", Tagi: "nowość, premium" },
    { Nazwa: "Namiot turystyczny 2-osobowy", Cena: 349.0, Opis: "Lekki namiot trekkingowy dla dwóch osób", Kategoria: "Sport", Tagi: "eko, bestseller" },
    { Nazwa: "Doniczka wisząca makrama", Cena: 45.0, Opis: "Doniczka wisząca z makramą do roślin", Kategoria: "Dom i ogród", Tagi: "eko, prezent" },
    { Nazwa: "Balsam do ciała Aloesowy", Cena: 29.9, Opis: "Nawilżający balsam do ciała z aloesem", Kategoria: "Uroda", Tagi: "eko, promocja" },
    // DUPLIKAT: skopiowany 1:1 z generate.mjs (produkt "Słuchawki bezprzewodowe AirSound")
    { Nazwa: "Słuchawki bezprzewodowe AirSound", Cena: 249.99, Opis: "Słuchawki nauszne z redukcją szumów", Kategoria: "Elektronika", Tagi: "nowość, bestseller" },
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
  // 2. Klienci (3 nowi klienci, spoza bazy sklep.xlsx)
  // ------------------------------------------------------------------
  const klienci = [
    { Imię: "Bartosz", Nazwisko: "Kaczmarek", Email: "bartosz.kaczmarek@example.com", Telefon: "513-456-789", Miasto: "Toruń" },
    { Imię: "Natalia", Nazwisko: "Piotrowska", Email: "natalia.piotrowska@example.com", Telefon: "514-567-890", Miasto: "Gdynia" },
    { Imię: "Wojciech", Nazwisko: "Krawczyk", Email: "wojciech.krawczyk@example.com", Telefon: "515-678-901", Miasto: "Kielce" },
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
  // 3. Zamówienia (3 nowe zamówienia, numery Z-3001+; dwa wskazują
  //    nowych klientów z tego pliku, jedno wskazuje istniejącego
  //    klienta z bazy sklep.xlsx - "Anna Kowalska")
  // ------------------------------------------------------------------
  const zamowienia = [
    { NumerZamówienia: "Z-3001", DataZłożenia: "2024-07-01", Status: "Nowe", Klient: "Bartosz Kaczmarek", Uwagi: "" },
    { NumerZamówienia: "Z-3002", DataZłożenia: "2024-07-02", Status: "Opłacone", Klient: "Natalia Piotrowska", Uwagi: "Proszę o fakturę" },
    { NumerZamówienia: "Z-3003", DataZłożenia: "2024-07-03", Status: "Wysłane", Klient: "Anna Kowalska", Uwagi: "" }, // istniejący klient z bazy
  ];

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
  // 4. PozycjeZamówień (6 nowych pozycji dla Z-3001+, mieszanka
  //    produktów istniejących i nowych z tego pliku)
  // PUŁAPKA: ostatnia pozycja Z-3003 zawiera literówkę w nazwie produktu
  //          ("Klawiatura mechniczna RGB" zamiast "Klawiatura mechaniczna
  //          RGB") - nie dopasuje się automatycznie do istniejącego
  //          produktu z bazy.
  // ------------------------------------------------------------------
  const pozycjeZamowien = [
    { Zamówienie: "Z-3001", Produkt: "Powerbank 20000mAh", Ilość: 2, CenaJednostkowa: 129.5 },
    { Zamówienie: "Z-3001", Produkt: "Stacja dokująca USB-C Hub", Ilość: 1, CenaJednostkowa: 149.0 },
    { Zamówienie: "Z-3002", Produkt: "Mata do jogi antypoślizgowa", Ilość: 1, CenaJednostkowa: 69.99 },
    { Zamówienie: "Z-3002", Produkt: "Namiot turystyczny 2-osobowy", Ilość: 1, CenaJednostkowa: 349.0 },
    { Zamówienie: "Z-3003", Produkt: "Doniczka wisząca makrama", Ilość: 1, CenaJednostkowa: 45.0 },
    { Zamówienie: "Z-3003", Produkt: "Klawiatura mechniczna RGB", Ilość: 1, CenaJednostkowa: 319.0 }, // PUŁAPKA: literówka
  ];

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
