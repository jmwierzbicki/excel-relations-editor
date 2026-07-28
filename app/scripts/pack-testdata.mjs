// Pakuje wszystkie pliki .xlsx z ../playground do app/public/testowe-dane.zip.
// Uruchamiane jako prebuild/prestart, żeby zip był dostępny statycznie
// pod /testowe-dane.zip (Angular kopiuje public/ do outputu builda).
import { readdir, readFile, mkdir, writeFile, stat } from 'node:fs/promises';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';

const __dirname = dirname(fileURLToPath(import.meta.url));
const playgroundDir = join(__dirname, '..', '..', 'playground');
const outDir = join(__dirname, '..', 'public');
const outFile = join(outDir, 'testowe-dane.zip');

async function main() {
  let entries;
  try {
    entries = await readdir(playgroundDir);
  } catch {
    console.warn(`[pack-testdata] Katalog playground nie istnieje: ${playgroundDir} — pomijam.`);
    process.exit(0);
  }

  const xlsxFiles = entries.filter((name) => name.toLowerCase().endsWith('.xlsx')).sort();

  if (xlsxFiles.length === 0) {
    console.warn(`[pack-testdata] Brak plików .xlsx w ${playgroundDir} — pomijam.`);
    process.exit(0);
  }

  const zip = new JSZip();
  for (const name of xlsxFiles) {
    const buffer = await readFile(join(playgroundDir, name));
    zip.file(name, buffer);
  }

  await mkdir(outDir, { recursive: true });
  const zipBuffer = await zip.generateAsync({ type: 'nodebuffer' });
  await writeFile(outFile, zipBuffer);

  const { size } = await stat(outFile);
  console.log(`[pack-testdata] Spakowano ${xlsxFiles.length} plik(ów): ${xlsxFiles.join(', ')}`);
  console.log(`[pack-testdata] Zapisano ${outFile} (${size} B)`);
}

main().catch((error) => {
  console.warn(`[pack-testdata] Nieoczekiwany błąd: ${error.message} — pomijam.`);
  process.exit(0);
});
