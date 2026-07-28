import { SHOP_SCHEMA } from '../../schema/shop-schema';
import { parseWorkbookBuffer } from './parse-workbook';
import type { ParsedWorkbookPayload, ParserWorkerRequest, ParserWorkerResponse } from './parser.types';

// ponytail: fallback na główny wątek, gdy worker nie wstaje (sandbox/blob/subpath — import.meta.url bez poprawnej bazy)

/** Parsuje bufor na głównym wątku, odwzorowując dokładnie kształt odpowiedzi workera. */
async function parseOnMainThread(buffer: ArrayBuffer): Promise<ParsedWorkbookPayload> {
  const originalBytes = buffer.slice(0);
  const parsed = await parseWorkbookBuffer(buffer, SHOP_SCHEMA);
  return { ...parsed, originalBytes };
}

/** Uruchamia parsowanie pliku w Web Workerze i zwraca sparsowany stan. */
export function parseWorkbookInWorker(buffer: ArrayBuffer): Promise<ParsedWorkbookPayload> {
  return new Promise((resolve, reject) => {
    if (typeof Worker === 'undefined') {
      console.warn('Web Worker niedostępny w tym środowisku — parsowanie pliku na głównym wątku.');
      parseOnMainThread(buffer).then(resolve, reject);
      return;
    }

    let worker: Worker;
    try {
      worker = new Worker(new URL('./workbook-parser.worker', import.meta.url));
    } catch (error) {
      console.warn('Nie udało się utworzyć Web Workera — parsowanie pliku na głównym wątku.', error);
      parseOnMainThread(buffer).then(resolve, reject);
      return;
    }

    let settled = false;
    // Kopia bufora zachowana na wypadek, gdyby worker padł już po transferze (odpięciu) oryginału.
    const fallbackBuffer = buffer.slice(0);

    worker.onmessage = ({ data }: MessageEvent<ParserWorkerResponse>) => {
      if (settled) return;
      settled = true;
      worker.terminate();
      if (data.type === 'success') {
        resolve(data.result);
      } else {
        reject(new Error(data.message));
      }
    };

    worker.onerror = (event: ErrorEvent) => {
      if (settled) return;
      settled = true;
      worker.terminate();
      console.warn('Worker zawiódł podczas ładowania skryptu — parsowanie pliku na głównym wątku.', event.message);
      parseOnMainThread(fallbackBuffer).then(resolve, reject);
    };

    const request: ParserWorkerRequest = { buffer };
    worker.postMessage(request, [buffer]);
  });
}
