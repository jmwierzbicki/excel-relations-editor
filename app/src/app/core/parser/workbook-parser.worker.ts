/// <reference lib="webworker" />

import { SHOP_SCHEMA } from '../../schema/shop-schema';
import { parseWorkbookBuffer } from './parse-workbook';
import type { ParserWorkerRequest, ParserWorkerResponse } from './parser.types';

addEventListener('message', async ({ data }: MessageEvent<ParserWorkerRequest>) => {
  // Kopia bajtów zrobiona przed parsowaniem — to ona trafi do stanu jako
  // "oryginał", z którego korzysta writer (na wypadek gdyby parsowanie
  // miało jakikolwiek wpływ na przekazany bufor).
  const originalBytes = data.buffer.slice(0);

  try {
    const parsed = await parseWorkbookBuffer(data.buffer, SHOP_SCHEMA);
    const response: ParserWorkerResponse = {
      type: 'success',
      result: { ...parsed, originalBytes },
    };
    (postMessage as (message: ParserWorkerResponse, transfer: Transferable[]) => void)(response, [originalBytes]);
  } catch (error) {
    const response: ParserWorkerResponse = {
      type: 'error',
      message: error instanceof Error ? error.message : 'Nie udało się odczytać pliku.',
    };
    postMessage(response);
  }
});
