import { inject } from '@angular/core';
import { Router, type CanActivateFn } from '@angular/router';
import { WorkbookStore } from '../../core/store/workbook.store';

/** Blokuje wejście na /workbench, gdy nie wczytano jeszcze żadnego pliku. */
export const workbenchGuard: CanActivateFn = () => {
  const store = inject(WorkbookStore);
  const router = inject(Router);
  return store.fileName() !== null ? true : router.parseUrl('/');
};
