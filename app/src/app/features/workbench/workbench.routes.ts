import { Routes } from '@angular/router';
import { workbenchGuard } from './workbench.guard';

/**
 * Trasy obszaru workbench, ładowane leniwie (razem z guardem) — dzięki temu
 * ciężka zależność writer/exceljs nie trafia do początkowego bundla appki.
 */
export const WORKBENCH_ROUTES: Routes = [
  {
    path: '',
    loadComponent: () => import('./workbench-page/workbench-page').then((m) => m.WorkbenchPage),
    canActivate: [workbenchGuard],
  },
];
