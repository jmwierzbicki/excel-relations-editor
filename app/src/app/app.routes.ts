import { Routes } from '@angular/router';

export const routes: Routes = [
  {
    path: '',
    loadComponent: () => import('./features/upload/upload-page/upload-page').then((m) => m.UploadPage),
  },
  {
    path: 'workbench',
    loadChildren: () => import('./features/workbench/workbench.routes').then((m) => m.WORKBENCH_ROUTES),
  },
  { path: '**', redirectTo: '' },
];
