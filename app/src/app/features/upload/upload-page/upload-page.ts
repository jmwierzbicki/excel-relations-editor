import { Component, ElementRef, inject, signal, viewChild } from '@angular/core';
import { Router } from '@angular/router';
import { WorkbookStore } from '../../../core/store/workbook.store';

const INFO_PANEL_DISMISSED_KEY = 'excel-relations:how-it-works-dismissed';

/**
 * Ekran startowy: dropzone (drag&drop + input, tylko .xlsx), stan ładowania
 * z `isLoading`, po sukcesie nawigacja do /workbench. Panel „jak to działa”
 * chowany na stałe flagą w localStorage (UX-MUST 9).
 */
@Component({
  selector: 'app-upload-page',
  imports: [],
  templateUrl: './upload-page.html',
})
export class UploadPage {
  private readonly store = inject(WorkbookStore);
  private readonly router = inject(Router);

  protected readonly isLoading = this.store.isLoading;
  protected readonly isDragging = signal(false);
  protected readonly errorMessage = signal<string | null>(null);
  protected readonly showInfoPanel = signal(!this.isInfoPanelDismissed());
  private readonly fileInput = viewChild<ElementRef<HTMLInputElement>>('fileInput');

  private isInfoPanelDismissed(): boolean {
    try {
      return localStorage.getItem(INFO_PANEL_DISMISSED_KEY) === '1';
    } catch {
      return false;
    }
  }

  protected dismissInfo(): void {
    this.showInfoPanel.set(false);
    try {
      localStorage.setItem(INFO_PANEL_DISMISSED_KEY, '1');
    } catch {
      // localStorage niedostępny (np. tryb prywatny) — pomijamy zapamiętanie.
    }
  }

  protected reopenInfo(): void {
    this.showInfoPanel.set(true);
  }

  protected retryUpload(): void {
    this.errorMessage.set(null);
    this.fileInput()?.nativeElement.click();
  }

  protected onDragOver(event: DragEvent): void {
    event.preventDefault();
    this.isDragging.set(true);
  }

  protected onDragLeave(): void {
    this.isDragging.set(false);
  }

  protected onDrop(event: DragEvent): void {
    event.preventDefault();
    this.isDragging.set(false);
    const file = event.dataTransfer?.files?.[0];
    if (file) void this.handleFile(file);
  }

  protected onFileSelected(event: Event): void {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    if (file) void this.handleFile(file);
    input.value = '';
  }

  private async handleFile(file: File): Promise<void> {
    this.errorMessage.set(null);
    if (!file.name.toLowerCase().endsWith('.xlsx')) {
      this.errorMessage.set('Obsługiwane są wyłącznie pliki .xlsx.');
      return;
    }
    try {
      await this.store.loadFile(file);
      await this.router.navigate(['/workbench']);
    } catch (error) {
      this.errorMessage.set(error instanceof Error ? error.message : 'Nie udało się wczytać pliku.');
    }
  }
}
