import { Component, input, output, signal } from '@angular/core';
import type { Issue } from '../../../core/validation/validation.types';

/**
 * Modal blokujący pobranie pliku, gdy istnieją błędy (severity 'error'):
 * wymaga zaznaczenia checkboxa świadomej zgody przed odblokowaniem przycisku
 * pobrania (UX-MUST 8).
 */
@Component({
  selector: 'app-export-modal',
  imports: [],
  templateUrl: './export-modal.html',
})
export class ExportModal {
  isOpen = input(false);
  errors = input<Issue[]>([]);

  confirm = output<void>();
  cancel = output<void>();

  protected readonly acknowledged = signal(false);

  protected setAcknowledged(checked: boolean): void {
    this.acknowledged.set(checked);
  }

  protected onConfirm(): void {
    if (!this.acknowledged()) return;
    this.confirm.emit();
    this.acknowledged.set(false);
  }

  protected onCancel(): void {
    this.acknowledged.set(false);
    this.cancel.emit();
  }
}
