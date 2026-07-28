import { Directive, ElementRef, Injector, OnDestroy, effect, inject, input } from '@angular/core';
import { ConnectedPosition, Overlay, OverlayRef } from '@angular/cdk/overlay';
import { ComponentPortal } from '@angular/cdk/portal';
import { RecordPreview } from './record-preview';

const OPEN_DELAY_MS = 150;
const WATCHDOG_INTERVAL_MS = 250;

/** Preferowana pozycja pod etykietą, z zawijaniem nad nią, gdy nie mieści się na dole viewportu. */
const POSITIONS: ConnectedPosition[] = [
  { originX: 'start', originY: 'bottom', overlayX: 'start', overlayY: 'top', offsetY: 4 },
  { originX: 'start', originY: 'top', overlayX: 'start', overlayY: 'bottom', offsetY: -4 },
];

/**
 * Podgląd rekordu na hover/focus etykiety chipa — zamiast dropdownu DaisyUI
 * (przycinanego przez overflow kontenera wirtualnego przewijania siatki),
 * renderuje `<app-record-preview>` w CDK Overlay dołączonym do `body`. Panel
 * ma `pointer-events: none` (patrz `.record-preview-overlay-panel` w
 * styles.css), więc nigdy nie przechwytuje wskaźnika — użytkownik może
 * swobodnie zjechać kursorem do chipa w kolejnym wierszu. Otwarcie na hover
 * ma opóźnienie, by uniknąć „sztormu” popoverów przy szybkim przesuwaniu
 * kursora po siatce; fokus klawiaturą otwiera od razu.
 */
@Directive({
  selector: '[appRecordPreviewHover]',
  host: {
    '(mouseenter)': 'scheduleOpen()',
    '(mouseleave)': 'close()',
    '(focusin)': 'open()',
    '(focusout)': 'close()',
  },
})
export class RecordPreviewHoverDirective implements OnDestroy {
  sheetName = input.required<string>();
  rowId = input.required<string>();

  private readonly overlay = inject(Overlay);
  private readonly elementRef = inject(ElementRef<HTMLElement>);
  private readonly injector = inject(Injector);

  private overlayRef: OverlayRef | null = null;
  private openTimeoutId: ReturnType<typeof setTimeout> | null = null;
  private watchdogIntervalId: ReturnType<typeof setInterval> | null = null;

  constructor() {
    // CDK virtual scroll recycles row DOM instead of destroying it, so when
    // the active sheet tab changes, this directive's host element survives
    // and neither `mouseleave` nor `ngOnDestroy` fires. Without this, an
    // overlay opened (or scheduled) for the old sheetName/rowId would stay
    // open indefinitely, showing stale data. Close/cancel here; the next
    // real mouseenter over the recycled row reopens it with fresh inputs.
    effect(() => {
      this.sheetName();
      this.rowId();
      if (this.overlayRef || this.openTimeoutId !== null) {
        this.close();
      }
    });
  }

  protected scheduleOpen(): void {
    this.cancelPendingOpen();
    this.openTimeoutId = setTimeout(() => {
      this.openTimeoutId = null;
      this.open();
    }, OPEN_DELAY_MS);
  }

  protected open(): void {
    this.cancelPendingOpen();
    if (this.overlayRef) return;

    const positionStrategy = this.overlay
      .position()
      .flexibleConnectedTo(this.elementRef)
      .withPositions(POSITIONS);

    this.overlayRef = this.overlay.create({
      positionStrategy,
      scrollStrategy: this.overlay.scrollStrategies.close(),
      panelClass: 'record-preview-overlay-panel',
    });
    // CDK's own `.cdk-overlay-pane { pointer-events: auto }` rule has equal
    // specificity to `.record-preview-overlay-panel` and can win on source
    // order, so set it imperatively here as the authoritative fix.
    this.overlayRef.overlayElement.style.pointerEvents = 'none';

    const portal = new ComponentPortal(RecordPreview, null, this.injector);
    const componentRef = this.overlayRef.attach(portal);
    componentRef.setInput('sheetName', this.sheetName());
    componentRef.setInput('rowId', this.rowId());

    this.startWatchdog();
  }

  protected close(): void {
    this.cancelPendingOpen();
    this.stopWatchdog();
    this.overlayRef?.dispose();
    this.overlayRef = null;
  }

  /**
   * CDK virtual scroll can also stash a removed row's view in its internal
   * template cache instead of destroying it: the host element is detached
   * from the DOM directly, with no `ngOnDestroy`, no input change, and no
   * `mouseleave`/`focusout` — so none of the other close paths fire. There
   * is no event to hook for this case, so poll while an overlay is open
   * (cheap: at most one interval per directive, only while open) and close
   * it once the host is no longer connected/visible.
   */
  private startWatchdog(): void {
    this.watchdogIntervalId ??= setInterval(() => {
      const hostEl = this.elementRef.nativeElement;
      if (!hostEl.isConnected || hostEl.getBoundingClientRect().width === 0) {
        this.close();
      }
    }, WATCHDOG_INTERVAL_MS);
  }

  private stopWatchdog(): void {
    if (this.watchdogIntervalId !== null) {
      clearInterval(this.watchdogIntervalId);
      this.watchdogIntervalId = null;
    }
  }

  private cancelPendingOpen(): void {
    if (this.openTimeoutId !== null) {
      clearTimeout(this.openTimeoutId);
      this.openTimeoutId = null;
    }
  }

  ngOnDestroy(): void {
    this.close();
  }
}
