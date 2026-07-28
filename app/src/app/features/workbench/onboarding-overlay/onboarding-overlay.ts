import { Component, signal } from '@angular/core';

const ONBOARDING_DONE_KEY = 'xr-onboarding-done';

/**
 * Nakładka powitalna pokazywana tylko przy pierwszym uruchomieniu (flaga w
 * localStorage). Samodzielna — nie renderuje niczego, gdy flaga jest już
 * ustawiona. Nigdy nie blokuje interakcji: klik w tło też ją odprawia.
 */
@Component({
  selector: 'app-onboarding-overlay',
  imports: [],
  templateUrl: './onboarding-overlay.html',
})
export class OnboardingOverlay {
  protected readonly dismissed = signal(this.isDone());

  private isDone(): boolean {
    try {
      return localStorage.getItem(ONBOARDING_DONE_KEY) === '1';
    } catch {
      return false;
    }
  }

  protected dismiss(): void {
    this.dismissed.set(true);
    try {
      localStorage.setItem(ONBOARDING_DONE_KEY, '1');
    } catch {
      // localStorage niedostępny (np. tryb prywatny) — pomijamy zapamiętanie.
    }
  }
}
