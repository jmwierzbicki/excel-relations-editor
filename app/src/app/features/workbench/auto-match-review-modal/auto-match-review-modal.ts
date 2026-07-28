import { Component, ElementRef, afterRenderEffect, computed, inject, input, output, viewChild } from '@angular/core';
import { evaluateHint } from '../../../core/matching/auto-match';
import { WorkbookStore } from '../../../core/store/workbook.store';
import type { RelationDef } from '../../../schema/schema.types';
import { SHOP_SCHEMA } from '../../../schema/shop-schema';

interface ReviewRow {
  relationName: string;
  childRowId: string;
  childLabel: string;
  rawValue: string;
  kind: 'uncertain' | 'unresolved';
  suggestionRowId?: string;
  suggestionLabel?: string;
}

interface ReviewGroup {
  relation: RelationDef;
  rows: ReviewRow[];
}

/**
 * Modal przeglądu zgłoszonych auto-dopasowań (niepewne + nierozpoznane),
 * pogrupowanych po relacji. Lista jest przeliczana lokalnie z
 * `store.autoMatchFlagged` + `evaluateHint` (ta sama logika co reaktywne
 * `store.autoMatchIssues`, ale z zachowanym `relationName`/`suggestionRowId`,
 * których `Issue` — spłaszczony do samego tekstu komunikatu — nie niesie).
 * „Zastosuj” ustawia sugerowane powiązanie i czyści flagę; „Odrzuć” tylko
 * czyści flagę (rekord zostaje nierozwiązany — zobaczy go zwykła walidacja).
 */
@Component({
  selector: 'app-auto-match-review-modal',
  imports: [],
  templateUrl: './auto-match-review-modal.html',
})
export class AutoMatchReviewModal {
  open = input(false);
  closed = output<void>();

  private readonly store = inject(WorkbookStore);

  private readonly dialogEl = viewChild<ElementRef<HTMLDialogElement>>('dialogEl');
  private lastTrigger: HTMLElement | null = null;

  protected readonly groups = computed<ReviewGroup[]>(() => {
    const tables = this.store.tables();
    const hasOneRelations = this.store.hasOneRelations();
    const manyToManyRelations = this.store.manyToManyRelations();
    const byRelation = new Map<string, ReviewRow[]>();

    for (const { relationName, childRowId } of this.store.autoMatchFlagged()) {
      const relation = SHOP_SCHEMA.relations.find((r) => r.name === relationName);
      if (!relation) continue;

      const resolved =
        relation.type === 'manyToMany'
          ? (manyToManyRelations[relation.name]?.fromToSet[childRowId] ?? []).length > 0
          : (hasOneRelations[relation.name]?.links[childRowId] ?? null) !== null;
      if (resolved) continue;

      const childRow = tables[relation.fromSheet]?.rows[childRowId];
      if (!childRow) continue;

      const hint = evaluateHint(relation, childRow, tables, SHOP_SCHEMA);
      if (hint.kind !== 'uncertain' && hint.kind !== 'unresolved') continue;

      const rows = byRelation.get(relationName) ?? [];
      rows.push({
        relationName,
        childRowId,
        childLabel: this.store.labelFor(relation.fromSheet, childRowId),
        rawValue: hint.rawValue,
        kind: hint.kind,
        suggestionRowId: hint.kind === 'uncertain' ? hint.suggestionRowId : undefined,
        suggestionLabel: hint.kind === 'uncertain' ? hint.suggestionLabel : undefined,
      });
      byRelation.set(relationName, rows);
    }

    return Array.from(byRelation.keys()).map((relationName) => ({
      relation: SHOP_SCHEMA.relations.find((r) => r.name === relationName)!,
      rows: byRelation.get(relationName)!,
    }));
  });

  constructor() {
    afterRenderEffect(() => {
      const isOpen = this.open();
      const dialog = this.dialogEl()?.nativeElement;
      if (!dialog) return;
      if (isOpen && !dialog.open) {
        this.lastTrigger = document.activeElement as HTMLElement | null;
        dialog.showModal();
      } else if (!isOpen && dialog.open) {
        dialog.close();
      }
    });
  }

  /** Ustawia sugerowane powiązanie (hasOne/oneToOne przez setHasOne, manyToMany przez linkManyToMany) i czyści flagę. */
  protected apply(group: ReviewGroup, row: ReviewRow): void {
    if (!row.suggestionRowId) return;
    if (group.relation.type === 'manyToMany') {
      this.store.linkManyToMany(row.relationName, row.childRowId, row.suggestionRowId);
    } else {
      this.store.setHasOne(row.relationName, row.childRowId, row.suggestionRowId);
    }
    this.store.dismissAutoMatchFlag(row.relationName, row.childRowId);
  }

  protected reject(row: ReviewRow): void {
    this.store.dismissAutoMatchFlag(row.relationName, row.childRowId);
  }

  /** Odpala się dla każdego zamknięcia dialogu (ESC, backdrop, „Gotowe”) — jedno miejsce na powiadomienie i zwrot fokusu. */
  protected onDialogClose(): void {
    this.closed.emit();
    this.lastTrigger?.focus();
    this.lastTrigger = null;
  }
}
