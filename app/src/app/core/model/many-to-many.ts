import type { ManyToManyRelationState } from './workbook-state.types';

function emptyState(): ManyToManyRelationState {
  return { fromToSet: {}, toFromSet: {} };
}

/** Dodaje powiązanie from<->to (idempotentnie), zwracając nowy obiekt stanu. */
export function addPair(
  state: ManyToManyRelationState | undefined,
  fromId: string,
  toId: string
): ManyToManyRelationState {
  const base = state ?? emptyState();
  const fromList = base.fromToSet[fromId] ?? [];
  const toList = base.toFromSet[toId] ?? [];

  return {
    fromToSet: fromList.includes(toId)
      ? base.fromToSet
      : { ...base.fromToSet, [fromId]: [...fromList, toId] },
    toFromSet: toList.includes(fromId)
      ? base.toFromSet
      : { ...base.toFromSet, [toId]: [...toList, fromId] },
  };
}

/** Usuwa powiązanie from<->to, zwracając nowy obiekt stanu. */
export function removePair(
  state: ManyToManyRelationState | undefined,
  fromId: string,
  toId: string
): ManyToManyRelationState {
  const base = state ?? emptyState();
  const fromList = base.fromToSet[fromId] ?? [];
  const toList = base.toFromSet[toId] ?? [];

  return {
    fromToSet: { ...base.fromToSet, [fromId]: fromList.filter((id) => id !== toId) },
    toFromSet: { ...base.toFromSet, [toId]: toList.filter((id) => id !== fromId) },
  };
}
