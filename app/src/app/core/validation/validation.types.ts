export type IssueCode =
  | 'DUPLICATE_ID'
  | 'DUPLICATE_ROW'
  | 'DANGLING_FK'
  | 'DANGLING_JUNCTION'
  | 'ONE_TO_ONE_VIOLATION'
  | 'MISSING_REQUIRED_REL'
  | 'MISSING_SHEET'
  | 'MISSING_COLUMN'
  | 'UNKNOWN_SHEET'
  | 'AUTO_MATCH_UNCERTAIN'
  | 'AUTO_MATCH_UNRESOLVED'
  | 'MERGE_DUPLICATE'
  | 'MERGE_UNKNOWN_SHEET';

export interface Issue {
  severity: 'error' | 'warning';
  code: IssueCode;
  sheet: string;
  rowId?: string;
  /** Komunikat po polsku, językiem biznesowym — bez terminów FK/GUID/relacja. */
  message: string;
}
