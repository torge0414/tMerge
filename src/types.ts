export type CellRawValue = string | number | boolean | Date | null;

export interface ParsedSheet {
  sheetName: string;
  headers: string[];
  keys: string[];
  source: import('xlsx').WorkSheet;
  headerRow: number;
  sourceColumns: Map<string, number>;
  sourceRows: Map<string, number>;
  definedNames?: Set<string>;
  styles?: import('./lib/styles').StyleSource;
  headerComments: Record<string, string>; // colKey -> comment text (empty string if none)
  rows: Record<string, CellRawValue>[];
  orderedIds: string[];
  rowById: Record<string, Record<string, CellRawValue>>;
}

export interface ParsedWorkbook {
  fileName: string;
  filePath?: string;
  fileSize: number;
  sheetNames: string[];
  sheets: Record<string, ParsedSheet>;
  activeSheetName: string;
}

export type RowDiffStatus = 'conflict' | 'added-b' | 'only-a' | 'same';

export type CellChoice = 'A' | 'B';

export interface CommentDiff {
  commentA: string;
  commentB: string;
  isDifferent: boolean;
}

export interface CellDiff {
  colKey: string;
  valueA: CellRawValue;
  valueB: CellRawValue;
  displayA: string;
  displayB: string;
  isDifferent: boolean;
  isContentDifferent: boolean;
  commentDiff?: CommentDiff;
}

export interface DiffRow {
  id: string;
  displayId: string;
  status: RowDiffStatus;
  rowA: Record<string, CellRawValue> | null;
  rowB: Record<string, CellRawValue> | null;
  cells: Record<string, CellDiff>;
  diffColKeys: string[];
  commentDiffColKeys: string[];
}

export interface ColumnMeta {
  key: string;
  label: string;
  isIdCol: boolean;
  source: 'both' | 'only-a' | 'only-b';
  sourceKeyA?: string;
  sourceKeyB?: string;
  schemaFieldId?: string;
  headerNameDiff?: { A: string; B: string };
  conflictCount: number;
  headerCommentDiff: CommentDiff;
}

export interface DiffResult {
  idColumnHeader: string;
  idHeaderDiff?: { A: string; B: string };
  schemaRowId?: string;
  columns: ColumnMeta[];
  rows: DiffRow[];
  stats: {
    totalRows: number;
    conflictRows: number;
    conflictCells: number;
    addedBRows: number;
    onlyARows: number;
    sameRows: number;
    addedBCols: number;
    onlyACols: number;
    headerNameDiffs: number;
    headerCommentDiffs: number;
  };
  warnings: string[];
}

export type SheetPresence = 'both' | 'added-b' | 'only-a';

export interface SheetDiffEntry {
  sheetName: string;
  presence: SheetPresence;
  sheetA: ParsedSheet | null;
  sheetB: ParsedSheet | null;
  diff: DiffResult;
  hasChanges: boolean;
}

export interface WorkbookDiffResult {
  sheetNames: string[];
  sheets: Record<string, SheetDiffEntry>;
  stats: {
    totalSheets: number;
    changedSheets: number;
    addedBSheets: number;
    onlyASheets: number;
    totalConflictCells: number;
    totalAddedBRows: number;
    totalOnlyARows: number;
  };
}

export interface MergeDecisions {
  /** key: `${rowId}\u0000${colKey}` -> 'A' | 'B' */
  cellChoices: Record<string, CellChoice>;
  idHeaderChoice?: CellChoice;
  /** key: rowId -> boolean (true = keep, false = ignore; undefined = pending for exclusive rows on both sheets) */
  rowIncludes: Record<string, boolean>;
  /** key: colKey -> boolean (true = keep, false = ignore; undefined = pending for exclusive cols on both sheets) */
  columnIncludes: Record<string, boolean>;
  /** key: `${rowId}\u0000${colKey}` -> 'A' | 'B' for cell comment diffs */
  cellCommentChoices: Record<string, CellChoice>;
  /** key: colKey -> 'A' | 'B' for renamed data column headers matched by schema field ID */
  headerNameChoices: Record<string, CellChoice>;
  /** key: colKey -> 'A' | 'B' for header comment diffs */
  headerCommentChoices: Record<string, CellChoice>;
}

export type SheetDecision = 'pending' | 'include' | 'exclude';

export interface DiffTargetItem {
  targetId: string;
  kind: 'cell' | 'row';
  rowId: string;
  colKey?: string;
}

export interface WorkbookDecisions {
  bySheet: Record<string, MergeDecisions>;
  /** Shared sheets are included. Both kinds of exclusive sheets start pending. */
  sheetDecisions: Record<string, SheetDecision>;
}

export type SidebarFilter = 'all-diffs' | 'conflict' | 'added-b' | 'only-a' | 'same' | 'all';

export interface SvnCommitEntry {
  revision: number;
  author: string;
  date: string;
  message: string;
}

export interface SvnFileHistory {
  available: boolean;
  filePath?: string;
  baseRevision?: number;
  lastChangedRevision?: number | null;
  locallyModified?: boolean;
  limit?: number;
  revisions?: SvnCommitEntry[];
  logError?: string | null;
}

export type SvnBlameTarget =
  | {
      kind: 'cell' | 'cell-comment';
      sheetName: string;
      rowId: string;
      colKey: string;
      sourceColKey: string;
      isIdCol?: boolean;
      schemaRowId?: string;
      schemaFieldId?: string;
    }
  | {
      kind: 'header-name' | 'header-comment' | 'column';
      sheetName: string;
      colKey: string;
      sourceColKey: string;
      isIdCol: boolean;
      schemaRowId?: string;
      schemaFieldId?: string;
    }
  | {
      kind: 'row';
      sheetName: string;
      rowId: string;
    }
  | {
      kind: 'sheet';
      sheetName: string;
    };

export type SvnBlameResult =
  | { status: 'found'; commit: SvnCommitEntry }
  | { status: 'uncommitted'; baseCommit?: SvnCommitEntry }
  | { status: 'older-than-limit'; limit: number; oldestChecked: SvnCommitEntry }
  | { status: 'error'; message: string };
