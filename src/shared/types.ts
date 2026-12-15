export type UserRole = 'admin' | 'editor' | 'viewer';

export type ColumnKind = 'weekday' | 'date' | 'time' | 'link' | 'checkbox' | 'text';

export interface UserInfo {
  id: number;
  username: string;
  role: UserRole;
  created_at?: string;
}

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  size?: number;
  color?: string;
  bg?: string;
  align?: 'left' | 'center' | 'right';
  textMode?: 'wrap' | 'clip';
}

export interface CellRecord {
  id?: number | null;
  column_id: number;
  value: string;
  style?: CellStyle | null;
}

export interface ColumnRecord {
  id: number;
  sheet_id: number;
  name: string;
  type: string;
  order_index: number;
  is_deleted?: number;
}

export interface RowRecord {
  id: number;
  sheet_id?: number;
  order_index: number;
  is_deleted?: number;
  cells: CellRecord[];
}

export interface CellMerge {
  id: number;
  sheet_id?: number;
  row_id: number;
  column_from: number;
  column_to: number;
}

export interface SheetSummary {
  id: number;
  name: string;
  created_at?: string;
  owner_id?: number;
}

export interface SheetPayload extends SheetSummary {
  owner_id: number;
  columns: ColumnRecord[];
  rows: RowRecord[];
  merges: CellMerge[];
}

export type HistoryAction =
  | 'cell'
  | 'row_add'
  | 'row_delete'
  | 'col_add'
  | 'col_delete'
  | 'col_rename'
  | 'import'
  | 'revert';

export interface HistoryEntry {
  id: number;
  userId: number | null;
  username: string;
  action: HistoryAction;
  before: Record<string, unknown> | null;
  after: Record<string, unknown> | null;
  reverted: boolean;
  createdAt: string;
}
