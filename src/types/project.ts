export interface SheetRow {
  id: string;
  project: string;
  location: string;
  bhk: string;
  sizes: string;
  price: string;
  possession: string;
  units: string;
  floors: string;
  usp: string;
  googleDriveLink: string;
  leadRegistration: string;
  cpContact: string;
  /** Raw cell values keyed by exact column header */
  cells: Record<string, string>;
  /** Any extra columns present in other tabs or future edits */
  extra: Record<string, string>;
  /** Derived fields for filtering & sorting */
  bhkTokens: string[];
  priceNumeric: number | null;
  isSoldOut: boolean;
  isRtm: boolean;
}

export interface SheetTab {
  name: string;
  rows: SheetRow[];
  columns: string[];
}

export type SortDirection = 'ascending' | 'descending';

export interface SortState {
  column: keyof Pick<
    SheetRow,
    'project' | 'location' | 'bhk' | 'sizes' | 'price' | 'possession' | 'units' | 'floors'
  > | null;
  direction: SortDirection;
}

export interface FilterState {
  search: string;
  location: string;
  bhk: string;
  possession: 'all' | 'rtm' | 'upcoming';
  availability: 'all' | 'available' | 'sold-out';
  maxPrice: string;
}

export type DataSourceMode = 'google-sheet' | 'file';

export interface DataSourceStatus {
  mode: DataSourceMode;
  label: string;
  lastUpdated: string;
  error?: string;
  needsPublicAccess?: boolean;
}
