import * as XLSX from 'xlsx';
import type { SheetRow, SheetTab } from '../types/project';

export interface ParsedGoogleSheetUrl {
  spreadsheetId: string;
  gid: string;
  isPublished: boolean;
}

/**
 * Extracts spreadsheetId (or published 2PACX-... id) and gid from any Google Sheets URL.
 */
export function parseGoogleSheetUrl(input: string): ParsedGoogleSheetUrl | null {
  const trimmed = input.trim();
  const gidMatch = trimmed.match(/[?&#]gid=(\d+)/);
  const gid = gidMatch ? gidMatch[1] : '0';

  const pubMatch = trimmed.match(/\/spreadsheets\/d\/e\/([a-zA-Z0-9-_]+)/);
  if (pubMatch) {
    return {
      spreadsheetId: pubMatch[1],
      gid,
      isPublished: true,
    };
  }

  const idMatch = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (!idMatch) return null;

  return {
    spreadsheetId: idMatch[1],
    gid,
    isPublished: false,
  };
}

/**
 * Extracts BHK tokens such as "2 BHK", "2.5 BHK", "3 BHK", "4 BHK", "5 BHK" from strings like "2,2.5&3BHK" or "2 & 3bhk".
 */
export function extractBhkTokens(raw: string): string[] {
  if (!raw) return [];
  const normalized = raw
    .toUpperCase()
    .replace(/BHK/g, '')
    .replace(/[&/]/g, ',');
  const matches = normalized.match(/\d+(?:\.\d+)?/g);
  if (!matches) return [];

  const unique = new Set<string>();
  for (const m of matches) {
    const num = Number(m);
    if (!Number.isNaN(num) && num >= 1 && num <= 10) {
      unique.add(`${num} BHK`);
    }
  }
  return Array.from(unique);
}

/**
 * Extracts a representative numeric price per sq.ft. (or numeric value) for sorting and max-price filtering.
 */
export function extractPriceNumeric(raw: string): number | null {
  if (!raw) return null;
  const upper = raw.toUpperCase();
  if (upper.includes('SOLD OUT')) return null;
  if (upper.includes('LAKH') || upper.includes('CR')) return null;

  const cleaned = raw.replace(/,/g, '');
  const match = cleaned.match(/\d{3,6}/);
  if (!match) return null;
  const val = Number(match[0]);
  return Number.isFinite(val) ? val : null;
}

const KNOWN_HEADER_MAP: Array<{
  key: keyof Omit<SheetRow, 'id' | 'extra' | 'bhkTokens' | 'priceNumeric' | 'isSoldOut' | 'isRtm'>;
  patterns: RegExp[];
}> = [
    { key: 'project', patterns: [/^project/i, /^name/i, /builder/i] },
    { key: 'location', patterns: [/^location/i, /^area/i] },
    { key: 'bhk', patterns: [/^bhk/i, /^config/i, /^type/i] },
    { key: 'sizes', patterns: [/^size/i, /^sft/i, /^sq/i] },
    { key: 'price', patterns: [/^price/i, /^rate/i, /^cost/i] },
    { key: 'possession', patterns: [/^possession/i, /^handover/i, /^status/i] },
    { key: 'units', patterns: [/^units/i, /^acres/i] },
    { key: 'floors', patterns: [/^floors/i, /^tower/i] },
    { key: 'usp', patterns: [/^usp/i, /^highlight/i, /^remarks/i] },
    { key: 'googleDriveLink', patterns: [/^google\s*d/i, /^drive/i, /^brochure/i, /^link/i] },
    { key: 'leadRegistration', patterns: [/^lead\s*reg/i, /^registration/i] },
    { key: 'cpContact', patterns: [/^cp\s*code/i, /^mobile/i, /^contact/i] },
  ];

function matchHeaderKey(header: string): string | null {
  const trimmed = header.trim();
  for (const entry of KNOWN_HEADER_MAP) {
    if (entry.patterns.some((p) => p.test(trimmed))) {
      return entry.key;
    }
  }
  return null;
}

/**
 * Converts a 2D array of cells (from CSV or XLSX sheet) into structured SheetRow[].
 */
export function parseMatrixToRows(matrix: unknown[][], tabName: string): { rows: SheetRow[]; columns: string[] } {
  if (!matrix.length) return { rows: [], columns: [] };

  let headerRowIndex = 0;
  for (let i = 0; i < Math.min(matrix.length, 10); i++) {
    const row = matrix[i] ?? [];
    const nonEmpty = row.filter((c) => String(c ?? '').trim() !== '').length;
    const hasProject = row.some((c) => /project/i.test(String(c ?? '')));
    if (hasProject || nonEmpty >= 4) {
      headerRowIndex = i;
      break;
    }
  }

  const rawHeaders = (matrix[headerRowIndex] ?? []).map((h, idx) => {
    const text = String(h ?? '').trim();
    return text || `Column ${idx + 1}`;
  });

  const rows: SheetRow[] = [];

  for (let r = headerRowIndex + 1; r < matrix.length; r++) {
    const cells = matrix[r] ?? [];
    const nonEmptyCount = cells.filter((c) => String(c ?? '').trim() !== '').length;
    if (nonEmptyCount === 0) continue;

    const base: SheetRow = {
      id: `${tabName}-${r}`,
      project: '',
      location: '',
      bhk: '',
      sizes: '',
      price: '',
      possession: '',
      units: '',
      floors: '',
      usp: '',
      googleDriveLink: '',
      leadRegistration: '',
      cpContact: '',
      cells: {},
      extra: {},
      bhkTokens: [],
      priceNumeric: null,
      isSoldOut: false,
      isRtm: false,
    };

    rawHeaders.forEach((header, cIdx) => {
      const val = String(cells[cIdx] ?? '').trim();
      if (!val) return;
      base.cells[header] = val;
      const mapped = matchHeaderKey(header);
      if (mapped && mapped in base) {
        (base as unknown as Record<string, string>)[mapped] = val;
      } else {
        base.extra[header] = val;
      }
    });

    if (Object.keys(base.cells).length === 0) continue;

    base.bhkTokens = extractBhkTokens(base.bhk);
    base.priceNumeric = extractPriceNumeric(base.price);
    base.isSoldOut = /sold\s*out/i.test(base.price);
    base.isRtm = /\brtm\b|ready\s*to\s*move/i.test(base.possession);

    rows.push(base);
  }

  return { rows, columns: rawHeaders };
}

/**
 * Parses an ArrayBuffer of an .xlsx / .xls workbook into SheetTab[].
 */
export function parseWorkbookArrayBuffer(buffer: ArrayBuffer): SheetTab[] {
  const workbook = XLSX.read(buffer, { type: 'array' });
  const tabs: SheetTab[] = [];

  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name];
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
    const { rows, columns } = parseMatrixToRows(matrix, name);
    if (rows.length > 0) {
      tabs.push({ name, rows, columns });
    }
  }
  return tabs;
}

/**
 * Parses an uploaded .xlsx, .xls, or .csv File into SheetTab[].
 */
export async function parseUploadedWorkbook(file: File): Promise<SheetTab[]> {
  const buffer = await file.arrayBuffer();
  return parseWorkbookArrayBuffer(buffer);
}

/**
 * Parses CSV text into a single SheetTab.
 */
export function parseCsvToTab(csvText: string, tabName = 'Flats'): SheetTab {
  const workbook = XLSX.read(csvText, { type: 'string' });
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(firstSheet, { header: 1, defval: '' });
  const { rows, columns } = parseMatrixToRows(matrix, tabName);
  return { name: tabName, rows, columns };
}

export class PrivateSheetError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'PrivateSheetError';
  }
}

/**
 * Attempts to fetch a public Google Sheet (supports both /d/e/2PACX-.../pubhtml and /d/<ID>/edit URLs).
 */
export async function fetchPublicGoogleSheet(
  spreadsheetId: string,
  gid: string,
  isPublished = false
): Promise<SheetTab[]> {
  const xlsxUrl = isPublished
    ? `https://docs.google.com/spreadsheets/d/e/${spreadsheetId}/pub?output=xlsx`
    : `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=xlsx`;

  // 1. Try .xlsx export first (gives all tabs like Frac, Flats, Villa, etc.)
  try {
    const res = await fetch(xlsxUrl, { mode: 'cors' });
    const contentType = res.headers.get('content-type') ?? '';
    if (res.ok && !contentType.includes('text/html')) {
      const buffer = await res.arrayBuffer();
      const tabs = parseWorkbookArrayBuffer(buffer);
      if (tabs.length > 0) return tabs;
    }
  } catch {
    // Fall through to CSV endpoints
  }

  // 2. Fallback to CSV endpoints
  const candidateUrls = isPublished
    ? [
      ...(gid !== '0'
        ? [
          `https://docs.google.com/spreadsheets/d/e/${spreadsheetId}/pub?gid=${gid}&single=true&output=csv`,
        ]
        : []),
      `https://docs.google.com/spreadsheets/d/e/${spreadsheetId}/pub?output=csv`,
    ]
    : [
      `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=csv&gid=${gid}`,
      `https://docs.google.com/spreadsheets/d/${spreadsheetId}/gviz/tq?tqx=out:csv&gid=${gid}`,
    ];

  let lastError: Error | null = null;

  for (const url of candidateUrls) {
    try {
      const response = await fetch(url, { mode: 'cors' });
      const text = await response.text();

      const looksLikeHtml =
        text.trimStart().startsWith('<!DOCTYPE') ||
        text.trimStart().startsWith('<html') ||
        text.includes('accounts.google.com');

      if (looksLikeHtml || response.status === 401 || response.status === 403) {
        throw new PrivateSheetError(
          'This Google Sheet requires authentication. Sign in with Google below (using an OAuth Client ID) or share the sheet as "Anyone with the link can view".'
        );
      }

      if (!response.ok) {
        throw new Error(`HTTP ${response.status} while fetching spreadsheet`);
      }

      const tab = parseCsvToTab(text, `Sheet (gid ${gid})`);
      if (tab.rows.length === 0) {
        throw new Error('The fetched sheet returned 0 data rows.');
      }
      return [tab];
    } catch (err) {
      if (err instanceof PrivateSheetError) {
        throw err;
      }
      lastError = err instanceof Error ? err : new Error(String(err));
    }
  }

  throw (
    lastError ??
    new PrivateSheetError(
      'Unable to fetch Google Sheet publicly. Sign in with Google below or set sharing to "Anyone with the link can view".'
    )
  );
}

/**
 * Fetches a private (or .XLSX) Google Sheet using Google Drive API v3 and an OAuth2 access token.
 * Works for both native Google Spreadsheets and .XLSX files stored in Google Drive.
 */
export async function fetchGoogleSheetWithOAuth(
  spreadsheetId: string,
  accessToken: string
): Promise<{ tabs: SheetTab[]; fileName: string }> {
  const headers = { Authorization: `Bearer ${accessToken}` };

  // Check file metadata to see if it's a native Google Sheet or an uploaded .XLSX file
  const metaRes = await fetch(
    `https://www.googleapis.com/drive/v3/files/${spreadsheetId}?fields=name,mimeType`,
    { headers }
  );

  if (!metaRes.ok) {
    const errText = await metaRes.text();
    throw new Error(`Google Drive API error (${metaRes.status}): ${errText}`);
  }

  const meta = (await metaRes.json()) as { name?: string; mimeType?: string };
  const fileName = meta.name ?? 'Google Sheet';
  const isNativeGoogleSheet = meta.mimeType === 'application/vnd.google-apps.spreadsheet';

  const downloadUrl = isNativeGoogleSheet
    ? `https://www.googleapis.com/drive/v3/files/${spreadsheetId}/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`
    : `https://www.googleapis.com/drive/v3/files/${spreadsheetId}?alt=media`;

  const fileRes = await fetch(downloadUrl, { headers });
  if (!fileRes.ok) {
    const errText = await fileRes.text();
    throw new Error(`Failed to download spreadsheet (${fileRes.status}): ${errText}`);
  }

  const buffer = await fileRes.arrayBuffer();
  const tabs = parseWorkbookArrayBuffer(buffer);
  if (tabs.length === 0) {
    throw new Error('The spreadsheet was downloaded, but no data rows were found.');
  }

  return { tabs, fileName };
}

function objectArrayToTab(records: Array<Record<string, unknown>>, tabName: string): SheetTab | null {
  if (records.length === 0) return null;
  const headerSet = new Set<string>();
  for (const rec of records) {
    for (const k of Object.keys(rec)) {
      if (k.trim()) headerSet.add(k);
    }
  }
  const headers = Array.from(headerSet);
  const matrix: unknown[][] = [
    headers,
    ...records.map((rec) => headers.map((h) => rec[h] ?? '')),
  ];
  const { rows, columns } = parseMatrixToRows(matrix, tabName);
  return rows.length > 0 ? { name: tabName, rows, columns } : null;
}

/**
 * Fetches JSON data from a Google Apps Script Web App URL (or custom FastAPI/Node backend endpoint).
 * Supports either an array of row objects `[ { PROJECT: ..., LOCATION: ... }, ... ]`
 * or a multi-tab map `{ Flats: [...], Villa: [...] }`.
 */
export async function fetchFromJsonEndpoint(url: string): Promise<SheetTab[]> {
  const response = await fetch(url.trim());
  const text = await response.text();

  if (text.trimStart().startsWith('<!DOCTYPE') || text.trimStart().startsWith('<html')) {
    throw new PrivateSheetError(
      'The Apps Script / API endpoint returned an HTML page (likely requires sign-in or "Who has access" is not set to "Anyone").'
    );
  }

  if (!response.ok) {
    throw new Error(`Endpoint returned HTTP ${response.status}`);
  }

  const json = JSON.parse(text) as unknown;

  if (Array.isArray(json)) {
    const tab = objectArrayToTab(json as Array<Record<string, unknown>>, 'Sheet Data');
    if (!tab) throw new Error('The JSON endpoint returned 0 rows.');
    return [tab];
  }

  if (json && typeof json === 'object') {
    const tabs: SheetTab[] = [];
    for (const [tabName, val] of Object.entries(json as Record<string, unknown>)) {
      if (Array.isArray(val)) {
        const tab = objectArrayToTab(val as Array<Record<string, unknown>>, tabName);
        if (tab) tabs.push(tab);
      }
    }
    if (tabs.length > 0) return tabs;
  }

  throw new Error('Unsupported JSON format. Expected an array of row objects.');
}
