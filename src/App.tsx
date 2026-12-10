import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  ExternalLink,
  KeyRound,
  Link2,
  LogIn,
  MessageSquare,
  RefreshCw,
  RotateCcw,
  Search,
  SlidersHorizontal,
  Upload,
} from 'lucide-react';
import type {
  DataSourceStatus,
  FilterState,
  SheetRow,
  SheetTab,
  SortState,
} from './types/project';
import { requestGoogleAccessToken } from './utils/googleAuth';
import {
  PrivateSheetError,
  fetchFromJsonEndpoint,
  fetchGoogleSheetWithOAuth,
  fetchPublicGoogleSheet,
  parseGoogleSheetUrl,
  parseUploadedWorkbook,
} from './utils/sheetLoader';

const INITIAL_FILTERS: FilterState = {
  search: '',
  location: 'ALL',
  bhk: 'ALL',
  possession: 'all',
  availability: 'all',
  maxPrice: '',
};

const CLIENT_ID_STORAGE_KEY = 'growth_stories_google_client_id';
const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });

function normalizeLocationLabel(loc: string): string {
  return loc.trim().replace(/\s+/g, ' ');
}

function formatLinkHref(raw: string): string | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
  if (/^https?:\/\//i.test(trimmed)) return trimmed;
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(trimmed)) return `mailto:${trimmed}`;
  return null;
}

function selectPreferredTabIndex(parsedTabs: SheetTab[]): number {
  const flatsIdx = parsedTabs.findIndex((t) => /^flats$/i.test(t.name));
  return flatsIdx >= 0 ? flatsIdx : 0;
}

export function App() {
  const [tabs, setTabs] = useState<SheetTab[]>([]);
  const [activeTabIndex, setActiveTabIndex] = useState(0);
  const [sheetUrlInput, setSheetUrlInput] = useState('');
  const [googleClientId, setGoogleClientId] = useState<string>(() => {
    return (
      localStorage.getItem(CLIENT_ID_STORAGE_KEY) ||
      import.meta.env.VITE_GOOGLE_CLIENT_ID ||
      ''
    );
  });
  const [accessToken, setAccessToken] = useState<string | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [sourceStatus, setSourceStatus] = useState<DataSourceStatus>({
    mode: 'google-sheet',
    label: 'Connecting to Google Sheets...',
    lastUpdated: '',
  });
  const [filters, setFilters] = useState<FilterState>(INITIAL_FILTERS);
  const [sort, setSort] = useState<SortState>({ column: null, direction: 'ascending' });
  const [liveAnnouncement, setLiveAnnouncement] = useState('');
  const [showSourcePanel, setShowSourcePanel] = useState(false);
  const [showMobileFilters, setShowMobileFilters] = useState(false);

  const fileInputRef = useRef<HTMLInputElement>(null);

  const activeTab = tabs[activeTabIndex] ?? tabs[0];
  const rows = useMemo(() => activeTab?.rows ?? [], [activeTab]);

  const applyLoadedTabs = useCallback(
    (loadedTabs: SheetTab[], status: DataSourceStatus, announcement: string) => {
      setTabs(loadedTabs);
      setActiveTabIndex(selectPreferredTabIndex(loadedTabs));
      setFilters(INITIAL_FILTERS);
      setSort({ column: null, direction: 'ascending' });
      setSourceStatus(status);
      setLiveAnnouncement(announcement);
    },
    []
  );

  // Auto-fetch from Google Sheets on initial load if VITE_SHEET_URL is configured
  useEffect(() => {
    const envSheetUrl = import.meta.env.VITE_SHEET_URL as string | undefined;
    if (!envSheetUrl) {
      setSourceStatus({
        mode: 'google-sheet',
        label: 'No sheet loaded',
        lastUpdated: '',
      });
      return;
    }

    const parsed = parseGoogleSheetUrl(envSheetUrl);
    if (!parsed) return;

    let cancelled = false;
    setIsLoading(true);

    fetchPublicGoogleSheet(parsed.spreadsheetId, parsed.gid, parsed.isPublished)
      .then((loadedTabs) => {
        if (cancelled) return;
        applyLoadedTabs(
          loadedTabs,
          {
            mode: 'google-sheet',
            label: `Live Google Sheet (${loadedTabs.length} ${loadedTabs.length === 1 ? 'tab' : 'tabs'})`,
            lastUpdated: new Date().toLocaleTimeString(),
          },
          `Loaded ${loadedTabs.length} tabs from Google Sheets.`
        );
      })
      .catch((err) => {
        if (cancelled) return;
        const isPrivate = err instanceof PrivateSheetError;
        setSourceStatus({
          mode: 'google-sheet',
          label: 'Waiting for Google Sheet access',
          lastUpdated: '',
          error: err instanceof Error ? err.message : 'Unable to fetch Google Sheet.',
          needsPublicAccess: isPrivate,
        });
      })
      .finally(() => {
        if (!cancelled) setIsLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [applyLoadedTabs]);

  // Derive unique locations & BHK tokens for the active tab
  const locationOptions = useMemo(() => {
    const map = new Map<string, string>();
    for (const row of rows) {
      if (!row.location) continue;
      const key = row.location.trim().toLowerCase();
      if (!map.has(key)) {
        map.set(key, normalizeLocationLabel(row.location));
      }
    }
    return Array.from(map.entries())
      .sort((a, b) => collator.compare(a[1], b[1]))
      .map(([key, label]) => ({ key, label }));
  }, [rows]);

  const bhkOptions = useMemo(() => {
    const set = new Set<string>();
    for (const row of rows) {
      for (const token of row.bhkTokens) {
        set.add(token);
      }
    }
    return Array.from(set).sort((a, b) => collator.compare(a, b));
  }, [rows]);

  // Apply filters
  const filteredRows = useMemo(() => {
    const query = filters.search.trim().toLowerCase();
    const maxPriceNum = filters.maxPrice ? Number(filters.maxPrice) : null;

    return rows.filter((row) => {
      if (query) {
        const haystack = Object.values(row.cells).join(' ').toLowerCase();
        if (!haystack.includes(query)) return false;
      }

      if (filters.location !== 'ALL') {
        if (row.location.trim().toLowerCase() !== filters.location) return false;
      }

      if (filters.bhk !== 'ALL') {
        if (!row.bhkTokens.includes(filters.bhk)) return false;
      }

      if (filters.possession === 'rtm' && !row.isRtm) return false;
      if (filters.possession === 'upcoming' && row.isRtm) return false;

      if (filters.availability === 'available' && row.isSoldOut) return false;
      if (filters.availability === 'sold-out' && !row.isSoldOut) return false;

      if (maxPriceNum !== null && !Number.isNaN(maxPriceNum)) {
        if (row.priceNumeric === null || row.priceNumeric > maxPriceNum) return false;
      }

      return true;
    });
  }, [rows, filters]);

  // Apply sorting
  const sortedRows = useMemo(() => {
    if (!sort.column) return filteredRows;
    const col = sort.column;
    const factor = sort.direction === 'ascending' ? 1 : -1;

    return [...filteredRows].sort((a, b) => {
      if (col === 'price') {
        const av = a.priceNumeric;
        const bv = b.priceNumeric;
        if (av !== null && bv !== null) return factor * (av - bv);
        if (av !== null) return -1;
        if (bv !== null) return 1;
      }
      return factor * collator.compare(a[col], b[col]);
    });
  }, [filteredRows, sort]);

  // Summary metrics
  const stats = useMemo(() => {
    const total = filteredRows.length;
    const rtmCount = filteredRows.filter((r) => r.isRtm).length;
    const availableCount = filteredRows.filter((r) => !r.isSoldOut).length;
    const numericPrices = filteredRows
      .map((r) => r.priceNumeric)
      .filter((p): p is number => p !== null);
    const avgPrice =
      numericPrices.length > 0
        ? Math.round(numericPrices.reduce((acc, v) => acc + v, 0) / numericPrices.length)
        : null;

    return { total, rtmCount, availableCount, avgPrice };
  }, [filteredRows]);

  const activeFilterCount = [
    filters.search !== '',
    filters.location !== 'ALL',
    filters.bhk !== 'ALL',
    filters.possession !== 'all',
    filters.availability !== 'all',
    filters.maxPrice !== '',
  ].filter(Boolean).length;

  const hasActiveFilters = activeFilterCount > 0;

  const isStandardPropertyTab = useMemo(() => {
    const cols = activeTab?.columns ?? [];
    if (cols.length === 0) return true;
    return cols.some((c) => /^bhk$/i.test(c.trim()) || /^sizes?$/i.test(c.trim()));
  }, [activeTab]);

  function handleSort(column: NonNullable<SortState['column']>, label: string) {
    setSort((prev) => {
      const nextDirection =
        prev.column === column && prev.direction === 'ascending' ? 'descending' : 'ascending';
      setLiveAnnouncement(`Sorted by ${label}, ${nextDirection}, ${filteredRows.length} rows`);
      return { column, direction: nextDirection };
    });
  }

  async function handleFetchGoogleSheet(e: React.FormEvent) {
    e.preventDefault();
    const trimmedUrl =
      sheetUrlInput.trim() || (import.meta.env.VITE_SHEET_URL as string | undefined) || '';
    const parsed = parseGoogleSheetUrl(trimmedUrl);
    const isJsonOrAppsScript =
      !parsed && /^https?:\/\//i.test(trimmedUrl);

    if (!parsed && !isJsonOrAppsScript) {
      setSourceStatus((prev) => ({
        ...prev,
        error:
          'Invalid URL. Paste a Google Sheets URL, a Google Apps Script Web App URL, or a JSON API URL.',
        needsPublicAccess: false,
      }));
      return;
    }

    setIsLoading(true);
    setSourceStatus((prev) => ({ ...prev, error: undefined, needsPublicAccess: false }));

    try {
      if (isJsonOrAppsScript) {
        const loadedTabs = await fetchFromJsonEndpoint(trimmedUrl);
        applyLoadedTabs(
          loadedTabs,
          {
            mode: 'google-sheet',
            label: `Apps Script / API (${loadedTabs.length} ${loadedTabs.length === 1 ? 'tab' : 'tabs'})`,
            lastUpdated: new Date().toLocaleTimeString(),
          },
          `Loaded ${loadedTabs.length} tabs from API endpoint.`
        );
      } else if (accessToken && parsed) {
        const { tabs: oauthTabs, fileName } = await fetchGoogleSheetWithOAuth(
          parsed.spreadsheetId,
          accessToken
        );
        applyLoadedTabs(
          oauthTabs,
          {
            mode: 'google-sheet',
            label: `${fileName} (Google OAuth • ${oauthTabs.length} tabs)`,
            lastUpdated: new Date().toLocaleTimeString(),
          },
          `Loaded ${fileName} from Google Drive.`
        );
      } else if (parsed) {
        const loadedTabs = await fetchPublicGoogleSheet(
          parsed.spreadsheetId,
          parsed.gid,
          parsed.isPublished
        );
        applyLoadedTabs(
          loadedTabs,
          {
            mode: 'google-sheet',
            label: `Live Google Sheet (${loadedTabs.length} ${loadedTabs.length === 1 ? 'tab' : 'tabs'})`,
            lastUpdated: new Date().toLocaleTimeString(),
          },
          `Loaded ${loadedTabs.length} tabs from Google Sheets.`
        );
      }
    } catch (err) {
      const isPrivate = err instanceof PrivateSheetError;
      setSourceStatus((prev) => ({
        ...prev,
        error: err instanceof Error ? err.message : 'Failed to fetch Google Sheet.',
        needsPublicAccess: isPrivate,
      }));
    } finally {
      setIsLoading(false);
    }
  }

  async function handleGoogleSignInAndFetch() {
    const parsed = parseGoogleSheetUrl(sheetUrlInput);
    if (!parsed) {
      setSourceStatus((prev) => ({
        ...prev,
        error: 'Invalid Google Sheets URL.',
        needsPublicAccess: false,
      }));
      return;
    }

    localStorage.setItem(CLIENT_ID_STORAGE_KEY, googleClientId.trim());
    setIsLoading(true);
    setSourceStatus((prev) => ({ ...prev, error: undefined }));

    try {
      const token = await requestGoogleAccessToken(googleClientId);
      setAccessToken(token);
      const { tabs: oauthTabs, fileName } = await fetchGoogleSheetWithOAuth(
        parsed.spreadsheetId,
        token
      );
      applyLoadedTabs(
        oauthTabs,
        {
          mode: 'google-sheet',
          label: `${fileName} (Google OAuth • ${oauthTabs.length} tabs)`,
          lastUpdated: new Date().toLocaleTimeString(),
        },
        `Signed in and loaded ${fileName} from Google Sheets.`
      );
    } catch (err) {
      setSourceStatus((prev) => ({
        ...prev,
        error: err instanceof Error ? err.message : 'Google Sign-In failed.',
        needsPublicAccess: true,
      }));
    } finally {
      setIsLoading(false);
    }
  }

  async function handleFileUpload(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsLoading(true);
    try {
      const parsedTabs = await parseUploadedWorkbook(file);
      if (parsedTabs.length === 0) {
        throw new Error('No tabular data found in the uploaded file.');
      }
      applyLoadedTabs(
        parsedTabs,
        {
          mode: 'file',
          label: `${file.name} (${parsedTabs.length} ${parsedTabs.length === 1 ? 'tab' : 'tabs'})`,
          lastUpdated: new Date().toLocaleTimeString(),
        },
        `Loaded ${file.name} with ${parsedTabs.length} tabs.`
      );
    } catch (err) {
      setSourceStatus((prev) => ({
        ...prev,
        error: err instanceof Error ? err.message : 'Failed to parse uploaded file.',
        needsPublicAccess: false,
      }));
    } finally {
      setIsLoading(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  }

  function renderSortIcon(column: NonNullable<SortState['column']>) {
    if (sort.column !== column) {
      return <ArrowUpDown size={14} className="sort-icon" aria-hidden="true" />;
    }
    return sort.direction === 'ascending' ? (
      <ArrowUp size={14} className="sort-icon" aria-hidden="true" />
    ) : (
      <ArrowDown size={14} className="sort-icon" aria-hidden="true" />
    );
  }

  function getAriaSort(column: NonNullable<SortState['column']>): 'ascending' | 'descending' | undefined {
    return sort.column === column ? sort.direction : undefined;
  }

  return (
    <div className="app-shell">
      <div role="status" className="sr-only">
        {liveAnnouncement}
      </div>

      {/* Header */}
      <header className="app-header">
        <div className="header-brand">
          <img
            src={`${import.meta.env.BASE_URL}logo.jpg`}
            alt="Sahasritha Realty logo"
            className="header-logo"
          />
          <div className="header-title-group">
            <div className="header-title-row">
              <h1>Sahasritha Realty</h1>
            </div>
            <p className="subtitle">
              Filterable property explorer • {rows.length} total projects
              {activeTab?.name ? (
                <>
                  {' '}
                  in <strong>{activeTab.name}</strong>
                </>
              ) : null}
            </p>
          </div>
        </div>

        <div className="header-actions">
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleFileUpload}
            className="sr-only"
            id="sheet-file-upload"
          />
          <a
            href={`${import.meta.env.BASE_URL}buyer-enquiry.html`}
            className="btn btn-enquiry"
          >
            <MessageSquare size={15} aria-hidden="true" />
            Enquiry
          </a>
          <button
            type="button"
            className="btn btn-header"
            onClick={() => setShowSourcePanel((prev) => !prev)}
            aria-expanded={showSourcePanel || Boolean(sourceStatus.error)}
          >
            <Link2 size={15} aria-hidden="true" />
            Sheet Source
          </button>
          <button
            type="button"
            className="btn btn-header"
            onClick={() => fileInputRef.current?.click()}
            disabled={isLoading}
          >
            <Upload size={15} aria-hidden="true" />
            Upload .XLSX
          </button>
        </div>
      </header>

      {/* Google Sheet Connection Bar (collapsible once connected) */}
      {(showSourcePanel || Boolean(sourceStatus.error)) && (
        <section className="panel source-panel" aria-label="Google Sheet connection">
        <form className="source-form" onSubmit={handleFetchGoogleSheet}>
          <div className="source-input-wrap">
            <Link2 size={16} aria-hidden="true" />
            <label htmlFor="google-sheet-url" className="sr-only">
              Google Sheets URL
            </label>
            <input
              id="google-sheet-url"
              type="url"
              className="input input-with-icon"
              value={sheetUrlInput}
              onChange={(e) => setSheetUrlInput(e.target.value)}
              placeholder="Paste another Google Sheets URL, Apps Script URL, or JSON API URL..."
            />
          </div>
          <button type="submit" className="btn btn-primary" disabled={isLoading}>
            <RefreshCw size={15} aria-hidden="true" />
            {isLoading ? 'Syncing...' : 'Sync Live Sheet'}
          </button>
        </form>

        {/* Google OAuth Sign-In for Private Sheets */}
        <div className="source-form">
          <div className="source-input-wrap">
            <KeyRound size={16} aria-hidden="true" />
            <label htmlFor="google-client-id" className="sr-only">
              Google OAuth Client ID (for private sheets)
            </label>
            <input
              id="google-client-id"
              type="text"
              className="input input-with-icon"
              value={googleClientId}
              onChange={(e) => setGoogleClientId(e.target.value)}
              placeholder="Google OAuth Client ID (required only if sheet is private)..."
            />
          </div>
          <button
            type="button"
            className="btn"
            onClick={handleGoogleSignInAndFetch}
            disabled={isLoading}
          >
            <LogIn size={15} aria-hidden="true" />
            {accessToken ? 'Refresh with Google Account' : 'Sign in with Google & Fetch'}
          </button>
        </div>

        {sourceStatus.error && (
          <div
            className={`alert ${sourceStatus.needsPublicAccess ? 'alert-warning' : 'alert-error'}`}
            role="alert"
          >
            <AlertTriangle size={18} style={{ flexShrink: 0, marginTop: 2 }} aria-hidden="true" />
            <div>
              <strong>{sourceStatus.error}</strong>
              {sourceStatus.needsPublicAccess && (
                <div style={{ marginTop: '0.35rem' }}>
                  Because this Google Sheet is private, either: (1) enter a{' '}
                  <strong>Google OAuth Client ID</strong> (with Drive API enabled &amp;{' '}
                  <code>http://localhost:5173</code> in Authorized JavaScript origins) and click{' '}
                  <strong>Sign in with Google &amp; Fetch</strong>, or (2) ask the sheet owner to
                  set sharing to <strong>Anyone with the link (Viewer)</strong> and click{' '}
                  <strong>Sync Live Sheet</strong>.
                </div>
              )}
            </div>
          </div>
        )}
        </section>
      )}

      {/* Multi-tab switcher */}
      {tabs.length > 1 && (
        <nav className="tabs-bar" aria-label="Spreadsheet tabs">
          {tabs.map((tab, idx) => (
            <button
              key={tab.name}
              type="button"
              role="tab"
              aria-selected={idx === activeTabIndex}
              className="tab-btn"
              onClick={() => {
                setActiveTabIndex(idx);
                setFilters(INITIAL_FILTERS);
                setSort({ column: null, direction: 'ascending' });
              }}
            >
              <span>{tab.name}</span>
              <span className="tab-count">({tab.rows.length})</span>
            </button>
          ))}
        </nav>
      )}

      {/* Summary Stats */}
      <section className="stats-grid" aria-label="Filtered summary">
        <div className="panel stat-card stat-card--indigo">
          <span className="stat-label">Matching Projects</span>
          <span className="stat-value" style={{ color: 'var(--primary)' }}>
            {stats.total}{' '}
            <span style={{ fontSize: '0.85rem', fontWeight: 500, color: 'var(--text-muted)' }}>
              / {rows.length}
            </span>
          </span>
        </div>
        <div className="panel stat-card stat-card--emerald">
          <span className="stat-label">Ready to Move (RTM)</span>
          <span className="stat-value" style={{ color: 'var(--success)' }}>
            {stats.rtmCount}
          </span>
        </div>
        <div className="panel stat-card stat-card--sky">
          <span className="stat-label">Available Units</span>
          <span className="stat-value" style={{ color: 'var(--accent-sky)' }}>
            {stats.availableCount}
          </span>
        </div>
        <div className="panel stat-card stat-card--amber">
          <span className="stat-label">Avg. Base Price / sq.ft.</span>
          <span className="stat-value" style={{ color: 'var(--warning)' }}>
            {stats.avgPrice !== null ? `₹${stats.avgPrice.toLocaleString('en-IN')}` : '—'}
          </span>
        </div>
      </section>

      {/* Filters Panel */}
      <section className="panel filters-panel" aria-label="Project filters">
        <div className="filters-header">
          <div className="filters-title">
            <SlidersHorizontal size={15} aria-hidden="true" />
            <span>Filter Properties</span>
            {activeFilterCount > 0 && (
              <span className="filters-active-badge">{activeFilterCount} active</span>
            )}
          </div>
          {hasActiveFilters && (
            <button
              type="button"
              className="btn btn-ghost"
              style={{ minHeight: 32, padding: '0.25rem 0.6rem', fontSize: '0.8rem' }}
              onClick={() => setFilters(INITIAL_FILTERS)}
            >
              <RotateCcw size={13} aria-hidden="true" />
              Reset All
            </button>
          )}
        </div>

        <div className="filters-body">
          <div className="filters-mobile-bar">
            <div className="source-input-wrap">
              <Search size={15} aria-hidden="true" />
              <label htmlFor="filter-search" className="sr-only">
                Search projects
              </label>
              <input
                id="filter-search"
                type="search"
                className="input input-with-icon"
                placeholder="Search project, location, USP, sizes..."
                value={filters.search}
                onChange={(e) => setFilters((f) => ({ ...f, search: e.target.value }))}
              />
            </div>

            <button
              type="button"
              className="btn filters-toggle-btn"
              aria-expanded={showMobileFilters}
              onClick={() => setShowMobileFilters((prev) => !prev)}
            >
              <SlidersHorizontal size={15} aria-hidden="true" />
              Filters{activeFilterCount > 0 ? ` (${activeFilterCount})` : ''}
            </button>
          </div>

          <div
            className={`filters-collapsible ${
              showMobileFilters ? 'filters-collapsible--open' : ''
            }`}
          >
            <div className="filters-row">
              <div className="filter-field">
                <label htmlFor="filter-location">Location</label>
                <select
                  id="filter-location"
                  className="select"
                  value={filters.location}
                  onChange={(e) => setFilters((f) => ({ ...f, location: e.target.value }))}
                >
                  <option value="ALL">All Locations ({locationOptions.length})</option>
                  {locationOptions.map((loc) => (
                    <option key={loc.key} value={loc.key}>
                      {loc.label}
                    </option>
                  ))}
                </select>
              </div>

              <div className="filter-field">
                <label htmlFor="filter-possession">Possession</label>
                <select
                  id="filter-possession"
                  className="select"
                  value={filters.possession}
                  onChange={(e) =>
                    setFilters((f) => ({
                      ...f,
                      possession: e.target.value as FilterState['possession'],
                    }))
                  }
                >
                  <option value="all">All Timelines</option>
                  <option value="rtm">Ready to Move (RTM)</option>
                  <option value="upcoming">Under Construction / Upcoming</option>
                </select>
              </div>

              <div className="filter-field">
                <label htmlFor="filter-availability">Availability</label>
                <select
                  id="filter-availability"
                  className="select"
                  value={filters.availability}
                  onChange={(e) =>
                    setFilters((f) => ({
                      ...f,
                      availability: e.target.value as FilterState['availability'],
                    }))
                  }
                >
                  <option value="all">All Projects</option>
                  <option value="available">Available Only</option>
                  <option value="sold-out">Sold Out</option>
                </select>
              </div>

              <div className="filter-field">
                <label htmlFor="filter-max-price">Max Price (₹/sq.ft.)</label>
                <input
                  id="filter-max-price"
                  type="number"
                  min="0"
                  step="500"
                  className="input"
                  placeholder="e.g. 8000"
                  value={filters.maxPrice}
                  onChange={(e) => setFilters((f) => ({ ...f, maxPrice: e.target.value }))}
                />
              </div>
            </div>

            <div className="pills-stack">
              {bhkOptions.length > 0 && (
                <div className="pill-group" role="group" aria-label="Filter by BHK">
                  <span className="pill-group-label">BHK:</span>
                  <button
                    type="button"
                    className="filter-pill"
                    aria-pressed={filters.bhk === 'ALL'}
                    onClick={() => setFilters((f) => ({ ...f, bhk: 'ALL' }))}
                  >
                    All
                  </button>
                  {bhkOptions.map((bhk) => (
                    <button
                      key={bhk}
                      type="button"
                      className="filter-pill"
                      aria-pressed={filters.bhk === bhk}
                      onClick={() =>
                        setFilters((f) => ({ ...f, bhk: f.bhk === bhk ? 'ALL' : bhk }))
                      }
                    >
                      {bhk}
                    </button>
                  ))}
                </div>
              )}

              <div className="pill-group" role="group" aria-label="Quick budget presets">
                <span className="pill-group-label">Budget / sq.ft.:</span>
                {[
                  { label: 'Any', value: '' },
                  { label: '≤ ₹6,000', value: '6000' },
                  { label: '≤ ₹8,000', value: '8000' },
                  { label: '≤ ₹12,000', value: '12000' },
                  { label: '≤ ₹15,000', value: '15000' },
                ].map((preset) => (
                  <button
                    key={preset.label}
                    type="button"
                    className="filter-pill filter-pill--budget"
                    aria-pressed={filters.maxPrice === preset.value}
                    onClick={() => setFilters((f) => ({ ...f, maxPrice: preset.value }))}
                  >
                    {preset.label}
                  </button>
                ))}
              </div>
            </div>
          </div>
        </div>
      </section>

      {/* Data Table */}
      <section className="panel table-panel">
        <div
          tabIndex={0}
          role="region"
          aria-labelledby="projects-table-caption"
          className="table-wrapper"
        >
          {sortedRows.length === 0 ? (
            <div className="empty-state">
              <strong>No matching projects found</strong>
              <p>Try adjusting your search query, BHK selection, or price limit.</p>
              {hasActiveFilters && (
                <button
                  type="button"
                  className="btn"
                  onClick={() => setFilters(INITIAL_FILTERS)}
                >
                  Clear all filters
                </button>
              )}
            </div>
          ) : (
            <table>
              <caption id="projects-table-caption" className="sr-only">
                Projects under Growth Stories — {activeTab?.name}
              </caption>
              {isStandardPropertyTab ? (
                <>
                  <thead>
                    <tr>
                      <th scope="col" aria-sort={getAriaSort('project')}>
                        <button
                          type="button"
                          className="sort-btn"
                          aria-description="Sortable"
                          onClick={() => handleSort('project', 'Project')}
                        >
                          <span>PROJECT</span>
                          {renderSortIcon('project')}
                        </button>
                      </th>
                      <th scope="col" aria-sort={getAriaSort('location')}>
                        <button
                          type="button"
                          className="sort-btn"
                          aria-description="Sortable"
                          onClick={() => handleSort('location', 'Location')}
                        >
                          <span>LOCATION</span>
                          {renderSortIcon('location')}
                        </button>
                      </th>
                      <th scope="col" aria-sort={getAriaSort('bhk')}>
                        <button
                          type="button"
                          className="sort-btn"
                          aria-description="Sortable"
                          onClick={() => handleSort('bhk', 'BHK')}
                        >
                          <span>BHK</span>
                          {renderSortIcon('bhk')}
                        </button>
                      </th>
                      <th scope="col">SIZES</th>
                      <th scope="col" aria-sort={getAriaSort('price')}>
                        <button
                          type="button"
                          className="sort-btn"
                          aria-description="Sortable"
                          onClick={() => handleSort('price', 'Price')}
                        >
                          <span>PRICE</span>
                          {renderSortIcon('price')}
                        </button>
                      </th>
                      <th scope="col" aria-sort={getAriaSort('possession')}>
                        <button
                          type="button"
                          className="sort-btn"
                          aria-description="Sortable"
                          onClick={() => handleSort('possession', 'Possession')}
                        >
                          <span>POSSESSION</span>
                          {renderSortIcon('possession')}
                        </button>
                      </th>
                      <th scope="col" aria-sort={getAriaSort('units')}>
                        <button
                          type="button"
                          className="sort-btn"
                          aria-description="Sortable"
                          onClick={() => handleSort('units', 'Units')}
                        >
                          <span>UNITS / AREA</span>
                          {renderSortIcon('units')}
                        </button>
                      </th>
                      <th scope="col">FLOORS / TOWERS</th>
                      <th scope="col">USP</th>
                      <th scope="col">BROCHURE / DRIVE</th>
                      <th scope="col">LEAD REGISTRATION</th>
                    </tr>
                  </thead>
                  <tbody>
                    {sortedRows.map((row: SheetRow) => {
                      const driveHref = formatLinkHref(row.googleDriveLink);
                      const leadHref = formatLinkHref(row.leadRegistration);
                      const rowClass = row.isSoldOut
                        ? 'row--soldout'
                        : row.isRtm
                          ? 'row--rtm'
                          : '';

                      return (
                        <tr key={row.id} className={rowClass}>
                          <th scope="row">{row.project || '—'}</th>
                          <td data-label="Location">
                            {row.location ? (
                              <span className="location-chip">{row.location}</span>
                            ) : (
                              '—'
                            )}
                          </td>
                          <td data-label="BHK">
                            {row.bhk ? <span className="badge badge-bhk">{row.bhk}</span> : '—'}
                          </td>
                          <td data-label="Sizes" className="cell-wrap">
                            {row.sizes || <span className="cell-muted">—</span>}
                          </td>
                          <td data-label="Price">
                            {row.isSoldOut ? (
                              <span className="badge badge-soldout">SOLD OUT</span>
                            ) : row.price ? (
                              <span className="price-text">{row.price}</span>
                            ) : (
                              <span className="cell-muted">—</span>
                            )}
                          </td>
                          <td data-label="Possession">
                            {row.isRtm ? (
                              <span className="badge badge-rtm">{row.possession}</span>
                            ) : row.possession ? (
                              <span className="badge badge-upcoming">{row.possession}</span>
                            ) : (
                              <span className="cell-muted">—</span>
                            )}
                          </td>
                          <td data-label="Units / Area">
                            {row.units || <span className="cell-muted">—</span>}
                          </td>
                          <td data-label="Floors / Towers">
                            {row.floors || <span className="cell-muted">—</span>}
                          </td>
                          <td data-label="USP" className="cell-wrap">
                            {row.usp ? (
                              <span className="usp-chip">{row.usp}</span>
                            ) : (
                              <span className="cell-muted">—</span>
                            )}
                          </td>
                          <td data-label="Drive">
                            {driveHref ? (
                              <a
                                href={driveHref}
                                target="_blank"
                                rel="noreferrer"
                                className="link-pill"
                              >
                                Open <ExternalLink size={12} aria-hidden="true" />
                              </a>
                            ) : (
                              <span className="cell-muted">{row.googleDriveLink || '—'}</span>
                            )}
                          </td>
                          <td data-label="Lead Registration" className="cell-wrap">
                            {leadHref ? (
                              <a
                                href={leadHref}
                                target="_blank"
                                rel="noreferrer"
                                className="link-pill"
                              >
                                {row.leadRegistration}
                              </a>
                            ) : (
                              row.leadRegistration || <span className="cell-muted">—</span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </>
              ) : (
                <>
                  <thead>
                    <tr>
                      {(activeTab?.columns ?? []).map((col) => (
                        <th key={col} scope="col">
                          {col}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {sortedRows.map((row: SheetRow) => {
                      const cols = activeTab?.columns ?? [];
                      return (
                        <tr key={row.id}>
                          {cols.map((col, idx) => {
                            const val = row.cells[col] ?? '';
                            const href = formatLinkHref(val);
                            if (idx === 0) {
                              return (
                                <th key={col} scope="row">
                                  {val || '—'}
                                </th>
                              );
                            }
                            return (
                              <td key={col} data-label={col} className="cell-wrap">
                                {href ? (
                                  <a
                                    href={href}
                                    target="_blank"
                                    rel="noreferrer"
                                    className="link-pill"
                                  >
                                    Open <ExternalLink size={12} aria-hidden="true" />
                                  </a>
                                ) : (
                                  val || <span className="cell-muted">—</span>
                                )}
                              </td>
                            );
                          })}
                        </tr>
                      );
                    })}
                  </tbody>
                </>
              )}
            </table>
          )}
        </div>
      </section>
    </div>
  );
}

export default App;
