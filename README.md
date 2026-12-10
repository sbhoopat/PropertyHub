# Sahasritha Realty

A responsive, single-page React + TypeScript application for exploring and filtering real estate project data from Google Sheets across mobile, tablet, and desktop.

## Features

- **Live Google Sheets Sync**: Reads published Google Sheets (`pubhtml` / `.xlsx` / `.csv`), public sheets, private sheets via Google OAuth 2.0, or Google Apps Script JSON endpoints.
- **Multi-Tab Support**: Automatically loads all tabs from `.xlsx` workbooks (e.g., `Frac`, `Flats`, `Villa`, `commercials`, `Plots`, `Re-sale`).
- **Multi-Dimensional Filtering**:
  - Full-text search across all columns
  - Location dropdown
  - Possession timeline (`Ready to Move (RTM)` vs `Under Construction / Upcoming`)
  - Availability (`Available Only` vs `Sold Out`)
  - BHK quick-filter pills & Budget/sq.ft. preset chips
- **Accessible Sortable Table & Responsive Cards**: Sticky-header table on desktop, 2-column card grid on tablet, and single-column cards on mobile.

## Google Sheet Configuration

The configured Google Sheet URL is:

```text
https://docs.google.com/spreadsheets/d/e/2PACX-1vRgv6IR8q5HR9wd3iAXDy7_LXYneno_D-VuXYsZV_gFuqUsdxqaj6iK_iM6XMC8cI-cQGThkvi4WYec/pubhtml
```

To auto-load this sheet on startup without exposing the URL in the UI, set `VITE_SHEET_URL` in `.env.local`:

```env
VITE_SHEET_URL=https://docs.google.com/spreadsheets/d/e/2PACX-1vRgv6IR8q5HR9wd3iAXDy7_LXYneno_D-VuXYsZV_gFuqUsdxqaj6iK_iM6XMC8cI-cQGThkvi4WYec/pubhtml
```

## Getting Started

```bash
npm install
npm run dev
```

Build for production:

```bash
npm run build
```
