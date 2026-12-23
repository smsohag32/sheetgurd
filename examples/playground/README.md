# SheetGuard Interactive Playground & Developer Guide

A standalone Vite + React + TypeScript demo and interactive learning studio for **sheetguard**.

## Quick Start

From the repository root:

```bash
npm run demo
```

Or from this directory:

```bash
npm install
npm run dev
```

Open [http://localhost:5178](http://localhost:5178) in your browser.

## What's Included

- **Live Playground** with 4 instant scenarios (no file hunting required):
  1. **Simple Contacts** — minimal 4-column starter schema (unique email, enum, boolean)
  2. **Simple Product SKUs** — everyday 5-column SKU catalog (unique SKU, currency price, integer stock)
  3. **Complex SKU Matrix** — 11-column enterprise schema with regex SKU format, warehouse enums, dates, net-margin cross-column `rowRules`, and `OUT_OF_STOCK` consistency rules
  4. **10,000-Row SKU Bulk** — in-browser 10,000-row performance benchmark
- **Developer Guide** — 5-step tutorial with copy-ready TypeScript, React, Next.js, and Node.js snippets
- **Excel Shortcuts Reference** — visual guide to cursor-drag cell/row/column selection, 4-way fill handle, Name Box & Formula Bar, TSV copy/paste, column resizing, and status-bar aggregations
