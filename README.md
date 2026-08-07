# LedgerLens for Excel

LedgerLens is a Microsoft Excel task-pane add-in that turns common finance and banking spreadsheet work into focused, one-click workflows. It combines a searchable formula library, credit analysis, chart generation, data cleanup, risk highlighting, and executive summaries in a polished React interface.

The project also runs as an interactive browser demo, so recruiters can explore every section without installing Excel.

## Highlights

- Searchable finance formula library with totals, averages, delinquency rate, volatility, IRR, NPV, CAGR, and weighted average
- Formula-driven loan analysis with payment, total interest, LTV, DSCR, and a configurable policy signal
- Column, line, and composition charts built from the current Excel selection
- Duplicate-row cleanup and automatic row/column sizing
- Negative-value exception highlighting
- Executive summary sheet generated from selected numeric data
- Input validation, helpful errors, keyboard-friendly controls, and responsive design
- Office.js integration that operates on the open workbook
- Interactive browser mode with realistic sample portfolio data
- No API key, paid service, customer login, or external database

## Technology

- React 19
- TypeScript
- Microsoft Office.js Excel API
- Vite
- CSS with responsive task-pane layouts
- ESLint
- Vercel

## Run the browser demo

```bash
npm install
npm run dev
```

Open the local address printed by Vite. When the page is not hosted inside Excel, LedgerLens automatically uses interactive demo mode.

## Build and quality checks

```bash
npm run typecheck
npm run lint
npm run build
npm run validate:manifest
```

## Install in Excel for development

1. Run the project locally with HTTPS or deploy it to an HTTPS host.
2. Update every URL in `manifest.xml` to that host.
3. Sideload `manifest.xml` using Microsoft 365's add-in development flow.
4. Open a workbook and choose **Home → LedgerLens → Open LedgerLens**.

Microsoft's official documentation explains the current sideloading steps for Windows and Microsoft 365: [Sideload Office Add-ins for testing](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/test-debug-office-add-ins).

## Project structure

```text
src/
├── data/formulas.ts   Formula catalog
├── lib/excel.ts       Office.js workbook operations
├── App.tsx            Task-pane interface and demo state
├── styles.css         Responsive visual system
└── types.ts           Shared TypeScript models
manifest.xml           Excel add-in registration and ribbon command
```

## Privacy and banking disclaimer

LedgerLens does not send workbook contents to an API or database. All add-in actions run against the open Excel workbook through Office.js.

This is a portfolio demonstration and productivity prototype—not a core banking system, financial adviser, underwriting engine, or compliance-certified product. Financial institutions must validate formulas, thresholds, permissions, audit requirements, retention rules, and regulatory obligations before adapting it for production use. The default 80% LTV and 1.25x DSCR policy indicators are illustrative and can be changed to match an institution's approved policy.

## Screenshots

![LedgerLens dashboard](docs/ledgerlens-dashboard.png)

Additional screenshots can be added for the formula library, credit analysis, chart studio, and data controls.

## Author

Built by **Julian Bartlett** as a portfolio project demonstrating React, TypeScript, Excel automation, data visualization, and finance-oriented product design.

