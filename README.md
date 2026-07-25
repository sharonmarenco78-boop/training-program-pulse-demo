# Training Program Pulse

A responsive training-operations dashboard that turns spreadsheet-based program tracking into a searchable, visual workflow.

> **Portfolio demonstration:** Every person, organization, class, address, cost, purchase order, and attendance total in this repository is fictional. This is not an official system for any institution.

![Training Program Pulse dashboard with fictional data](docs/dashboard-overview.png)

## The problem

Training operations are often managed across several workbook sheets: scheduled classes, requests, trainer assignments, budgets, purchase orders, attendance, and completion steps. That makes it difficult to understand progress, spot risks, or produce a current report without manual reconciliation.

## The solution

Training Program Pulse brings those workflows into one mobile-friendly dashboard:

- Individual class iterations remain separate, even when course names repeat.
- Filters cover course, workflow status, program status, fiscal year, date range, and search.
- Class and date columns support reversible sorting.
- Trainers can be added, activated, and made inactive without changing historical records.
- Attendance, capacity, costs, purchase orders, quotes, and invoices stay connected to each class.
- Excel imports are reviewed before records change.
- Filtered Excel and multi-page PDF reports include dashboard metrics and every matching class.
- Offline mode caches recent data, queues safe edits, and synchronizes after reconnection.
- Destructive bulk actions remain protected and online-only.

## My contribution

This project demonstrates an end-to-end product workflow:

1. Translated stakeholder conversations into operational requirements.
2. Studied a multi-sheet workbook and identified relationships between class requests, scheduled iterations, trainers, costs, and purchase orders.
3. Designed a responsive information hierarchy for desktop and mobile use.
4. Built safe editing, archiving, audit-history, import, export, invoicing, and offline workflows.
5. Iterated on the product using stakeholder feedback and visual QA.

## Product principles

- **Protect history:** records are archived rather than silently erased.
- **Keep iterations distinct:** repeated course names never collapse separate dates or hosts.
- **Make status actionable:** workflow status can be changed directly from the register.
- **Match reports to the screen:** exports follow the active filters and sort order.
- **Design for interruptions:** offline changes are visible and synchronize when connectivity returns.

## Technology

- Next.js 16 and React 19
- TypeScript
- Cloudflare Workers-compatible runtime
- D1/SQLite-style persistent data model
- Recharts for analytics
- SheetJS for Excel import/export
- jsPDF for branded reports, quotes, and invoices
- Service Worker and Web App Manifest for offline/PWA behavior

## Run locally

Requirements: Node.js 22.13 or newer.

```bash
npm install
npm run dev
```

Then open the local address shown in the terminal. Without a configured database binding, the interface uses the included fictional demonstration snapshot.

For a production build:

```bash
npm run build
```

## Demonstration data

The repository ships with a small fictional dataset under `app/data/`. It is intentionally unrelated to real attendees, trainers, agencies, budgets, or purchase orders.

## Privacy and security

- Do not commit `.env` files, credentials, real workbooks, attendee rosters, or production database exports.
- Keep a public portfolio deployment separate from any operational deployment.
- Replace fictional seed data only with other non-sensitive demonstration data.
- Review organizational branding and trademark permissions before adding a real institution’s logo.

## Suggested portfolio talking points

- How workbook rows were modeled as individual class iterations.
- Why training status and program status were kept as separate concepts.
- How filtered reports preserve the user’s current analytical context.
- How offline edits are queued without turning browser storage into the authoritative database.
- How archive controls preserve history and reduce accidental data loss.

## License

The source code is available under the [MIT License](LICENSE). Brand names, logos, and operational datasets are not included.
