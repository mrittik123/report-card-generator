# Student Report Card Generator — Sister Nivedita Model School

A reliable, single-user, **offline-first** Student Report Card Generator built strictly with **HTML5, CSS3, and Pure Vanilla JavaScript** (no React, Angular, Vue, or backend server required).

## Key Capabilities

- **100% Local & Offline-First**: Stores all data in browser **IndexedDB** (`SNMS_ReportCardDB`) with PWA Service Worker asset caching and an in-app Install button for offline desktop use.
- **Academic Setup**: Configurable academic sessions (`2026-2027`, `2027-2028`), classes (`Nursery` through `STD-IV`), multiple sections per class, class-wise subjects, multi-term examinations, and independent component maximum marks (including Nursery's `Pre. Test 10 + Note Book 10 + Project 10 + SEA 10 + Half Yearly 60 = 100` vs Standard `10 + 5 + 5 + 80 = 100`).
- **Student Master & Promotion**: Permanent Student ID & Admission Number across academic sessions, optional photograph upload, Excel import/export, historical enrollment view, and class promotion without duplicating master records.
- **Configuration-Driven Report Card Formats (Format 0–4)**: Inheritance-based templates with independent visibility controls for Header, Photo, Scholastic Areas, Overall Result, Rank, Co-Scholastic Areas, Discipline, Attendance, Remarks, Issue Date, Signatures, and Grading Legend.
- **Standardized Downloadable Excel Templates & Validation**:
  - Dynamically generates class-specific **Scholastic Areas** and **Co-Scholastic Areas & Attendance** `.xlsx` templates with an `Instructions` sheet.
  - Validates uploaded workbooks row-by-row (unknown students, duplicates, negative/exceeding marks, `AB` / `EX` / blank / `0` handling, attendance checks, and explicit confirmation before overwriting existing records).
  - Also includes a Legacy / Custom Excel Column Mapper and full Import History audit log.
- **Consolidated Marks Sheet & Single Calculation Engine**: Term-wise and component-wise ledger sharing the exact calculation rules with individual PDF report cards (never any discrepancy).
- **PDF Report Card Generator**: A4 Portrait PDFs via `jsPDF` + `jsPDF-AutoTable`, single-student PDF, separate PDFs, Roll-Number-ordered **Merged PDF** via `pdf-lib`, and **ZIP of Individual PDFs** via `JSZip`.
- **Portable SHA-256 Verified Backup & Restore**: One-click `EXPORT COMPLETE BACKUP` ZIP containing `manifest.json`, `database/all_data.json`, student photos, school logo, signatures, `metadata/schema_version.json`, and `metadata/checksum.json`. Safe restoration validates all SHA-256 hashes, downloads an automatic pre-restore safety backup, and restores atomically with rollback protection.

## Running Locally on Windows / Desktop

Use a stable `localhost` origin so IndexedDB storage remains consistent:

```bash
npm install
npm run dev
```

Open `http://localhost:3000` in Chrome or Edge. You can also click **Install Offline App** in the sidebar to run it as a standalone offline desktop application.

To build a production offline bundle:

```bash
npm run build
npm run preview
```
