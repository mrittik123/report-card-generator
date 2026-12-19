# Codebase Overview & Developer Reference

> **Project:** Student Report Card Generator — Sister Nivedita Model School  
> **Architecture:** Offline-first SPA built with **HTML5, CSS3, and Pure Vanilla JavaScript (ES Modules)**, bundled with **Vite** and **Workbox PWA (`vite-plugin-pwa`)**, backed by browser **IndexedDB** (`SNMS_ReportCardDB`, schema v3).

---

## 1. Quick Architecture Summary

- **No UI framework or backend server at runtime:** Although `package.json` lists React, Express, Tailwind, and `@google/genai` from a starter template, **none of those are imported or executed**. The active runtime uses pure Vanilla JS modules loaded via `<script type="module" src="/js/app.js">` in `index.html`.
- **Runtime Libraries Actually Used:**
  - `xlsx` (SheetJS) — Smart Excel template generation, workbook reading, consolidated Excel export (`students.js`, `excel_import.js`, `results.js`).
  - `jspdf` + `jspdf-autotable` — A4 Portrait PDF report card rendering (`pdf_generator.js`).
  - `pdf-lib` — Merging individual PDFs into a single roll-number-ordered PDF (`pdf_generator.js`).
  - `jszip` — Packaging individual PDFs (`pdf_generator.js`) and full SHA-256 verified ZIP backups (`backup.js`, `restore.js`).
  - `virtual:pwa-register` — Service Worker registration for offline caching (`app.js`).
- **Single Source of Truth:** Both the **Consolidated Marks Sheet** and the **PDF Report Card Generator / Live Preview** consume `computeClassResults()` from `js/results.js`, guaranteeing identical totals, percentages, grades, and ranks.
- **UI Rendering Pattern:** Each route module renders HTML strings directly into `#main-content` (or sub-containers) and binds DOM event listeners after setting `innerHTML`. Filter/tab state is stored in module-level `let` variables or `container.dataset.*`.
- **Student Identity:** Students are identified and mapped strictly by permanent **Student ID** (`studentId`) across the entire app (no `admissionNo`).
- **Default 2-Term Year Structure:** The system enforces a default maximum of **2 examination terms** per academic year (`Term 1` order 1, `Term 2` order 2). Co-Scholastic, Discipline, Remarks, and Attendance are stored **per student per examination term**.

---

## 2. Project Directory Structure

```text
report-card-generator/
├── index.html                      # App shell (sidebar, topbar, offline banner, main mount, modal & toast roots)
├── package.json                    # Scripts & dependencies (Vite, jsPDF, pdf-lib, JSZip, xlsx, vite-plugin-pwa)
├── vite.config.ts                  # Vite + VitePWA manifest/Workbox config + post-build data/ copy plugin
├── tsconfig.json                   # TypeScript/JS module resolution config (noEmit, allowJs)
├── metadata.json                   # App metadata descriptor
├── README.md                       # Project capabilities and local run instructions
├── .env.example                    # Unused template environment variable placeholders
├── css/
│   ├── layout.css                  # App shell grid, sticky sidebar/topbar, responsive breakpoints
│   ├── style.css                   # Design tokens, panels, tables, forms, mark inputs, modals, toasts
│   └── report-card.css             # A4 portrait live preview styling (.rc-sheet) & @media print rules
├── data/
│   └── initial_configuration.json  # First-launch seed config (school settings, sessions, classes, formats, scales)
├── docs/
│   └── codebase-overview.md        # Developer architecture & file-by-file reference
├── js/
│   ├── app.js                      # Bootstrap, PWA/offline handling, router, Dashboard, School Settings
│   ├── database.js                 # IndexedDB wrapper, atomic multi-store tx, initial seed, v2->v3 upgrade, demo data
│   ├── db_migrations.js            # IndexedDB schema (19 stores + indexes, DB_VERSION=3) & backup migration
│   ├── utilities.js                # Escaping, IDs, dates, rounding, parseMarkInput, SHA-256, modal, toast, download
│   ├── academics.js                # Academic Setup tabbed shell + Sessions, Classes, and Sections CRUD
│   ├── subjects.js                 # Subject master list + Class-wise subject assignment & auto-component seeding
│   ├── examinations.js             # 2-term examination CRUD (MAX_EXAMS_PER_YEAR=2) + sum/weighted calculation rules
│   ├── components.js               # Master components + Class/Term/Subject max marks matrix & presets
│   ├── grading.js                  # 8-point grading scale engine, boundary validation, scale editor & pass rule
│   ├── report_formats.js           # Format 0–4 inheritance resolver, section visibility toggles, Co-Scholastic fields
│   ├── students.js                 # Student master CRUD (Student ID only), photo upload, smart Excel I/O, promotion
│   ├── marks.js                    # Manual scholastic marks grid & exam-wise Co-Scholastic/Attendance entry
│   ├── excel_import.js             # Smart minimal .xlsx templates (_TemplateMeta), validation, legacy mapper, history
│   ├── results.js                  # Central result calculation engine (computeClassResults) & Consolidated Sheet UI/Export
│   ├── pdf_generator.js            # A4 HTML preview, jsPDF generator, pdf-lib merged PDF, JSZip archive export
│   ├── backup.js                   # Complete portable ZIP creator with binary asset extraction & SHA-256 checksums
│   └── restore.js                  # Backup ZIP inspector, SHA-256 verifier, atomic restore + rollback & demo utility
└── public/
    ├── apple-touch-icon.png        # iOS touch icon
    ├── icon.svg                    # Browser favicon
    ├── pwa-192x192.png             # PWA icon (192x192)
    ├── pwa-512x512.png             # PWA icon (512x512)
    ├── pwa-maskable-512x512.png    # PWA maskable icon
    └── assets/
        └── logo.svg                # Default school emblem SVG
```

---

## 3. Core Architecture & Data Model

### 3.1 Navigation & Routes (`js/app.js`)
`appContext` (`{ route, activeSessionId, navigate, refreshGlobalBar }`) is passed to route renderers.

| `data-route` | Page Title | Renderer Function | Module |
| :--- | :--- | :--- | :--- |
| `dashboard` | Dashboard | `renderDashboard(main)` | `js/app.js` |
| `students` | Student Master | `renderStudentsModule(main, appContext)` | `js/students.js` |
| `academics` | Academic Setup | `renderAcademicsModule(main, appContext)` | `js/academics.js` |
| `formats` | Formats & Grading | `renderFormatsAndGradingModule(main)` | `js/report_formats.js` |
| `excel_import` | Excel Templates & Import | `renderExcelImportModule(main, appContext)` | `js/excel_import.js` |
| `marks` | Marks & Attendance Entry | `renderMarksModule(main, appContext)` | `js/marks.js` |
| `consolidated` | Consolidated Marks Sheet | `renderConsolidatedModule(main, appContext)` | `js/results.js` |
| `report_cards` | Report Card Generator | `renderReportCardModule(main, appContext)` | `js/pdf_generator.js` |
| `backup` | Backup & Restore | `renderBackupModule(main, appContext)` | `js/restore.js` |
| `settings` | School Settings | `renderSchoolSettings(main)` | `js/app.js` |

### 3.2 IndexedDB Stores & Key Conventions (`js/db_migrations.js`)
Database: `SNMS_ReportCardDB`, Version: `3` (19 object stores).

| Store Name | `keyPath` | Key Format / Notes |
| :--- | :--- | :--- |
| `students` | `studentId` | Permanent ID (e.g., `SNMS-2026-001`). Mapped strictly by `studentId`. |
| `enrollments` | `id` | `${sessionId}__${studentId}` (links permanent student to session/class/section/roll). |
| `academicSessions` | `id` | e.g., `sess_2026_2027`. Unique index on `name`. |
| `classes` | `id` | e.g., `cls_nursery` .. `cls_std4`. Holds `formatId` and `order`. |
| `sections` | `id` | e.g., `sec_nursery_a`. Indexed by `classId`. |
| `subjects` | `id` | Master subject list (`sub_bengali`, `sub_english`, etc.). |
| `classSubjects` | `id` | `${classId}__${subjectId}`. Maps active subjects and display order per class. |
| `examinations` | `id` | Default 2 terms: `exam_term1` (order 1), `exam_term2` (order 2). |
| `components` | `id` | Master components (`comp_pretest`, `comp_notebook`, `comp_project`, `comp_sea`, `comp_written`). |
| `subjectComponents` | `id` | `${classId}__${examId}__${subjectId}__${componentId}`. Controls `active` and `maxMarks`. |
| `reportFormats` | `id` | `fmt_0_common` .. `fmt_4_std3_4` + custom formats. `studentPhoto` defaults to `false`. |
| `reportFields` | `id` | Co-Scholastic (`group: 'coScholastic'`) and Discipline (`group: 'discipline'`) items. |
| `gradingScales` | `id` | `gs_default_8pt` + class-specific overrides (`classIds[]`, `bands[]`). |
| `studentMarks` | `id` | `${sessionId}__${examId}__${studentId}__${subjectId}__${componentId}`. |
| `studentGrades` | `id` | `${sessionId}__${examId}__${studentId}`. Stores `examId`, `grades`, and optional `remarks` (no `issueDate`). |
| `studentAttendance` | `id` | `${sessionId}__${examId}__${studentId}`. Stores `examId`, `totalWorkingDays`, `attendDays`. |
| `schoolSettings` | `id` | Single record `id: 'default'` (school info, base64 logo/signatures, calc mode, pass rule). |
| `importHistory` | `id` | Audit records for Excel imports (`uid('imp')`). |
| `applicationMetadata` | `key` | App state (`initialized`, `schemaVersion`, `activeSessionId`, `lastBackupDate`, etc.). |

---

## 4. File-by-File Reference

### 4.1 Root & Configuration Files
- **`index.html`:** Static HTML5 shell (sidebar, topbar, session switcher, offline banner, main mount, modal & toast roots) loading `/js/app.js`.
- **`vite.config.ts`:** Vite + `VitePWA` manifest/Workbox config + `copy-data-and-assets` build hook.
- **`package.json` / `tsconfig.json` / `metadata.json` / `README.md`:** Scripts, dependencies, and project docs.

### 4.2 Stylesheets (`css/`)
- **`css/layout.css`:** App shell layout, sticky sidebar & topbar, responsive grids and mobile drawer breakpoints.
- **`css/style.css`:** Blue & White design tokens, panels, tables, forms, mark inputs, modals, and toasts.
- **`css/report-card.css`:** A4 portrait live preview styling (`.rc-sheet`, `.rc-table-dense`, `.rc-remarks-box`, `.rc-remarks-handwrite`, `.rc-att-issue-bar`, `.rc-signatures`) & `@media print` rules matching `jsPDF` output.

### 4.3 Seed Data (`data/`)
- **`data/initial_configuration.json`:** Schema v3 defaults: `Term 1` (order 1) and `Term 2` (order 2), `studentPhoto: false` by default, classes, sections, subjects, components (`comp_written`), formats 0–4, Co-Scholastic/Discipline fields, and 8-point grading scale.

### 4.4 Core Infrastructure (`js/`)
- **`js/db_migrations.js`:** Schema v3 store definitions (`STORE_SCHEMAS`), `runSchemaUpgrades` (drops deprecated `admissionNo` index), and `migrateBackupPayload` (upgrades v1/v2 backup JSONs to v3).
- **`js/database.js`:** IndexedDB CRUD/atomic transactions (`deleteStudentCascade` for atomic student + enrollments/marks/grades/attendance removal), `seedInitialDataIfNeeded`, `upgradeExistingDataIfNeeded` (in-place v2 -> v3 upgrade), and demo student/marks/exam-wise Co-Scholastic/Attendance builders.
- **`js/utilities.js`:** Escaping, UIDs, date/number formatters, `parseMarkInput`, `sha256Hex`, download, modal, and toast helpers.
- **`js/app.js`:** Bootstrap, PWA install/offline banner, router, `renderDashboard`, and `renderSchoolSettings` (including configurable `schoolNameFontSize`).

### 4.5 Academic Setup Modules (`js/`)
- **`js/academics.js`:** Tabbed Academic Setup shell + Sessions and Classes/Sections CRUD.
- **`js/subjects.js`:** Subject master CRUD, per-class assignment, and `ensureSubjectComponentsForClass`.
- **`js/examinations.js`:** 2-term examination management (`MAX_EXAMS_PER_YEAR = 2`) + `calculationMode` (`sum`/`weighted`) & `excludeExemptedFromMax` settings.
- **`js/components.js`:** Master components + Class/Term/Subject max marks matrix and Nursery/Standard presets (`comp_written`).
- **`js/grading.js`:** `resolveGradingScaleForClass`, `computeGradeFromExactPercent`, `validateGradingBands`, and Grading UI.
- **`js/report_formats.js`:** `resolveEffectiveFormat` (inheritance chain including `rankConfig` and `pdfOrdering`), format visibility toggles, rank scope/term weightage & PDF ordering (`roll`/`rank`), and Co-Scholastic/Discipline field CRUD.

### 4.6 Student, Marks, Results & PDF Modules (`js/`)
- **`js/students.js`:** Student Master CRUD (strictly `Student ID`, no `Admission No.`), permanent cascade deletion with confirmation dialog (`deleteStudentCascade`), `openStudentTemplateModal` (7-column class/section-bound `.xlsx` template with `_TemplateMeta`), Excel date/gender normalization, anti-pattern validation, export, and session promotion.
- **`js/marks.js`:** Manual scholastic marks grid (subject/student view) and exam-wise Co-Scholastic/Discipline/Attendance/Optional Remarks grid (no Issue Date field).
- **`js/excel_import.js`:** Smart pre-filled Excel templates (`_TemplateMeta` + per-subject tabs with minimal columns for Scholastic; exam-specific minimal columns without Issue Date for Co-Scholastic), full-subject/component validation preview (`renderImportPreview` with subject filter, no row truncation), standardized 3-mode Custom Master Templates (`downloadCustomLegacyMasterTemplate` with `Instructions`, `Marks_Entry`, `CoScholastic_Discipline` separate tabs, and `_TemplateMeta`), 1-click multi-sheet validation & import (`validateCustomMasterWorkbook`, `renderUnifiedMasterPreview`), flexible legacy column mapper fallback (`Scholastic` & `Co-Scholastic/Discipline/Attendance`), and `importHistory`.
- **`js/results.js`:** `computeClassResults` (class-wise ranking across all sections by default, configurable Term 1/Term 2 weightage for Consolidated Rank, automatic exclusion of inactive/incomplete-mark students with `excludedFromRank` reporting, alphabetical tie-breaking with continuous `1, 2, 3...` numbering, exam-wise Co-Scholastic/Attendance, summed year attendance in Consolidated View, latest non-empty remarks, obtain-only subject/term/grand totals), Consolidated UI (`subject_detail` & `class_summary`), and multi-sheet Excel export (`Class_Summary`, `Subject_Details` consolidated sheet with merged Term headers, plus per-subject sheets).
- **`js/pdf_generator.js`:** Report Card Generator (`Consolidated View` label, inactive students excluded from list view & warnings, default live A4 preview of all selected students with single-student focus toggle, dual left/right institution logos and configurable `schoolNameFontSize` in both PDF and HTML preview, `Roll Number Wise` / `Generated Rank Wise` multi-page PDF ordering, configurable rank scope & Consolidated Term 1/Term 2 weightages, excluded-student notice, auto `todayISO()` Issue Date with override, optional `Include Student Photo` deactivated by default, dense 2-row Term 1 + Term 2 Scholastic table, `OVERALL MARKS` strip `obtained / max`, `T1`/`T2` Co-Scholastic & Discipline tables, Class Teacher Remarks box, parallel Attendance + Date of Issue bar, signatures, legend), HTML preview, and single/merged/ZIP/separate PDF exports.

### 4.7 Backup & Restore Modules (`js/`)
- **`js/backup.js`:** Exports complete portable ZIP (`manifest.json`, `database/all_data.json`, extracted binary photos/logo/signatures, `metadata/schema_version.json`, `metadata/checksum.json`).
- **`js/restore.js`:** Non-destructive ZIP verification (SHA-256 + schema compatibility + `migrateBackupPayload`), automatic pre-restore backup download, atomic restore with rollback, and Sample Data Utility.

---

## 5. Quick Edit Cheat Sheet

| If you need to... | Edit these files |
| :--- | :--- |
| Add a new sidebar page/route | `index.html`, `js/app.js` (`ROUTE_TITLES` & `navigateTo`), plus new module in `js/` |
| Change initial school defaults, classes, subjects, or formats | `data/initial_configuration.json` |
| Add or alter IndexedDB stores or indexes | `js/db_migrations.js` (bump `DB_VERSION` & update `runSchemaUpgrades` / `migrateBackupPayload`) + `js/database.js` |
| Change grade calculation, percentage rules, or ranking | `js/results.js` (`computeClassResults`) & `js/grading.js` (`computeGradeFromExactPercent`) |
| Change PDF report card layout or visual preview | `js/pdf_generator.js` (`generateStudentReportPdfBytes` & `buildHtmlReportCardPreview`) + `css/report-card.css` |
| Modify Excel template columns or validation rules | `js/excel_import.js` (marks/co-scholastic) or `js/students.js` (student master) |
| Modify backup ZIP layout or restore verification | `js/backup.js` & `js/restore.js` |
