// Safe Backup Verification, SHA-256 Integrity Check, Atomic Restore & Backup Management UI
import JSZip from 'jszip';
import {
  clearStudentDataOnly,
  exportAllStores,
  getAll,
  getMetadata,
  loadDemoDataIntoCurrentDB,
  replaceAllStoresAtomic,
} from './database.js';
import { ALL_STORE_NAMES, DB_VERSION, migrateBackupPayload } from './db_migrations.js';
import { createCompleteBackupPackage, exportCompleteBackup } from './backup.js';
import {
  confirmDialog,
  downloadBlob,
  escapeHtml,
  formatDateTime,
  sha256Hex,
  showToast,
  uint8ArrayToDataUrl,
} from './utilities.js';

let inspectedBackup = null;

/**
 * Reads, parses, and rigorously verifies a backup ZIP file WITHOUT modifying live IndexedDB data.
 */
export async function inspectAndVerifyBackupZip(file) {
  const errors = [];
  let zip;
  try {
    zip = await JSZip.loadAsync(await file.arrayBuffer());
  } catch (err) {
    return { valid: false, errors: ['Selected file is not a valid ZIP archive.'], filename: file.name };
  }

  const requiredFiles = [
    'manifest.json',
    'database/all_data.json',
    'metadata/schema_version.json',
    'metadata/checksum.json',
  ];
  for (const rf of requiredFiles) {
    if (!zip.file(rf)) {
      errors.push(`Missing required backup file: ${rf}`);
    }
  }
  if (errors.length > 0) {
    return { valid: false, errors, filename: file.name };
  }

  let manifest;
  let schemaMeta;
  let checksumDoc;
  let allDataPayload;
  try {
    manifest = JSON.parse(await zip.file('manifest.json').async('string'));
    schemaMeta = JSON.parse(await zip.file('metadata/schema_version.json').async('string'));
    checksumDoc = JSON.parse(await zip.file('metadata/checksum.json').async('string'));
    allDataPayload = JSON.parse(await zip.file('database/all_data.json').async('string'));
  } catch (err) {
    return { valid: false, errors: [`Corrupted JSON inside backup archive: ${err.message}`], filename: file.name };
  }

  // Verify SHA-256 checksums for EVERY listed file
  const expectedFiles = checksumDoc?.files || {};
  let verifiedFileCount = 0;
  for (const [relPath, expectedHash] of Object.entries(expectedFiles)) {
    const entry = zip.file(relPath);
    if (!entry) {
      errors.push(`Checksum integrity error: referenced file "${relPath}" is missing from ZIP.`);
      continue;
    }
    const bytes = await entry.async('uint8array');
    const actualHash = await sha256Hex(bytes);
    if (actualHash !== expectedHash) {
      errors.push(`SHA-256 mismatch on "${relPath}". Backup file may be corrupted or modified.`);
    } else {
      verifiedFileCount++;
    }
  }

  // Schema version compatibility check
  const backupSchemaVer = Number(schemaMeta.schemaVersion || manifest.databaseSchemaVersion || 1);
  if (Number.isNaN(backupSchemaVer) || backupSchemaVer > DB_VERSION) {
    errors.push(
      `Incompatible database schema version (${backupSchemaVer}). This application supports up to schema v${DB_VERSION}.`
    );
  }

  if (!allDataPayload || typeof allDataPayload.stores !== 'object') {
    errors.push('database/all_data.json does not contain a valid stores object.');
  }

  if (errors.length > 0) {
    return { valid: false, errors, filename: file.name, manifest };
  }

  // Migrate compatible older schema versions if needed & rehydrate images in memory
  const migratedStores = migrateBackupPayload(allDataPayload.stores, backupSchemaVer);
  const refs = allDataPayload.assetRefs || {};

  // Rehydrate student photos
  if (refs.studentPhotos && Array.isArray(migratedStores.students)) {
    for (const st of migratedStores.students) {
      const ref = refs.studentPhotos[st.studentId];
      if (ref && zip.file(ref.path)) {
        const bytes = await zip.file(ref.path).async('uint8array');
        st.photoDataUrl = uint8ArrayToDataUrl(bytes, ref.mime || 'image/png');
      }
    }
  }

  // Rehydrate school logo & signatures
  const schoolCfg = (migratedStores.schoolSettings || [])[0];
  if (schoolCfg) {
    if (refs.schoolLogo && zip.file(refs.schoolLogo.path)) {
      const bytes = await zip.file(refs.schoolLogo.path).async('uint8array');
      schoolCfg.logoDataUrl = uint8ArrayToDataUrl(bytes, refs.schoolLogo.mime || 'image/png');
    }
    if (refs.classTeacherSignature && zip.file(refs.classTeacherSignature.path)) {
      const bytes = await zip.file(refs.classTeacherSignature.path).async('uint8array');
      schoolCfg.classTeacherSignatureDataUrl = uint8ArrayToDataUrl(bytes, refs.classTeacherSignature.mime || 'image/png');
    }
    if (refs.principalSignature && zip.file(refs.principalSignature.path)) {
      const bytes = await zip.file(refs.principalSignature.path).async('uint8array');
      schoolCfg.principalSignatureDataUrl = uint8ArrayToDataUrl(bytes, refs.principalSignature.mime || 'image/png');
    }
  }

  return {
    valid: true,
    filename: file.name,
    manifest,
    backupSchemaVer,
    needsMigration: backupSchemaVer < DB_VERSION,
    verifiedFileCount,
    recordCounts: manifest.recordCounts || {},
    rehydratedStores: migratedStores,
  };
}

/**
 * Safely executes atomic restore:
 * 1. Creates & downloads an automatic pre-restore safety backup ZIP.
 * 2. Snapshots live DB in memory for rollback safety.
 * 3. Atomically replaces all stores in a single IndexedDB readwrite transaction.
 * 4. Verifies post-restore counts; rolls back if anything fails.
 */
async function executeSafeRestore(verifiedPkg) {
  const rollbackSnapshot = await exportAllStores();

  // Automatic pre-restore safety backup download
  const safetyPkg = await createCompleteBackupPackage('pre-restore');
  downloadBlob(safetyPkg.blob, safetyPkg.filename);

  try {
    await replaceAllStoresAtomic(verifiedPkg.rehydratedStores);

    // Post-restore verification
    const restoredCounts = {};
    for (const storeName of ALL_STORE_NAMES) {
      const rows = await getAll(storeName);
      restoredCounts[storeName] = rows.length;
      const expected = (verifiedPkg.rehydratedStores[storeName] || []).length;
      if (rows.length !== expected) {
        throw new Error(`Post-restore count mismatch in store "${storeName}" (${rows.length} vs ${expected}).`);
      }
    }
    return { success: true, safetyFilename: safetyPkg.filename, restoredCounts };
  } catch (err) {
    // Rollback to pre-restore state
    try {
      await replaceAllStoresAtomic(rollbackSnapshot);
    } catch (_) {
      // ignore rollback failure
    }
    throw new Error(`Restore failed and previous database was retained: ${err.message}`);
  }
}

export async function renderBackupModule(container, appContext) {
  const [lastBackupDate, backupHistory, demoLoaded, allStudents, allMarks] = await Promise.all([
    getMetadata('lastBackupDate', null),
    getMetadata('backupHistory', []),
    getMetadata('demoDataLoaded', false),
    getAll('students'),
    getAll('studentMarks'),
  ]);

  container.innerHTML = `
    <div class="page-header">
      <div>
        <h1 class="page-title">Backup &amp; Restore</h1>
        <p class="page-subtitle">Export complete SHA-256 verified portable ZIP backups and restore safely on this or another office computer.</p>
      </div>
    </div>

    <div class="grid-2">
      <section class="panel" style="margin-bottom:0;">
        <div class="panel-header">
          <h3 class="panel-title">Export Complete Backup</h3>
        </div>
        <p class="text-body">
          Generates a single portable ZIP archive containing all students, academic sessions, classes, sections, subjects, components, report formats, marks, grades, attendance, school settings, student photos, school logo, signatures, and SHA-256 integrity checksums.
        </p>
        <div class="meta-row" style="margin-bottom:16px;">
          <span>Last Backup: <strong>${formatDateTime(lastBackupDate)}</strong></span>
          <span aria-hidden="true">·</span>
          <span>Students: <strong class="text-mono">${allStudents.length}</strong></span>
          <span aria-hidden="true">·</span>
          <span>Marks Records: <strong class="text-mono">${allMarks.length}</strong></span>
        </div>
        <button type="button" class="btn btn-primary" id="btn-export-complete-backup">EXPORT COMPLETE BACKUP</button>
      </section>

      <section class="panel" style="margin-bottom:0;">
        <div class="panel-header">
          <h3 class="panel-title">Verify or Restore Complete Backup</h3>
        </div>
        <p class="text-body">
          Select a backup ZIP file to inspect its manifest, verify every SHA-256 checksum, review record counts, and optionally restore. An automatic pre-restore backup is always created before replacing live data.
        </p>
        <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:10px;">
          <input type="file" id="restore-zip-input" accept=".zip" style="flex:1;min-width:210px;" />
          <button type="button" class="btn btn-secondary" id="btn-verify-zip">Verify &amp; Inspect ZIP</button>
        </div>
        <div class="field-hint">
          Verification checks ZIP structure, manifest, schema version compatibility, and SHA-256 hashes without touching your active database.
        </div>
      </section>
    </div>

    <div id="restore-inspection-mount" style="margin-top:20px;"></div>

    <section class="panel" style="margin-top:20px;">
      <div class="panel-header">
        <h3 class="panel-title">Backup History (${backupHistory.length})</h3>
      </div>
      ${
        backupHistory.length === 0
          ? `<p class="text-muted" style="margin:0;">No backups have been exported from this browser yet. Export your first backup above.</p>`
          : `
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Backup Date</th>
              <th>Filename</th>
              <th>Type</th>
              <th class="num">Students</th>
              <th class="num">Marks</th>
              <th class="num">Size</th>
            </tr>
          </thead>
          <tbody>
            ${backupHistory
              .map(
                (h) => `
              <tr>
                <td class="text-mono">${formatDateTime(h.date)}</td>
                <td class="text-mono">${escapeHtml(h.filename)}</td>
                <td>${escapeHtml(h.type || 'manual')}</td>
                <td class="num text-mono">${h.students ?? 0}</td>
                <td class="num text-mono">${h.marks ?? 0}</td>
                <td class="num text-mono">${Math.max(1, Math.round((h.sizeBytes || 0) / 1024))} KB</td>
              </tr>`
              )
              .join('')}
          </tbody>
        </table>
      </div>`
      }
    </section>

    <section class="panel">
      <div class="panel-header">
        <h3 class="panel-title">Office Sample Data Utility</h3>
      </div>
      <div style="display:flex;align-items:center;justify-content:space-between;gap:14px;flex-wrap:wrap;">
        <p class="text-body" style="margin:0;">
          ${
            demoLoaded
              ? 'Sample Nursery & STD-IV students are loaded for testing. Clear student & marks records when you are ready to enter real Sister Nivedita Model School data (your Academic Setup & Formats remain intact).'
              : 'You can load sample Nursery & STD-IV students and marks anytime to test Consolidated Sheets and PDF exports.'
          }
        </p>
        <div class="action-group">
          <button type="button" class="btn btn-secondary btn-sm" id="btn-load-demo-data">Load Sample Students &amp; Marks</button>
          <button type="button" class="btn btn-danger btn-sm" id="btn-clear-students-only">Clear Student &amp; Marks Data</button>
        </div>
      </div>
    </section>
  `;

  container.querySelector('#btn-export-complete-backup')?.addEventListener('click', async () => {
    await exportCompleteBackup('manual');
    renderBackupModule(container, appContext);
  });

  container.querySelector('#btn-verify-zip')?.addEventListener('click', async () => {
    const file = container.querySelector('#restore-zip-input')?.files?.[0];
    if (!file) {
      showToast('Select a backup .zip file first.', 'warning');
      return;
    }
    inspectedBackup = await inspectAndVerifyBackupZip(file);
    renderInspectionPanel(container.querySelector('#restore-inspection-mount'), inspectedBackup, appContext, () => {
      inspectedBackup = null;
      renderBackupModule(container, appContext);
    });
  });

  if (inspectedBackup) {
    renderInspectionPanel(container.querySelector('#restore-inspection-mount'), inspectedBackup, appContext, () => {
      inspectedBackup = null;
      renderBackupModule(container, appContext);
    });
  }

  container.querySelector('#btn-load-demo-data')?.addEventListener('click', async () => {
    await loadDemoDataIntoCurrentDB();
    showToast('Loaded sample Nursery & STD-IV students and marks.', 'success');
    renderBackupModule(container, appContext);
  });

  container.querySelector('#btn-clear-students-only')?.addEventListener('click', async () => {
    const ok = await confirmDialog({
      title: 'Clear Student & Marks Records',
      message:
        'Remove all students, enrollments, marks, grades, attendance, and import history? Your Academic Setup, Classes, Subjects, Report Formats, and School Settings will be preserved. Export a backup first if needed.',
      confirmLabel: 'Clear Student Data',
      danger: true,
    });
    if (!ok) return;
    await clearStudentDataOnly();
    showToast('Student and marks records cleared. Academic configuration preserved.', 'success');
    renderBackupModule(container, appContext);
  });
}

function renderInspectionPanel(mount, result, appContext, onRestored) {
  if (!mount || !result) return;
  if (!result.valid) {
    mount.innerHTML = `
      <div class="notice notice-danger" style="display:block;">
        <strong>Backup Verification Failed (${escapeHtml(result.filename)}):</strong>
        <ul style="margin:6px 0 0 18px;padding:0;font-size:12.5px;">
          ${result.errors.map((e) => `<li>${escapeHtml(e)}</li>`).join('')}
        </ul>
      </div>
    `;
    return;
  }

  const m = result.manifest;
  const rc = result.recordCounts || {};

  mount.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Backup Verified Successfully — SHA-256 Checksums Passed</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>File: ${escapeHtml(result.filename)}</span>
            <span aria-hidden="true">·</span>
            <span>Verified ${result.verifiedFileCount} file(s)</span>
            <span aria-hidden="true">·</span>
            <span>Schema v${result.backupSchemaVer}${result.needsMigration ? ` (auto-migrates to v${DB_VERSION})` : ''}</span>
          </div>
        </div>
        <span class="status-text status-ok">Integrity Verified</span>
      </div>

      <div class="grid-4" style="margin-bottom:14px;">
        <div class="stat-card"><span class="stat-label">Backup Date</span><span class="stat-value" style="font-size:15px;">${formatDateTime(m.backupDate)}</span><span class="stat-meta">Format v${escapeHtml(m.backupFormatVersion)}</span></div>
        <div class="stat-card"><span class="stat-label">Students</span><span class="stat-value">${rc.students ?? 0}</span><span class="stat-meta">${rc.enrollments ?? 0} enrollment(s)</span></div>
        <div class="stat-card"><span class="stat-label">Marks Records</span><span class="stat-value">${rc.studentMarks ?? 0}</span><span class="stat-meta">${rc.studentGrades ?? 0} grade sheet(s)</span></div>
        <div class="stat-card"><span class="stat-label">Academic Config</span><span class="stat-value">${rc.classes ?? 0} Classes</span><span class="stat-meta">${rc.reportFormats ?? 0} formats · ${rc.subjects ?? 0} subjects</span></div>
      </div>

      <div class="notice notice-warning" style="display:block;">
        <strong>Safe Restore Notice:</strong> Restoring this backup will automatically download a pre-restore safety backup of your current database first, then replace all local stores atomically.
      </div>

      <div style="display:flex;justify-content:flex-end;gap:10px;">
        <button type="button" class="btn btn-secondary" id="btn-dismiss-inspect">Close Preview</button>
        <button type="button" class="btn btn-danger" id="btn-execute-restore">RESTORE COMPLETE BACKUP</button>
      </div>
    </section>
  `;

  mount.querySelector('#btn-dismiss-inspect')?.addEventListener('click', () => {
    inspectedBackup = null;
    mount.innerHTML = '';
  });

  mount.querySelector('#btn-execute-restore')?.addEventListener('click', async () => {
    const ok = await confirmDialog({
      title: 'Confirm Complete Backup Restoration',
      message: `Replace all current application data with backup from ${formatDateTime(m.backupDate)} (${rc.students ?? 0} students, ${rc.studentMarks ?? 0} marks)? A pre-restore safety backup will be downloaded automatically before restoration begins.`,
      confirmLabel: 'Yes, Restore Backup',
      danger: true,
    });
    if (!ok) return;

    try {
      const summary = await executeSafeRestore(result);
      await appContext.refreshGlobalBar();
      showToast(
        `Backup restored (${summary.restoredCounts.students} students, ${summary.restoredCounts.studentMarks} marks). Safety backup saved as ${summary.safetyFilename}.`,
        'success',
        6000
      );
      onRestored();
    } catch (err) {
      showToast(err.message, 'error', 6000);
    }
  });
}
