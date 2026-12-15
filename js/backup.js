// Complete ZIP Backup Export with SHA-256 Checksum Integrity Verification
import JSZip from 'jszip';
import { exportAllStores, getMetadata, setMetadata } from './database.js';
import { DB_VERSION } from './db_migrations.js';
import {
  dataUrlToUint8Array,
  downloadBlob,
  sanitizeFilename,
  sha256Hex,
  showToast,
} from './utilities.js';

export const BACKUP_FORMAT_VERSION = '1.0';
export const APP_NAME = 'Sister Nivedita Model School — Student Report Card Generator';
export const APP_VERSION = '1.0.0';

/**
 * Generates the complete portable backup ZIP Blob matching the exact directory layout:
 *  - manifest.json
 *  - database/all_data.json
 *  - students/student_photos/<studentId>.<ext>
 *  - assets/school_logo.<ext>
 *  - assets/signatures/<role>.<ext>
 *  - metadata/schema_version.json
 *  - metadata/checksum.json (SHA-256 of every included file)
 */
export async function createCompleteBackupPackage(label = 'manual') {
  const snapshot = await exportAllStores();
  const zip = new JSZip();
  const checksums = {};
  const assetRefs = {
    studentPhotos: {},
    schoolLogo: null,
    classTeacherSignature: null,
    principalSignature: null,
  };

  // Clone snapshot so we can extract binary images into structured ZIP paths cleanly
  const cleanSnapshot = JSON.parse(JSON.stringify(snapshot));

  // 1. Extract student photographs into students/student_photos/
  for (const st of cleanSnapshot.students || []) {
    if (st.photoDataUrl) {
      const { bytes, ext, mime } = dataUrlToUint8Array(st.photoDataUrl);
      const relPath = `students/student_photos/${sanitizeFilename(st.studentId)}.${ext}`;
      zip.file(relPath, bytes);
      checksums[relPath] = await sha256Hex(bytes);
      assetRefs.studentPhotos[st.studentId] = { path: relPath, mime };
      st.photoDataUrl = ''; // Stored in students/student_photos/
    }
  }

  // 2. Extract school logo & signatures into assets/
  const schoolCfg = (cleanSnapshot.schoolSettings || [])[0];
  if (schoolCfg) {
    if (schoolCfg.logoDataUrl) {
      const { bytes, ext, mime } = dataUrlToUint8Array(schoolCfg.logoDataUrl);
      const relPath = `assets/school_logo.${ext}`;
      zip.file(relPath, bytes);
      checksums[relPath] = await sha256Hex(bytes);
      assetRefs.schoolLogo = { path: relPath, mime };
      schoolCfg.logoDataUrl = '';
    }
    if (schoolCfg.classTeacherSignatureDataUrl) {
      const { bytes, ext, mime } = dataUrlToUint8Array(schoolCfg.classTeacherSignatureDataUrl);
      const relPath = `assets/signatures/class_teacher.${ext}`;
      zip.file(relPath, bytes);
      checksums[relPath] = await sha256Hex(bytes);
      assetRefs.classTeacherSignature = { path: relPath, mime };
      schoolCfg.classTeacherSignatureDataUrl = '';
    }
    if (schoolCfg.principalSignatureDataUrl) {
      const { bytes, ext, mime } = dataUrlToUint8Array(schoolCfg.principalSignatureDataUrl);
      const relPath = `assets/signatures/principal.${ext}`;
      zip.file(relPath, bytes);
      checksums[relPath] = await sha256Hex(bytes);
      assetRefs.principalSignature = { path: relPath, mime };
      schoolCfg.principalSignatureDataUrl = '';
    }
  }

  // 3. database/all_data.json
  const allDataPayload = {
    schemaVersion: DB_VERSION,
    exportedAt: new Date().toISOString(),
    assetRefs,
    stores: cleanSnapshot,
  };
  const allDataJson = JSON.stringify(allDataPayload, null, 2);
  zip.file('database/all_data.json', allDataJson);
  checksums['database/all_data.json'] = await sha256Hex(allDataJson);

  // 4. metadata/schema_version.json
  const schemaMetaJson = JSON.stringify(
    {
      schemaVersion: DB_VERSION,
      backupFormatVersion: BACKUP_FORMAT_VERSION,
      appVersion: APP_VERSION,
      createdAt: allDataPayload.exportedAt,
    },
    null,
    2
  );
  zip.file('metadata/schema_version.json', schemaMetaJson);
  checksums['metadata/schema_version.json'] = await sha256Hex(schemaMetaJson);

  // 5. Compute record counts
  const recordCounts = {};
  for (const [storeName, arr] of Object.entries(cleanSnapshot)) {
    recordCounts[storeName] = Array.isArray(arr) ? arr.length : 0;
  }

  // 6. manifest.json
  const manifest = {
    applicationName: APP_NAME,
    applicationVersion: APP_VERSION,
    backupFormatVersion: BACKUP_FORMAT_VERSION,
    databaseSchemaVersion: DB_VERSION,
    backupDate: allDataPayload.exportedAt,
    backupType: label,
    recordCounts,
    files: Object.keys(checksums).sort(),
  };
  const manifestJson = JSON.stringify(manifest, null, 2);
  zip.file('manifest.json', manifestJson);
  checksums['manifest.json'] = await sha256Hex(manifestJson);

  // 7. metadata/checksum.json (SHA-256 verification registry)
  const checksumJson = JSON.stringify(
    {
      algorithm: 'SHA-256',
      generatedAt: allDataPayload.exportedAt,
      files: checksums,
    },
    null,
    2
  );
  zip.file('metadata/checksum.json', checksumJson);

  const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
  const stamp = new Date().toISOString().replace(/[:T]/g, '-').slice(0, 16);
  const filename =
    label === 'pre-restore'
      ? `snms-pre-restore-safety-backup-${stamp}.zip`
      : `school-report-card-backup-${stamp}.zip`;

  return { blob, filename, manifest, recordCounts };
}

export async function exportCompleteBackup(label = 'manual') {
  try {
    const pkg = await createCompleteBackupPackage(label);
    downloadBlob(pkg.blob, pkg.filename);

    const now = pkg.manifest.backupDate;
    await setMetadata('lastBackupDate', now);
    const history = (await getMetadata('backupHistory', [])) || [];
    history.unshift({
      date: now,
      filename: pkg.filename,
      type: label,
      students: pkg.recordCounts.students || 0,
      marks: pkg.recordCounts.studentMarks || 0,
      sizeBytes: pkg.blob.size,
    });
    await setMetadata('backupHistory', history.slice(0, 30));

    showToast(`Complete backup exported: ${pkg.filename}`, 'success');
    return pkg;
  } catch (err) {
    showToast(`Backup export failed: ${err.message}`, 'error', 5000);
    throw err;
  }
}
