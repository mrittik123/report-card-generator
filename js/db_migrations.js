// IndexedDB schema versioning and migration engine

export const DB_NAME = 'SNMS_ReportCardDB';
export const DB_VERSION = 2;

export const STORE_SCHEMAS = {
  students: {
    keyPath: 'studentId',
    indexes: [
      { name: 'admissionNo', keyPath: 'admissionNo', unique: true },
      { name: 'status', keyPath: 'status', unique: false },
    ],
  },
  enrollments: {
    keyPath: 'id',
    indexes: [
      { name: 'studentId', keyPath: 'studentId', unique: false },
      { name: 'sessionId', keyPath: 'sessionId', unique: false },
      { name: 'sessionClassSection', keyPath: ['sessionId', 'classId', 'sectionId'], unique: false },
    ],
  },
  academicSessions: {
    keyPath: 'id',
    indexes: [{ name: 'name', keyPath: 'name', unique: true }],
  },
  classes: {
    keyPath: 'id',
    indexes: [{ name: 'order', keyPath: 'order', unique: false }],
  },
  sections: {
    keyPath: 'id',
    indexes: [{ name: 'classId', keyPath: 'classId', unique: false }],
  },
  subjects: {
    keyPath: 'id',
    indexes: [{ name: 'order', keyPath: 'order', unique: false }],
  },
  classSubjects: {
    keyPath: 'id',
    indexes: [{ name: 'classId', keyPath: 'classId', unique: false }],
  },
  examinations: {
    keyPath: 'id',
    indexes: [{ name: 'order', keyPath: 'order', unique: false }],
  },
  components: {
    keyPath: 'id',
    indexes: [{ name: 'order', keyPath: 'order', unique: false }],
  },
  subjectComponents: {
    keyPath: 'id',
    indexes: [
      { name: 'classId', keyPath: 'classId', unique: false },
      { name: 'classExam', keyPath: ['classId', 'examId'], unique: false },
      { name: 'classExamSubject', keyPath: ['classId', 'examId', 'subjectId'], unique: false },
    ],
  },
  reportFormats: {
    keyPath: 'id',
    indexes: [{ name: 'order', keyPath: 'order', unique: false }],
  },
  reportFields: {
    keyPath: 'id',
    indexes: [{ name: 'group', keyPath: 'group', unique: false }],
  },
  gradingScales: {
    keyPath: 'id',
    indexes: [],
  },
  studentMarks: {
    keyPath: 'id',
    indexes: [
      { name: 'sessionId', keyPath: 'sessionId', unique: false },
      { name: 'studentSession', keyPath: ['studentId', 'sessionId'], unique: false },
      { name: 'sessionClassExam', keyPath: ['sessionId', 'classId', 'examId'], unique: false },
    ],
  },
  studentGrades: {
    keyPath: 'id',
    indexes: [
      { name: 'sessionId', keyPath: 'sessionId', unique: false },
      { name: 'studentId', keyPath: 'studentId', unique: false },
    ],
  },
  studentAttendance: {
    keyPath: 'id',
    indexes: [
      { name: 'sessionId', keyPath: 'sessionId', unique: false },
      { name: 'studentId', keyPath: 'studentId', unique: false },
    ],
  },
  schoolSettings: {
    keyPath: 'id',
    indexes: [],
  },
  importHistory: {
    keyPath: 'id',
    indexes: [{ name: 'importedAt', keyPath: 'importedAt', unique: false }],
  },
  applicationMetadata: {
    keyPath: 'key',
    indexes: [],
  },
};

export const ALL_STORE_NAMES = Object.keys(STORE_SCHEMAS);

/**
 * Applies IndexedDB schema upgrades inside onupgradeneeded.
 */
export function runSchemaUpgrades(db, oldVersion, newVersion, transaction) {
  for (const [storeName, schema] of Object.entries(STORE_SCHEMAS)) {
    let store;
    if (!db.objectStoreNames.contains(storeName)) {
      store = db.createObjectStore(storeName, { keyPath: schema.keyPath });
    } else {
      store = transaction.objectStore(storeName);
    }
    for (const idx of schema.indexes || []) {
      if (!store.indexNames.contains(idx.name)) {
        store.createIndex(idx.name, idx.keyPath, { unique: !!idx.unique });
      }
    }
  }
  // Future version-specific migrations can be chained here:
  // if (oldVersion < 2) { ... }
  void oldVersion;
  void newVersion;
}

/**
 * Migrates backup JSON payloads from older compatible schema versions to current DB_VERSION.
 */
export function migrateBackupPayload(data, fromSchemaVersion) {
  const migrated = { ...data };
  // Ensure every current object store exists as an array
  for (const storeName of ALL_STORE_NAMES) {
    if (!Array.isArray(migrated[storeName])) {
      migrated[storeName] = [];
    }
  }
  // v1 -> v2 compatibility: if students held direct classId/sectionId/sessionId without enrollments, create enrollment records
  if (fromSchemaVersion < 2 && migrated.enrollments.length === 0 && migrated.students.length > 0) {
    migrated.enrollments = migrated.students
      .filter((s) => s.sessionId && s.classId)
      .map((s) => ({
        id: `${s.sessionId}__${s.studentId}`,
        studentId: s.studentId,
        sessionId: s.sessionId,
        classId: s.classId,
        sectionId: s.sectionId || '',
        rollNumber: s.rollNumber || '',
        status: s.status || 'Active',
        createdAt: s.createdAt || new Date().toISOString(),
      }));
  }
  return migrated;
}
