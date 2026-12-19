// Dedicated IndexedDB Database Layer (no UI logic)
import initialConfig from "../data/initial_configuration.json";
import {
  ALL_STORE_NAMES,
  DB_NAME,
  DB_VERSION,
  runSchemaUpgrades,
} from "./db_migrations.js";

let dbPromise = null;

export function openDB() {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve, reject) => {
    if (!("indexedDB" in window)) {
      reject(new Error("IndexedDB is not supported in this browser."));
      return;
    }
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = (event) => {
      const db = event.target.result;
      runSchemaUpgrades(
        db,
        event.oldVersion,
        event.newVersion,
        event.target.transaction,
      );
    };
    request.onsuccess = (event) => {
      const db = event.target.result;
      db.onversionchange = () => {
        db.close();
        dbPromise = null;
      };
      resolve(db);
    };
    request.onerror = (event) => {
      dbPromise = null;
      reject(
        event.target.error ||
          new Error("Failed to open local IndexedDB database."),
      );
    };
  });
  return dbPromise;
}

export async function getAll(storeName) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, "readonly");
    const req = tx.objectStore(storeName).getAll();
    req.onsuccess = () => resolve(req.result || []);
    req.onerror = () => reject(req.error);
  });
}

export async function getByKey(storeName, key) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, "readonly");
    const req = tx.objectStore(storeName).get(key);
    req.onsuccess = () => resolve(req.result ?? null);
    req.onerror = () => reject(req.error);
  });
}

export async function getAllByIndex(storeName, indexName, queryValue) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, "readonly");
    const idx = tx.objectStore(storeName).index(indexName);
    const req = idx.getAll(queryValue);
    req.onsuccess = () => resolve(req.result || []);
    req.onerror = () => reject(req.error);
  });
}

export async function put(storeName, value) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, "readwrite");
    tx.objectStore(storeName).put(value);
    tx.oncomplete = () => resolve(value);
    tx.onerror = () => reject(tx.error);
  });
}

export async function putMany(storeName, values) {
  if (!values || values.length === 0) return [];
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, "readwrite");
    const store = tx.objectStore(storeName);
    for (const item of values) {
      store.put(item);
    }
    tx.oncomplete = () => resolve(values);
    tx.onerror = () => reject(tx.error);
  });
}

export async function deleteByKey(storeName, key) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, "readwrite");
    tx.objectStore(storeName).delete(key);
    tx.oncomplete = () => resolve(true);
    tx.onerror = () => reject(tx.error);
  });
}

export async function deleteMany(storeName, keys) {
  if (!keys || keys.length === 0) return;
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, "readwrite");
    const store = tx.objectStore(storeName);
    for (const key of keys) {
      store.delete(key);
    }
    tx.oncomplete = () => resolve(true);
    tx.onerror = () => reject(tx.error);
  });
}

/**
 * Permanently deletes a student and all associated records (enrollments, marks,
 * co-scholastic grades, and attendance) across all sessions and exams in a single
 * atomic IndexedDB transaction.
 */
export async function deleteStudentCascade(studentId) {
  if (!studentId) return { deleted: false };
  const [enrollments, marks, grades, attendance] = await Promise.all([
    getAll("enrollments"),
    getAll("studentMarks"),
    getAll("studentGrades"),
    getAll("studentAttendance"),
  ]);
  const enrollmentKeys = enrollments
    .filter((e) => e.studentId === studentId)
    .map((e) => e.id);
  const markKeys = marks
    .filter((m) => m.studentId === studentId)
    .map((m) => m.id);
  const gradeKeys = grades
    .filter((g) => g.studentId === studentId)
    .map((g) => g.id);
  const attKeys = attendance
    .filter((a) => a.studentId === studentId)
    .map((a) => a.id);

  await runTransaction(
    [
      "students",
      "enrollments",
      "studentMarks",
      "studentGrades",
      "studentAttendance",
    ],
    "readwrite",
    (tx) => {
      tx.objectStore("students").delete(studentId);
      const enrStore = tx.objectStore("enrollments");
      enrollmentKeys.forEach((k) => enrStore.delete(k));
      const markStore = tx.objectStore("studentMarks");
      markKeys.forEach((k) => markStore.delete(k));
      const gradeStore = tx.objectStore("studentGrades");
      gradeKeys.forEach((k) => gradeStore.delete(k));
      const attStore = tx.objectStore("studentAttendance");
      attKeys.forEach((k) => attStore.delete(k));
    }
  );
  return {
    deleted: true,
    counts: {
      enrollments: enrollmentKeys.length,
      marks: markKeys.length,
      grades: gradeKeys.length,
      attendance: attKeys.length,
    },
  };
}

/**
 * Runs a multi-store atomic transaction.
 */
export async function runTransaction(storeNames, mode, callback) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeNames, mode);
    let result;
    try {
      result = callback(tx);
    } catch (err) {
      try {
        tx.abort();
      } catch (_) {
        // ignore abort error
      }
      reject(err);
      return;
    }
    tx.oncomplete = () => resolve(result);
    tx.onerror = () =>
      reject(tx.error || new Error("Database transaction failed"));
    tx.onabort = () =>
      reject(tx.error || new Error("Database transaction aborted"));
  });
}

export async function exportAllStores() {
  const snapshot = {};
  for (const storeName of ALL_STORE_NAMES) {
    snapshot[storeName] = await getAll(storeName);
  }
  return snapshot;
}

/**
 * Atomically replaces every store in a single readwrite IndexedDB transaction.
 * If any write fails, the entire transaction rolls back cleanly and preserves previous data.
 */
export async function replaceAllStoresAtomic(allData) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(ALL_STORE_NAMES, "readwrite");
    try {
      for (const storeName of ALL_STORE_NAMES) {
        const store = tx.objectStore(storeName);
        store.clear();
        const records = Array.isArray(allData[storeName])
          ? allData[storeName]
          : [];
        for (const rec of records) {
          store.put(rec);
        }
      }
    } catch (err) {
      try {
        tx.abort();
      } catch (_) {
        // ignore
      }
      reject(err);
      return;
    }
    tx.oncomplete = () => resolve(true);
    tx.onerror = () =>
      reject(tx.error || new Error("Atomic restore transaction failed"));
    tx.onabort = () =>
      reject(tx.error || new Error("Atomic restore transaction aborted"));
  });
}

export async function getMetadata(key, fallback = null) {
  const row = await getByKey("applicationMetadata", key);
  return row ? row.value : fallback;
}

export async function setMetadata(key, value) {
  return put("applicationMetadata", {
    key,
    value,
    updatedAt: new Date().toISOString(),
  });
}

export async function logError(context, error) {
  try {
    const existing = (await getMetadata("errorLog", [])) || [];
    existing.unshift({
      at: new Date().toISOString(),
      context,
      message: error instanceof Error ? error.message : String(error),
    });
    await setMetadata("errorLog", existing.slice(0, 50));
  } catch (_) {
    // never cascade errors from logger
  }
}

/**
 * Builds the initial classSubjects and subjectComponents records from initial_configuration.json
 */
export function buildInitialAcademicRecords() {
  const classSubjects = [];
  const subjectComponents = [];

  for (const cls of initialConfig.classes) {
    const subjIds = initialConfig.classSubjectMap[cls.id] || [];
    subjIds.forEach((subjectId, idx) => {
      classSubjects.push({
        id: `${cls.id}__${subjectId}`,
        classId: cls.id,
        subjectId,
        order: idx + 1,
        active: true,
      });

      const compTemplate =
        cls.id === "cls_nursery"
          ? initialConfig.nurseryComponentTemplate
          : initialConfig.standardComponentTemplate;

      for (const exam of initialConfig.examinations) {
        for (const comp of compTemplate) {
          subjectComponents.push({
            id: `${cls.id}__${exam.id}__${subjectId}__${comp.componentId}`,
            classId: cls.id,
            examId: exam.id,
            subjectId,
            componentId: comp.componentId,
            maxMarks: comp.maxMarks,
            order: comp.order,
            active: true,
          });
        }
      }
    });
  }

  return { classSubjects, subjectComponents };
}

/**
 * Builds representative sample students, enrollments, marks, co-scholastic grades, and attendance
 * so Sister Nivedita Model School office staff can immediately explore all formats (Format 1 Nursery + Format 4 STD-IV).
 */

export function get_Current_Session_Id() {
  if (
    !initialConfig.academicSessions ||
    initialConfig.academicSessions.length === 0
  ) {
    return null;
  }
  var activeSession = initialConfig.academicSessions.find((s) => s.isActive);
  if (activeSession === undefined || activeSession === null) {
    return initialConfig.academicSessions[0].id;
  }
  return activeSession.id;
}

export function get_Current_Exam_Ids() {
  if (!initialConfig.examinations || initialConfig.examinations.length === 0) {
    return ["exam_term1", "exam_term2"];
  }
  const activeExams = initialConfig.examinations.filter((e) => e.isActive);
  if (activeExams.length === 0) {
    return initialConfig.examinations.map((e) => e.id);
  }
  return activeExams.map((e) => e.id);
}

export function buildDemoStudentRecords() {
  const sessionId = get_Current_Session_Id() || "sess_2026_2027";
  const examIds = get_Current_Exam_Ids();
  const term1Id = examIds[0] || "exam_term1";
  const term2Id = examIds[1] || term1Id;

  const now = new Date().toISOString();

  const students = [
    {
      studentId: "SNMS-2026-001",
      name: "Aarav Chatterjee",
      fatherName: "Subhajit Chatterjee",
      motherName: "Moumita Chatterjee",
      dob: "2022-05-14",
      gender: "Male",
      photoDataUrl: "",
      status: "Active",
      createdAt: now,
    },
    {
      studentId: "SNMS-2026-002",
      name: "Diya Mukherjee",
      fatherName: "Debashis Mukherjee",
      motherName: "Sanchita Mukherjee",
      dob: "2022-08-22",
      gender: "Female",
      photoDataUrl: "",
      status: "Active",
      createdAt: now,
    },
    {
      studentId: "SNMS-2026-003",
      name: "Rohan Sen",
      fatherName: "Anirban Sen",
      motherName: "Piyali Sen",
      dob: "2022-02-11",
      gender: "Male",
      photoDataUrl: "",
      status: "Active",
      createdAt: now,
    },
    {
      studentId: "SNMS-2026-101",
      name: "Ananya Ghosh",
      fatherName: "Tapas Ghosh",
      motherName: "Rina Ghosh",
      dob: "2016-07-09",
      gender: "Female",
      photoDataUrl: "",
      status: "Active",
      createdAt: now,
    },
    {
      studentId: "SNMS-2026-102",
      name: "Soumya Banerjee",
      fatherName: "Arindam Banerjee",
      motherName: "Sukla Banerjee",
      dob: "2016-11-18",
      gender: "Male",
      photoDataUrl: "",
      status: "Active",
      createdAt: now,
    },
    {
      studentId: "SNMS-2026-103",
      name: "Rituja Das",
      fatherName: "Pradip Das",
      motherName: "Soma Das",
      dob: "2016-04-27",
      gender: "Female",
      photoDataUrl: "",
      status: "Active",
      createdAt: now,
    },
  ];

  const enrollments = [
    {
      id: `${sessionId}__SNMS-2026-001`,
      studentId: "SNMS-2026-001",
      sessionId,
      classId: "cls_nursery",
      sectionId: "sec_nursery_a",
      rollNumber: "1",
      status: "Active",
      createdAt: now,
    },
    {
      id: `${sessionId}__SNMS-2026-002`,
      studentId: "SNMS-2026-002",
      sessionId,
      classId: "cls_nursery",
      sectionId: "sec_nursery_a",
      rollNumber: "2",
      status: "Active",
      createdAt: now,
    },
    {
      id: `${sessionId}__SNMS-2026-003`,
      studentId: "SNMS-2026-003",
      sessionId,
      classId: "cls_nursery",
      sectionId: "sec_nursery_a",
      rollNumber: "3",
      status: "Active",
      createdAt: now,
    },
    {
      id: `${sessionId}__SNMS-2026-101`,
      studentId: "SNMS-2026-101",
      sessionId,
      classId: "cls_std4",
      sectionId: "sec_std4_a",
      rollNumber: "1",
      status: "Active",
      createdAt: now,
    },
    {
      id: `${sessionId}__SNMS-2026-102`,
      studentId: "SNMS-2026-102",
      sessionId,
      classId: "cls_std4",
      sectionId: "sec_std4_a",
      rollNumber: "2",
      status: "Active",
      createdAt: now,
    },
    {
      id: `${sessionId}__SNMS-2026-103`,
      studentId: "SNMS-2026-103",
      sessionId,
      classId: "cls_std4",
      sectionId: "sec_std4_a",
      rollNumber: "3",
      status: "Active",
      createdAt: now,
    },
  ];

  const studentMarks = [];
  const addMark = (
    studentId,
    classId,
    subjectId,
    componentId,
    marks,
    status = "entered",
  ) => {
    examIds.forEach((examId) => {
      studentMarks.push({
        id: `${sessionId}__${examId}__${studentId}__${subjectId}__${componentId}`,
        sessionId,
        classId,
        examId,
        studentId,
        subjectId,
        componentId,
        status,
        marks: status === "entered" ? marks : null,
        updatedAt: now,
      });
    });
  };

  // Nursery marks (Pre. Test 10, Note Book 10, Project 10, SEA 10, Half Yearly 60 = 100)
  const nurseryScores = {
    "SNMS-2026-001": {
      sub_bengali: [9, 9, 8, 9, 53],
      sub_english: [10, 9, 9, 9, 55],
      sub_math: [9, 10, 9, 10, 56],
    },
    "SNMS-2026-002": {
      sub_bengali: [10, 10, 9, 10, 57],
      sub_english: [9, 10, 10, 9, 54],
      sub_math: [8, 9, 9, 9, 51],
    },
    "SNMS-2026-003": {
      sub_bengali: [8, 8, 7, 8, 45],
      sub_english: [8, 9, 8, 8, 48],
      sub_math: [9, 8, 8, 9, 50],
    },
  };
  const nurComps = [
    "comp_pretest",
    "comp_notebook",
    "comp_project",
    "comp_sea",
    "comp_written",
  ];
  for (const [sid, subjs] of Object.entries(nurseryScores)) {
    for (const [subId, arr] of Object.entries(subjs)) {
      nurComps.forEach((cid, i) =>
        addMark(sid, "cls_nursery", subId, cid, arr[i]),
      );
    }
  }

  // STD-IV marks (Pre. Test 10, Note Book 5, Project 5, Written 80 = 100; 8 subjects = 800 total)
  const std4Scores = {
    "SNMS-2026-101": {
      sub_bengali: [9, 5, 5, 70],
      sub_english: [9, 5, 4, 68],
      sub_eng_lang: [8, 5, 5, 65],
      sub_math: [10, 5, 5, 74],
      sub_evs: [9, 5, 4, 67],
      sub_sst: [8, 4, 5, 64],
      sub_gk: [9, 5, 5, 69],
      sub_hindi: [8, 4, 4, 61],
    },
    "SNMS-2026-102": {
      sub_bengali: [8, 4, 4, 62],
      sub_english: [9, 5, 4, 66],
      sub_eng_lang: [8, 4, 5, 60],
      sub_math: [9, 5, 5, 71],
      sub_evs: [8, 4, 4, 63],
      sub_sst: [8, 4, 4, 59],
      sub_gk: [9, 5, 4, 65],
      sub_hindi: [7, 4, 4, 56],
    },
    "SNMS-2026-103": {
      sub_bengali: [10, 5, 5, 75],
      sub_english: [10, 5, 5, 73],
      sub_eng_lang: [9, 5, 5, 71],
      sub_math: [10, 5, 5, 77],
      sub_evs: [9, 5, 5, 72],
      sub_sst: [9, 5, 4, 70],
      sub_gk: [10, 5, 5, 74],
      sub_hindi: [9, 5, 4, 68],
    },
  };
  const stdComps = [
    "comp_pretest",
    "comp_notebook",
    "comp_project",
    "comp_written",
  ];
  for (const [sid, subjs] of Object.entries(std4Scores)) {
    for (const [subId, arr] of Object.entries(subjs)) {
      stdComps.forEach((cid, i) =>
        addMark(sid, "cls_std4", subId, cid, arr[i]),
      );
    }
  }

  const demoProfiles = [
    {
      studentId: "SNMS-2026-001",
      t1Grades: { rf_coschol_work: "A", rf_coschol_art: "A", rf_coschol_health: "A", rf_coschol_life: "B", rf_disc_reg: "A", rf_disc_sinc: "A", rf_disc_behav: "A", rf_disc_rules: "A" },
      t2Grades: { rf_coschol_work: "A", rf_coschol_art: "A", rf_coschol_health: "A", rf_coschol_life: "A", rf_disc_reg: "A", rf_disc_sinc: "A", rf_disc_behav: "A", rf_disc_rules: "A" },
      t1Remarks: "Curious and energetic in group activities.",
      t2Remarks: "Cheerful, attentive learner who participates enthusiastically in class activities.",
      t1Att: [98, 88],
      t2Att: [100, 90],
    },
    {
      studentId: "SNMS-2026-002",
      t1Grades: { rf_coschol_work: "A", rf_coschol_art: "A", rf_coschol_health: "A", rf_coschol_life: "A", rf_disc_reg: "A", rf_disc_sinc: "A", rf_disc_behav: "A", rf_disc_rules: "A" },
      t2Grades: { rf_coschol_work: "A", rf_coschol_art: "A", rf_coschol_health: "A", rf_coschol_life: "A", rf_disc_reg: "A", rf_disc_sinc: "A", rf_disc_behav: "A", rf_disc_rules: "A" },
      t1Remarks: "Very neat work and consistent focus.",
      t2Remarks: "Outstanding progress across all foundational subjects and creative activities.",
      t1Att: [98, 92],
      t2Att: [100, 94],
    },
    {
      studentId: "SNMS-2026-003",
      t1Grades: { rf_coschol_work: "B", rf_coschol_art: "A", rf_coschol_health: "A", rf_coschol_life: "B", rf_disc_reg: "B", rf_disc_sinc: "B", rf_disc_behav: "A", rf_disc_rules: "A" },
      t2Grades: { rf_coschol_work: "A", rf_coschol_art: "A", rf_coschol_health: "A", rf_coschol_life: "B", rf_disc_reg: "B", rf_disc_sinc: "A", rf_disc_behav: "A", rf_disc_rules: "A" },
      t1Remarks: "Developing good classroom habits.",
      t2Remarks: "Steady improvement shown throughout the year. Keep practicing reading daily.",
      t1Att: [98, 80],
      t2Att: [100, 85],
    },
    {
      studentId: "SNMS-2026-101",
      t1Grades: { rf_coschol_work: "A", rf_coschol_art: "A", rf_coschol_health: "B", rf_coschol_life: "A", rf_disc_reg: "A", rf_disc_sinc: "A", rf_disc_behav: "A", rf_disc_rules: "A" },
      t2Grades: { rf_coschol_work: "A", rf_coschol_art: "A", rf_coschol_health: "A", rf_coschol_life: "A", rf_disc_reg: "A", rf_disc_sinc: "A", rf_disc_behav: "A", rf_disc_rules: "A" },
      t1Remarks: "Strong participation in mathematics.",
      t2Remarks: "Very good academic performance with strong analytical skills in Mathematics.",
      t1Att: [98, 82],
      t2Att: [100, 86],
    },
    {
      studentId: "SNMS-2026-102",
      t1Grades: { rf_coschol_work: "B", rf_coschol_art: "B", rf_coschol_health: "A", rf_coschol_life: "B", rf_disc_reg: "A", rf_disc_sinc: "B", rf_disc_behav: "A", rf_disc_rules: "A" },
      t2Grades: { rf_coschol_work: "B", rf_coschol_art: "A", rf_coschol_health: "A", rf_coschol_life: "A", rf_disc_reg: "A", rf_disc_sinc: "B", rf_disc_behav: "A", rf_disc_rules: "A" },
      t1Remarks: "Polite and disciplined student.",
      t2Remarks: "Good effort and disciplined conduct. Regular revision will further boost scores.",
      t1Att: [98, 84],
      t2Att: [100, 88],
    },
    {
      studentId: "SNMS-2026-103",
      t1Grades: { rf_coschol_work: "A", rf_coschol_art: "A", rf_coschol_health: "A", rf_coschol_life: "A", rf_disc_reg: "A", rf_disc_sinc: "A", rf_disc_behav: "A", rf_disc_rules: "A" },
      t2Grades: { rf_coschol_work: "A", rf_coschol_art: "A", rf_coschol_health: "A", rf_coschol_life: "A", rf_disc_reg: "A", rf_disc_sinc: "A", rf_disc_behav: "A", rf_disc_rules: "A" },
      t1Remarks: "Consistently high quality classwork.",
      t2Remarks: "Excellent all-round performance. Consistent, sincere, and well-mannered student.",
      t1Att: [98, 95],
      t2Att: [100, 96],
    },
  ];

  const studentGrades = [];
  const studentAttendance = [];
  for (const p of demoProfiles) {
    studentGrades.push({
      id: `${sessionId}__${term1Id}__${p.studentId}`,
      sessionId,
      examId: term1Id,
      studentId: p.studentId,
      grades: p.t1Grades,
      remarks: p.t1Remarks,
    });
    studentAttendance.push({
      id: `${sessionId}__${term1Id}__${p.studentId}`,
      sessionId,
      examId: term1Id,
      studentId: p.studentId,
      totalWorkingDays: p.t1Att[0],
      attendDays: p.t1Att[1],
    });
    if (term2Id !== term1Id) {
      studentGrades.push({
        id: `${sessionId}__${term2Id}__${p.studentId}`,
        sessionId,
        examId: term2Id,
        studentId: p.studentId,
        grades: p.t2Grades,
        remarks: p.t2Remarks,
      });
      studentAttendance.push({
        id: `${sessionId}__${term2Id}__${p.studentId}`,
        sessionId,
        examId: term2Id,
        studentId: p.studentId,
        totalWorkingDays: p.t2Att[0],
        attendDays: p.t2Att[1],
      });
    }
  }

  return {
    students,
    enrollments,
    studentMarks,
    studentGrades,
    studentAttendance,
  };
}

/**
 * Seeds the database on first launch with Sister Nivedita Model School academic configuration
 * and sample records (only if database is brand new). Never overwrites existing user data.
 */
export async function seedInitialDataIfNeeded() {
  await openDB();
  const initialized = await getMetadata("initialized", false);
  if (initialized) {
    await upgradeExistingDataIfNeeded();
    return false;
  }

  const { classSubjects, subjectComponents } = buildInitialAcademicRecords();
  const demo = buildDemoStudentRecords();

  const payload = {
    schoolSettings: [initialConfig.schoolSettings],
    academicSessions: initialConfig.academicSessions,
    classes: initialConfig.classes,
    sections: initialConfig.sections,
    subjects: initialConfig.subjects,
    classSubjects,
    examinations: initialConfig.examinations,
    components: initialConfig.components,
    subjectComponents,
    reportFormats: initialConfig.reportFormats,
    reportFields: initialConfig.reportFields,
    gradingScales: initialConfig.gradingScales,
    students: demo.students,
    enrollments: demo.enrollments,
    studentMarks: demo.studentMarks,
    studentGrades: demo.studentGrades,
    studentAttendance: demo.studentAttendance,
    importHistory: [],
    applicationMetadata: [
      { key: "initialized", value: true, updatedAt: new Date().toISOString() },
      {
        key: "appVersion",
        value: initialConfig.appVersion,
        updatedAt: new Date().toISOString(),
      },
      {
        key: "schemaVersion",
        value: DB_VERSION,
        updatedAt: new Date().toISOString(),
      },
      {
        key: "activeSessionId",
        value: "sess_2026_2027",
        updatedAt: new Date().toISOString(),
      },
      {
        key: "reportCardsGenerated",
        value: 0,
        updatedAt: new Date().toISOString(),
      },
      {
        key: "lastBackupDate",
        value: null,
        updatedAt: new Date().toISOString(),
      },
      { key: "backupHistory", value: [], updatedAt: new Date().toISOString() },
      {
        key: "demoDataLoaded",
        value: true,
        updatedAt: new Date().toISOString(),
      },
    ],
  };

  await replaceAllStoresAtomic(payload);
  return true;
}

/**
 * Idempotent in-place data upgrade for existing browsers moving from schema < 3 to v3:
 * - Removes deprecated admissionNo from students
 * - Converts session-level studentGrades & studentAttendance into exam-wise records
 * - Removes deprecated issueDate from studentGrades
 */
async function upgradeExistingDataIfNeeded() {
  const currentVer = Number(await getMetadata("schemaVersion", 1));
  if (currentVer >= DB_VERSION) return;

  const [students, exams, grades, attendance] = await Promise.all([
    getAll("students"),
    getAll("examinations"),
    getAll("studentGrades"),
    getAll("studentAttendance"),
  ]);

  const activeExamIds = exams.filter((e) => e.isActive !== false).map((e) => e.id);
  const fallbackExamIds = activeExamIds.length > 0 ? activeExamIds : ["exam_term1"];

  const cleanedStudents = students.map((s) => {
    const copy = { ...s };
    delete copy.admissionNo;
    return copy;
  });

  const nextGrades = [];
  for (const g of grades) {
    const clean = { ...g };
    delete clean.issueDate;
    if (clean.examId) {
      nextGrades.push(clean);
    } else {
      for (const exId of fallbackExamIds) {
        nextGrades.push({
          ...clean,
          id: `${clean.sessionId}__${exId}__${clean.studentId}`,
          examId: exId,
        });
      }
    }
  }

  const nextAtt = [];
  for (const a of attendance) {
    if (a.examId) {
      nextAtt.push(a);
    } else {
      const primaryExId = fallbackExamIds[0];
      nextAtt.push({
        ...a,
        id: `${a.sessionId}__${primaryExId}__${a.studentId}`,
        examId: primaryExId,
      });
    }
  }

  await runTransaction(
    ["students", "studentGrades", "studentAttendance", "applicationMetadata"],
    "readwrite",
    (tx) => {
      const stStore = tx.objectStore("students");
      stStore.clear();
      cleanedStudents.forEach((s) => stStore.put(s));

      const grStore = tx.objectStore("studentGrades");
      grStore.clear();
      nextGrades.forEach((g) => grStore.put(g));

      const atStore = tx.objectStore("studentAttendance");
      atStore.clear();
      nextAtt.forEach((a) => atStore.put(a));

      tx.objectStore("applicationMetadata").put({
        key: "schemaVersion",
        value: DB_VERSION,
        updatedAt: new Date().toISOString(),
      });
    },
  );
}

export async function clearStudentDataOnly() {
  await runTransaction(
    [
      "students",
      "enrollments",
      "studentMarks",
      "studentGrades",
      "studentAttendance",
      "importHistory",
      "applicationMetadata",
    ],
    "readwrite",
    (tx) => {
      tx.objectStore("students").clear();
      tx.objectStore("enrollments").clear();
      tx.objectStore("studentMarks").clear();
      tx.objectStore("studentGrades").clear();
      tx.objectStore("studentAttendance").clear();
      tx.objectStore("importHistory").clear();
      tx.objectStore("applicationMetadata").put({
        key: "demoDataLoaded",
        value: false,
        updatedAt: new Date().toISOString(),
      });
    },
  );
}

export async function loadDemoDataIntoCurrentDB() {
  const demo = buildDemoStudentRecords();
  await runTransaction(
    [
      "students",
      "enrollments",
      "studentMarks",
      "studentGrades",
      "studentAttendance",
      "applicationMetadata",
    ],
    "readwrite",
    (tx) => {
      demo.students.forEach((r) => tx.objectStore("students").put(r));
      demo.enrollments.forEach((r) => tx.objectStore("enrollments").put(r));
      demo.studentMarks.forEach((r) => tx.objectStore("studentMarks").put(r));
      demo.studentGrades.forEach((r) => tx.objectStore("studentGrades").put(r));
      demo.studentAttendance.forEach((r) =>
        tx.objectStore("studentAttendance").put(r),
      );
      tx.objectStore("applicationMetadata").put({
        key: "demoDataLoaded",
        value: true,
        updatedAt: new Date().toISOString(),
      });
    },
  );
}

export function getInitialConfig() {
  return initialConfig;
}
