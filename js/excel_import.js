// Standardized Smart Excel Templates, Legacy Column-Mapped Import, Validation & Import History
import * as XLSX from 'xlsx';
import { getAll, put, putMany } from './database.js';
import { getEnrolledStudents } from './students.js';
import { getSubjectsForClass } from './subjects.js';
import { getExaminationsForClass } from './examinations.js';
import { getClassExamComponents, getSubjectComponents } from './components.js';
import { exportCompleteBackup } from './backup.js';
import {
  downloadBlob,
  escapeHtml,
  formatDateTime,
  parseMarkInput,
  roundNumber,
  sanitizeFilename,
  showToast,
  sortByOrder,
  uid,
} from './utilities.js';

let activeSubTab = 'templates';
let selClassId = '';
let selSectionId = '';
let selExamId = '';
let selSubjectFilter = 'ALL';
let selTemplateType = 'scholastic';
let pendingPreview = null;
let legacyWorkbookState = null;

function makeSafeSheetName(raw, usedNames) {
  let base = String(raw || 'Sheet')
    .replace(/[\\/*?:[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 31);
  if (!base) base = 'Subject';
  let candidate = base;
  let counter = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const suffix = `_${counter++}`;
    candidate = base.slice(0, 31 - suffix.length) + suffix;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

function readTemplateMeta(wb) {
  if (!wb.SheetNames.includes('_TemplateMeta')) return null;
  try {
    const matrix = XLSX.utils.sheet_to_json(wb.Sheets['_TemplateMeta'], { header: 1, defval: '' });
    if (matrix[1]?.[0]) {
      return JSON.parse(String(matrix[1][0]));
    }
  } catch (_) {
    return null;
  }
  return null;
}

export async function renderExcelImportModule(container, appContext) {
  const [sessions, classes, sections, history] = await Promise.all([
    getAll('academicSessions'),
    getAll('classes'),
    getAll('sections'),
    getAll('importHistory'),
  ]);
  const sortedClasses = sortByOrder(classes);
  const activeSession = sessions.find((s) => s.id === appContext.activeSessionId) || sessions[0];
  if (!selClassId || !sortedClasses.some((c) => c.id === selClassId)) {
    selClassId = sortedClasses[0]?.id || '';
  }
  const classSections = sortByOrder(sections.filter((s) => s.classId === selClassId));
  if (selSectionId && !classSections.some((s) => s.id === selSectionId)) {
    selSectionId = classSections[0]?.id || '';
  }
  if (!selSectionId && classSections[0]) {
    selSectionId = classSections[0].id;
  }
  const classExams = selClassId ? await getExaminationsForClass(selClassId) : [];
  if (!selExamId || !classExams.some((e) => e.id === selExamId)) {
    selExamId = classExams[0]?.id || '';
  }
  const classSubjects = selClassId ? await getSubjectsForClass(selClassId) : [];
  if (selSubjectFilter !== 'ALL' && !classSubjects.some((s) => s.id === selSubjectFilter)) {
    selSubjectFilter = 'ALL';
  }

  container.innerHTML = `
    <div class="page-header">
      <div>
        <h1 class="page-title">Excel Templates &amp; Marks Import</h1>
        <p class="page-subtitle">Download minimal, pre-filled class templates without redundant columns, or map legacy school Excel files.</p>
      </div>
      <div class="page-actions">
        <button type="button" class="btn btn-secondary btn-sm" id="imp-quick-backup-btn">Export Pre-Import Backup</button>
      </div>
    </div>

    <div class="tabs" role="tablist">
      <button type="button" class="tab-btn ${activeSubTab === 'templates' ? 'active' : ''}" data-tab="templates">Smart Template Download &amp; Upload</button>
      <button type="button" class="tab-btn ${activeSubTab === 'legacy' ? 'active' : ''}" data-tab="legacy">Custom / Legacy Excel Column Mapper</button>
      <button type="button" class="tab-btn ${activeSubTab === 'history' ? 'active' : ''}" data-tab="history">Import History (${history.length})</button>
    </div>

    <div id="excel-module-body"></div>
  `;

  container.querySelector('#imp-quick-backup-btn')?.addEventListener('click', () => exportCompleteBackup());
  container.querySelectorAll('.tab-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      activeSubTab = btn.dataset.tab;
      renderExcelImportModule(container, appContext);
    });
  });

  const body = container.querySelector('#excel-module-body');
  if (activeSubTab === 'templates') {
    await renderStandardTemplateWorkflow(
      body,
      appContext,
      activeSession,
      sortedClasses,
      classSections,
      classExams,
      classSubjects
    );
  } else if (activeSubTab === 'legacy') {
    await renderLegacyMapperWorkflow(body, appContext, activeSession, sortedClasses, classSections, classExams);
  } else {
    renderImportHistoryTab(body, history);
  }
}

async function renderStandardTemplateWorkflow(
  container,
  appContext,
  activeSession,
  classes,
  classSections,
  classExams,
  classSubjects
) {
  const selectedClass = classes.find((c) => c.id === selClassId);
  const selectedSection = classSections.find((s) => s.id === selSectionId);
  const selectedExam = classExams.find((e) => e.id === selExamId);

  container.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Step 1: Select Target &amp; Download Smart Pre-Filled Template</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>Session, Class, Section &amp; Term are embedded automatically inside the workbook — no need to type them on every row.</span>
          </div>
        </div>
      </div>

      <div class="form-grid-4" style="margin-bottom:16px;">
        <div class="field">
          <label for="tpl-class">Class</label>
          <select id="tpl-class">
            ${classes.map((c) => `<option value="${c.id}" ${c.id === selClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="tpl-section">Section</label>
          <select id="tpl-section">
            ${classSections.map((s) => `<option value="${s.id}" ${s.id === selSectionId ? 'selected' : ''}>Section ${escapeHtml(s.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="tpl-type">Template Type</label>
          <select id="tpl-type">
            <option value="scholastic" ${selTemplateType === 'scholastic' ? 'selected' : ''}>Scholastic Areas (Marks)</option>
            <option value="coscholastic" ${selTemplateType === 'coscholastic' ? 'selected' : ''}>Co-Scholastic, Discipline &amp; Attendance</option>
          </select>
        </div>
        <div class="field">
          <label for="tpl-exam">Examination / Term</label>
          <select id="tpl-exam">
            ${classExams.map((e) => `<option value="${e.id}" ${selExamId === e.id ? 'selected' : ''}>${escapeHtml(e.name)}</option>`).join('')}
          </select>
        </div>
      </div>

      ${
        selTemplateType === 'scholastic'
          ? `
        <div class="form-grid-2" style="margin-bottom:14px;">
          <div class="field">
            <label for="tpl-subject">Subject Scope</label>
            <select id="tpl-subject">
              <option value="ALL" ${selSubjectFilter === 'ALL' ? 'selected' : ''}>All Subjects (1 Clean Tab per Subject — ${classSubjects.length} tabs)</option>
              ${classSubjects.map((s) => `<option value="${s.id}" ${selSubjectFilter === s.id ? 'selected' : ''}>${escapeHtml(s.name)} Only</option>`).join('')}
            </select>
          </div>
          <div class="field" style="justify-content:flex-end;">
            <span class="field-hint">
              Columns per tab: <strong>Roll Number, Student ID, Student Name</strong> + only that subject's active mark components.
            </span>
          </div>
        </div>`
          : `
        <div class="field-hint" style="margin-bottom:14px;">
          Columns: <strong>Roll Number, Student ID, Student Name</strong> + Co-Scholastic &amp; Discipline grades + <strong>Total Working Days, Attend Days, Remarks (Optional)</strong> for <strong>${escapeHtml(selectedExam?.name || 'selected term')}</strong>.
        </div>`
      }

      <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;">
        <div class="field-hint">
          Target: <strong>${escapeHtml(activeSession?.name || '—')}</strong> · <strong>${escapeHtml(selectedClass?.name || '—')}</strong> · Section <strong>${escapeHtml(selectedSection?.name || '—')}</strong> · <strong>${escapeHtml(selectedExam?.name || '—')}</strong>
        </div>
        <button type="button" class="btn btn-primary" id="btn-download-template">Download Smart Excel Template (.xlsx)</button>
      </div>
    </section>

    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Step 2: Upload Filled Template for Validation &amp; Preview</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>Matches students strictly by Student ID, verifies embedded Class/Section/Term metadata, and checks every entry before saving.</span>
          </div>
        </div>
      </div>

      <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap;">
        <input type="file" id="std-template-upload" accept=".xlsx,.xls" style="max-width:420px;" />
        <button type="button" class="btn btn-secondary" id="btn-validate-upload">Validate &amp; Preview Upload</button>
      </div>
      <div class="field-hint" style="margin-top:8px;">
        Mark values: numeric score (including 0), <code>AB</code> (Absent), <code>EX</code> (Exempted), or leave blank (Not Entered — never treated as 0).
      </div>
    </section>

    <div id="import-preview-mount"></div>
  `;

  container.querySelector('#tpl-class')?.addEventListener('change', (e) => {
    selClassId = e.target.value;
    selSectionId = '';
    selSubjectFilter = 'ALL';
    pendingPreview = null;
    renderExcelImportModule(container.closest('#main-content'), appContext);
  });
  container.querySelector('#tpl-section')?.addEventListener('change', (e) => {
    selSectionId = e.target.value;
    pendingPreview = null;
    renderExcelImportModule(container.closest('#main-content'), appContext);
  });
  container.querySelector('#tpl-type')?.addEventListener('change', (e) => {
    selTemplateType = e.target.value;
    pendingPreview = null;
    renderExcelImportModule(container.closest('#main-content'), appContext);
  });
  container.querySelector('#tpl-exam')?.addEventListener('change', (e) => {
    selExamId = e.target.value;
    pendingPreview = null;
    renderExcelImportModule(container.closest('#main-content'), appContext);
  });
  container.querySelector('#tpl-subject')?.addEventListener('change', (e) => {
    selSubjectFilter = e.target.value;
    pendingPreview = null;
  });

  container.querySelector('#btn-download-template')?.addEventListener('click', async () => {
    if (!selClassId || !selSectionId || !selectedExam) {
      showToast('Select a valid class, section, and examination term first.', 'warning');
      return;
    }
    if (selTemplateType === 'scholastic') {
      await downloadScholasticTemplate(
        activeSession,
        selectedClass,
        selectedSection,
        selectedExam,
        classSubjects,
        selSubjectFilter
      );
    } else {
      await downloadCoScholasticTemplate(activeSession, selectedClass, selectedSection, selectedExam);
    }
  });

  container.querySelector('#btn-validate-upload')?.addEventListener('click', async () => {
    const fileInput = container.querySelector('#std-template-upload');
    const file = fileInput?.files?.[0];
    if (!file) {
      showToast('Choose a filled Excel (.xlsx) template file first.', 'warning');
      return;
    }
    if (!selectedExam) {
      showToast('Select an examination term first.', 'warning');
      return;
    }
    pendingPreview = await validateStandardUpload(file, activeSession, selectedClass, selectedSection, selectedExam);
    renderImportPreview(container.querySelector('#import-preview-mount'), pendingPreview, appContext, () => {
      pendingPreview = null;
      renderExcelImportModule(container.closest('#main-content'), appContext);
    });
  });

  if (pendingPreview) {
    renderImportPreview(container.querySelector('#import-preview-mount'), pendingPreview, appContext, () => {
      pendingPreview = null;
      renderExcelImportModule(container.closest('#main-content'), appContext);
    });
  }
}

async function downloadScholasticTemplate(session, cls, section, exam, classSubjects, subjectFilter) {
  const students = await getEnrolledStudents(session.id, cls.id, section.id);
  const targetSubjects =
    subjectFilter === 'ALL' ? classSubjects : classSubjects.filter((s) => s.id === subjectFilter);

  if (targetSubjects.length === 0) {
    showToast(`No subjects are assigned to ${cls.name}. Configure subjects in Academic Setup first.`, 'error');
    return;
  }
  if (students.length === 0) {
    showToast(`No students are enrolled in ${cls.name} — Section ${section.name}. Add students first.`, 'warning');
    return;
  }

  const existingMarks = await getAll('studentMarks');
  const markMap = new Map(existingMarks.map((m) => [m.id, m]));

  const wb = XLSX.utils.book_new();
  const usedSheetNames = new Set(['instructions', '_templatemeta']);
  const sheetMappings = [];

  for (const sub of targetSubjects) {
    const subComps = await getSubjectComponents(cls.id, exam.id, sub.id);
    if (subComps.length === 0) continue;

    const sheetName = makeSafeSheetName(`${sub.code || ''} ${sub.name}`.trim(), usedSheetNames);
    const headers = [
      'Roll Number',
      'Student ID',
      'Student Name',
      ...subComps.map((c) => `${c.componentName} (Max ${c.maxMarks})`),
    ];
    const rows = [headers];

    for (const st of students) {
      const row = [st.rollNumber, st.studentId, st.name];
      for (const c of subComps) {
        const existing = markMap.get(`${session.id}__${exam.id}__${st.studentId}__${sub.id}__${c.componentId}`);
        if (!existing || existing.status === 'not_entered') row.push('');
        else if (existing.status === 'absent') row.push('AB');
        else if (existing.status === 'exempted') row.push('EX');
        else row.push(existing.marks);
      }
      rows.push(row);
    }

    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = headers.map((_, i) => ({ wch: i === 0 ? 12 : i === 1 ? 18 : i === 2 ? 26 : 18 }));
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    sheetMappings.push({ sheetName, subjectId: sub.id, subjectName: sub.name });
  }

  if (sheetMappings.length === 0) {
    showToast(`No active examination components configured for ${cls.name} — ${exam.name}.`, 'error');
    return;
  }

  const metaPayload = {
    templateKind: 'scholastic',
    version: 2,
    sessionId: session.id,
    sessionName: session.name,
    classId: cls.id,
    className: cls.name,
    sectionId: section.id,
    sectionName: section.name,
    examId: exam.id,
    examName: exam.name,
    sheets: sheetMappings,
  };
  const wsMeta = XLSX.utils.aoa_to_sheet([['META_JSON'], [JSON.stringify(metaPayload)]]);
  XLSX.utils.book_append_sheet(wb, wsMeta, '_TemplateMeta');

  const instrRows = [
    ['Sister Nivedita Model School — Smart Scholastic Marks Template'],
    ['Academic Session', session.name],
    ['Class & Section', `${cls.name} — Section ${section.name}`],
    ['Examination / Term', exam.name],
    ['Subject Tabs Included', sheetMappings.map((m) => `${m.sheetName} (${m.subjectName})`).join(', ')],
    [''],
    ['FAST ENTRY RULES:'],
    ['1. Open each Subject tab and fill marks only in the component columns.'],
    ['2. Do NOT rename tab names, column headers, or Student ID values.'],
    ['3. Enter numeric marks (0 to Max), AB (Absent), EX (Exempted), or leave blank if not yet entered.'],
    ['4. Class, Section, Session & Term are already embedded — no repetitive typing needed.'],
  ];
  const wsInstr = XLSX.utils.aoa_to_sheet(instrRows);
  wsInstr['!cols'] = [{ wch: 28 }, { wch: 74 }];
  XLSX.utils.book_append_sheet(wb, wsInstr, 'Instructions');

  wb.Workbook = {
    Sheets: [
      ...sheetMappings.map(() => ({})),
      { Hidden: 1 },
      {},
    ],
  };

  const subSuffix = subjectFilter === 'ALL' ? 'AllSubjects' : sanitizeFilename(targetSubjects[0].code || targetSubjects[0].name);
  const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  downloadBlob(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `SNMS_Marks_${sanitizeFilename(cls.name)}_${sanitizeFilename(section.name)}_${sanitizeFilename(exam.shortName || exam.name)}_${subSuffix}.xlsx`
  );
  showToast(`Downloaded smart marks template for ${cls.name} (${exam.name}).`, 'success');
}

async function downloadCoScholasticTemplate(session, cls, section, exam) {
  const [students, reportFields, existingGrades, existingAtt] = await Promise.all([
    getEnrolledStudents(session.id, cls.id, section.id),
    getAll('reportFields'),
    getAll('studentGrades'),
    getAll('studentAttendance'),
  ]);

  if (students.length === 0) {
    showToast(`No students are enrolled in ${cls.name} — Section ${section.name}. Add students first.`, 'warning');
    return;
  }

  const coScholFields = sortByOrder(reportFields.filter((f) => f.group === 'coScholastic' && f.active !== false));
  const discFields = sortByOrder(reportFields.filter((f) => f.group === 'discipline' && f.active !== false));
  const allEvalFields = [...coScholFields, ...discFields];

  const gradeMap = new Map(existingGrades.map((g) => [g.id, g]));
  const attMap = new Map(existingAtt.map((a) => [a.id, a]));

  const headers = [
    'Roll Number',
    'Student ID',
    'Student Name',
    ...allEvalFields.map((f) => f.name),
    'Total Working Days',
    'Attend Days',
    'Remarks (Optional)',
  ];

  const rows = [headers];
  for (const st of students) {
    const recKey = `${session.id}__${exam.id}__${st.studentId}`;
    const gRec = gradeMap.get(recKey);
    const aRec = attMap.get(recKey);
    rows.push([
      st.rollNumber,
      st.studentId,
      st.name,
      ...allEvalFields.map((f) => gRec?.grades?.[f.id] || ''),
      aRec?.totalWorkingDays ?? '',
      aRec?.attendDays ?? '',
      gRec?.remarks || '',
    ]);
  }

  const wb = XLSX.utils.book_new();
  const wsData = XLSX.utils.aoa_to_sheet(rows);
  wsData['!cols'] = headers.map((h) => ({ wch: h.includes('Remarks') ? 32 : h === 'Student Name' ? 24 : Math.max(14, h.length + 2) }));
  XLSX.utils.book_append_sheet(wb, wsData, 'CoScholastic_Attendance');

  const metaPayload = {
    templateKind: 'coscholastic',
    version: 2,
    sessionId: session.id,
    sessionName: session.name,
    classId: cls.id,
    className: cls.name,
    sectionId: section.id,
    sectionName: section.name,
    examId: exam.id,
    examName: exam.name,
  };
  const wsMeta = XLSX.utils.aoa_to_sheet([['META_JSON'], [JSON.stringify(metaPayload)]]);
  XLSX.utils.book_append_sheet(wb, wsMeta, '_TemplateMeta');

  const instrRows = [
    ['Sister Nivedita Model School — Smart Co-Scholastic & Attendance Template'],
    ['Academic Session', session.name],
    ['Class & Section', `${cls.name} — Section ${section.name}`],
    ['Examination / Term', exam.name],
    [''],
    ['Co-Scholastic Areas', coScholFields.map((f) => `${f.name} (${(f.scale || ['A', 'B', 'C']).join('/')})`).join(', ')],
    ['Discipline Areas', discFields.map((f) => `${f.name} (${(f.scale || ['A', 'B', 'C']).join('/')})`).join(', ')],
    [''],
    ['DATA ENTRY RULES:'],
    ['1. Do not rename column headers or edit Student ID values.'],
    ['2. Enter configured 3-point grades (A, B, or C) for Co-Scholastic and Discipline columns.'],
    ['3. Enter Total Working Days (> 0) and Attend Days (0 to Total Working Days).'],
    ['4. Remarks are optional — leave blank if none. Issue Date is generated automatically at report print time.'],
  ];
  const wsInstr = XLSX.utils.aoa_to_sheet(instrRows);
  wsInstr['!cols'] = [{ wch: 28 }, { wch: 76 }];
  XLSX.utils.book_append_sheet(wb, wsInstr, 'Instructions');
  wb.Workbook = { Sheets: [{}, { Hidden: 1 }, {}] };

  const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  downloadBlob(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `SNMS_CoScholastic_${sanitizeFilename(cls.name)}_${sanitizeFilename(section.name)}_${sanitizeFilename(exam.shortName || exam.name)}.xlsx`
  );
  showToast(`Downloaded Co-Scholastic & Attendance template for ${cls.name} (${exam.name}).`, 'success');
}

async function validateStandardUpload(file, session, cls, section, selectedExam) {
  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab, { type: 'array' });
  const meta = readTemplateMeta(wb);

  // Guard against wrong template metadata anti-patterns
  if (meta) {
    if (meta.templateKind === 'students') {
      return {
        fatalError: 'This workbook is a Student Master import template. Upload it inside Student Master -> Import Excel.',
        filename: file.name,
      };
    }
    if (meta.sessionId && meta.sessionId !== session.id) {
      return {
        fatalError: `Session mismatch: workbook was created for "${meta.sessionName}", but active session is "${session.name}".`,
        filename: file.name,
      };
    }
    if (meta.classId && meta.classId !== cls.id) {
      return {
        fatalError: `Class mismatch: workbook was created for "${meta.className}", but "${cls.name}" is selected.`,
        filename: file.name,
      };
    }
    if (meta.sectionId && meta.sectionId !== section.id) {
      return {
        fatalError: `Section mismatch: workbook was created for "Section ${meta.sectionName}", but "Section ${section.name}" is selected.`,
        filename: file.name,
      };
    }
    if (meta.examId && meta.examId !== selectedExam.id) {
      return {
        fatalError: `Examination Term mismatch: workbook was created for "${meta.examName}", but "${selectedExam.name}" is selected.`,
        filename: file.name,
      };
    }

    if (meta.templateKind === 'scholastic' && Array.isArray(meta.sheets)) {
      return validateSmartScholasticWorkbook(wb, meta, file.name, session, cls, section, selectedExam);
    }
    if (meta.templateKind === 'coscholastic') {
      const ws = wb.Sheets['CoScholastic_Attendance'];
      if (!ws) {
        return { fatalError: 'Missing worksheet "CoScholastic_Attendance" in template.', filename: file.name };
      }
      return validateCoScholasticSheet(ws, file.name, session, cls, section, selectedExam);
    }
  }

  // Fallback for older single-sheet Scholastic_Marks / CoScholastic_Attendance files
  if (wb.SheetNames.includes('Scholastic_Marks')) {
    return validateLegacySingleScholasticSheet(wb.Sheets['Scholastic_Marks'], file.name, session, cls, section);
  }
  if (wb.SheetNames.includes('CoScholastic_Attendance')) {
    return validateCoScholasticSheet(wb.Sheets['CoScholastic_Attendance'], file.name, session, cls, section, selectedExam);
  }

  return {
    fatalError:
      'Unrecognized template structure. Download a smart template from Step 1, or use the "Custom / Legacy Excel Column Mapper" tab.',
    filename: file.name,
  };
}

async function validateSmartScholasticWorkbook(wb, meta, filename, session, cls, section, exam) {
  const [students, subjects, allComponents, subjectComponents, existingMarks] = await Promise.all([
    getEnrolledStudents(session.id, cls.id, section.id),
    getSubjectsForClass(cls.id),
    getAll('components'),
    getAll('subjectComponents'),
    getAll('studentMarks'),
  ]);

  const studentById = new Map(students.map((s) => [s.studentId.toLowerCase(), s]));
  const subjectById = new Map(subjects.map((s) => [s.id, s]));
  const compByName = new Map();
  allComponents.forEach((c) => {
    compByName.set(c.name.trim().toLowerCase(), c);
    if (c.shortName) compByName.set(c.shortName.trim().toLowerCase(), c);
  });
  const scMap = new Map(
    subjectComponents
      .filter((sc) => sc.classId === cls.id && sc.examId === exam.id && sc.active !== false)
      .map((sc) => [`${sc.subjectId}__${sc.componentId}`, sc])
  );
  const existingMarkMap = new Map(existingMarks.map((m) => [m.id, m]));

  const errors = [];
  const warnings = [];
  const validRecords = [];
  let duplicateRows = 0;
  let validRowCount = 0;
  let invalidRowCount = 0;
  let newMarkCells = 0;
  let existingMarkCells = 0;

  for (const sheetMeta of meta.sheets) {
    const ws = wb.Sheets[sheetMeta.sheetName];
    if (!ws) {
      warnings.push(`Worksheet "${sheetMeta.sheetName}" (${sheetMeta.subjectName}) was removed from the workbook and skipped.`);
      continue;
    }
    const sub = subjectById.get(sheetMeta.subjectId);
    if (!sub) {
      warnings.push(`Subject "${sheetMeta.subjectName}" is no longer assigned to ${cls.name} and was skipped.`);
      continue;
    }

    const rawMatrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    if (rawMatrix.length < 2) continue;

    const headers = rawMatrix[0].map((h) => String(h).trim());
    const idIdx = headers.indexOf('Student ID');
    if (idIdx < 0) {
      errors.push(`Sheet "${sheetMeta.sheetName}": Missing required "Student ID" column.`);
      continue;
    }

    const compColMappings = [];
    headers.forEach((h, idx) => {
      if (['Roll Number', 'Student ID', 'Student Name'].includes(h)) return;
      const baseName = h.replace(/\s*\(max\s*[\d.]+\)\s*$/i, '').trim().toLowerCase();
      const comp = compByName.get(baseName);
      if (comp) compColMappings.push({ colIndex: idx, header: h, comp });
    });

    if (compColMappings.length === 0) {
      errors.push(`Sheet "${sheetMeta.sheetName}": No recognized examination component columns found.`);
      continue;
    }

    const seenStudentIds = new Set();
    rawMatrix.slice(1).forEach((rowArr, i) => {
      const excelRow = i + 2;
      if (rowArr.every((v) => String(v ?? '').trim() === '')) return;

      const sid = String(rowArr[idIdx] ?? '').trim();
      const student = studentById.get(sid.toLowerCase());
      if (!student) {
        errors.push(`[${sheetMeta.sheetName}] Row ${excelRow}: Student ID "${sid}" is not enrolled in ${cls.name} — Section ${section.name}.`);
        invalidRowCount++;
        return;
      }
      if (seenStudentIds.has(student.studentId)) {
        duplicateRows++;
        errors.push(`[${sheetMeta.sheetName}] Row ${excelRow}: Duplicate Student ID "${student.studentId}".`);
        invalidRowCount++;
        return;
      }
      seenStudentIds.add(student.studentId);

      let rowHasError = false;
      const rowMarkRecs = [];
      for (const cm of compColMappings) {
        const sc = scMap.get(`${sub.id}__${cm.comp.id}`);
        const rawVal = rowArr[cm.colIndex];
        const strVal = String(rawVal ?? '').trim();
        if (!sc) {
          if (strVal !== '') {
            warnings.push(`[${sheetMeta.sheetName}] Row ${excelRow}: Ignored "${cm.header}" (component inactive).`);
          }
          continue;
        }
        const parsed = parseMarkInput(rawVal, sc.maxMarks);
        if (parsed.status === 'invalid') {
          errors.push(`[${sheetMeta.sheetName}] Row ${excelRow} (${student.name} — ${cm.comp.name}): ${parsed.error}.`);
          rowHasError = true;
          continue;
        }
        if (parsed.status === 'not_entered') continue;

        const markId = `${session.id}__${exam.id}__${student.studentId}__${sub.id}__${cm.comp.id}`;
        const prev = existingMarkMap.get(markId);
        const isExisting = !!(prev && prev.status !== 'not_entered');
        rowMarkRecs.push({
          isExisting,
          studentName: student.name,
          subjectName: sub.name,
          examName: exam.name,
          componentName: cm.comp.name,
          maxMarks: sc.maxMarks,
          previousDisplay: prev ? (prev.status === 'entered' ? String(prev.marks) : prev.status.toUpperCase()) : '—',
          record: {
            id: markId,
            sessionId: session.id,
            classId: cls.id,
            examId: exam.id,
            studentId: student.studentId,
            subjectId: sub.id,
            componentId: cm.comp.id,
            status: parsed.status,
            marks: parsed.marks,
            updatedAt: new Date().toISOString(),
          },
        });
      }

      if (rowHasError) {
        invalidRowCount++;
      } else {
        validRowCount++;
        for (const m of rowMarkRecs) {
          if (m.isExisting) existingMarkCells++;
          else newMarkCells++;
          validRecords.push(m);
        }
      }
    });
  }

  if (validRecords.length === 0 && errors.length === 0) {
    warnings.push('No marks were filled in the uploaded workbook.');
  }

  return {
    templateType: 'Scholastic Areas',
    filename,
    session,
    cls,
    section,
    exam,
    totalRows: validRowCount + invalidRowCount,
    validRows: validRowCount,
    invalidRows: invalidRowCount,
    duplicateRows,
    newCount: newMarkCells,
    existingCount: existingMarkCells,
    validRecords,
    errors,
    warnings,
  };
}

async function validateLegacySingleScholasticSheet(ws, filename, session, cls, section) {
  const rawMatrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (rawMatrix.length < 2) {
    return { fatalError: 'The Scholastic_Marks sheet contains no data rows.', filename };
  }
  const headers = rawMatrix[0].map((h) => String(h).trim());
  const requiredCols = ['Student ID', 'Subject', 'Examination / Term'];
  const missingCols = requiredCols.filter((c) => !headers.includes(c));
  if (missingCols.length > 0) {
    return {
      fatalError: `Invalid template structure. Missing required column heading(s): ${missingCols.join(', ')}.`,
      filename,
    };
  }

  const [students, subjects, exams, allComponents, subjectComponents, existingMarks] = await Promise.all([
    getEnrolledStudents(session.id, cls.id, section.id),
    getSubjectsForClass(cls.id),
    getExaminationsForClass(cls.id),
    getAll('components'),
    getAll('subjectComponents'),
    getAll('studentMarks'),
  ]);

  const studentById = new Map(students.map((s) => [s.studentId.toLowerCase(), s]));
  const subjectByName = new Map(subjects.map((s) => [s.name.trim().toLowerCase(), s]));
  const examByName = new Map(exams.map((e) => [e.name.trim().toLowerCase(), e]));
  const compByName = new Map();
  allComponents.forEach((c) => {
    compByName.set(c.name.trim().toLowerCase(), c);
    if (c.shortName) compByName.set(c.shortName.trim().toLowerCase(), c);
  });
  const scMap = new Map(
    subjectComponents
      .filter((sc) => sc.classId === cls.id && sc.active !== false)
      .map((sc) => [`${sc.examId}__${sc.subjectId}__${sc.componentId}`, sc])
  );
  const existingMarkMap = new Map(existingMarks.map((m) => [m.id, m]));

  const compColMappings = [];
  headers.forEach((h, idx) => {
    if (['Student ID', 'Student Name', 'Roll Number', 'Class', 'Section', 'Academic Session', 'Subject', 'Examination / Term'].includes(h)) return;
    const baseName = h.replace(/\s*\(max\s*[\d.]+\)\s*$/i, '').trim().toLowerCase();
    const comp = compByName.get(baseName);
    if (comp) compColMappings.push({ colIndex: idx, header: h, comp });
  });

  if (compColMappings.length === 0) {
    return {
      fatalError: 'No recognized examination component columns found in the uploaded sheet.',
      filename,
    };
  }

  const idxOf = (col) => headers.indexOf(col);
  const rows = rawMatrix.slice(1);
  const errors = [];
  const warnings = [];
  const validRecords = [];
  const seenRowKeys = new Set();
  let duplicateRows = 0;
  let validRowCount = 0;
  let invalidRowCount = 0;
  let newMarkCells = 0;
  let existingMarkCells = 0;

  rows.forEach((rowArr, i) => {
    const excelRow = i + 2;
    if (rowArr.every((v) => String(v ?? '').trim() === '')) return;

    const sid = String(rowArr[idxOf('Student ID')] ?? '').trim();
    const rowSub = String(rowArr[idxOf('Subject')] ?? '').trim();
    const rowExam = String(rowArr[idxOf('Examination / Term')] ?? '').trim();

    let rowHasError = false;
    const student = studentById.get(sid.toLowerCase());
    if (!student) {
      errors.push(`Row ${excelRow}: Student ID "${sid}" is not enrolled in ${cls.name} — Section ${section.name} for session ${session.name}.`);
      invalidRowCount++;
      return;
    }
    const sub = subjectByName.get(rowSub.toLowerCase());
    if (!sub) {
      errors.push(`Row ${excelRow}: Subject "${rowSub}" is not configured for ${cls.name}.`);
      rowHasError = true;
    }
    const exam = examByName.get(rowExam.toLowerCase());
    if (!exam) {
      errors.push(`Row ${excelRow}: Examination Term "${rowExam}" is not active for ${cls.name}.`);
      rowHasError = true;
    }
    if (rowHasError) {
      invalidRowCount++;
      return;
    }

    const dupKey = `${student.studentId}__${exam.id}__${sub.id}`;
    if (seenRowKeys.has(dupKey)) {
      duplicateRows++;
      errors.push(`Row ${excelRow}: Duplicate entry for ${student.studentId} / ${sub.name} / ${exam.name}.`);
      invalidRowCount++;
      return;
    }
    seenRowKeys.add(dupKey);

    const rowMarkRecs = [];
    for (const cm of compColMappings) {
      const sc = scMap.get(`${exam.id}__${sub.id}__${cm.comp.id}`);
      const rawVal = rowArr[cm.colIndex];
      const strVal = String(rawVal ?? '').trim();
      if (!sc) {
        if (strVal !== '' && strVal.toUpperCase() !== 'N/A') {
          warnings.push(`Row ${excelRow}: Ignored value in "${cm.header}" (component not active for ${sub.name}).`);
        }
        continue;
      }
      if (strVal.toUpperCase() === 'N/A') continue;

      const parsed = parseMarkInput(rawVal, sc.maxMarks);
      if (parsed.status === 'invalid') {
        errors.push(`Row ${excelRow} (${student.name} — ${sub.name} — ${cm.comp.name}): ${parsed.error}.`);
        rowHasError = true;
        continue;
      }
      if (parsed.status === 'not_entered') continue;

      const markId = `${session.id}__${exam.id}__${student.studentId}__${sub.id}__${cm.comp.id}`;
      const prev = existingMarkMap.get(markId);
      const isExisting = !!(prev && prev.status !== 'not_entered');
      rowMarkRecs.push({
        isExisting,
        studentName: student.name,
        subjectName: sub.name,
        examName: exam.name,
        componentName: cm.comp.name,
        maxMarks: sc.maxMarks,
        previousDisplay: prev ? (prev.status === 'entered' ? String(prev.marks) : prev.status.toUpperCase()) : '—',
        record: {
          id: markId,
          sessionId: session.id,
          classId: cls.id,
          examId: exam.id,
          studentId: student.studentId,
          subjectId: sub.id,
          componentId: cm.comp.id,
          status: parsed.status,
          marks: parsed.marks,
          updatedAt: new Date().toISOString(),
        },
      });
    }

    if (rowHasError) {
      invalidRowCount++;
    } else {
      validRowCount++;
      for (const m of rowMarkRecs) {
        if (m.isExisting) existingMarkCells++;
        else newMarkCells++;
        validRecords.push(m);
      }
    }
  });

  return {
    templateType: 'Scholastic Areas',
    filename,
    session,
    cls,
    section,
    totalRows: validRowCount + invalidRowCount,
    validRows: validRowCount,
    invalidRows: invalidRowCount,
    duplicateRows,
    newCount: newMarkCells,
    existingCount: existingMarkCells,
    validRecords,
    errors,
    warnings,
  };
}

async function validateCoScholasticSheet(ws, filename, session, cls, section, exam) {
  const rawMatrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (rawMatrix.length < 2) {
    return { fatalError: 'The CoScholastic_Attendance sheet contains no data rows.', filename };
  }
  const headers = rawMatrix[0].map((h) => String(h).trim());
  const requiredCols = ['Student ID', 'Total Working Days', 'Attend Days'];
  const missingCols = requiredCols.filter((c) => !headers.includes(c));
  if (missingCols.length > 0) {
    return {
      fatalError: `Invalid Co-Scholastic template structure. Missing column(s): ${missingCols.join(', ')}.`,
      filename,
    };
  }

  const [students, reportFields, existingGrades, existingAtt] = await Promise.all([
    getEnrolledStudents(session.id, cls.id, section.id),
    getAll('reportFields'),
    getAll('studentGrades'),
    getAll('studentAttendance'),
  ]);

  const studentById = new Map(students.map((s) => [s.studentId.toLowerCase(), s]));
  const activeFields = reportFields.filter((f) => f.active !== false);
  const fieldByHeader = new Map(activeFields.map((f) => [f.name.trim().toLowerCase(), f]));
  const gradeMap = new Map(existingGrades.map((g) => [g.id, g]));
  const attMap = new Map(existingAtt.map((a) => [a.id, a]));

  const fieldCols = [];
  headers.forEach((h, idx) => {
    const f = fieldByHeader.get(h.toLowerCase());
    if (f) fieldCols.push({ colIndex: idx, field: f });
  });

  const idxOf = (col) => headers.indexOf(col);
  const remarksIdx = headers.findIndex((h) => h.toLowerCase().startsWith('remarks'));
  const rows = rawMatrix.slice(1);
  const errors = [];
  const warnings = [];
  const validRecords = [];
  const seenStudents = new Set();
  let duplicateRows = 0;
  let validRowCount = 0;
  let invalidRowCount = 0;
  let newCount = 0;
  let existingCount = 0;

  rows.forEach((rowArr, i) => {
    const excelRow = i + 2;
    if (rowArr.every((v) => String(v ?? '').trim() === '')) return;

    const sid = String(rowArr[idxOf('Student ID')] ?? '').trim();
    const student = studentById.get(sid.toLowerCase());
    if (!student) {
      errors.push(`Row ${excelRow}: Student ID "${sid}" not enrolled in ${cls.name} — Section ${section.name}.`);
      invalidRowCount++;
      return;
    }
    if (seenStudents.has(student.studentId)) {
      duplicateRows++;
      errors.push(`Row ${excelRow}: Duplicate record for student ${student.studentId}.`);
      invalidRowCount++;
      return;
    }
    seenStudents.add(student.studentId);

    let rowErr = false;
    const grades = {};
    for (const fc of fieldCols) {
      const val = String(rowArr[fc.colIndex] ?? '').trim().toUpperCase();
      if (val === '') continue;
      const allowed = (fc.field.scale || ['A', 'B', 'C']).map((x) => x.toUpperCase());
      if (!allowed.includes(val)) {
        errors.push(`Row ${excelRow} (${student.name}): Invalid grade "${val}" for "${fc.field.name}". Allowed: ${allowed.join(', ')}.`);
        rowErr = true;
      } else {
        grades[fc.field.id] = val;
      }
    }

    const rawTotal = String(rowArr[idxOf('Total Working Days')] ?? '').trim();
    const rawAttend = String(rowArr[idxOf('Attend Days')] ?? '').trim();
    let totalWorkingDays = null;
    let attendDays = null;
    if (rawTotal !== '' || rawAttend !== '') {
      totalWorkingDays = Number(rawTotal);
      attendDays = Number(rawAttend);
      if (Number.isNaN(totalWorkingDays) || totalWorkingDays <= 0) {
        errors.push(`Row ${excelRow} (${student.name}): Total Working Days must be greater than zero.`);
        rowErr = true;
      } else if (Number.isNaN(attendDays) || attendDays < 0) {
        errors.push(`Row ${excelRow} (${student.name}): Attend Days cannot be negative or non-numeric.`);
        rowErr = true;
      } else if (attendDays > totalWorkingDays) {
        errors.push(`Row ${excelRow} (${student.name}): Attend Days (${attendDays}) cannot exceed Total Working Days (${totalWorkingDays}).`);
        rowErr = true;
      }
    }

    const remarks = remarksIdx >= 0 ? String(rowArr[remarksIdx] ?? '').trim() : '';

    if (rowErr) {
      invalidRowCount++;
      return;
    }

    const recId = `${session.id}__${exam.id}__${student.studentId}`;
    const hasPrev = gradeMap.has(recId) || attMap.has(recId);
    if (hasPrev) existingCount++;
    else newCount++;
    validRowCount++;

    validRecords.push({
      isExisting: hasPrev,
      studentName: student.name,
      studentId: student.studentId,
      attendancePreview:
        totalWorkingDays !== null
          ? `${attendDays}/${totalWorkingDays} (${roundNumber((attendDays / totalWorkingDays) * 100, 2)}%)`
          : '—',
      gradeRecord: {
        id: recId,
        sessionId: session.id,
        examId: exam.id,
        studentId: student.studentId,
        grades: { ...(gradeMap.get(recId)?.grades || {}), ...grades },
        remarks,
      },
      attendanceRecord:
        totalWorkingDays !== null
          ? {
              id: recId,
              sessionId: session.id,
              examId: exam.id,
              studentId: student.studentId,
              totalWorkingDays,
              attendDays,
            }
          : null,
    });
  });

  return {
    templateType: 'Co-Scholastic & Attendance',
    filename,
    session,
    cls,
    section,
    exam,
    totalRows: validRowCount + invalidRowCount,
    validRows: validRowCount,
    invalidRows: invalidRowCount,
    duplicateRows,
    newCount,
    existingCount,
    validRecords,
    errors,
    warnings,
  };
}

function renderImportPreview(mount, preview, appContext, onComplete) {
  if (!mount || !preview) return;
  if (preview.fatalError) {
    mount.innerHTML = `
      <div class="notice notice-danger" style="display:block;">
        <strong>Import Rejected (${escapeHtml(preview.filename)}):</strong> ${escapeHtml(preview.fatalError)}
      </div>
    `;
    return;
  }

  mount.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Import Validation Preview — ${escapeHtml(preview.templateType)}</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>File: ${escapeHtml(preview.filename)}</span>
            <span aria-hidden="true">·</span>
            <span>${escapeHtml(preview.cls.name)} / Section ${escapeHtml(preview.section.name)}${preview.exam ? ` · ${escapeHtml(preview.exam.name)}` : ''}</span>
          </div>
        </div>
      </div>

      <div class="grid-4" style="margin-bottom:16px;">
        <div class="stat-card"><span class="stat-label">Total Rows</span><span class="stat-value">${preview.totalRows}</span><span class="stat-meta">${preview.duplicateRows} duplicate(s)</span></div>
        <div class="stat-card"><span class="stat-label">Valid Rows</span><span class="stat-value" style="color:var(--status-success);">${preview.validRows}</span><span class="stat-meta">${preview.newCount} new entry(s)</span></div>
        <div class="stat-card"><span class="stat-label">Existing Conflicts</span><span class="stat-value" style="color:var(--status-warning);">${preview.existingCount}</span><span class="stat-meta">Requires confirmation</span></div>
        <div class="stat-card"><span class="stat-label">Invalid Rows</span><span class="stat-value" style="color:var(--status-danger);">${preview.invalidRows}</span><span class="stat-meta">${preview.errors.length} error(s)</span></div>
      </div>

      ${
        preview.errors.length > 0
          ? `<div class="notice notice-danger" style="display:block;">
               <strong>Validation Errors (${preview.errors.length}):</strong>
               <ul style="margin:6px 0 0 18px;padding:0;font-size:12.5px;max-height:180px;overflow-y:auto;">
                 ${preview.errors.map((e) => `<li>${escapeHtml(e)}</li>`).join('')}
               </ul>
             </div>`
          : ''
      }

      ${
        preview.warnings.length > 0
          ? `<div class="notice notice-warning" style="display:block;">
               <strong>Warnings (${preview.warnings.length}):</strong>
               <ul style="margin:6px 0 0 18px;padding:0;font-size:12.5px;">
                 ${preview.warnings.slice(0, 10).map((w) => `<li>${escapeHtml(w)}</li>`).join('')}
               </ul>
             </div>`
          : ''
      }

      ${
        preview.existingCount > 0
          ? `<div class="notice notice-warning" style="display:block;">
               <strong>Existing Records Detected (${preview.existingCount}):</strong> Choose how to handle records that already exist in IndexedDB:
               <div style="display:flex;gap:18px;margin-top:8px;flex-wrap:wrap;">
                 <label class="checkbox-row"><input type="radio" name="overwrite-policy" value="skip" checked /><span>Skip existing records (Import new only)</span></label>
                 <label class="checkbox-row"><input type="radio" name="overwrite-policy" value="update" /><span>Update existing records (Confirm overwrite)</span></label>
               </div>
             </div>`
          : ''
      }

      ${
        preview.validRecords.length > 0
          ? `
        <div class="table-wrap" style="max-height:280px;overflow-y:auto;margin-bottom:16px;">
          <table class="data-table compact">
            <thead>
              ${
                preview.templateType === 'Scholastic Areas'
                  ? `<tr><th>Student</th><th>Subject</th><th>Term</th><th>Component</th><th class="num">New Value</th><th class="num">Previous</th><th>State</th></tr>`
                  : `<tr><th>Student ID</th><th>Student Name</th><th>Attendance</th><th>Remarks</th><th>State</th></tr>`
              }
            </thead>
            <tbody>
              ${preview.validRecords
                .slice(0, 80)
                .map((r) =>
                  preview.templateType === 'Scholastic Areas'
                    ? `<tr>
                         <td>${escapeHtml(r.studentName)}</td>
                         <td>${escapeHtml(r.subjectName)}</td>
                         <td>${escapeHtml(r.examName)}</td>
                         <td>${escapeHtml(r.componentName)} (/${r.maxMarks})</td>
                         <td class="num text-mono"><strong>${r.record.status === 'entered' ? r.record.marks : r.record.status.toUpperCase()}</strong></td>
                         <td class="num text-mono">${escapeHtml(r.previousDisplay)}</td>
                         <td>${r.isExisting ? '<span class="status-text status-warn">Existing</span>' : '<span class="status-text status-ok">New</span>'}</td>
                       </tr>`
                    : `<tr>
                         <td class="text-mono">${escapeHtml(r.studentId)}</td>
                         <td>${escapeHtml(r.studentName)}</td>
                         <td class="text-mono">${escapeHtml(r.attendancePreview)}</td>
                         <td>${escapeHtml(r.gradeRecord.remarks || '—')}</td>
                         <td>${r.isExisting ? '<span class="status-text status-warn">Existing</span>' : '<span class="status-text status-ok">New</span>'}</td>
                       </tr>`
                )
                .join('')}
            </tbody>
          </table>
        </div>`
          : ''
      }

      <div style="display:flex;justify-content:flex-end;gap:10px;">
        <button type="button" class="btn btn-secondary" id="btn-cancel-import">Cancel Import</button>
        <button type="button" class="btn btn-primary" id="btn-confirm-import" ${preview.validRecords.length === 0 ? 'disabled' : ''}>Import Valid Records</button>
      </div>
    </section>
  `;

  mount.querySelector('#btn-cancel-import')?.addEventListener('click', () => {
    mount.innerHTML = '';
    pendingPreview = null;
  });

  mount.querySelector('#btn-confirm-import')?.addEventListener('click', async () => {
    const policy = mount.querySelector('input[name="overwrite-policy"]:checked')?.value || 'skip';
    const allowOverwrite = policy === 'update';
    const recordsToSave = preview.validRecords.filter((r) => !r.isExisting || allowOverwrite);

    if (recordsToSave.length === 0) {
      showToast('No records to save under "Skip existing" policy. Select "Update existing" to overwrite.', 'warning', 4500);
      return;
    }

    if (preview.templateType === 'Scholastic Areas') {
      await putMany('studentMarks', recordsToSave.map((r) => r.record));
    } else {
      await putMany('studentGrades', recordsToSave.map((r) => r.gradeRecord));
      const attRecs = recordsToSave.map((r) => r.attendanceRecord).filter(Boolean);
      if (attRecs.length > 0) await putMany('studentAttendance', attRecs);
    }

    await put('importHistory', {
      id: uid('imp'),
      filename: preview.filename,
      templateType: preview.templateType,
      sessionName: preview.session.name,
      classSection: `${preview.cls.name} — Section ${preview.section.name}${preview.exam ? ` (${preview.exam.shortName || preview.exam.name})` : ''}`,
      importedAt: new Date().toISOString(),
      totalRecords: preview.totalRows,
      successfulRecords: recordsToSave.length,
      failedRecords: preview.invalidRows,
      skippedRecords: preview.validRecords.length - recordsToSave.length,
      status: preview.invalidRows > 0 ? 'Completed with Errors' : 'Success',
    });

    showToast(`Saved ${recordsToSave.length} validated record(s) to IndexedDB.`, 'success');
    onComplete();
  });
}

// Legacy / Existing School Excel Sheet Column Mapper
async function renderLegacyMapperWorkflow(container, appContext, activeSession, classes, classSections, classExams) {
  const selectedClass = classes.find((c) => c.id === selClassId);
  const selectedSection = classSections.find((s) => s.id === selSectionId);
  const subjects = selClassId ? await getSubjectsForClass(selClassId) : [];
  const defaultExam = classExams[0];
  const examComps = selectedClass && defaultExam ? await getClassExamComponents(selectedClass.id, defaultExam.id) : [];

  container.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Import Existing / Legacy School Excel Marks Sheet</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>Upload an existing Excel workbook, choose the worksheet, and map its columns to Student ID, Subject, and Components.</span>
          </div>
        </div>
      </div>

      <div class="form-grid-4" style="margin-bottom:14px;">
        <div class="field">
          <label for="leg-cls">Class</label>
          <select id="leg-cls">
            ${classes.map((c) => `<option value="${c.id}" ${c.id === selClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="leg-sec">Section</label>
          <select id="leg-sec">
            ${classSections.map((s) => `<option value="${s.id}" ${s.id === selSectionId ? 'selected' : ''}>Section ${escapeHtml(s.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="leg-exam">Examination Term</label>
          <select id="leg-exam">
            ${classExams.map((e) => `<option value="${e.id}">${escapeHtml(e.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="leg-sub">Target Subject (if single-subject sheet)</label>
          <select id="leg-sub">
            <option value="__FROM_COLUMN__">Use Subject Column From Excel</option>
            ${subjects.map((s) => `<option value="${s.id}">${escapeHtml(s.name)}</option>`).join('')}
          </select>
        </div>
      </div>

      <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap;">
        <input type="file" id="legacy-excel-input" accept=".xlsx,.xls,.csv" style="max-width:420px;" />
        <button type="button" class="btn btn-secondary" id="legacy-read-btn">Read Workbook</button>
      </div>
    </section>

    <div id="legacy-mapper-area"></div>
    <div id="legacy-preview-mount"></div>
  `;

  container.querySelector('#leg-cls')?.addEventListener('change', (e) => {
    selClassId = e.target.value;
    selSectionId = '';
    legacyWorkbookState = null;
    renderExcelImportModule(container.closest('#main-content'), appContext);
  });
  container.querySelector('#leg-sec')?.addEventListener('change', (e) => {
    selSectionId = e.target.value;
  });

  const renderMapperUI = () => {
    const area = container.querySelector('#legacy-mapper-area');
    if (!legacyWorkbookState) {
      area.innerHTML = '';
      return;
    }
    const { wb, sheetName, filename } = legacyWorkbookState;
    const matrix = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '' });
    const headers = (matrix[0] || []).map((h) => String(h).trim());
    const colOpts = `<option value="">— Not Mapped —</option>${headers
      .map((h, i) => `<option value="${i}">${escapeHtml(h || `Column ${i + 1}`)}</option>`)
      .join('')}`;

    area.innerHTML = `
      <section class="panel">
        <div class="panel-header">
          <h3 class="panel-title">Column Mapping — ${escapeHtml(filename)}</h3>
          <div class="field" style="min-width:200px;">
            <select id="leg-sheet-sel" class="select-compact">
              ${wb.SheetNames.map((n) => `<option value="${escapeHtml(n)}" ${n === sheetName ? 'selected' : ''}>Worksheet: ${escapeHtml(n)}</option>`).join('')}
            </select>
          </div>
        </div>

        <div class="form-grid-3" style="margin-bottom:14px;">
          <div class="field">
            <label for="map-student-id">Student ID Column *</label>
            <select id="map-student-id">${colOpts}</select>
          </div>
          <div class="field">
            <label for="map-subject-col">Subject Column (optional)</label>
            <select id="map-subject-col">${colOpts}</select>
          </div>
          ${examComps
            .map(
              (c) => `
            <div class="field">
              <label for="map-comp-${c.componentId}">${escapeHtml(c.name)} (Max ${c.sampleMaxMarks})</label>
              <select class="map-comp-sel" id="map-comp-${c.componentId}" data-comp-id="${c.componentId}">${colOpts}</select>
            </div>`
            )
            .join('')}
        </div>

        <div style="display:flex;justify-content:flex-end;">
          <button type="button" class="btn btn-primary btn-sm" id="leg-validate-btn">Validate Mapped Marks</button>
        </div>
      </section>
    `;

    area.querySelector('#leg-sheet-sel')?.addEventListener('change', (e) => {
      legacyWorkbookState.sheetName = e.target.value;
      renderMapperUI();
    });

    area.querySelector('#leg-validate-btn')?.addEventListener('click', async () => {
      const idCol = area.querySelector('#map-student-id').value;
      if (idCol === '') {
        showToast('Map the Student ID column first.', 'error');
        return;
      }
      const subCol = area.querySelector('#map-subject-col').value;
      const fixedSubId = container.querySelector('#leg-sub').value;
      const targetExamId = container.querySelector('#leg-exam').value;
      const targetExam = classExams.find((e) => e.id === targetExamId);
      const compMappings = [];
      area.querySelectorAll('.map-comp-sel').forEach((sel) => {
        if (sel.value !== '') {
          compMappings.push({ componentId: sel.dataset.compId, colIndex: Number(sel.value) });
        }
      });
      if (compMappings.length === 0) {
        showToast('Map at least one examination component column.', 'error');
        return;
      }

      const [students, allSC, existingMarks, allComps] = await Promise.all([
        getEnrolledStudents(activeSession.id, selectedClass.id, selectedSection.id),
        getAll('subjectComponents'),
        getAll('studentMarks'),
        getAll('components'),
      ]);
      const stById = new Map(students.map((s) => [s.studentId.toLowerCase(), s]));
      const subByName = new Map(subjects.map((s) => [s.name.toLowerCase(), s]));
      const subById = new Map(subjects.map((s) => [s.id, s]));
      const compMap = new Map(allComps.map((c) => [c.id, c]));
      const existingMap = new Map(existingMarks.map((m) => [m.id, m]));
      const scMap = new Map(
        allSC
          .filter((sc) => sc.classId === selectedClass.id && sc.examId === targetExamId && sc.active !== false)
          .map((sc) => [`${sc.subjectId}__${sc.componentId}`, sc])
      );

      const errors = [];
      const validRecords = [];
      let validRows = 0;
      let invalidRows = 0;
      let newCount = 0;
      let existingCount = 0;

      matrix.slice(1).forEach((rowArr, idx) => {
        const excelRow = idx + 2;
        if (rowArr.every((v) => String(v ?? '').trim() === '')) return;
        const rawKey = String(rowArr[Number(idCol)] ?? '').trim();
        const student = stById.get(rawKey.toLowerCase());
        if (!student) {
          errors.push(`Row ${excelRow}: Student ID "${rawKey}" not found in ${selectedClass.name} — Section ${selectedSection.name}.`);
          invalidRows++;
          return;
        }
        let sub = null;
        if (fixedSubId !== '__FROM_COLUMN__') {
          sub = subById.get(fixedSubId);
        } else if (subCol !== '') {
          sub = subByName.get(String(rowArr[Number(subCol)] ?? '').trim().toLowerCase());
        }
        if (!sub) {
          errors.push(`Row ${excelRow}: Could not determine valid subject.`);
          invalidRows++;
          return;
        }

        let rowErr = false;
        const rowRecs = [];
        for (const cm of compMappings) {
          const sc = scMap.get(`${sub.id}__${cm.componentId}`);
          if (!sc) continue;
          const parsed = parseMarkInput(rowArr[cm.colIndex], sc.maxMarks);
          if (parsed.status === 'invalid') {
            errors.push(`Row ${excelRow} (${student.name}): ${parsed.error}`);
            rowErr = true;
            continue;
          }
          if (parsed.status === 'not_entered') continue;
          const markId = `${activeSession.id}__${targetExamId}__${student.studentId}__${sub.id}__${cm.componentId}`;
          const prev = existingMap.get(markId);
          const isExisting = !!(prev && prev.status !== 'not_entered');
          rowRecs.push({
            isExisting,
            studentName: student.name,
            subjectName: sub.name,
            examName: targetExam?.name || targetExamId,
            componentName: compMap.get(cm.componentId)?.name || cm.componentId,
            maxMarks: sc.maxMarks,
            previousDisplay: prev ? (prev.status === 'entered' ? String(prev.marks) : prev.status.toUpperCase()) : '—',
            record: {
              id: markId,
              sessionId: activeSession.id,
              classId: selectedClass.id,
              examId: targetExamId,
              studentId: student.studentId,
              subjectId: sub.id,
              componentId: cm.componentId,
              status: parsed.status,
              marks: parsed.marks,
              updatedAt: new Date().toISOString(),
            },
          });
        }
        if (rowErr) invalidRows++;
        else {
          validRows++;
          for (const r of rowRecs) {
            if (r.isExisting) existingCount++;
            else newCount++;
            validRecords.push(r);
          }
        }
      });

      const preview = {
        templateType: 'Scholastic Areas',
        filename,
        session: activeSession,
        cls: selectedClass,
        section: selectedSection,
        exam: targetExam,
        totalRows: validRows + invalidRows,
        validRows,
        invalidRows,
        duplicateRows: 0,
        newCount,
        existingCount,
        validRecords,
        errors,
        warnings: [],
      };
      renderImportPreview(container.querySelector('#legacy-preview-mount'), preview, appContext, () => {
        legacyWorkbookState = null;
        renderExcelImportModule(container.closest('#main-content'), appContext);
      });
    });
  };

  container.querySelector('#legacy-read-btn')?.addEventListener('click', async () => {
    const file = container.querySelector('#legacy-excel-input')?.files?.[0];
    if (!file) {
      showToast('Select an Excel file first.', 'warning');
      return;
    }
    const ab = await file.arrayBuffer();
    const wb = XLSX.read(ab, { type: 'array' });
    legacyWorkbookState = { wb, sheetName: wb.SheetNames[0], filename: file.name };
    renderMapperUI();
  });

  if (legacyWorkbookState) renderMapperUI();
}

function renderImportHistoryTab(container, history) {
  const sorted = [...history].sort((a, b) => String(b.importedAt || '').localeCompare(String(a.importedAt || '')));
  if (sorted.length === 0) {
    container.innerHTML = `
      <div class="empty-state">
        <h3>No Import History Yet</h3>
        <p>Uploaded Excel marks and Co-Scholastic attendance imports will be logged here for auditing.</p>
      </div>
    `;
    return;
  }
  container.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <h3 class="panel-title">Excel Import Audit Log (${sorted.length})</h3>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Import Date</th>
              <th>Filename</th>
              <th>Template Type</th>
              <th>Session</th>
              <th>Class / Section</th>
              <th class="num">Total</th>
              <th class="num">Saved</th>
              <th class="num">Failed</th>
              <th>Status</th>
            </tr>
          </thead>
          <tbody>
            ${sorted
              .map(
                (h) => `
              <tr>
                <td class="text-mono">${formatDateTime(h.importedAt)}</td>
                <td><strong>${escapeHtml(h.filename)}</strong></td>
                <td>${escapeHtml(h.templateType)}</td>
                <td class="text-mono">${escapeHtml(h.sessionName || '—')}</td>
                <td>${escapeHtml(h.classSection || '—')}</td>
                <td class="num text-mono">${h.totalRecords}</td>
                <td class="num text-mono">${h.successfulRecords}</td>
                <td class="num text-mono">${h.failedRecords}</td>
                <td>
                  <span class="status-text ${h.status === 'Success' ? 'status-ok' : 'status-warn'}">
                    ${escapeHtml(h.status)}
                  </span>
                </td>
              </tr>`
              )
              .join('')}
          </tbody>
        </table>
      </div>
    </section>
  `;
}
