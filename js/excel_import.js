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

  const scopeDisplay =
    preview.scopeLabel ||
    `${preview.cls?.name || 'All Classes'} / ${preview.section ? `Section ${preview.section.name}` : 'All Sections'}${preview.exam ? ` · ${preview.exam.name}` : ''}`;

  const uniqueSubjects =
    preview.templateType === 'Scholastic Areas'
      ? [...new Set(preview.validRecords.map((r) => r.subjectName).filter(Boolean))]
      : [];

  mount.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Import Validation Preview — ${escapeHtml(preview.templateType)}</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>File: ${escapeHtml(preview.filename)}</span>
            <span aria-hidden="true">·</span>
            <span>${escapeHtml(scopeDisplay)}</span>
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
        ${
          preview.templateType === 'Scholastic Areas' && uniqueSubjects.length > 0
            ? `<div style="display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;margin-bottom:8px;">
                 <div class="meta-row" style="font-size:12.5px;">
                   <span>Showing <strong id="preview-visible-count">${preview.validRecords.length}</strong> of <strong>${preview.validRecords.length}</strong> mark entries across <strong>${uniqueSubjects.length}</strong> subject(s)</span>
                 </div>
                 <div class="field" style="min-width:220px;">
                   <select id="preview-subject-filter" class="select-compact">
                     <option value="__ALL__">All Subjects (${preview.validRecords.length})</option>
                     ${uniqueSubjects
                       .map((sub) => {
                         const cnt = preview.validRecords.filter((r) => r.subjectName === sub).length;
                         return `<option value="${escapeHtml(sub)}">${escapeHtml(sub)} (${cnt})</option>`;
                       })
                       .join('')}
                   </select>
                 </div>
               </div>`
            : ''
        }
        <div class="table-wrap" style="max-height:420px;overflow-y:auto;margin-bottom:16px;">
          <table class="data-table compact">
            <thead>
              ${
                preview.templateType === 'Scholastic Areas'
                  ? `<tr><th>Student</th>${preview.isMultiScope ? '<th>Class / Sec</th>' : ''}<th>Subject</th><th>Term</th><th>Component</th><th class="num">New Value</th><th class="num">Previous</th><th>State</th></tr>`
                  : `<tr><th>Student ID</th><th>Student Name</th>${preview.isMultiScope ? '<th>Class / Sec</th><th>Term</th>' : ''}<th>Co-Scholastic &amp; Discipline</th><th>Attendance</th><th>Remarks</th><th>State</th></tr>`
              }
            </thead>
            <tbody id="preview-records-tbody">
              ${preview.validRecords
                .map((r) =>
                  preview.templateType === 'Scholastic Areas'
                    ? `<tr data-preview-sub="${escapeHtml(r.subjectName)}">
                         <td>${escapeHtml(r.studentName)}</td>
                         ${preview.isMultiScope ? `<td>${escapeHtml(r.className || '')}${r.sectionName ? ` / ${escapeHtml(r.sectionName)}` : ''}</td>` : ''}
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
                         ${preview.isMultiScope ? `<td>${escapeHtml(r.className || '')}${r.sectionName ? ` / ${escapeHtml(r.sectionName)}` : ''}</td><td>${escapeHtml(r.examName || '')}</td>` : ''}
                         <td class="text-mono" style="font-size:12px;">${escapeHtml(r.gradesPreview || `${Object.keys(r.gradeRecord?.grades || {}).length} grade(s)`)}</td>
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

  mount.querySelector('#preview-subject-filter')?.addEventListener('change', (e) => {
    const val = e.target.value;
    let visible = 0;
    mount.querySelectorAll('#preview-records-tbody tr').forEach((tr) => {
      const show = val === '__ALL__' || tr.dataset.previewSub === val;
      tr.style.display = show ? '' : 'none';
      if (show) visible++;
    });
    const cntEl = mount.querySelector('#preview-visible-count');
    if (cntEl) cntEl.textContent = String(visible);
  });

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
      classSection:
        preview.scopeLabel ||
        `${preview.cls?.name || 'All'} — Section ${preview.section?.name || 'All'}${preview.exam ? ` (${preview.exam.shortName || preview.exam.name})` : ''}`,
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
// Legacy / Custom Flexible Excel Sheet Importer & Standardized 3-Mode Pre-filled Master Template
async function downloadCustomLegacyMasterTemplate(
  activeSession,
  templateMode,
  { classId = '', sectionId = '', examId = '', onlyPart = 'subjects_only' } = {}
) {
  if (!activeSession) {
    showToast('No active academic session selected.', 'error');
    return;
  }

  const [classes, sections, exams, subjects, classSubjects, components, subjectComponents, students, enrollments, reportFields] =
    await Promise.all([
      getAll('classes'),
      getAll('sections'),
      getAll('examinations'),
      getAll('subjects'),
      getAll('classSubjects'),
      getAll('components'),
      getAll('subjectComponents'),
      getAll('students'),
      getAll('enrollments'),
      getAll('reportFields'),
    ]);

  const sortedClasses = sortByOrder(classes);
  const sortedSections = sortByOrder(sections);
  const sortedExams = sortByOrder(exams.filter((e) => e.isActive !== false));
  const activeReportFields = sortByOrder(reportFields.filter((f) => f.active !== false));
  const coScholasticFields = activeReportFields.filter((f) => f.group !== 'discipline');
  const disciplineFields = activeReportFields.filter((f) => f.group === 'discipline');
  const allGradeFields = [...coScholasticFields, ...disciplineFields];
  const subjectMap = new Map(subjects.map((s) => [s.id, s]));
  const compMap = new Map(components.map((c) => [c.id, c]));
  const studentMap = new Map(students.map((s) => [s.studentId, s]));
  const classMap = new Map(sortedClasses.map((c) => [c.id, c]));
  const sectionMap = new Map(sortedSections.map((s) => [s.id, s]));

  const isFiltered = templateMode !== 'all_term_wise';
  const includeScholastic = templateMode !== 'selected_only' || onlyPart === 'subjects_only';
  const includeCoScholastic = templateMode !== 'selected_only' || onlyPart === 'coscholastic_only';

  const targetClasses =
    isFiltered && classId
      ? sortedClasses.filter((c) => c.id === classId)
      : sortedClasses;

  const entryHeaders = [
    'Class',
    'Section',
    'Examination',
    'Student ID',
    'Roll No',
    'Student Name',
    'Subject',
    'Component',
    'Max Marks',
    'Marks Obtained',
  ];
  const entryRows = [entryHeaders];
  const coSchHeaders = [
    'Class',
    'Section',
    'Examination',
    'Student ID',
    'Roll No',
    'Student Name',
    ...allGradeFields.map((f) => f.name),
    'Total Working Days',
    'Attend Days',
    'Remarks',
  ];
  const coSchRows = [coSchHeaders];

  for (const cls of targetClasses) {
    const clsSections =
      isFiltered && sectionId
        ? sortedSections.filter((s) => s.classId === cls.id && s.id === sectionId)
        : sortedSections.filter((s) => s.classId === cls.id);

    const clsExams = sortedExams.filter(
      (e) =>
        Array.isArray(e.classIds) &&
        e.classIds.includes(cls.id) &&
        (!isFiltered || !examId || e.id === examId)
    );

    const clsSubjects = sortByOrder(classSubjects.filter((cs) => cs.classId === cls.id && cs.active !== false))
      .map((cs) => subjectMap.get(cs.subjectId))
      .filter(Boolean);

    for (const sec of clsSections) {
      const secEnrollments = enrollments
        .filter((e) => e.sessionId === activeSession.id && e.classId === cls.id && e.sectionId === sec.id)
        .map((e) => ({ enr: e, st: studentMap.get(e.studentId) }))
        .filter((item) => item.st && item.st.status === 'Active')
        .sort((a, b) => Number(a.enr.rollNumber) - Number(b.enr.rollNumber));

      for (const exam of clsExams) {
        for (const { enr, st } of secEnrollments) {
          if (includeCoScholastic) {
            coSchRows.push([
              cls.name,
              sec.name,
              exam.name,
              st.studentId,
              enr.rollNumber,
              st.name,
              ...allGradeFields.map(() => ''),
              '',
              '',
              '',
            ]);
          }
          if (includeScholastic) {
            for (const sub of clsSubjects) {
              const activeSCs = sortByOrder(
                subjectComponents
                  .filter(
                    (sc) =>
                      sc.classId === cls.id &&
                      sc.examId === exam.id &&
                      sc.subjectId === sub.id &&
                      sc.active !== false
                  )
                  .map((sc) => ({ ...sc, comp: compMap.get(sc.componentId) }))
                  .filter((sc) => sc.comp)
              );
              for (const sc of activeSCs) {
                entryRows.push([
                  cls.name,
                  sec.name,
                  exam.name,
                  st.studentId,
                  enr.rollNumber,
                  st.name,
                  sub.name,
                  sc.comp.name,
                  sc.maxMarks,
                  '',
                ]);
              }
            }
          }
        }
      }
    }
  }

  if ((includeScholastic && entryRows.length <= 1) && (includeCoScholastic && coSchRows.length <= 1)) {
    showToast('No active enrolled students / subjects / components found for the selected scope.', 'warning', 4500);
    return;
  }

  const wb = XLSX.utils.book_new();

  // 1. Instructions & Reference Data Worksheet
  const instRows = [
    ['CUSTOM / LEGACY MASTER MARKS IMPORT TEMPLATE'],
    ['Academic Session', activeSession.name],
    ['Generated At', new Date().toLocaleString()],
    [],
    ['INSTRUCTIONS FOR DATA ENTRY'],
    ['1. Do NOT rename, reorder, or delete columns in the "Marks_Entry" worksheet.'],
    ['2. Pre-filled fields (Class, Section, Examination, Student ID, Roll No, Student Name, Subject, Component, Max Marks) are validated against system data.'],
    ['3. Enter marks ONLY in the "Marks Obtained" column.'],
    ['4. In "Marks_Entry", enter marks ONLY in "Marks Obtained" (0..Max Marks, "AB", "EX", or blank).'],
    ['5. In "CoScholastic_Discipline", enter 3-point grades (A, B, C) for Co-Scholastic & Discipline Areas, plus Attendance and Remarks per Term (Term 1, Term 2).'],
    ['6. Do NOT add duplicate rows for the same Student + Examination (+ Subject + Component).'],
    [],
    ['SYSTEM REFERENCE: CLASSES & SECTIONS'],
    ['Class', 'Sections'],
  ];
  for (const cls of sortedClasses) {
    const secNames = sortedSections
      .filter((s) => s.classId === cls.id)
      .map((s) => s.name)
      .join(', ');
    instRows.push([cls.name, secNames || '—']);
  }

  instRows.push([], ['SYSTEM REFERENCE: EXAMINATIONS'], ['Examination', 'Short Name', 'Applicable Classes']);
  for (const ex of sortedExams) {
    const clsNames = (ex.classIds || []).map((cid) => classMap.get(cid)?.name).filter(Boolean).join(', ');
    instRows.push([ex.name, ex.shortName || ex.name, clsNames || '—']);
  }

  instRows.push(
    [],
    ['SYSTEM REFERENCE: SUBJECTS & COMPONENTS'],
    ['Class', 'Examination', 'Subject', 'Component', 'Max Marks']
  );
  for (const cls of targetClasses) {
    const clsExams = sortedExams.filter((e) => Array.isArray(e.classIds) && e.classIds.includes(cls.id));
    const clsSubjects = sortByOrder(classSubjects.filter((cs) => cs.classId === cls.id && cs.active !== false))
      .map((cs) => subjectMap.get(cs.subjectId))
      .filter(Boolean);
    for (const ex of clsExams) {
      for (const sub of clsSubjects) {
        const activeSCs = sortByOrder(
          subjectComponents
            .filter((sc) => sc.classId === cls.id && sc.examId === ex.id && sc.subjectId === sub.id && sc.active !== false)
            .map((sc) => ({ ...sc, comp: compMap.get(sc.componentId) }))
            .filter((sc) => sc.comp)
        );
        for (const sc of activeSCs) {
          instRows.push([cls.name, ex.name, sub.name, sc.comp.name, sc.maxMarks]);
        }
      }
    }
  }

  instRows.push(
    [],
    ['SYSTEM REFERENCE: CO-SCHOLASTIC & DISCIPLINE AREAS (3-POINT SCALE)'],
    ['Group', 'Area Name', 'Allowed Grades']
  );
  for (const f of allGradeFields) {
    instRows.push([
      f.group === 'discipline' ? 'Discipline' : 'Co-Scholastic',
      f.name,
      (f.scale || ['A', 'B', 'C']).join(', '),
    ]);
  }

  const wsInst = XLSX.utils.aoa_to_sheet(instRows);
  wsInst['!cols'] = [{ wch: 24 }, { wch: 24 }, { wch: 24 }, { wch: 20 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, wsInst, 'Instructions');

  // 2. Marks_Entry Worksheet (if included)
  if (includeScholastic && entryRows.length > 1) {
    const wsEntry = XLSX.utils.aoa_to_sheet(entryRows);
    wsEntry['!cols'] = [
      { wch: 14 },
      { wch: 10 },
      { wch: 16 },
      { wch: 18 },
      { wch: 10 },
      { wch: 24 },
      { wch: 20 },
      { wch: 18 },
      { wch: 11 },
      { wch: 16 },
    ];
    XLSX.utils.book_append_sheet(wb, wsEntry, 'Marks_Entry');
  }

  // 3. CoScholastic_Discipline Worksheet (if included)
  if (includeCoScholastic && coSchRows.length > 1) {
    const wsCoSch = XLSX.utils.aoa_to_sheet(coSchRows);
    wsCoSch['!cols'] = [
      { wch: 14 },
      { wch: 10 },
      { wch: 16 },
      { wch: 18 },
      { wch: 10 },
      { wch: 24 },
      ...allGradeFields.map(() => ({ wch: 22 })),
      { wch: 18 },
      { wch: 14 },
      { wch: 26 },
    ];
    XLSX.utils.book_append_sheet(wb, wsCoSch, 'CoScholastic_Discipline');
  }

  // 4. _TemplateMeta Worksheet
  const meta = {
    templateKind: 'CustomLegacyMaster',
    version: 3,
    templateMode,
    onlyPart: templateMode === 'selected_only' ? onlyPart : null,
    includeScholastic,
    includeCoScholastic,
    sessionId: activeSession.id,
    sessionName: activeSession.name,
    expectedHeaders: includeScholastic ? entryHeaders : null,
    coScholasticHeaders: includeCoScholastic ? coSchHeaders : null,
    generatedAt: new Date().toISOString(),
  };
  const wsMeta = XLSX.utils.aoa_to_sheet([['TEMPLATE_META_JSON'], [JSON.stringify(meta)]]);
  XLSX.utils.book_append_sheet(wb, wsMeta, '_TemplateMeta');

  const partLabel =
    templateMode === 'all_term_wise'
      ? 'All_Classes_TermWise'
      : (classId ? sanitizeFilename(classMap.get(classId)?.name || 'Class') : 'AllClasses') +
        (sectionId ? `_Sec_${sanitizeFilename(sectionMap.get(sectionId)?.name || '')}` : '') +
        (examId ? `_${sanitizeFilename(sortedExams.find((e) => e.id === examId)?.shortName || 'Term')}` : '_AllTerms') +
        (templateMode === 'selected_only' ? `_${onlyPart}` : '');
  const filename = `Custom_Master_Template_${sanitizeFilename(activeSession.name)}_${partLabel}.xlsx`;
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  downloadBlob(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), filename);
  showToast(
    `Downloaded template (${includeScholastic ? `${entryRows.length - 1} scholastic` : ''}${includeScholastic && includeCoScholastic ? ', ' : ''}${includeCoScholastic ? `${coSchRows.length - 1} co-scholastic/discipline` : ''} rows).`,
    'success'
  );
}

/**
 * Auto-validates a standardized Custom Master workbook (Marks_Entry and/or CoScholastic_Discipline)
 * in a single pass so large term-wise data can be imported with one click.
 */
async function validateCustomMasterWorkbook(wb, filename, activeSession, refs) {
  const { classes, allSections, allExams, allSubjects, allComponents, activeReportFields } = refs;
  const meta = readTemplateMeta(wb);
  if (meta?.templateKind === 'CustomLegacyMaster' && meta.sessionId && meta.sessionId !== activeSession.id) {
    return {
      fatalError: `Template belongs to session "${meta.sessionName || meta.sessionId}", which does not match active session "${activeSession.name}".`,
      filename,
    };
  }

  const hasMarksSheet = wb.SheetNames.includes('Marks_Entry');
  const hasCoSchSheet = wb.SheetNames.includes('CoScholastic_Discipline');
  if (!hasMarksSheet && !hasCoSchSheet) {
    return null; // Not a standardized multi-tab master workbook; fall back to column mapper
  }

  const [students, enrollments, allCS, allSC, existingMarks, existingGrades, existingAtt] = await Promise.all([
    getAll('students'),
    getAll('enrollments'),
    getAll('classSubjects'),
    getAll('subjectComponents'),
    getAll('studentMarks'),
    getAll('studentGrades'),
    getAll('studentAttendance'),
  ]);

  const classByName = new Map(classes.map((c) => [c.name.trim().toLowerCase(), c]));
  const sectionByClassAndName = new Map(
    allSections.map((s) => [`${s.classId}__${s.name.trim().toLowerCase()}`, s])
  );
  const examByName = new Map();
  for (const e of allExams) {
    if (e.isActive === false) continue;
    examByName.set(e.name.trim().toLowerCase(), e);
    if (e.shortName) examByName.set(e.shortName.trim().toLowerCase(), e);
  }
  const subByName = new Map();
  for (const s of allSubjects) {
    subByName.set(s.name.trim().toLowerCase(), s);
    if (s.code) subByName.set(s.code.trim().toLowerCase(), s);
  }
  const compByName = new Map();
  for (const c of allComponents) {
    compByName.set(c.name.trim().toLowerCase(), c);
    if (c.shortName) compByName.set(c.shortName.trim().toLowerCase(), c);
  }
  const stById = new Map(students.map((s) => [s.studentId.trim().toLowerCase(), s]));
  const enrByStudentSession = new Map(
    enrollments.filter((e) => e.sessionId === activeSession.id).map((e) => [e.studentId, e])
  );
  const activeClassSubjectSet = new Set(
    allCS.filter((cs) => cs.active !== false).map((cs) => `${cs.classId}__${cs.subjectId}`)
  );
  const scMap = new Map(
    allSC
      .filter((sc) => sc.active !== false)
      .map((sc) => [`${sc.classId}__${sc.examId}__${sc.subjectId}__${sc.componentId}`, sc])
  );
  const existingMarkMap = new Map(existingMarks.map((m) => [m.id, m]));
  const gradeMap = new Map(existingGrades.map((g) => [g.id, g]));
  const attMap = new Map(existingAtt.map((a) => [a.id, a]));

  const errors = [];
  const touchedClasses = new Set();
  const touchedExams = new Set();
  let totalRows = 0;
  let validRows = 0;
  let invalidRows = 0;
  let duplicateRows = 0;
  let newCount = 0;
  let existingCount = 0;

  const validateStudentRow = (sheetLabel, excelRow, rowArr, colIdx) => {
    const rawCls = String(rowArr[colIdx.cls] ?? '').trim();
    const cls = classByName.get(rawCls.toLowerCase());
    if (!cls) {
      errors.push(`[${sheetLabel}] Row ${excelRow}: Unknown Class "${rawCls}".`);
      return null;
    }
    const rawSec = String(rowArr[colIdx.sec] ?? '').trim();
    const sec = sectionByClassAndName.get(`${cls.id}__${rawSec.toLowerCase()}`);
    if (!sec) {
      errors.push(`[${sheetLabel}] Row ${excelRow}: Section "${rawSec}" does not exist in Class "${cls.name}".`);
      return null;
    }
    const rawExam = String(rowArr[colIdx.exam] ?? '').trim();
    const exam = examByName.get(rawExam.toLowerCase());
    if (!exam || !Array.isArray(exam.classIds) || !exam.classIds.includes(cls.id)) {
      errors.push(`[${sheetLabel}] Row ${excelRow}: Examination "${rawExam}" is not configured for Class "${cls.name}".`);
      return null;
    }
    const rawSid = String(rowArr[colIdx.sid] ?? '').trim();
    const student = stById.get(rawSid.toLowerCase());
    if (!student) {
      errors.push(`[${sheetLabel}] Row ${excelRow}: Student ID "${rawSid}" does not exist.`);
      return null;
    }
    if (student.status !== 'Active') {
      errors.push(`[${sheetLabel}] Row ${excelRow}: Student "${student.name}" (${student.studentId}) is ${student.status}.`);
      return null;
    }
    const enr = enrByStudentSession.get(student.studentId);
    if (!enr || enr.classId !== cls.id || enr.sectionId !== sec.id) {
      errors.push(
        `[${sheetLabel}] Row ${excelRow}: Student "${student.name}" (${student.studentId}) is not enrolled in ${cls.name} — Section ${sec.name}.`
      );
      return null;
    }
    if (colIdx.name >= 0) {
      const rawName = String(rowArr[colIdx.name] ?? '').trim();
      if (rawName && rawName.toLowerCase() !== student.name.trim().toLowerCase()) {
        errors.push(`[${sheetLabel}] Row ${excelRow}: Student Name mismatch for ${student.studentId} (Excel: "${rawName}", System: "${student.name}").`);
        return null;
      }
    }
    if (colIdx.roll >= 0) {
      const rawRoll = String(rowArr[colIdx.roll] ?? '').trim();
      if (rawRoll && rawRoll !== String(enr.rollNumber).trim()) {
        errors.push(`[${sheetLabel}] Row ${excelRow}: Roll No mismatch for ${student.studentId} (Excel: "${rawRoll}", System: "${enr.rollNumber}").`);
        return null;
      }
    }
    return { cls, sec, exam, student, enr };
  };

  // 1. Validate Marks_Entry
  const scholasticRecords = [];
  if (hasMarksSheet) {
    const matrix = XLSX.utils.sheet_to_json(wb.Sheets['Marks_Entry'], { header: 1, defval: '' });
    const hdrs = (matrix[0] || []).map((h) => String(h).trim());
    const idx = (name) => hdrs.findIndex((h) => h.toLowerCase() === name.toLowerCase());
    const colIdx = {
      cls: idx('Class'),
      sec: idx('Section'),
      exam: idx('Examination'),
      sid: idx('Student ID'),
      roll: idx('Roll No'),
      name: idx('Student Name'),
      sub: idx('Subject'),
      comp: idx('Component'),
      max: idx('Max Marks'),
      marks: idx('Marks Obtained'),
    };
    const required = ['cls', 'sec', 'exam', 'sid', 'sub', 'comp', 'marks'];
    if (required.some((k) => colIdx[k] < 0)) {
      return {
        fatalError: 'Marks_Entry worksheet is missing one or more required columns (Class, Section, Examination, Student ID, Subject, Component, Marks Obtained).',
        filename,
      };
    }

    const seenMarkKeys = new Map();
    matrix.slice(1).forEach((rowArr, i) => {
      const excelRow = i + 2;
      if (rowArr.every((v) => String(v ?? '').trim() === '')) return;
      totalRows++;

      const base = validateStudentRow('Marks_Entry', excelRow, rowArr, colIdx);
      if (!base) {
        invalidRows++;
        return;
      }
      const { cls, sec, exam, student } = base;

      const rawSub = String(rowArr[colIdx.sub] ?? '').trim();
      const sub = subByName.get(rawSub.toLowerCase());
      if (!sub || !activeClassSubjectSet.has(`${cls.id}__${sub.id}`)) {
        errors.push(`[Marks_Entry] Row ${excelRow}: Subject "${rawSub}" is not assigned to Class "${cls.name}".`);
        invalidRows++;
        return;
      }

      const rawComp = String(rowArr[colIdx.comp] ?? '').trim();
      const comp = compByName.get(rawComp.toLowerCase());
      const sc = comp ? scMap.get(`${cls.id}__${exam.id}__${sub.id}__${comp.id}`) : null;
      if (!comp || !sc) {
        errors.push(`[Marks_Entry] Row ${excelRow}: Component "${rawComp}" is not active for ${cls.name} / ${exam.name} / ${sub.name}.`);
        invalidRows++;
        return;
      }

      if (colIdx.max >= 0) {
        const rawMax = String(rowArr[colIdx.max] ?? '').trim();
        if (rawMax !== '' && Number(rawMax) !== Number(sc.maxMarks)) {
          errors.push(`[Marks_Entry] Row ${excelRow}: Max Marks mismatch for ${sub.name} (${comp.name}): Excel has "${rawMax}", system expects ${sc.maxMarks}.`);
          invalidRows++;
          return;
        }
      }

      const parsed = parseMarkInput(rowArr[colIdx.marks], sc.maxMarks);
      if (parsed.status === 'invalid') {
        errors.push(`[Marks_Entry] Row ${excelRow} (${student.name} · ${sub.name} · ${comp.name}): ${parsed.error}`);
        invalidRows++;
        return;
      }
      if (parsed.status === 'not_entered') {
        return;
      }

      const markId = `${activeSession.id}__${exam.id}__${student.studentId}__${sub.id}__${comp.id}`;
      if (seenMarkKeys.has(markId)) {
        errors.push(`[Marks_Entry] Row ${excelRow}: Duplicate entry for ${student.studentId} / ${exam.name} / ${sub.name} / ${comp.name} (first at Row ${seenMarkKeys.get(markId)}).`);
        duplicateRows++;
        invalidRows++;
        return;
      }
      seenMarkKeys.set(markId, excelRow);

      const prev = existingMarkMap.get(markId);
      const isExisting = !!(prev && prev.status !== 'not_entered');
      if (isExisting) existingCount++;
      else newCount++;
      validRows++;
      touchedClasses.add(cls.name);
      touchedExams.add(exam.name);

      scholasticRecords.push({
        isExisting,
        className: cls.name,
        sectionName: sec.name,
        studentName: student.name,
        subjectName: sub.name,
        examName: exam.name,
        componentName: comp.name,
        maxMarks: sc.maxMarks,
        previousDisplay: prev ? (prev.status === 'entered' ? String(prev.marks) : prev.status.toUpperCase()) : '—',
        record: {
          id: markId,
          sessionId: activeSession.id,
          classId: cls.id,
          examId: exam.id,
          studentId: student.studentId,
          subjectId: sub.id,
          componentId: comp.id,
          status: parsed.status,
          marks: parsed.marks,
          updatedAt: new Date().toISOString(),
        },
      });
    });
  }

  // 2. Validate CoScholastic_Discipline
  const coScholasticRecords = [];
  if (hasCoSchSheet) {
    const matrix = XLSX.utils.sheet_to_json(wb.Sheets['CoScholastic_Discipline'], { header: 1, defval: '' });
    const hdrs = (matrix[0] || []).map((h) => String(h).trim());
    const idx = (name) => hdrs.findIndex((h) => h.toLowerCase() === name.toLowerCase());
    const colIdx = {
      cls: idx('Class'),
      sec: idx('Section'),
      exam: idx('Examination'),
      sid: idx('Student ID'),
      roll: idx('Roll No'),
      name: idx('Student Name'),
      workDays: idx('Total Working Days'),
      attendDays: idx('Attend Days'),
      remarks: idx('Remarks'),
    };
    if (colIdx.cls < 0 || colIdx.sec < 0 || colIdx.exam < 0 || colIdx.sid < 0) {
      return {
        fatalError: 'CoScholastic_Discipline worksheet is missing required columns (Class, Section, Examination, Student ID).',
        filename,
      };
    }

    const fieldCols = [];
    const fieldByHeader = new Map(activeReportFields.map((f) => [f.name.trim().toLowerCase(), f]));
    hdrs.forEach((h, i) => {
      const f = fieldByHeader.get(h.toLowerCase());
      if (f) fieldCols.push({ colIndex: i, field: f });
    });

    const seenCoKeys = new Map();
    matrix.slice(1).forEach((rowArr, i) => {
      const excelRow = i + 2;
      if (rowArr.every((v) => String(v ?? '').trim() === '')) return;
      totalRows++;

      const base = validateStudentRow('CoScholastic_Discipline', excelRow, rowArr, colIdx);
      if (!base) {
        invalidRows++;
        return;
      }
      const { cls, sec, exam, student } = base;

      const recId = `${activeSession.id}__${exam.id}__${student.studentId}`;
      if (seenCoKeys.has(recId)) {
        errors.push(`[CoScholastic_Discipline] Row ${excelRow}: Duplicate entry for ${student.studentId} / ${exam.name} (first at Row ${seenCoKeys.get(recId)}).`);
        duplicateRows++;
        invalidRows++;
        return;
      }
      seenCoKeys.set(recId, excelRow);

      let rowErr = false;
      const grades = {};
      const gradeSummary = [];
      for (const fc of fieldCols) {
        const val = String(rowArr[fc.colIndex] ?? '').trim().toUpperCase();
        if (val === '') continue;
        const allowed = (fc.field.scale || ['A', 'B', 'C']).map((x) => x.toUpperCase());
        if (!allowed.includes(val)) {
          errors.push(`[CoScholastic_Discipline] Row ${excelRow} (${student.name} · ${exam.name}): Invalid grade "${val}" for "${fc.field.name}". Allowed: ${allowed.join(', ')}.`);
          rowErr = true;
        } else {
          grades[fc.field.id] = val;
          gradeSummary.push(`${fc.field.name}: ${val}`);
        }
      }

      let totalWorkingDays = null;
      let attendDays = null;
      if (colIdx.workDays >= 0 || colIdx.attendDays >= 0) {
        const rawTotal = colIdx.workDays >= 0 ? String(rowArr[colIdx.workDays] ?? '').trim() : '';
        const rawAttend = colIdx.attendDays >= 0 ? String(rowArr[colIdx.attendDays] ?? '').trim() : '';
        if (rawTotal !== '' || rawAttend !== '') {
          totalWorkingDays = Number(rawTotal);
          attendDays = Number(rawAttend);
          if (Number.isNaN(totalWorkingDays) || totalWorkingDays <= 0) {
            errors.push(`[CoScholastic_Discipline] Row ${excelRow} (${student.name} · ${exam.name}): Total Working Days must be greater than zero.`);
            rowErr = true;
          } else if (Number.isNaN(attendDays) || attendDays < 0) {
            errors.push(`[CoScholastic_Discipline] Row ${excelRow} (${student.name} · ${exam.name}): Attend Days cannot be negative or non-numeric.`);
            rowErr = true;
          } else if (attendDays > totalWorkingDays) {
            errors.push(`[CoScholastic_Discipline] Row ${excelRow} (${student.name} · ${exam.name}): Attend Days (${attendDays}) cannot exceed Total Working Days (${totalWorkingDays}).`);
            rowErr = true;
          }
        }
      }

      const remarks = colIdx.remarks >= 0 ? String(rowArr[colIdx.remarks] ?? '').trim() : '';
      if (rowErr) {
        invalidRows++;
        return;
      }
      if (Object.keys(grades).length === 0 && totalWorkingDays === null && !remarks) {
        return;
      }

      const hasPrev = gradeMap.has(recId) || attMap.has(recId);
      if (hasPrev) existingCount++;
      else newCount++;
      validRows++;
      touchedClasses.add(cls.name);
      touchedExams.add(exam.name);

      coScholasticRecords.push({
        isExisting: hasPrev,
        className: cls.name,
        sectionName: sec.name,
        examName: exam.name,
        studentName: student.name,
        studentId: student.studentId,
        gradesPreview: gradeSummary.length > 0 ? gradeSummary.join(', ') : '—',
        attendancePreview:
          totalWorkingDays !== null
            ? `${attendDays}/${totalWorkingDays} (${roundNumber((attendDays / totalWorkingDays) * 100, 2)}%)`
            : '—',
        gradeRecord: {
          id: recId,
          sessionId: activeSession.id,
          examId: exam.id,
          studentId: student.studentId,
          grades: { ...(gradeMap.get(recId)?.grades || {}), ...grades },
          remarks: remarks || gradeMap.get(recId)?.remarks || '',
          updatedAt: new Date().toISOString(),
        },
        attendanceRecord:
          totalWorkingDays !== null
            ? {
                id: recId,
                sessionId: activeSession.id,
                examId: exam.id,
                studentId: student.studentId,
                totalWorkingDays,
                attendDays,
                updatedAt: new Date().toISOString(),
              }
            : null,
      });
    });
  }

  return {
    isUnifiedMaster: true,
    filename,
    session: activeSession,
    scopeLabel:
      touchedClasses.size > 0
        ? `${[...touchedClasses].join(', ')} · ${[...touchedExams].join(', ')}`
        : activeSession.name,
    totalRows,
    validRows,
    invalidRows,
    duplicateRows,
    newCount,
    existingCount,
    scholasticRecords,
    coScholasticRecords,
    errors,
  };
}

function renderUnifiedMasterPreview(mount, unified, appContext, onComplete, onOpenMapper) {
  if (!mount || !unified) return;
  if (unified.fatalError) {
    mount.innerHTML = `
      <div class="notice notice-danger" style="display:block;">
        <strong>Import Rejected (${escapeHtml(unified.filename)}):</strong> ${escapeHtml(unified.fatalError)}
      </div>
    `;
    return;
  }

  const totalValid = unified.scholasticRecords.length + unified.coScholasticRecords.length;
  const uniqueSubjects = [...new Set(unified.scholasticRecords.map((r) => r.subjectName).filter(Boolean))];
  let activePreviewTab = unified.scholasticRecords.length > 0 ? 'scholastic' : 'coscholastic';

  mount.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">One-Click Workbook Validation Preview</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>File: ${escapeHtml(unified.filename)}</span>
            <span aria-hidden="true">·</span>
            <span>${escapeHtml(unified.scopeLabel)}</span>
          </div>
        </div>
        <button type="button" class="btn btn-ghost btn-xs" id="btn-switch-manual-mapper">Open Manual Column Mapper</button>
      </div>

      <div class="grid-4" style="margin-bottom:16px;">
        <div class="stat-card"><span class="stat-label">Scholastic Entries</span><span class="stat-value" style="color:var(--status-success);">${unified.scholasticRecords.length}</span><span class="stat-meta">${uniqueSubjects.length} subject(s)</span></div>
        <div class="stat-card"><span class="stat-label">Co-Scholastic &amp; Disc.</span><span class="stat-value" style="color:var(--status-success);">${unified.coScholasticRecords.length}</span><span class="stat-meta">Term-wise entries</span></div>
        <div class="stat-card"><span class="stat-label">Existing Conflicts</span><span class="stat-value" style="color:var(--status-warning);">${unified.existingCount}</span><span class="stat-meta">${unified.newCount} new entry(s)</span></div>
        <div class="stat-card"><span class="stat-label">Invalid / Duplicates</span><span class="stat-value" style="color:var(--status-danger);">${unified.invalidRows}</span><span class="stat-meta">${unified.duplicateRows} duplicate(s)</span></div>
      </div>

      ${
        unified.errors.length > 0
          ? `<div class="notice notice-danger" style="display:block;">
               <strong>Validation Errors (${unified.errors.length}):</strong>
               <ul style="margin:6px 0 0 18px;padding:0;font-size:12.5px;max-height:180px;overflow-y:auto;">
                 ${unified.errors.map((e) => `<li>${escapeHtml(e)}</li>`).join('')}
               </ul>
             </div>`
          : ''
      }

      ${
        unified.existingCount > 0
          ? `<div class="notice notice-warning" style="display:block;">
               <strong>Existing Records Detected (${unified.existingCount}):</strong>
               <div style="display:flex;gap:18px;margin-top:8px;flex-wrap:wrap;">
                 <label class="checkbox-row"><input type="radio" name="unified-overwrite-policy" value="skip" checked /><span>Skip existing records (Import new only)</span></label>
                 <label class="checkbox-row"><input type="radio" name="unified-overwrite-policy" value="update" /><span>Update existing records (Overwrite)</span></label>
               </div>
             </div>`
          : ''
      }

      ${
        totalValid > 0
          ? `
        <div class="tabs" role="tablist" style="margin-bottom:12px;">
          <button type="button" class="tab-btn ${activePreviewTab === 'scholastic' ? 'active' : ''}" data-uprev-tab="scholastic">Scholastic Marks (${unified.scholasticRecords.length})</button>
          <button type="button" class="tab-btn ${activePreviewTab === 'coscholastic' ? 'active' : ''}" data-uprev-tab="coscholastic">Co-Scholastic, Discipline &amp; Attendance (${unified.coScholasticRecords.length})</button>
        </div>

        <div id="uprev-scholastic" class="${activePreviewTab === 'scholastic' ? '' : 'hidden'}">
          ${
            uniqueSubjects.length > 0
              ? `<div style="display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;margin-bottom:8px;">
                   <span style="font-size:12.5px;">Showing <strong id="uprev-visible-cnt">${unified.scholasticRecords.length}</strong> of <strong>${unified.scholasticRecords.length}</strong> entries across <strong>${uniqueSubjects.length}</strong> subject(s)</span>
                   <select id="uprev-sub-filter" class="select-compact" style="min-width:220px;">
                     <option value="__ALL__">All Subjects (${unified.scholasticRecords.length})</option>
                     ${uniqueSubjects.map((s) => `<option value="${escapeHtml(s)}">${escapeHtml(s)} (${unified.scholasticRecords.filter((r) => r.subjectName === s).length})</option>`).join('')}
                   </select>
                 </div>`
              : ''
          }
          <div class="table-wrap" style="max-height:420px;overflow-y:auto;margin-bottom:16px;">
            <table class="data-table compact">
              <thead><tr><th>Student</th><th>Class / Sec</th><th>Term</th><th>Subject</th><th>Component</th><th class="num">Value</th><th class="num">Previous</th><th>State</th></tr></thead>
              <tbody id="uprev-scholastic-tbody">
                ${unified.scholasticRecords
                  .map(
                    (r) => `<tr data-uprev-sub="${escapeHtml(r.subjectName)}">
                      <td>${escapeHtml(r.studentName)}</td>
                      <td>${escapeHtml(r.className)} / ${escapeHtml(r.sectionName)}</td>
                      <td>${escapeHtml(r.examName)}</td>
                      <td>${escapeHtml(r.subjectName)}</td>
                      <td>${escapeHtml(r.componentName)} (/${r.maxMarks})</td>
                      <td class="num text-mono"><strong>${r.record.status === 'entered' ? r.record.marks : r.record.status.toUpperCase()}</strong></td>
                      <td class="num text-mono">${escapeHtml(r.previousDisplay)}</td>
                      <td>${r.isExisting ? '<span class="status-text status-warn">Existing</span>' : '<span class="status-text status-ok">New</span>'}</td>
                    </tr>`
                  )
                  .join('')}
              </tbody>
            </table>
          </div>
        </div>

        <div id="uprev-coscholastic" class="${activePreviewTab === 'coscholastic' ? '' : 'hidden'}">
          <div class="table-wrap" style="max-height:420px;overflow-y:auto;margin-bottom:16px;">
            <table class="data-table compact">
              <thead><tr><th>Student ID</th><th>Student Name</th><th>Class / Sec</th><th>Term</th><th>Co-Scholastic &amp; Discipline</th><th>Attendance</th><th>Remarks</th><th>State</th></tr></thead>
              <tbody>
                ${unified.coScholasticRecords
                  .map(
                    (r) => `<tr>
                      <td class="text-mono">${escapeHtml(r.studentId)}</td>
                      <td>${escapeHtml(r.studentName)}</td>
                      <td>${escapeHtml(r.className)} / ${escapeHtml(r.sectionName)}</td>
                      <td>${escapeHtml(r.examName)}</td>
                      <td class="text-mono" style="font-size:12px;">${escapeHtml(r.gradesPreview)}</td>
                      <td class="text-mono">${escapeHtml(r.attendancePreview)}</td>
                      <td>${escapeHtml(r.gradeRecord.remarks || '—')}</td>
                      <td>${r.isExisting ? '<span class="status-text status-warn">Existing</span>' : '<span class="status-text status-ok">New</span>'}</td>
                    </tr>`
                  )
                  .join('')}
              </tbody>
            </table>
          </div>
        </div>`
          : ''
      }

      <div style="display:flex;justify-content:flex-end;gap:10px;">
        <button type="button" class="btn btn-secondary" id="btn-cancel-unified">Cancel</button>
        <button type="button" class="btn btn-primary" id="btn-confirm-unified" ${totalValid === 0 ? 'disabled' : ''}>Import All Valid Records (${totalValid})</button>
      </div>
    </section>
  `;

  mount.querySelectorAll('[data-uprev-tab]').forEach((btn) => {
    btn.addEventListener('click', () => {
      activePreviewTab = btn.dataset.uprevTab;
      mount.querySelectorAll('[data-uprev-tab]').forEach((b) => b.classList.toggle('active', b === btn));
      mount.querySelector('#uprev-scholastic')?.classList.toggle('hidden', activePreviewTab !== 'scholastic');
      mount.querySelector('#uprev-coscholastic')?.classList.toggle('hidden', activePreviewTab !== 'coscholastic');
    });
  });

  mount.querySelector('#uprev-sub-filter')?.addEventListener('change', (e) => {
    const val = e.target.value;
    let vis = 0;
    mount.querySelectorAll('#uprev-scholastic-tbody tr').forEach((tr) => {
      const show = val === '__ALL__' || tr.dataset.uprevSub === val;
      tr.style.display = show ? '' : 'none';
      if (show) vis++;
    });
    const el = mount.querySelector('#uprev-visible-cnt');
    if (el) el.textContent = String(vis);
  });

  mount.querySelector('#btn-switch-manual-mapper')?.addEventListener('click', onOpenMapper);
  mount.querySelector('#btn-cancel-unified')?.addEventListener('click', () => {
    mount.innerHTML = '';
    legacyWorkbookState = null;
  });

  mount.querySelector('#btn-confirm-unified')?.addEventListener('click', async () => {
    const policy = mount.querySelector('input[name="unified-overwrite-policy"]:checked')?.value || 'skip';
    const allowOverwrite = policy === 'update';
    const marksToSave = unified.scholasticRecords.filter((r) => !r.isExisting || allowOverwrite);
    const coToSave = unified.coScholasticRecords.filter((r) => !r.isExisting || allowOverwrite);

    if (marksToSave.length === 0 && coToSave.length === 0) {
      showToast('No records to save under "Skip existing" policy. Select "Update existing" to overwrite.', 'warning', 4500);
      return;
    }

    if (marksToSave.length > 0) {
      await putMany('studentMarks', marksToSave.map((r) => r.record));
    }
    if (coToSave.length > 0) {
      await putMany('studentGrades', coToSave.map((r) => r.gradeRecord));
      const attRecs = coToSave.map((r) => r.attendanceRecord).filter(Boolean);
      if (attRecs.length > 0) await putMany('studentAttendance', attRecs);
    }

    await put('importHistory', {
      id: uid('imp'),
      filename: unified.filename,
      templateType: 'Custom Master (Scholastic + Co-Scholastic)',
      sessionName: unified.session.name,
      classSection: unified.scopeLabel,
      importedAt: new Date().toISOString(),
      totalRecords: unified.totalRows,
      successfulRecords: marksToSave.length + coToSave.length,
      failedRecords: unified.invalidRows,
      skippedRecords: totalValid - (marksToSave.length + coToSave.length),
      status: unified.invalidRows > 0 ? 'Completed with Errors' : 'Success',
    });

    showToast(
      `Imported ${marksToSave.length} scholastic mark(s) and ${coToSave.length} co-scholastic/discipline record(s).`,
      'success'
    );
    onComplete();
  });
}

async function renderLegacyMapperWorkflow(container, appContext, activeSession, classes, classSections, classExams) {
  const [allSections, allExams, allSubjects, allComponents, allReportFields] = await Promise.all([
    getAll('sections'),
    getAll('examinations'),
    getAll('subjects'),
    getAll('components'),
    getAll('reportFields'),
  ]);
  const activeReportFields = sortByOrder(allReportFields.filter((f) => f.active !== false));
  const selectedClass = classes.find((c) => c.id === selClassId);
  const selectedSection = classSections.find((s) => s.id === selSectionId);
  const subjects = selClassId ? await getSubjectsForClass(selClassId) : [];
  const defaultExam = classExams[0];
  const examComps = selectedClass && defaultExam ? await getClassExamComponents(selectedClass.id, defaultExam.id) : [];

  container.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Custom / Legacy Excel Marks Importer &amp; Standardized Templates</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>Download a standardized 3-mode pre-filled template (Term-wise Scholastic + Co-Scholastic &amp; Discipline) and upload for 1-click validation &amp; import.</span>
          </div>
        </div>
      </div>

      <div class="notice notice-info" style="display:block;margin-bottom:16px;">
        <div style="display:flex;align-items:flex-start;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-bottom:10px;">
          <div>
            <strong>Step 1: Download Standardized Pre-filled Template (3 Modes)</strong>
            <div style="font-size:12.5px;margin-top:2px;">Choose a template mode below. Pre-fills Class, Section, Term, Student ID, Roll No, Name, Subjects, Components, Co-Scholastic &amp; Discipline Areas from system data.</div>
          </div>
          <button type="button" class="btn btn-primary btn-sm" id="leg-download-tpl-btn">Download Pre-filled Template (.xlsx)</button>
        </div>
        <div class="form-grid-4">
          <div class="field" style="grid-column:span 2;">
            <label for="leg-tpl-mode">Template Mode</label>
            <select id="leg-tpl-mode">
              <option value="all_term_wise">Mode 1: Term-wise All Classes &amp; Sections (Scholastic + Co-Scholastic &amp; Discipline separate tabs)</option>
              <option value="selected_combined">Mode 2: Selected Term / Class / Section (All Subjects + Co-Scholastic &amp; Discipline)</option>
              <option value="selected_only">Mode 3: Selected Term / Class / Section (Only All Subjects OR Only Co-Scholastic &amp; Discipline)</option>
            </select>
          </div>
          <div class="field hidden" id="leg-only-part-wrap">
            <label for="leg-tpl-only-part">Include Worksheet</label>
            <select id="leg-tpl-only-part">
              <option value="subjects_only">Only All Subjects (Scholastic Marks)</option>
              <option value="coscholastic_only">Only Co-Scholastic &amp; Discipline Area</option>
            </select>
          </div>
        </div>
      </div>

      <div class="form-grid-4" style="margin-bottom:14px;">
        <div class="field">
          <label for="leg-cls">Class (Mode 2/3 or Fallback)</label>
          <select id="leg-cls">
            <option value="__FROM_COLUMN__">All Classes / From Excel Column</option>
            ${classes.map((c) => `<option value="${c.id}" ${c.id === selClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="leg-sec">Section (Mode 2/3 or Fallback)</label>
          <select id="leg-sec">
            <option value="__FROM_COLUMN__">All Sections / From Excel Column</option>
            ${classSections.map((s) => `<option value="${s.id}" ${s.id === selSectionId ? 'selected' : ''}>Section ${escapeHtml(s.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="leg-exam">Examination / Term (Mode 2/3 or Fallback)</label>
          <select id="leg-exam">
            <option value="__FROM_COLUMN__">All Terms (Term 1 &amp; Term 2) / From Excel</option>
            ${sortByOrder(allExams.filter((e) => e.isActive !== false)).map((e) => `<option value="${e.id}">${escapeHtml(e.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="leg-sub">Fallback Subject (Legacy Single-Subject)</label>
          <select id="leg-sub">
            <option value="__FROM_COLUMN__">Use Subject Column From Excel</option>
            ${sortByOrder(allSubjects).map((s) => `<option value="${s.id}">${escapeHtml(s.name)}</option>`).join('')}
          </select>
        </div>
      </div>

      <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap;padding-top:8px;border-top:1px solid var(--border-subtle);">
        <strong>Step 2: Upload &amp; Import</strong>
        <input type="file" id="legacy-excel-input" accept=".xlsx,.xls,.csv" style="max-width:420px;" />
        <button type="button" class="btn btn-primary btn-sm" id="legacy-read-btn">Validate &amp; Preview Workbook</button>
      </div>
    </section>

    <div id="legacy-mapper-area"></div>
    <div id="legacy-preview-mount"></div>
  `;

  container.querySelector('#leg-tpl-mode')?.addEventListener('change', (e) => {
    container.querySelector('#leg-only-part-wrap')?.classList.toggle('hidden', e.target.value !== 'selected_only');
  });

  container.querySelector('#leg-cls')?.addEventListener('change', (e) => {
    const cid = e.target.value;
    if (cid !== '__FROM_COLUMN__') {
      selClassId = cid;
      selSectionId = '';
    }
    const secSel = container.querySelector('#leg-sec');
    if (secSel) {
      const secs = cid === '__FROM_COLUMN__' ? [] : sortByOrder(allSections.filter((s) => s.classId === cid));
      secSel.innerHTML = `<option value="__FROM_COLUMN__">All Sections / From Excel Column</option>${secs.map((s) => `<option value="${s.id}">Section ${escapeHtml(s.name)}</option>`).join('')}`;
    }
  });
  container.querySelector('#leg-sec')?.addEventListener('change', (e) => {
    if (e.target.value !== '__FROM_COLUMN__') {
      selSectionId = e.target.value;
    }
  });

  container.querySelector('#leg-download-tpl-btn')?.addEventListener('click', async () => {
    const templateMode = container.querySelector('#leg-tpl-mode')?.value || 'all_term_wise';
    const onlyPart = container.querySelector('#leg-tpl-only-part')?.value || 'subjects_only';
    const clsVal = container.querySelector('#leg-cls')?.value;
    const secVal = container.querySelector('#leg-sec')?.value;
    const examVal = container.querySelector('#leg-exam')?.value;
    await downloadCustomLegacyMasterTemplate(activeSession, templateMode, {
      classId: clsVal !== '__FROM_COLUMN__' ? clsVal : '',
      sectionId: secVal !== '__FROM_COLUMN__' ? secVal : '',
      examId: examVal !== '__FROM_COLUMN__' ? examVal : '',
      onlyPart,
    });
  });

  const renderMapperUI = () => {
    const area = container.querySelector('#legacy-mapper-area');
    if (!legacyWorkbookState) {
      area.innerHTML = '';
      return;
    }
    const { wb, sheetName, filename } = legacyWorkbookState;
    const meta = readTemplateMeta(wb);

    const matrix = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '' });
    const headers = (matrix[0] || []).map((h) => String(h).trim());

    const findHeaderIdx = (candidates) => {
      for (const cand of candidates) {
        const idx = headers.findIndex((h) => h.toLowerCase() === cand.toLowerCase());
        if (idx !== -1) return String(idx);
      }
      return '';
    };

    const buildOpts = (autoIdx) =>
      `<option value="">— Not Mapped —</option>${headers
        .map((h, i) => `<option value="${i}" ${String(i) === autoIdx ? 'selected' : ''}>${escapeHtml(h || `Column ${i + 1}`)}</option>`)
        .join('')}`;

    const autoClass = findHeaderIdx(['Class', 'Class Name']);
    const autoSection = findHeaderIdx(['Section', 'Sec']);
    const autoExam = findHeaderIdx(['Examination', 'Exam', 'Term']);
    const autoStudentId = findHeaderIdx(['Student ID', 'StudentID', 'ID']);
    const autoStudentName = findHeaderIdx(['Student Name', 'Name']);
    const autoRollNo = findHeaderIdx(['Roll No', 'Roll Number', 'Roll']);
    const autoSubject = findHeaderIdx(['Subject', 'Subject Name']);
    const autoComponent = findHeaderIdx(['Component', 'Component Name']);
    const autoMaxMarks = findHeaderIdx(['Max Marks', 'Max']);
    const autoMarksObtained = findHeaderIdx(['Marks Obtained', 'Marks', 'Obtained Marks']);
    const autoWorkDays = findHeaderIdx(['Total Working Days', 'Working Days']);
    const autoAttendDays = findHeaderIdx(['Attend Days', 'Attended Days', 'Present Days']);
    const autoRemarks = findHeaderIdx(['Remarks', 'Class Teacher Remarks', 'Teacher Remarks']);

    const hasCoSchHeader = activeReportFields.some((f) => findHeaderIdx([f.name]) !== '');
    const defaultImportKind =
      sheetName.toLowerCase().includes('coscholastic') ||
      sheetName.toLowerCase().includes('discipline') ||
      autoWorkDays !== '' ||
      hasCoSchHeader
        ? 'coscholastic'
        : 'scholastic';

    const defaultMode = autoComponent !== '' && autoMarksObtained !== '' ? 'normalized' : 'wide';
    const visibleSheets = wb.SheetNames.filter((n) => n !== '_TemplateMeta');
    const compsForWide = examComps.length > 0 ? examComps.map((c) => ({ id: c.componentId, name: c.name, max: c.sampleMaxMarks })) : sortByOrder(allComponents).map((c) => ({ id: c.id, name: c.name, max: '—' }));

    area.innerHTML = `
      <section class="panel">
        <div class="panel-header">
          <div>
            <h3 class="panel-title">Column Mapping — ${escapeHtml(filename)}</h3>
            ${
              meta?.templateKind === 'CustomLegacyMaster'
                ? `<div class="meta-row" style="margin-top:3px;"><span class="status-text status-ok">Verified Pre-filled Master Template (${escapeHtml(meta.sessionName || '')})</span></div>`
                : ''
            }
          </div>
          <div class="field" style="min-width:220px;">
            <select id="leg-sheet-sel" class="select-compact">
              ${visibleSheets.map((n) => `<option value="${escapeHtml(n)}" ${n === sheetName ? 'selected' : ''}>Worksheet: ${escapeHtml(n)}</option>`).join('')}
            </select>
          </div>
        </div>

        <div class="form-grid-4" style="margin-bottom:14px;">
          <div class="field">
            <label for="map-import-kind">Import Data Type</label>
            <select id="map-import-kind">
              <option value="scholastic" ${defaultImportKind === 'scholastic' ? 'selected' : ''}>Scholastic Marks</option>
              <option value="coscholastic" ${defaultImportKind === 'coscholastic' ? 'selected' : ''}>Co-Scholastic, Discipline &amp; Attendance</option>
            </select>
          </div>
          <div class="field">
            <label for="map-class-col">Class Column</label>
            <select id="map-class-col">${buildOpts(autoClass)}</select>
          </div>
          <div class="field">
            <label for="map-section-col">Section Column</label>
            <select id="map-section-col">${buildOpts(autoSection)}</select>
          </div>
          <div class="field">
            <label for="map-exam-col">Examination (Term) Column</label>
            <select id="map-exam-col">${buildOpts(autoExam)}</select>
          </div>
          <div class="field">
            <label for="map-student-id">Student ID Column *</label>
            <select id="map-student-id">${buildOpts(autoStudentId)}</select>
          </div>
          <div class="field">
            <label for="map-student-name">Student Name Column (Validation)</label>
            <select id="map-student-name">${buildOpts(autoStudentName)}</select>
          </div>
          <div class="field">
            <label for="map-roll-no">Roll No Column (Validation)</label>
            <select id="map-roll-no">${buildOpts(autoRollNo)}</select>
          </div>
          <div class="field ${defaultImportKind === 'coscholastic' ? 'hidden' : ''}" id="map-subject-wrap">
            <label for="map-subject-col">Subject Column</label>
            <select id="map-subject-col">${buildOpts(autoSubject)}</select>
          </div>
          <div class="field ${defaultImportKind === 'coscholastic' ? 'hidden' : ''}" id="map-entry-mode-wrap">
            <label for="map-entry-mode">Marks Layout Mode</label>
            <select id="map-entry-mode">
              <option value="normalized" ${defaultMode === 'normalized' ? 'selected' : ''}>Row-per-Component (Component + Marks Cols)</option>
              <option value="wide" ${defaultMode === 'wide' ? 'selected' : ''}>Wide Component Columns (One Col per Component)</option>
            </select>
          </div>
        </div>

        <div id="map-scholastic-section" class="${defaultImportKind === 'coscholastic' ? 'hidden' : ''}">
          <div id="map-mode-normalized" class="form-grid-3 ${defaultMode === 'normalized' ? '' : 'hidden'}" style="margin-bottom:14px;">
            <div class="field">
              <label for="map-component-col">Component Column *</label>
              <select id="map-component-col">${buildOpts(autoComponent)}</select>
            </div>
            <div class="field">
              <label for="map-marks-col">Marks Obtained Column *</label>
              <select id="map-marks-col">${buildOpts(autoMarksObtained)}</select>
            </div>
            <div class="field">
              <label for="map-max-marks-col">Max Marks Column (Integrity Check)</label>
              <select id="map-max-marks-col">${buildOpts(autoMaxMarks)}</select>
            </div>
          </div>

          <div id="map-mode-wide" class="form-grid-3 ${defaultMode === 'wide' ? '' : 'hidden'}" style="margin-bottom:14px;">
            ${compsForWide
              .map((c) => {
                const autoC = findHeaderIdx([c.name]);
                return `
              <div class="field">
                <label for="map-comp-${c.id}">${escapeHtml(c.name)} ${c.max !== '—' ? `(Max ${c.max})` : ''}</label>
                <select class="map-comp-sel" id="map-comp-${c.id}" data-comp-id="${c.id}">${buildOpts(autoC)}</select>
              </div>`;
              })
              .join('')}
          </div>
        </div>

        <div id="map-coscholastic-section" class="${defaultImportKind === 'coscholastic' ? '' : 'hidden'}" style="margin-bottom:14px;">
          <div class="form-grid-3" style="margin-bottom:12px;">
            <div class="field">
              <label for="map-work-days-col">Total Working Days Column</label>
              <select id="map-work-days-col">${buildOpts(autoWorkDays)}</select>
            </div>
            <div class="field">
              <label for="map-attend-days-col">Attend Days Column</label>
              <select id="map-attend-days-col">${buildOpts(autoAttendDays)}</select>
            </div>
            <div class="field">
              <label for="map-remarks-col">Remarks Column</label>
              <select id="map-remarks-col">${buildOpts(autoRemarks)}</select>
            </div>
          </div>
          <div class="form-grid-3">
            ${activeReportFields
              .map((f) => {
                const autoF = findHeaderIdx([f.name]);
                const grpLabel = f.group === 'discipline' ? 'Discipline' : 'Co-Scholastic';
                return `
              <div class="field">
                <label for="map-rf-${f.id}">${escapeHtml(f.name)} <span class="text-muted">(${grpLabel})</span></label>
                <select class="map-rf-sel" id="map-rf-${f.id}" data-field-id="${f.id}">${buildOpts(autoF)}</select>
              </div>`;
              })
              .join('')}
          </div>
        </div>

        <div style="display:flex;justify-content:flex-end;">
          <button type="button" class="btn btn-primary btn-sm" id="leg-validate-btn">Validate &amp; Preview Mapped Data</button>
        </div>
      </section>
    `;

    area.querySelector('#leg-sheet-sel')?.addEventListener('change', (e) => {
      legacyWorkbookState.sheetName = e.target.value;
      renderMapperUI();
    });

    area.querySelector('#map-import-kind')?.addEventListener('change', (e) => {
      const isCo = e.target.value === 'coscholastic';
      area.querySelector('#map-scholastic-section')?.classList.toggle('hidden', isCo);
      area.querySelector('#map-subject-wrap')?.classList.toggle('hidden', isCo);
      area.querySelector('#map-entry-mode-wrap')?.classList.toggle('hidden', isCo);
      area.querySelector('#map-coscholastic-section')?.classList.toggle('hidden', !isCo);
    });

    area.querySelector('#map-entry-mode')?.addEventListener('change', (e) => {
      const isNorm = e.target.value === 'normalized';
      area.querySelector('#map-mode-normalized')?.classList.toggle('hidden', !isNorm);
      area.querySelector('#map-mode-wide')?.classList.toggle('hidden', isNorm);
    });

    area.querySelector('#leg-validate-btn')?.addEventListener('click', async () => {
      const mount = container.querySelector('#legacy-preview-mount');
      if (meta?.templateKind === 'CustomLegacyMaster') {
        if (meta.sessionId && meta.sessionId !== activeSession.id) {
          renderImportPreview(
            mount,
            {
              fatalError: `Template belongs to session "${meta.sessionName || meta.sessionId}", which does not match active session "${activeSession.name}".`,
              filename,
            },
            appContext,
            () => {}
          );
          return;
        }
        const expectedHdrs =
          area.querySelector('#map-import-kind')?.value === 'coscholastic' && Array.isArray(meta.coScholasticHeaders)
            ? meta.coScholasticHeaders
            : meta.expectedHeaders;
        if (Array.isArray(expectedHdrs)) {
          const missingHeaders = expectedHdrs.filter(
            (eh) => !headers.some((h) => h.toLowerCase() === eh.toLowerCase())
          );
          if (missingHeaders.length > 0) {
            renderImportPreview(
              mount,
              {
                fatalError: `Template structure invalid. Missing expected column(s): ${missingHeaders.join(', ')}.`,
                filename,
              },
              appContext,
              () => {}
            );
            return;
          }
        }
      }

      const idCol = area.querySelector('#map-student-id').value;
      if (idCol === '') {
        showToast('Map the Student ID column first.', 'error');
        return;
      }

      const importKind = area.querySelector('#map-import-kind')?.value || 'scholastic';
      const classCol = area.querySelector('#map-class-col').value;
      const sectionCol = area.querySelector('#map-section-col').value;
      const examCol = area.querySelector('#map-exam-col').value;
      const subCol = area.querySelector('#map-subject-col').value;
      const nameCol = area.querySelector('#map-student-name').value;
      const rollCol = area.querySelector('#map-roll-no').value;
      const entryMode = area.querySelector('#map-entry-mode').value;

      const fixedClassId = container.querySelector('#leg-cls').value;
      const fixedSectionId = container.querySelector('#leg-sec').value;
      const fixedExamId = container.querySelector('#leg-exam').value;
      const fixedSubId = container.querySelector('#leg-sub').value;

      if (classCol === '' && fixedClassId === '__FROM_COLUMN__') {
        showToast('Map the Class column or choose a Fallback Class.', 'error');
        return;
      }
      if (sectionCol === '' && fixedSectionId === '__FROM_COLUMN__') {
        showToast('Map the Section column or choose a Fallback Section.', 'error');
        return;
      }
      if (examCol === '' && fixedExamId === '__FROM_COLUMN__') {
        showToast('Map the Examination column or choose a Fallback Examination.', 'error');
        return;
      }

      if (importKind === 'coscholastic') {
        const workDaysCol = area.querySelector('#map-work-days-col')?.value || '';
        const attendDaysCol = area.querySelector('#map-attend-days-col')?.value || '';
        const remarksCol = area.querySelector('#map-remarks-col')?.value || '';
        const rfMappings = [];
        const rfById = new Map(activeReportFields.map((f) => [f.id, f]));
        area.querySelectorAll('.map-rf-sel').forEach((sel) => {
          if (sel.value !== '') {
            const f = rfById.get(sel.dataset.fieldId);
            if (f) rfMappings.push({ field: f, colIndex: Number(sel.value) });
          }
        });
        if (rfMappings.length === 0 && workDaysCol === '' && attendDaysCol === '' && remarksCol === '') {
          showToast('Map at least one Co-Scholastic/Discipline field, Attendance, or Remarks column.', 'error');
          return;
        }

        const [students, enrollments, existingGrades, existingAtt] = await Promise.all([
          getAll('students'),
          getAll('enrollments'),
          getAll('studentGrades'),
          getAll('studentAttendance'),
        ]);

        const classByName = new Map(classes.map((c) => [c.name.trim().toLowerCase(), c]));
        const classById = new Map(classes.map((c) => [c.id, c]));
        const sectionByClassAndName = new Map(
          allSections.map((s) => [`${s.classId}__${s.name.trim().toLowerCase()}`, s])
        );
        const sectionById = new Map(allSections.map((s) => [s.id, s]));
        const examByName = new Map();
        for (const e of allExams) {
          if (e.isActive === false) continue;
          examByName.set(e.name.trim().toLowerCase(), e);
          if (e.shortName) examByName.set(e.shortName.trim().toLowerCase(), e);
        }
        const examById = new Map(allExams.map((e) => [e.id, e]));
        const stById = new Map(students.map((s) => [s.studentId.trim().toLowerCase(), s]));
        const enrByStudentSession = new Map(
          enrollments.filter((e) => e.sessionId === activeSession.id).map((e) => [e.studentId, e])
        );
        const gradeMap = new Map(existingGrades.map((g) => [g.id, g]));
        const attMap = new Map(existingAtt.map((a) => [a.id, a]));

        const errors = [];
        const validRecords = [];
        const seenKeys = new Map();
        const touchedClasses = new Set();
        const touchedExams = new Set();
        let validRows = 0;
        let invalidRows = 0;
        let duplicateRows = 0;
        let newCount = 0;
        let existingCount = 0;

        matrix.slice(1).forEach((rowArr, idx) => {
          const excelRow = idx + 2;
          if (rowArr.every((v) => String(v ?? '').trim() === '')) return;

          let cls = null;
          if (classCol !== '') {
            const rawCls = String(rowArr[Number(classCol)] ?? '').trim();
            cls = classByName.get(rawCls.toLowerCase()) || null;
            if (!cls) {
              errors.push(`Row ${excelRow}: Unknown Class "${rawCls}".`);
              invalidRows++;
              return;
            }
          } else {
            cls = classById.get(fixedClassId) || null;
          }

          let sec = null;
          if (sectionCol !== '') {
            const rawSec = String(rowArr[Number(sectionCol)] ?? '').trim();
            sec = sectionByClassAndName.get(`${cls.id}__${rawSec.toLowerCase()}`) || null;
            if (!sec) {
              errors.push(`Row ${excelRow}: Section "${rawSec}" does not exist in Class "${cls.name}".`);
              invalidRows++;
              return;
            }
          } else {
            sec = sectionById.get(fixedSectionId) || null;
            if (!sec || sec.classId !== cls.id) {
              errors.push(`Row ${excelRow}: Fallback Section does not belong to Class "${cls.name}".`);
              invalidRows++;
              return;
            }
          }

          let exam = null;
          if (examCol !== '') {
            const rawExam = String(rowArr[Number(examCol)] ?? '').trim();
            exam = examByName.get(rawExam.toLowerCase()) || null;
            if (!exam) {
              errors.push(`Row ${excelRow}: Unknown Examination "${rawExam}".`);
              invalidRows++;
              return;
            }
          } else {
            exam = examById.get(fixedExamId) || null;
          }
          if (!exam || !Array.isArray(exam.classIds) || !exam.classIds.includes(cls.id)) {
            errors.push(`Row ${excelRow}: Examination "${exam?.name || 'Unknown'}" is not configured for Class "${cls.name}".`);
            invalidRows++;
            return;
          }

          const rawStudentId = String(rowArr[Number(idCol)] ?? '').trim();
          const student = stById.get(rawStudentId.toLowerCase());
          if (!student) {
            errors.push(`Row ${excelRow}: Student ID "${rawStudentId}" does not exist.`);
            invalidRows++;
            return;
          }
          if (student.status !== 'Active') {
            errors.push(`Row ${excelRow}: Student "${student.name}" (${student.studentId}) is ${student.status}, not Active.`);
            invalidRows++;
            return;
          }
          const enr = enrByStudentSession.get(student.studentId);
          if (!enr || enr.classId !== cls.id || enr.sectionId !== sec.id) {
            errors.push(
              `Row ${excelRow}: Student "${student.name}" (${student.studentId}) is not enrolled in ${cls.name} — Section ${sec.name} for session ${activeSession.name}.`
            );
            invalidRows++;
            return;
          }
          if (nameCol !== '') {
            const rawName = String(rowArr[Number(nameCol)] ?? '').trim();
            if (rawName && rawName.toLowerCase() !== student.name.trim().toLowerCase()) {
              errors.push(
                `Row ${excelRow}: Student Name mismatch for ${student.studentId} (Excel: "${rawName}", System: "${student.name}").`
              );
              invalidRows++;
              return;
            }
          }
          if (rollCol !== '') {
            const rawRoll = String(rowArr[Number(rollCol)] ?? '').trim();
            if (rawRoll && rawRoll !== String(enr.rollNumber).trim()) {
              errors.push(
                `Row ${excelRow}: Roll No mismatch for ${student.studentId} (Excel: "${rawRoll}", System: "${enr.rollNumber}").`
              );
              invalidRows++;
              return;
            }
          }

          const recId = `${activeSession.id}__${exam.id}__${student.studentId}`;
          if (seenKeys.has(recId)) {
            errors.push(
              `Row ${excelRow}: Duplicate Co-Scholastic/Attendance entry for ${student.studentId} / ${exam.name} (first seen at Row ${seenKeys.get(recId)}).`
            );
            duplicateRows++;
            invalidRows++;
            return;
          }
          seenKeys.set(recId, excelRow);

          let rowErr = false;
          const grades = {};
          const gradeSummary = [];
          for (const rm of rfMappings) {
            const val = String(rowArr[rm.colIndex] ?? '').trim().toUpperCase();
            if (val === '') continue;
            const allowed = (rm.field.scale || ['A', 'B', 'C']).map((x) => x.toUpperCase());
            if (!allowed.includes(val)) {
              errors.push(
                `Row ${excelRow} (${student.name} · ${exam.name}): Invalid grade "${val}" for "${rm.field.name}". Allowed: ${allowed.join(', ')}.`
              );
              rowErr = true;
            } else {
              grades[rm.field.id] = val;
              gradeSummary.push(`${rm.field.name}: ${val}`);
            }
          }

          let totalWorkingDays = null;
          let attendDays = null;
          if (workDaysCol !== '' || attendDaysCol !== '') {
            const rawTotal = workDaysCol !== '' ? String(rowArr[Number(workDaysCol)] ?? '').trim() : '';
            const rawAttend = attendDaysCol !== '' ? String(rowArr[Number(attendDaysCol)] ?? '').trim() : '';
            if (rawTotal !== '' || rawAttend !== '') {
              totalWorkingDays = Number(rawTotal);
              attendDays = Number(rawAttend);
              if (Number.isNaN(totalWorkingDays) || totalWorkingDays <= 0) {
                errors.push(`Row ${excelRow} (${student.name} · ${exam.name}): Total Working Days must be greater than zero.`);
                rowErr = true;
              } else if (Number.isNaN(attendDays) || attendDays < 0) {
                errors.push(`Row ${excelRow} (${student.name} · ${exam.name}): Attend Days cannot be negative or non-numeric.`);
                rowErr = true;
              } else if (attendDays > totalWorkingDays) {
                errors.push(`Row ${excelRow} (${student.name} · ${exam.name}): Attend Days (${attendDays}) cannot exceed Total Working Days (${totalWorkingDays}).`);
                rowErr = true;
              }
            }
          }

          const remarks = remarksCol !== '' ? String(rowArr[Number(remarksCol)] ?? '').trim() : '';

          if (rowErr) {
            invalidRows++;
            return;
          }
          if (Object.keys(grades).length === 0 && totalWorkingDays === null && !remarks) {
            return;
          }

          const hasPrev = gradeMap.has(recId) || attMap.has(recId);
          if (hasPrev) existingCount++;
          else newCount++;
          validRows++;
          touchedClasses.add(cls.name);
          touchedExams.add(exam.name);

          validRecords.push({
            isExisting: hasPrev,
            className: cls.name,
            sectionName: sec.name,
            examName: exam.name,
            studentName: student.name,
            studentId: student.studentId,
            gradesPreview: gradeSummary.length > 0 ? gradeSummary.join(', ') : '—',
            attendancePreview:
              totalWorkingDays !== null
                ? `${attendDays}/${totalWorkingDays} (${roundNumber((attendDays / totalWorkingDays) * 100, 2)}%)`
                : '—',
            gradeRecord: {
              id: recId,
              sessionId: activeSession.id,
              examId: exam.id,
              studentId: student.studentId,
              grades: { ...(gradeMap.get(recId)?.grades || {}), ...grades },
              remarks: remarks || gradeMap.get(recId)?.remarks || '',
              updatedAt: new Date().toISOString(),
            },
            attendanceRecord:
              totalWorkingDays !== null
                ? {
                    id: recId,
                    sessionId: activeSession.id,
                    examId: exam.id,
                    studentId: student.studentId,
                    totalWorkingDays,
                    attendDays,
                    updatedAt: new Date().toISOString(),
                  }
                : null,
          });
        });

        const scopeLabel =
          touchedClasses.size > 1
            ? `Multiple Classes (${[...touchedClasses].join(', ')}) · ${[...touchedExams].join(', ')}`
            : `${[...touchedClasses][0] || selectedClass?.name || 'Class'} · ${[...touchedExams][0] || 'All Terms'}`;

        renderImportPreview(
          mount,
          {
            templateType: 'Co-Scholastic & Attendance',
            filename,
            session: activeSession,
            cls: selectedClass,
            section: selectedSection,
            exam: null,
            isMultiScope: true,
            scopeLabel,
            totalRows: validRows + invalidRows,
            validRows,
            invalidRows,
            duplicateRows,
            newCount,
            existingCount,
            validRecords,
            errors,
            warnings: [],
          },
          appContext,
          () => {
            legacyWorkbookState = null;
            renderExcelImportModule(container.closest('#main-content'), appContext);
          }
        );
        return;
      }

      if (subCol === '' && fixedSubId === '__FROM_COLUMN__') {
        showToast('Map the Subject column or choose a Fallback Subject.', 'error');
        return;
      }

      const compCol = area.querySelector('#map-component-col')?.value || '';
      const marksCol = area.querySelector('#map-marks-col')?.value || '';
      const maxMarksCol = area.querySelector('#map-max-marks-col')?.value || '';
      const compMappings = [];

      if (entryMode === 'normalized') {
        if (compCol === '' || marksCol === '') {
          showToast('Map both Component and Marks Obtained columns.', 'error');
          return;
        }
      } else {
        area.querySelectorAll('.map-comp-sel').forEach((sel) => {
          if (sel.value !== '') {
            compMappings.push({ componentId: sel.dataset.compId, colIndex: Number(sel.value) });
          }
        });
        if (compMappings.length === 0) {
          showToast('Map at least one examination component column.', 'error');
          return;
        }
      }

      const [students, enrollments, allCS, allSC, existingMarks] = await Promise.all([
        getAll('students'),
        getAll('enrollments'),
        getAll('classSubjects'),
        getAll('subjectComponents'),
        getAll('studentMarks'),
      ]);

      const classByName = new Map(classes.map((c) => [c.name.trim().toLowerCase(), c]));
      const classById = new Map(classes.map((c) => [c.id, c]));
      const sectionByClassAndName = new Map(
        allSections.map((s) => [`${s.classId}__${s.name.trim().toLowerCase()}`, s])
      );
      const sectionById = new Map(allSections.map((s) => [s.id, s]));
      const examByName = new Map();
      for (const e of allExams) {
        if (e.isActive === false) continue;
        examByName.set(e.name.trim().toLowerCase(), e);
        if (e.shortName) examByName.set(e.shortName.trim().toLowerCase(), e);
      }
      const examById = new Map(allExams.map((e) => [e.id, e]));

      const subByName = new Map();
      for (const s of allSubjects) {
        subByName.set(s.name.trim().toLowerCase(), s);
        if (s.code) subByName.set(s.code.trim().toLowerCase(), s);
      }
      const subById = new Map(allSubjects.map((s) => [s.id, s]));

      const compByName = new Map();
      for (const c of allComponents) {
        compByName.set(c.name.trim().toLowerCase(), c);
        if (c.shortName) compByName.set(c.shortName.trim().toLowerCase(), c);
      }
      const compById = new Map(allComponents.map((c) => [c.id, c]));

      const stById = new Map(students.map((s) => [s.studentId.trim().toLowerCase(), s]));
      const enrByStudentSession = new Map(
        enrollments.filter((e) => e.sessionId === activeSession.id).map((e) => [e.studentId, e])
      );
      const activeClassSubjectSet = new Set(
        allCS.filter((cs) => cs.active !== false).map((cs) => `${cs.classId}__${cs.subjectId}`)
      );
      const scMap = new Map(
        allSC
          .filter((sc) => sc.active !== false)
          .map((sc) => [`${sc.classId}__${sc.examId}__${sc.subjectId}__${sc.componentId}`, sc])
      );
      const existingMap = new Map(existingMarks.map((m) => [m.id, m]));

      const errors = [];
      const warnings = [];
      const validRecords = [];
      const seenMarkKeys = new Map();
      const touchedClasses = new Set();
      const touchedExams = new Set();
      let validRows = 0;
      let invalidRows = 0;
      let duplicateRows = 0;
      let newCount = 0;
      let existingCount = 0;

      matrix.slice(1).forEach((rowArr, idx) => {
        const excelRow = idx + 2;
        if (rowArr.every((v) => String(v ?? '').trim() === '')) return;

        // 1. Validate Class
        let cls = null;
        if (classCol !== '') {
          const rawCls = String(rowArr[Number(classCol)] ?? '').trim();
          cls = classByName.get(rawCls.toLowerCase()) || null;
          if (!cls) {
            errors.push(`Row ${excelRow}: Unknown Class "${rawCls}".`);
            invalidRows++;
            return;
          }
        } else {
          cls = classById.get(fixedClassId) || null;
        }

        // 2. Validate Section
        let sec = null;
        if (sectionCol !== '') {
          const rawSec = String(rowArr[Number(sectionCol)] ?? '').trim();
          sec = sectionByClassAndName.get(`${cls.id}__${rawSec.toLowerCase()}`) || null;
          if (!sec) {
            errors.push(`Row ${excelRow}: Section "${rawSec}" does not exist in Class "${cls.name}".`);
            invalidRows++;
            return;
          }
        } else {
          sec = sectionById.get(fixedSectionId) || null;
          if (!sec || sec.classId !== cls.id) {
            errors.push(`Row ${excelRow}: Fallback Section does not belong to Class "${cls.name}".`);
            invalidRows++;
            return;
          }
        }

        // 3. Validate Examination
        let exam = null;
        if (examCol !== '') {
          const rawExam = String(rowArr[Number(examCol)] ?? '').trim();
          exam = examByName.get(rawExam.toLowerCase()) || null;
          if (!exam) {
            errors.push(`Row ${excelRow}: Unknown Examination "${rawExam}".`);
            invalidRows++;
            return;
          }
        } else {
          exam = examById.get(fixedExamId) || null;
        }
        if (!exam || !Array.isArray(exam.classIds) || !exam.classIds.includes(cls.id)) {
          errors.push(`Row ${excelRow}: Examination "${exam?.name || 'Unknown'}" is not configured for Class "${cls.name}".`);
          invalidRows++;
          return;
        }

        // 4. Validate Student & Enrollment & Identification Details
        const rawStudentId = String(rowArr[Number(idCol)] ?? '').trim();
        const student = stById.get(rawStudentId.toLowerCase());
        if (!student) {
          errors.push(`Row ${excelRow}: Student ID "${rawStudentId}" does not exist.`);
          invalidRows++;
          return;
        }
        if (student.status !== 'Active') {
          errors.push(`Row ${excelRow}: Student "${student.name}" (${student.studentId}) is ${student.status}, not Active.`);
          invalidRows++;
          return;
        }
        const enr = enrByStudentSession.get(student.studentId);
        if (!enr || enr.classId !== cls.id || enr.sectionId !== sec.id) {
          errors.push(
            `Row ${excelRow}: Student "${student.name}" (${student.studentId}) is not enrolled in ${cls.name} — Section ${sec.name} for session ${activeSession.name}.`
          );
          invalidRows++;
          return;
        }
        if (nameCol !== '') {
          const rawName = String(rowArr[Number(nameCol)] ?? '').trim();
          if (rawName && rawName.toLowerCase() !== student.name.trim().toLowerCase()) {
            errors.push(
              `Row ${excelRow}: Student Name mismatch for ${student.studentId} (Excel: "${rawName}", System: "${student.name}").`
            );
            invalidRows++;
            return;
          }
        }
        if (rollCol !== '') {
          const rawRoll = String(rowArr[Number(rollCol)] ?? '').trim();
          if (rawRoll && rawRoll !== String(enr.rollNumber).trim()) {
            errors.push(
              `Row ${excelRow}: Roll No mismatch for ${student.studentId} (Excel: "${rawRoll}", System: "${enr.rollNumber}").`
            );
            invalidRows++;
            return;
          }
        }

        // 5. Validate Subject (Class-wise)
        let sub = null;
        if (subCol !== '') {
          const rawSub = String(rowArr[Number(subCol)] ?? '').trim();
          sub = subByName.get(rawSub.toLowerCase()) || null;
          if (!sub) {
            errors.push(`Row ${excelRow}: Unknown Subject "${rawSub}".`);
            invalidRows++;
            return;
          }
        } else {
          sub = subById.get(fixedSubId) || null;
        }
        if (!sub || !activeClassSubjectSet.has(`${cls.id}__${sub.id}`)) {
          errors.push(`Row ${excelRow}: Subject "${sub?.name || 'Unknown'}" is not assigned to Class "${cls.name}".`);
          invalidRows++;
          return;
        }

        // 6. Validate Component(s) & Marks
        let rowErr = false;
        let rowDup = false;
        const rowRecs = [];

        if (entryMode === 'normalized') {
          const rawComp = String(rowArr[Number(compCol)] ?? '').trim();
          const comp = compByName.get(rawComp.toLowerCase());
          if (!comp) {
            errors.push(`Row ${excelRow}: Unknown Component "${rawComp}".`);
            invalidRows++;
            return;
          }
          const sc = scMap.get(`${cls.id}__${exam.id}__${sub.id}__${comp.id}`);
          if (!sc) {
            errors.push(
              `Row ${excelRow}: Component "${comp.name}" is not active for ${cls.name} / ${exam.name} / ${sub.name}.`
            );
            invalidRows++;
            return;
          }
          if (maxMarksCol !== '') {
            const rawMax = String(rowArr[Number(maxMarksCol)] ?? '').trim();
            if (rawMax !== '' && Number(rawMax) !== Number(sc.maxMarks)) {
              errors.push(
                `Row ${excelRow}: Max Marks mismatch for ${sub.name} (${comp.name}): Excel has "${rawMax}", system expects ${sc.maxMarks}.`
              );
              invalidRows++;
              return;
            }
          }
          const parsed = parseMarkInput(rowArr[Number(marksCol)], sc.maxMarks);
          if (parsed.status === 'invalid') {
            errors.push(`Row ${excelRow} (${student.name} · ${sub.name} · ${comp.name}): ${parsed.error}`);
            invalidRows++;
            return;
          }
          if (parsed.status === 'not_entered') {
            // Blank cell: skip cleanly without counting as error
            return;
          }
          const markId = `${activeSession.id}__${exam.id}__${student.studentId}__${sub.id}__${comp.id}`;
          if (seenMarkKeys.has(markId)) {
            errors.push(
              `Row ${excelRow}: Duplicate entry for ${student.studentId} / ${exam.name} / ${sub.name} / ${comp.name} (first seen at Row ${seenMarkKeys.get(markId)}).`
            );
            duplicateRows++;
            invalidRows++;
            return;
          }
          seenMarkKeys.set(markId, excelRow);
          const prev = existingMap.get(markId);
          const isExisting = !!(prev && prev.status !== 'not_entered');
          rowRecs.push({
            isExisting,
            className: cls.name,
            sectionName: sec.name,
            studentName: student.name,
            subjectName: sub.name,
            examName: exam.name,
            componentName: comp.name,
            maxMarks: sc.maxMarks,
            previousDisplay: prev ? (prev.status === 'entered' ? String(prev.marks) : prev.status.toUpperCase()) : '—',
            record: {
              id: markId,
              sessionId: activeSession.id,
              classId: cls.id,
              examId: exam.id,
              studentId: student.studentId,
              subjectId: sub.id,
              componentId: comp.id,
              status: parsed.status,
              marks: parsed.marks,
              updatedAt: new Date().toISOString(),
            },
          });
        } else {
          for (const cm of compMappings) {
            const sc = scMap.get(`${cls.id}__${exam.id}__${sub.id}__${cm.componentId}`);
            const comp = compById.get(cm.componentId);
            const rawCell = rowArr[cm.colIndex];
            if (!sc) {
              if (String(rawCell ?? '').trim() !== '') {
                errors.push(
                  `Row ${excelRow}: Component "${comp?.name || cm.componentId}" is not active for ${cls.name} / ${exam.name} / ${sub.name}, but a value was entered.`
                );
                rowErr = true;
              }
              continue;
            }
            const parsed = parseMarkInput(rawCell, sc.maxMarks);
            if (parsed.status === 'invalid') {
              errors.push(`Row ${excelRow} (${student.name} · ${sub.name} · ${comp?.name || ''}): ${parsed.error}`);
              rowErr = true;
              continue;
            }
            if (parsed.status === 'not_entered') continue;

            const markId = `${activeSession.id}__${exam.id}__${student.studentId}__${sub.id}__${cm.componentId}`;
            if (seenMarkKeys.has(markId)) {
              errors.push(
                `Row ${excelRow}: Duplicate entry for ${student.studentId} / ${exam.name} / ${sub.name} / ${comp?.name || cm.componentId} (first seen at Row ${seenMarkKeys.get(markId)}).`
              );
              rowDup = true;
              rowErr = true;
              continue;
            }
            seenMarkKeys.set(markId, excelRow);

            const prev = existingMap.get(markId);
            const isExisting = !!(prev && prev.status !== 'not_entered');
            rowRecs.push({
              isExisting,
              className: cls.name,
              sectionName: sec.name,
              studentName: student.name,
              subjectName: sub.name,
              examName: exam.name,
              componentName: comp?.name || cm.componentId,
              maxMarks: sc.maxMarks,
              previousDisplay: prev ? (prev.status === 'entered' ? String(prev.marks) : prev.status.toUpperCase()) : '—',
              record: {
                id: markId,
                sessionId: activeSession.id,
                classId: cls.id,
                examId: exam.id,
                studentId: student.studentId,
                subjectId: sub.id,
                componentId: cm.componentId,
                status: parsed.status,
                marks: parsed.marks,
                updatedAt: new Date().toISOString(),
              },
            });
          }
        }

        if (rowErr) {
          if (rowDup) duplicateRows++;
          invalidRows++;
        } else if (rowRecs.length > 0) {
          validRows++;
          touchedClasses.add(cls.name);
          touchedExams.add(exam.name);
          for (const r of rowRecs) {
            if (r.isExisting) existingCount++;
            else newCount++;
            validRecords.push(r);
          }
        }
      });

      const scopeLabel =
        touchedClasses.size > 1
          ? `Multiple Classes (${[...touchedClasses].join(', ')}) · ${[...touchedExams].join(', ')}`
          : `${[...touchedClasses][0] || selectedClass?.name || 'Class'} · ${[...touchedExams][0] || 'All Exams'}`;

      const preview = {
        templateType: 'Scholastic Areas',
        filename,
        session: activeSession,
        cls: selectedClass,
        section: selectedSection,
        exam: null,
        isMultiScope: true,
        scopeLabel,
        totalRows: validRows + invalidRows,
        validRows,
        invalidRows,
        duplicateRows,
        newCount,
        existingCount,
        validRecords,
        errors,
        warnings,
      };
      renderImportPreview(mount, preview, appContext, () => {
        legacyWorkbookState = null;
        renderExcelImportModule(container.closest('#main-content'), appContext);
      });
    });
  };

  const processUploadedWorkbook = async (file) => {
    if (!file) {
      showToast('Select an Excel file first.', 'warning');
      return;
    }
    const ab = await file.arrayBuffer();
    const wb = XLSX.read(ab, { type: 'array' });
    const defaultSheet = wb.SheetNames.includes('Marks_Entry')
      ? 'Marks_Entry'
      : wb.SheetNames.includes('CoScholastic_Discipline')
        ? 'CoScholastic_Discipline'
        : wb.SheetNames.find((n) => n !== '_TemplateMeta' && n !== 'Instructions') || wb.SheetNames[0];
    legacyWorkbookState = { wb, sheetName: defaultSheet, filename: file.name };

    const mapperArea = container.querySelector('#legacy-mapper-area');
    const previewMount = container.querySelector('#legacy-preview-mount');
    const unified = await validateCustomMasterWorkbook(wb, file.name, activeSession, {
      classes,
      allSections,
      allExams,
      allSubjects,
      allComponents,
      activeReportFields,
    });
    if (unified) {
      if (mapperArea) mapperArea.innerHTML = '';
      renderUnifiedMasterPreview(
        previewMount,
        unified,
        appContext,
        () => {
          legacyWorkbookState = null;
          renderExcelImportModule(container.closest('#main-content'), appContext);
        },
        () => {
          if (previewMount) previewMount.innerHTML = '';
          renderMapperUI();
        }
      );
    } else {
      if (previewMount) previewMount.innerHTML = '';
      renderMapperUI();
    }
  };

  container.querySelector('#legacy-read-btn')?.addEventListener('click', async () => {
    const file = container.querySelector('#legacy-excel-input')?.files?.[0];
    await processUploadedWorkbook(file);
  });

  container.querySelector('#legacy-excel-input')?.addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (file) await processUploadedWorkbook(file);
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
