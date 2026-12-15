// Standardized Downloadable Excel Templates, Legacy Column-Mapped Import, Validation & Import History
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
  todayISO,
  uid,
} from './utilities.js';

let activeSubTab = 'templates';
let selClassId = '';
let selSectionId = '';
let selExamId = 'ALL';
let selTemplateType = 'scholastic';
let pendingPreview = null;
let legacyWorkbookState = null;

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

  container.innerHTML = `
    <div class="page-header">
      <div>
        <h1 class="page-title">Excel Templates &amp; Marks Import</h1>
        <p class="page-subtitle">Download class-specific Excel templates, upload completed sheets with row-level validation, or map legacy school Excel files.</p>
      </div>
      <div class="page-actions">
        <button type="button" class="btn btn-secondary btn-sm" id="imp-quick-backup-btn">Export Pre-Import Backup</button>
      </div>
    </div>

    <div class="tabs" role="tablist">
      <button type="button" class="tab-btn ${activeSubTab === 'templates' ? 'active' : ''}" data-tab="templates">Standardized Template Download &amp; Upload</button>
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
    await renderStandardTemplateWorkflow(body, appContext, activeSession, sortedClasses, classSections, classExams);
  } else if (activeSubTab === 'legacy') {
    await renderLegacyMapperWorkflow(body, appContext, activeSession, sortedClasses, classSections, classExams);
  } else {
    renderImportHistoryTab(body, history);
  }
}

async function renderStandardTemplateWorkflow(container, appContext, activeSession, classes, classSections, classExams) {
  const selectedClass = classes.find((c) => c.id === selClassId);
  const selectedSection = classSections.find((s) => s.id === selSectionId);

  container.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Step 1: Select Class &amp; Download Standardized Excel Template</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>Templates are generated dynamically using ${escapeHtml(selectedClass?.name || 'selected class')}'s configured subjects, terms, and component max marks.</span>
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
            <option value="coscholastic" ${selTemplateType === 'coscholastic' ? 'selected' : ''}>Co-Scholastic Areas &amp; Attendance</option>
          </select>
        </div>
        <div class="field">
          <label for="tpl-exam">Examination / Term</label>
          <select id="tpl-exam" ${selTemplateType !== 'scholastic' ? 'disabled' : ''}>
            <option value="ALL" ${selExamId === 'ALL' ? 'selected' : ''}>All Active Terms (${classExams.length})</option>
            ${classExams.map((e) => `<option value="${e.id}" ${selExamId === e.id ? 'selected' : ''}>${escapeHtml(e.name)}</option>`).join('')}
          </select>
        </div>
      </div>

      <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;">
        <div class="field-hint">
          Session: <strong>${escapeHtml(activeSession?.name || '—')}</strong> · Class: <strong>${escapeHtml(selectedClass?.name || '—')}</strong> · Section: <strong>${escapeHtml(selectedSection?.name || '—')}</strong>
        </div>
        <button type="button" class="btn btn-primary" id="btn-download-template">Download Excel Template (.xlsx)</button>
      </div>
    </section>

    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Step 2: Upload Filled Template for Validation &amp; Preview</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>No manual column mapping required. Matches students by permanent Student ID / Admission No. and validates every row before saving.</span>
          </div>
        </div>
      </div>

      <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap;">
        <input type="file" id="std-template-upload" accept=".xlsx,.xls" style="max-width:420px;" />
        <button type="button" class="btn btn-secondary" id="btn-validate-upload">Validate &amp; Preview Upload</button>
      </div>
      <div class="field-hint" style="margin-top:8px;">
        Special mark codes supported: numeric values (including 0), <code>AB</code> (Absent), <code>EX</code> (Exempted), or leave blank (Not Entered — never converted to 0).
      </div>
    </section>

    <div id="import-preview-mount"></div>
  `;

  container.querySelector('#tpl-class')?.addEventListener('change', (e) => {
    selClassId = e.target.value;
    selSectionId = '';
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
  });

  container.querySelector('#btn-download-template')?.addEventListener('click', async () => {
    if (!selClassId || !selSectionId) {
      showToast('Select a valid class and section first.', 'warning');
      return;
    }
    if (selTemplateType === 'scholastic') {
      await downloadScholasticTemplate(activeSession, selectedClass, selectedSection, classExams, selExamId);
    } else {
      await downloadCoScholasticTemplate(activeSession, selectedClass, selectedSection);
    }
  });

  container.querySelector('#btn-validate-upload')?.addEventListener('click', async () => {
    const fileInput = container.querySelector('#std-template-upload');
    const file = fileInput?.files?.[0];
    if (!file) {
      showToast('Choose a filled Excel (.xlsx) template file first.', 'warning');
      return;
    }
    pendingPreview = await validateStandardUpload(file, activeSession, selectedClass, selectedSection);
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

async function downloadScholasticTemplate(session, cls, section, classExams, examFilter) {
  const students = await getEnrolledStudents(session.id, cls.id, section.id);
  const subjects = await getSubjectsForClass(cls.id);
  const targetExams = examFilter === 'ALL' ? classExams : classExams.filter((e) => e.id === examFilter);

  if (subjects.length === 0) {
    showToast(`No subjects are assigned to ${cls.name}. Configure subjects in Academic Setup first.`, 'error');
    return;
  }
  if (targetExams.length === 0) {
    showToast(`No active examination terms are assigned to ${cls.name}.`, 'error');
    return;
  }

  // Collect union of all active components across selected exams for this class
  const compHeaderMap = new Map();
  for (const ex of targetExams) {
    const comps = await getClassExamComponents(cls.id, ex.id);
    for (const c of comps) {
      if (!compHeaderMap.has(c.componentId)) {
        compHeaderMap.set(c.componentId, c);
      }
    }
  }
  const orderedComps = sortByOrder(Array.from(compHeaderMap.values()));

  const baseHeaders = [
    'Student ID',
    'Admission No.',
    'Student Name',
    'Class',
    'Section',
    'Roll Number',
    'Academic Session',
    'Subject',
    'Examination / Term',
  ];
  const compHeaders = orderedComps.map((c) => `${c.name} (Max ${c.sampleMaxMarks})`);
  const headers = [...baseHeaders, ...compHeaders];

  // Fetch existing marks to pre-fill if already entered (optional convenience)
  const existingMarks = await getAll('studentMarks');
  const markMap = new Map(existingMarks.map((m) => [m.id, m]));

  const rows = [headers];
  const studentList = students.length > 0 ? students : [
    {
      studentId: 'SAMPLE-ID-001',
      admissionNo: 'SAMPLE-ADM-001',
      name: 'Replace With Enrolled Student',
      rollNumber: '1',
    },
  ];

  for (const st of studentList) {
    for (const ex of targetExams) {
      for (const sub of subjects) {
        const subComps = await getSubjectComponents(cls.id, ex.id, sub.id);
        const subCompIds = new Set(subComps.map((sc) => sc.componentId));
        const row = [
          st.studentId,
          st.admissionNo,
          st.name,
          cls.name,
          section.name,
          st.rollNumber,
          session.name,
          sub.name,
          ex.name,
        ];
        for (const c of orderedComps) {
          if (!subCompIds.has(c.componentId)) {
            row.push('N/A');
          } else {
            const existing = markMap.get(`${session.id}__${ex.id}__${st.studentId}__${sub.id}__${c.componentId}`);
            if (!existing || existing.status === 'not_entered') row.push('');
            else if (existing.status === 'absent') row.push('AB');
            else if (existing.status === 'exempted') row.push('EX');
            else row.push(existing.marks);
          }
        }
        rows.push(row);
      }
    }
  }

  const wb = XLSX.utils.book_new();
  const wsData = XLSX.utils.aoa_to_sheet(rows);
  wsData['!cols'] = headers.map((h, i) => ({ wch: i === 2 || i === 7 ? 24 : i >= 9 ? 18 : 15 }));
  XLSX.utils.book_append_sheet(wb, wsData, 'Scholastic_Marks');

  const instrRows = [
    ['Sister Nivedita Model School — Scholastic Areas Marks Template'],
    ['Template Type', 'SCHOLASTIC_AREAS'],
    ['Academic Session', session.name],
    ['Class', cls.name],
    ['Section', section.name],
    [''],
    ['Configured Subjects for ' + cls.name, subjects.map((s) => s.name).join(', ')],
    ['Configured Examination Terms', targetExams.map((e) => e.name).join(', ')],
    ['Configured Components & Max Marks', orderedComps.map((c) => `${c.name}: ${c.sampleMaxMarks}`).join(' | ')],
    [''],
    ['DATA ENTRY RULES (DO NOT ALTER COLUMN HEADERS):'],
    ['1. Do not rename, remove, or reorder column headings on the Scholastic_Marks sheet.'],
    ['2. Students are matched by Student ID / Admission No. Do not modify Student ID values.'],
    ['3. Enter obtained numeric marks (0 to Component Max Marks).'],
    ['4. Enter AB for Absent, EX for Exempted, or leave blank if not yet entered (blank is NOT treated as zero).'],
    ['5. Do not enter values into N/A cells where a component is not applicable for a subject.'],
  ];
  const wsInstr = XLSX.utils.aoa_to_sheet(instrRows);
  wsInstr['!cols'] = [{ wch: 36 }, { wch: 76 }];
  XLSX.utils.book_append_sheet(wb, wsInstr, 'Instructions');

  const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  downloadBlob(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `SNMS_Scholastic_Template_${sanitizeFilename(cls.name)}_${sanitizeFilename(section.name)}_${sanitizeFilename(session.name)}.xlsx`
  );
  showToast(`Scholastic Excel template downloaded for ${cls.name} — Section ${section.name}.`, 'success');
}

async function downloadCoScholasticTemplate(session, cls, section) {
  const [students, reportFields, existingGrades, existingAtt] = await Promise.all([
    getEnrolledStudents(session.id, cls.id, section.id),
    getAll('reportFields'),
    getAll('studentGrades'),
    getAll('studentAttendance'),
  ]);

  const coScholFields = sortByOrder(reportFields.filter((f) => f.group === 'coScholastic' && f.active !== false));
  const discFields = sortByOrder(reportFields.filter((f) => f.group === 'discipline' && f.active !== false));
  const allEvalFields = [...coScholFields, ...discFields];

  const gradeMap = new Map(existingGrades.map((g) => [g.id, g]));
  const attMap = new Map(existingAtt.map((a) => [a.id, a]));

  const headers = [
    'Student ID',
    'Admission No.',
    'Student Name',
    'Class',
    'Section',
    'Roll Number',
    'Academic Session',
    ...allEvalFields.map((f) => f.name),
    'Remarks',
    'Total Working Days',
    'Attend Days',
    'Issue Date (YYYY-MM-DD)',
  ];

  const rows = [headers];
  for (const st of students) {
    const gRec = gradeMap.get(`${session.id}__${st.studentId}`);
    const aRec = attMap.get(`${session.id}__${st.studentId}`);
    rows.push([
      st.studentId,
      st.admissionNo,
      st.name,
      cls.name,
      section.name,
      st.rollNumber,
      session.name,
      ...allEvalFields.map((f) => gRec?.grades?.[f.id] || ''),
      gRec?.remarks || '',
      aRec?.totalWorkingDays ?? '',
      aRec?.attendDays ?? '',
      gRec?.issueDate || todayISO(),
    ]);
  }

  const wb = XLSX.utils.book_new();
  const wsData = XLSX.utils.aoa_to_sheet(rows);
  wsData['!cols'] = headers.map((h) => ({ wch: h === 'Remarks' ? 36 : Math.max(15, h.length + 3) }));
  XLSX.utils.book_append_sheet(wb, wsData, 'CoScholastic_Attendance');

  const instrRows = [
    ['Sister Nivedita Model School — Co-Scholastic Areas & Attendance Template'],
    ['Template Type', 'COSCHOLASTIC_ATTENDANCE'],
    ['Academic Session', session.name],
    ['Class', cls.name],
    ['Section', section.name],
    [''],
    ['Co-Scholastic Areas', coScholFields.map((f) => `${f.name} (${(f.scale || ['A', 'B', 'C']).join('/')})`).join(', ')],
    ['Discipline Areas', discFields.map((f) => `${f.name} (${(f.scale || ['A', 'B', 'C']).join('/')})`).join(', ')],
    [''],
    ['DATA ENTRY RULES:'],
    ['1. Do not rename or alter the column headers in CoScholastic_Attendance.'],
    ['2. Enter configured 3-point grades (A, B, or C) for Co-Scholastic and Discipline columns.'],
    ['3. Enter actual Total Working Days (> 0) and Attend Days (0 to Total Working Days).'],
    ['4. Attendance Percentage = (Attend Days / Total Working Days) × 100 is calculated automatically.'],
  ];
  const wsInstr = XLSX.utils.aoa_to_sheet(instrRows);
  wsInstr['!cols'] = [{ wch: 30 }, { wch: 76 }];
  XLSX.utils.book_append_sheet(wb, wsInstr, 'Instructions');

  const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  downloadBlob(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `SNMS_CoScholastic_Attendance_${sanitizeFilename(cls.name)}_${sanitizeFilename(section.name)}_${sanitizeFilename(session.name)}.xlsx`
  );
  showToast(`Co-Scholastic & Attendance template downloaded for ${cls.name} — Section ${section.name}.`, 'success');
}

async function validateStandardUpload(file, session, cls, section) {
  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab, { type: 'array' });

  const hasScholSheet = wb.SheetNames.includes('Scholastic_Marks');
  const hasCoSheet = wb.SheetNames.includes('CoScholastic_Attendance');

  if (!hasScholSheet && !hasCoSheet) {
    return {
      fatalError:
        'Unrecognized template structure. Expected worksheet "Scholastic_Marks" or "CoScholastic_Attendance". Download an official template from Step 1, or use the "Custom / Legacy Excel Column Mapper" tab.',
      filename: file.name,
    };
  }

  if (hasScholSheet) {
    return validateScholasticSheet(wb.Sheets['Scholastic_Marks'], file.name, session, cls, section);
  }
  return validateCoScholasticSheet(wb.Sheets['CoScholastic_Attendance'], file.name, session, cls, section);
}

async function validateScholasticSheet(ws, filename, session, cls, section) {
  const rawMatrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (rawMatrix.length < 2) {
    return { fatalError: 'The Scholastic_Marks sheet contains no data rows.', filename };
  }
  const headers = rawMatrix[0].map((h) => String(h).trim());
  const requiredCols = ['Student ID', 'Class', 'Section', 'Academic Session', 'Subject', 'Examination / Term'];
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
  const studentByAdm = new Map(students.map((s) => [s.admissionNo.toLowerCase(), s]));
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

  // Match component columns (headers after index 8, stripping " (Max X)")
  const compColMappings = [];
  headers.forEach((h, idx) => {
    if (requiredCols.includes(h) || ['Admission No.', 'Student Name', 'Roll Number'].includes(h)) return;
    const baseName = h.replace(/\s*\(max\s*[\d.]+\)\s*$/i, '').trim().toLowerCase();
    const comp = compByName.get(baseName);
    if (comp) {
      compColMappings.push({ colIndex: idx, header: h, comp });
    }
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
    const isEmpty = rowArr.every((v) => String(v ?? '').trim() === '');
    if (isEmpty) return;

    const sid = String(rowArr[idxOf('Student ID')] ?? '').trim();
    const adm = idxOf('Admission No.') >= 0 ? String(rowArr[idxOf('Admission No.')] ?? '').trim() : '';
    const rowCls = String(rowArr[idxOf('Class')] ?? '').trim();
    const rowSec = String(rowArr[idxOf('Section')] ?? '').trim();
    const rowSess = String(rowArr[idxOf('Academic Session')] ?? '').trim();
    const rowSub = String(rowArr[idxOf('Subject')] ?? '').trim();
    const rowExam = String(rowArr[idxOf('Examination / Term')] ?? '').trim();

    let rowHasError = false;
    const student = studentById.get(sid.toLowerCase()) || (adm ? studentByAdm.get(adm.toLowerCase()) : null);
    if (!student) {
      errors.push(`Row ${excelRow}: Student ID "${sid}" (Admission "${adm}") is not enrolled in ${cls.name} — Section ${section.name} for session ${session.name}.`);
      invalidRowCount++;
      return;
    }
    if (rowSess && rowSess.toLowerCase() !== session.name.toLowerCase()) {
      errors.push(`Row ${excelRow}: Academic Session "${rowSess}" does not match active session "${session.name}".`);
      rowHasError = true;
    }
    if (rowCls && rowCls.toLowerCase() !== cls.name.toLowerCase()) {
      errors.push(`Row ${excelRow}: Class "${rowCls}" does not match selected class "${cls.name}".`);
      rowHasError = true;
    }
    if (rowSec && rowSec.toLowerCase() !== section.name.toLowerCase()) {
      errors.push(`Row ${excelRow}: Section "${rowSec}" does not match selected section "${section.name}".`);
      rowHasError = true;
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
      if (parsed.status === 'not_entered') {
        continue; // Do not silently convert blanks to zero or overwrite with blank
      }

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

async function validateCoScholasticSheet(ws, filename, session, cls, section) {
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
  const studentByAdm = new Map(students.map((s) => [s.admissionNo.toLowerCase(), s]));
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
    const adm = idxOf('Admission No.') >= 0 ? String(rowArr[idxOf('Admission No.')] ?? '').trim() : '';
    const student = studentById.get(sid.toLowerCase()) || (adm ? studentByAdm.get(adm.toLowerCase()) : null);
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

    const remarks = idxOf('Remarks') >= 0 ? String(rowArr[idxOf('Remarks')] ?? '').trim() : '';
    const issueDate =
      idxOf('Issue Date (YYYY-MM-DD)') >= 0 ? String(rowArr[idxOf('Issue Date (YYYY-MM-DD)')] ?? '').trim() : todayISO();

    if (rowErr) {
      invalidRowCount++;
      return;
    }

    const recId = `${session.id}__${student.studentId}`;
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
        studentId: student.studentId,
        grades: { ...(gradeMap.get(recId)?.grades || {}), ...grades },
        remarks: remarks || gradeMap.get(recId)?.remarks || '',
        issueDate: issueDate || todayISO(),
      },
      attendanceRecord:
        totalWorkingDays !== null
          ? {
              id: recId,
              sessionId: session.id,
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
            <span>${escapeHtml(preview.cls.name)} / Section ${escapeHtml(preview.section.name)}</span>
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
      classSection: `${preview.cls.name} — Section ${preview.section.name}`,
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
            <label for="map-student-id">Student ID / Admission No. Column *</label>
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
        showToast('Map the Student ID / Admission No. column first.', 'error');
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
      const stByAdm = new Map(students.map((s) => [s.admissionNo.toLowerCase(), s]));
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
        const student = stById.get(rawKey.toLowerCase()) || stByAdm.get(rawKey.toLowerCase());
        if (!student) {
          errors.push(`Row ${excelRow}: Student "${rawKey}" not found in ${selectedClass.name} — Section ${selectedSection.name}.`);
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
