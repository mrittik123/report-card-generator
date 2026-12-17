// Manual Spreadsheet-Like Marks Entry & Co-Scholastic / Attendance Entry Module
import { getAll, putMany } from './database.js';
import { getEnrolledStudents } from './students.js';
import { getSubjectsForClass } from './subjects.js';
import { getExaminationsForClass } from './examinations.js';
import { getSubjectComponents } from './components.js';
import {
  displayMarkCell,
  escapeHtml,
  parseMarkInput,
  roundNumber,
  showToast,
  sortByOrder,
} from './utilities.js';

let currentTab = 'scholastic';
let entryMode = 'subject'; // 'subject' (all students for 1 subject) | 'student' (all subjects for 1 student)
let selClassId = '';
let selSectionId = '';
let selExamId = '';
let selSubjectId = '';
let selStudentId = '';
let searchFilter = '';

export async function renderMarksModule(container, appContext) {
  const [classes, sections] = await Promise.all([getAll('classes'), getAll('sections')]);
  const sortedClasses = sortByOrder(classes);
  if (!selClassId || !sortedClasses.some((c) => c.id === selClassId)) {
    selClassId = sortedClasses[0]?.id || '';
  }
  const classSections = sortByOrder(sections.filter((s) => s.classId === selClassId));
  if (!selSectionId || !classSections.some((s) => s.id === selSectionId)) {
    selSectionId = classSections[0]?.id || '';
  }

  container.innerHTML = `
    <div class="page-header">
      <div>
        <h1 class="page-title">Marks &amp; Attendance Entry</h1>
        <p class="page-subtitle">Enter or edit component-wise scholastic marks, Co-Scholastic grades, Discipline grades, Attendance, and Remarks.</p>
      </div>
    </div>

    <div class="tabs" role="tablist">
      <button type="button" class="tab-btn ${currentTab === 'scholastic' ? 'active' : ''}" data-tab="scholastic">Scholastic Marks Grid</button>
      <button type="button" class="tab-btn ${currentTab === 'coscholastic' ? 'active' : ''}" data-tab="coscholastic">Co-Scholastic, Discipline &amp; Attendance</button>
    </div>

    <div id="marks-tab-body"></div>
  `;

  container.querySelectorAll('.tab-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      currentTab = btn.dataset.tab;
      renderMarksModule(container, appContext);
    });
  });

  const body = container.querySelector('#marks-tab-body');
  if (currentTab === 'scholastic') {
    await renderScholasticEntry(body, appContext, sortedClasses, classSections);
  } else {
    await renderCoScholasticEntry(body, appContext, sortedClasses, classSections);
  }
}

async function renderScholasticEntry(container, appContext, classes, classSections) {
  const [subjects, exams, students, allMarks] = await Promise.all([
    getSubjectsForClass(selClassId),
    getExaminationsForClass(selClassId),
    getEnrolledStudents(appContext.activeSessionId, selClassId, selSectionId),
    getAll('studentMarks'),
  ]);

  if (!selExamId || !exams.some((e) => e.id === selExamId)) {
    selExamId = exams[0]?.id || '';
  }
  if (!selSubjectId || !subjects.some((s) => s.id === selSubjectId)) {
    selSubjectId = subjects[0]?.id || '';
  }
  if (!selStudentId || !students.some((s) => s.studentId === selStudentId)) {
    selStudentId = students[0]?.studentId || '';
  }

  const markMap = new Map(allMarks.map((m) => [m.id, m]));
  const filteredStudents = searchFilter.trim()
    ? students.filter(
        (s) =>
          s.name.toLowerCase().includes(searchFilter.toLowerCase()) ||
          String(s.rollNumber).toLowerCase().includes(searchFilter.toLowerCase()) ||
          s.studentId.toLowerCase().includes(searchFilter.toLowerCase())
      )
    : students;

  let gridHtml = '';
  if (students.length === 0) {
    gridHtml = `<div class="empty-state"><h3>No Students Enrolled</h3><p>Add or import students for this class and section in Student Master first.</p></div>`;
  } else if (exams.length === 0 || subjects.length === 0) {
    gridHtml = `<div class="empty-state"><h3>Academic Structure Incomplete</h3><p>Ensure active subjects and examination terms are configured for this class in Academic Setup.</p></div>`;
  } else if (entryMode === 'subject') {
    const comps = await getSubjectComponents(selClassId, selExamId, selSubjectId);
    const totalMax = comps.reduce((sum, c) => sum + (Number(c.maxMarks) || 0), 0);
    gridHtml = `
      <div class="table-wrap">
        <table class="data-table compact bordered">
          <thead>
            <tr>
              <th style="width:60px;">Roll</th>
              <th style="width:130px;">Student ID</th>
              <th>Student Name</th>
              ${comps
                .map(
                  (c) => `<th class="center">${escapeHtml(c.shortName)}<br><span class="text-muted" style="font-weight:400;">Max ${c.maxMarks}</span></th>`
                )
                .join('')}
              <th class="num">Total (${totalMax})</th>
            </tr>
          </thead>
          <tbody>
            ${filteredStudents
              .map((st) => {
                let rowSum = 0;
                let hasAny = false;
                const cells = comps
                  .map((c) => {
                    const key = `${appContext.activeSessionId}__${selExamId}__${st.studentId}__${selSubjectId}__${c.componentId}`;
                    const rec = markMap.get(key);
                    const val = displayMarkCell(rec);
                    if (rec?.status === 'entered' && rec.marks !== null) {
                      rowSum += Number(rec.marks);
                      hasAny = true;
                    }
                    const clsStatus = rec?.status === 'absent' ? 'status-ab' : rec?.status === 'exempted' ? 'status-ex' : '';
                    return `
                      <td class="center">
                        <input type="text"
                          class="mark-input scholastic-cell ${clsStatus}"
                          data-student="${st.studentId}"
                          data-subject="${selSubjectId}"
                          data-comp="${c.componentId}"
                          data-max="${c.maxMarks}"
                          value="${escapeHtml(val)}"
                          placeholder="—"
                          aria-label="${escapeHtml(st.name)} ${escapeHtml(c.name)}" />
                      </td>`;
                  })
                  .join('');
                return `
                  <tr data-row-key="${st.studentId}">
                    <td class="text-mono"><strong>${escapeHtml(st.rollNumber)}</strong></td>
                    <td class="text-mono">${escapeHtml(st.studentId)}</td>
                    <td>${escapeHtml(st.name)}</td>
                    ${cells}
                    <td class="num text-mono"><strong class="row-total" data-row-key="${st.studentId}">${hasAny ? roundNumber(rowSum, 2) : '—'}</strong></td>
                  </tr>`;
              })
              .join('')}
          </tbody>
        </table>
      </div>
    `;
  } else {
    // Student-wise view (all subjects for one selected student)
    const activeStudent = students.find((s) => s.studentId === selStudentId) || students[0];
    const rowsHtml = [];
    for (const sub of subjects) {
      const comps = await getSubjectComponents(selClassId, selExamId, sub.id);
      const totalMax = comps.reduce((sum, c) => sum + (Number(c.maxMarks) || 0), 0);
      let rowSum = 0;
      let hasAny = false;
      const compInputs = comps
        .map((c) => {
          const key = `${appContext.activeSessionId}__${selExamId}__${activeStudent.studentId}__${sub.id}__${c.componentId}`;
          const rec = markMap.get(key);
          const val = displayMarkCell(rec);
          if (rec?.status === 'entered' && rec.marks !== null) {
            rowSum += Number(rec.marks);
            hasAny = true;
          }
          const clsStatus = rec?.status === 'absent' ? 'status-ab' : rec?.status === 'exempted' ? 'status-ex' : '';
          return `
            <div style="display:inline-flex;flex-direction:column;align-items:center;gap:3px;">
              <span style="font-size:11px;color:var(--text-muted);">${escapeHtml(c.shortName)} (${c.maxMarks})</span>
              <input type="text"
                class="mark-input scholastic-cell ${clsStatus}"
                data-student="${activeStudent.studentId}"
                data-subject="${sub.id}"
                data-comp="${c.componentId}"
                data-max="${c.maxMarks}"
                value="${escapeHtml(val)}"
                placeholder="—" />
            </div>`;
        })
        .join('');
      rowsHtml.push(`
        <tr data-row-key="${sub.id}">
          <td><strong>${escapeHtml(sub.name)}</strong></td>
          <td><div style="display:flex;gap:12px;flex-wrap:wrap;padding:4px 0;">${compInputs}</div></td>
          <td class="num text-mono"><strong class="row-total" data-row-key="${sub.id}">${hasAny ? roundNumber(rowSum, 2) : '—'}</strong> / ${totalMax}</td>
        </tr>
      `);
    }
    gridHtml = `
      <div class="table-wrap">
        <table class="data-table bordered">
          <thead>
            <tr>
              <th style="width:200px;">Subject</th>
              <th>Examination Components</th>
              <th class="num" style="width:120px;">Subject Total</th>
            </tr>
          </thead>
          <tbody>${rowsHtml.join('')}</tbody>
        </table>
      </div>
    `;
  }

  container.innerHTML = `
    <section class="panel">
      <div class="toolbar">
        <div class="field">
          <label for="mk-class">Class</label>
          <select id="mk-class">
            ${classes.map((c) => `<option value="${c.id}" ${c.id === selClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="mk-section">Section</label>
          <select id="mk-section">
            ${classSections.map((s) => `<option value="${s.id}" ${s.id === selSectionId ? 'selected' : ''}>Section ${escapeHtml(s.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="mk-exam">Examination Term</label>
          <select id="mk-exam">
            ${exams.map((e) => `<option value="${e.id}" ${e.id === selExamId ? 'selected' : ''}>${escapeHtml(e.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="mk-mode">Entry View</label>
          <select id="mk-mode">
            <option value="subject" ${entryMode === 'subject' ? 'selected' : ''}>Subject-Wise (Class Grid)</option>
            <option value="student" ${entryMode === 'student' ? 'selected' : ''}>Student-Wise (All Subjects)</option>
          </select>
        </div>
        ${
          entryMode === 'subject'
            ? `<div class="field">
                 <label for="mk-subject">Subject</label>
                 <select id="mk-subject">
                   ${subjects.map((s) => `<option value="${s.id}" ${s.id === selSubjectId ? 'selected' : ''}>${escapeHtml(s.name)}</option>`).join('')}
                 </select>
               </div>
               <div class="field" style="min-width:170px;">
                 <label for="mk-search">Filter Roll / Name</label>
                 <input type="search" id="mk-search" value="${escapeHtml(searchFilter)}" placeholder="Search..." />
               </div>`
            : `<div class="field" style="min-width:220px;">
                 <label for="mk-student">Student</label>
                 <select id="mk-student">
                   ${students.map((st) => `<option value="${st.studentId}" ${st.studentId === selStudentId ? 'selected' : ''}>Roll ${escapeHtml(st.rollNumber)} — ${escapeHtml(st.name)}</option>`).join('')}
                 </select>
               </div>`
        }
        <div class="toolbar-spacer"></div>
        <button type="button" class="btn btn-primary" id="btn-save-scholastic-marks">Save Marks</button>
      </div>

      <div class="meta-row" style="margin-bottom:12px;">
        <span>Accepted entries: numeric score (including 0)</span>
        <span aria-hidden="true">·</span>
        <span><strong>AB</strong> = Absent</span>
        <span aria-hidden="true">·</span>
        <span><strong>EX</strong> = Exempted</span>
        <span aria-hidden="true">·</span>
        <span>Blank = Not Entered (not treated as 0)</span>
      </div>

      ${gridHtml}
    </section>
  `;

  const rerender = () => renderMarksModule(container.closest('#main-content'), appContext);
  container.querySelector('#mk-class')?.addEventListener('change', (e) => {
    selClassId = e.target.value;
    selSectionId = '';
    selSubjectId = '';
    selStudentId = '';
    rerender();
  });
  container.querySelector('#mk-section')?.addEventListener('change', (e) => {
    selSectionId = e.target.value;
    selStudentId = '';
    rerender();
  });
  container.querySelector('#mk-exam')?.addEventListener('change', (e) => {
    selExamId = e.target.value;
    rerender();
  });
  container.querySelector('#mk-mode')?.addEventListener('change', (e) => {
    entryMode = e.target.value;
    rerender();
  });
  container.querySelector('#mk-subject')?.addEventListener('change', (e) => {
    selSubjectId = e.target.value;
    rerender();
  });
  container.querySelector('#mk-student')?.addEventListener('change', (e) => {
    selStudentId = e.target.value;
    rerender();
  });
  container.querySelector('#mk-search')?.addEventListener('input', (e) => {
    searchFilter = e.target.value;
    rerender();
  });

  // Live cell validation & row totals
  container.querySelectorAll('.scholastic-cell').forEach((inp) => {
    inp.addEventListener('input', () => {
      const parsed = parseMarkInput(inp.value, Number(inp.dataset.max));
      inp.classList.remove('invalid', 'status-ab', 'status-ex');
      if (parsed.status === 'invalid') inp.classList.add('invalid');
      if (parsed.status === 'absent') inp.classList.add('status-ab');
      if (parsed.status === 'exempted') inp.classList.add('status-ex');

      const tr = inp.closest('tr');
      const rowKey = tr?.dataset.rowKey;
      if (tr && rowKey) {
        let sum = 0;
        let hasAny = false;
        tr.querySelectorAll('.scholastic-cell').forEach((cell) => {
          const p = parseMarkInput(cell.value, Number(cell.dataset.max));
          if (p.status === 'entered' && p.marks !== null) {
            sum += p.marks;
            hasAny = true;
          }
        });
        const totalEl = tr.querySelector('.row-total');
        if (totalEl) totalEl.textContent = hasAny ? String(roundNumber(sum, 2)) : '—';
      }
    });
  });

  container.querySelector('#btn-save-scholastic-marks')?.addEventListener('click', async () => {
    const inputs = Array.from(container.querySelectorAll('.scholastic-cell'));
    const toPut = [];
    const errors = [];
    const now = new Date().toISOString();

    for (const inp of inputs) {
      const maxMarks = Number(inp.dataset.max);
      const parsed = parseMarkInput(inp.value, maxMarks);
      if (parsed.status === 'invalid') {
        inp.classList.add('invalid');
        errors.push(`${inp.dataset.student}: ${parsed.error}`);
        continue;
      }
      toPut.push({
        id: `${appContext.activeSessionId}__${selExamId}__${inp.dataset.student}__${inp.dataset.subject}__${inp.dataset.comp}`,
        sessionId: appContext.activeSessionId,
        classId: selClassId,
        examId: selExamId,
        studentId: inp.dataset.student,
        subjectId: inp.dataset.subject,
        componentId: inp.dataset.comp,
        status: parsed.status,
        marks: parsed.marks,
        updatedAt: now,
      });
    }

    if (errors.length > 0) {
      showToast(`Fix ${errors.length} invalid entry(s) highlighted in red before saving. (${errors[0]})`, 'error', 5000);
      return;
    }

    await putMany('studentMarks', toPut);
    showToast(`Saved ${toPut.length} mark cell(s) to IndexedDB.`, 'success');
  });
}

async function renderCoScholasticEntry(container, appContext, classes, classSections) {
  const [students, exams, reportFields, existingGrades, existingAtt] = await Promise.all([
    getEnrolledStudents(appContext.activeSessionId, selClassId, selSectionId),
    getExaminationsForClass(selClassId),
    getAll('reportFields'),
    getAll('studentGrades'),
    getAll('studentAttendance'),
  ]);

  if (!selExamId || !exams.some((e) => e.id === selExamId)) {
    selExamId = exams[0]?.id || '';
  }

  const coFields = sortByOrder(reportFields.filter((f) => f.group === 'coScholastic' && f.active !== false));
  const discFields = sortByOrder(reportFields.filter((f) => f.group === 'discipline' && f.active !== false));
  const allEvalFields = [...coFields, ...discFields];

  const gradeMap = new Map(existingGrades.map((g) => [g.id, g]));
  const attMap = new Map(existingAtt.map((a) => [a.id, a]));

  container.innerHTML = `
    <section class="panel">
      <div class="toolbar">
        <div class="field">
          <label for="co-class">Class</label>
          <select id="co-class">
            ${classes.map((c) => `<option value="${c.id}" ${c.id === selClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="co-section">Section</label>
          <select id="co-section">
            ${classSections.map((s) => `<option value="${s.id}" ${s.id === selSectionId ? 'selected' : ''}>Section ${escapeHtml(s.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="co-exam">Examination Term</label>
          <select id="co-exam">
            ${exams.map((e) => `<option value="${e.id}" ${e.id === selExamId ? 'selected' : ''}>${escapeHtml(e.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field" style="width:160px;">
          <label for="co-default-days">Set Working Days (All)</label>
          <input type="number" id="co-default-days" min="1" placeholder="e.g., 100" />
        </div>
        <button type="button" class="btn btn-secondary btn-sm" id="btn-apply-working-days">Apply</button>
        <div class="toolbar-spacer"></div>
        <button type="button" class="btn btn-primary" id="btn-save-coscholastic" ${students.length === 0 || exams.length === 0 ? 'disabled' : ''}>Save All Changes</button>
      </div>

      ${
        students.length === 0
          ? `<div class="empty-state"><h3>No Students Enrolled</h3><p>Add students to this class and section first.</p></div>`
          : exams.length === 0
          ? `<div class="empty-state"><h3>No Examination Terms</h3><p>Configure active examination terms for this class in Academic Setup first.</p></div>`
          : `
      <div class="table-wrap">
        <table class="data-table compact bordered">
          <thead>
            <tr>
              <th>Roll</th>
              <th style="min-width:140px;">Student Name</th>
              ${allEvalFields.map((f) => `<th class="center" style="min-width:92px;">${escapeHtml(f.name)}</th>`).join('')}
              <th class="center" style="min-width:86px;">Working Days</th>
              <th class="center" style="min-width:86px;">Attend Days</th>
              <th class="num" style="min-width:74px;">Att. %</th>
              <th style="min-width:210px;">Remarks (Optional)</th>
            </tr>
          </thead>
          <tbody>
            ${students
              .map((st) => {
                const key = `${appContext.activeSessionId}__${selExamId}__${st.studentId}`;
                const gRec = gradeMap.get(key);
                const aRec = attMap.get(key);
                const totalDays = aRec?.totalWorkingDays ?? '';
                const attendDays = aRec?.attendDays ?? '';
                const pct =
                  totalDays > 0 && attendDays !== ''
                    ? `${roundNumber((Number(attendDays) / Number(totalDays)) * 100, 2).toFixed(2)}%`
                    : '—';
                return `
                  <tr data-co-student="${st.studentId}">
                    <td class="text-mono"><strong>${escapeHtml(st.rollNumber)}</strong></td>
                    <td><strong>${escapeHtml(st.name)}</strong></td>
                    ${allEvalFields
                      .map((f) => {
                        const val = gRec?.grades?.[f.id] || '';
                        const opts = f.scale || ['A', 'B', 'C'];
                        return `
                          <td class="center">
                            <select class="co-grade-sel" data-field-id="${f.id}" style="width:68px;padding:4px 6px;">
                              <option value="">—</option>
                              ${opts.map((o) => `<option value="${escapeHtml(o)}" ${val === o ? 'selected' : ''}>${escapeHtml(o)}</option>`).join('')}
                            </select>
                          </td>`;
                      })
                      .join('')}
                    <td class="center">
                      <input type="number" min="1" class="co-total-days mark-input" value="${escapeHtml(totalDays)}" />
                    </td>
                    <td class="center">
                      <input type="number" min="0" class="co-attend-days mark-input" value="${escapeHtml(attendDays)}" />
                    </td>
                    <td class="num text-mono"><span class="co-att-pct">${pct}</span></td>
                    <td>
                      <input type="text" class="co-remarks" value="${escapeHtml(gRec?.remarks || '')}" placeholder="Optional remarks (leave blank if none)" />
                    </td>
                  </tr>`;
              })
              .join('')}
          </tbody>
        </table>
      </div>
      `
      }
    </section>
  `;

  const rerender = () => renderMarksModule(container.closest('#main-content'), appContext);
  container.querySelector('#co-class')?.addEventListener('change', (e) => {
    selClassId = e.target.value;
    selSectionId = '';
    rerender();
  });
  container.querySelector('#co-section')?.addEventListener('change', (e) => {
    selSectionId = e.target.value;
    rerender();
  });
  container.querySelector('#co-exam')?.addEventListener('change', (e) => {
    selExamId = e.target.value;
    rerender();
  });

  const updateRowAtt = (tr) => {
    const tInp = tr.querySelector('.co-total-days');
    const aInp = tr.querySelector('.co-attend-days');
    const pctEl = tr.querySelector('.co-att-pct');
    tInp.classList.remove('invalid');
    aInp.classList.remove('invalid');
    const t = tInp.value === '' ? null : Number(tInp.value);
    const a = aInp.value === '' ? null : Number(aInp.value);
    if (t === null && a === null) {
      pctEl.textContent = '—';
      return;
    }
    if (!t || t <= 0 || a === null || a < 0 || a > t) {
      if (!t || t <= 0) tInp.classList.add('invalid');
      if (a === null || a < 0 || (t && a > t)) aInp.classList.add('invalid');
      pctEl.textContent = 'Invalid';
      return;
    }
    pctEl.textContent = `${roundNumber((a / t) * 100, 2).toFixed(2)}%`;
  };

  container.querySelectorAll('.co-total-days, .co-attend-days').forEach((inp) => {
    inp.addEventListener('input', () => updateRowAtt(inp.closest('tr')));
  });

  container.querySelector('#btn-apply-working-days')?.addEventListener('click', () => {
    const days = Number(container.querySelector('#co-default-days').value);
    if (!days || days <= 0) {
      showToast('Enter a positive number of working days.', 'warning');
      return;
    }
    container.querySelectorAll('tr[data-co-student]').forEach((tr) => {
      const tInp = tr.querySelector('.co-total-days');
      if (tInp) {
        tInp.value = String(days);
        updateRowAtt(tr);
      }
    });
  });

  container.querySelector('#btn-save-coscholastic')?.addEventListener('click', async () => {
    if (!selExamId) {
      showToast('Select an examination term first.', 'warning');
      return;
    }
    const rows = Array.from(container.querySelectorAll('tr[data-co-student]'));
    const gradeRecs = [];
    const attRecs = [];
    const errors = [];

    for (const tr of rows) {
      const studentId = tr.dataset.coStudent;
      const recId = `${appContext.activeSessionId}__${selExamId}__${studentId}`;
      const grades = {};
      tr.querySelectorAll('.co-grade-sel').forEach((sel) => {
        if (sel.value) grades[sel.dataset.fieldId] = sel.value;
      });
      const remarks = tr.querySelector('.co-remarks')?.value.trim() || '';

      const tRaw = tr.querySelector('.co-total-days')?.value.trim() || '';
      const aRaw = tr.querySelector('.co-attend-days')?.value.trim() || '';
      if (tRaw !== '' || aRaw !== '') {
        const t = Number(tRaw);
        const a = Number(aRaw);
        if (Number.isNaN(t) || t <= 0 || Number.isNaN(a) || a < 0 || a > t) {
          errors.push(`Invalid attendance for student ${studentId} (Working Days must be > 0 and Attend Days ≤ Working Days).`);
          continue;
        }
        attRecs.push({
          id: recId,
          sessionId: appContext.activeSessionId,
          examId: selExamId,
          studentId,
          totalWorkingDays: t,
          attendDays: a,
        });
      }

      gradeRecs.push({
        id: recId,
        sessionId: appContext.activeSessionId,
        examId: selExamId,
        studentId,
        grades,
        remarks,
      });
    }

    if (errors.length > 0) {
      showToast(errors[0], 'error', 5000);
      return;
    }

    await putMany('studentGrades', gradeRecs);
    if (attRecs.length > 0) await putMany('studentAttendance', attRecs);
    showToast(`Saved Co-Scholastic, Discipline, Remarks & Attendance for ${gradeRecs.length} student(s).`, 'success');
  });
}
