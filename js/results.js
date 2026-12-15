// Shared Single-Source-Of-Truth Result Calculation Engine & Consolidated Marks Sheet UI
import * as XLSX from 'xlsx';
import { getAll, getByKey } from './database.js';
import { getEnrolledStudents } from './students.js';
import { getSubjectsForClass } from './subjects.js';
import { getExaminationsForClass } from './examinations.js';
import { computeGradeFromExactPercent, resolveGradingScaleForClass } from './grading.js';
import { resolveEffectiveFormat } from './report_formats.js';
import {
  downloadBlob,
  escapeHtml,
  formatMarkNumber,
  formatPercent,
  roundNumber,
  sanitizeFilename,
  showToast,
  sortByOrder,
} from './utilities.js';

let selClassId = '';
let selSectionId = '';
let viewMode = 'subject_detail'; // 'subject_detail' | 'class_summary'
let selSubjectId = '';

/**
 * Computes complete validated academic results for all enrolled students in a class/section.
 * BOTH the Consolidated Marks Sheet and the PDF Report Card Generator consume this exact output.
 */
export async function computeClassResults({ sessionId, classId, sectionId = '', examIdFilter = null }) {
  const [
    sessions,
    classes,
    sections,
    students,
    subjects,
    classExamsAll,
    allComponents,
    allSC,
    allMarks,
    allGrades,
    allAttendance,
    gradingScales,
    reportFormats,
    reportFields,
    settings,
  ] = await Promise.all([
    getAll('academicSessions'),
    getAll('classes'),
    getAll('sections'),
    getEnrolledStudents(sessionId, classId, sectionId),
    getSubjectsForClass(classId),
    getExaminationsForClass(classId),
    getAll('components'),
    getAll('subjectComponents'),
    getAll('studentMarks'),
    getAll('studentGrades'),
    getAll('studentAttendance'),
    getAll('gradingScales'),
    getAll('reportFormats'),
    getAll('reportFields'),
    getByKey('schoolSettings', 'default'),
  ]);

  const session = sessions.find((s) => s.id === sessionId) || null;
  const cls = classes.find((c) => c.id === classId) || null;
  const section = sectionId ? sections.find((s) => s.id === sectionId) || null : null;
  const exams = examIdFilter
    ? classExamsAll.filter((e) => e.id === examIdFilter)
    : classExamsAll;
  const gradingScale = resolveGradingScaleForClass(gradingScales, classId);
  const reportFormat = resolveEffectiveFormat(reportFormats, classId);
  const compMap = new Map(allComponents.map((c) => [c.id, c]));

  const calcMode = settings?.calculationMode || 'sum';
  const excludeExempted = settings?.excludeExemptedFromMax !== false;
  const decimals = settings?.decimalPlaces ?? 2;

  // Build lookup maps
  const scByExamSubject = new Map();
  for (const sc of allSC) {
    if (sc.classId !== classId || sc.active === false) continue;
    const key = `${sc.examId}__${sc.subjectId}`;
    if (!scByExamSubject.has(key)) scByExamSubject.set(key, []);
    const comp = compMap.get(sc.componentId);
    if (comp) {
      scByExamSubject.get(key).push({
        ...sc,
        componentName: comp.name,
        shortName: comp.shortName || comp.name,
      });
    }
  }
  for (const [k, arr] of scByExamSubject.entries()) {
    scByExamSubject.set(k, sortByOrder(arr));
  }

  const markMap = new Map();
  for (const m of allMarks) {
    if (m.sessionId === sessionId && m.classId === classId) {
      markMap.set(m.id, m);
    }
  }
  const gradeMap = new Map(allGrades.filter((g) => g.sessionId === sessionId).map((g) => [g.studentId, g]));
  const attMap = new Map(allAttendance.filter((a) => a.sessionId === sessionId).map((a) => [a.studentId, a]));

  const studentResults = students.map((st) => {
    const missingItems = [];
    if (!st.name || !st.fatherName || !st.rollNumber) {
      missingItems.push('Required student identity fields (Name, Father Name, or Roll Number)');
    }

    let grandObtained = 0;
    let grandMax = 0;
    let totalMissingMarks = 0;
    let totalEnteredMarks = 0;
    let totalExpectedMarks = 0;

    const subjectResults = subjects.map((sub) => {
      const termResults = exams.map((exam) => {
        const comps = scByExamSubject.get(`${exam.id}__${sub.id}`) || [];
        let termObtained = 0;
        let termMax = 0;
        let termMissing = 0;
        let termAbsentCount = 0;
        let termExemptedCount = 0;

        const componentResults = comps.map((c) => {
          totalExpectedMarks++;
          const markId = `${sessionId}__${exam.id}__${st.studentId}__${sub.id}__${c.componentId}`;
          const rec = markMap.get(markId);
          const status = rec?.status || 'not_entered';
          const marks = status === 'entered' && rec?.marks !== null && rec?.marks !== undefined ? Number(rec.marks) : null;
          const maxM = Number(c.maxMarks) || 0;

          if (status === 'exempted') {
            termExemptedCount++;
            if (!excludeExempted) termMax += maxM;
          } else {
            termMax += maxM;
            if (status === 'entered' && marks !== null) {
              termObtained += marks;
              totalEnteredMarks++;
            } else if (status === 'absent') {
              termAbsentCount++;
              totalEnteredMarks++;
            } else {
              termMissing++;
              totalMissingMarks++;
            }
          }

          return {
            componentId: c.componentId,
            componentName: c.componentName,
            shortName: c.shortName,
            maxMarks: maxM,
            status,
            marks,
            display:
              status === 'entered'
                ? formatMarkNumber(marks)
                : status === 'absent'
                ? 'AB'
                : status === 'exempted'
                ? 'EX'
                : '—',
          };
        });

        const termExactPercent = termMax > 0 && termMissing < comps.length ? (termObtained / termMax) * 100 : null;
        return {
          examId: exam.id,
          examName: exam.name,
          shortName: exam.shortName || exam.name,
          weightage: Number(exam.weightage) || 0,
          components: componentResults,
          obtained: roundNumber(termObtained, 2),
          max: roundNumber(termMax, 2),
          missingCount: termMissing,
          absentCount: termAbsentCount,
          exemptedCount: termExemptedCount,
          exactPercent: termExactPercent,
          grade: termExactPercent !== null ? computeGradeFromExactPercent(termExactPercent, gradingScale) : '—',
        };
      });

      // Aggregate across terms for this subject
      let overallObtained = 0;
      let overallMax = 0;
      let exactPercent = null;
      const subMissing = termResults.reduce((s, t) => s + t.missingCount, 0);

      if (calcMode === 'weighted' && termResults.length > 1) {
        let weightedSum = 0;
        let totalWeight = 0;
        for (const tr of termResults) {
          if (tr.max > 0 && tr.exactPercent !== null && tr.weightage > 0) {
            weightedSum += (tr.exactPercent * tr.weightage) / 100;
            totalWeight += tr.weightage;
          }
        }
        overallMax = roundNumber(totalWeight || 100, 2);
        overallObtained = totalWeight > 0 ? roundNumber(weightedSum, 2) : 0;
        exactPercent = totalWeight > 0 ? (weightedSum / totalWeight) * 100 : null;
      } else {
        for (const tr of termResults) {
          overallObtained += tr.obtained;
          overallMax += tr.max;
        }
        overallObtained = roundNumber(overallObtained, 2);
        overallMax = roundNumber(overallMax, 2);
        exactPercent = overallMax > 0 ? (overallObtained / overallMax) * 100 : null;
      }

      if (subMissing > 0) {
        missingItems.push(`${sub.name}: ${subMissing} component mark(s) not entered`);
      }

      grandObtained += overallObtained;
      grandMax += overallMax;

      const hasAllMissing =
        termResults.every((t) => t.missingCount === t.components.length && t.components.length > 0);

      return {
        subjectId: sub.id,
        subjectName: sub.name,
        subjectCode: sub.code,
        terms: termResults,
        obtained: hasAllMissing ? null : overallObtained,
        max: overallMax,
        missingCount: subMissing,
        exactPercent: hasAllMissing ? null : exactPercent,
        displayPercent: hasAllMissing || exactPercent === null ? '—' : formatPercent(exactPercent, decimals),
        grade: hasAllMissing || exactPercent === null ? '—' : computeGradeFromExactPercent(exactPercent, gradingScale),
      };
    });

    grandObtained = roundNumber(grandObtained, 2);
    grandMax = roundNumber(grandMax, 2);
    const hasCompleteMarks = totalExpectedMarks > 0 && totalMissingMarks === 0;
    const grandExactPercent =
      grandMax > 0 && totalEnteredMarks > 0 ? (grandObtained / grandMax) * 100 : null;
    const grandGrade =
      grandExactPercent !== null ? computeGradeFromExactPercent(grandExactPercent, gradingScale) : '—';

    const gradeRec = gradeMap.get(st.studentId) || null;
    const attRec = attMap.get(st.studentId) || null;
    const attendancePercent =
      attRec && attRec.totalWorkingDays > 0
        ? (Number(attRec.attendDays) / Number(attRec.totalWorkingDays)) * 100
        : null;

    let passStatus = null;
    if (settings?.passRuleEnabled && grandExactPercent !== null && hasCompleteMarks) {
      passStatus = grandExactPercent >= Number(settings.passPercentage || 33) ? 'PASS' : 'NEEDS IMPROVEMENT';
    }

    return {
      student: st,
      subjects: subjectResults,
      grandObtained,
      grandMax,
      grandExactPercent,
      grandDisplayPercent: grandExactPercent !== null ? formatPercent(grandExactPercent, decimals) : '—',
      grandGrade,
      rank: null,
      passStatus,
      totalExpectedMarks,
      totalEnteredMarks,
      totalMissingMarks,
      hasCompleteMarks,
      missingItems,
      isReadyForFinalPdf: hasCompleteMarks && !(!st.name || !st.fatherName || !st.rollNumber),
      coScholasticGrades: gradeRec?.grades || {},
      remarks: gradeRec?.remarks || '',
      issueDate: gradeRec?.issueDate || '',
      attendance: attRec
        ? {
            totalWorkingDays: attRec.totalWorkingDays,
            attendDays: attRec.attendDays,
            exactPercent: attendancePercent,
            displayPercent: attendancePercent !== null ? formatPercent(attendancePercent, 2) : '—',
          }
        : null,
    };
  });

  // Compute ranks ONLY when eligible students have complete marks in the class/section
  const eligibleForRank = studentResults.filter((r) => r.hasCompleteMarks && r.grandExactPercent !== null);
  if (eligibleForRank.length > 0 && eligibleForRank.length === studentResults.length) {
    const sortedForRank = [...eligibleForRank].sort((a, b) => {
      if (b.grandExactPercent !== a.grandExactPercent) return b.grandExactPercent - a.grandExactPercent;
      return b.grandObtained - a.grandObtained;
    });
    let currentRank = 1;
    sortedForRank.forEach((item, idx) => {
      if (
        idx > 0 &&
        roundNumber(item.grandExactPercent, 4) < roundNumber(sortedForRank[idx - 1].grandExactPercent, 4)
      ) {
        currentRank = idx + 1;
      }
      item.rank = currentRank;
    });
  }

  return {
    session,
    cls,
    section,
    subjects,
    exams,
    gradingScale,
    reportFormat,
    reportFields: sortByOrder(reportFields.filter((f) => f.active !== false)),
    settings,
    studentResults,
    scByExamSubject,
  };
}

export async function renderConsolidatedModule(container, appContext) {
  const [classes, sections] = await Promise.all([getAll('classes'), getAll('sections')]);
  const sortedClasses = sortByOrder(classes);
  if (!selClassId || !sortedClasses.some((c) => c.id === selClassId)) {
    selClassId = sortedClasses[0]?.id || '';
  }
  const classSections = sortByOrder(sections.filter((s) => s.classId === selClassId));
  if (selSectionId && !classSections.some((s) => s.id === selSectionId)) {
    selSectionId = '';
  }

  const data = await computeClassResults({
    sessionId: appContext.activeSessionId,
    classId: selClassId,
    sectionId: selSectionId,
  });

  if (!selSubjectId || !data.subjects.some((s) => s.id === selSubjectId)) {
    selSubjectId = data.subjects[0]?.id || '';
  }

  const completeCount = data.studentResults.filter((r) => r.hasCompleteMarks).length;
  const totalStudents = data.studentResults.length;

  container.innerHTML = `
    <div class="page-header">
      <div>
        <h1 class="page-title">Consolidated Marks Sheet</h1>
        <p class="page-subtitle">
          Central academic result ledger — ${escapeHtml(data.cls?.name || '—')} ${data.section ? `· Section ${escapeHtml(data.section.name)}` : '· All Sections'} · ${completeCount}/${totalStudents} student(s) complete
        </p>
      </div>
      <div class="page-actions">
        <button type="button" class="btn btn-primary btn-sm" id="btn-export-consolidated" ${totalStudents === 0 ? 'disabled' : ''}>Export Consolidated Excel (.xlsx)</button>
      </div>
    </div>

    <section class="panel">
      <div class="toolbar">
        <div class="field">
          <label for="con-class">Class</label>
          <select id="con-class">
            ${sortedClasses.map((c) => `<option value="${c.id}" ${c.id === selClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="con-section">Section</label>
          <select id="con-section">
            <option value="">All Sections</option>
            ${classSections.map((s) => `<option value="${s.id}" ${s.id === selSectionId ? 'selected' : ''}>Section ${escapeHtml(s.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="con-view-mode">Ledger View</label>
          <select id="con-view-mode">
            <option value="subject_detail" ${viewMode === 'subject_detail' ? 'selected' : ''}>Subject Detail (Term &amp; Component-Wise)</option>
            <option value="class_summary" ${viewMode === 'class_summary' ? 'selected' : ''}>Class Summary (All Subjects &amp; Rank)</option>
          </select>
        </div>
        ${
          viewMode === 'subject_detail'
            ? `<div class="field">
                 <label for="con-subject">Subject</label>
                 <select id="con-subject">
                   ${data.subjects.map((s) => `<option value="${s.id}" ${s.id === selSubjectId ? 'selected' : ''}>${escapeHtml(s.name)}</option>`).join('')}
                 </select>
               </div>`
            : ''
        }
      </div>

      ${
        totalStudents === 0
          ? `<div class="empty-state"><h3>No Enrolled Students</h3><p>Enroll students in ${escapeHtml(data.cls?.name || 'this class')} to view consolidated results.</p></div>`
          : viewMode === 'subject_detail'
          ? renderSubjectDetailTable(data, selSubjectId)
          : renderClassSummaryTable(data)
      }
    </section>
  `;

  container.querySelector('#con-class')?.addEventListener('change', (e) => {
    selClassId = e.target.value;
    selSectionId = '';
    selSubjectId = '';
    renderConsolidatedModule(container, appContext);
  });
  container.querySelector('#con-section')?.addEventListener('change', (e) => {
    selSectionId = e.target.value;
    renderConsolidatedModule(container, appContext);
  });
  container.querySelector('#con-view-mode')?.addEventListener('change', (e) => {
    viewMode = e.target.value;
    renderConsolidatedModule(container, appContext);
  });
  container.querySelector('#con-subject')?.addEventListener('change', (e) => {
    selSubjectId = e.target.value;
    renderConsolidatedModule(container, appContext);
  });
  container.querySelector('#btn-export-consolidated')?.addEventListener('click', () => {
    exportConsolidatedExcel(data);
  });
}

function renderSubjectDetailTable(data, subjectId) {
  const subject = data.subjects.find((s) => s.id === subjectId);
  if (!subject) return `<div class="empty-state"><h3>No Subjects Configured</h3><p>Assign subjects to this class in Academic Setup.</p></div>`;

  const termHeadersTop = data.exams
    .map((ex) => {
      const comps = data.scByExamSubject.get(`${ex.id}__${subject.id}`) || [];
      return `<th colspan="${comps.length + 1}" class="center">${escapeHtml(ex.name)}</th>`;
    })
    .join('');

  const termHeadersSub = data.exams
    .map((ex) => {
      const comps = data.scByExamSubject.get(`${ex.id}__${subject.id}`) || [];
      const sumMax = comps.reduce((s, c) => s + (Number(c.maxMarks) || 0), 0);
      return (
        comps
          .map((c) => `<th class="center">${escapeHtml(c.shortName)}<br><span class="text-muted" style="font-weight:400;">(${c.maxMarks})</span></th>`)
          .join('') +
        `<th class="num" style="background:#eff6ff;">Term Total<br><span class="text-muted" style="font-weight:400;">(${sumMax})</span></th>`
      );
    })
    .join('');

  return `
    <div class="meta-row" style="margin-bottom:10px;">
      <span><strong>Subject:</strong> ${escapeHtml(subject.name)}</span>
      <span aria-hidden="true">·</span>
      <span><strong>Calculation Mode:</strong> ${data.settings?.calculationMode === 'weighted' ? 'Weighted Terms' : 'Sum of Terms'}</span>
      <span aria-hidden="true">·</span>
      <span><strong>Scale:</strong> ${escapeHtml(data.gradingScale?.name || 'Default')}</span>
    </div>
    <div class="table-wrap">
      <table class="data-table compact bordered">
        <thead>
          <tr>
            <th rowspan="2">Roll</th>
            <th rowspan="2">Student ID</th>
            <th rowspan="2">Student Name</th>
            ${termHeadersTop}
            <th rowspan="2" class="num">Overall Marks</th>
            <th rowspan="2" class="num">Exact %</th>
            <th rowspan="2" class="center">Final Grade</th>
          </tr>
          <tr>${termHeadersSub}</tr>
        </thead>
        <tbody>
          ${data.studentResults
            .map((sr) => {
              const subRes = sr.subjects.find((s) => s.subjectId === subject.id);
              const termCells = (subRes?.terms || [])
                .map((tr) => {
                  const compCells = tr.components
                    .map((c) => `<td class="center text-mono">${escapeHtml(c.display)}</td>`)
                    .join('');
                  return `${compCells}<td class="num text-mono" style="background:#f8fafc;"><strong>${tr.obtained} / ${tr.max}</strong></td>`;
                })
                .join('');
              return `
                <tr>
                  <td class="text-mono"><strong>${escapeHtml(sr.student.rollNumber)}</strong></td>
                  <td class="text-mono">${escapeHtml(sr.student.studentId)}</td>
                  <td><strong>${escapeHtml(sr.student.name)}</strong></td>
                  ${termCells}
                  <td class="num text-mono"><strong>${subRes?.obtained !== null ? `${subRes.obtained} / ${subRes.max}` : '—'}</strong></td>
                  <td class="num text-mono">${escapeHtml(subRes?.displayPercent || '—')}</td>
                  <td class="center text-mono"><strong>${escapeHtml(subRes?.grade || '—')}</strong></td>
                </tr>`;
            })
            .join('')}
        </tbody>
      </table>
    </div>
  `;
}

function renderClassSummaryTable(data) {
  return `
    <div class="table-wrap">
      <table class="data-table compact bordered">
        <thead>
          <tr>
            <th>Roll</th>
            <th>Student Name</th>
            ${data.subjects.map((s) => `<th class="center">${escapeHtml(s.code || s.name)}</th>`).join('')}
            <th class="num">Grand Total</th>
            <th class="num">Overall %</th>
            <th class="center">Grade</th>
            <th class="center">Rank</th>
            <th class="num">Attendance</th>
            <th>Marks Status</th>
          </tr>
        </thead>
        <tbody>
          ${data.studentResults
            .map(
              (sr) => `
            <tr>
              <td class="text-mono"><strong>${escapeHtml(sr.student.rollNumber)}</strong></td>
              <td><strong>${escapeHtml(sr.student.name)}</strong></td>
              ${sr.subjects
                .map(
                  (sub) =>
                    `<td class="center text-mono">${sub.obtained !== null ? `${sub.obtained}/${sub.max}` : '—'} <span class="text-muted">(${escapeHtml(sub.grade)})</span></td>`
                )
                .join('')}
              <td class="num text-mono"><strong>${sr.grandObtained} / ${sr.grandMax}</strong></td>
              <td class="num text-mono"><strong>${escapeHtml(sr.grandDisplayPercent)}</strong></td>
              <td class="center text-mono"><strong>${escapeHtml(sr.grandGrade)}</strong></td>
              <td class="center text-mono">${sr.rank !== null ? `<strong>#${sr.rank}</strong>` : '<span class="text-muted">—</span>'}</td>
              <td class="num text-mono">${sr.attendance ? escapeHtml(sr.attendance.displayPercent) : '—'}</td>
              <td>
                <span class="status-text ${sr.hasCompleteMarks ? 'status-ok' : 'status-warn'}">
                  ${sr.hasCompleteMarks ? 'Complete' : `${sr.totalMissingMarks} missing`}
                </span>
              </td>
            </tr>`
            )
            .join('')}
        </tbody>
      </table>
    </div>
  `;
}

function exportConsolidatedExcel(data) {
  const wb = XLSX.utils.book_new();

  // Sheet 1: Full Class Summary
  const summaryHeaders = [
    'Roll No.',
    'Student ID',
    'Admission No.',
    'Student Name',
    'Section',
    ...data.subjects.flatMap((s) => [`${s.name} Marks`, `${s.name} Grade`]),
    'Grand Obtained',
    'Grand Max',
    'Overall %',
    'Overall Grade',
    'Rank',
    'Attend Days',
    'Working Days',
    'Attendance %',
  ];
  const summaryRows = [summaryHeaders];
  for (const sr of data.studentResults) {
    summaryRows.push([
      sr.student.rollNumber,
      sr.student.studentId,
      sr.student.admissionNo,
      sr.student.name,
      sr.student.sectionName,
      ...sr.subjects.flatMap((sub) => [sub.obtained !== null ? `${sub.obtained}/${sub.max}` : '', sub.grade]),
      sr.grandObtained,
      sr.grandMax,
      sr.grandDisplayPercent,
      sr.grandGrade,
      sr.rank ?? '',
      sr.attendance?.attendDays ?? '',
      sr.attendance?.totalWorkingDays ?? '',
      sr.attendance?.displayPercent ?? '',
    ]);
  }
  const wsSum = XLSX.utils.aoa_to_sheet(summaryRows);
  XLSX.utils.book_append_sheet(wb, wsSum, 'Class_Summary');

  // One detailed term-wise & component-wise sheet per subject
  for (const sub of data.subjects) {
    const subHeaders = ['Roll No.', 'Student ID', 'Student Name'];
    for (const ex of data.exams) {
      const comps = data.scByExamSubject.get(`${ex.id}__${sub.id}`) || [];
      for (const c of comps) {
        subHeaders.push(`${ex.shortName} ${c.shortName} (${c.maxMarks})`);
      }
      subHeaders.push(`${ex.shortName} Total`);
    }
    subHeaders.push('Overall Marks', 'Overall %', 'Final Grade');

    const rows = [subHeaders];
    for (const sr of data.studentResults) {
      const subRes = sr.subjects.find((x) => x.subjectId === sub.id);
      const row = [sr.student.rollNumber, sr.student.studentId, sr.student.name];
      for (const tr of subRes?.terms || []) {
        for (const c of tr.components) {
          row.push(c.status === 'entered' ? c.marks : c.display);
        }
        row.push(`${tr.obtained}/${tr.max}`);
      }
      row.push(subRes?.obtained !== null ? `${subRes.obtained}/${subRes.max}` : '', subRes?.displayPercent || '', subRes?.grade || '');
      rows.push(row);
    }
    const safeSheet = sanitizeFilename(sub.name).slice(0, 28) || sub.code;
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), safeSheet);
  }

  const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const secPart = data.section ? `_Sec_${data.section.name}` : '_AllSections';
  downloadBlob(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `SNMS_Consolidated_${sanitizeFilename(data.cls?.name || 'Class')}${secPart}_${sanitizeFilename(data.session?.name || '')}.xlsx`
  );
  showToast('Consolidated marks sheet exported to Excel.', 'success');
}
