// Configuration-Driven PDF Report Card Generator (jsPDF + jsPDF-AutoTable + pdf-lib Merge + JSZip)
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import { PDFDocument } from 'pdf-lib';
import JSZip from 'jszip';
import { getAll, getMetadata, setMetadata } from './database.js';
import { computeClassResults } from './results.js';
import {
  downloadBlob,
  escapeHtml,
  formatDate,
  sanitizeFilename,
  showToast,
  sortByOrder,
  todayISO,
} from './utilities.js';

let selClassId = '';
let selSectionId = '';
let selExamFilter = 'ALL';
let previewStudentId = '';
let overrideIssueDate = '';

export async function renderReportCardModule(container, appContext) {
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
    examIdFilter: selExamFilter === 'ALL' ? null : selExamFilter,
  });

  // Also fetch all class exams so dropdown lists all options
  const allClassExams = (await getAll('examinations')).filter(
    (e) => e.isActive !== false && Array.isArray(e.classIds) && e.classIds.includes(selClassId)
  );

  if (!previewStudentId || !data.studentResults.some((r) => r.student.studentId === previewStudentId)) {
    previewStudentId = data.studentResults[0]?.student.studentId || '';
  }

  const readyStudents = data.studentResults.filter((r) => r.isReadyForFinalPdf);
  const incompleteStudents = data.studentResults.filter((r) => !r.isReadyForFinalPdf);
  const activePreview = data.studentResults.find((r) => r.student.studentId === previewStudentId) || null;

  container.innerHTML = `
    <div class="page-header">
      <div>
        <h1 class="page-title">Report Card Generator</h1>
        <p class="page-subtitle">
          Preview and export A4 report cards using ${escapeHtml(data.reportFormat?.name || 'Configured Format')} — guaranteed identical to Consolidated Marks Sheet.
        </p>
      </div>
    </div>

    <section class="panel">
      <div class="toolbar">
        <div class="field">
          <label for="rc-class">Class</label>
          <select id="rc-class">
            ${sortedClasses.map((c) => `<option value="${c.id}" ${c.id === selClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="rc-section">Section</label>
          <select id="rc-section">
            <option value="">Entire Class (All Sections)</option>
            ${classSections.map((s) => `<option value="${s.id}" ${s.id === selSectionId ? 'selected' : ''}>Section ${escapeHtml(s.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="rc-exam">Examination Scope</label>
          <select id="rc-exam">
            <option value="ALL" ${selExamFilter === 'ALL' ? 'selected' : ''}>All Active Class Terms (${allClassExams.length})</option>
            ${sortByOrder(allClassExams)
              .map((e) => `<option value="${e.id}" ${selExamFilter === e.id ? 'selected' : ''}>${escapeHtml(e.name)}</option>`)
              .join('')}
          </select>
        </div>
        <div class="field" style="width:155px;">
          <label for="rc-issue-date">Issue Date Override</label>
          <input type="date" id="rc-issue-date" value="${escapeHtml(overrideIssueDate)}" />
        </div>
      </div>

      <div class="grid-4" style="margin-bottom:16px;">
        <div class="stat-card">
          <span class="stat-label">Session &amp; Class</span>
          <span class="stat-value" style="font-size:17px;">${escapeHtml(data.cls?.name || '—')} ${data.section ? `/ ${escapeHtml(data.section.name)}` : '(All)'}</span>
          <span class="stat-meta">${escapeHtml(data.session?.name || '—')} · ${escapeHtml(data.reportFormat?.code || 'Format 0')}</span>
        </div>
        <div class="stat-card">
          <span class="stat-label">Total Students</span>
          <span class="stat-value">${data.studentResults.length}</span>
          <span class="stat-meta">Ordered by Roll Number</span>
        </div>
        <div class="stat-card">
          <span class="stat-label">Ready for Final PDF</span>
          <span class="stat-value" style="color:var(--status-success);">${readyStudents.length}</span>
          <span class="stat-meta">All mandatory marks complete</span>
        </div>
        <div class="stat-card">
          <span class="stat-label">Missing Marks Warnings</span>
          <span class="stat-value" style="color:${incompleteStudents.length > 0 ? 'var(--status-danger)' : 'var(--text-muted)'};">${incompleteStudents.length}</span>
          <span class="stat-meta">${incompleteStudents.length > 0 ? 'Blocked from final PDF' : 'No warnings'}</span>
        </div>
      </div>

      ${
        incompleteStudents.length > 0
          ? `<div class="notice notice-warning" style="display:block;">
               <strong>Mandatory Data Missing (${incompleteStudents.length} student(s)):</strong> Final PDFs cannot be generated for students with missing mandatory marks or missing required student details. Complete their marks in Marks Entry first.
               <ul style="margin:6px 0 0 18px;padding:0;font-size:12.5px;">
                 ${incompleteStudents
                   .slice(0, 8)
                   .map(
                     (r) =>
                       `<li><strong>Roll ${escapeHtml(r.student.rollNumber)} — ${escapeHtml(r.student.name)}:</strong> ${escapeHtml(r.missingItems.slice(0, 3).join('; '))}</li>`
                   )
                   .join('')}
               </ul>
             </div>`
          : ''
      }

      ${
        data.studentResults.length === 0
          ? `<div class="empty-state"><h3>No Students Enrolled</h3><p>Add students in Student Master to generate report cards.</p></div>`
          : `
      <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;margin-bottom:12px;flex-wrap:wrap;">
        <div class="meta-row">
          <label class="checkbox-row" style="padding:0;">
            <input type="checkbox" id="rc-select-all" checked />
            <span>Select all ready students (<span id="rc-selected-count">${readyStudents.length}</span> selected)</span>
          </label>
        </div>
        <div class="action-group" style="flex-wrap:wrap;">
          <button type="button" class="btn btn-primary btn-sm" id="btn-export-merged" ${readyStudents.length === 0 ? 'disabled' : ''}>Download Merged PDF (All Selected)</button>
          <button type="button" class="btn btn-secondary btn-sm" id="btn-export-zip" ${readyStudents.length === 0 ? 'disabled' : ''}>Download ZIP of Individual PDFs</button>
          <button type="button" class="btn btn-secondary btn-sm" id="btn-export-separate" ${readyStudents.length === 0 ? 'disabled' : ''}>Download Separate PDFs</button>
        </div>
      </div>

      <div class="table-wrap">
        <table class="data-table compact">
          <thead>
            <tr>
              <th style="width:36px;">Sel</th>
              <th>Roll</th>
              <th>Student ID</th>
              <th>Student Name</th>
              <th>Sec</th>
              <th class="num">Marks</th>
              <th class="num">%</th>
              <th class="center">Grade</th>
              <th class="center">Rank</th>
              <th>Readiness</th>
              <th class="num">Actions</th>
            </tr>
          </thead>
          <tbody>
            ${data.studentResults
              .map(
                (r) => `
              <tr style="${r.student.studentId === previewStudentId ? 'background:var(--brand-blue-tint);' : ''}">
                <td>
                  <input type="checkbox" class="rc-student-chk" value="${r.student.studentId}" ${r.isReadyForFinalPdf ? 'checked' : 'disabled'} />
                </td>
                <td class="text-mono"><strong>${escapeHtml(r.student.rollNumber)}</strong></td>
                <td class="text-mono">${escapeHtml(r.student.studentId)}</td>
                <td><strong>${escapeHtml(r.student.name)}</strong></td>
                <td>${escapeHtml(r.student.sectionName)}</td>
                <td class="num text-mono">${r.grandObtained} / ${r.grandMax}</td>
                <td class="num text-mono">${escapeHtml(r.grandDisplayPercent)}</td>
                <td class="center text-mono"><strong>${escapeHtml(r.grandGrade)}</strong></td>
                <td class="center text-mono">${r.rank !== null ? `#${r.rank}` : '—'}</td>
                <td>
                  <span class="status-text ${r.isReadyForFinalPdf ? 'status-ok' : 'status-err'}">
                    ${r.isReadyForFinalPdf ? 'Ready' : `${r.totalMissingMarks} missing`}
                  </span>
                </td>
                <td class="num">
                  <div class="action-group">
                    <button type="button" class="btn btn-secondary btn-xs" data-preview-rc="${r.student.studentId}">Preview</button>
                    <button type="button" class="btn btn-primary btn-xs" data-pdf-single="${r.student.studentId}" ${!r.isReadyForFinalPdf ? 'disabled title="Complete missing marks first"' : ''}>PDF</button>
                  </div>
                </td>
              </tr>`
              )
              .join('')}
          </tbody>
        </table>
      </div>
      `
      }
    </section>

    ${
      activePreview
        ? `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Live A4 Report Card Preview — ${escapeHtml(activePreview.student.name)} (Roll ${escapeHtml(activePreview.student.rollNumber)})</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>Format: ${escapeHtml(data.reportFormat?.name || 'Default')}</span>
            <span aria-hidden="true">·</span>
            <span>${activePreview.isReadyForFinalPdf ? 'Validated & Ready for Final Export' : 'Draft Preview (Missing mandatory marks)'}</span>
          </div>
        </div>
        <button type="button" class="btn btn-primary btn-sm" id="btn-download-preview-pdf" ${!activePreview.isReadyForFinalPdf ? 'disabled' : ''}>Download This PDF</button>
      </div>
      <div class="rc-preview-viewport">
        ${buildHtmlReportCardPreview(data, activePreview, overrideIssueDate)}
      </div>
    </section>`
        : ''
    }
  `;

  container.querySelector('#rc-class')?.addEventListener('change', (e) => {
    selClassId = e.target.value;
    selSectionId = '';
    selExamFilter = 'ALL';
    previewStudentId = '';
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-section')?.addEventListener('change', (e) => {
    selSectionId = e.target.value;
    previewStudentId = '';
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-exam')?.addEventListener('change', (e) => {
    selExamFilter = e.target.value;
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-issue-date')?.addEventListener('change', (e) => {
    overrideIssueDate = e.target.value;
    renderReportCardModule(container, appContext);
  });

  const updateSelectedCount = () => {
    const count = container.querySelectorAll('.rc-student-chk:checked').length;
    const el = container.querySelector('#rc-selected-count');
    if (el) el.textContent = String(count);
  };
  container.querySelector('#rc-select-all')?.addEventListener('change', (e) => {
    container.querySelectorAll('.rc-student-chk:not(:disabled)').forEach((chk) => {
      chk.checked = e.target.checked;
    });
    updateSelectedCount();
  });
  container.querySelectorAll('.rc-student-chk').forEach((chk) => {
    chk.addEventListener('change', updateSelectedCount);
  });

  container.querySelectorAll('[data-preview-rc]').forEach((btn) => {
    btn.addEventListener('click', () => {
      previewStudentId = btn.dataset.previewRc;
      renderReportCardModule(container, appContext);
    });
  });

  const getSelectedReadyResults = () => {
    const ids = new Set(
      Array.from(container.querySelectorAll('.rc-student-chk:checked')).map((c) => c.value)
    );
    return data.studentResults.filter((r) => r.isReadyForFinalPdf && ids.has(r.student.studentId));
  };

  const incrementGeneratedCounter = async (n) => {
    const prev = (await getMetadata('reportCardsGenerated', 0)) || 0;
    await setMetadata('reportCardsGenerated', prev + n);
  };

  container.querySelectorAll('[data-pdf-single]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const target = data.studentResults.find((r) => r.student.studentId === btn.dataset.pdfSingle);
      if (!target || !target.isReadyForFinalPdf) {
        showToast('Cannot generate final PDF while mandatory marks or student info are missing.', 'error');
        return;
      }
      const bytes = await generateStudentReportPdfBytes(data, target, overrideIssueDate);
      const fname = buildStudentPdfFilename(data, target);
      downloadBlob(new Blob([bytes], { type: 'application/pdf' }), fname);
      await incrementGeneratedCounter(1);
      showToast(`Generated ${fname}`, 'success');
    });
  });

  container.querySelector('#btn-download-preview-pdf')?.addEventListener('click', async () => {
    if (!activePreview || !activePreview.isReadyForFinalPdf) return;
    const bytes = await generateStudentReportPdfBytes(data, activePreview, overrideIssueDate);
    const fname = buildStudentPdfFilename(data, activePreview);
    downloadBlob(new Blob([bytes], { type: 'application/pdf' }), fname);
    await incrementGeneratedCounter(1);
    showToast(`Generated ${fname}`, 'success');
  });

  container.querySelector('#btn-export-merged')?.addEventListener('click', async () => {
    const selected = getSelectedReadyResults();
    if (selected.length === 0) {
      showToast('Select at least one ready student.', 'warning');
      return;
    }
    showToast(`Merging ${selected.length} report card(s) in roll-number order...`, 'info');
    const mergedDoc = await PDFDocument.create();
    for (const res of selected) {
      const singleBytes = await generateStudentReportPdfBytes(data, res, overrideIssueDate);
      const srcDoc = await PDFDocument.load(singleBytes);
      const pages = await mergedDoc.copyPages(srcDoc, srcDoc.getPageIndices());
      pages.forEach((p) => mergedDoc.addPage(p));
    }
    const mergedBytes = await mergedDoc.save();
    const secPart = data.section ? `_Sec_${data.section.name}` : '_AllSections';
    const fname = `SNMS_Merged_ReportCards_${sanitizeFilename(data.cls?.name || 'Class')}${secPart}_${sanitizeFilename(data.session?.name || '')}.pdf`;
    downloadBlob(new Blob([mergedBytes], { type: 'application/pdf' }), fname);
    await incrementGeneratedCounter(selected.length);
    showToast(`Downloaded merged PDF with ${selected.length} report card(s).`, 'success');
  });

  container.querySelector('#btn-export-zip')?.addEventListener('click', async () => {
    const selected = getSelectedReadyResults();
    if (selected.length === 0) {
      showToast('Select at least one ready student.', 'warning');
      return;
    }
    showToast(`Packaging ${selected.length} individual PDFs into ZIP...`, 'info');
    const zip = new JSZip();
    for (const res of selected) {
      const singleBytes = await generateStudentReportPdfBytes(data, res, overrideIssueDate);
      zip.file(buildStudentPdfFilename(data, res), singleBytes);
    }
    const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
    const secPart = data.section ? `_Sec_${data.section.name}` : '_AllSections';
    const fname = `SNMS_ReportCards_ZIP_${sanitizeFilename(data.cls?.name || 'Class')}${secPart}_${sanitizeFilename(data.session?.name || '')}.zip`;
    downloadBlob(blob, fname);
    await incrementGeneratedCounter(selected.length);
    showToast(`Downloaded ZIP archive with ${selected.length} report card(s).`, 'success');
  });

  container.querySelector('#btn-export-separate')?.addEventListener('click', async () => {
    const selected = getSelectedReadyResults();
    if (selected.length === 0) {
      showToast('Select at least one ready student.', 'warning');
      return;
    }
    for (let i = 0; i < selected.length; i++) {
      const res = selected[i];
      const bytes = await generateStudentReportPdfBytes(data, res, overrideIssueDate);
      downloadBlob(new Blob([bytes], { type: 'application/pdf' }), buildStudentPdfFilename(data, res));
      await new Promise((r) => setTimeout(r, 220));
    }
    await incrementGeneratedCounter(selected.length);
    showToast(`Downloaded ${selected.length} separate PDF file(s).`, 'success');
  });
}

function buildStudentPdfFilename(data, res) {
  const roll = String(res.student.rollNumber || '0').padStart(2, '0');
  return `Roll_${roll}_${sanitizeFilename(res.student.name)}_${sanitizeFilename(data.cls?.name || '')}_${sanitizeFilename(res.student.sectionName || '')}.pdf`;
}

/**
 * Builds the column model for the Scholastic Area table dynamically from class configuration.
 */
function buildScholasticTableModel(data, studentResult) {
  const isSingleExam = data.exams.length === 1;
  const exam = data.exams[0];

  if (isSingleExam && exam) {
    // Union of active components across subjects for this exam in order
    const compList = [];
    const seen = new Set();
    for (const sub of studentResult.subjects) {
      const tr = sub.terms[0];
      if (!tr) continue;
      for (const c of tr.components) {
        if (!seen.has(c.componentId)) {
          seen.add(c.componentId);
          compList.push(c);
        }
      }
    }
    const headers = [
      'SUBJECT',
      ...compList.map((c) => `${c.shortName}\n(${c.maxMarks})`),
      'Total\n(Max)',
      'Grade',
    ];
    const rows = studentResult.subjects.map((sub) => {
      const tr = sub.terms[0];
      const cMap = new Map((tr?.components || []).map((c) => [c.componentId, c]));
      return [
        sub.subjectName,
        ...compList.map((c) => cMap.get(c.componentId)?.display ?? '—'),
        sub.obtained !== null ? `${sub.obtained} / ${sub.max}` : '—',
        sub.grade,
      ];
    });
    return {
      title: data.reportFormat?.examTitle || exam.reportTitle || exam.name.toUpperCase(),
      headers,
      rows,
    };
  }

  // Multi-term format: show each term total + Overall Marks + Grade
  const headers = [
    'SUBJECT',
    ...data.exams.map((ex) => `${ex.shortName}\n(Obt/Max)`),
    'Overall\n(Obt/Max)',
    '%',
    'Grade',
  ];
  const rows = studentResult.subjects.map((sub) => [
    sub.subjectName,
    ...sub.terms.map((tr) => `${tr.obtained}/${tr.max}`),
    sub.obtained !== null ? `${sub.obtained} / ${sub.max}` : '—',
    sub.displayPercent,
    sub.grade,
  ]);
  return {
    title: data.reportFormat?.examTitle || 'CONSOLIDATED ACADEMIC PERFORMANCE',
    headers,
    rows,
  };
}

/**
 * Generates an A4 Portrait PDF document for one student using jsPDF & jsPDF-AutoTable,
 * strictly driven by the class's resolved reportFormat and validated database records.
 */
export async function generateStudentReportPdfBytes(data, res, issueDateOverride = '') {
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  const pageW = 210;
  const pageH = 297;
  const margin = 12;
  const contentW = pageW - margin * 2;
  const fmt = data.reportFormat;
  const sec = fmt?.sections || {};
  const settings = data.settings || {};
  const st = res.student;

  const navy = [30, 58, 138];
  const lightBlue = [239, 246, 255];
  const tableHeadBg = [219, 234, 254];
  const slateText = [15, 23, 42];
  const mutedText = [71, 85, 105];

  // Outer institutional double frame
  doc.setDrawColor(...navy);
  doc.setLineWidth(0.7);
  doc.rect(margin - 2, margin - 2, contentW + 4, pageH - (margin - 2) * 2);
  doc.setLineWidth(0.25);
  doc.rect(margin - 0.8, margin - 0.8, contentW + 1.6, pageH - (margin - 0.8) * 2);

  let y = margin + 4;

  // A. Header Section
  if (sec.header !== false) {
    if (sec.schoolLogo !== false && settings.logoDataUrl) {
      try {
        const imgType = settings.logoDataUrl.includes('jpeg') || settings.logoDataUrl.includes('jpg') ? 'JPEG' : 'PNG';
        doc.addImage(settings.logoDataUrl, imgType, margin + 2, y - 1, 18, 18);
      } catch (_) {
        drawFallbackCrestPdf(doc, margin + 11, y + 8, 8);
      }
    } else if (sec.schoolLogo !== false) {
      drawFallbackCrestPdf(doc, margin + 11, y + 8, 8);
    }

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(15.5);
    doc.setTextColor(...navy);
    doc.text(String(settings.schoolName || 'SISTER NIVEDITA MODEL SCHOOL').toUpperCase(), pageW / 2, y + 5, {
      align: 'center',
      maxWidth: contentW - 40,
    });

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.5);
    doc.setTextColor(...mutedText);
    if (settings.schoolAddress) {
      doc.text(String(settings.schoolAddress), pageW / 2, y + 10.5, {
        align: 'center',
        maxWidth: contentW - 42,
      });
    }
    const contactLine = [
      settings.mobileNumber ? `Phone: ${settings.mobileNumber}` : '',
      settings.emailAddress ? `Email: ${settings.emailAddress}` : '',
    ]
      .filter(Boolean)
      .join('   |   ');
    if (contactLine) {
      doc.text(contactLine, pageW / 2, y + 15, { align: 'center' });
    }

    y += 19;
    doc.setDrawColor(...navy);
    doc.setLineWidth(0.5);
    doc.line(margin, y, pageW - margin, y);
    y += 3.5;

    // Report Card Banner
    doc.setFillColor(...navy);
    doc.rect(margin, y, contentW, 7.5, 'F');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10);
    doc.setTextColor(255, 255, 255);
    const bannerText = `${settings.reportCardTitle || 'PROGRESS REPORT CARD'} — SESSION ${data.session?.name || ''}`;
    doc.text(bannerText, pageW / 2, y + 5.1, { align: 'center' });
    y += 10.5;
  }

  // B. Student Identity Block
  if (sec.studentIdentity !== false) {
    const showPhoto = sec.studentPhoto !== false;
    const boxH = 26;
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(148, 163, 184);
    doc.setLineWidth(0.25);
    doc.rect(margin, y, contentW, boxH, 'FD');

    const infoW = showPhoto ? contentW - 26 : contentW - 4;
    const col1X = margin + 3;
    const col2X = margin + infoW * 0.52;
    const colW = infoW * 0.46;

    const drawField = (label, value, x, fy) => {
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(8.2);
      doc.setTextColor(...navy);
      doc.text(`${label}:`, x, fy);
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(...slateText);
      const valStr = doc.splitTextToSize(String(value || '—'), colW - 24)[0] || '—';
      doc.text(valStr, x + 25, fy);
    };

    drawField('Student Name', st.name, col1X, y + 5.5);
    drawField('Student ID', st.studentId, col2X, y + 5.5);
    drawField('Father Name', st.fatherName, col1X, y + 11.2);
    drawField('Class & Sec', `${st.className} — Section ${st.sectionName}`, col2X, y + 11.2);
    drawField('Mother Name', st.motherName, col1X, y + 16.9);
    drawField('Roll Number', st.rollNumber, col2X, y + 16.9);
    drawField('Date of Birth', formatDate(st.dob), col1X, y + 22.6);
    drawField('Session', data.session?.name || '—', col2X, y + 22.6);

    if (showPhoto) {
      const px = margin + contentW - 22;
      const py = y + 2;
      doc.setDrawColor(148, 163, 184);
      doc.setFillColor(255, 255, 255);
      doc.rect(px, py, 19, 22, 'FD');
      if (st.photoDataUrl) {
        try {
          const pType = st.photoDataUrl.includes('jpeg') || st.photoDataUrl.includes('jpg') ? 'JPEG' : 'PNG';
          doc.addImage(st.photoDataUrl, pType, px + 0.5, py + 0.5, 18, 21);
        } catch (_) {
          // fallback text below
        }
      } else {
        doc.setFontSize(6.5);
        doc.setTextColor(148, 163, 184);
        doc.text('PHOTO', px + 9.5, py + 12, { align: 'center' });
      }
    }
    y += boxH + 4;
  }

  // C. Scholastic Area Table
  if (sec.scholasticArea !== false) {
    const model = buildScholasticTableModel(data, res);
    doc.setFillColor(...lightBlue);
    doc.setDrawColor(...navy);
    doc.setLineWidth(0.25);
    doc.rect(margin, y, contentW, 6.2, 'FD');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.8);
    doc.setTextColor(...navy);
    doc.text(`SCHOLASTIC AREAS — ${model.title}`, margin + 3, y + 4.3);
    y += 6.2;

    autoTable(doc, {
      startY: y,
      margin: { left: margin, right: margin },
      head: [model.headers],
      body: model.rows,
      theme: 'grid',
      styles: {
        font: 'helvetica',
        fontSize: 8.2,
        cellPadding: 2.1,
        textColor: slateText,
        lineColor: [100, 116, 139],
        lineWidth: 0.2,
        halign: 'center',
        valign: 'middle',
      },
      headStyles: {
        fillColor: tableHeadBg,
        textColor: navy,
        fontStyle: 'bold',
        fontSize: 8,
      },
      columnStyles: {
        0: { halign: 'left', fontStyle: 'bold', cellWidth: 44 },
      },
    });
    y = doc.lastAutoTable.finalY + 4;
  }

  // D. Overall Result Strip
  if (sec.overallResult !== false) {
    const cells = [
      { label: 'OVERALL MARKS', value: `${res.grandObtained} / ${res.grandMax}` },
      { label: 'PERCENTAGE', value: res.grandDisplayPercent },
      { label: 'OVERALL GRADE', value: res.grandGrade },
    ];
    if (sec.rank !== false) {
      cells.push({ label: 'RANK', value: res.rank !== null ? `${res.rank}` : '—' });
    }
    const cellW = contentW / cells.length;
    doc.setFillColor(...lightBlue);
    doc.setDrawColor(...navy);
    doc.setLineWidth(0.3);
    doc.rect(margin, y, contentW, 13, 'FD');

    cells.forEach((c, idx) => {
      const cx = margin + idx * cellW;
      if (idx > 0) {
        doc.setDrawColor(147, 197, 253);
        doc.line(cx, y, cx, y + 13);
      }
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.5);
      doc.setTextColor(...navy);
      doc.text(c.label, cx + cellW / 2, y + 4.5, { align: 'center' });
      doc.setFontSize(10.5);
      doc.setTextColor(...slateText);
      doc.text(String(c.value), cx + cellW / 2, y + 10.2, { align: 'center' });
    });
    y += 16.5;
  }

  // E & F. Co-Scholastic Areas and Discipline Side-by-Side
  const showCo = sec.coScholastic !== false;
  const showDisc = sec.discipline !== false;
  if (showCo || showDisc) {
    const coFields = data.reportFields.filter((f) => f.group === 'coScholastic');
    const discFields = data.reportFields.filter((f) => f.group === 'discipline');
    const gap = 4;
    const halfW = showCo && showDisc ? (contentW - gap) / 2 : contentW;
    const startY = y;
    let endY1 = startY;
    let endY2 = startY;

    if (showCo) {
      autoTable(doc, {
        startY,
        margin: { left: margin, right: pageW - margin - halfW },
        tableWidth: halfW,
        head: [['CO-SCHOLASTIC AREAS (3-PT SCALE)', 'GRADE']],
        body: coFields.map((f) => [f.name, res.coScholasticGrades[f.id] || '—']),
        theme: 'grid',
        styles: {
          fontSize: 8,
          cellPadding: 2,
          textColor: slateText,
          lineColor: [100, 116, 139],
          lineWidth: 0.2,
        },
        headStyles: { fillColor: tableHeadBg, textColor: navy, fontStyle: 'bold', fontSize: 7.5 },
        columnStyles: { 1: { halign: 'center', fontStyle: 'bold', cellWidth: 18 } },
      });
      endY1 = doc.lastAutoTable.finalY;
    }

    if (showDisc) {
      const leftX = showCo ? margin + halfW + gap : margin;
      autoTable(doc, {
        startY,
        margin: { left: leftX, right: margin },
        tableWidth: halfW,
        head: [['DISCIPLINE (3-PT SCALE)', 'GRADE']],
        body: discFields.map((f) => [f.name, res.coScholasticGrades[f.id] || '—']),
        theme: 'grid',
        styles: {
          fontSize: 8,
          cellPadding: 2,
          textColor: slateText,
          lineColor: [100, 116, 139],
          lineWidth: 0.2,
        },
        headStyles: { fillColor: tableHeadBg, textColor: navy, fontStyle: 'bold', fontSize: 7.5 },
        columnStyles: { 1: { halign: 'center', fontStyle: 'bold', cellWidth: 18 } },
      });
      endY2 = doc.lastAutoTable.finalY;
    }
    y = Math.max(endY1, endY2) + 4;
  }

  // G. Other Fields (Attendance, Remarks, Issue Date)
  if (sec.attendance !== false || sec.remarks !== false || sec.issueDate !== false) {
    const lines = [];
    if (sec.attendance !== false) {
      const attText = res.attendance
        ? `${res.attendance.attendDays} / ${res.attendance.totalWorkingDays} Days (${res.attendance.displayPercent})`
        : '—';
      lines.push({ label: 'Attendance', value: attText });
    }
    if (sec.remarks !== false) {
      lines.push({ label: 'Class Teacher Remarks', value: res.remarks || '—' });
    }
    if (sec.issueDate !== false) {
      const dt = issueDateOverride || res.issueDate || todayISO();
      lines.push({ label: 'Date of Issue', value: formatDate(dt) });
    }

    const boxH = Math.max(16, lines.length * 6.5 + 4);
    doc.setDrawColor(100, 116, 139);
    doc.setFillColor(255, 255, 255);
    doc.rect(margin, y, contentW, boxH, 'FD');

    let ly = y + 5.5;
    for (const ln of lines) {
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(8.2);
      doc.setTextColor(...navy);
      doc.text(`${ln.label}:`, margin + 3, ly);
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(...slateText);
      const wrapped = doc.splitTextToSize(String(ln.value), contentW - 44);
      doc.text(wrapped[0] || '—', margin + 40, ly);
      ly += 6.2;
    }
    y += boxH + 5;
  }

  // H. Signatures (anchored neatly toward bottom of single A4 page)
  if (sec.signatures !== false) {
    const sigY = Math.max(y + 16, pageH - 36);
    const leftCenter = margin + 34;
    const rightCenter = pageW - margin - 34;

    if (settings.classTeacherSignatureDataUrl) {
      try {
        const sType = settings.classTeacherSignatureDataUrl.includes('jpeg') ? 'JPEG' : 'PNG';
        doc.addImage(settings.classTeacherSignatureDataUrl, sType, leftCenter - 18, sigY - 14, 36, 12);
      } catch (_) {
        // ignore invalid image
      }
    }
    if (settings.principalSignatureDataUrl) {
      try {
        const sType = settings.principalSignatureDataUrl.includes('jpeg') ? 'JPEG' : 'PNG';
        doc.addImage(settings.principalSignatureDataUrl, sType, rightCenter - 18, sigY - 14, 36, 12);
      } catch (_) {
        // ignore invalid image
      }
    }

    doc.setDrawColor(51, 65, 85);
    doc.setLineWidth(0.3);
    doc.line(leftCenter - 24, sigY, leftCenter + 24, sigY);
    doc.line(rightCenter - 24, sigY, rightCenter + 24, sigY);

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.5);
    doc.setTextColor(...navy);
    doc.text(settings.classTeacherLabel || 'Class Teacher', leftCenter, sigY + 4.5, { align: 'center' });
    doc.text(settings.principalLabel || 'Principal', rightCenter, sigY + 4.5, { align: 'center' });
  }

  // Grading Scale Reference Footer
  if (sec.gradingLegend !== false && data.gradingScale?.bands?.length) {
    const legendText =
      'Grading Scale: ' +
      sortByOrder(data.gradingScale.bands)
        .map((b) => `${b.grade} (${b.minPercent}–${b.maxPercent}%)`)
        .join('  |  ');
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.8);
    doc.setTextColor(...mutedText);
    doc.text(legendText, pageW / 2, pageH - margin - 2.5, {
      align: 'center',
      maxWidth: contentW - 6,
    });
  }

  return doc.output('arraybuffer');
}

function drawFallbackCrestPdf(doc, cx, cy, r) {
  doc.setFillColor(30, 58, 138);
  doc.circle(cx, cy, r, 'F');
  doc.setDrawColor(245, 158, 11);
  doc.setLineWidth(0.5);
  doc.circle(cx, cy, r - 1.2, 'S');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(6.5);
  doc.setTextColor(255, 255, 255);
  doc.text('SNMS', cx, cy + 2.2, { align: 'center' });
}

function buildHtmlReportCardPreview(data, res, issueDateOverride) {
  const fmt = data.reportFormat;
  const sec = fmt?.sections || {};
  const settings = data.settings || {};
  const st = res.student;
  const model = buildScholasticTableModel(data, res);
  const coFields = data.reportFields.filter((f) => f.group === 'coScholastic');
  const discFields = data.reportFields.filter((f) => f.group === 'discipline');
  const issueDt = issueDateOverride || res.issueDate || todayISO();

  return `
    <div class="rc-sheet">
      <div class="rc-outer-frame">
        ${
          sec.header !== false
            ? `
          <div class="rc-header">
            ${
              sec.schoolLogo !== false
                ? `<img src="${settings.logoDataUrl || '/assets/logo.svg'}" alt="School Logo" class="rc-logo" referrerpolicy="no-referrer" />`
                : '<div></div>'
            }
            <div class="rc-header-center">
              <h2 class="rc-school-name">${escapeHtml(settings.schoolName || 'SISTER NIVEDITA MODEL SCHOOL')}</h2>
              <div class="rc-school-meta">${escapeHtml(settings.schoolAddress || '')}</div>
              <div class="rc-school-meta">
                ${settings.mobileNumber ? `Phone: ${escapeHtml(settings.mobileNumber)}` : ''}
                ${settings.mobileNumber && settings.emailAddress ? ' · ' : ''}
                ${settings.emailAddress ? `Email: ${escapeHtml(settings.emailAddress)}` : ''}
              </div>
            </div>
            <div style="width:60px;flex-shrink:0;"></div>
          </div>
          <div class="rc-report-banner">
            ${escapeHtml(settings.reportCardTitle || 'PROGRESS REPORT CARD')} — SESSION ${escapeHtml(data.session?.name || '')}
          </div>`
            : ''
        }

        ${
          sec.studentIdentity !== false
            ? `
          <div class="rc-student-block">
            <div class="rc-student-grid">
              <div class="rc-info-line"><span class="rc-info-label">Student Name:</span><span class="rc-info-val"><strong>${escapeHtml(st.name)}</strong></span></div>
              <div class="rc-info-line"><span class="rc-info-label">Student ID:</span><span class="rc-info-val text-mono">${escapeHtml(st.studentId)}</span></div>
              <div class="rc-info-line"><span class="rc-info-label">Father's Name:</span><span class="rc-info-val">${escapeHtml(st.fatherName || '—')}</span></div>
              <div class="rc-info-line"><span class="rc-info-label">Class &amp; Section:</span><span class="rc-info-val">${escapeHtml(st.className)} — ${escapeHtml(st.sectionName)}</span></div>
              <div class="rc-info-line"><span class="rc-info-label">Mother's Name:</span><span class="rc-info-val">${escapeHtml(st.motherName || '—')}</span></div>
              <div class="rc-info-line"><span class="rc-info-label">Roll Number:</span><span class="rc-info-val text-mono">${escapeHtml(st.rollNumber)}</span></div>
              <div class="rc-info-line"><span class="rc-info-label">Date of Birth:</span><span class="rc-info-val text-mono">${formatDate(st.dob)}</span></div>
              <div class="rc-info-line"><span class="rc-info-label">Session:</span><span class="rc-info-val text-mono">${escapeHtml(data.session?.name || '')}</span></div>
            </div>
            ${
              sec.studentPhoto !== false
                ? st.photoDataUrl
                  ? `<img src="${st.photoDataUrl}" alt="${escapeHtml(st.name)}" class="rc-student-photo" referrerpolicy="no-referrer" />`
                  : `<div class="rc-student-photo">Student<br>Photo</div>`
                : ''
            }
          </div>`
            : ''
        }

        ${
          sec.scholasticArea !== false
            ? `
          <div class="rc-section-title">SCHOLASTIC AREAS — ${escapeHtml(model.title)}</div>
          <table class="rc-table">
            <thead>
              <tr>${model.headers.map((h) => `<th>${escapeHtml(h).replace(/\n/g, '<br>')}</th>`).join('')}</tr>
            </thead>
            <tbody>
              ${model.rows
                .map(
                  (row) =>
                    `<tr>${row
                      .map((cell, i) => `<td class="${i === 0 ? 'subj-col' : 'num-col'}">${escapeHtml(cell)}</td>`)
                      .join('')}</tr>`
                )
                .join('')}
            </tbody>
          </table>`
            : ''
        }

        ${
          sec.overallResult !== false
            ? `
          <div class="rc-overall-grid" style="grid-template-columns:repeat(${sec.rank !== false ? 4 : 3}, 1fr);">
            <div class="rc-overall-cell">
              <div class="rc-overall-label">OVERALL MARKS</div>
              <div class="rc-overall-val">${res.grandObtained} / ${res.grandMax}</div>
            </div>
            <div class="rc-overall-cell">
              <div class="rc-overall-label">PERCENTAGE</div>
              <div class="rc-overall-val">${escapeHtml(res.grandDisplayPercent)}</div>
            </div>
            <div class="rc-overall-cell">
              <div class="rc-overall-label">OVERALL GRADE</div>
              <div class="rc-overall-val">${escapeHtml(res.grandGrade)}</div>
            </div>
            ${
              sec.rank !== false
                ? `<div class="rc-overall-cell">
                     <div class="rc-overall-label">RANK</div>
                     <div class="rc-overall-val">${res.rank !== null ? res.rank : '—'}</div>
                   </div>`
                : ''
            }
          </div>`
            : ''
        }

        ${
          sec.coScholastic !== false || sec.discipline !== false
            ? `
          <div class="rc-two-col" style="grid-template-columns:${sec.coScholastic !== false && sec.discipline !== false ? '1fr 1fr' : '1fr'};">
            ${
              sec.coScholastic !== false
                ? `<table class="rc-table" style="margin-bottom:0;">
                     <thead><tr><th style="text-align:left;">CO-SCHOLASTIC AREAS</th><th style="width:54px;">GRADE</th></tr></thead>
                     <tbody>${coFields
                       .map(
                         (f) =>
                           `<tr><td class="subj-col">${escapeHtml(f.name)}</td><td class="num-col"><strong>${escapeHtml(res.coScholasticGrades[f.id] || '—')}</strong></td></tr>`
                       )
                       .join('')}</tbody>
                   </table>`
                : ''
            }
            ${
              sec.discipline !== false
                ? `<table class="rc-table" style="margin-bottom:0;">
                     <thead><tr><th style="text-align:left;">DISCIPLINE</th><th style="width:54px;">GRADE</th></tr></thead>
                     <tbody>${discFields
                       .map(
                         (f) =>
                           `<tr><td class="subj-col">${escapeHtml(f.name)}</td><td class="num-col"><strong>${escapeHtml(res.coScholasticGrades[f.id] || '—')}</strong></td></tr>`
                       )
                       .join('')}</tbody>
                   </table>`
                : ''
            }
          </div>`
            : ''
        }

        ${
          sec.attendance !== false || sec.remarks !== false || sec.issueDate !== false
            ? `
          <div class="rc-other-box">
            ${
              sec.attendance !== false
                ? `<div class="rc-info-line"><span class="rc-info-label" style="min-width:130px;">Attendance:</span><span class="rc-info-val text-mono">${res.attendance ? `${res.attendance.attendDays} / ${res.attendance.totalWorkingDays} Days (${escapeHtml(res.attendance.displayPercent)})` : '—'}</span></div>`
                : ''
            }
            ${
              sec.remarks !== false
                ? `<div class="rc-info-line"><span class="rc-info-label" style="min-width:130px;">Class Teacher Remarks:</span><span class="rc-info-val">${escapeHtml(res.remarks || '—')}</span></div>`
                : ''
            }
            ${
              sec.issueDate !== false
                ? `<div class="rc-info-line"><span class="rc-info-label" style="min-width:130px;">Date of Issue:</span><span class="rc-info-val text-mono">${formatDate(issueDt)}</span></div>`
                : ''
            }
          </div>`
            : ''
        }

        ${
          sec.signatures !== false
            ? `
          <div class="rc-signatures">
            <div class="rc-sig-block">
              ${settings.classTeacherSignatureDataUrl ? `<img src="${settings.classTeacherSignatureDataUrl}" alt="Class Teacher Signature" class="rc-sig-img" referrerpolicy="no-referrer" />` : '<div style="height:36px;"></div>'}
              <div class="rc-sig-line">${escapeHtml(settings.classTeacherLabel || 'Class Teacher')}</div>
            </div>
            <div class="rc-sig-block">
              ${settings.principalSignatureDataUrl ? `<img src="${settings.principalSignatureDataUrl}" alt="Principal Signature" class="rc-sig-img" referrerpolicy="no-referrer" />` : '<div style="height:36px;"></div>'}
              <div class="rc-sig-line">${escapeHtml(settings.principalLabel || 'Principal')}</div>
            </div>
          </div>`
            : ''
        }

        ${
          sec.gradingLegend !== false && data.gradingScale?.bands?.length
            ? `<div class="rc-legend">
                 Grading Scale: ${sortByOrder(data.gradingScale.bands)
                   .map((b) => `${escapeHtml(b.grade)} (${b.minPercent}–${b.maxPercent}%)`)
                   .join(' · ')}
               </div>`
            : ''
        }
      </div>
    </div>
  `;
}
