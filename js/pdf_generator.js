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
let previewMode = 'all_selected'; // 'all_selected' | 'single'
let selectedStudentIds = null; // Set<string> | null (null = all ready selected)
let overrideIssueDate = '';
let includePhotoOverride = null;
let pdfOrderingOverride = null;
let rankScopeOverride = null;
let useWeightageOverride = null;
let termWeightagesOverride = null;
let schoolNameFontSizeOverride = null;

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

  if (!overrideIssueDate) {
    overrideIssueDate = todayISO();
  }

  const rankOptions = {};
  if (rankScopeOverride) rankOptions.scope = rankScopeOverride;
  if (useWeightageOverride !== null) rankOptions.useTermWeightage = useWeightageOverride;
  if (termWeightagesOverride) rankOptions.termWeightages = termWeightagesOverride;

  const data = await computeClassResults({
    sessionId: appContext.activeSessionId,
    classId: selClassId,
    sectionId: selSectionId,
    examIdFilter: selExamFilter === 'ALL' ? null : selExamFilter,
    rankOptions: Object.keys(rankOptions).length > 0 ? rankOptions : null,
  });

  const effectivePdfOrdering = pdfOrderingOverride || data.reportFormat?.pdfOrdering || 'roll';
  const effectiveRankScope = rankScopeOverride || data.reportFormat?.rankConfig?.scope || 'class';
  const effectiveUseWeightage =
    useWeightageOverride !== null
      ? useWeightageOverride
      : (data.reportFormat?.rankConfig?.useTermWeightage ?? (data.settings?.calculationMode === 'weighted'));

  // Exclude inactive students from PDF generation list view & warnings (soft-deleted behavior)
  const activeStudentResults = data.studentResults.filter((r) => r.student.status === 'Active');
  const activeExcludedFromRank = (data.excludedFromRank || []).filter((e) => e.student.status === 'Active');

  const orderedStudentResults = [...activeStudentResults].sort((a, b) => {
    if (effectivePdfOrdering === 'rank') {
      const rA = a.rank !== null ? a.rank : Number.MAX_SAFE_INTEGER;
      const rB = b.rank !== null ? b.rank : Number.MAX_SAFE_INTEGER;
      if (rA !== rB) return rA - rB;
    }
    const rollA = Number(a.student.rollNumber);
    const rollB = Number(b.student.rollNumber);
    if (Number.isFinite(rollA) && Number.isFinite(rollB) && rollA !== rollB) return rollA - rollB;
    return String(a.student.rollNumber || '').localeCompare(String(b.student.rollNumber || ''));
  });

  const effectiveNameFontSize =
    schoolNameFontSizeOverride ?? data.settings?.schoolNameFontSize ?? 16.5;

  // Photo is deactivated by default unless format enables it or user checks the toggle
  const showStudentPhoto =
    includePhotoOverride !== null
      ? includePhotoOverride
      : data.reportFormat?.sections?.studentPhoto === true;

  const allClassExams = sortByOrder(
    (await getAll('examinations')).filter(
      (e) => e.isActive !== false && Array.isArray(e.classIds) && e.classIds.includes(selClassId)
    )
  );

  if (!previewStudentId || !orderedStudentResults.some((r) => r.student.studentId === previewStudentId)) {
    previewStudentId = orderedStudentResults[0]?.student.studentId || '';
  }

  const readyStudents = orderedStudentResults.filter((r) => r.isReadyForFinalPdf);
  const incompleteStudents = orderedStudentResults.filter((r) => !r.isReadyForFinalPdf);

  // Maintain selected set across re-renders (default: all ready students selected)
  const readyIdSet = new Set(readyStudents.map((r) => r.student.studentId));
  if (selectedStudentIds === null) {
    selectedStudentIds = new Set(readyIdSet);
  } else {
    selectedStudentIds = new Set([...selectedStudentIds].filter((id) => readyIdSet.has(id)));
  }

  const selectedReadyStudents = readyStudents.filter((r) => selectedStudentIds.has(r.student.studentId));
  const activePreview = orderedStudentResults.find((r) => r.student.studentId === previewStudentId) || null;
  const previewTargets =
    previewMode === 'single' && activePreview
      ? [activePreview]
      : selectedReadyStudents.length > 0
        ? selectedReadyStudents
        : orderedStudentResults;
  const pdfOpts = {
    issueDateOverride: overrideIssueDate,
    showStudentPhoto,
    schoolNameFontSizeOverride: effectiveNameFontSize,
  };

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
            <option value="ALL" ${selExamFilter === 'ALL' ? 'selected' : ''}>Consolidated View</option>
            ${allClassExams
              .map((e) => `<option value="${e.id}" ${selExamFilter === e.id ? 'selected' : ''}>${escapeHtml(e.name)}</option>`)
              .join('')}
          </select>
        </div>
        <div class="field" style="width:155px;">
          <label for="rc-issue-date">Issue Date (Auto / Override)</label>
          <input type="date" id="rc-issue-date" value="${escapeHtml(overrideIssueDate)}" />
        </div>
        <div class="field" style="width:165px;">
          <label for="rc-pdf-order">PDF Page Ordering</label>
          <select id="rc-pdf-order">
            <option value="roll" ${effectivePdfOrdering === 'roll' ? 'selected' : ''}>Roll Number Wise</option>
            <option value="rank" ${effectivePdfOrdering === 'rank' ? 'selected' : ''}>Generated Rank Wise</option>
          </select>
        </div>
        <div class="field" style="width:130px;">
          <label for="rc-name-font-size">Header Name Size (pt)</label>
          <input type="number" id="rc-name-font-size" min="12" max="24" step="0.5" value="${effectiveNameFontSize}" />
        </div>
        <div class="field" style="justify-content:flex-end;">
          <label class="checkbox-row" style="margin-top:18px;">
            <input type="checkbox" id="rc-include-photo" ${showStudentPhoto ? 'checked' : ''} />
            <span>Include Student Photo</span>
          </label>
        </div>
      </div>

      <div class="notice notice-info" style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-bottom:14px;">
        <div style="display:flex;align-items:center;gap:14px;flex-wrap:wrap;">
          <span><strong>Ranking:</strong> ${effectiveRankScope === 'class' ? 'Class-wise (All Sections Combined)' : 'Section-wise'} · ${data.rankMeta?.eligibleCount || 0} ranked, ${data.rankMeta?.excludedCount || 0} excluded</span>
          <select id="rc-rank-scope" class="select-compact" style="width:auto;">
            <option value="class" ${effectiveRankScope === 'class' ? 'selected' : ''}>Rank: Class-wise (All Sections)</option>
            <option value="section" ${effectiveRankScope === 'section' ? 'selected' : ''}>Rank: Section-wise</option>
          </select>
          ${
            selExamFilter === 'ALL' && allClassExams.length > 1
              ? `
            <label class="checkbox-row" style="padding:0;">
              <input type="checkbox" id="rc-use-weightage" ${effectiveUseWeightage ? 'checked' : ''} />
              <span>Weighted Consolidated Rank:</span>
            </label>
            ${allClassExams
              .map((ex) => {
                const w =
                  termWeightagesOverride?.[ex.id] ??
                  data.reportFormat?.rankConfig?.termWeightages?.[ex.id] ??
                  ex.weightage ??
                  50;
                return `<label style="display:inline-flex;align-items:center;gap:4px;font-size:12.5px;">
                  <span>${escapeHtml(ex.shortName || ex.name)}:</span>
                  <input type="number" class="rc-term-weight" data-exam-id="${ex.id}" min="0" max="100" step="1" value="${w}" style="width:58px;padding:3px 6px;" ${effectiveUseWeightage ? '' : 'disabled'} />%
                </label>`;
              })
              .join('')}
            ${effectiveUseWeightage ? '<button type="button" class="btn btn-secondary btn-xs" id="rc-apply-weights">Apply</button>' : ''}
          `
              : ''
          }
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
          <span class="stat-value">${orderedStudentResults.length}</span>
          <span class="stat-meta">Ordered by ${effectivePdfOrdering === 'rank' ? 'Generated Rank' : 'Roll Number'}</span>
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
        activeExcludedFromRank.length > 0
          ? `<div class="notice notice-info" style="display:block;">
               <strong>Excluded from Rank Calculation (${activeExcludedFromRank.length} student(s)):</strong> Ranks were generated using only eligible active students with complete marks.
               <ul style="margin:6px 0 0 18px;padding:0;font-size:12.5px;">
                 ${activeExcludedFromRank
                   .slice(0, 8)
                   .map(
                     (ex) =>
                       `<li><strong>Roll ${escapeHtml(ex.student.rollNumber)} — ${escapeHtml(ex.student.name)}:</strong> ${escapeHtml(ex.reason)}</li>`
                   )
                   .join('')}
               </ul>
             </div>`
          : ''
      }

      ${
        orderedStudentResults.length === 0
          ? `<div class="empty-state"><h3>No Students Enrolled</h3><p>Add students in Student Master to generate report cards.</p></div>`
          : `
      <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;margin-bottom:12px;flex-wrap:wrap;">
        <div class="meta-row">
          <label class="checkbox-row" style="padding:0;">
            <input type="checkbox" id="rc-select-all" ${readyStudents.length > 0 && selectedReadyStudents.length === readyStudents.length ? 'checked' : ''} />
            <span>Select all ready students (<span id="rc-selected-count">${selectedReadyStudents.length}</span> selected)</span>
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
            ${orderedStudentResults
              .map(
                (r) => `
              <tr style="${previewMode === 'single' && r.student.studentId === previewStudentId ? 'background:var(--brand-blue-tint);' : ''}">
                <td>
                  <input type="checkbox" class="rc-student-chk" value="${r.student.studentId}" ${r.isReadyForFinalPdf ? (selectedStudentIds.has(r.student.studentId) ? 'checked' : '') : 'disabled'} />
                </td>
                <td class="text-mono"><strong>${escapeHtml(r.student.rollNumber)}</strong></td>
                <td class="text-mono">${escapeHtml(r.student.studentId)}</td>
                <td><strong>${escapeHtml(r.student.name)}</strong></td>
                <td>${escapeHtml(r.student.sectionName)}</td>
                <td class="num text-mono">${r.grandObtained}</td>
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
      previewTargets.length > 0
        ? `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">${
            previewMode === 'single' && activePreview
              ? `Live A4 Report Card Preview — ${escapeHtml(activePreview.student.name)} (Roll ${escapeHtml(activePreview.student.rollNumber)})`
              : `Live A4 Report Card Preview — All Selected Students (${previewTargets.length})`
          }</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>Format: ${escapeHtml(data.reportFormat?.name || 'Default')}</span>
            <span aria-hidden="true">·</span>
            <span>${selExamFilter === 'ALL' ? 'Consolidated View' : escapeHtml(data.exams[0]?.name || 'Single Exam')}</span>
            <span aria-hidden="true">·</span>
            <span>${
              previewMode === 'single' && activePreview
                ? activePreview.isReadyForFinalPdf
                  ? 'Validated & Ready for Final Export'
                  : 'Draft Preview (Missing mandatory marks)'
                : `Showing ${previewTargets.length} student report card(s) in ${effectivePdfOrdering === 'rank' ? 'Rank' : 'Roll Number'} order`
            }</span>
          </div>
        </div>
        <div class="action-group">
          ${
            previewMode === 'single'
              ? `<button type="button" class="btn btn-secondary btn-sm" id="btn-preview-all-selected">Preview All Selected (${selectedReadyStudents.length})</button>
                 <button type="button" class="btn btn-primary btn-sm" id="btn-download-preview-pdf" ${!activePreview?.isReadyForFinalPdf ? 'disabled' : ''}>Download This PDF</button>`
              : `<button type="button" class="btn btn-primary btn-sm" id="btn-download-all-preview-pdf" ${selectedReadyStudents.length === 0 ? 'disabled' : ''}>Download Merged PDF (${selectedReadyStudents.length})</button>`
          }
        </div>
      </div>
      <div class="rc-preview-viewport" style="display:flex;flex-direction:column;gap:20px;align-items:center;">
        ${previewTargets.map((t) => buildHtmlReportCardPreview(data, t, pdfOpts)).join('')}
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
    previewMode = 'all_selected';
    selectedStudentIds = null;
    includePhotoOverride = null;
    pdfOrderingOverride = null;
    rankScopeOverride = null;
    useWeightageOverride = null;
    termWeightagesOverride = null;
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-section')?.addEventListener('change', (e) => {
    selSectionId = e.target.value;
    previewStudentId = '';
    previewMode = 'all_selected';
    selectedStudentIds = null;
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-exam')?.addEventListener('change', (e) => {
    selExamFilter = e.target.value;
    previewMode = 'all_selected';
    selectedStudentIds = null;
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-issue-date')?.addEventListener('change', (e) => {
    overrideIssueDate = e.target.value || todayISO();
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-pdf-order')?.addEventListener('change', (e) => {
    pdfOrderingOverride = e.target.value;
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-name-font-size')?.addEventListener('change', (e) => {
    schoolNameFontSizeOverride = Math.min(24, Math.max(12, Number(e.target.value) || 16.5));
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-rank-scope')?.addEventListener('change', (e) => {
    rankScopeOverride = e.target.value;
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-use-weightage')?.addEventListener('change', (e) => {
    useWeightageOverride = e.target.checked;
    if (e.target.checked && !termWeightagesOverride) {
      const map = {};
      container.querySelectorAll('.rc-term-weight').forEach((inp) => {
        map[inp.dataset.examId] = Math.max(0, Number(inp.value) || 0);
      });
      termWeightagesOverride = map;
    }
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-apply-weights')?.addEventListener('click', () => {
    const map = {};
    container.querySelectorAll('.rc-term-weight').forEach((inp) => {
      map[inp.dataset.examId] = Math.max(0, Number(inp.value) || 0);
    });
    termWeightagesOverride = map;
    renderReportCardModule(container, appContext);
  });
  container.querySelector('#rc-include-photo')?.addEventListener('change', (e) => {
    includePhotoOverride = e.target.checked;
    renderReportCardModule(container, appContext);
  });

  const syncSelectionFromDom = () => {
    selectedStudentIds = new Set(
      Array.from(container.querySelectorAll('.rc-student-chk:checked')).map((c) => c.value)
    );
    previewMode = 'all_selected';
    renderReportCardModule(container, appContext);
  };
  container.querySelector('#rc-select-all')?.addEventListener('change', (e) => {
    container.querySelectorAll('.rc-student-chk:not(:disabled)').forEach((chk) => {
      chk.checked = e.target.checked;
    });
    syncSelectionFromDom();
  });
  container.querySelectorAll('.rc-student-chk').forEach((chk) => {
    chk.addEventListener('change', syncSelectionFromDom);
  });

  container.querySelectorAll('[data-preview-rc]').forEach((btn) => {
    btn.addEventListener('click', () => {
      previewStudentId = btn.dataset.previewRc;
      previewMode = 'single';
      renderReportCardModule(container, appContext);
    });
  });

  container.querySelector('#btn-preview-all-selected')?.addEventListener('click', () => {
    previewMode = 'all_selected';
    renderReportCardModule(container, appContext);
  });

  container.querySelector('#btn-download-all-preview-pdf')?.addEventListener('click', () => {
    container.querySelector('#btn-export-merged')?.click();
  });

  const getSelectedReadyResults = () => {
    const ids = new Set(
      Array.from(container.querySelectorAll('.rc-student-chk:checked')).map((c) => c.value)
    );
    return orderedStudentResults.filter((r) => r.isReadyForFinalPdf && ids.has(r.student.studentId));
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
      const bytes = await generateStudentReportPdfBytes(data, target, pdfOpts);
      const fname = buildStudentPdfFilename(data, target);
      downloadBlob(new Blob([bytes], { type: 'application/pdf' }), fname);
      await incrementGeneratedCounter(1);
      showToast(`Generated ${fname}`, 'success');
    });
  });

  container.querySelector('#btn-download-preview-pdf')?.addEventListener('click', async () => {
    if (!activePreview || !activePreview.isReadyForFinalPdf) return;
    const bytes = await generateStudentReportPdfBytes(data, activePreview, pdfOpts);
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
    showToast(
      `Merging ${selected.length} report card(s) in ${effectivePdfOrdering === 'rank' ? 'rank' : 'roll-number'} order...`,
      'info'
    );
    const mergedDoc = await PDFDocument.create();
    for (const res of selected) {
      const singleBytes = await generateStudentReportPdfBytes(data, res, pdfOpts);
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
      const singleBytes = await generateStudentReportPdfBytes(data, res, pdfOpts);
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
      const bytes = await generateStudentReportPdfBytes(data, res, pdfOpts);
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
 * Compact component label for dense multi-term Scholastic tables (e.g., Pre. Test -> PT).
 */
function compactCompLabel(comp) {
  const raw = String(comp.shortName || comp.componentName || '').trim();
  const low = raw.toLowerCase();
  if (low === 'pre. test' || low === 'pre test' || low === 'pretest') return 'PT';
  if (low === 'note book' || low === 'notebook') return 'NB';
  if (low === 'project') return 'Prj';
  if (low === 'written' || low === 'half yearly' || low === 'annual') return 'Writ';
  if (low === 'sea') return 'SEA';
  return raw.length > 5 ? raw.slice(0, 5) : raw;
}

/**
 * Builds the column model for the Scholastic Area table dynamically from class configuration.
 * - Single Exam: Subject | Comps... | Total | Grade (obtain-only totals)
 * - Consolidated View (Multi-Term): 2-row header grouped by Term 1, Term 2, and Overall
 *   with compact component short names and obtain-only Term Total & Overall Marks.
 */
function buildScholasticTableModel(data, studentResult) {
  const isSingleExam = data.exams.length === 1;
  const exam = data.exams[0];

  if (isSingleExam && exam) {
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
    const maxTotals = new Set(studentResult.subjects.map((s) => s.max).filter((m) => m > 0));
    const totalHdr = maxTotals.size === 1 ? `Total\n(${Array.from(maxTotals)[0]})` : 'Total';

    const headers = [
      'SUBJECT',
      ...compList.map((c) => `${c.shortName}\n(${c.maxMarks})`),
      totalHdr,
      'Grade',
    ];
    const rows = studentResult.subjects.map((sub) => {
      const tr = sub.terms[0];
      const cMap = new Map((tr?.components || []).map((c) => [c.componentId, c]));
      return [
        sub.subjectName,
        ...compList.map((c) => cMap.get(c.componentId)?.display ?? '—'),
        sub.obtained !== null ? String(sub.obtained) : '—',
        sub.grade,
      ];
    });
    return {
      isMultiTerm: false,
      title: data.reportFormat?.examTitle || exam.reportTitle || exam.name.toUpperCase(),
      headers,
      rows,
      totalColIndices: new Set([headers.length - 2]),
    };
  }

  // Consolidated View (Multi-Term: Term 1, Term 2, Overall)
  const termCompsList = data.exams.map((ex, tIdx) => {
    const compList = [];
    const seen = new Set();
    for (const sub of studentResult.subjects) {
      const tr = sub.terms[tIdx];
      if (!tr) continue;
      for (const c of tr.components) {
        if (!seen.has(c.componentId)) {
          seen.add(c.componentId);
          compList.push(c);
        }
      }
    }
    return compList;
  });

  const topRow = [{ content: 'SUBJECT', rowSpan: 2 }];
  const subRow = [];
  const totalColIndices = new Set();
  let colPtr = 1;

  data.exams.forEach((ex, tIdx) => {
    const comps = termCompsList[tIdx];
    const span = comps.length + 1;
    topRow.push({ content: ex.name.toUpperCase(), colSpan: span });

    const termMaxSet = new Set(
      studentResult.subjects.map((s) => s.terms[tIdx]?.max).filter((m) => m > 0)
    );
    const termTotHdr = termMaxSet.size === 1 ? `Tot\n(${Array.from(termMaxSet)[0]})` : 'Tot';

    for (const c of comps) {
      subRow.push(`${compactCompLabel(c)}\n(${c.maxMarks})`);
      colPtr++;
    }
    subRow.push(termTotHdr);
    totalColIndices.add(colPtr);
    colPtr++;
  });

  const overallMaxSet = new Set(studentResult.subjects.map((s) => s.max).filter((m) => m > 0));
  const overallHdr = overallMaxSet.size === 1 ? `Marks\n(${Array.from(overallMaxSet)[0]})` : 'Marks';

  topRow.push({ content: 'OVERALL', colSpan: 3 });
  subRow.push(overallHdr, '%', 'Gr');
  totalColIndices.add(colPtr); // Overall Marks column

  const totalCols = 1 + subRow.length;

  const rows = studentResult.subjects.map((sub) => {
    const row = [sub.subjectName];
    sub.terms.forEach((tr, tIdx) => {
      const comps = termCompsList[tIdx];
      const cMap = new Map(tr.components.map((c) => [c.componentId, c]));
      for (const c of comps) {
        row.push(cMap.get(c.componentId)?.display ?? '—');
      }
      const termAllMissing = tr.missingCount === tr.components.length && tr.components.length > 0;
      row.push(termAllMissing ? '—' : String(tr.obtained));
    });
    row.push(
      sub.obtained !== null ? String(sub.obtained) : '—',
      sub.displayPercent,
      sub.grade
    );
    return row;
  });

  // Compute proportional column widths (summing to 190mm for A4 portrait with 10mm margins)
  const contentW = 190;
  const subjW = totalCols >= 15 ? 31 : 33;
  const pctW = 12.5;
  const grW = 8.5;
  const overallMarksW = 11.5;
  const numCompsAndTotals = totalCols - 4; // excluding Subject, Overall Marks, %, Gr
  const compW = numCompsAndTotals > 0 ? (contentW - subjW - pctW - grW - overallMarksW) / numCompsAndTotals : 12;

  const colWidthsMm = [subjW];
  for (let i = 0; i < numCompsAndTotals; i++) colWidthsMm.push(compW);
  colWidthsMm.push(overallMarksW, pctW, grW);

  return {
    isMultiTerm: true,
    title: data.reportFormat?.examTitle || 'CONSOLIDATED ACADEMIC PERFORMANCE',
    topRow,
    subRow,
    rows,
    totalCols,
    colWidthsMm,
    totalColIndices,
  };
}

/**
 * Generates an A4 Portrait PDF document for one student using jsPDF & jsPDF-AutoTable,
 * strictly driven by the class's resolved reportFormat and validated database records.
 */
export async function generateStudentReportPdfBytes(data, res, opts = {}) {
  const issueDateOverride = typeof opts === 'string' ? opts : opts.issueDateOverride || '';
  const showPhotoPref =
    typeof opts === 'object' && opts.showStudentPhoto !== undefined
      ? opts.showStudentPhoto
      : data.reportFormat?.sections?.studentPhoto === true;

  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  const pageW = 210;
  const pageH = 297;
  const margin = 10;
  const contentW = pageW - margin * 2; // 190mm
  const fmt = data.reportFormat;
  const sec = fmt?.sections || {};
  const settings = data.settings || {};
  const st = res.student;

  const navy = [30, 58, 138];
  const lightBlue = [239, 246, 255];
  const tableHeadBg = [219, 234, 254];
  const groupHeadBg = [191, 219, 254];
  const totalCellBg = [241, 245, 249];
  const slateText = [15, 23, 42];
  const mutedText = [71, 85, 105];

  // Outer institutional double frame
  doc.setDrawColor(...navy);
  doc.setLineWidth(0.7);
  doc.rect(margin - 2, margin - 2, contentW + 4, pageH - (margin - 2) * 2);
  doc.setLineWidth(0.25);
  doc.rect(margin - 0.8, margin - 0.8, contentW + 1.6, pageH - (margin - 0.8) * 2);

  let y = margin + 3.5;

  // A. Header Section
  if (sec.header !== false) {
    const logoSize = 16.5;
    const leftLogoX = margin + 2;
    const rightLogoX = pageW - margin - 2 - logoSize;
    if (sec.schoolLogo !== false && settings.logoDataUrl) {
      try {
        const imgType = settings.logoDataUrl.includes('jpeg') || settings.logoDataUrl.includes('jpg') ? 'JPEG' : 'PNG';
        doc.addImage(settings.logoDataUrl, imgType, leftLogoX, y - 1, logoSize, logoSize);
        doc.addImage(settings.logoDataUrl, imgType, rightLogoX, y - 1, logoSize, logoSize);
      } catch (_) {
        drawFallbackCrestPdf(doc, leftLogoX + logoSize / 2, y + 7.5, 7.5);
        drawFallbackCrestPdf(doc, rightLogoX + logoSize / 2, y + 7.5, 7.5);
      }
    } else if (sec.schoolLogo !== false) {
      drawFallbackCrestPdf(doc, leftLogoX + logoSize / 2, y + 7.5, 7.5);
      drawFallbackCrestPdf(doc, rightLogoX + logoSize / 2, y + 7.5, 7.5);
    }

    const rawFontSize = Number(opts.schoolNameFontSizeOverride ?? settings.schoolNameFontSize ?? 16.5);
    const schoolNameFontSize = Math.min(24, Math.max(12, Number.isFinite(rawFontSize) ? rawFontSize : 16.5));
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(schoolNameFontSize);
    doc.setTextColor(...navy);
    doc.text(String(settings.schoolName || 'SISTER NIVEDITA MODEL SCHOOL').toUpperCase(), pageW / 2, y + 4.8, {
      align: 'center',
      maxWidth: contentW - 42,
    });

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.2);
    doc.setTextColor(...mutedText);
    if (settings.schoolAddress) {
      doc.text(String(settings.schoolAddress), pageW / 2, y + 9.8, {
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
      doc.text(contactLine, pageW / 2, y + 14.0, { align: 'center' });
    }

    y += 17.5;
    doc.setDrawColor(...navy);
    doc.setLineWidth(0.5);
    doc.line(margin, y, pageW - margin, y);
    y += 2.8;

    // Report Card Banner
    doc.setFillColor(...navy);
    doc.rect(margin, y, contentW, 6.8, 'F');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9.5);
    doc.setTextColor(255, 255, 255);
    const scopeSuffix = data.exams.length === 1 ? ` · ${data.exams[0].name.toUpperCase()}` : '';
    const bannerText = `${settings.reportCardTitle || 'REPORT CARD'} — SESSION ${data.session?.name || ''}${scopeSuffix}`;
    doc.text(bannerText, pageW / 2, y + 4.7, { align: 'center' });
    y += 9.3;
  }

  // B. Student Identity Block (Full width when photo is deactivated)
  if (sec.studentIdentity !== false) {
    const showPhoto = !!showPhotoPref;
    const boxH = 23.5;
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(148, 163, 184);
    doc.setLineWidth(0.25);
    doc.rect(margin, y, contentW, boxH, 'FD');
    doc.setFillColor(...navy);
    doc.rect(margin, y, 1.2, boxH, 'F');

    const infoW = showPhoto ? contentW - 25 : contentW - 4;
    const col1X = margin + 3.5;
    const col2X = margin + infoW * 0.53;
    const colW = infoW * 0.46;

    const drawField = (label, value, x, fy) => {
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(8.2);
      doc.setTextColor(...navy);
      doc.text(`${label}:`, x, fy);
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(...slateText);
      const valStr = doc.splitTextToSize(String(value || '—'), colW - 25)[0] || '—';
      doc.text(valStr, x + 25, fy);
    };

    drawField('Student Name', st.name, col1X, y + 5);
    drawField('Student ID', st.studentId, col2X, y + 5);
    drawField('Father Name', st.fatherName, col1X, y + 10.2);
    drawField('Class & Sec', `${st.className} — Section ${st.sectionName}`, col2X, y + 10.2);
    drawField('Mother Name', st.motherName, col1X, y + 15.4);
    drawField('Roll Number', st.rollNumber, col2X, y + 15.4);
    drawField('Date of Birth', formatDate(st.dob), col1X, y + 20.6);
    drawField('Session', data.session?.name || '—', col2X, y + 20.6);

    if (showPhoto) {
      const px = margin + contentW - 21;
      const py = y + 1.5;
      doc.setDrawColor(148, 163, 184);
      doc.setFillColor(255, 255, 255);
      doc.rect(px, py, 18, 20.5, 'FD');
      if (st.photoDataUrl) {
        try {
          const pType = st.photoDataUrl.includes('jpeg') || st.photoDataUrl.includes('jpg') ? 'JPEG' : 'PNG';
          doc.addImage(st.photoDataUrl, pType, px + 0.4, py + 0.4, 17.2, 19.7);
        } catch (_) {
          // ignore
        }
      } else {
        doc.setFontSize(6.5);
        doc.setTextColor(148, 163, 184);
        doc.text('PHOTO', px + 9, py + 11, { align: 'center' });
      }
    }
    y += boxH + 3.2;
  }

  // C. Scholastic Area Table
  if (sec.scholasticArea !== false) {
    const model = buildScholasticTableModel(data, res);
    doc.setFillColor(...lightBlue);
    doc.setDrawColor(...navy);
    doc.setLineWidth(0.25);
    doc.rect(margin, y, contentW, 5.6, 'FD');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.4);
    doc.setTextColor(...navy);
    doc.text(`SCHOLASTIC AREAS — ${model.title}`, margin + 3, y + 3.9);
    y += 5.6;

    const denseSubjectPad = res.subjects.length > 8 ? 1.3 : 1.7;

    if (model.isMultiTerm) {
      const colStyles = {};
      model.colWidthsMm.forEach((w, idx) => {
        colStyles[idx] =
          idx === 0
            ? { halign: 'left', fontStyle: 'bold', cellWidth: w }
            : { cellWidth: w };
      });

      autoTable(doc, {
        startY: y,
        margin: { left: margin, right: margin },
        tableWidth: contentW,
        head: [model.topRow, model.subRow],
        body: model.rows,
        theme: 'grid',
        styles: {
          font: 'helvetica',
          fontSize: model.totalCols >= 15 ? 6.8 : 7.2,
          cellPadding: { top: denseSubjectPad, bottom: denseSubjectPad, left: 1, right: 1 },
          textColor: slateText,
          lineColor: [100, 116, 139],
          lineWidth: 0.2,
          halign: 'center',
          valign: 'middle',
          overflow: 'linebreak',
        },
        headStyles: {
          fillColor: tableHeadBg,
          textColor: navy,
          fontStyle: 'bold',
          fontSize: model.totalCols >= 15 ? 6.5 : 6.9,
          cellPadding: { top: 1.5, bottom: 1.5, left: 0.8, right: 0.8 },
        },
        didParseCell: (hookData) => {
          if (hookData.section === 'head' && hookData.row.index === 0) {
            hookData.cell.styles.fillColor = groupHeadBg;
            hookData.cell.styles.fontSize = 7.2;
          }
          if (hookData.section === 'body' && model.totalColIndices.has(hookData.column.index)) {
            hookData.cell.styles.fillColor = totalCellBg;
            hookData.cell.styles.fontStyle = 'bold';
          }
        },
        columnStyles: colStyles,
      });
    } else {
      autoTable(doc, {
        startY: y,
        margin: { left: margin, right: margin },
        tableWidth: contentW,
        head: [model.headers],
        body: model.rows,
        theme: 'grid',
        styles: {
          font: 'helvetica',
          fontSize: 8.2,
          cellPadding: denseSubjectPad + 0.3,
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
          fontSize: 7.8,
        },
        didParseCell: (hookData) => {
          if (hookData.section === 'body' && model.totalColIndices.has(hookData.column.index)) {
            hookData.cell.styles.fillColor = totalCellBg;
            hookData.cell.styles.fontStyle = 'bold';
          }
        },
        columnStyles: {
          0: { halign: 'left', fontStyle: 'bold', cellWidth: 44 },
        },
      });
    }
    y = doc.lastAutoTable.finalY + 3.2;
  }

  // D. Overall Result Strip (OVERALL MARKS keeps obtained / max before PERCENTAGE & GRADE)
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
    doc.rect(margin, y, contentW, 11.5, 'FD');

    cells.forEach((c, idx) => {
      const cx = margin + idx * cellW;
      if (idx > 0) {
        doc.setDrawColor(147, 197, 253);
        doc.line(cx, y, cx, y + 11.5);
      }
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.2);
      doc.setTextColor(...navy);
      doc.text(c.label, cx + cellW / 2, y + 4.1, { align: 'center' });
      doc.setFontSize(10);
      doc.setTextColor(...slateText);
      doc.text(String(c.value), cx + cellW / 2, y + 9.2, { align: 'center' });
    });
    y += 14.5;
  }

  // E & F. Co-Scholastic Areas and Discipline Side-by-Side (T1 / T2 columns in Consolidated View)
  const showCo = sec.coScholastic !== false;
  const showDisc = sec.discipline !== false;
  const isMultiTerm = data.exams.length > 1;
  if (showCo || showDisc) {
    const coFields = data.reportFields.filter((f) => f.group === 'coScholastic');
    const discFields = data.reportFields.filter((f) => f.group === 'discipline');
    const gap = 3.5;
    const halfW = showCo && showDisc ? (contentW - gap) / 2 : contentW;
    const startY = y;
    let endY1 = startY;
    let endY2 = startY;

    const termShortLabels = data.exams.map((_, idx) => `T${idx + 1}`);
    const buildEvalRows = (fields) =>
      fields.map((f) =>
        isMultiTerm
          ? [f.name, ...data.exams.map((ex) => res.coScholasticByExam?.[ex.id]?.[f.id] || '—')]
          : [f.name, res.coScholasticGrades[f.id] || '—']
      );
    const evalColStyles = isMultiTerm
      ? {
          1: { halign: 'center', fontStyle: 'bold', cellWidth: 11 },
          2: { halign: 'center', fontStyle: 'bold', cellWidth: 11 },
        }
      : { 1: { halign: 'center', fontStyle: 'bold', cellWidth: 16 } };

    if (showCo) {
      autoTable(doc, {
        startY,
        margin: { left: margin, right: pageW - margin - halfW },
        tableWidth: halfW,
        head: [
          isMultiTerm
            ? ['CO-SCHOLASTIC AREAS (3-PT SCALE)', ...termShortLabels]
            : ['CO-SCHOLASTIC AREAS (3-PT SCALE)', 'GRADE'],
        ],
        body: buildEvalRows(coFields),
        theme: 'grid',
        styles: {
          fontSize: 7.6,
          cellPadding: 1.6,
          textColor: slateText,
          lineColor: [100, 116, 139],
          lineWidth: 0.2,
        },
        headStyles: { fillColor: tableHeadBg, textColor: navy, fontStyle: 'bold', fontSize: 7.1 },
        columnStyles: evalColStyles,
      });
      endY1 = doc.lastAutoTable.finalY;
    }

    if (showDisc) {
      const leftX = showCo ? margin + halfW + gap : margin;
      autoTable(doc, {
        startY,
        margin: { left: leftX, right: margin },
        tableWidth: halfW,
        head: [
          isMultiTerm
            ? ['DISCIPLINE (3-PT SCALE)', ...termShortLabels]
            : ['DISCIPLINE (3-PT SCALE)', 'GRADE'],
        ],
        body: buildEvalRows(discFields),
        theme: 'grid',
        styles: {
          fontSize: 7.6,
          cellPadding: 1.6,
          textColor: slateText,
          lineColor: [100, 116, 139],
          lineWidth: 0.2,
        },
        headStyles: { fillColor: tableHeadBg, textColor: navy, fontStyle: 'bold', fontSize: 7.1 },
        columnStyles: evalColStyles,
      });
      endY2 = doc.lastAutoTable.finalY;
    }
    y = Math.max(endY1, endY2) + 3.2;
  }

  // G1. Dedicated Class Teacher Remarks Section (2-line handwritten space if blank)
  if (sec.remarks !== false) {
    const remarksText = (res.remarks || '').trim();
    const wrapped = remarksText ? doc.splitTextToSize(remarksText, contentW - 8) : [];
    const remarksBoxH = remarksText ? Math.max(12.5, Math.min(2, wrapped.length) * 4.5 + 7.5) : 16.5;

    doc.setDrawColor(148, 163, 184);
    doc.setFillColor(255, 255, 255);
    doc.setLineWidth(0.25);
    doc.rect(margin, y, contentW, remarksBoxH, 'FD');
    doc.setFillColor(...navy);
    doc.rect(margin, y, 1.2, remarksBoxH, 'F');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.8);
    doc.setTextColor(...navy);
    doc.text('CLASS TEACHER REMARKS:', margin + 3.5, y + 4.4);

    if (remarksText) {
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(8.3);
      doc.setTextColor(...slateText);
      doc.text(wrapped.slice(0, 2), margin + 3.5, y + 9.2);
    } else {
      // Blank 2-line handwritten area (subtle writing rules, no dash)
      doc.setDrawColor(203, 213, 225);
      doc.setLineWidth(0.2);
      doc.line(margin + 3.5, y + 10.2, margin + contentW - 3.5, y + 10.2);
      doc.line(margin + 3.5, y + 14.8, margin + contentW - 3.5, y + 14.8);
    }
    y += remarksBoxH + 2.8;
  }

  // G2. Attendance & Date of Issue Parallel Row (Left & Right ends)
  if (sec.attendance !== false || sec.issueDate !== false) {
    const barH = 8.2;
    doc.setDrawColor(148, 163, 184);
    doc.setFillColor(248, 250, 252);
    doc.setLineWidth(0.25);
    doc.rect(margin, y, contentW, barH, 'FD');

    if (sec.attendance !== false) {
      const attText = res.attendance
        ? `${res.attendance.attendDays} / ${res.attendance.totalWorkingDays} Days (${res.attendance.displayPercent})`
        : '—';
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(8.1);
      doc.setTextColor(...navy);
      doc.text('Attendance:', margin + 3.5, y + 5.3);
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(...slateText);
      doc.text(attText, margin + 23.5, y + 5.3);
    }

    if (sec.issueDate !== false) {
      const dt = issueDateOverride || todayISO();
      const dateStr = formatDate(dt);
      const rightX = margin + contentW - 3.5;
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(8.1);
      doc.setTextColor(...slateText);
      const valW = doc.getTextWidth(dateStr);
      doc.text(dateStr, rightX, y + 5.3, { align: 'right' });

      doc.setFont('helvetica', 'bold');
      doc.setTextColor(...navy);
      doc.text('Date of Issue:', rightX - valW - 2, y + 5.3, { align: 'right' });
    }
    y += barH + 3;
  }

  // H. Signatures (anchored neatly toward bottom of single A4 page with room for signature)
  if (sec.signatures !== false) {
    const sigY = Math.max(y + 15, pageH - 28);
    const leftCenter = margin + 34;
    const rightCenter = pageW - margin - 34;

    if (settings.classTeacherSignatureDataUrl) {
      try {
        const sType = settings.classTeacherSignatureDataUrl.includes('jpeg') ? 'JPEG' : 'PNG';
        doc.addImage(settings.classTeacherSignatureDataUrl, sType, leftCenter - 18, sigY - 13, 36, 11);
      } catch (_) {
        // ignore
      }
    }
    if (settings.principalSignatureDataUrl) {
      try {
        const sType = settings.principalSignatureDataUrl.includes('jpeg') ? 'JPEG' : 'PNG';
        doc.addImage(settings.principalSignatureDataUrl, sType, rightCenter - 18, sigY - 13, 36, 11);
      } catch (_) {
        // ignore
      }
    }

    doc.setDrawColor(51, 65, 85);
    doc.setLineWidth(0.3);
    doc.line(leftCenter - 24, sigY, leftCenter + 24, sigY);
    doc.line(rightCenter - 24, sigY, rightCenter + 24, sigY);

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.3);
    doc.setTextColor(...navy);
    doc.text(settings.classTeacherLabel || 'Class Teacher', leftCenter, sigY + 4.2, { align: 'center' });
    doc.text(settings.principalLabel || 'Principal', rightCenter, sigY + 4.2, { align: 'center' });
  }

  // Grading Scale Reference Footer
  if (sec.gradingLegend !== false && data.gradingScale?.bands?.length) {
    const legendText =
      'Grading Scale: ' +
      sortByOrder(data.gradingScale.bands)
        .map((b) => `${b.grade} (${b.minPercent}–${b.maxPercent}%)`)
        .join('  |  ');
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.6);
    doc.setTextColor(...mutedText);
    doc.text(legendText, pageW / 2, pageH - margin - 1.5, {
      align: 'center',
      maxWidth: contentW - 4,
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
  doc.setFontSize(6.2);
  doc.setTextColor(255, 255, 255);
  doc.text('SNMS', cx, cy + 2, { align: 'center' });
}

function buildHtmlReportCardPreview(data, res, opts = {}) {
  const issueDateOverride = typeof opts === 'string' ? opts : opts.issueDateOverride || '';
  const showPhotoPref =
    typeof opts === 'object' && opts.showStudentPhoto !== undefined
      ? opts.showStudentPhoto
      : data.reportFormat?.sections?.studentPhoto === true;

  const fmt = data.reportFormat;
  const sec = fmt?.sections || {};
  const settings = data.settings || {};
  const st = res.student;
  const model = buildScholasticTableModel(data, res);
  const coFields = data.reportFields.filter((f) => f.group === 'coScholastic');
  const discFields = data.reportFields.filter((f) => f.group === 'discipline');
  const issueDt = issueDateOverride || todayISO();
  const isMultiTerm = data.exams.length > 1;
  const termShortLabels = data.exams.map((_, idx) => `T${idx + 1}`);
  const scopeSuffix = data.exams.length === 1 ? ` · ${escapeHtml(data.exams[0].name.toUpperCase())}` : '';

  let scholasticTableHtml = '';
  if (sec.scholasticArea !== false) {
    if (model.isMultiTerm) {
      const totalWidth = model.colWidthsMm.reduce((s, w) => s + w, 0);
      const colgroupHtml = `<colgroup>${model.colWidthsMm
        .map((w) => `<col style="width:${((w / totalWidth) * 100).toFixed(2)}%;" />`)
        .join('')}</colgroup>`;
      const topHeadersHtml = model.topRow
        .map((cell) => {
          if (cell.rowSpan) return `<th rowspan="${cell.rowSpan}" class="rc-th-group">${escapeHtml(cell.content)}</th>`;
          return `<th colspan="${cell.colSpan}" class="rc-th-group">${escapeHtml(cell.content)}</th>`;
        })
        .join('');
      const subHeadersHtml = model.subRow
        .map((h) => `<th>${escapeHtml(h).replace(/\n/g, '<br>')}</th>`)
        .join('');

      scholasticTableHtml = `
        <div class="rc-section-title">SCHOLASTIC AREAS — ${escapeHtml(model.title)}</div>
        <div class="rc-table-wrap">
          <table class="rc-table rc-table-dense">
            ${colgroupHtml}
            <thead>
              <tr>${topHeadersHtml}</tr>
              <tr>${subHeadersHtml}</tr>
            </thead>
            <tbody>
              ${model.rows
                .map(
                  (row) =>
                    `<tr>${row
                      .map((cell, i) => {
                        const clsName = i === 0 ? 'subj-col' : model.totalColIndices.has(i) ? 'num-col tot-col' : 'num-col';
                        return `<td class="${clsName}">${escapeHtml(cell)}</td>`;
                      })
                      .join('')}</tr>`
                )
                .join('')}
            </tbody>
          </table>
        </div>
      `;
    } else {
      scholasticTableHtml = `
        <div class="rc-section-title">SCHOLASTIC AREAS — ${escapeHtml(model.title)}</div>
        <div class="rc-table-wrap">
          <table class="rc-table">
            <thead>
              <tr>${model.headers.map((h) => `<th>${escapeHtml(h).replace(/\n/g, '<br>')}</th>`).join('')}</tr>
            </thead>
            <tbody>
              ${model.rows
                .map(
                  (row) =>
                    `<tr>${row
                      .map((cell, i) => {
                        const clsName = i === 0 ? 'subj-col' : model.totalColIndices.has(i) ? 'num-col tot-col' : 'num-col';
                        return `<td class="${clsName}">${escapeHtml(cell)}</td>`;
                      })
                      .join('')}</tr>`
                )
                .join('')}
            </tbody>
          </table>
        </div>
      `;
    }
  }

  const renderEvalTableHtml = (title, fields) => `
    <table class="rc-table" style="margin-bottom:0;">
      <colgroup>
        <col style="width:${isMultiTerm ? '68%' : '76%'};" />
        ${
          isMultiTerm
            ? termShortLabels.map(() => `<col style="width:${(32 / termShortLabels.length).toFixed(2)}%;" />`).join('')
            : '<col style="width:24%;" />'
        }
      </colgroup>
      <thead>
        <tr>
          <th style="text-align:left;padding-left:6px;">${title}</th>
          ${
            isMultiTerm
              ? termShortLabels.map((lbl) => `<th>${lbl}</th>`).join('')
              : '<th>GRADE</th>'
          }
        </tr>
      </thead>
      <tbody>
        ${fields
          .map(
            (f) => `
          <tr>
            <td class="subj-col">${escapeHtml(f.name)}</td>
            ${
              isMultiTerm
                ? data.exams
                    .map((ex) => `<td class="num-col"><strong>${escapeHtml(res.coScholasticByExam?.[ex.id]?.[f.id] || '—')}</strong></td>`)
                    .join('')
                : `<td class="num-col"><strong>${escapeHtml(res.coScholasticGrades[f.id] || '—')}</strong></td>`
            }
          </tr>`
          )
          .join('')}
      </tbody>
    </table>
  `;

  const remarksText = (res.remarks || '').trim();

  const rawFontSize = Number(opts.schoolNameFontSizeOverride ?? settings.schoolNameFontSize ?? 16.5);
  const schoolNameFontSizePt = Math.min(24, Math.max(12, Number.isFinite(rawFontSize) ? rawFontSize : 16.5));
  const schoolNameFontSizePx = Math.round(schoolNameFontSizePt * 1.4);
  const logoHtml =
    sec.schoolLogo !== false
      ? `<img src="${settings.logoDataUrl || '/assets/logo.svg'}" alt="School Logo" class="rc-logo" referrerpolicy="no-referrer" />`
      : '<div style="width:62px;flex-shrink:0;"></div>';

  return `
    <div class="rc-sheet">
      <div class="rc-outer-frame">
        ${
          sec.header !== false
            ? `
          <div class="rc-header">
            ${logoHtml}
            <div class="rc-header-center">
              <h2 class="rc-school-name" style="font-size:${schoolNameFontSizePx}px;">${escapeHtml(settings.schoolName || 'SISTER NIVEDITA MODEL SCHOOL')}</h2>
              <div class="rc-school-meta">${escapeHtml(settings.schoolAddress || '')}</div>
              <div class="rc-school-meta">
                ${settings.mobileNumber ? `Phone: ${escapeHtml(settings.mobileNumber)}` : ''}
                ${settings.mobileNumber && settings.emailAddress ? ' · ' : ''}
                ${settings.emailAddress ? `Email: ${escapeHtml(settings.emailAddress)}` : ''}
              </div>
            </div>
            ${logoHtml}
          </div>
          <div class="rc-report-banner">
            ${escapeHtml(settings.reportCardTitle || 'REPORT CARD')} — SESSION ${escapeHtml(data.session?.name || '')}${scopeSuffix}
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
              showPhotoPref
                ? st.photoDataUrl
                  ? `<img src="${st.photoDataUrl}" alt="${escapeHtml(st.name)}" class="rc-student-photo" referrerpolicy="no-referrer" />`
                  : `<div class="rc-student-photo">Student<br>Photo</div>`
                : ''
            }
          </div>`
            : ''
        }

        ${scholasticTableHtml}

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
            ${sec.coScholastic !== false ? renderEvalTableHtml('CO-SCHOLASTIC AREAS (3-PT SCALE)', coFields) : ''}
            ${sec.discipline !== false ? renderEvalTableHtml('DISCIPLINE (3-PT SCALE)', discFields) : ''}
          </div>`
            : ''
        }

        ${
          sec.remarks !== false
            ? `
          <div class="rc-remarks-box">
            <div class="rc-remarks-label">CLASS TEACHER REMARKS:</div>
            ${
              remarksText
                ? `<div class="rc-remarks-text">${escapeHtml(remarksText)}</div>`
                : `<div class="rc-remarks-handwrite">
                     <div class="rc-remarks-rule"></div>
                     <div class="rc-remarks-rule"></div>
                   </div>`
            }
          </div>`
            : ''
        }

        ${
          sec.attendance !== false || sec.issueDate !== false
            ? `
          <div class="rc-att-issue-bar">
            <div>
              ${
                sec.attendance !== false
                  ? `<span class="rc-info-label" style="min-width:auto;margin-right:6px;">Attendance:</span><span class="rc-info-val text-mono">${res.attendance ? `${res.attendance.attendDays} / ${res.attendance.totalWorkingDays} Days (${escapeHtml(res.attendance.displayPercent)})` : '—'}</span>`
                  : ''
              }
            </div>
            <div>
              ${
                sec.issueDate !== false
                  ? `<span class="rc-info-label" style="min-width:auto;margin-right:6px;">Date of Issue:</span><span class="rc-info-val text-mono">${formatDate(issueDt)}</span>`
                  : ''
              }
            </div>
          </div>`
            : ''
        }

        ${
          sec.signatures !== false
            ? `
          <div class="rc-signatures">
            <div class="rc-sig-block">
              ${settings.classTeacherSignatureDataUrl ? `<img src="${settings.classTeacherSignatureDataUrl}" alt="Class Teacher Signature" class="rc-sig-img" referrerpolicy="no-referrer" />` : '<div style="height:34px;"></div>'}
              <div class="rc-sig-line">${escapeHtml(settings.classTeacherLabel || 'Class Teacher')}</div>
            </div>
            <div class="rc-sig-block">
              ${settings.principalSignatureDataUrl ? `<img src="${settings.principalSignatureDataUrl}" alt="Principal Signature" class="rc-sig-img" referrerpolicy="no-referrer" />` : '<div style="height:34px;"></div>'}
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
