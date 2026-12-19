// Configuration-Driven Report Card Format Management (Format 0 to Format 4 + Custom)
import { deleteByKey, getAll, put } from './database.js';
import { renderGradingTab } from './grading.js';
import { closeModal, confirmDialog, escapeHtml, showModal, showToast, sortByOrder, uid } from './utilities.js';

let currentSubTab = 'formats';

export const FORMAT_SECTION_LABELS = [
  { key: 'header', label: 'School Header (Name, Address, Contact)' },
  { key: 'schoolLogo', label: 'School Logo / Emblem' },
  { key: 'studentIdentity', label: 'Student Identity Block' },
  { key: 'studentPhoto', label: 'Student Photograph Box' },
  { key: 'scholasticArea', label: 'Scholastic Areas Table' },
  { key: 'overallResult', label: 'Overall Result Summary (Marks, %, Grade)' },
  { key: 'rank', label: 'Class / Section Rank' },
  { key: 'coScholastic', label: 'Co-Scholastic Areas (3-Point Scale)' },
  { key: 'discipline', label: 'Discipline Table (3-Point Scale)' },
  { key: 'attendance', label: 'Attendance (Present / Working Days & %)' },
  { key: 'remarks', label: 'Class Teacher Remarks' },
  { key: 'issueDate', label: 'Issue Date' },
  { key: 'signatures', label: 'Signatures (Class Teacher & Principal)' },
  { key: 'gradingLegend', label: 'Grading Scale Reference Legend' },
];

/**
 * Resolves a report format with inheritance from its parentFormatId chain (e.g., Format 4 -> 3 -> 2 -> 0).
 */
export function resolveEffectiveFormat(formats, classId) {
  const formatMap = new Map(formats.map((f) => [f.id, f]));
  let target =
    formats.find((f) => Array.isArray(f.classIds) && f.classIds.includes(classId)) ||
    formatMap.get('fmt_0_common') ||
    formats[0];
  if (!target) return null;

  // Walk inheritance chain root-first
  const chain = [];
  const visited = new Set();
  let cursor = target;
  while (cursor && !visited.has(cursor.id)) {
    chain.unshift(cursor);
    visited.add(cursor.id);
    cursor = cursor.parentFormatId ? formatMap.get(cursor.parentFormatId) : null;
  }

  let mergedSections = {};
  let mergedRankConfig = {};
  let merged = {};
  for (const node of chain) {
    merged = { ...merged, ...node };
    mergedSections = { ...mergedSections, ...(node.sections || {}) };
    if (node.rankConfig) {
      mergedRankConfig = {
        ...mergedRankConfig,
        ...node.rankConfig,
        termWeightages: {
          ...(mergedRankConfig.termWeightages || {}),
          ...(node.rankConfig.termWeightages || {}),
        },
      };
    }
  }
  return { ...merged, sections: mergedSections, rankConfig: mergedRankConfig };
}

export async function renderFormatsAndGradingModule(container) {
  container.innerHTML = `
    <div class="page-header">
      <div>
        <h1 class="page-title">Report Card Formats &amp; Grading</h1>
        <p class="page-subtitle">Manage configuration-driven report card formats (Format 0–4), field visibility, Co-Scholastic/Discipline areas, and 8-point grading scales.</p>
      </div>
    </div>

    <div class="tabs" role="tablist">
      <button type="button" class="tab-btn ${currentSubTab === 'formats' ? 'active' : ''}" data-tab="formats">Report Card Formats (0–4)</button>
      <button type="button" class="tab-btn ${currentSubTab === 'fields' ? 'active' : ''}" data-tab="fields">Co-Scholastic &amp; Discipline Fields</button>
      <button type="button" class="tab-btn ${currentSubTab === 'grading' ? 'active' : ''}" data-tab="grading">Grading Scales (A+ to E)</button>
    </div>

    <div id="formats-tab-body"></div>
  `;

  container.querySelectorAll('.tab-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      currentSubTab = btn.dataset.tab;
      renderFormatsAndGradingModule(container);
    });
  });

  const body = container.querySelector('#formats-tab-body');
  if (currentSubTab === 'formats') {
    await renderFormatsTab(body);
  } else if (currentSubTab === 'fields') {
    await renderReportFieldsTab(body);
  } else if (currentSubTab === 'grading') {
    await renderGradingTab(body);
  }
}

async function renderFormatsTab(container) {
  const [formats, classes, classSubjects, subjects, subjectComponents, components, exams] = await Promise.all([
    getAll('reportFormats'),
    getAll('classes'),
    getAll('classSubjects'),
    getAll('subjects'),
    getAll('subjectComponents'),
    getAll('components'),
    getAll('examinations'),
  ]);
  const sortedFormats = sortByOrder(formats);
  const sortedClasses = sortByOrder(classes);
  const subjectMap = new Map(subjects.map((s) => [s.id, s.name]));
  const compMap = new Map(components.map((c) => [c.id, c.name]));
  const formatMap = new Map(sortedFormats.map((f) => [f.id, f]));
  const selectedFmtId = container.dataset.selectedFmtId || sortedFormats[1]?.id || sortedFormats[0]?.id || '';
  const activeFmt = formatMap.get(selectedFmtId) || sortedFormats[0];
  const primaryExam = sortByOrder(exams)[0];

  const summarizeClassStructure = (classId) => {
    const subs = sortByOrder(classSubjects.filter((cs) => cs.classId === classId && cs.active !== false))
      .map((cs) => subjectMap.get(cs.subjectId))
      .filter(Boolean);
    const comps = new Map();
    if (primaryExam) {
      subjectComponents
        .filter((sc) => sc.classId === classId && sc.examId === primaryExam.id && sc.active !== false)
        .forEach((sc) => {
          if (!comps.has(sc.componentId)) {
            comps.set(sc.componentId, `${compMap.get(sc.componentId) || sc.componentId} (${sc.maxMarks})`);
          }
        });
    }
    return {
      subjects: subs.join(', ') || 'None configured',
      components: Array.from(comps.values()).join(' + ') || 'None configured',
    };
  };

  container.innerHTML = `
    <div class="grid-2" style="grid-template-columns: 340px minmax(0, 1fr);">
      <section class="panel" style="margin-bottom:0;">
        <div class="panel-header">
          <h3 class="panel-title">Report Formats</h3>
          <button type="button" class="btn btn-primary btn-xs" id="add-format-btn">New Format</button>
        </div>
        <div style="display:flex;flex-direction:column;gap:8px;">
          ${sortedFormats
            .map((fmt) => {
              const clsNames = (fmt.classIds || [])
                .map((cid) => sortedClasses.find((c) => c.id === cid)?.name)
                .filter(Boolean)
                .join(', ');
              const parentName = fmt.parentFormatId ? formatMap.get(fmt.parentFormatId)?.code : 'Base Foundation';
              const isSelected = fmt.id === activeFmt?.id;
              return `
                <button type="button" class="shortcut-item" data-select-fmt="${fmt.id}" style="${isSelected ? 'border-color:var(--brand-blue);background:var(--brand-blue-tint);' : ''}">
                  <span class="shortcut-title">${escapeHtml(fmt.name)}</span>
                  <span class="shortcut-desc">Inherits: ${escapeHtml(parentName || 'None')} · Classes: ${escapeHtml(clsNames || 'Base Template')}</span>
                </button>`;
            })
            .join('')}
        </div>
      </section>

      <section class="panel" style="margin-bottom:0;">
        ${
          activeFmt
            ? `
          <div class="panel-header">
            <div>
              <h3 class="panel-title">${escapeHtml(activeFmt.name)}</h3>
              <div class="meta-row" style="margin-top:3px;">
                <span>${escapeHtml(activeFmt.description || 'Configurable report card format')}</span>
              </div>
            </div>
            ${
              activeFmt.id !== 'fmt_0_common'
                ? `<button type="button" class="btn btn-ghost btn-xs" id="delete-format-btn">Delete Format</button>`
                : ''
            }
          </div>

          <form id="format-editor-form">
            <div class="form-grid-2" style="margin-bottom:16px;">
              <div class="field">
                <label for="fmt-code">Format Code *</label>
                <input type="text" id="fmt-code" required value="${escapeHtml(activeFmt.code)}" />
              </div>
              <div class="field">
                <label for="fmt-name">Format Name *</label>
                <input type="text" id="fmt-name" required value="${escapeHtml(activeFmt.name)}" />
              </div>
              <div class="field">
                <label for="fmt-parent">Inherits From</label>
                <select id="fmt-parent" ${activeFmt.id === 'fmt_0_common' ? 'disabled' : ''}>
                  <option value="">None (Standalone Base)</option>
                  ${sortedFormats
                    .filter((f) => f.id !== activeFmt.id)
                    .map(
                      (f) => `<option value="${f.id}" ${activeFmt.parentFormatId === f.id ? 'selected' : ''}>${escapeHtml(f.name)}</option>`
                    )
                    .join('')}
                </select>
              </div>
              <div class="field">
                <label for="fmt-exam-title">Default Examination Heading</label>
                <input type="text" id="fmt-exam-title" value="${escapeHtml(activeFmt.examTitle || 'ANNUAL EXAMINATION (100 MARKS)')}" />
              </div>
              <div class="field" style="grid-column:span 2;">
                <label for="fmt-desc">Notes / Description</label>
                <input type="text" id="fmt-desc" value="${escapeHtml(activeFmt.description || '')}" />
              </div>
            </div>

            <div class="field" style="margin-bottom:16px;">
              <label>Assigned Classes (one format can serve multiple classes)</label>
              <div style="display:flex;flex-wrap:wrap;gap:10px 18px;padding:6px 0;">
                ${sortedClasses
                  .map(
                    (c) => `
                  <label class="checkbox-row" style="padding:0;">
                    <input type="checkbox" class="fmt-class-chk" value="${c.id}" ${(activeFmt.classIds || []).includes(c.id) ? 'checked' : ''} />
                    <span>${escapeHtml(c.name)}</span>
                  </label>`
                  )
                  .join('')}
              </div>
            </div>

            <hr class="divider" />

            <h4 class="section-heading">Configurable Section &amp; Field Visibility</h4>
            <div class="form-grid-2" style="margin-bottom:16px;">
              ${FORMAT_SECTION_LABELS.map(
                (sec) => `
                <label class="checkbox-row">
                  <input type="checkbox" class="fmt-sec-chk" data-sec-key="${sec.key}" ${activeFmt.sections?.[sec.key] !== false ? 'checked' : ''} />
                  <span>${escapeHtml(sec.label)}</span>
                </label>`
              ).join('')}
            </div>

            <label class="checkbox-row" style="margin-bottom:16px;">
              <input type="checkbox" id="fmt-show-terms" ${activeFmt.showTermBreakdown !== false ? 'checked' : ''} />
              <span>Display term-wise &amp; component-wise breakdown in Scholastic Table</span>
            </label>

            <hr class="divider" />

            <h4 class="section-heading">Rank Calculation &amp; Multi-page PDF Ordering</h4>
            <div class="form-grid-2" style="margin-bottom:14px;">
              <div class="field">
                <label for="fmt-rank-scope">Rank Calculation Scope</label>
                <select id="fmt-rank-scope">
                  <option value="class" ${(activeFmt.rankConfig?.scope || 'class') === 'class' ? 'selected' : ''}>Class-wise (Combine All Sections) — Default</option>
                  <option value="section" ${activeFmt.rankConfig?.scope === 'section' ? 'selected' : ''}>Section-wise (Per Section Only)</option>
                </select>
              </div>
              <div class="field">
                <label for="fmt-pdf-order">Multi-page PDF Ordering</label>
                <select id="fmt-pdf-order">
                  <option value="roll" ${(activeFmt.pdfOrdering || 'roll') === 'roll' ? 'selected' : ''}>Roll Number Wise — Default</option>
                  <option value="rank" ${activeFmt.pdfOrdering === 'rank' ? 'selected' : ''}>Generated Rank Wise (1, 2, 3...)</option>
                </select>
              </div>
            </div>

            <label class="checkbox-row" style="margin-bottom:10px;">
              <input type="checkbox" id="fmt-use-weightage" ${activeFmt.rankConfig?.useTermWeightage ? 'checked' : ''} />
              <span>Use custom Term Weightage for Consolidated Rank (Term 1 Weighted + Term 2 Weighted)</span>
            </label>

            <div class="form-grid-2" style="margin-bottom:16px;">
              ${sortByOrder(exams.filter((e) => e.isActive !== false))
                .map((ex) => {
                  const w = activeFmt.rankConfig?.termWeightages?.[ex.id] ?? ex.weightage ?? 50;
                  return `
                <div class="field">
                  <label for="fmt-w-${ex.id}">${escapeHtml(ex.name)} Weightage (%)</label>
                  <input type="number" class="fmt-term-weight" id="fmt-w-${ex.id}" data-exam-id="${ex.id}" min="0" max="100" step="1" value="${w}" />
                </div>`;
                })
                .join('')}
            </div>

            ${
              (activeFmt.classIds || []).length > 0
                ? `
              <div class="notice notice-info" style="display:block;">
                <strong>Linked Class Academic Structures (configured in Academic Setup):</strong>
                <div style="margin-top:6px;display:flex;flex-direction:column;gap:4px;">
                  ${(activeFmt.classIds || [])
                    .map((cid) => {
                      const c = sortedClasses.find((x) => x.id === cid);
                      if (!c) return '';
                      const s = summarizeClassStructure(cid);
                      return `<div style="font-size:12.5px;"><strong>${escapeHtml(c.name)}:</strong> Subjects: ${escapeHtml(s.subjects)} · Components: ${escapeHtml(s.components)}</div>`;
                    })
                    .join('')}
                </div>
              </div>`
                : ''
            }

            <div style="display:flex;justify-content:flex-end;gap:10px;">
              <button type="submit" class="btn btn-primary">Save Format Configuration</button>
            </div>
          </form>
        `
            : ''
        }
      </section>
    </div>
  `;

  container.querySelectorAll('[data-select-fmt]').forEach((btn) => {
    btn.addEventListener('click', () => {
      container.dataset.selectedFmtId = btn.dataset.selectFmt;
      renderFormatsTab(container);
    });
  });

  container.querySelector('#format-editor-form')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const code = container.querySelector('#fmt-code').value.trim();
    const name = container.querySelector('#fmt-name').value.trim();
    const parentFormatId = container.querySelector('#fmt-parent').value || null;
    const examTitle = container.querySelector('#fmt-exam-title').value.trim();
    const description = container.querySelector('#fmt-desc').value.trim();
    const showTermBreakdown = container.querySelector('#fmt-show-terms').checked;
    const rankScope = container.querySelector('#fmt-rank-scope')?.value || 'class';
    const pdfOrdering = container.querySelector('#fmt-pdf-order')?.value || 'roll';
    const useTermWeightage = container.querySelector('#fmt-use-weightage')?.checked || false;
    const termWeightages = {};
    container.querySelectorAll('.fmt-term-weight').forEach((inp) => {
      termWeightages[inp.dataset.examId] = Math.max(0, Number(inp.value) || 0);
    });
    const selectedClassIds = Array.from(container.querySelectorAll('.fmt-class-chk:checked')).map((c) => c.value);

    const sections = {};
    container.querySelectorAll('.fmt-sec-chk').forEach((chk) => {
      sections[chk.dataset.secKey] = chk.checked;
    });

    // Save this format and remove selected classes from other formats so each class has one active format
    for (const fmt of sortedFormats) {
      if (fmt.id === activeFmt.id) {
        await put('reportFormats', {
          ...fmt,
          code,
          name,
          parentFormatId,
          examTitle,
          description,
          showTermBreakdown,
          pdfOrdering,
          rankConfig: {
            scope: rankScope,
            useTermWeightage,
            termWeightages,
          },
          classIds: selectedClassIds,
          sections,
        });
      } else {
        const filtered = (fmt.classIds || []).filter((cid) => !selectedClassIds.includes(cid));
        if (filtered.length !== (fmt.classIds || []).length) {
          await put('reportFormats', { ...fmt, classIds: filtered });
        }
      }
    }
    // Keep classes store synced
    for (const cls of sortedClasses) {
      if (selectedClassIds.includes(cls.id) && cls.formatId !== activeFmt.id) {
        await put('classes', { ...cls, formatId: activeFmt.id });
      }
    }
    showToast(`Saved "${name}".`, 'success');
    renderFormatsTab(container);
  });

  container.querySelector('#add-format-btn')?.addEventListener('click', () => {
    showModal({
      title: 'Create New Report Card Format',
      size: 'sm',
      bodyHtml: `
        <form id="new-fmt-form" class="form-grid-2">
          <div class="field">
            <label for="nf-code">Format Code *</label>
            <input type="text" id="nf-code" required placeholder="e.g., Format 5" />
          </div>
          <div class="field">
            <label for="nf-parent">Inherit From</label>
            <select id="nf-parent">
              ${sortedFormats.map((f) => `<option value="${f.id}">${escapeHtml(f.code)}</option>`).join('')}
            </select>
          </div>
          <div class="field" style="grid-column:span 2;">
            <label for="nf-name">Format Name *</label>
            <input type="text" id="nf-name" required placeholder="e.g., Format 5 — STD-V" />
          </div>
        </form>
      `,
      footerHtml: `
        <button type="button" class="btn btn-secondary" id="nf-cancel">Cancel</button>
        <button type="submit" form="new-fmt-form" class="btn btn-primary">Create Format</button>
      `,
      onMount: (dialog) => {
        dialog.querySelector('#nf-cancel')?.addEventListener('click', closeModal);
        dialog.querySelector('#new-fmt-form')?.addEventListener('submit', async (e) => {
          e.preventDefault();
          const code = dialog.querySelector('#nf-code').value.trim();
          const name = dialog.querySelector('#nf-name').value.trim();
          const parentId = dialog.querySelector('#nf-parent').value || 'fmt_0_common';
          const parent = formatMap.get(parentId) || sortedFormats[0];
          const newId = uid('fmt');
          await put('reportFormats', {
            id: newId,
            code,
            name,
            parentFormatId: parentId,
            description: `Custom format inheriting from ${parent?.code || 'Format 0'}.`,
            classIds: [],
            examTitle: parent?.examTitle || 'ANNUAL EXAMINATION (100 MARKS)',
            orientation: 'portrait',
            showTermBreakdown: true,
            order: sortedFormats.length,
            sections: { ...(parent?.sections || {}) },
          });
          container.dataset.selectedFmtId = newId;
          closeModal();
          showToast(`Created "${name}".`, 'success');
          renderFormatsTab(container);
        });
      },
    });
  });

  container.querySelector('#delete-format-btn')?.addEventListener('click', async () => {
    if (!activeFmt || activeFmt.id === 'fmt_0_common') return;
    const ok = await confirmDialog({
      title: 'Delete Report Format',
      message: `Delete "${activeFmt.name}"? Assigned classes will fall back to Format 0 — COMMON.`,
      confirmLabel: 'Delete',
      danger: true,
    });
    if (!ok) return;
    await deleteByKey('reportFormats', activeFmt.id);
    container.dataset.selectedFmtId = 'fmt_0_common';
    showToast('Report format deleted.', 'success');
    renderFormatsTab(container);
  });
}

async function renderReportFieldsTab(container) {
  const fields = await getAll('reportFields');
  const coSchol = sortByOrder(fields.filter((f) => f.group === 'coScholastic'));
  const disc = sortByOrder(fields.filter((f) => f.group === 'discipline'));

  const renderGroupTable = (groupKey, title, items) => `
    <section class="panel">
      <div class="panel-header">
        <h3 class="panel-title">${title} (${items.length})</h3>
        <button type="button" class="btn btn-primary btn-xs" data-add-rf="${groupKey}">Add Field</button>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Order</th>
              <th>Area Name</th>
              <th>Grade Scale</th>
              <th>Status</th>
              <th class="num">Actions</th>
            </tr>
          </thead>
          <tbody>
            ${items
              .map(
                (item) => `
              <tr>
                <td class="text-mono">${item.order}</td>
                <td><strong>${escapeHtml(item.name)}</strong></td>
                <td class="text-mono">${escapeHtml((item.scale || ['A', 'B', 'C']).join(', '))}</td>
                <td>
                  <span class="status-text ${item.active !== false ? 'status-ok' : 'status-neutral'}">
                    ${item.active !== false ? 'Active' : 'Hidden'}
                  </span>
                </td>
                <td class="num">
                  <div class="action-group">
                    <button type="button" class="btn btn-secondary btn-xs" data-edit-rf="${item.id}">Edit</button>
                    <button type="button" class="btn btn-ghost btn-xs" data-del-rf="${item.id}">Remove</button>
                  </div>
                </td>
              </tr>`
              )
              .join('')}
          </tbody>
        </table>
      </div>
    </section>
  `;

  container.innerHTML = `
    <div class="grid-2">
      ${renderGroupTable('coScholastic', 'Co-Scholastic Areas', coSchol)}
      ${renderGroupTable('discipline', 'Discipline Areas', disc)}
    </div>
  `;

  const openFieldModal = (existing, groupKey) => {
    showModal({
      title: existing ? 'Edit Evaluation Area' : 'Add Evaluation Area',
      size: 'sm',
      bodyHtml: `
        <form id="rf-form" class="form-grid-2">
          <div class="field" style="grid-column:span 2;">
            <label for="rf-name">Area Name *</label>
            <input type="text" id="rf-name" required value="${escapeHtml(existing?.name || '')}" placeholder="e.g., Art Education" />
          </div>
          <div class="field">
            <label for="rf-scale">Grade Options (comma separated)</label>
            <input type="text" id="rf-scale" value="${escapeHtml((existing?.scale || ['A', 'B', 'C']).join(', '))}" />
          </div>
          <div class="field">
            <label for="rf-order">Display Order</label>
            <input type="number" id="rf-order" min="1" value="${existing?.order ?? 1}" />
          </div>
          <div class="field" style="grid-column:span 2;">
            <label class="checkbox-row">
              <input type="checkbox" id="rf-active" ${existing ? (existing.active !== false ? 'checked' : '') : 'checked'} />
              <span>Active on report cards &amp; Excel templates</span>
            </label>
          </div>
        </form>
      `,
      footerHtml: `
        <button type="button" class="btn btn-secondary" id="rf-cancel">Cancel</button>
        <button type="submit" form="rf-form" class="btn btn-primary">Save Field</button>
      `,
      onMount: (dialog) => {
        dialog.querySelector('#rf-cancel')?.addEventListener('click', closeModal);
        dialog.querySelector('#rf-form')?.addEventListener('submit', async (e) => {
          e.preventDefault();
          const name = dialog.querySelector('#rf-name').value.trim();
          const scale = dialog
            .querySelector('#rf-scale')
            .value.split(',')
            .map((s) => s.trim().toUpperCase())
            .filter(Boolean);
          const order = Math.max(1, Number(dialog.querySelector('#rf-order').value) || 1);
          const active = dialog.querySelector('#rf-active').checked;
          if (!name || scale.length === 0) {
            showToast('Provide a valid name and at least one grade option.', 'error');
            return;
          }
          await put('reportFields', {
            id: existing ? existing.id : uid('rf'),
            group: existing ? existing.group : groupKey,
            name,
            scale,
            order,
            active,
          });
          closeModal();
          showToast(`Saved "${name}".`, 'success');
          renderReportFieldsTab(container);
        });
      },
    });
  };

  container.querySelectorAll('[data-add-rf]').forEach((btn) => {
    btn.addEventListener('click', () => openFieldModal(null, btn.dataset.addRf));
  });
  container.querySelectorAll('[data-edit-rf]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const f = fields.find((x) => x.id === btn.dataset.editRf);
      if (f) openFieldModal(f, f.group);
    });
  });
  container.querySelectorAll('[data-del-rf]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const f = fields.find((x) => x.id === btn.dataset.delRf);
      if (!f) return;
      const ok = await confirmDialog({
        title: 'Remove Area',
        message: `Remove "${f.name}" from report card evaluation fields?`,
        confirmLabel: 'Remove',
        danger: true,
      });
      if (!ok) return;
      await deleteByKey('reportFields', f.id);
      renderReportFieldsTab(container);
    });
  });
}
