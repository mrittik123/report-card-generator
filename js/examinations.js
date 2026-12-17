// Multi-Term Examination Management module
import { deleteByKey, getAll, getByKey, put } from './database.js';
import { closeModal, confirmDialog, escapeHtml, showModal, showToast, sortByOrder, uid } from './utilities.js';

const MAX_EXAMS_PER_YEAR = 2;

export async function getExaminationsForClass(classId) {
  const exams = await getAll('examinations');
  return sortByOrder(
    exams.filter((ex) => ex.isActive !== false && Array.isArray(ex.classIds) && ex.classIds.includes(classId))
  );
}

export async function renderExaminationsTab(container, refreshCallback) {
  const [examinations, classes, settings] = await Promise.all([
    getAll('examinations'),
    getAll('classes'),
    getByKey('schoolSettings', 'default'),
  ]);
  const sortedExams = sortByOrder(examinations);
  const sortedClasses = sortByOrder(classes);
  const classNameMap = new Map(sortedClasses.map((c) => [c.id, c.name]));
  const calcMode = settings?.calculationMode || 'sum';

  container.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Examination Terms &amp; Calculation Rules (${sortedExams.length} / ${MAX_EXAMS_PER_YEAR} Terms)</h3>
          <div class="meta-row" style="margin-top:4px;">
            <span>Default 2-term academic year structure (Term 1 &amp; Term 2). Maximum ${MAX_EXAMS_PER_YEAR} terms can be configured per academic year.</span>
          </div>
        </div>
        <button type="button" class="btn btn-primary btn-sm" id="add-exam-btn" ${sortedExams.length >= MAX_EXAMS_PER_YEAR ? 'disabled title="Maximum 2 examination terms allowed per academic year"' : ''}>Add Examination Term</button>
      </div>

      <div class="toolbar">
        <div class="field" style="min-width:260px;">
          <label for="calc-mode-select">Final Subject Result Calculation Mode</label>
          <select id="calc-mode-select">
            <option value="sum" ${calcMode === 'sum' ? 'selected' : ''}>Sum of Applicable Term Marks</option>
            <option value="weighted" ${calcMode === 'weighted' ? 'selected' : ''}>Weighted Percentage Across Terms</option>
          </select>
        </div>
        <div class="field">
          <label class="checkbox-row" style="margin-top:18px;">
            <input type="checkbox" id="exclude-exempted-chk" ${settings?.excludeExemptedFromMax !== false ? 'checked' : ''} />
            <span>Exclude Exempted (EX) components from max-marks denominator</span>
          </label>
        </div>
        <div class="toolbar-spacer"></div>
        <button type="button" class="btn btn-secondary btn-sm" id="save-calc-rules-btn">Save Calculation Rules</button>
      </div>

      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Order</th>
              <th>Term Name</th>
              <th>Report Title</th>
              <th class="num">Weightage (%)</th>
              <th>Assigned Classes</th>
              <th>Status</th>
              <th class="num">Actions</th>
            </tr>
          </thead>
          <tbody>
            ${sortedExams
              .map((ex, index) => {
                const assignedNames = (ex.classIds || [])
                  .map((cid) => classNameMap.get(cid))
                  .filter(Boolean)
                  .join(', ');
                return `
                  <tr>
                    <td class="text-mono">${ex.order}</td>
                    <td><strong>${escapeHtml(ex.name)}</strong></td>
                    <td>${escapeHtml(ex.reportTitle || ex.name)}</td>
                    <td class="num text-mono">${ex.weightage ?? 100}%</td>
                    <td>${assignedNames ? escapeHtml(assignedNames) : '<span class="text-muted">None assigned</span>'}</td>
                    <td>
                      <span class="status-text ${ex.isActive !== false ? 'status-ok' : 'status-neutral'}">
                        ${ex.isActive !== false ? 'Active' : 'Inactive'}
                      </span>
                    </td>
                    <td class="num">
                      <div class="action-group">
                        <button type="button" class="btn btn-secondary btn-xs" data-move-exam="${ex.id}" data-dir="-1" ${index === 0 ? 'disabled' : ''}>Up</button>
                        <button type="button" class="btn btn-secondary btn-xs" data-move-exam="${ex.id}" data-dir="1" ${index === sortedExams.length - 1 ? 'disabled' : ''}>Down</button>
                        <button type="button" class="btn btn-secondary btn-xs" data-edit-exam="${ex.id}">Edit</button>
                        <button type="button" class="btn btn-ghost btn-xs" data-delete-exam="${ex.id}">Delete</button>
                      </div>
                    </td>
                  </tr>`;
              })
              .join('')}
          </tbody>
        </table>
      </div>
    </section>
  `;

  container.querySelector('#save-calc-rules-btn')?.addEventListener('click', async () => {
    const updated = {
      ...(settings || { id: 'default' }),
      calculationMode: container.querySelector('#calc-mode-select').value,
      excludeExemptedFromMax: container.querySelector('#exclude-exempted-chk').checked,
    };
    await put('schoolSettings', updated);
    showToast('Result calculation rules updated.', 'success');
    if (refreshCallback) refreshCallback();
  });

  container.querySelector('#add-exam-btn')?.addEventListener('click', () => {
    if (sortedExams.length >= MAX_EXAMS_PER_YEAR) {
      showToast(`Maximum ${MAX_EXAMS_PER_YEAR} examination terms are allowed per academic year.`, 'warning');
      return;
    }
    openExamModal(null, sortedClasses, sortedExams.length + 1, () => renderExaminationsTab(container, refreshCallback));
  });

  container.querySelectorAll('[data-edit-exam]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const ex = sortedExams.find((e) => e.id === btn.dataset.editExam);
      if (ex) openExamModal(ex, sortedClasses, ex.order, () => renderExaminationsTab(container, refreshCallback));
    });
  });

  container.querySelectorAll('[data-move-exam]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const idx = sortedExams.findIndex((e) => e.id === btn.dataset.moveExam);
      const dir = Number(btn.dataset.dir);
      const targetIdx = idx + dir;
      if (idx < 0 || targetIdx < 0 || targetIdx >= sortedExams.length) return;
      const a = sortedExams[idx];
      const b = sortedExams[targetIdx];
      await put('examinations', { ...a, order: b.order });
      await put('examinations', { ...b, order: a.order });
      renderExaminationsTab(container, refreshCallback);
    });
  });

  container.querySelectorAll('[data-delete-exam]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const ex = sortedExams.find((e) => e.id === btn.dataset.deleteExam);
      if (!ex) return;
      const ok = await confirmDialog({
        title: 'Delete Examination Term',
        message: `Delete "${ex.name}"? Marks stored for this term will remain in the database unless removed separately.`,
        confirmLabel: 'Delete',
        danger: true,
      });
      if (!ok) return;
      await deleteByKey('examinations', ex.id);
      showToast(`Examination "${ex.name}" deleted.`, 'success');
      renderExaminationsTab(container, refreshCallback);
    });
  });
}

function openExamModal(existing, classes, defaultOrder, onSaved) {
  const assignedSet = new Set(existing?.classIds || classes.map((c) => c.id));
  showModal({
    title: existing ? 'Edit Examination Term' : 'Add Examination Term',
    size: 'md',
    bodyHtml: `
      <form id="exam-form" class="form-grid-2">
        <div class="field">
          <label for="ex-name">Term / Examination Name *</label>
          <input type="text" id="ex-name" required value="${escapeHtml(existing?.name || '')}" placeholder="e.g., Term 1 or Annual Examination" />
        </div>
        <div class="field">
          <label for="ex-short">Short Label *</label>
          <input type="text" id="ex-short" required value="${escapeHtml(existing?.shortName || '')}" placeholder="e.g., Term 1" />
        </div>
        <div class="field" style="grid-column:span 2;">
          <label for="ex-title">Report Card Heading Title</label>
          <input type="text" id="ex-title" value="${escapeHtml(existing?.reportTitle || '')}" placeholder="e.g., ANNUAL EXAMINATION (100 MARKS)" />
        </div>
        <div class="field">
          <label for="ex-weight">Weightage (%) for Weighted Mode</label>
          <input type="number" id="ex-weight" min="0" max="100" step="1" value="${existing?.weightage ?? 50}" />
        </div>
        <div class="field">
          <label for="ex-order">Display Order</label>
          <input type="number" id="ex-order" min="1" value="${existing?.order ?? defaultOrder}" />
        </div>
        <div class="field" style="grid-column:span 2;">
          <label class="checkbox-row">
            <input type="checkbox" id="ex-active" ${existing ? (existing.isActive !== false ? 'checked' : '') : 'checked'} />
            <span>Active term (included in Marks Entry, Consolidated Sheet &amp; Report Cards)</span>
          </label>
        </div>
        <div class="field" style="grid-column:span 2;">
          <label>Assign to Classes</label>
          <div style="display:flex;flex-wrap:wrap;gap:12px 18px;padding:8px 0;">
            ${classes
              .map(
                (c) => `
              <label class="checkbox-row">
                <input type="checkbox" class="ex-class-chk" value="${c.id}" ${assignedSet.has(c.id) ? 'checked' : ''} />
                <span>${escapeHtml(c.name)}</span>
              </label>`
              )
              .join('')}
          </div>
        </div>
      </form>
    `,
    footerHtml: `
      <button type="button" class="btn btn-secondary" id="ex-cancel">Cancel</button>
      <button type="submit" form="exam-form" class="btn btn-primary">Save Term</button>
    `,
    onMount: (dialog) => {
      dialog.querySelector('#ex-cancel')?.addEventListener('click', closeModal);
      dialog.querySelector('#exam-form')?.addEventListener('submit', async (e) => {
        e.preventDefault();
        const name = dialog.querySelector('#ex-name').value.trim();
        const shortName = dialog.querySelector('#ex-short').value.trim() || name;
        const reportTitle = dialog.querySelector('#ex-title').value.trim() || name.toUpperCase();
        const weightage = Math.max(0, Number(dialog.querySelector('#ex-weight').value) || 0);
        const order = Math.max(1, Number(dialog.querySelector('#ex-order').value) || 1);
        const isActive = dialog.querySelector('#ex-active').checked;
        const classIds = Array.from(dialog.querySelectorAll('.ex-class-chk:checked')).map((c) => c.value);

        if (!name) {
          showToast('Examination term name is required.', 'error');
          return;
        }
        if (!existing) {
          const currentExams = await getAll('examinations');
          if (currentExams.length >= MAX_EXAMS_PER_YEAR) {
            showToast(`Only ${MAX_EXAMS_PER_YEAR} examination terms can be configured per academic year.`, 'error');
            return;
          }
        }
        await put('examinations', {
          id: existing ? existing.id : uid('exam'),
          name,
          shortName,
          reportTitle,
          weightage,
          order,
          isActive,
          classIds,
        });
        closeModal();
        showToast(`Examination term "${name}" saved.`, 'success');
        onSaved();
      });
    },
  });
}
