// Subjects master & class-wise subject configuration module
import { deleteByKey, getAll, put, putMany } from './database.js';
import { confirmDialog, escapeHtml, showModal, closeModal, showToast, sortByOrder, uid } from './utilities.js';

export async function getSubjectsForClass(classId) {
  const [subjects, classSubjects] = await Promise.all([getAll('subjects'), getAll('classSubjects')]);
  const subjectMap = new Map(subjects.map((s) => [s.id, s]));
  return sortByOrder(classSubjects.filter((cs) => cs.classId === classId && cs.active !== false))
    .map((cs) => {
      const sub = subjectMap.get(cs.subjectId);
      return sub ? { ...sub, classSubjectId: cs.id, order: cs.order } : null;
    })
    .filter(Boolean);
}

export async function renderSubjectsTab(container, refreshCallback) {
  const [subjects, classes, classSubjects] = await Promise.all([
    getAll('subjects'),
    getAll('classes'),
    getAll('classSubjects'),
  ]);
  const sortedSubjects = sortByOrder(subjects);
  const sortedClasses = sortByOrder(classes);
  const selectedClassId = container.dataset.selectedClassId || sortedClasses[0]?.id || '';

  const assignedMap = new Map();
  classSubjects
    .filter((cs) => cs.classId === selectedClassId && cs.active !== false)
    .forEach((cs) => assignedMap.set(cs.subjectId, cs));

  container.innerHTML = `
    <div class="grid-2">
      <section class="panel">
        <div class="panel-header">
          <h3 class="panel-title">Subject Master List (${sortedSubjects.length})</h3>
          <button type="button" class="btn btn-primary btn-sm" id="add-subject-btn">Add Subject</button>
        </div>
        <div class="table-wrap">
          <table class="data-table">
            <thead>
              <tr>
                <th>Order</th>
                <th>Subject Name</th>
                <th>Code</th>
                <th class="num">Actions</th>
              </tr>
            </thead>
            <tbody>
              ${sortedSubjects
                .map(
                  (sub) => `
                <tr>
                  <td class="text-mono">${sub.order}</td>
                  <td><strong>${escapeHtml(sub.name)}</strong></td>
                  <td class="text-mono">${escapeHtml(sub.code || '—')}</td>
                  <td class="num">
                    <div class="action-group">
                      <button type="button" class="btn btn-secondary btn-xs" data-edit-subject="${sub.id}">Edit</button>
                      <button type="button" class="btn btn-ghost btn-xs" data-delete-subject="${sub.id}">Remove</button>
                    </div>
                  </td>
                </tr>`
                )
                .join('')}
            </tbody>
          </table>
        </div>
      </section>

      <section class="panel">
        <div class="panel-header">
          <h3 class="panel-title">Class-Wise Subject Assignment</h3>
          <select id="class-subject-selector" class="select-compact" aria-label="Select class for subjects">
            ${sortedClasses
              .map(
                (c) =>
                  `<option value="${c.id}" ${c.id === selectedClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`
              )
              .join('')}
          </select>
        </div>
        <p class="text-muted" style="margin:0 0 12px;font-size:12.5px;">
          Select the subjects taught in this class and set their display order on consolidated sheets and report cards.
        </p>
        <div class="table-wrap">
          <table class="data-table">
            <thead>
              <tr>
                <th style="width:44px;">Use</th>
                <th>Subject</th>
                <th style="width:92px;">Display Order</th>
              </tr>
            </thead>
            <tbody>
              ${sortedSubjects
                .map((sub, idx) => {
                  const cs = assignedMap.get(sub.id);
                  const checked = !!cs;
                  const orderVal = cs ? cs.order : idx + 1;
                  return `
                    <tr>
                      <td class="center">
                        <input type="checkbox" class="cs-check" data-subject-id="${sub.id}" ${checked ? 'checked' : ''} />
                      </td>
                      <td>${escapeHtml(sub.name)}</td>
                      <td>
                        <input type="number" min="1" max="99" class="cs-order" data-subject-id="${sub.id}" value="${orderVal}" style="width:72px;padding:4px 8px;" />
                      </td>
                    </tr>`;
                })
                .join('')}
            </tbody>
          </table>
        </div>
        <div style="margin-top:14px;display:flex;justify-content:flex-end;">
          <button type="button" class="btn btn-primary btn-sm" id="save-class-subjects-btn">Save Class Subjects</button>
        </div>
      </section>
    </div>
  `;

  container.querySelector('#class-subject-selector')?.addEventListener('change', (e) => {
    container.dataset.selectedClassId = e.target.value;
    renderSubjectsTab(container, refreshCallback);
  });

  container.querySelector('#add-subject-btn')?.addEventListener('click', () => {
    openSubjectModal(null, sortedSubjects.length + 1, () => renderSubjectsTab(container, refreshCallback));
  });

  container.querySelectorAll('[data-edit-subject]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const sub = sortedSubjects.find((s) => s.id === btn.dataset.editSubject);
      if (sub) openSubjectModal(sub, sub.order, () => renderSubjectsTab(container, refreshCallback));
    });
  });

  container.querySelectorAll('[data-delete-subject]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const sub = sortedSubjects.find((s) => s.id === btn.dataset.deleteSubject);
      if (!sub) return;
      const ok = await confirmDialog({
        title: 'Remove Subject',
        message: `Remove "${sub.name}" from the subject master list? Existing historical marks will remain preserved in the database.`,
        confirmLabel: 'Remove',
        danger: true,
      });
      if (!ok) return;
      await deleteByKey('subjects', sub.id);
      const relatedCs = classSubjects.filter((cs) => cs.subjectId === sub.id);
      for (const cs of relatedCs) {
        await deleteByKey('classSubjects', cs.id);
      }
      showToast(`Subject "${sub.name}" removed.`, 'success');
      renderSubjectsTab(container, refreshCallback);
    });
  });

  container.querySelector('#save-class-subjects-btn')?.addEventListener('click', async () => {
    if (!selectedClassId) return;
    const checks = Array.from(container.querySelectorAll('.cs-check'));
    const toPut = [];
    const existingForClass = classSubjects.filter((cs) => cs.classId === selectedClassId);
    const existingMap = new Map(existingForClass.map((cs) => [cs.subjectId, cs]));

    const checkedIds = new Set();
    for (const chk of checks) {
      const subjectId = chk.dataset.subjectId;
      const orderInput = container.querySelector(`.cs-order[data-subject-id="${subjectId}"]`);
      const orderVal = Math.max(1, Number(orderInput?.value) || 1);
      if (chk.checked) {
        checkedIds.add(subjectId);
        toPut.push({
          id: `${selectedClassId}__${subjectId}`,
          classId: selectedClassId,
          subjectId,
          order: orderVal,
          active: true,
        });
      }
    }

    // Mark unchecked ones inactive or delete mapping
    for (const [subId, oldRec] of existingMap.entries()) {
      if (!checkedIds.has(subId)) {
        await deleteByKey('classSubjects', oldRec.id);
      }
    }
    if (toPut.length > 0) {
      await putMany('classSubjects', toPut);
      // Ensure default subjectComponents exist for newly assigned subjects
      await ensureSubjectComponentsForClass(selectedClassId, Array.from(checkedIds));
    }
    showToast('Class subject configuration saved.', 'success');
    if (refreshCallback) refreshCallback();
    renderSubjectsTab(container, refreshCallback);
  });
}

async function ensureSubjectComponentsForClass(classId, subjectIds) {
  const [examinations, components, existingSC] = await Promise.all([
    getAll('examinations'),
    getAll('components'),
    getAll('subjectComponents'),
  ]);
  const existingForClass = existingSC.filter((sc) => sc.classId === classId);
  const toAdd = [];

  for (const exam of examinations) {
    for (const subId of subjectIds) {
      const hasAny = existingForClass.some((sc) => sc.examId === exam.id && sc.subjectId === subId);
      if (hasAny) continue;
      // Copy component structure from another subject in the same class+exam if available
      const sibling = existingForClass.filter((sc) => sc.examId === exam.id && sc.active !== false);
      if (sibling.length > 0) {
        const firstSubId = sibling[0].subjectId;
        const templateComps = sibling.filter((sc) => sc.subjectId === firstSubId);
        for (const t of templateComps) {
          toAdd.push({
            id: `${classId}__${exam.id}__${subId}__${t.componentId}`,
            classId,
            examId: exam.id,
            subjectId: subId,
            componentId: t.componentId,
            maxMarks: t.maxMarks,
            order: t.order,
            active: true,
          });
        }
      } else {
        // Fallback to standard components (excluding SEA unless Nursery)
        const isNursery = classId === 'cls_nursery';
        const defaults = sortByOrder(components).filter((c) => isNursery || c.id !== 'comp_sea');
        defaults.forEach((c, idx) => {
          const maxM =
            isNursery && c.id === 'comp_notebook'
              ? 10
              : isNursery && c.id === 'comp_project'
              ? 10
              : isNursery && c.id === 'comp_halfyearly'
              ? 60
              : c.defaultMaxMarks;
          toAdd.push({
            id: `${classId}__${exam.id}__${subId}__${c.id}`,
            classId,
            examId: exam.id,
            subjectId: subId,
            componentId: c.id,
            maxMarks: maxM,
            order: idx + 1,
            active: true,
          });
        });
      }
    }
  }
  if (toAdd.length > 0) {
    await putMany('subjectComponents', toAdd);
  }
}

function openSubjectModal(existing, defaultOrder, onSaved) {
  showModal({
    title: existing ? 'Edit Subject' : 'Add Subject',
    size: 'sm',
    bodyHtml: `
      <form id="subject-form" class="form-grid-2">
        <div class="field" style="grid-column:span 2;">
          <label for="sub-name">Subject Name *</label>
          <input type="text" id="sub-name" required value="${escapeHtml(existing?.name || '')}" placeholder="e.g., COMPUTER SCIENCE" />
        </div>
        <div class="field">
          <label for="sub-code">Short Code *</label>
          <input type="text" id="sub-code" required value="${escapeHtml(existing?.code || '')}" placeholder="e.g., CMP" />
        </div>
        <div class="field">
          <label for="sub-order">Display Order</label>
          <input type="number" id="sub-order" min="1" value="${existing?.order || defaultOrder}" />
        </div>
      </form>
    `,
    footerHtml: `
      <button type="button" class="btn btn-secondary" id="sub-cancel">Cancel</button>
      <button type="submit" form="subject-form" class="btn btn-primary">Save Subject</button>
    `,
    onMount: (dialog) => {
      dialog.querySelector('#sub-cancel')?.addEventListener('click', closeModal);
      dialog.querySelector('#subject-form')?.addEventListener('submit', async (e) => {
        e.preventDefault();
        const name = dialog.querySelector('#sub-name').value.trim();
        const code = dialog.querySelector('#sub-code').value.trim().toUpperCase();
        const order = Math.max(1, Number(dialog.querySelector('#sub-order').value) || 1);
        if (!name || !code) {
          showToast('Subject name and code are required.', 'error');
          return;
        }
        await put('subjects', {
          id: existing ? existing.id : uid('sub'),
          name,
          code,
          order,
        });
        closeModal();
        showToast(`Subject "${name}" saved.`, 'success');
        onSaved();
      });
    },
  });
}
