// Examination Components & Independent Class/Term/Subject Max Marks Configuration
import { deleteByKey, getAll, put, putMany } from './database.js';
import { getSubjectsForClass } from './subjects.js';
import { closeModal, confirmDialog, escapeHtml, showModal, showToast, sortByOrder, uid } from './utilities.js';

export async function getSubjectComponents(classId, examId, subjectId) {
  const [components, subjectComponents] = await Promise.all([
    getAll('components'),
    getAll('subjectComponents'),
  ]);
  const compMap = new Map(components.map((c) => [c.id, c]));
  const rows = subjectComponents.filter(
    (sc) => sc.classId === classId && sc.examId === examId && sc.subjectId === subjectId && sc.active !== false
  );
  return sortByOrder(rows)
    .map((sc) => {
      const comp = compMap.get(sc.componentId);
      if (!comp) return null;
      return {
        ...sc,
        componentName: comp.name,
        shortName: comp.shortName || comp.name,
      };
    })
    .filter(Boolean);
}

/**
 * Returns the distinct ordered list of components active across all subjects for a class + exam.
 */
export async function getClassExamComponents(classId, examId) {
  const [components, subjectComponents] = await Promise.all([
    getAll('components'),
    getAll('subjectComponents'),
  ]);
  const compMap = new Map(components.map((c) => [c.id, c]));
  const rows = subjectComponents.filter(
    (sc) => sc.classId === classId && sc.examId === examId && sc.active !== false
  );
  const seen = new Map();
  for (const r of sortByOrder(rows)) {
    if (!seen.has(r.componentId)) {
      const comp = compMap.get(r.componentId);
      if (comp) {
        seen.set(r.componentId, {
          componentId: r.componentId,
          name: comp.name,
          shortName: comp.shortName || comp.name,
          order: r.order,
          sampleMaxMarks: r.maxMarks,
        });
      }
    }
  }
  return sortByOrder(Array.from(seen.values()));
}

export async function renderComponentsTab(container) {
  const [components, classes, examinations, allSC] = await Promise.all([
    getAll('components'),
    getAll('classes'),
    getAll('examinations'),
    getAll('subjectComponents'),
  ]);
  const sortedComps = sortByOrder(components);
  const sortedClasses = sortByOrder(classes);
  const sortedExams = sortByOrder(examinations);

  const selectedClassId = container.dataset.compClassId || sortedClasses[0]?.id || '';
  const selectedExamId = container.dataset.compExamId || sortedExams[0]?.id || '';
  const classSubjects = selectedClassId ? await getSubjectsForClass(selectedClassId) : [];

  const scLookup = new Map();
  allSC
    .filter((sc) => sc.classId === selectedClassId && sc.examId === selectedExamId)
    .forEach((sc) => scLookup.set(`${sc.subjectId}__${sc.componentId}`, sc));

  container.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Master Examination Components (${sortedComps.length})</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>Define reusable components such as Pre. Test, Note Book, Project, SEA, and Half Yearly.</span>
          </div>
        </div>
        <button type="button" class="btn btn-primary btn-sm" id="add-comp-btn">Add Component</button>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Order</th>
              <th>Component Name</th>
              <th>Short Label</th>
              <th class="num">Default Max Marks</th>
              <th class="num">Actions</th>
            </tr>
          </thead>
          <tbody>
            ${sortedComps
              .map(
                (c) => `
              <tr>
                <td class="text-mono">${c.order}</td>
                <td><strong>${escapeHtml(c.name)}</strong></td>
                <td>${escapeHtml(c.shortName || c.name)}</td>
                <td class="num text-mono">${c.defaultMaxMarks}</td>
                <td class="num">
                  <div class="action-group">
                    <button type="button" class="btn btn-secondary btn-xs" data-edit-comp="${c.id}">Edit</button>
                    <button type="button" class="btn btn-ghost btn-xs" data-del-comp="${c.id}">Remove</button>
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
        <div>
          <h3 class="panel-title">Class, Term &amp; Subject-Wise Component Matrix</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>Configure active components and maximum marks independently for each class, term, and subject.</span>
          </div>
        </div>
      </div>

      <div class="toolbar">
        <div class="field">
          <label for="sc-class-select">Class</label>
          <select id="sc-class-select">
            ${sortedClasses
              .map(
                (c) => `<option value="${c.id}" ${c.id === selectedClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`
              )
              .join('')}
          </select>
        </div>
        <div class="field">
          <label for="sc-exam-select">Examination Term</label>
          <select id="sc-exam-select">
            ${sortedExams
              .map(
                (e) => `<option value="${e.id}" ${e.id === selectedExamId ? 'selected' : ''}>${escapeHtml(e.name)}</option>`
              )
              .join('')}
          </select>
        </div>
        <div class="toolbar-spacer"></div>
        <button type="button" class="btn btn-secondary btn-sm" id="apply-nursery-preset-btn">Apply Nursery Preset (10/10/10/10/60)</button>
        <button type="button" class="btn btn-secondary btn-sm" id="apply-standard-preset-btn">Apply Standard Preset (10/5/5/80)</button>
        <button type="button" class="btn btn-primary btn-sm" id="save-sc-matrix-btn">Save Component Matrix</button>
      </div>

      ${
        classSubjects.length === 0
          ? `<div class="empty-state"><h3>No Subjects Assigned</h3><p>Assign subjects to this class in the Subjects tab before configuring components.</p></div>`
          : `
      <div class="table-wrap">
        <table class="data-table compact bordered">
          <thead>
            <tr>
              <th>Subject</th>
              ${sortedComps
                .map(
                  (c) => `<th class="center">${escapeHtml(c.name)}<br><span class="text-muted" style="font-weight:400;">Active / Max</span></th>`
                )
                .join('')}
              <th class="num">Total Max</th>
            </tr>
          </thead>
          <tbody>
            ${classSubjects
              .map((sub) => {
                let rowTotal = 0;
                const cells = sortedComps
                  .map((comp) => {
                    const rec = scLookup.get(`${sub.id}__${comp.id}`);
                    const active = rec ? rec.active !== false : false;
                    const maxMarks = rec ? rec.maxMarks : comp.defaultMaxMarks;
                    if (active) rowTotal += Number(maxMarks) || 0;
                    return `
                      <td class="center">
                        <div style="display:inline-flex;align-items:center;gap:6px;">
                          <input type="checkbox" class="sc-active" data-sub="${sub.id}" data-comp="${comp.id}" ${active ? 'checked' : ''} />
                          <input type="number" min="0" max="500" step="0.5" class="sc-max mark-input" data-sub="${sub.id}" data-comp="${comp.id}" value="${maxMarks}" ${active ? '' : 'disabled'} />
                        </div>
                      </td>`;
                  })
                  .join('');
                return `
                  <tr>
                    <td><strong>${escapeHtml(sub.name)}</strong></td>
                    ${cells}
                    <td class="num text-mono"><strong class="sc-row-total" data-sub="${sub.id}">${rowTotal}</strong></td>
                  </tr>`;
              })
              .join('')}
          </tbody>
        </table>
      </div>
      <div class="field-hint" style="margin-top:8px;">
        Tip: You can set different max marks for any individual subject (e.g., GK out of 50) without affecting other subjects or classes.
      </div>
      `
      }
    </section>
  `;

  container.querySelector('#sc-class-select')?.addEventListener('change', (e) => {
    container.dataset.compClassId = e.target.value;
    renderComponentsTab(container);
  });
  container.querySelector('#sc-exam-select')?.addEventListener('change', (e) => {
    container.dataset.compExamId = e.target.value;
    renderComponentsTab(container);
  });

  // Live row total calculation when toggling checkbox or editing max marks
  const recalcRow = (subId) => {
    let sum = 0;
    container.querySelectorAll(`.sc-active[data-sub="${subId}"]`).forEach((chk) => {
      const compId = chk.dataset.comp;
      const inp = container.querySelector(`.sc-max[data-sub="${subId}"][data-comp="${compId}"]`);
      if (inp) inp.disabled = !chk.checked;
      if (chk.checked && inp) sum += Number(inp.value) || 0;
    });
    const out = container.querySelector(`.sc-row-total[data-sub="${subId}"]`);
    if (out) out.textContent = String(sum);
  };

  container.querySelectorAll('.sc-active').forEach((chk) => {
    chk.addEventListener('change', () => recalcRow(chk.dataset.sub));
  });
  container.querySelectorAll('.sc-max').forEach((inp) => {
    inp.addEventListener('input', () => recalcRow(inp.dataset.sub));
  });

  const applyPreset = (presetMap) => {
    classSubjects.forEach((sub) => {
      sortedComps.forEach((comp) => {
        const chk = container.querySelector(`.sc-active[data-sub="${sub.id}"][data-comp="${comp.id}"]`);
        const inp = container.querySelector(`.sc-max[data-sub="${sub.id}"][data-comp="${comp.id}"]`);
        if (!chk || !inp) return;
        if (Object.prototype.hasOwnProperty.call(presetMap, comp.id)) {
          chk.checked = true;
          inp.disabled = false;
          inp.value = presetMap[comp.id];
        } else {
          chk.checked = false;
          inp.disabled = true;
        }
      });
      recalcRow(sub.id);
    });
    showToast('Preset applied to matrix. Click "Save Component Matrix" to save.', 'info');
  };

  container.querySelector('#apply-nursery-preset-btn')?.addEventListener('click', () => {
    applyPreset({
      comp_pretest: 10,
      comp_notebook: 10,
      comp_project: 10,
      comp_sea: 10,
      comp_halfyearly: 60,
    });
  });

  container.querySelector('#apply-standard-preset-btn')?.addEventListener('click', () => {
    applyPreset({
      comp_pretest: 10,
      comp_notebook: 5,
      comp_project: 5,
      comp_halfyearly: 80,
    });
  });

  container.querySelector('#save-sc-matrix-btn')?.addEventListener('click', async () => {
    if (!selectedClassId || !selectedExamId) return;
    const records = [];
    for (const sub of classSubjects) {
      for (const comp of sortedComps) {
        const chk = container.querySelector(`.sc-active[data-sub="${sub.id}"][data-comp="${comp.id}"]`);
        const inp = container.querySelector(`.sc-max[data-sub="${sub.id}"][data-comp="${comp.id}"]`);
        const active = !!chk?.checked;
        const maxMarks = Math.max(0, Number(inp?.value) || 0);
        if (active && maxMarks <= 0) {
          showToast(`Max marks for ${sub.name} — ${comp.name} must be greater than 0.`, 'error');
          return;
        }
        records.push({
          id: `${selectedClassId}__${selectedExamId}__${sub.id}__${comp.id}`,
          classId: selectedClassId,
          examId: selectedExamId,
          subjectId: sub.id,
          componentId: comp.id,
          maxMarks,
          order: comp.order,
          active,
        });
      }
    }
    await putMany('subjectComponents', records);
    showToast('Component maximum marks matrix saved.', 'success');
    renderComponentsTab(container);
  });

  container.querySelector('#add-comp-btn')?.addEventListener('click', () => {
    openComponentModal(null, sortedComps.length + 1, () => renderComponentsTab(container));
  });

  container.querySelectorAll('[data-edit-comp]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const comp = sortedComps.find((c) => c.id === btn.dataset.editComp);
      if (comp) openComponentModal(comp, comp.order, () => renderComponentsTab(container));
    });
  });

  container.querySelectorAll('[data-del-comp]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const comp = sortedComps.find((c) => c.id === btn.dataset.delComp);
      if (!comp) return;
      const ok = await confirmDialog({
        title: 'Remove Component',
        message: `Remove "${comp.name}" from master components?`,
        confirmLabel: 'Remove',
        danger: true,
      });
      if (!ok) return;
      await deleteByKey('components', comp.id);
      showToast(`Component "${comp.name}" removed.`, 'success');
      renderComponentsTab(container);
    });
  });
}

function openComponentModal(existing, defaultOrder, onSaved) {
  showModal({
    title: existing ? 'Edit Examination Component' : 'Add Examination Component',
    size: 'sm',
    bodyHtml: `
      <form id="comp-form" class="form-grid-2">
        <div class="field" style="grid-column:span 2;">
          <label for="comp-name">Component Name *</label>
          <input type="text" id="comp-name" required value="${escapeHtml(existing?.name || '')}" placeholder="e.g., Oral Assessment" />
        </div>
        <div class="field">
          <label for="comp-short">Short Label *</label>
          <input type="text" id="comp-short" required value="${escapeHtml(existing?.shortName || '')}" placeholder="e.g., Oral" />
        </div>
        <div class="field">
          <label for="comp-max">Default Max Marks *</label>
          <input type="number" id="comp-max" min="1" max="500" required value="${existing?.defaultMaxMarks ?? 10}" />
        </div>
        <div class="field">
          <label for="comp-order">Display Order</label>
          <input type="number" id="comp-order" min="1" value="${existing?.order ?? defaultOrder}" />
        </div>
      </form>
    `,
    footerHtml: `
      <button type="button" class="btn btn-secondary" id="comp-cancel">Cancel</button>
      <button type="submit" form="comp-form" class="btn btn-primary">Save Component</button>
    `,
    onMount: (dialog) => {
      dialog.querySelector('#comp-cancel')?.addEventListener('click', closeModal);
      dialog.querySelector('#comp-form')?.addEventListener('submit', async (e) => {
        e.preventDefault();
        const name = dialog.querySelector('#comp-name').value.trim();
        const shortName = dialog.querySelector('#comp-short').value.trim() || name;
        const defaultMaxMarks = Number(dialog.querySelector('#comp-max').value);
        const order = Math.max(1, Number(dialog.querySelector('#comp-order').value) || 1);
        if (!name || Number.isNaN(defaultMaxMarks) || defaultMaxMarks <= 0) {
          showToast('Enter a valid component name and positive max marks.', 'error');
          return;
        }
        await put('components', {
          id: existing ? existing.id : uid('comp'),
          name,
          shortName,
          defaultMaxMarks,
          order,
        });
        closeModal();
        showToast(`Component "${name}" saved.`, 'success');
        onSaved();
      });
    },
  });
}
