// Academic Setup Module: Sessions, Classes, Sections, Subjects, Examinations, Components
import { deleteByKey, getAll, put, setMetadata } from './database.js';
import { renderSubjectsTab } from './subjects.js';
import { renderExaminationsTab } from './examinations.js';
import { renderComponentsTab } from './components.js';
import { closeModal, confirmDialog, escapeHtml, showModal, showToast, sortByOrder, uid } from './utilities.js';

let currentTab = 'sessions';

export async function renderAcademicsModule(container, appContext) {
  container.innerHTML = `
    <div class="page-header">
      <div>
        <h1 class="page-title">Academic Setup</h1>
        <p class="page-subtitle">Configure academic sessions, classes, sections, class-wise subjects, examination terms, and component maximum marks.</p>
      </div>
    </div>

    <div class="tabs" role="tablist">
      <button type="button" class="tab-btn ${currentTab === 'sessions' ? 'active' : ''}" data-tab="sessions">Academic Sessions</button>
      <button type="button" class="tab-btn ${currentTab === 'classes' ? 'active' : ''}" data-tab="classes">Classes &amp; Sections</button>
      <button type="button" class="tab-btn ${currentTab === 'subjects' ? 'active' : ''}" data-tab="subjects">Subjects &amp; Mapping</button>
      <button type="button" class="tab-btn ${currentTab === 'exams' ? 'active' : ''}" data-tab="exams">Examination Terms</button>
      <button type="button" class="tab-btn ${currentTab === 'components' ? 'active' : ''}" data-tab="components">Components &amp; Max Marks</button>
    </div>

    <div id="academics-tab-body"></div>
  `;

  container.querySelectorAll('.tab-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      currentTab = btn.dataset.tab;
      renderAcademicsModule(container, appContext);
    });
  });

  const body = container.querySelector('#academics-tab-body');
  if (currentTab === 'sessions') {
    await renderSessionsTab(body, appContext);
  } else if (currentTab === 'classes') {
    await renderClassesTab(body, appContext);
  } else if (currentTab === 'subjects') {
    await renderSubjectsTab(body, () => appContext.refreshGlobalBar());
  } else if (currentTab === 'exams') {
    await renderExaminationsTab(body, () => appContext.refreshGlobalBar());
  } else if (currentTab === 'components') {
    await renderComponentsTab(body);
  }
}

async function renderSessionsTab(container, appContext) {
  const sessions = sortByOrder(await getAll('academicSessions'));

  container.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <h3 class="panel-title">Academic Sessions (${sessions.length})</h3>
        <button type="button" class="btn btn-primary btn-sm" id="add-session-btn">Add Academic Session</button>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Session Name</th>
              <th>Start Date</th>
              <th>End Date</th>
              <th>Status</th>
              <th class="num">Actions</th>
            </tr>
          </thead>
          <tbody>
            ${sessions
              .map(
                (s) => `
              <tr>
                <td><strong>${escapeHtml(s.name)}</strong></td>
                <td class="text-mono">${escapeHtml(s.startDate || '—')}</td>
                <td class="text-mono">${escapeHtml(s.endDate || '—')}</td>
                <td>
                  <span class="status-text ${s.id === appContext.activeSessionId ? 'status-ok' : 'status-neutral'}">
                    ${s.id === appContext.activeSessionId ? 'Current Active Session' : 'Historical / Upcoming'}
                  </span>
                </td>
                <td class="num">
                  <div class="action-group">
                    ${
                      s.id !== appContext.activeSessionId
                        ? `<button type="button" class="btn btn-secondary btn-xs" data-activate-session="${s.id}">Set Active</button>`
                        : ''
                    }
                    <button type="button" class="btn btn-secondary btn-xs" data-edit-session="${s.id}">Edit</button>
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

  container.querySelector('#add-session-btn')?.addEventListener('click', () => {
    openSessionModal(null, sessions.length + 1, async () => {
      await appContext.refreshGlobalBar();
      renderSessionsTab(container, appContext);
    });
  });

  container.querySelectorAll('[data-edit-session]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const sess = sessions.find((s) => s.id === btn.dataset.editSession);
      if (sess) {
        openSessionModal(sess, sess.order, async () => {
          await appContext.refreshGlobalBar();
          renderSessionsTab(container, appContext);
        });
      }
    });
  });

  container.querySelectorAll('[data-activate-session]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const targetId = btn.dataset.activateSession;
      for (const s of sessions) {
        await put('academicSessions', { ...s, isActive: s.id === targetId });
      }
      await setMetadata('activeSessionId', targetId);
      appContext.activeSessionId = targetId;
      await appContext.refreshGlobalBar();
      showToast('Active academic session updated.', 'success');
      renderSessionsTab(container, appContext);
    });
  });
}

function openSessionModal(existing, defaultOrder, onSaved) {
  showModal({
    title: existing ? 'Edit Academic Session' : 'Add Academic Session',
    size: 'sm',
    bodyHtml: `
      <form id="session-form" class="form-grid-2">
        <div class="field" style="grid-column:span 2;">
          <label for="sess-name">Session Name *</label>
          <input type="text" id="sess-name" required value="${escapeHtml(existing?.name || '')}" placeholder="e.g., 2028-2029" />
        </div>
        <div class="field">
          <label for="sess-start">Start Date</label>
          <input type="date" id="sess-start" value="${escapeHtml(existing?.startDate || '')}" />
        </div>
        <div class="field">
          <label for="sess-end">End Date</label>
          <input type="date" id="sess-end" value="${escapeHtml(existing?.endDate || '')}" />
        </div>
      </form>
    `,
    footerHtml: `
      <button type="button" class="btn btn-secondary" id="sess-cancel">Cancel</button>
      <button type="submit" form="session-form" class="btn btn-primary">Save Session</button>
    `,
    onMount: (dialog) => {
      dialog.querySelector('#sess-cancel')?.addEventListener('click', closeModal);
      dialog.querySelector('#session-form')?.addEventListener('submit', async (e) => {
        e.preventDefault();
        const name = dialog.querySelector('#sess-name').value.trim();
        if (!name) {
          showToast('Session name is required.', 'error');
          return;
        }
        try {
          await put('academicSessions', {
            id: existing ? existing.id : uid('sess'),
            name,
            startDate: dialog.querySelector('#sess-start').value || '',
            endDate: dialog.querySelector('#sess-end').value || '',
            isActive: existing ? existing.isActive : false,
            order: existing ? existing.order : defaultOrder,
          });
          closeModal();
          showToast(`Academic session "${name}" saved.`, 'success');
          onSaved();
        } catch (err) {
          showToast(`Could not save session: ${err.message}`, 'error');
        }
      });
    },
  });
}

async function renderClassesTab(container, appContext) {
  const [classes, sections, formats] = await Promise.all([
    getAll('classes'),
    getAll('sections'),
    getAll('reportFormats'),
  ]);
  const sortedClasses = sortByOrder(classes);
  const formatMap = new Map(formats.map((f) => [f.id, f.code || f.name]));

  container.innerHTML = `
    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Classes &amp; Sections (${sortedClasses.length} Classes)</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>Add, edit, reorder classes and manage multiple sections (A, B, C...) for each class.</span>
          </div>
        </div>
        <button type="button" class="btn btn-primary btn-sm" id="add-class-btn">Add Class</button>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Order</th>
              <th>Class Name</th>
              <th>Code</th>
              <th>Assigned Format</th>
              <th>Sections</th>
              <th class="num">Actions</th>
            </tr>
          </thead>
          <tbody>
            ${sortedClasses
              .map((cls, idx) => {
                const clsSections = sortByOrder(sections.filter((sec) => sec.classId === cls.id));
                const secText = clsSections.map((s) => s.name).join(', ') || 'None';
                return `
                  <tr>
                    <td class="text-mono">${cls.order}</td>
                    <td><strong>${escapeHtml(cls.name)}</strong></td>
                    <td class="text-mono">${escapeHtml(cls.code || '—')}</td>
                    <td>${escapeHtml(formatMap.get(cls.formatId) || 'Unassigned')}</td>
                    <td>${escapeHtml(secText)}</td>
                    <td class="num">
                      <div class="action-group">
                        <button type="button" class="btn btn-secondary btn-xs" data-move-cls="${cls.id}" data-dir="-1" ${idx === 0 ? 'disabled' : ''}>Up</button>
                        <button type="button" class="btn btn-secondary btn-xs" data-move-cls="${cls.id}" data-dir="1" ${idx === sortedClasses.length - 1 ? 'disabled' : ''}>Down</button>
                        <button type="button" class="btn btn-secondary btn-xs" data-manage-sec="${cls.id}">Sections</button>
                        <button type="button" class="btn btn-secondary btn-xs" data-edit-cls="${cls.id}">Edit</button>
                        <button type="button" class="btn btn-ghost btn-xs" data-del-cls="${cls.id}">Delete</button>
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

  container.querySelector('#add-class-btn')?.addEventListener('click', () => {
    openClassModal(null, formats, sortedClasses.length + 1, () => renderClassesTab(container, appContext));
  });

  container.querySelectorAll('[data-edit-cls]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const cls = sortedClasses.find((c) => c.id === btn.dataset.editCls);
      if (cls) openClassModal(cls, formats, cls.order, () => renderClassesTab(container, appContext));
    });
  });

  container.querySelectorAll('[data-manage-sec]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const cls = sortedClasses.find((c) => c.id === btn.dataset.manageSec);
      if (cls) openSectionsModal(cls, () => renderClassesTab(container, appContext));
    });
  });

  container.querySelectorAll('[data-move-cls]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const idx = sortedClasses.findIndex((c) => c.id === btn.dataset.moveCls);
      const dir = Number(btn.dataset.dir);
      const targetIdx = idx + dir;
      if (idx < 0 || targetIdx < 0 || targetIdx >= sortedClasses.length) return;
      const a = sortedClasses[idx];
      const b = sortedClasses[targetIdx];
      await put('classes', { ...a, order: b.order });
      await put('classes', { ...b, order: a.order });
      renderClassesTab(container, appContext);
    });
  });

  container.querySelectorAll('[data-del-cls]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const cls = sortedClasses.find((c) => c.id === btn.dataset.delCls);
      if (!cls) return;
      const ok = await confirmDialog({
        title: 'Delete Class',
        message: `Delete class "${cls.name}" and its section definitions? Existing student records will not be deleted.`,
        confirmLabel: 'Delete',
        danger: true,
      });
      if (!ok) return;
      await deleteByKey('classes', cls.id);
      const clsSections = sections.filter((s) => s.classId === cls.id);
      for (const sec of clsSections) await deleteByKey('sections', sec.id);
      showToast(`Class "${cls.name}" deleted.`, 'success');
      renderClassesTab(container, appContext);
    });
  });
}

function openClassModal(existing, formats, defaultOrder, onSaved) {
  const sortedFormats = sortByOrder(formats);
  showModal({
    title: existing ? 'Edit Class' : 'Add Class',
    size: 'sm',
    bodyHtml: `
      <form id="class-form" class="form-grid-2">
        <div class="field">
          <label for="cls-name">Class Name *</label>
          <input type="text" id="cls-name" required value="${escapeHtml(existing?.name || '')}" placeholder="e.g., STD-V" />
        </div>
        <div class="field">
          <label for="cls-code">Code *</label>
          <input type="text" id="cls-code" required value="${escapeHtml(existing?.code || '')}" placeholder="e.g., STD5" />
        </div>
        <div class="field" style="grid-column:span 2;">
          <label for="cls-format">Report Card Format</label>
          <select id="cls-format">
            ${sortedFormats
              .map(
                (f) => `<option value="${f.id}" ${existing?.formatId === f.id ? 'selected' : ''}>${escapeHtml(f.name)}</option>`
              )
              .join('')}
          </select>
        </div>
        <div class="field">
          <label for="cls-order">Display Order</label>
          <input type="number" id="cls-order" min="1" value="${existing?.order ?? defaultOrder}" />
        </div>
      </form>
    `,
    footerHtml: `
      <button type="button" class="btn btn-secondary" id="cls-cancel">Cancel</button>
      <button type="submit" form="class-form" class="btn btn-primary">Save Class</button>
    `,
    onMount: (dialog) => {
      dialog.querySelector('#cls-cancel')?.addEventListener('click', closeModal);
      dialog.querySelector('#class-form')?.addEventListener('submit', async (e) => {
        e.preventDefault();
        const name = dialog.querySelector('#cls-name').value.trim();
        const code = dialog.querySelector('#cls-code').value.trim().toUpperCase();
        const formatId = dialog.querySelector('#cls-format').value;
        const order = Math.max(1, Number(dialog.querySelector('#cls-order').value) || 1);
        if (!name || !code) {
          showToast('Class name and code are required.', 'error');
          return;
        }
        const classId = existing ? existing.id : uid('cls');
        await put('classes', { id: classId, name, code, formatId, order });
        // If brand new class, create default Section A
        if (!existing) {
          await put('sections', { id: uid('sec'), classId, name: 'A', order: 1 });
        }
        // Sync format's classIds list
        for (const fmt of sortedFormats) {
          const ids = new Set(fmt.classIds || []);
          if (fmt.id === formatId) ids.add(classId);
          else ids.delete(classId);
          await put('reportFormats', { ...fmt, classIds: Array.from(ids) });
        }
        closeModal();
        showToast(`Class "${name}" saved.`, 'success');
        onSaved();
      });
    },
  });
}

async function openSectionsModal(cls, onUpdated) {
  const renderList = async (dialog) => {
    const allSecs = await getAll('sections');
    const clsSecs = sortByOrder(allSecs.filter((s) => s.classId === cls.id));
    const tbody = dialog.querySelector('#sec-modal-tbody');
    tbody.innerHTML = clsSecs
      .map(
        (sec) => `
      <tr>
        <td><strong>Section ${escapeHtml(sec.name)}</strong></td>
        <td class="num">
          <button type="button" class="btn btn-ghost btn-xs" data-del-sec="${sec.id}">Remove</button>
        </td>
      </tr>`
      )
      .join('');
    tbody.querySelectorAll('[data-del-sec]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        await deleteByKey('sections', btn.dataset.delSec);
        await renderList(dialog);
        onUpdated();
      });
    });
  };

  showModal({
    title: `Sections — ${cls.name}`,
    size: 'sm',
    bodyHtml: `
      <form id="add-sec-form" style="display:flex;gap:8px;margin-bottom:14px;">
        <input type="text" id="new-sec-name" placeholder="Section name (e.g., C)" required style="flex:1;" />
        <button type="submit" class="btn btn-primary btn-sm">Add Section</button>
      </form>
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr><th>Section</th><th class="num">Action</th></tr></thead>
          <tbody id="sec-modal-tbody"></tbody>
        </table>
      </div>
    `,
    footerHtml: `<button type="button" class="btn btn-secondary" id="sec-done-btn">Done</button>`,
    onMount: async (dialog) => {
      dialog.querySelector('#sec-done-btn')?.addEventListener('click', closeModal);
      await renderList(dialog);
      dialog.querySelector('#add-sec-form')?.addEventListener('submit', async (e) => {
        e.preventDefault();
        const input = dialog.querySelector('#new-sec-name');
        const name = input.value.trim().toUpperCase();
        if (!name) return;
        const allSecs = await getAll('sections');
        const existing = allSecs.filter((s) => s.classId === cls.id);
        if (existing.some((s) => s.name.toUpperCase() === name)) {
          showToast(`Section "${name}" already exists for ${cls.name}.`, 'warning');
          return;
        }
        await put('sections', {
          id: uid('sec'),
          classId: cls.id,
          name,
          order: existing.length + 1,
        });
        input.value = '';
        await renderList(dialog);
        onUpdated();
      });
    },
  });
}
