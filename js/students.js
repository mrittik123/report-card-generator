// Student Master & Academic Enrollment Module (with Smart Excel Import/Export & Class Promotion)
import * as XLSX from 'xlsx';
import { deleteStudentCascade, getAll, runTransaction } from './database.js';
import {
  closeModal,
  confirmDialog,
  downloadBlob,
  escapeHtml,
  fileToDataUrl,
  formatDate,
  sanitizeFilename,
  showModal,
  showToast,
  sortByOrder,
  sortEnrollmentsByRoll,
} from './utilities.js';

let filterClassId = '';
let filterSectionId = '';
let filterStatus = 'All';
let searchQuery = '';

export async function getEnrolledStudents(sessionId, classId = '', sectionId = '') {
  const [students, enrollments, classes, sections] = await Promise.all([
    getAll('students'),
    getAll('enrollments'),
    getAll('classes'),
    getAll('sections'),
  ]);
  const studentMap = new Map(students.map((s) => [s.studentId, s]));
  const classMap = new Map(classes.map((c) => [c.id, c]));
  const sectionMap = new Map(sections.map((s) => [s.id, s]));

  let list = enrollments.filter((enr) => enr.sessionId === sessionId);
  if (classId) list = list.filter((enr) => enr.classId === classId);
  if (sectionId) list = list.filter((enr) => enr.sectionId === sectionId);

  return sortEnrollmentsByRoll(list)
    .map((enr) => {
      const st = studentMap.get(enr.studentId);
      if (!st) return null;
      return {
        ...st,
        enrollmentId: enr.id,
        sessionId: enr.sessionId,
        classId: enr.classId,
        sectionId: enr.sectionId,
        rollNumber: enr.rollNumber,
        enrollmentStatus: enr.status || st.status || 'Active',
        className: classMap.get(enr.classId)?.name || '—',
        sectionName: sectionMap.get(enr.sectionId)?.name || '—',
      };
    })
    .filter(Boolean);
}

export async function renderStudentsModule(container, appContext) {
  const [sessions, classes, sections, allStudents, allEnrollments] = await Promise.all([
    getAll('academicSessions'),
    getAll('classes'),
    getAll('sections'),
    getAll('students'),
    getAll('enrollments'),
  ]);

  const sortedClasses = sortByOrder(classes);
  const activeSession = sessions.find((s) => s.id === appContext.activeSessionId) || sessions[0];
  const classSections = filterClassId
    ? sortByOrder(sections.filter((s) => s.classId === filterClassId))
    : [];

  let rows = await getEnrolledStudents(appContext.activeSessionId, filterClassId, filterSectionId);
  if (filterStatus !== 'All') {
    rows = rows.filter((r) => r.status === filterStatus);
  }
  if (searchQuery.trim()) {
    const q = searchQuery.trim().toLowerCase();
    rows = rows.filter(
      (r) =>
        r.name.toLowerCase().includes(q) ||
        r.studentId.toLowerCase().includes(q) ||
        String(r.rollNumber).toLowerCase().includes(q) ||
        (r.fatherName || '').toLowerCase().includes(q)
    );
  }

  container.innerHTML = `
    <div class="page-header">
      <div>
        <h1 class="page-title">Student Master</h1>
        <p class="page-subtitle">
          Session ${escapeHtml(activeSession?.name || '—')} · ${rows.length} student(s) shown · ${allStudents.length} total master profiles
        </p>
      </div>
      <div class="page-actions">
        <button type="button" class="btn btn-secondary btn-sm" id="btn-download-st-tpl">Student Excel Template</button>
        <button type="button" class="btn btn-secondary btn-sm" id="btn-import-students">Import Excel</button>
        <button type="button" class="btn btn-secondary btn-sm" id="btn-export-students">Export Excel</button>
        <button type="button" class="btn btn-secondary btn-sm" id="btn-promote-students">Promote Students</button>
        <button type="button" class="btn btn-primary btn-sm" id="btn-add-student">Add Student</button>
      </div>
    </div>

    <section class="panel">
      <div class="toolbar">
        <div class="field" style="flex:1;min-width:220px;">
          <label for="st-search">Search Student</label>
          <input type="search" id="st-search" value="${escapeHtml(searchQuery)}" placeholder="Search by Student ID, Roll, or Name..." />
        </div>
        <div class="field">
          <label for="st-filter-class">Class</label>
          <select id="st-filter-class">
            <option value="">All Classes</option>
            ${sortedClasses
              .map(
                (c) => `<option value="${c.id}" ${filterClassId === c.id ? 'selected' : ''}>${escapeHtml(c.name)}</option>`
              )
              .join('')}
          </select>
        </div>
        <div class="field">
          <label for="st-filter-section">Section</label>
          <select id="st-filter-section" ${!filterClassId ? 'disabled' : ''}>
            <option value="">All Sections</option>
            ${classSections
              .map(
                (s) => `<option value="${s.id}" ${filterSectionId === s.id ? 'selected' : ''}>Section ${escapeHtml(s.name)}</option>`
              )
              .join('')}
          </select>
        </div>
        <div class="field" style="min-width:120px;">
          <label for="st-filter-status">Status</label>
          <select id="st-filter-status">
            <option value="All" ${filterStatus === 'All' ? 'selected' : ''}>All</option>
            <option value="Active" ${filterStatus === 'Active' ? 'selected' : ''}>Active</option>
            <option value="Inactive" ${filterStatus === 'Inactive' ? 'selected' : ''}>Inactive</option>
          </select>
        </div>
      </div>

      ${
        rows.length === 0
          ? `<div class="empty-state">
               <h3>No Students Found</h3>
               <p>No students match the current filter in session ${escapeHtml(activeSession?.name || '')}. Add a student manually or import from Excel.</p>
               <button type="button" class="btn btn-primary btn-sm" id="empty-add-student-btn">Add First Student</button>
             </div>`
          : `
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Roll</th>
              <th>Student ID</th>
              <th>Student Name</th>
              <th>Class / Section</th>
              <th>Father Name</th>
              <th>DOB</th>
              <th>Status</th>
              <th class="num">Actions</th>
            </tr>
          </thead>
          <tbody>
            ${rows
              .map(
                (st) => `
              <tr>
                <td class="text-mono"><strong>${escapeHtml(st.rollNumber)}</strong></td>
                <td class="text-mono">${escapeHtml(st.studentId)}</td>
                <td>
                  <div style="display:flex;align-items:center;gap:8px;">
                    ${
                      st.photoDataUrl
                        ? `<img src="${st.photoDataUrl}" alt="${escapeHtml(st.name)}" class="photo-thumb" referrerpolicy="no-referrer" />`
                        : ''
                    }
                    <span><strong>${escapeHtml(st.name)}</strong></span>
                  </div>
                </td>
                <td>${escapeHtml(st.className)} / ${escapeHtml(st.sectionName)}</td>
                <td>${escapeHtml(st.fatherName || '—')}</td>
                <td class="text-mono">${formatDate(st.dob)}</td>
                <td>
                  <span class="status-text ${st.status === 'Active' ? 'status-ok' : 'status-neutral'}">
                    ${escapeHtml(st.status || 'Active')}
                  </span>
                </td>
                <td class="num">
                  <div class="action-group">
                    <button type="button" class="btn btn-secondary btn-xs" data-view-st="${st.studentId}">View</button>
                    <button type="button" class="btn btn-secondary btn-xs" data-edit-st="${st.studentId}">Edit</button>
                    <button type="button" class="btn btn-danger btn-xs" data-delete-st="${st.studentId}">Delete</button>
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

    <input type="file" id="student-excel-file-input" accept=".xlsx,.xls,.csv" class="hidden" />
  `;

  container.querySelector('#st-search')?.addEventListener('input', (e) => {
    searchQuery = e.target.value;
    renderStudentsModule(container, appContext);
  });

  container.querySelector('#st-filter-class')?.addEventListener('change', (e) => {
    filterClassId = e.target.value;
    filterSectionId = '';
    renderStudentsModule(container, appContext);
  });

  container.querySelector('#st-filter-section')?.addEventListener('change', (e) => {
    filterSectionId = e.target.value;
    renderStudentsModule(container, appContext);
  });

  container.querySelector('#st-filter-status')?.addEventListener('change', (e) => {
    filterStatus = e.target.value;
    renderStudentsModule(container, appContext);
  });

  const openAdd = () =>
    openStudentFormModal(null, appContext.activeSessionId, sortedClasses, sections, allStudents, () =>
      renderStudentsModule(container, appContext)
    );

  container.querySelector('#btn-add-student')?.addEventListener('click', openAdd);
  container.querySelector('#empty-add-student-btn')?.addEventListener('click', openAdd);

  container.querySelectorAll('[data-edit-st]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const record = rows.find((r) => r.studentId === btn.dataset.editSt);
      if (record) {
        openStudentFormModal(record, appContext.activeSessionId, sortedClasses, sections, allStudents, () =>
          renderStudentsModule(container, appContext)
        );
      }
    });
  });

  container.querySelectorAll('[data-view-st]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const st = allStudents.find((s) => s.studentId === btn.dataset.viewSt);
      if (st) openStudentProfileModal(st, allEnrollments, sessions, classes, sections);
    });
  });

  container.querySelectorAll('[data-delete-st]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const record = rows.find((r) => r.studentId === btn.dataset.deleteSt);
      if (!record) return;
      const confirmed = await confirmDialog({
        title: 'Delete Student Permanently',
        message: `Are you sure you want to permanently delete "${record.name}" (${record.studentId})? This will also remove all enrollments, scholastic marks, co-scholastic grades, and attendance records for this student across all sessions and examinations. This action cannot be undone.`,
        confirmLabel: 'Delete Permanently',
        danger: true,
      });
      if (!confirmed) return;
      try {
        const res = await deleteStudentCascade(record.studentId);
        const totalRemoved =
          (res.counts?.enrollments || 0) +
          (res.counts?.marks || 0) +
          (res.counts?.grades || 0) +
          (res.counts?.attendance || 0);
        showToast(
          `Deleted "${record.name}" (${record.studentId}) and ${totalRemoved} associated record(s).`,
          'success'
        );
        renderStudentsModule(container, appContext);
      } catch (err) {
        showToast(`Failed to delete student: ${err.message}`, 'error');
      }
    });
  });

  container.querySelector('#btn-download-st-tpl')?.addEventListener('click', () => {
    openStudentTemplateModal(activeSession, sortedClasses, sections, allStudents, allEnrollments);
  });

  container.querySelector('#btn-export-students')?.addEventListener('click', () => {
    exportStudentsToExcel(rows, activeSession?.name || 'session');
  });

  const fileInput = container.querySelector('#student-excel-file-input');
  container.querySelector('#btn-import-students')?.addEventListener('click', () => fileInput?.click());
  fileInput?.addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    fileInput.value = '';
    await handleStudentExcelImport(file, activeSession, sortedClasses, sections, allStudents, () =>
      renderStudentsModule(container, appContext)
    );
  });

  container.querySelector('#btn-promote-students')?.addEventListener('click', () => {
    openPromoteStudentsModal(appContext.activeSessionId, sessions, sortedClasses, sections, () =>
      renderStudentsModule(container, appContext)
    );
  });
}

function openStudentFormModal(existing, sessionId, classes, sections, allStudents, onSaved) {
  const defaultClassId = existing?.classId || filterClassId || classes[0]?.id || '';
  const getSecsFor = (cid) => sortByOrder(sections.filter((s) => s.classId === cid));
  const initialSecs = getSecsFor(defaultClassId);
  const nextSeq = String(allStudents.length + 1).padStart(3, '0');
  const suggestedId = existing ? existing.studentId : `SNMS-${new Date().getFullYear()}-${nextSeq}`;

  let currentPhotoDataUrl = existing?.photoDataUrl || '';

  showModal({
    title: existing ? `Edit Student — ${existing.name}` : 'Add New Student',
    size: 'md',
    bodyHtml: `
      <form id="student-master-form">
        <div class="form-grid-2" style="margin-bottom:14px;">
          <div class="field">
            <label for="f-student-id">Student ID (Permanent) *</label>
            <input type="text" id="f-student-id" class="text-mono" required value="${escapeHtml(suggestedId)}" ${existing ? 'readonly style="background:var(--bg-subtle);"' : ''} />
          </div>
          <div class="field">
            <label for="f-roll-no">Roll Number *</label>
            <input type="text" id="f-roll-no" class="text-mono" required value="${escapeHtml(existing?.rollNumber || '')}" placeholder="e.g., 1" />
          </div>
        </div>

        <div class="form-grid-2" style="margin-bottom:14px;">
          <div class="field">
            <label for="f-name">Student Full Name *</label>
            <input type="text" id="f-name" required value="${escapeHtml(existing?.name || '')}" />
          </div>
          <div class="field">
            <label for="f-gender">Gender *</label>
            <select id="f-gender" required>
              <option value="Male" ${existing?.gender === 'Male' ? 'selected' : ''}>Male</option>
              <option value="Female" ${existing?.gender === 'Female' ? 'selected' : ''}>Female</option>
              <option value="Other" ${existing?.gender === 'Other' ? 'selected' : ''}>Other</option>
            </select>
          </div>
          <div class="field">
            <label for="f-father">Father's Name *</label>
            <input type="text" id="f-father" required value="${escapeHtml(existing?.fatherName || '')}" />
          </div>
          <div class="field">
            <label for="f-mother">Mother's Name *</label>
            <input type="text" id="f-mother" required value="${escapeHtml(existing?.motherName || '')}" />
          </div>
          <div class="field">
            <label for="f-dob">Date of Birth *</label>
            <input type="date" id="f-dob" required value="${escapeHtml(existing?.dob || '')}" />
          </div>
          <div class="field">
            <label for="f-status">Status</label>
            <select id="f-status">
              <option value="Active" ${(!existing || existing.status === 'Active') ? 'selected' : ''}>Active</option>
              <option value="Inactive" ${existing?.status === 'Inactive' ? 'selected' : ''}>Inactive</option>
            </select>
          </div>
        </div>

        <div class="form-grid-2" style="margin-bottom:14px;">
          <div class="field">
            <label for="f-class">Class (Current Session) *</label>
            <select id="f-class" required>
              ${classes
                .map(
                  (c) => `<option value="${c.id}" ${c.id === defaultClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`
                )
                .join('')}
            </select>
          </div>
          <div class="field">
            <label for="f-section">Section *</label>
            <select id="f-section" required>
              ${initialSecs
                .map(
                  (s) => `<option value="${s.id}" ${s.id === existing?.sectionId ? 'selected' : ''}>Section ${escapeHtml(s.name)}</option>`
                )
                .join('')}
            </select>
          </div>
        </div>

        <div style="display:flex;align-items:center;gap:16px;padding-top:8px;border-top:1px solid var(--border-subtle);">
          <div id="f-photo-box">
            ${
              currentPhotoDataUrl
                ? `<img src="${currentPhotoDataUrl}" alt="Student photo" class="photo-preview-lg" referrerpolicy="no-referrer" />`
                : `<div class="photo-preview-lg" style="display:flex;align-items:center;justify-content:center;font-size:11px;color:var(--text-muted);text-align:center;">No Photo</div>`
            }
          </div>
          <div class="field" style="flex:1;">
            <label for="f-photo-input">Student Photograph (Optional, PNG/JPG)</label>
            <input type="file" id="f-photo-input" accept="image/png,image/jpeg,image/webp" />
            <div style="margin-top:6px;">
              <button type="button" class="btn btn-ghost btn-xs" id="f-photo-clear">Remove Photo</button>
            </div>
          </div>
        </div>
      </form>
    `,
    footerHtml: `
      <button type="button" class="btn btn-secondary" id="st-cancel">Cancel</button>
      <button type="submit" form="student-master-form" class="btn btn-primary">Save Student</button>
    `,
    onMount: (dialog) => {
      dialog.querySelector('#st-cancel')?.addEventListener('click', closeModal);

      const clsSel = dialog.querySelector('#f-class');
      const secSel = dialog.querySelector('#f-section');
      clsSel?.addEventListener('change', () => {
        const secs = getSecsFor(clsSel.value);
        secSel.innerHTML = secs
          .map((s) => `<option value="${s.id}">Section ${escapeHtml(s.name)}</option>`)
          .join('');
      });

      const photoInput = dialog.querySelector('#f-photo-input');
      const photoBox = dialog.querySelector('#f-photo-box');
      photoInput?.addEventListener('change', async (e) => {
        const file = e.target.files?.[0];
        if (!file) return;
        if (file.size > 1.5 * 1024 * 1024) {
          showToast('Please select a photo under 1.5 MB.', 'warning');
          return;
        }
        currentPhotoDataUrl = await fileToDataUrl(file);
        photoBox.innerHTML = `<img src="${currentPhotoDataUrl}" alt="Student photo" class="photo-preview-lg" referrerpolicy="no-referrer" />`;
      });

      dialog.querySelector('#f-photo-clear')?.addEventListener('click', () => {
        currentPhotoDataUrl = '';
        if (photoInput) photoInput.value = '';
        photoBox.innerHTML = `<div class="photo-preview-lg" style="display:flex;align-items:center;justify-content:center;font-size:11px;color:var(--text-muted);text-align:center;">No Photo</div>`;
      });

      dialog.querySelector('#student-master-form')?.addEventListener('submit', async (e) => {
        e.preventDefault();
        const studentId = dialog.querySelector('#f-student-id').value.trim();
        const rollNumber = dialog.querySelector('#f-roll-no').value.trim();
        const name = dialog.querySelector('#f-name').value.trim();
        const fatherName = dialog.querySelector('#f-father').value.trim();
        const motherName = dialog.querySelector('#f-mother').value.trim();
        const dob = dialog.querySelector('#f-dob').value;
        const gender = dialog.querySelector('#f-gender').value;
        const status = dialog.querySelector('#f-status').value;
        const classId = dialog.querySelector('#f-class').value;
        const sectionId = dialog.querySelector('#f-section').value;

        if (!studentId || !rollNumber || !name || !classId || !sectionId) {
          showToast('Please fill in all required fields.', 'error');
          return;
        }

        if (!existing && allStudents.some((s) => s.studentId.toLowerCase() === studentId.toLowerCase())) {
          showToast(`Student ID "${studentId}" already exists.`, 'error');
          return;
        }

        const now = new Date().toISOString();
        const studentRec = {
          studentId,
          name,
          fatherName,
          motherName,
          dob,
          gender,
          photoDataUrl: currentPhotoDataUrl,
          status,
          createdAt: existing?.createdAt || now,
          updatedAt: now,
        };
        const enrollmentRec = {
          id: `${sessionId}__${studentId}`,
          studentId,
          sessionId,
          classId,
          sectionId,
          rollNumber,
          status,
          createdAt: existing?.createdAt || now,
          updatedAt: now,
        };

        try {
          await runTransaction(['students', 'enrollments'], 'readwrite', (tx) => {
            tx.objectStore('students').put(studentRec);
            tx.objectStore('enrollments').put(enrollmentRec);
          });
          closeModal();
          showToast(`Student "${name}" saved.`, 'success');
          onSaved();
        } catch (err) {
          showToast(`Failed to save student: ${err.message}`, 'error');
        }
      });
    },
  });
}

function openStudentProfileModal(student, allEnrollments, sessions, classes, sections) {
  const sessMap = new Map(sessions.map((s) => [s.id, s.name]));
  const clsMap = new Map(classes.map((c) => [c.id, c.name]));
  const secMap = new Map(sections.map((s) => [s.id, s.name]));
  const history = allEnrollments.filter((e) => e.studentId === student.studentId);

  showModal({
    title: `Student Profile — ${student.name}`,
    size: 'md',
    bodyHtml: `
      <div style="display:flex;gap:18px;margin-bottom:18px;align-items:flex-start;">
        ${
          student.photoDataUrl
            ? `<img src="${student.photoDataUrl}" alt="${escapeHtml(student.name)}" class="photo-preview-lg" referrerpolicy="no-referrer" />`
            : `<div class="photo-preview-lg" style="display:flex;align-items:center;justify-content:center;font-size:11px;color:var(--text-muted);">No Photo</div>`
        }
        <div class="form-grid-2" style="flex:1;">
          <div><span class="field-hint">Student ID</span><div class="text-mono"><strong>${escapeHtml(student.studentId)}</strong></div></div>
          <div><span class="field-hint">Date of Birth</span><div class="text-mono">${formatDate(student.dob)}</div></div>
          <div><span class="field-hint">Father's Name</span><div>${escapeHtml(student.fatherName || '—')}</div></div>
          <div><span class="field-hint">Mother's Name</span><div>${escapeHtml(student.motherName || '—')}</div></div>
          <div><span class="field-hint">Gender / Status</span><div>${escapeHtml(student.gender || '—')} · ${escapeHtml(student.status || 'Active')}</div></div>
        </div>
      </div>

      <h4 class="section-heading">Academic Session Enrollment History</h4>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Session</th>
              <th>Class</th>
              <th>Section</th>
              <th>Roll No.</th>
              <th>Status</th>
            </tr>
          </thead>
          <tbody>
            ${history
              .map(
                (h) => `
              <tr>
                <td><strong>${escapeHtml(sessMap.get(h.sessionId) || h.sessionId)}</strong></td>
                <td>${escapeHtml(clsMap.get(h.classId) || h.classId)}</td>
                <td>${escapeHtml(secMap.get(h.sectionId) || h.sectionId)}</td>
                <td class="text-mono">${escapeHtml(h.rollNumber)}</td>
                <td>${escapeHtml(h.status || 'Active')}</td>
              </tr>`
              )
              .join('')}
          </tbody>
        </table>
      </div>
    `,
    footerHtml: `<button type="button" class="btn btn-primary btn-sm" id="st-view-close">Close</button>`,
    onMount: (dialog) => {
      dialog.querySelector('#st-view-close')?.addEventListener('click', closeModal);
    },
  });
}

function openStudentTemplateModal(activeSession, classes, sections, allStudents, allEnrollments) {
  const initClsId = filterClassId || classes[0]?.id || '';
  const getSecsFor = (cid) => sortByOrder(sections.filter((s) => s.classId === cid));

  showModal({
    title: 'Download Smart Student Excel Template',
    size: 'sm',
    bodyHtml: `
      <p class="text-body" style="font-size:13px;">
        Select the target Class &amp; Section once here so you don't have to repeat Class, Section, or Status on every Excel row.
      </p>
      <div class="form-grid-2">
        <div class="field">
          <label for="st-tpl-cls">Target Class</label>
          <select id="st-tpl-cls">
            ${classes.map((c) => `<option value="${c.id}" ${c.id === initClsId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
            <option value="__MULTI__">Multiple Classes</option>
          </select>
        </div>
        <div class="field">
          <label for="st-tpl-sec">Target Section</label>
          <select id="st-tpl-sec">
            ${getSecsFor(initClsId)
              .map((s) => `<option value="${s.id}" ${s.id === filterSectionId ? 'selected' : ''}>Section ${escapeHtml(s.name)}</option>`)
              .join('')}
          </select>
        </div>
      </div>
      <div class="field-hint" style="margin-top:10px;">
        Includes only the 7 essential student fields: <strong>Student ID, Roll Number, Student Name, Father Name, Mother Name, Date of Birth, Gender</strong>.
      </div>
    `,
    footerHtml: `
      <button type="button" class="btn btn-secondary" id="st-tpl-cancel">Cancel</button>
      <button type="button" class="btn btn-primary" id="st-tpl-dl">Download Template (.xlsx)</button>
    `,
    onMount: (dialog) => {
      dialog.querySelector('#st-tpl-cancel')?.addEventListener('click', closeModal);
      const clsEl = dialog.querySelector('#st-tpl-cls');
      const secEl = dialog.querySelector('#st-tpl-sec');

      clsEl?.addEventListener('change', () => {
        if (clsEl.value === '__MULTI__') {
          secEl.innerHTML = `<option value="">From Excel Column</option>`;
          secEl.disabled = true;
        } else {
          const secs = getSecsFor(clsEl.value);
          secEl.disabled = false;
          secEl.innerHTML = secs.map((s) => `<option value="${s.id}">Section ${escapeHtml(s.name)}</option>`).join('');
        }
      });

      dialog.querySelector('#st-tpl-dl')?.addEventListener('click', () => {
        const clsId = clsEl.value;
        const secId = secEl.value;
        const targetClass = clsId === '__MULTI__' ? null : classes.find((c) => c.id === clsId);
        const targetSection = clsId === '__MULTI__' ? null : sections.find((s) => s.id === secId);
        downloadStudentImportTemplate(activeSession, targetClass, targetSection, classes, sections, allStudents, allEnrollments);
        closeModal();
      });
    },
  });
}

function downloadStudentImportTemplate(session, targetClass, targetSection, classes, sections, allStudents, allEnrollments) {
  const wb = XLSX.utils.book_new();
  const isSingleTarget = !!(targetClass && targetSection);

  const nextNum = allStudents.length + 1;
  const year = new Date().getFullYear();
  const existingInTarget = isSingleTarget
    ? allEnrollments.filter((e) => e.sessionId === session.id && e.classId === targetClass.id && e.sectionId === targetSection.id)
    : [];
  const nextRoll = existingInTarget.length + 1;

  const headers = isSingleTarget
    ? [
        'Student ID',
        'Roll Number',
        'Student Name',
        'Father Name',
        'Mother Name',
        'Date of Birth (YYYY-MM-DD)',
        'Gender',
      ]
    : [
        'Student ID',
        'Roll Number',
        'Student Name',
        'Father Name',
        'Mother Name',
        'Date of Birth (YYYY-MM-DD)',
        'Gender',
        'Class',
        'Section',
      ];

  const sampleId = `SNMS-${year}-${String(nextNum).padStart(3, '0')}`;
  const sampleRow = isSingleTarget
    ? [sampleId, String(nextRoll), 'REPLACE WITH STUDENT NAME', 'Father Full Name', 'Mother Full Name', '2018-06-15', 'Female']
    : [sampleId, '1', 'REPLACE WITH STUDENT NAME', 'Father Full Name', 'Mother Full Name', '2018-06-15', 'Female', classes[0]?.name || 'Nursery', 'A'];

  const ws = XLSX.utils.aoa_to_sheet([headers, sampleRow]);
  ws['!cols'] = headers.map((h) => ({ wch: h.includes('Name') || h.includes('Date') ? 24 : 16 }));
  XLSX.utils.book_append_sheet(wb, ws, 'Students');

  const metaPayload = {
    templateKind: 'students',
    sessionId: session.id,
    sessionName: session.name,
    classId: targetClass?.id || '',
    className: targetClass?.name || '',
    sectionId: targetSection?.id || '',
    sectionName: targetSection?.name || '',
  };
  const wsMeta = XLSX.utils.aoa_to_sheet([['META_JSON'], [JSON.stringify(metaPayload)]]);
  XLSX.utils.book_append_sheet(wb, wsMeta, '_TemplateMeta');
  wb.Workbook = { Sheets: [{}, {}, { Hidden: 1 }] };

  const instr = [
    ['Sister Nivedita Model School — Smart Student Import Template'],
    ['Academic Session', session.name],
    ['Target Class', targetClass ? targetClass.name : 'Multiple (Use Class column)'],
    ['Target Section', targetSection ? `Section ${targetSection.name}` : 'Multiple (Use Section column)'],
    ['Default Status', 'Active (applied automatically)'],
    [''],
    ['RULES:'],
    ['1. Do not rename the column headers in the Students sheet.'],
    ['2. Student ID must be unique for every student (e.g., SNMS-2026-007).'],
    ['3. Roll Number must be unique within the same Class & Section.'],
    ['4. Date of Birth format: YYYY-MM-DD (Excel date cells are also automatically converted).'],
    ['5. Gender values: Male, Female, or Other.'],
    ['6. Overwrite row 2 (REPLACE WITH STUDENT NAME) or delete it before uploading.'],
    ...(!isSingleTarget
      ? [
          ['Valid Classes:', classes.map((c) => c.name).join(', ')],
          ['Valid Sections:', Array.from(new Set(sections.map((s) => s.name))).join(', ')],
        ]
      : []),
  ];
  const wsInstr = XLSX.utils.aoa_to_sheet(instr);
  wsInstr['!cols'] = [{ wch: 24 }, { wch: 64 }];
  XLSX.utils.book_append_sheet(wb, wsInstr, 'Instructions');
  wb.Workbook = { Sheets: [{}, { Hidden: 1 }, {}] };

  const label = isSingleTarget
    ? `${sanitizeFilename(targetClass.name)}_${sanitizeFilename(targetSection.name)}_${sanitizeFilename(session.name)}`
    : sanitizeFilename(session.name);
  const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  downloadBlob(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `SNMS_Students_Template_${label}.xlsx`
  );
  showToast('Smart student import template downloaded.', 'success');
}

function exportStudentsToExcel(rows, sessionName) {
  if (rows.length === 0) {
    showToast('No students to export.', 'warning');
    return;
  }
  const data = rows.map((r) => ({
    'Student ID': r.studentId,
    'Roll Number': r.rollNumber,
    'Student Name': r.name,
    'Father Name': r.fatherName || '',
    'Mother Name': r.motherName || '',
    'Date of Birth': r.dob || '',
    Gender: r.gender || '',
    Class: r.className,
    Section: r.sectionName,
    Status: r.status || 'Active',
  }));
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(data);
  XLSX.utils.book_append_sheet(wb, ws, 'Student List');
  const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  downloadBlob(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `SNMS_Students_${sanitizeFilename(sessionName)}.xlsx`
  );
  showToast(`Exported ${rows.length} student record(s) to Excel.`, 'success');
}

function parseExcelDateCell(rawVal) {
  if (rawVal === null || rawVal === undefined || rawVal === '') return '';
  if (typeof rawVal === 'number' && Number.isFinite(rawVal)) {
    const parsed = XLSX.SSF?.parse_date_code ? XLSX.SSF.parse_date_code(rawVal) : null;
    if (parsed && parsed.y && parsed.m && parsed.d) {
      return `${parsed.y}-${String(parsed.m).padStart(2, '0')}-${String(parsed.d).padStart(2, '0')}`;
    }
  }
  const str = String(rawVal).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
  const dmy = str.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (dmy) {
    return `${dmy[3]}-${dmy[2].padStart(2, '0')}-${dmy[1].padStart(2, '0')}`;
  }
  return str;
}

function normalizeGenderCell(rawVal) {
  const s = String(rawVal || '').trim().toLowerCase();
  if (!s) return 'Male';
  if (s === 'm' || s === 'male' || s === 'boy') return 'Male';
  if (s === 'f' || s === 'female' || s === 'girl') return 'Female';
  if (s === 'o' || s === 'other') return 'Other';
  return null;
}

async function handleStudentExcelImport(file, activeSession, classes, sections, existingStudents, onDone) {
  try {
    const ab = await file.arrayBuffer();
    const wb = XLSX.read(ab, { type: 'array' });

    // Read optional embedded _TemplateMeta
    let meta = null;
    if (wb.SheetNames.includes('_TemplateMeta')) {
      try {
        const metaMatrix = XLSX.utils.sheet_to_json(wb.Sheets['_TemplateMeta'], { header: 1, defval: '' });
        if (metaMatrix[1]?.[0]) {
          meta = JSON.parse(String(metaMatrix[1][0]));
        }
      } catch (_) {
        meta = null;
      }
    }

    if (meta && meta.templateKind && meta.templateKind !== 'students') {
      showToast('Wrong template file: this workbook is for Marks/Co-Scholastic, not Student Master.', 'error', 5000);
      return;
    }
    if (meta?.sessionId && meta.sessionId !== activeSession.id) {
      showToast(
        `Session mismatch: this template was downloaded for "${meta.sessionName}", but active session is "${activeSession.name}".`,
        'error',
        5500
      );
      return;
    }

    const sheetName = wb.SheetNames.includes('Students') ? 'Students' : wb.SheetNames[0];
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: '' });
    if (rows.length === 0) {
      showToast('No data rows found in the uploaded Excel file.', 'warning');
      return;
    }

    const classByName = new Map(classes.map((c) => [c.name.trim().toLowerCase(), c]));
    const classById = new Map(classes.map((c) => [c.id, c]));
    const sectionById = new Map(sections.map((s) => [s.id, s]));
    const existingById = new Map(existingStudents.map((s) => [s.studentId.toLowerCase(), s]));

    const validRecords = [];
    const errors = [];
    const seenIds = new Set();
    const seenClassSecRoll = new Set();

    rows.forEach((raw, idx) => {
      const rowNum = idx + 2;
      const studentId = String(raw['Student ID'] || raw['StudentID'] || '').trim();
      const rollNumber = String(raw['Roll Number'] || raw['Roll'] || '').trim();
      const name = String(raw['Student Name'] || raw['Name'] || '').trim();
      const fatherName = String(raw['Father Name'] || '').trim();
      const motherName = String(raw['Mother Name'] || '').trim();
      const dob = parseExcelDateCell(raw['Date of Birth (YYYY-MM-DD)'] ?? raw['Date of Birth'] ?? raw['DOB'] ?? '');
      const genderRaw = raw['Gender'] ?? 'Male';
      const gender = normalizeGenderCell(genderRaw);

      if (!studentId && !name && !rollNumber) return; // skip blank trailing row

      if (name.toUpperCase() === 'REPLACE WITH STUDENT NAME' || studentId.toUpperCase().startsWith('SAMPLE-')) {
        errors.push(`Row ${rowNum}: Sample placeholder row was not replaced or removed.`);
        return;
      }

      let cls = meta?.classId ? classById.get(meta.classId) : null;
      let sec = meta?.sectionId ? sectionById.get(meta.sectionId) : null;

      if (!cls) {
        const className = String(raw['Class'] || '').trim();
        if (!className) {
          errors.push(`Row ${rowNum}: Missing Class (not set in template metadata or Class column).`);
          return;
        }
        cls = classByName.get(className.toLowerCase());
        if (!cls) {
          errors.push(`Row ${rowNum}: Unknown class "${className}".`);
          return;
        }
      }

      if (!sec) {
        const sectionName = String(raw['Section'] || 'A').trim();
        sec = sections.find(
          (s) => s.classId === cls.id && s.name.trim().toLowerCase() === sectionName.toLowerCase()
        );
        if (!sec) {
          errors.push(`Row ${rowNum}: Section "${sectionName}" does not exist under class "${cls.name}".`);
          return;
        }
      }

      const status = String(raw['Status'] || 'Active').trim() === 'Inactive' ? 'Inactive' : 'Active';

      if (!studentId || !name || !rollNumber) {
        errors.push(`Row ${rowNum}: Missing required field (Student ID, Roll Number, or Student Name).`);
        return;
      }
      if (!gender) {
        errors.push(`Row ${rowNum}: Invalid Gender "${genderRaw}" (use Male, Female, or Other).`);
        return;
      }
      if (seenIds.has(studentId.toLowerCase())) {
        errors.push(`Row ${rowNum}: Duplicate Student ID "${studentId}" in uploaded file.`);
        return;
      }
      const rollKey = `${cls.id}__${sec.id}__${rollNumber.toLowerCase()}`;
      if (seenClassSecRoll.has(rollKey)) {
        errors.push(`Row ${rowNum}: Duplicate Roll Number "${rollNumber}" in ${cls.name} — Section ${sec.name}.`);
        return;
      }

      seenIds.add(studentId.toLowerCase());
      seenClassSecRoll.add(rollKey);
      const prev = existingById.get(studentId.toLowerCase());
      validRecords.push({
        isExisting: !!prev,
        className: cls.name,
        sectionName: sec.name,
        student: {
          studentId,
          name,
          fatherName,
          motherName,
          dob,
          gender,
          photoDataUrl: prev?.photoDataUrl || '',
          status,
          createdAt: prev?.createdAt || new Date().toISOString(),
          updatedAt: new Date().toISOString(),
        },
        enrollment: {
          id: `${activeSession.id}__${studentId}`,
          studentId,
          sessionId: activeSession.id,
          classId: cls.id,
          sectionId: sec.id,
          rollNumber,
          status,
          createdAt: new Date().toISOString(),
        },
      });
    });

    const newCount = validRecords.filter((v) => !v.isExisting).length;
    const updCount = validRecords.filter((v) => v.isExisting).length;

    showModal({
      title: 'Student Excel Import Preview',
      size: 'lg',
      bodyHtml: `
        <div class="grid-4" style="margin-bottom:14px;">
          <div class="stat-card"><span class="stat-label">Valid New</span><span class="stat-value">${newCount}</span></div>
          <div class="stat-card"><span class="stat-label">Existing Updates</span><span class="stat-value">${updCount}</span></div>
          <div class="stat-card"><span class="stat-label">Target Scope</span><span class="stat-value" style="font-size:15px;">${meta?.className ? escapeHtml(`${meta.className} / ${meta.sectionName}`) : 'Multi-Class'}</span></div>
          <div class="stat-card"><span class="stat-label">Errors</span><span class="stat-value" style="color:${errors.length > 0 ? 'var(--status-danger)' : 'var(--text-muted)'};">${errors.length}</span></div>
        </div>
        ${
          errors.length > 0
            ? `<div class="notice notice-danger" style="display:block;">
                 <strong>Validation Errors (${errors.length}):</strong>
                 <ul style="margin:6px 0 0 18px;padding:0;font-size:12.5px;">
                   ${errors.slice(0, 15).map((e) => `<li>${escapeHtml(e)}</li>`).join('')}
                 </ul>
               </div>`
            : ''
        }
        ${
          updCount > 0
            ? `<label class="checkbox-row" style="margin-bottom:10px;">
                 <input type="checkbox" id="st-imp-overwrite" />
                 <span>Allow updating ${updCount} existing student profile(s)</span>
               </label>`
            : ''
        }
        <div class="table-wrap" style="max-height:260px;overflow-y:auto;">
          <table class="data-table compact">
            <thead>
              <tr><th>Student ID</th><th>Roll</th><th>Name</th><th>Class / Sec</th><th>DOB</th><th>State</th></tr>
            </thead>
            <tbody>
              ${validRecords
                .slice(0, 50)
                .map(
                  (v) => `
                <tr>
                  <td class="text-mono">${escapeHtml(v.student.studentId)}</td>
                  <td class="text-mono">${escapeHtml(v.enrollment.rollNumber)}</td>
                  <td>${escapeHtml(v.student.name)}</td>
                  <td>${escapeHtml(v.className)} / ${escapeHtml(v.sectionName)}</td>
                  <td class="text-mono">${escapeHtml(v.student.dob || '—')}</td>
                  <td>${v.isExisting ? '<span class="status-text status-warn">Existing</span>' : '<span class="status-text status-ok">New</span>'}</td>
                </tr>`
                )
                .join('')}
            </tbody>
          </table>
        </div>
      `,
      footerHtml: `
        <button type="button" class="btn btn-secondary" id="st-imp-cancel">Cancel</button>
        <button type="button" class="btn btn-primary" id="st-imp-confirm" ${validRecords.length === 0 ? 'disabled' : ''}>Import Valid Records</button>
      `,
      onMount: (dialog) => {
        dialog.querySelector('#st-imp-cancel')?.addEventListener('click', closeModal);
        dialog.querySelector('#st-imp-confirm')?.addEventListener('click', async () => {
          const allowOverwrite = !!dialog.querySelector('#st-imp-overwrite')?.checked;
          const toCommit = validRecords.filter((v) => !v.isExisting || allowOverwrite);
          if (toCommit.length === 0) {
            showToast('Enable updating existing records or provide new students to import.', 'warning');
            return;
          }
          await runTransaction(['students', 'enrollments'], 'readwrite', (tx) => {
            for (const rec of toCommit) {
              tx.objectStore('students').put(rec.student);
              tx.objectStore('enrollments').put(rec.enrollment);
            }
          });
          closeModal();
          showToast(`Imported ${toCommit.length} student record(s) successfully.`, 'success');
          onDone();
        });
      },
    });
  } catch (err) {
    showToast(`Failed to read Excel file: ${err.message}`, 'error');
  }
}

async function openPromoteStudentsModal(currentSessionId, sessions, classes, sections, onDone) {
  const otherSessions = sessions.filter((s) => s.id !== currentSessionId);
  if (otherSessions.length === 0) {
    showToast('Create a target Academic Session in Academic Setup before promoting students.', 'warning', 4500);
    return;
  }
  const sourceClassId = filterClassId || classes[0]?.id || '';
  const targetSessionId = otherSessions[0].id;
  const sourceIdx = classes.findIndex((c) => c.id === sourceClassId);
  const defaultTargetClassId = classes[Math.min(sourceIdx + 1, classes.length - 1)]?.id || classes[0]?.id || '';

  showModal({
    title: 'Promote Students to Next Class & Session',
    size: 'md',
    bodyHtml: `
      <p class="text-body" style="font-size:13px;">
        Promotes enrolled students by creating new session enrollments while preserving their permanent Student ID and historical academic records. Master student records are never duplicated.
      </p>
      <div class="form-grid-2" style="margin-bottom:14px;">
        <div class="field">
          <label for="prom-src-cls">From Class (Current Session)</label>
          <select id="prom-src-cls">
            ${classes.map((c) => `<option value="${c.id}" ${c.id === sourceClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="prom-tgt-sess">To Academic Session</label>
          <select id="prom-tgt-sess">
            ${otherSessions.map((s) => `<option value="${s.id}" ${s.id === targetSessionId ? 'selected' : ''}>${escapeHtml(s.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="prom-tgt-cls">To Target Class</label>
          <select id="prom-tgt-cls">
            ${classes.map((c) => `<option value="${c.id}" ${c.id === defaultTargetClassId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('')}
          </select>
        </div>
        <div class="field">
          <label for="prom-tgt-sec">To Target Section</label>
          <select id="prom-tgt-sec"></select>
        </div>
      </div>
      <div id="prom-student-list" class="table-wrap" style="max-height:220px;overflow-y:auto;"></div>
    `,
    footerHtml: `
      <button type="button" class="btn btn-secondary" id="prom-cancel">Cancel</button>
      <button type="button" class="btn btn-primary" id="prom-confirm">Promote Selected Students</button>
    `,
    onMount: async (dialog) => {
      dialog.querySelector('#prom-cancel')?.addEventListener('click', closeModal);
      const srcClsEl = dialog.querySelector('#prom-src-cls');
      const tgtClsEl = dialog.querySelector('#prom-tgt-cls');
      const tgtSecEl = dialog.querySelector('#prom-tgt-sec');
      const listEl = dialog.querySelector('#prom-student-list');

      const refreshTargetSecs = () => {
        const secs = sortByOrder(sections.filter((s) => s.classId === tgtClsEl.value));
        tgtSecEl.innerHTML = secs.map((s) => `<option value="${s.id}">Section ${escapeHtml(s.name)}</option>`).join('');
      };

      const refreshStudents = async () => {
        const enrolled = await getEnrolledStudents(currentSessionId, srcClsEl.value);
        if (enrolled.length === 0) {
          listEl.innerHTML = `<div style="padding:18px;text-align:center;color:var(--text-muted);">No students enrolled in this class for the active session.</div>`;
          return;
        }
        listEl.innerHTML = `
          <table class="data-table compact">
            <thead>
              <tr><th style="width:36px;"><input type="checkbox" id="prom-all" checked /></th><th>Roll</th><th>Student ID</th><th>Name</th><th>Sec</th></tr>
            </thead>
            <tbody>
              ${enrolled
                .map(
                  (st) => `
                <tr>
                  <td><input type="checkbox" class="prom-chk" value="${st.studentId}" data-roll="${escapeHtml(st.rollNumber)}" checked /></td>
                  <td class="text-mono">${escapeHtml(st.rollNumber)}</td>
                  <td class="text-mono">${escapeHtml(st.studentId)}</td>
                  <td>${escapeHtml(st.name)}</td>
                  <td>${escapeHtml(st.sectionName)}</td>
                </tr>`
                )
                .join('')}
            </tbody>
          </table>
        `;
        listEl.querySelector('#prom-all')?.addEventListener('change', (e) => {
          listEl.querySelectorAll('.prom-chk').forEach((c) => {
            c.checked = e.target.checked;
          });
        });
      };

      refreshTargetSecs();
      await refreshStudents();
      tgtClsEl.addEventListener('change', refreshTargetSecs);
      srcClsEl.addEventListener('change', refreshStudents);

      dialog.querySelector('#prom-confirm')?.addEventListener('click', async () => {
        const tgtSess = dialog.querySelector('#prom-tgt-sess').value;
        const tgtCls = tgtClsEl.value;
        const tgtSec = tgtSecEl.value;
        const checked = Array.from(listEl.querySelectorAll('.prom-chk:checked'));
        if (checked.length === 0 || !tgtSec) {
          showToast('Select at least one student and a valid target section.', 'warning');
          return;
        }
        const now = new Date().toISOString();
        await runTransaction(['enrollments'], 'readwrite', (tx) => {
          const store = tx.objectStore('enrollments');
          checked.forEach((chk, idx) => {
            store.put({
              id: `${tgtSess}__${chk.value}`,
              studentId: chk.value,
              sessionId: tgtSess,
              classId: tgtCls,
              sectionId: tgtSec,
              rollNumber: chk.dataset.roll || String(idx + 1),
              status: 'Active',
              createdAt: now,
            });
          });
        });
        closeModal();
        showToast(`Promoted ${checked.length} student(s) successfully.`, 'success');
        onDone();
      });
    },
  });
}
