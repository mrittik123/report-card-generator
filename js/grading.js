// Configurable 8-Point Grading Scale Engine & UI
import { deleteByKey, getAll, getByKey, put } from './database.js';
import { closeModal, confirmDialog, escapeHtml, showModal, showToast, sortByOrder, uid } from './utilities.js';

export function resolveGradingScaleForClass(gradingScales, classId) {
  if (!Array.isArray(gradingScales) || gradingScales.length === 0) return null;
  const classSpecific = gradingScales.find(
    (gs) => Array.isArray(gs.classIds) && gs.classIds.includes(classId)
  );
  if (classSpecific) return classSpecific;
  return gradingScales.find((gs) => gs.isDefault) || gradingScales[0];
}

/**
 * Calculates grade directly from exact unrounded percentage (e.g., (obtained / max) * 100).
 * Never uses pre-rounded percentages so boundary accuracy is preserved.
 */
export function computeGradeFromExactPercent(exactPercent, gradingScale) {
  if (exactPercent === null || exactPercent === undefined || Number.isNaN(exactPercent)) {
    return '—';
  }
  if (!gradingScale || !Array.isArray(gradingScale.bands) || gradingScale.bands.length === 0) {
    return '—';
  }
  const bands = [...gradingScale.bands].sort((a, b) => Number(b.minPercent) - Number(a.minPercent));
  // Clamp to [0, 100] safely
  const p = Math.max(0, Math.min(100, exactPercent));
  for (let i = 0; i < bands.length; i++) {
    const b = bands[i];
    const min = Number(b.minPercent);
    const max = Number(b.maxPercent);
    if (p >= min && (i === 0 ? p <= Math.max(100, max) : p <= max + 0.009999)) {
      return b.grade;
    }
  }
  // Fallback: pick highest band whose minPercent <= p
  for (const b of bands) {
    if (p >= Number(b.minPercent)) return b.grade;
  }
  return bands[bands.length - 1]?.grade || '—';
}

export function validateGradingBands(bands) {
  const errors = [];
  if (!bands || bands.length === 0) {
    errors.push('At least one grade band is required.');
    return errors;
  }
  for (let i = 0; i < bands.length; i++) {
    const b = bands[i];
    if (!b.grade || !b.grade.trim()) {
      errors.push(`Row ${i + 1}: Grade label cannot be empty.`);
    }
    const min = Number(b.minPercent);
    const max = Number(b.maxPercent);
    if (Number.isNaN(min) || Number.isNaN(max) || min < 0 || max > 100 || min > max) {
      errors.push(`Grade "${b.grade || i + 1}": Invalid percentage range (${b.minPercent}–${b.maxPercent}).`);
    }
  }
  const sorted = [...bands].sort((a, b) => Number(a.minPercent) - Number(b.minPercent));
  for (let i = 1; i < sorted.length; i++) {
    if (Number(sorted[i].minPercent) <= Number(sorted[i - 1].maxPercent)) {
      errors.push(
        `Overlapping percentage boundaries between "${sorted[i - 1].grade}" (max ${sorted[i - 1].maxPercent}%) and "${sorted[i].grade}" (min ${sorted[i].minPercent}%).`
      );
    }
  }
  return errors;
}

export async function renderGradingTab(container) {
  const [scales, classes, settings] = await Promise.all([
    getAll('gradingScales'),
    getAll('classes'),
    getByKey('schoolSettings', 'default'),
  ]);
  const sortedClasses = sortByOrder(classes);
  const selectedScaleId = container.dataset.selectedScaleId || scales[0]?.id || '';
  const activeScale = scales.find((s) => s.id === selectedScaleId) || scales[0];

  container.innerHTML = `
    ${
      activeScale && !activeScale.confirmedByAdmin
        ? `<div class="notice notice-warning">
             <div>
               <strong>Verify School Grade Boundaries:</strong> The default 8-point scale (A+ to E) is preloaded as an editable starting template. Review and confirm Sister Nivedita Model School's official percentage boundaries below.
             </div>
             <button type="button" class="btn btn-primary btn-xs" id="confirm-grade-scale-btn">Confirm Current Boundaries</button>
           </div>`
        : ''
    }

    <section class="panel">
      <div class="panel-header">
        <div>
          <h3 class="panel-title">Configurable Grading Scales (8-Point A+ to E)</h3>
          <div class="meta-row" style="margin-top:3px;">
            <span>Grades are calculated directly from unrounded exact percentages (Obtained / Max × 100).</span>
          </div>
        </div>
        <div class="action-group">
          <select id="grading-scale-select" class="select-compact" aria-label="Select grading scale">
            ${scales
              .map(
                (gs) =>
                  `<option value="${gs.id}" ${gs.id === activeScale?.id ? 'selected' : ''}>${escapeHtml(gs.name)}${gs.isDefault ? ' (Default)' : ''}</option>`
              )
              .join('')}
          </select>
          <button type="button" class="btn btn-secondary btn-sm" id="add-scale-btn">New Class Scale</button>
        </div>
      </div>

      ${
        activeScale
          ? `
      <div class="form-grid-2" style="margin-bottom:16px;">
        <div class="field">
          <label for="gs-name">Scale Name</label>
          <input type="text" id="gs-name" value="${escapeHtml(activeScale.name)}" />
        </div>
        <div class="field">
          <label>Specific Class Overrides (leave unchecked for default scale)</label>
          <div style="display:flex;flex-wrap:wrap;gap:10px 14px;padding:4px 0;">
            ${sortedClasses
              .map(
                (c) => `
              <label class="checkbox-row" style="padding:0;">
                <input type="checkbox" class="gs-class-chk" value="${c.id}" ${(activeScale.classIds || []).includes(c.id) ? 'checked' : ''} />
                <span>${escapeHtml(c.name)}</span>
              </label>`
              )
              .join('')}
          </div>
        </div>
      </div>

      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th style="width:76px;">Order</th>
              <th style="width:110px;">Grade</th>
              <th style="width:140px;">Min %</th>
              <th style="width:140px;">Max %</th>
              <th>Description / Remark</th>
              <th class="num" style="width:90px;">Action</th>
            </tr>
          </thead>
          <tbody id="grade-bands-tbody">
            ${sortByOrder(activeScale.bands)
              .map(
                (b, i) => `
              <tr data-band-row="${i}">
                <td><input type="number" class="gb-order" value="${b.order}" min="1" style="width:62px;" /></td>
                <td><input type="text" class="gb-grade text-mono" value="${escapeHtml(b.grade)}" style="width:88px;font-weight:700;" /></td>
                <td><input type="number" class="gb-min text-mono" value="${b.minPercent}" min="0" max="100" step="0.01" /></td>
                <td><input type="number" class="gb-max text-mono" value="${b.maxPercent}" min="0" max="100" step="0.01" /></td>
                <td><input type="text" class="gb-desc" value="${escapeHtml(b.description || '')}" placeholder="Optional descriptor" /></td>
                <td class="num"><button type="button" class="btn btn-ghost btn-xs gb-remove">Remove</button></td>
              </tr>`
              )
              .join('')}
          </tbody>
        </table>
      </div>

      <div style="display:flex;justify-content:space-between;align-items:center;margin-top:14px;gap:12px;flex-wrap:wrap;">
        <div class="action-group">
          <button type="button" class="btn btn-secondary btn-sm" id="add-grade-band-btn">Add Grade Row</button>
          ${
            !activeScale.isDefault
              ? `<button type="button" class="btn btn-ghost btn-sm" id="delete-scale-btn">Delete This Scale</button>`
              : ''
          }
        </div>
        <button type="button" class="btn btn-primary btn-sm" id="save-grade-scale-btn">Save Grading Scale</button>
      </div>
      `
          : ''
      }
    </section>

    <section class="panel">
      <div class="panel-header">
        <h3 class="panel-title">Optional Pass / Fail Criteria Rule</h3>
      </div>
      <p class="text-muted" style="margin:0 0 12px;font-size:13px;">
        By default, the system does not assume pass/fail status automatically. Enable this only if your school requires a minimum percentage pass rule on consolidated sheets.
      </p>
      <div class="toolbar" style="border-bottom:none;padding-bottom:0;margin-bottom:0;">
        <label class="checkbox-row">
          <input type="checkbox" id="pass-rule-enabled" ${settings?.passRuleEnabled ? 'checked' : ''} />
          <span>Enable configurable minimum percentage pass rule</span>
        </label>
        <div class="field" style="width:170px;">
          <label for="pass-pct-input">Minimum Pass %</label>
          <input type="number" id="pass-pct-input" min="0" max="100" step="0.5" value="${settings?.passPercentage ?? 33}" />
        </div>
        <div class="toolbar-spacer"></div>
        <button type="button" class="btn btn-secondary btn-sm" id="save-pass-rule-btn">Save Pass Rule</button>
      </div>
    </section>
  `;

  container.querySelector('#grading-scale-select')?.addEventListener('change', (e) => {
    container.dataset.selectedScaleId = e.target.value;
    renderGradingTab(container);
  });

  const bindRemoveRow = () => {
    container.querySelectorAll('.gb-remove').forEach((btn) => {
      btn.onclick = () => btn.closest('tr')?.remove();
    });
  };
  bindRemoveRow();

  container.querySelector('#add-grade-band-btn')?.addEventListener('click', () => {
    const tbody = container.querySelector('#grade-bands-tbody');
    const nextOrder = tbody.querySelectorAll('tr').length + 1;
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td><input type="number" class="gb-order" value="${nextOrder}" min="1" style="width:62px;" /></td>
      <td><input type="text" class="gb-grade text-mono" value="" style="width:88px;font-weight:700;" /></td>
      <td><input type="number" class="gb-min text-mono" value="0" min="0" max="100" step="0.01" /></td>
      <td><input type="number" class="gb-max text-mono" value="0" min="0" max="100" step="0.01" /></td>
      <td><input type="text" class="gb-desc" value="" placeholder="Optional descriptor" /></td>
      <td class="num"><button type="button" class="btn btn-ghost btn-xs gb-remove">Remove</button></td>
    `;
    tbody.appendChild(tr);
    bindRemoveRow();
  });

  const collectAndSaveScale = async (markConfirmed = true) => {
    if (!activeScale) return;
    const name = container.querySelector('#gs-name').value.trim() || activeScale.name;
    const classIds = Array.from(container.querySelectorAll('.gs-class-chk:checked')).map((c) => c.value);
    const rows = Array.from(container.querySelectorAll('#grade-bands-tbody tr'));
    const bands = rows.map((tr, i) => ({
      order: Number(tr.querySelector('.gb-order').value) || i + 1,
      grade: tr.querySelector('.gb-grade').value.trim(),
      minPercent: Number(tr.querySelector('.gb-min').value),
      maxPercent: Number(tr.querySelector('.gb-max').value),
      description: tr.querySelector('.gb-desc').value.trim(),
    }));
    const errors = validateGradingBands(bands);
    if (errors.length > 0) {
      showToast(errors[0], 'error', 5000);
      return;
    }
    await put('gradingScales', {
      ...activeScale,
      name,
      classIds,
      bands,
      confirmedByAdmin: markConfirmed ? true : activeScale.confirmedByAdmin,
    });
    showToast('Grading scale saved and confirmed.', 'success');
    renderGradingTab(container);
  };

  container.querySelector('#save-grade-scale-btn')?.addEventListener('click', () => collectAndSaveScale(true));
  container.querySelector('#confirm-grade-scale-btn')?.addEventListener('click', () => collectAndSaveScale(true));

  container.querySelector('#add-scale-btn')?.addEventListener('click', () => {
    showModal({
      title: 'Create Class-Specific Grading Scale',
      size: 'sm',
      bodyHtml: `
        <form id="new-scale-form" class="field">
          <label for="new-scale-name">Scale Name *</label>
          <input type="text" id="new-scale-name" required placeholder="e.g., Pre-Primary Grading Scale" />
        </form>
      `,
      footerHtml: `
        <button type="button" class="btn btn-secondary" id="ns-cancel">Cancel</button>
        <button type="submit" form="new-scale-form" class="btn btn-primary">Create Scale</button>
      `,
      onMount: (dialog) => {
        dialog.querySelector('#ns-cancel')?.addEventListener('click', closeModal);
        dialog.querySelector('#new-scale-form')?.addEventListener('submit', async (e) => {
          e.preventDefault();
          const name = dialog.querySelector('#new-scale-name').value.trim();
          if (!name) return;
          const newId = uid('gs');
          await put('gradingScales', {
            id: newId,
            name,
            isDefault: false,
            classIds: [],
            confirmedByAdmin: true,
            bands: activeScale ? activeScale.bands.map((b) => ({ ...b })) : [],
          });
          container.dataset.selectedScaleId = newId;
          closeModal();
          showToast(`Created grading scale "${name}".`, 'success');
          renderGradingTab(container);
        });
      },
    });
  });

  container.querySelector('#delete-scale-btn')?.addEventListener('click', async () => {
    if (!activeScale || activeScale.isDefault) return;
    const ok = await confirmDialog({
      title: 'Delete Grading Scale',
      message: `Delete grading scale "${activeScale.name}"? Classes using it will fall back to the default scale.`,
      confirmLabel: 'Delete',
      danger: true,
    });
    if (!ok) return;
    await deleteByKey('gradingScales', activeScale.id);
    container.dataset.selectedScaleId = '';
    showToast('Grading scale deleted.', 'success');
    renderGradingTab(container);
  });

  container.querySelector('#save-pass-rule-btn')?.addEventListener('click', async () => {
    const enabled = container.querySelector('#pass-rule-enabled').checked;
    const pct = Math.max(0, Math.min(100, Number(container.querySelector('#pass-pct-input').value) || 0));
    await put('schoolSettings', {
      ...(settings || { id: 'default' }),
      passRuleEnabled: enabled,
      passPercentage: pct,
    });
    showToast('Pass/fail configuration saved.', 'success');
  });
}
