// Main Pure Vanilla JS Application Entry Point — Sister Nivedita Model School Report Card Generator
import { registerSW } from 'virtual:pwa-register';
import {
  getAll,
  getByKey,
  getMetadata,
  logError,
  put,
  seedInitialDataIfNeeded,
  setMetadata,
} from './database.js';
import { renderStudentsModule } from './students.js';
import { renderAcademicsModule } from './academics.js';
import { renderFormatsAndGradingModule } from './report_formats.js';
import { renderExcelImportModule } from './excel_import.js';
import { renderMarksModule } from './marks.js';
import { renderConsolidatedModule } from './results.js';
import { renderReportCardModule } from './pdf_generator.js';
import { exportCompleteBackup } from './backup.js';
import { renderBackupModule } from './restore.js';
import {
  closeModal,
  escapeHtml,
  fileToDataUrl,
  formatDateTime,
  showModal,
  showToast,
  sortByOrder,
} from './utilities.js';

const ROUTE_TITLES = {
  dashboard: 'Dashboard',
  students: 'Student Master',
  academics: 'Academic Setup',
  formats: 'Formats & Grading',
  excel_import: 'Excel Templates & Import',
  marks: 'Marks & Attendance Entry',
  consolidated: 'Consolidated Marks Sheet',
  report_cards: 'Report Card Generator',
  backup: 'Backup & Restore',
  settings: 'School Settings',
};

const appContext = {
  route: 'dashboard',
  activeSessionId: 'sess_2026_2027',
  navigate: (route) => navigateTo(route),
  refreshGlobalBar: () => syncGlobalHeader(),
};

let deferredInstallPrompt = null;

async function bootstrap() {
  initOfflineAndPwa();
  bindShellControls();

  try {
    await seedInitialDataIfNeeded();
    const savedSession = await getMetadata('activeSessionId', null);
    const sessions = sortByOrder(await getAll('academicSessions'));
    if (savedSession && sessions.some((s) => s.id === savedSession)) {
      appContext.activeSessionId = savedSession;
    } else {
      const active = sessions.find((s) => s.isActive) || sessions[0];
      appContext.activeSessionId = active?.id || '';
    }
    await syncGlobalHeader();
    await navigateTo('dashboard');
  } catch (err) {
    await logError('bootstrap', err);
    const main = document.getElementById('main-content');
    if (main) {
      main.innerHTML = `
        <div class="notice notice-danger" style="display:block;">
          <strong>Database Initialization Error:</strong> ${escapeHtml(err.message)}
          <div style="margin-top:8px;">Ensure this application is opened over localhost or HTTPS so IndexedDB storage is enabled.</div>
        </div>
      `;
    }
  }
}

function initOfflineAndPwa() {
  try {
    registerSW({
      immediate: true,
      onOfflineReady() {
        showToast('Offline cache ready — application works without internet.', 'info', 3000);
      },
    });
  } catch (_) {
    // Graceful no-op if SW registration is unavailable in restricted preview contexts
  }

  // Connectivity indicator
  const banner = document.getElementById('offline-banner');
  const syncOnline = () => {
    if (!banner) return;
    banner.classList.toggle('hidden', navigator.onLine);
  };
  window.addEventListener('online', syncOnline);
  window.addEventListener('offline', syncOnline);
  syncOnline();

  // In-App PWA Install Prompt
  const installBtn = document.getElementById('pwa-install-btn');
  const isStandalone =
    window.matchMedia('(display-mode: standalone)').matches ||
    window.navigator.standalone === true;
  const isIOS = /iphone|ipad|ipod/.test(window.navigator.userAgent.toLowerCase());

  if (installBtn && !isStandalone) {
    if (isIOS) {
      installBtn.textContent = 'Install on iOS';
      installBtn.classList.remove('hidden');
      installBtn.addEventListener('click', () => {
        showModal({
          title: 'Install on iPhone / iPad',
          size: 'sm',
          bodyHtml: `
            <p class="text-body">1. Tap the <strong>Share</strong> button in the Safari toolbar.</p>
            <p class="text-body">2. Scroll down and tap <strong>Add to Home Screen</strong>.</p>
          `,
          footerHtml: `<button type="button" class="btn btn-primary btn-sm" id="ios-close-btn">Close</button>`,
          onMount: (d) => d.querySelector('#ios-close-btn')?.addEventListener('click', closeModal),
        });
      });
    }

    window.addEventListener('beforeinstallprompt', (e) => {
      e.preventDefault();
      deferredInstallPrompt = e;
      installBtn.textContent = 'Install Offline App';
      installBtn.classList.remove('hidden');
    });

    installBtn.addEventListener('click', async () => {
      if (!deferredInstallPrompt) return;
      await deferredInstallPrompt.prompt();
      const { outcome } = await deferredInstallPrompt.userChoice;
      if (outcome === 'accepted') {
        installBtn.classList.add('hidden');
        deferredInstallPrompt = null;
        showToast('Application installed for offline desktop use.', 'success');
      }
    });

    window.addEventListener('appinstalled', () => {
      installBtn.classList.add('hidden');
      deferredInstallPrompt = null;
    });
  }
}

function bindShellControls() {
  const sidebar = document.getElementById('sidebar');
  const overlay = document.getElementById('sidebar-overlay');
  const closeSidebar = () => {
    sidebar?.classList.remove('open');
    overlay?.classList.add('hidden');
  };

  document.getElementById('sidebar-toggle-btn')?.addEventListener('click', () => {
    sidebar?.classList.add('open');
    overlay?.classList.remove('hidden');
  });
  document.getElementById('sidebar-close-btn')?.addEventListener('click', closeSidebar);
  overlay?.addEventListener('click', closeSidebar);

  document.querySelectorAll('#sidebar-nav .nav-item').forEach((btn) => {
    btn.addEventListener('click', () => {
      closeSidebar();
      navigateTo(btn.dataset.route);
    });
  });

  document.getElementById('global-session-select')?.addEventListener('change', async (e) => {
    appContext.activeSessionId = e.target.value;
    await setMetadata('activeSessionId', appContext.activeSessionId);
    showToast('Switched active academic session.', 'info', 2200);
    await navigateTo(appContext.route);
  });

  document.getElementById('topbar-quick-backup')?.addEventListener('click', async () => {
    await exportCompleteBackup('manual');
    if (appContext.route === 'dashboard' || appContext.route === 'backup') {
      await navigateTo(appContext.route);
    }
  });
}

async function syncGlobalHeader() {
  const [sessions, settings] = await Promise.all([
    getAll('academicSessions'),
    getByKey('schoolSettings', 'default'),
  ]);
  const sorted = sortByOrder(sessions);
  const select = document.getElementById('global-session-select');
  if (select) {
    select.innerHTML = sorted
      .map(
        (s) =>
          `<option value="${s.id}" ${s.id === appContext.activeSessionId ? 'selected' : ''}>${escapeHtml(s.name)}</option>`
      )
      .join('');
  }
  const logoImg = document.getElementById('sidebar-logo-img');
  if (logoImg && settings?.logoDataUrl) {
    logoImg.src = settings.logoDataUrl;
  } else if (logoImg) {
    logoImg.src = '/assets/logo.svg';
  }
}

async function navigateTo(route) {
  appContext.route = route;
  document.querySelectorAll('#sidebar-nav .nav-item').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.route === route);
  });
  const titleEl = document.getElementById('topbar-page-title');
  if (titleEl) titleEl.textContent = ROUTE_TITLES[route] || 'Dashboard';

  const main = document.getElementById('main-content');
  if (!main) return;

  try {
    if (route === 'dashboard') {
      await renderDashboard(main);
    } else if (route === 'students') {
      await renderStudentsModule(main, appContext);
    } else if (route === 'academics') {
      await renderAcademicsModule(main, appContext);
    } else if (route === 'formats') {
      await renderFormatsAndGradingModule(main);
    } else if (route === 'excel_import') {
      await renderExcelImportModule(main, appContext);
    } else if (route === 'marks') {
      await renderMarksModule(main, appContext);
    } else if (route === 'consolidated') {
      await renderConsolidatedModule(main, appContext);
    } else if (route === 'report_cards') {
      await renderReportCardModule(main, appContext);
    } else if (route === 'backup') {
      await renderBackupModule(main, appContext);
    } else if (route === 'settings') {
      await renderSchoolSettings(main);
    }
  } catch (err) {
    await logError(`route:${route}`, err);
    main.innerHTML = `
      <div class="notice notice-danger" style="display:block;">
        <strong>Error loading ${escapeHtml(ROUTE_TITLES[route] || route)}:</strong> ${escapeHtml(err.message)}
      </div>
    `;
  }
}

// Module A: Dashboard
async function renderDashboard(container) {
  const [
    sessions,
    classes,
    sections,
    enrollments,
    marks,
    importHistory,
    settings,
    lastBackupDate,
    reportCardsGenerated,
  ] = await Promise.all([
    getAll('academicSessions'),
    getAll('classes'),
    getAll('sections'),
    getAll('enrollments'),
    getAll('studentMarks'),
    getAll('importHistory'),
    getByKey('schoolSettings', 'default'),
    getMetadata('lastBackupDate', null),
    getMetadata('reportCardsGenerated', 0),
  ]);

  const activeSession = sessions.find((s) => s.id === appContext.activeSessionId) || sessions[0];
  const sessionEnrollments = enrollments.filter((e) => e.sessionId === appContext.activeSessionId);
  const sessionMarks = marks.filter(
    (m) => m.sessionId === appContext.activeSessionId && m.status !== 'not_entered'
  );
  const sortedClasses = sortByOrder(classes);

  // Backup reminder check
  const reminderDays = settings?.backupReminderDays ?? 7;
  let backupOverdue = false;
  if (!lastBackupDate) {
    backupOverdue = sessionEnrollments.length > 0;
  } else {
    const diffDays = (Date.now() - new Date(lastBackupDate).getTime()) / (1000 * 60 * 60 * 24);
    backupOverdue = diffDays >= reminderDays;
  }

  // Class-wise breakdown
  const classRows = sortedClasses.map((cls) => {
    const clsSecs = sections.filter((s) => s.classId === cls.id);
    const clsEnr = sessionEnrollments.filter((e) => e.classId === cls.id);
    const clsMarksCount = sessionMarks.filter((m) => m.classId === cls.id).length;
    return {
      cls,
      sectionCount: clsSecs.length,
      studentCount: clsEnr.length,
      marksCount: clsMarksCount,
    };
  });

  container.innerHTML = `
    <div class="page-header">
      <div>
        <h1 class="page-title">${escapeHtml(settings?.schoolName || 'Sister Nivedita Model School')}</h1>
        <p class="page-subtitle">
          Academic Session ${escapeHtml(activeSession?.name || '—')} · Offline Report Card Administration Office
        </p>
      </div>
      <div class="page-actions">
        <button type="button" class="btn btn-secondary btn-sm" data-go="excel_import">Import Marks Excel</button>
        <button type="button" class="btn btn-primary btn-sm" data-go="report_cards">Generate Report Cards</button>
      </div>
    </div>

    ${
      backupOverdue
        ? `<div class="notice notice-warning">
             <div>
               <strong>Backup Reminder:</strong> ${
                 lastBackupDate
                   ? `Last backup was taken on ${formatDateTime(lastBackupDate)}.`
                   : 'No complete ZIP backup has been exported yet.'
               } Export a portable backup regularly to protect office records.
             </div>
             <button type="button" class="btn btn-primary btn-xs" id="dash-backup-now">Export Backup Now</button>
           </div>`
        : ''
    }

    <div class="grid-4" style="margin-bottom:20px;">
      <div class="stat-card">
        <span class="stat-label">Current Academic Session</span>
        <span class="stat-value" style="font-size:20px;">${escapeHtml(activeSession?.name || '—')}</span>
        <span class="stat-meta">${sessions.length} configured session(s)</span>
      </div>
      <div class="stat-card">
        <span class="stat-label">Enrolled Students</span>
        <span class="stat-value">${sessionEnrollments.length}</span>
        <span class="stat-meta">${classes.length} classes · ${sections.length} sections</span>
      </div>
      <div class="stat-card">
        <span class="stat-label">Marks &amp; Imports</span>
        <span class="stat-value">${sessionMarks.length}</span>
        <span class="stat-meta">${importHistory.length} Excel import(s) logged</span>
      </div>
      <div class="stat-card">
        <span class="stat-label">Report Cards &amp; Backup</span>
        <span class="stat-value">${reportCardsGenerated}</span>
        <span class="stat-meta">Last backup: ${formatDateTime(lastBackupDate)}</span>
      </div>
    </div>

    <div class="grid-2">
      <section class="panel" style="margin-bottom:0;">
        <div class="panel-header">
          <h3 class="panel-title">Class-Wise Student &amp; Marks Status</h3>
          <button type="button" class="btn btn-ghost btn-xs" data-go="consolidated">Open Consolidated Sheet</button>
        </div>
        <div class="table-wrap">
          <table class="data-table">
            <thead>
              <tr>
                <th>Class</th>
                <th class="num">Sections</th>
                <th class="num">Students</th>
                <th class="num">Marks Entries</th>
                <th>Status</th>
              </tr>
            </thead>
            <tbody>
              ${classRows
                .map(
                  (r) => `
                <tr>
                  <td><strong>${escapeHtml(r.cls.name)}</strong></td>
                  <td class="num text-mono">${r.sectionCount}</td>
                  <td class="num text-mono">${r.studentCount}</td>
                  <td class="num text-mono">${r.marksCount}</td>
                  <td>
                    <span class="status-text ${r.studentCount === 0 ? 'status-neutral' : r.marksCount > 0 ? 'status-ok' : 'status-warn'}">
                      ${r.studentCount === 0 ? 'No students' : r.marksCount > 0 ? 'Marks recorded' : 'Pending marks'}
                    </span>
                  </td>
                </tr>`
                )
                .join('')}
            </tbody>
          </table>
        </div>
      </section>

      <section class="panel" style="margin-bottom:0;">
        <div class="panel-header">
          <h3 class="panel-title">Office Shortcuts</h3>
        </div>
        <div class="shortcut-grid" style="grid-template-columns:repeat(2, minmax(0, 1fr));">
          <button type="button" class="shortcut-item" data-go="students">
            <span class="shortcut-title">Student Management</span>
            <span class="shortcut-desc">Add, search, import, export &amp; promote students</span>
          </button>
          <button type="button" class="shortcut-item" data-go="academics">
            <span class="shortcut-title">Academic Setup</span>
            <span class="shortcut-desc">Sessions, classes, subjects, terms &amp; components</span>
          </button>
          <button type="button" class="shortcut-item" data-go="excel_import">
            <span class="shortcut-title">Excel Templates &amp; Import</span>
            <span class="shortcut-desc">Download class templates &amp; validate uploads</span>
          </button>
          <button type="button" class="shortcut-item" data-go="marks">
            <span class="shortcut-title">Marks Management</span>
            <span class="shortcut-desc">Manual marks grid, Co-Scholastic &amp; Attendance</span>
          </button>
          <button type="button" class="shortcut-item" data-go="report_cards">
            <span class="shortcut-title">Report Card Generation</span>
            <span class="shortcut-desc">Preview, Individual, Merged PDF &amp; ZIP export</span>
          </button>
          <button type="button" class="shortcut-item" data-go="backup">
            <span class="shortcut-title">Backup &amp; Restore</span>
            <span class="shortcut-desc">Export &amp; verify SHA-256 portable ZIP backups</span>
          </button>
        </div>
      </section>
    </div>
  `;

  container.querySelectorAll('[data-go]').forEach((btn) => {
    btn.addEventListener('click', () => navigateTo(btn.dataset.go));
  });
  container.querySelector('#dash-backup-now')?.addEventListener('click', async () => {
    await exportCompleteBackup('manual');
    renderDashboard(container);
  });
}

// School Profile, Logo & Signature Settings
async function renderSchoolSettings(container) {
  const settings = (await getByKey('schoolSettings', 'default')) || { id: 'default' };

  let logoDataUrl = settings.logoDataUrl || '';
  let teacherSigDataUrl = settings.classTeacherSignatureDataUrl || '';
  let principalSigDataUrl = settings.principalSignatureDataUrl || '';

  container.innerHTML = `
    <div class="page-header">
      <div>
        <h1 class="page-title">School Settings</h1>
        <p class="page-subtitle">Edit Sister Nivedita Model School header information, logo, and report card signature assets.</p>
      </div>
    </div>

    <form id="school-settings-form">
      <section class="panel">
        <div class="panel-header">
          <h3 class="panel-title">School Identity &amp; Report Card Header</h3>
        </div>
        <div class="form-grid-2">
          <div class="field" style="grid-column:span 2;">
            <label for="set-school-name">School Name *</label>
            <input type="text" id="set-school-name" required value="${escapeHtml(settings.schoolName || '')}" />
          </div>
          <div class="field" style="grid-column:span 2;">
            <label for="set-school-addr">School Address</label>
            <input type="text" id="set-school-addr" value="${escapeHtml(settings.schoolAddress || '')}" />
          </div>
          <div class="field">
            <label for="set-mobile">Mobile / Phone Number</label>
            <input type="tel" id="set-mobile" value="${escapeHtml(settings.mobileNumber || '')}" />
          </div>
          <div class="field">
            <label for="set-email">Email Address</label>
            <input type="email" id="set-email" value="${escapeHtml(settings.emailAddress || '')}" />
          </div>
          <div class="field">
            <label for="set-rc-title">Report Card Banner Title</label>
            <input type="text" id="set-rc-title" value="${escapeHtml(settings.reportCardTitle || 'PROGRESS REPORT CARD')}" />
          </div>
          <div class="field">
            <label for="set-school-name-size">School Name Font Size (pt, PDF Header)</label>
            <input type="number" id="set-school-name-size" min="12" max="24" step="0.5" value="${settings.schoolNameFontSize ?? 16.5}" />
          </div>
          <div class="field">
            <label for="set-backup-days">Backup Reminder Interval (Days)</label>
            <input type="number" id="set-backup-days" min="1" max="90" value="${settings.backupReminderDays ?? 7}" />
          </div>
          <div class="field">
            <label for="set-ct-label">Left Signature Label</label>
            <input type="text" id="set-ct-label" value="${escapeHtml(settings.classTeacherLabel || 'Class Teacher')}" />
          </div>
          <div class="field">
            <label for="set-pr-label">Right Signature Label</label>
            <input type="text" id="set-pr-label" value="${escapeHtml(settings.principalLabel || 'Principal')}" />
          </div>
        </div>
      </section>

      <section class="panel">
        <div class="panel-header">
          <h3 class="panel-title">School Logo &amp; Signature Images (Included in Backups)</h3>
        </div>
        <div class="grid-3">
          <div class="field">
            <label>School Logo (PNG / JPG)</label>
            <div class="asset-preview-box" id="prev-logo">
              <img src="${logoDataUrl || '/assets/logo.svg'}" alt="School Logo Preview" referrerpolicy="no-referrer" />
            </div>
            <input type="file" id="inp-logo" accept="image/png,image/jpeg" />
            <button type="button" class="btn btn-ghost btn-xs" id="clr-logo" style="align-self:flex-start;">Reset Default Crest</button>
          </div>
          <div class="field">
            <label>Class Teacher Signature (Optional)</label>
            <div class="asset-preview-box" id="prev-ct-sig">
              ${teacherSigDataUrl ? `<img src="${teacherSigDataUrl}" alt="Class Teacher Signature" referrerpolicy="no-referrer" />` : `<span class="text-muted">No signature image</span>`}
            </div>
            <input type="file" id="inp-ct-sig" accept="image/png,image/jpeg" />
            <button type="button" class="btn btn-ghost btn-xs" id="clr-ct-sig" style="align-self:flex-start;">Clear Signature</button>
          </div>
          <div class="field">
            <label>Principal Signature (Optional)</label>
            <div class="asset-preview-box" id="prev-pr-sig">
              ${principalSigDataUrl ? `<img src="${principalSigDataUrl}" alt="Principal Signature" referrerpolicy="no-referrer" />` : `<span class="text-muted">No signature image</span>`}
            </div>
            <input type="file" id="inp-pr-sig" accept="image/png,image/jpeg" />
            <button type="button" class="btn btn-ghost btn-xs" id="clr-pr-sig" style="align-self:flex-start;">Clear Signature</button>
          </div>
        </div>

        <div style="display:flex;justify-content:flex-end;margin-top:18px;">
          <button type="submit" class="btn btn-primary">Save School Settings</button>
        </div>
      </section>
    </form>
  `;

  const bindImagePicker = (inputId, previewId, clearId, defaultFallbackHtml, setter) => {
    const inp = container.querySelector(inputId);
    const prev = container.querySelector(previewId);
    inp?.addEventListener('change', async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      if (file.size > 1.5 * 1024 * 1024) {
        showToast('Image must be under 1.5 MB.', 'warning');
        return;
      }
      const dataUrl = await fileToDataUrl(file);
      setter(dataUrl);
      if (prev) prev.innerHTML = `<img src="${dataUrl}" alt="Preview" referrerpolicy="no-referrer" />`;
    });
    container.querySelector(clearId)?.addEventListener('click', () => {
      setter('');
      if (inp) inp.value = '';
      if (prev) prev.innerHTML = defaultFallbackHtml;
    });
  };

  bindImagePicker(
    '#inp-logo',
    '#prev-logo',
    '#clr-logo',
    `<img src="/assets/logo.svg" alt="Default School Crest" referrerpolicy="no-referrer" />`,
    (v) => (logoDataUrl = v)
  );
  bindImagePicker(
    '#inp-ct-sig',
    '#prev-ct-sig',
    '#clr-ct-sig',
    `<span class="text-muted">No signature image</span>`,
    (v) => (teacherSigDataUrl = v)
  );
  bindImagePicker(
    '#inp-pr-sig',
    '#prev-pr-sig',
    '#clr-pr-sig',
    `<span class="text-muted">No signature image</span>`,
    (v) => (principalSigDataUrl = v)
  );

  container.querySelector('#school-settings-form')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const updated = {
      ...settings,
      id: 'default',
      schoolName: container.querySelector('#set-school-name').value.trim(),
      schoolAddress: container.querySelector('#set-school-addr').value.trim(),
      mobileNumber: container.querySelector('#set-mobile').value.trim(),
      emailAddress: container.querySelector('#set-email').value.trim(),
      reportCardTitle: container.querySelector('#set-rc-title').value.trim(),
      schoolNameFontSize: Math.min(24, Math.max(12, Number(container.querySelector('#set-school-name-size').value) || 16.5)),
      backupReminderDays: Math.max(1, Number(container.querySelector('#set-backup-days').value) || 7),
      classTeacherLabel: container.querySelector('#set-ct-label').value.trim() || 'Class Teacher',
      principalLabel: container.querySelector('#set-pr-label').value.trim() || 'Principal',
      logoDataUrl,
      classTeacherSignatureDataUrl: teacherSigDataUrl,
      principalSignatureDataUrl: principalSigDataUrl,
    };
    await put('schoolSettings', updated);
    await syncGlobalHeader();
    showToast('School settings saved.', 'success');
  });
}

bootstrap();
