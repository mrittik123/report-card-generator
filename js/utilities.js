// Shared pure-JS utilities: formatting, escaping, crypto SHA-256, modal, toast, downloads

export function escapeHtml(value) {
  if (value === null || value === undefined) return '';
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function uid(prefix = 'id') {
  const rand = Math.random().toString(36).slice(2, 8);
  const ts = Date.now().toString(36);
  return `${prefix}_${ts}_${rand}`;
}

export function todayISO() {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

export function formatDate(isoStr) {
  if (!isoStr) return '—';
  const d = new Date(isoStr);
  if (Number.isNaN(d.getTime())) return String(isoStr);
  return d.toLocaleDateString('en-IN', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  });
}

export function formatDateTime(isoStr) {
  if (!isoStr) return 'Never';
  const d = new Date(isoStr);
  if (Number.isNaN(d.getTime())) return String(isoStr);
  return d.toLocaleString('en-IN', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });
}

export function roundNumber(val, decimals = 2) {
  if (val === null || val === undefined || Number.isNaN(Number(val))) return 0;
  const factor = Math.pow(10, decimals);
  return Math.round((Number(val) + Number.EPSILON) * factor) / factor;
}

export function formatPercent(val, decimals = 2) {
  if (val === null || val === undefined || Number.isNaN(Number(val))) return '—';
  return `${roundNumber(val, decimals).toFixed(decimals)}%`;
}

export function formatMarkNumber(val) {
  if (val === null || val === undefined || val === '') return '';
  const n = Number(val);
  if (Number.isNaN(n)) return '';
  return Number.isInteger(n) ? String(n) : String(roundNumber(n, 2));
}

export function sortByOrder(list) {
  return [...list].sort((a, b) => {
    const oa = a.order ?? 9999;
    const ob = b.order ?? 9999;
    if (oa !== ob) return oa - ob;
    return String(a.name || '').localeCompare(String(b.name || ''));
  });
}

export function sortEnrollmentsByRoll(enrollments) {
  return [...enrollments].sort((a, b) => {
    const ra = Number(a.rollNumber);
    const rb = Number(b.rollNumber);
    if (!Number.isNaN(ra) && !Number.isNaN(rb) && ra !== rb) return ra - rb;
    return String(a.rollNumber || '').localeCompare(String(b.rollNumber || ''), undefined, {
      numeric: true,
    });
  });
}

/**
 * Parses a marks entry cell (manual input or Excel import).
 * Distinguishes:
 * - '' / null / undefined -> { status: 'not_entered', marks: null }
 * - 'AB' / 'ABSENT' -> { status: 'absent', marks: null }
 * - 'EX' / 'EXEMPTED' -> { status: 'exempted', marks: null }
 * - numeric (including 0) -> { status: 'entered', marks: Number }
 * - invalid -> { status: 'invalid', marks: null, error: string }
 */
export function parseMarkInput(raw, maxMarks) {
  if (raw === null || raw === undefined) {
    return { status: 'not_entered', marks: null };
  }
  const str = String(raw).trim();
  if (str === '' || str === '-' || str === '—') {
    return { status: 'not_entered', marks: null };
  }
  const upper = str.toUpperCase();
  if (upper === 'AB' || upper === 'ABS' || upper === 'ABSENT') {
    return { status: 'absent', marks: null };
  }
  if (upper === 'EX' || upper === 'EXEMPT' || upper === 'EXEMPTED') {
    return { status: 'exempted', marks: null };
  }
  const num = Number(str);
  if (Number.isNaN(num) || !Number.isFinite(num)) {
    return { status: 'invalid', marks: null, error: `Invalid mark "${str}" (use number, AB, EX, or blank)` };
  }
  if (num < 0) {
    return { status: 'invalid', marks: null, error: `Negative mark (${num}) is not allowed` };
  }
  if (maxMarks !== undefined && maxMarks !== null && num > Number(maxMarks)) {
    return {
      status: 'invalid',
      marks: null,
      error: `Marks (${num}) exceed maximum marks (${maxMarks})`,
    };
  }
  return { status: 'entered', marks: roundNumber(num, 2) };
}

export function displayMarkCell(record) {
  if (!record || record.status === 'not_entered') return '';
  if (record.status === 'absent') return 'AB';
  if (record.status === 'exempted') return 'EX';
  if (record.status === 'entered' && record.marks !== null && record.marks !== undefined) {
    return formatMarkNumber(record.marks);
  }
  return '';
}

export function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }, 300);
}

export function fileToDataUrl(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(new Error('Failed to read file'));
    reader.readAsDataURL(file);
  });
}

export function dataUrlToUint8Array(dataUrl) {
  if (!dataUrl || !dataUrl.includes(',')) return { bytes: new Uint8Array(0), ext: 'png', mime: 'image/png' };
  const [header, base64] = dataUrl.split(',');
  const mimeMatch = header.match(/data:([^;]+);base64/i);
  const mime = mimeMatch ? mimeMatch[1] : 'image/png';
  const ext = mime.includes('jpeg') || mime.includes('jpg') ? 'jpg' : mime.includes('svg') ? 'svg' : 'png';
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return { bytes, ext, mime };
}

export function uint8ArrayToDataUrl(bytes, mime = 'image/png') {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return `data:${mime};base64,${btoa(binary)}`;
}

export async function sha256Hex(data) {
  let buffer;
  if (typeof data === 'string') {
    buffer = new TextEncoder().encode(data);
  } else if (data instanceof Uint8Array) {
    buffer = data;
  } else if (data instanceof ArrayBuffer) {
    buffer = new Uint8Array(data);
  } else {
    buffer = new TextEncoder().encode(JSON.stringify(data));
  }
  const hashBuffer = await crypto.subtle.digest('SHA-256', buffer);
  const hashArray = Array.from(new Uint8Array(hashBuffer));
  return hashArray.map((b) => b.toString(16).padStart(2, '0')).join('');
}

export function debounce(fn, delay = 200) {
  let timer = null;
  return (...args) => {
    clearTimeout(timer);
    timer = setTimeout(() => fn(...args), delay);
  };
}

// Toast notifications
export function showToast(message, type = 'info', duration = 3800) {
  const container = document.getElementById('toast-container');
  if (!container) return;
  const toast = document.createElement('div');
  toast.className = `toast toast-${type}`;
  toast.setAttribute('role', 'status');
  const label = type === 'success' ? 'Success' : type === 'error' ? 'Error' : type === 'warning' ? 'Notice' : 'Info';
  toast.innerHTML = `<span class="toast-label">${escapeHtml(label)}</span><span class="toast-msg">${escapeHtml(message)}</span>`;
  container.appendChild(toast);
  requestAnimationFrame(() => toast.classList.add('show'));
  setTimeout(() => {
    toast.classList.remove('show');
    setTimeout(() => toast.remove(), 220);
  }, duration);
}

// Modal manager
export function showModal({ title, bodyHtml, footerHtml = '', size = 'md', onMount = null }) {
  const root = document.getElementById('modal-root');
  if (!root) return;
  root.innerHTML = `
    <div class="modal-backdrop" id="active-modal-backdrop">
      <div class="modal-dialog modal-${size}" role="dialog" aria-modal="true" aria-labelledby="modal-title-text">
        <div class="modal-header">
          <h2 id="modal-title-text" class="modal-title">${escapeHtml(title)}</h2>
          <button type="button" class="btn-icon" id="modal-close-btn" aria-label="Close modal">&times;</button>
        </div>
        <div class="modal-body">${bodyHtml}</div>
        ${footerHtml ? `<div class="modal-footer">${footerHtml}</div>` : ''}
      </div>
    </div>
  `;
  const close = () => closeModal();
  root.querySelector('#modal-close-btn')?.addEventListener('click', close);
  root.querySelector('#active-modal-backdrop')?.addEventListener('click', (e) => {
    if (e.target.id === 'active-modal-backdrop') close();
  });
  const escHandler = (e) => {
    if (e.key === 'Escape') {
      document.removeEventListener('keydown', escHandler);
      close();
    }
  };
  document.addEventListener('keydown', escHandler);
  if (typeof onMount === 'function') {
    onMount(root.querySelector('.modal-dialog'));
  }
}

export function closeModal() {
  const root = document.getElementById('modal-root');
  if (root) root.innerHTML = '';
}

export function confirmDialog({ title, message, confirmLabel = 'Confirm', cancelLabel = 'Cancel', danger = false }) {
  return new Promise((resolve) => {
    showModal({
      title,
      size: 'sm',
      bodyHtml: `<p class="text-body">${escapeHtml(message)}</p>`,
      footerHtml: `
        <button type="button" class="btn btn-secondary" id="confirm-cancel-btn">${escapeHtml(cancelLabel)}</button>
        <button type="button" class="btn ${danger ? 'btn-danger' : 'btn-primary'}" id="confirm-ok-btn">${escapeHtml(confirmLabel)}</button>
      `,
      onMount: (dialog) => {
        dialog.querySelector('#confirm-cancel-btn')?.addEventListener('click', () => {
          closeModal();
          resolve(false);
        });
        dialog.querySelector('#confirm-ok-btn')?.addEventListener('click', () => {
          closeModal();
          resolve(true);
        });
      },
    });
  });
}

export function sanitizeFilename(name) {
  return String(name || 'file')
    .trim()
    .replace(/[^a-zA-Z0-9._-]+/g, '_')
    .replace(/^_+|_+$/g, '');
}
