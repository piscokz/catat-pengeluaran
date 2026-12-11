/**
 * KasHarian — Aplikasi Input Pengeluaran Harian × Google Spreadsheets
 * Vanilla ES Module tanpa build step.
 */

const STORAGE_CONFIG_KEY = 'kasharian_config_v1';
const STORAGE_DATA_KEY = 'kasharian_local_expenses_v1';
const THEME_STORAGE_KEY = 'color-scheme';
const REQUEST_TIMEOUT_MS = 15_000;

const DEFAULT_CONFIG = Object.freeze({
  webAppUrl: '',
  token: '',
  dailyBudget: 0,
});

const CATEGORIES = [
  'Makan & Minum',
  'Transportasi',
  'Belanja Harian',
  'Tagihan & Utilitas',
  'Kesehatan',
  'Hiburan',
  'Pendidikan',
  'Lainnya',
];

const state = {
  config: structuredClone(DEFAULT_CONFIG),
  items: [],
  filters: {
    month: '',
    category: 'ALL',
    method: 'ALL',
    query: '',
    sort: 'newest',
  },
  isSyncing: false,
  lastSyncedAt: 0,
  pendingDeleteItem: null,
  cachedGasCode: null,
  activeToasts: [],
};

/* ==========================================================================
   1. Conditional Polyfills (hanya dimuat jika fitur native tidak tersedia)
   ========================================================================== */

async function loadConditionalFeatures() {
  const tasks = [];

  if (typeof Temporal === 'undefined') {
    tasks.push(
      import('https://esm.sh/temporal-polyfill')
        .then((mod) => {
          if (mod?.Temporal) {
            globalThis.Temporal = mod.Temporal;
          }
        })
        .catch(() => {
          // Offline fallback ditangani oleh DateCal
        }),
    );
  }

  if (!('commandForElement' in HTMLButtonElement.prototype)) {
    tasks.push(
      import('https://esm.run/invokers-polyfill').catch(() => {
        attachManualInvokerFallback();
      }),
    );
  }

  if (!Object.hasOwn(HTMLElement.prototype, 'popover')) {
    tasks.push(
      import('https://unpkg.com/@oddbird/popover-polyfill@latest/dist/popover.min.js').catch(() => {
        // Fallback kelas :popover-open ditangani saat membuat toast
      }),
    );
  }

  if (!Object.hasOwn(HTMLElement.prototype, 'focusGroup')) {
    tasks.push(
      import('https://esm.sh/@microsoft/focusgroup-polyfill')
        .then((mod) => {
          if (typeof mod?.polyfill === 'function') {
            mod.polyfill();
          } else {
            attachManualTabKeyFallback();
          }
        })
        .catch(() => {
          attachManualTabKeyFallback();
        }),
    );
  }

  await Promise.allSettled(tasks);
  installClosedByFallback();
}

function attachManualTabKeyFallback() {
  const tablist = document.querySelector('.tablist');
  if (!tablist) return;
  tablist.setAttribute('role', 'tablist');
  const tabs = [...tablist.querySelectorAll('.tab-btn')];
  tabs.forEach((tab) => {
    tab.setAttribute('role', 'tab');
    const isSelected = tab.getAttribute('aria-selected') === 'true';
    tab.tabIndex = isSelected ? 0 : -1;
  });

  tablist.addEventListener('keydown', (event) => {
    const current = event.target.closest('.tab-btn');
    if (!current) return;
    const idx = tabs.indexOf(current);
    if (idx === -1) return;

    let nextIdx = null;
    if (event.key === 'ArrowRight') nextIdx = (idx + 1) % tabs.length;
    else if (event.key === 'ArrowLeft') nextIdx = (idx - 1 + tabs.length) % tabs.length;
    else if (event.key === 'Home') nextIdx = 0;
    else if (event.key === 'End') nextIdx = tabs.length - 1;
    else return;

    event.preventDefault();
    tabs.forEach((t, i) => {
      t.tabIndex = i === nextIdx ? 0 : -1;
    });
    tabs[nextIdx].focus();
  });
}

function attachManualInvokerFallback() {
  document.addEventListener('click', (event) => {
    const trigger = event.target.closest('button[commandfor][command]');
    if (!trigger) return;
    const targetId = trigger.getAttribute('commandfor');
    const command = trigger.getAttribute('command');
    const target = targetId ? document.getElementById(targetId) : null;
    if (!target) return;

    if (command === 'show-modal' && typeof target.showModal === 'function') {
      target.showModal();
    } else if (command === 'close' && typeof target.close === 'function') {
      target.close('');
    } else if (command === 'request-close') {
      if (typeof target.requestClose === 'function') target.requestClose();
      else if (typeof target.close === 'function') target.close('');
    }
  });
}

function installClosedByFallback() {
  if ('closedBy' in HTMLDialogElement.prototype) return;

  const outside = (event, dialog) => {
    const r = dialog.getBoundingClientRect();
    return (
      event.clientX < r.left ||
      event.clientX > r.right ||
      event.clientY < r.top ||
      event.clientY > r.bottom
    );
  };

  for (const dialog of document.querySelectorAll('dialog[closedby="any"]')) {
    let pressedOutside = false;
    dialog.addEventListener('pointerdown', (event) => {
      pressedOutside = outside(event, dialog);
    });
    dialog.addEventListener('pointerup', (event) => {
      if (pressedOutside && outside(event, dialog)) {
        dialog.close('');
      }
      pressedOutside = false;
    });
  }
}

/* ==========================================================================
   2. Location-Agnostic Calendar Helpers (Temporal API + safe local fallback)
   ========================================================================== */

const DateCal = {
  todayIso() {
    if (typeof Temporal !== 'undefined') {
      return Temporal.Now.plainDateISO().toString();
    }
    const now = new Date();
    const y = String(now.getFullYear());
    const m = String(now.getMonth() + 1).padStart(2, '0');
    const d = String(now.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  },

  currentYearMonth() {
    if (typeof Temporal !== 'undefined') {
      return Temporal.Now.plainDateISO().toPlainYearMonth().toString();
    }
    return this.todayIso().slice(0, 7);
  },

  lastNDaysIso(count) {
    const todayStr = this.todayIso();
    const out = [];
    if (typeof Temporal !== 'undefined') {
      const today = Temporal.PlainDate.from(todayStr);
      for (let offset = count - 1; offset >= 0; offset -= 1) {
        out.push(today.subtract({ days: offset }).toString());
      }
      return out;
    }

    const [y, m, d] = todayStr.split('-').map(Number);
    for (let offset = count - 1; offset >= 0; offset -= 1) {
      const probe = new Date(Date.UTC(y, m - 1, d - offset));
      const py = String(probe.getUTCFullYear());
      const pm = String(probe.getUTCMonth() + 1).padStart(2, '0');
      const pd = String(probe.getUTCDate()).padStart(2, '0');
      out.push(`${py}-${pm}-${pd}`);
    }
    return out;
  },

  daysInMonth(yearMonthStr) {
    if (!/^\d{4}-\d{2}$/.test(yearMonthStr)) return 30;
    if (typeof Temporal !== 'undefined') {
      return Temporal.PlainYearMonth.from(yearMonthStr).daysInMonth;
    }
    const [y, m] = yearMonthStr.split('-').map(Number);
    return new Date(Date.UTC(y, m, 0)).getUTCDate();
  },

  compareIsoDesc(a, b) {
    if (a === b) return 0;
    if (typeof Temporal !== 'undefined' && /^\d{4}-\d{2}-\d{2}$/.test(a) && /^\d{4}-\d{2}-\d{2}$/.test(b)) {
      return Temporal.PlainDate.compare(Temporal.PlainDate.from(b), Temporal.PlainDate.from(a));
    }
    return a < b ? 1 : -1;
  },

  formatDisplayDate(isoDate) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return isoDate;
    if (typeof Temporal !== 'undefined') {
      return Temporal.PlainDate.from(isoDate).toLocaleString('id-ID', {
        day: '2-digit',
        month: 'short',
        year: 'numeric',
      });
    }
    const [y, m, d] = isoDate.split('-').map(Number);
    return new Intl.DateTimeFormat('id-ID', {
      day: '2-digit',
      month: 'short',
      year: 'numeric',
      timeZone: 'UTC',
    }).format(new Date(Date.UTC(y, m - 1, d, 12)));
  },

  formatShortDay(isoDate) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return isoDate;
    if (typeof Temporal !== 'undefined') {
      return Temporal.PlainDate.from(isoDate).toLocaleString('id-ID', {
        weekday: 'short',
        day: 'numeric',
      });
    }
    const [y, m, d] = isoDate.split('-').map(Number);
    return new Intl.DateTimeFormat('id-ID', {
      weekday: 'short',
      day: 'numeric',
      timeZone: 'UTC',
    }).format(new Date(Date.UTC(y, m - 1, d, 12)));
  },

  formatDisplayMonth(yearMonthStr) {
    if (!/^\d{4}-\d{2}$/.test(yearMonthStr)) return yearMonthStr;
    if (typeof Temporal !== 'undefined') {
      const ym = Temporal.PlainYearMonth.from(yearMonthStr);
      return Temporal.PlainYearMonth.from({
        year: ym.year,
        month: ym.month,
        calendar: 'gregory',
      }).toLocaleString('id-ID', {
        month: 'long',
        year: 'numeric',
      });
    }
    const [y, m] = yearMonthStr.split('-').map(Number);
    return new Intl.DateTimeFormat('id-ID', {
      month: 'long',
      year: 'numeric',
      timeZone: 'UTC',
    }).format(new Date(Date.UTC(y, m - 1, 15, 12)));
  },
};

/* ==========================================================================
   3. Formatters & Sanitizers
   ========================================================================== */

const currencyFormatter = new Intl.NumberFormat('id-ID', {
  style: 'currency',
  currency: 'IDR',
  maximumFractionDigits: 0,
});

function formatRupiah(amount) {
  return currencyFormatter.format(Math.round(Number(amount) || 0));
}

function formatCompactRupiah(amount) {
  const n = Math.round(Number(amount) || 0);
  if (n === 0) return 'Rp0';
  if (n >= 1_000_000) return `${(n / 1_000_000).toFixed(1).replace(/\.0$/, '')}jt`;
  if (n >= 1_000) return `${Math.round(n / 1_000)}rb`;
  return `Rp${n}`;
}

function parseNominalInput(raw) {
  const digits = String(raw || '').replace(/[.\s]/g, '');
  if (!/^\d+$/.test(digits)) return NaN;
  const value = Number.parseInt(digits, 10);
  return Number.isSafeInteger(value) ? value : NaN;
}

function formatNominalDisplay(amount) {
  const num = Math.round(Number(amount) || 0);
  return num > 0 ? num.toLocaleString('id-ID') : '';
}

function createExpenseId() {
  if (globalThis.crypto?.randomUUID) {
    return `kh-${globalThis.crypto.randomUUID().slice(0, 12)}`;
  }
  return `kh-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

/* ==========================================================================
   4. Validasi Form Interaktif & Sinkronisasi ARIA (:user-invalid + fallback)
   ========================================================================== */

function setupFormValidationAndAria() {
  const linkError = (el, shown) => {
    const errorId = el.dataset.error;
    if (!errorId) return;
    const ids = (el.getAttribute('aria-describedby') || '')
      .split(/\s+/)
      .filter((id) => id && id !== errorId);
    if (shown) ids.push(errorId);
    if (ids.length) el.setAttribute('aria-describedby', ids.join(' '));
    else el.removeAttribute('aria-describedby');
  };

  const announcer = document.createElement('div');
  announcer.id = 'form-error-announcer';
  announcer.setAttribute('aria-live', 'polite');
  announcer.classList.add('visually-hidden');
  document.body.append(announcer);

  let announceTimer;
  let announcedField;

  const spokenText = (node) => {
    const copy = node.cloneNode(true);
    copy.querySelectorAll('[aria-hidden="true"]').forEach((n) => n.remove());
    copy
      .querySelectorAll('[role="img"][aria-label]')
      .forEach((n) => n.replaceWith(`${n.getAttribute('aria-label')}: `));
    return copy.textContent.replace(/\s+/g, ' ').trim();
  };

  const announceError = (el) => {
    const error = document.getElementById(el.dataset.error);
    if (!error) return;
    const label = el.labels?.[0] ? `${spokenText(el.labels[0])}: ` : '';
    clearTimeout(announceTimer);
    announcer.textContent = '';
    announcedField = el;
    announceTimer = setTimeout(() => {
      announcer.textContent = label + spokenText(error);
    }, 500);
  };

  const flagged = new WeakSet();
  const announced = new WeakSet();
  const supportsUserInvalid = CSS.supports('selector(:user-invalid)');
  const fallbackDirty = new WeakMap();

  const isFieldUserInvalid = (el) => {
    if (supportsUserInvalid) {
      return el.matches(':user-invalid');
    }
    return el.classList.contains('user-invalid-fallback');
  };

  const syncAria = (el, announce = false) => {
    if (!el?.matches?.('input, select, textarea')) return;
    if (el.type === 'hidden' || el.type === 'radio') return;

    const invalid = isFieldUserInvalid(el);
    if (invalid) {
      if (announce && !announced.has(el)) {
        announceError(el);
        announced.add(el);
      }
      el.setAttribute('aria-invalid', 'true');
      linkError(el, true);
      flagged.add(el);
    } else if (flagged.has(el) || el.getAttribute('aria-invalid') !== 'true') {
      el.setAttribute('aria-invalid', 'false');
      linkError(el, false);
      flagged.delete(el);
      announced.delete(el);
      if (announcedField === el) {
        clearTimeout(announceTimer);
        announcer.textContent = '';
      }
    }
  };

  const updateFallbackState = (el) => {
    if (supportsUserInvalid || !el.checkValidity) return;
    const isValid = el.validity.valid;
    el.classList.toggle('user-invalid-fallback', !isValid);
    el.classList.toggle('user-valid-fallback', isValid);
  };

  document.querySelectorAll('input, select, textarea').forEach((el) => {
    if (el.type !== 'hidden' && el.type !== 'radio') {
      syncAria(el);
    }
  });

  document.addEventListener(
    'blur',
    (event) => {
      const el = event.target;
      if (!supportsUserInvalid && el?.checkValidity) {
        const st = fallbackDirty.get(el) || { hasInteracted: false, hasBlurred: false };
        st.hasBlurred = true;
        fallbackDirty.set(el, st);
        if (st.hasInteracted) updateFallbackState(el);
      }
      syncAria(el, true);
    },
    true,
  );

  document.addEventListener('input', (event) => {
    const el = event.target;
    if (!supportsUserInvalid && el?.checkValidity) {
      const st = fallbackDirty.get(el) || { hasInteracted: false, hasBlurred: false };
      st.hasInteracted = true;
      fallbackDirty.set(el, st);
      if (st.hasBlurred) updateFallbackState(el);
    }
    if (el?.hasAttribute?.('aria-invalid')) {
      syncAria(el, false);
    }
  });

  document.addEventListener(
    'change',
    (event) => {
      const el = event.target;
      if (!supportsUserInvalid && el?.checkValidity) {
        const st = fallbackDirty.get(el) || { hasInteracted: false, hasBlurred: false };
        st.hasInteracted = true;
        fallbackDirty.set(el, st);
        if (st.hasBlurred) updateFallbackState(el);
      }
      syncAria(el, true);
    },
    true,
  );

  document.addEventListener(
    'invalid',
    (event) => {
      const el = event.target;
      if (!supportsUserInvalid && el?.checkValidity) {
        fallbackDirty.set(el, { hasInteracted: true, hasBlurred: true });
        updateFallbackState(el);
      }
      announced.add(el);
      syncAria(el, false);
    },
    true,
  );

  document.addEventListener(
    'reset',
    (event) => {
      const form = event.target;
      setTimeout(() => {
        for (const el of form.elements || []) {
          fallbackDirty.delete(el);
          el.classList?.remove('user-invalid-fallback', 'user-valid-fallback');
          syncAria(el, false);
        }
      });
    },
    true,
  );

  return { syncAria };
}

function attachNominalValidation(inputEl, { allowEmpty = false } = {}) {
  const validate = () => {
    const raw = inputEl.value.trim();
    if (!raw) {
      inputEl.setCustomValidity('');
      return;
    }
    const parsed = parseNominalInput(raw);
    if (!Number.isFinite(parsed) || (!allowEmpty && parsed <= 0) || parsed > 1_000_000_000_000) {
      inputEl.setCustomValidity('Masukkan angka nominal yang valid (maksimal 1 triliun).');
    } else {
      inputEl.setCustomValidity('');
    }
  };

  inputEl.addEventListener('input', validate);
  inputEl.addEventListener('blur', () => {
    validate();
    const parsed = parseNominalInput(inputEl.value);
    if (Number.isFinite(parsed) && parsed > 0) {
      inputEl.value = formatNominalDisplay(parsed);
    }
  });
}

/* ==========================================================================
   5. Tema 3-State (System / Light / Dark) di Dialog Pengaturan
   ========================================================================== */

function setupThemeController() {
  const meta = document.querySelector('meta[name="color-scheme"]');
  const themeLightMeta = document.querySelector('meta[name="theme-color"][media*="light"]');
  const themeDarkMeta = document.querySelector('meta[name="theme-color"][media*="dark"]');
  const systemLabel = document.getElementById('theme-system-label');
  const radios = document.querySelectorAll('input[name="themeMode"]');
  const darkQuery = window.matchMedia('(prefers-color-scheme: dark)');

  const getStoredTheme = () => {
    try {
      const saved = localStorage.getItem(THEME_STORAGE_KEY);
      return saved === 'light' || saved === 'dark' ? saved : 'system';
    } catch {
      return 'system';
    }
  };

  const applyThemeUI = (mode) => {
    const metaValue = mode === 'system' ? 'light dark' : mode;
    if (meta) meta.content = metaValue;

    if (themeLightMeta && themeDarkMeta) {
      if (mode === 'dark') {
        themeLightMeta.content = '#000000';
        themeDarkMeta.content = '#000000';
      } else if (mode === 'light') {
        themeLightMeta.content = '#faf7fb';
        themeDarkMeta.content = '#faf7fb';
      } else {
        themeLightMeta.content = '#faf7fb';
        themeDarkMeta.content = '#000000';
      }
    }

    const currentSystemText = darkQuery.matches ? 'Hitam AMOLED' : 'Pastel Terang';
    if (systemLabel) {
      systemLabel.textContent = `Sistem (saat ini ${currentSystemText})`;
    }

    radios.forEach((radio) => {
      radio.checked = radio.value === mode;
    });
  };

  const setThemeMode = (mode) => {
    try {
      if (mode === 'system') {
        localStorage.removeItem(THEME_STORAGE_KEY);
      } else if (mode === 'light' || mode === 'dark') {
        localStorage.setItem(THEME_STORAGE_KEY, mode);
      }
    } catch {
      // Tetap terapkan tema ke meta meski storage diblokir
    }
    applyThemeUI(mode);
  };

  radios.forEach((radio) => {
    radio.addEventListener('change', (event) => {
      if (event.target.checked) {
        setThemeMode(event.target.value);
      }
    });
  });

  // Perbarui label status saat OS berubah tanpa menghapus nilai pilihan pengguna
  darkQuery.addEventListener('change', () => {
    applyThemeUI(getStoredTheme());
  });

  window.addEventListener('storage', (event) => {
    if (event.key === THEME_STORAGE_KEY) {
      applyThemeUI(getStoredTheme());
    }
  });

  applyThemeUI(getStoredTheme());
}

/* ==========================================================================
   6. Toast Notifications (Popover Manual, Anti-Overlap Modal, AriaNotify)
   ========================================================================== */

function announceText(message) {
  if (typeof document.ariaNotify === 'function') {
    document.ariaNotify(message);
    return;
  }
  const live = document.getElementById('aria-notify-fallback');
  if (!live) return;
  live.textContent = '';
  requestAnimationFrame(() => {
    live.textContent = message;
  });
}

function showToast(message, tone = 'info', triggerEl = null) {
  // Jangan munculkan toast di latar belakang saat modal dialog sedang terbuka
  if (document.querySelector('dialog:modal')) {
    return;
  }

  const region = document.getElementById('toast-region');
  if (!region) return;

  const priorFocus = document.activeElement instanceof HTMLElement ? document.activeElement : triggerEl;
  const toastId = `toast-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;

  const toast = document.createElement('div');
  toast.id = toastId;
  toast.className = 'toast-item';
  toast.setAttribute('popover', 'manual');
  toast.dataset.tone = tone;

  const textEl = document.createElement('p');
  textEl.className = 'toast-text';
  textEl.textContent = message;

  const closeBtn = document.createElement('button');
  closeBtn.type = 'button';
  closeBtn.className = 'toast-close';
  closeBtn.setAttribute('popovertarget', toastId);
  closeBtn.setAttribute('popovertargetaction', 'hide');
  closeBtn.setAttribute('aria-label', 'Tutup notifikasi');
  closeBtn.textContent = '✕';

  toast.replaceChildren(textEl, closeBtn);
  region.append(toast);

  const stackIndex = state.activeToasts.length;
  toast.style.insetBlockEnd = `calc(1rem + ${stackIndex * 4.5}rem)`;
  state.activeToasts.push(toast);

  const repositionToasts = () => {
    state.activeToasts.forEach((node, idx) => {
      node.style.insetBlockEnd = `calc(1rem + ${idx * 4.5}rem)`;
    });
  };

  let timerId = null;
  let closed = false;

  const dismiss = (manual = false) => {
    if (closed) return;
    closed = true;
    clearTimeout(timerId);

    const wasFocusedInside = toast.contains(document.activeElement);
    try {
      if (typeof toast.hidePopover === 'function') {
        toast.hidePopover();
      }
    } catch {
      toast.classList.remove(':popover-open');
    }

    state.activeToasts = state.activeToasts.filter((item) => item !== toast);
    repositionToasts();

    setTimeout(() => {
      toast.remove();
    }, 220);

    if (manual && wasFocusedInside) {
      const nextToastBtn = state.activeToasts[0]?.querySelector('.toast-close');
      if (nextToastBtn) nextToastBtn.focus();
      else if (priorFocus?.isConnected) priorFocus.focus();
    }
  };

  const scheduleAutoDismiss = () => {
    clearTimeout(timerId);
    timerId = setTimeout(() => {
      if (!toast.contains(document.activeElement)) {
        dismiss(false);
      }
    }, 5_000);
  };

  toast.addEventListener('focusin', () => clearTimeout(timerId));
  toast.addEventListener('focusout', () => {
    if (!toast.contains(document.activeElement)) {
      scheduleAutoDismiss();
    }
  });
  closeBtn.addEventListener('click', () => dismiss(true));

  try {
    if (typeof toast.showPopover === 'function') {
      toast.showPopover();
    } else {
      toast.classList.add(':popover-open');
    }
  } catch {
    toast.classList.add(':popover-open');
  }

  announceText(message);
  scheduleAutoDismiss();
}

/* ==========================================================================
   7. Penyimpanan Lokal & Google Sheets API Client
   ========================================================================== */

function loadLocalConfig() {
  try {
    const raw = localStorage.getItem(STORAGE_CONFIG_KEY);
    if (!raw) return structuredClone(DEFAULT_CONFIG);
    const parsed = JSON.parse(raw);
    return {
      webAppUrl: String(parsed?.webAppUrl || '').trim(),
      token: String(parsed?.token || '').trim(),
      dailyBudget: Math.max(0, Number(parsed?.dailyBudget) || 0),
    };
  } catch {
    return structuredClone(DEFAULT_CONFIG);
  }
}

function saveLocalConfig(config) {
  state.config = structuredClone(config);
  try {
    localStorage.setItem(STORAGE_CONFIG_KEY, JSON.stringify(state.config));
  } catch {
    // Abaikan jika penyimpanan dibatasi
  }
}

function loadLocalItems() {
  try {
    const raw = localStorage.getItem(STORAGE_DATA_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

function saveLocalItems(items) {
  try {
    localStorage.setItem(STORAGE_DATA_KEY, JSON.stringify(items));
  } catch {
    // Abaikan jika kuota penuh
  }
}

function isSheetsConnected() {
  return Boolean(state.config.webAppUrl && state.config.webAppUrl.startsWith('https://script.google.com/'));
}

async function parseGasResponse(response) {
  const text = await response.text();
  if (!response.ok) {
    throw new Error(`Server Apps Script merespons HTTP ${response.status}.`);
  }
  let data;
  try {
    data = JSON.parse(text);
  } catch (err) {
    if (text.includes('accounts.google.com') || text.includes('<html')) {
      throw new Error(
        'Respons bukan JSON. Pastikan Deploy Web App diatur: "Who has access = Anyone".',
        { cause: err },
      );
    }
    throw new Error('Format respons Apps Script tidak valid.', { cause: err });
  }
  if (!data || data.ok === false) {
    throw new Error(data?.error || 'Operasi Google Sheets ditolak.');
  }
  return data;
}

function normalizeWebAppUrl(rawUrl) {
  const cleaned = String(rawUrl || '').trim().replace(/\/macros\/u\/\d+\/s\//, '/macros/s/');
  if (!cleaned) {
    throw new Error('URL Web App Google Apps Script wajib diisi.');
  }
  let parsed;
  try {
    parsed = new URL(cleaned);
  } catch (err) {
    throw new Error('URL Web App tidak valid.', { cause: err });
  }
  if (parsed.hostname !== 'script.google.com') {
    throw new Error('URL harus berasal dari domain script.google.com.');
  }
  if (parsed.pathname.endsWith('/dev')) {
    throw new Error(
      'URL masih berakhiran /dev (Test deployment). Gunakan URL Web App berakhiran /exec dari Deploy → Manage deployments.',
    );
  }
  return parsed.toString();
}

function formatFetchNetworkError(err) {
  if (err instanceof DOMException && err.name === 'TimeoutError') {
    return new Error('Koneksi ke Google Sheets habis waktu (timeout 15 detik).', { cause: err });
  }
  if (err instanceof DOMException && err.name === 'AbortError') {
    return new Error('Permintaan ke Google Sheets dibatalkan.', { cause: err });
  }
  const msg = String(err?.message || '');
  if (err instanceof TypeError || /failed to fetch|load failed|networkerror/i.test(msg)) {
    return new Error(
      'Gagal terhubung ke Apps Script (CORS/Jaringan). Pastikan URL berakhiran /exec, Deploy diatur "Who has access = Anyone", dan sudah New version jika kode diubah.',
      { cause: err },
    );
  }
  return new Error(msg || 'Gagal menghubungi URL Web App Google Sheets.', { cause: err });
}

const SheetsClient = {
  async requestGet(webAppUrl, token, action, extraParams = {}) {
    const normalized = normalizeWebAppUrl(webAppUrl);
    const endpoint = new URL(normalized);
    endpoint.searchParams.set('action', action);
    if (token) endpoint.searchParams.set('token', token);
    for (const [key, val] of Object.entries(extraParams)) {
      if (val !== undefined && val !== '') {
        endpoint.searchParams.set(key, String(val));
      }
    }

    try {
      const response = await fetch(endpoint, {
        method: 'GET',
        redirect: 'follow',
        signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
      });
      return await parseGasResponse(response);
    } catch (err) {
      throw formatFetchNetworkError(err);
    }
  },

  async requestPost(webAppUrl, payload) {
    const normalized = normalizeWebAppUrl(webAppUrl);
    try {
      const response = await fetch(normalized, {
        method: 'POST',
        redirect: 'follow',
        // text/plain menghindari CORS preflight OPTIONS yang tidak ditangani Apps Script
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(payload),
        signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
      });
      return await parseGasResponse(response);
    } catch (err) {
      throw formatFetchNetworkError(err);
    }
  },

  ping(webAppUrl, token) {
    return this.requestGet(webAppUrl, token, 'ping');
  },

  list(webAppUrl, token) {
    return this.requestGet(webAppUrl, token, 'list');
  },

  create(webAppUrl, token, item) {
    return this.requestPost(webAppUrl, { action: 'create', token, item });
  },

  bulkCreate(webAppUrl, token, items) {
    return this.requestPost(webAppUrl, { action: 'bulk_create', token, items });
  },

  update(webAppUrl, token, item) {
    return this.requestPost(webAppUrl, { action: 'update', token, item });
  },

  remove(webAppUrl, token, id) {
    return this.requestPost(webAppUrl, { action: 'delete', token, id });
  },

  ingestNotification(webAppUrl, token, payload) {
    return this.requestPost(webAppUrl, {
      action: 'ingest_notification',
      token,
      ...payload,
    });
  },
};

/* ==========================================================================
   8. Rendering Dashboard, Grafik, dan Tabel Responsif
   ========================================================================== */

function setConnectionBadge(status, labelText) {
  const badge = document.getElementById('connection-badge');
  if (!badge) return;
  badge.dataset.status = status;
  badge.textContent = labelText;
}

function getFilteredItems() {
  const { month, category, method, query, sort } = state.filters;
  const q = query.trim().toLowerCase();

  const filtered = state.items.filter((item) => {
    if (month && !String(item.tanggal || '').startsWith(month)) return false;
    if (category !== 'ALL' && item.kategori !== category) return false;
    if (method !== 'ALL' && item.metode !== method) return false;
    if (q) {
      const hay = `${item.deskripsi} ${item.catatan} ${item.kategori} ${item.metode}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  return filtered.toSorted((a, b) => {
    if (sort === 'oldest') {
      const cmp = DateCal.compareIsoDesc(b.tanggal, a.tanggal);
      return cmp !== 0 ? cmp : (a.createdAt || '').localeCompare(b.createdAt || '');
    }
    if (sort === 'highest') {
      return (b.nominal - a.nominal) || DateCal.compareIsoDesc(a.tanggal, b.tanggal);
    }
    if (sort === 'lowest') {
      return (a.nominal - b.nominal) || DateCal.compareIsoDesc(a.tanggal, b.tanggal);
    }
    const cmp = DateCal.compareIsoDesc(a.tanggal, b.tanggal);
    return cmp !== 0 ? cmp : (b.createdAt || '').localeCompare(a.createdAt || '');
  });
}

function getCategoryIndex(category) {
  const idx = CATEGORIES.indexOf(category);
  return idx >= 0 ? idx : CATEGORIES.length - 1;
}

function renderDashboard() {
  const todayIso = DateCal.todayIso();
  const currentYm = DateCal.currentYearMonth();
  const activeMonth = state.filters.month || currentYm;

  const thisMonthBtn = document.getElementById('btn-this-month');
  if (thisMonthBtn) {
    thisMonthBtn.hidden = activeMonth === currentYm;
  }

  // Ringkasan Hari Ini (Bagian 1 Input Cepat & Bagian 2 KPI 1)
  const todayItems = state.items.filter((item) => item.tanggal === todayIso);
  const todayTotal = todayItems.reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);

  const quickTodayTotal = document.getElementById('quick-today-total');
  const quickTodayCount = document.getElementById('quick-today-count');
  if (quickTodayTotal) quickTodayTotal.textContent = formatRupiah(todayTotal);
  if (quickTodayCount) quickTodayCount.textContent = `${todayItems.length} transaksi`;

  // Strip Catatan Terakhir di Bagian 1
  const lastStrip = document.getElementById('last-entry-strip');
  const lastText = document.getElementById('last-entry-text');
  if (lastStrip && lastText) {
    const newestItem = state.items.toSorted((a, b) => {
      const cmp = DateCal.compareIsoDesc(a.tanggal, b.tanggal);
      return cmp !== 0 ? cmp : (b.createdAt || '').localeCompare(a.createdAt || '');
    })[0];
    if (newestItem) {
      lastStrip.hidden = false;
      lastText.textContent = `${newestItem.deskripsi} • ${formatRupiah(newestItem.nominal)} (${newestItem.kategori}, ${DateCal.formatDisplayDate(newestItem.tanggal)})`;
    } else {
      lastStrip.hidden = true;
    }
  }

  document.getElementById('kpi-today-amount').textContent = formatRupiah(todayTotal);
  document.getElementById('kpi-today-meta').textContent =
    `${todayItems.length} transaksi (${DateCal.formatDisplayDate(todayIso)})`;

  const budgetWrap = document.getElementById('budget-progress-wrap');
  const budgetBar = document.getElementById('budget-progress');
  const budgetLabel = document.getElementById('budget-progress-label');
  const dailyBudget = Number(state.config.dailyBudget) || 0;

  if (dailyBudget > 0) {
    budgetWrap.hidden = false;
    const pct = Math.round((todayTotal / dailyBudget) * 100);
    budgetBar.max = dailyBudget;
    budgetBar.value = Math.min(todayTotal, dailyBudget);
    budgetWrap.classList.toggle('is-over', todayTotal > dailyBudget);
    budgetLabel.textContent = `${pct}% dari batas ${formatRupiah(dailyBudget)}`;
  } else {
    budgetWrap.hidden = true;
  }

  // KPI 2 & 3 & 4: Bulan Aktif
  const monthItems = state.items.filter((item) => String(item.tanggal || '').startsWith(activeMonth));
  const monthTotal = monthItems.reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);
  const elapsedDays = activeMonth === currentYm
    ? Number(todayIso.slice(8, 10)) || 1
    : DateCal.daysInMonth(activeMonth);
  const avgPerDay = monthTotal / Math.max(1, elapsedDays);

  document.getElementById('kpi-month-amount').textContent = formatRupiah(monthTotal);
  document.getElementById('kpi-month-meta').textContent =
    `${monthItems.length} transaksi • rata-rata ${formatRupiah(avgPerDay)}/hari`;
  document.getElementById('insights-month-label').textContent = DateCal.formatDisplayMonth(activeMonth);

  // Pengelompokan per kategori dengan Object.groupBy()
  const groupedByCat = Object.groupBy(monthItems, (item) => item.kategori || 'Lainnya');
  const categoryStats = CATEGORIES
    .filter((cat) => Object.hasOwn(groupedByCat, cat))
    .map((cat) => {
      const list = groupedByCat[cat] ?? [];
      const total = list.reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);
      return { category: cat, count: list.length, total };
    })
    .toSorted((a, b) => b.total - a.total);

  const topCat = categoryStats[0];
  if (topCat && monthTotal > 0) {
    const share = Math.round((topCat.total / monthTotal) * 100);
    document.getElementById('kpi-top-category').textContent = topCat.category;
    document.getElementById('kpi-top-category-meta').textContent =
      `${formatRupiah(topCat.total)} (${share}% porsi bulan ini)`;
  } else {
    document.getElementById('kpi-top-category').textContent = 'Belum ada data';
    document.getElementById('kpi-top-category-meta').textContent = '0% dari total bulan ini';
  }

  // KPI 4: Transaksi Terbesar Bulan Ini
  const maxTx = monthItems.toSorted((a, b) => (Number(b.nominal) || 0) - (Number(a.nominal) || 0))[0];
  const maxTxEl = document.getElementById('kpi-max-tx');
  const maxTxMetaEl = document.getElementById('kpi-max-tx-meta');
  if (maxTxEl && maxTxMetaEl) {
    if (maxTx) {
      maxTxEl.textContent = formatRupiah(maxTx.nominal);
      maxTxMetaEl.textContent = `${maxTx.deskripsi} • ${DateCal.formatDisplayDate(maxTx.tanggal)}`;
    } else {
      maxTxEl.textContent = formatRupiah(0);
      maxTxMetaEl.textContent = 'Belum ada transaksi bulan ini';
    }
  }

  renderCategoryBreakdown(categoryStats, monthTotal);
  renderSevenDayTrend();
  renderHistoryTable();
}

function renderCategoryBreakdown(categoryStats, monthTotal) {
  const listEl = document.getElementById('category-breakdown');
  if (categoryStats.length === 0 || monthTotal <= 0) {
    const empty = document.createElement('li');
    empty.className = 'category-empty';
    empty.textContent = 'Belum ada pengeluaran tercatat pada bulan ini.';
    listEl.replaceChildren(empty);
    return;
  }

  const nodes = categoryStats.map((stat) => {
    const pct = Math.max(2, Math.round((stat.total / monthTotal) * 100));
    const li = document.createElement('li');
    li.className = 'category-row';

    const top = document.createElement('div');
    top.className = 'category-row-top';

    const name = document.createElement('span');
    name.className = 'category-name';
    name.textContent = stat.category;

    const stats = document.createElement('span');
    stats.className = 'category-stats tabular-nums';
    stats.textContent = `${formatRupiah(stat.total)} (${pct}% • ${stat.count}×)`;

    top.append(name, stats);

    const track = document.createElement('div');
    track.className = 'category-track';
    const fill = document.createElement('div');
    fill.className = 'category-fill';
    fill.dataset.catIndex = String(getCategoryIndex(stat.category));
    fill.style.inlineSize = `${pct}%`;
    track.append(fill);

    li.append(top, track);
    return li;
  });

  listEl.replaceChildren(...nodes);
}

function renderSevenDayTrend() {
  const chartEl = document.getElementById('daily-trend');
  const days = DateCal.lastNDaysIso(7);
  const groupedByDay = Object.groupBy(state.items, (item) => item.tanggal);

  const dayTotals = days.map((iso) => {
    const items = Object.hasOwn(groupedByDay, iso) ? groupedByDay[iso] : [];
    const total = items.reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);
    return { iso, total };
  });

  const maxTotal = Math.max(...dayTotals.map((d) => d.total), 1);

  const cols = dayTotals.map(({ iso, total }) => {
    const col = document.createElement('div');
    col.className = 'trend-col';
    col.title = `${DateCal.formatDisplayDate(iso)}: ${formatRupiah(total)}`;

    const amt = document.createElement('span');
    amt.className = 'trend-amount tabular-nums';
    amt.textContent = formatCompactRupiah(total);

    const box = document.createElement('div');
    box.className = 'trend-bar-box';

    const bar = document.createElement('div');
    bar.className = total === 0 ? 'trend-bar is-zero' : 'trend-bar';
    const heightPct = total === 0 ? 0 : Math.max(8, Math.round((total / maxTotal) * 100));
    bar.style.blockSize = `${heightPct}%`;
    box.append(bar);

    const dayLabel = document.createElement('span');
    dayLabel.className = 'trend-day';
    dayLabel.textContent = DateCal.formatShortDay(iso);

    col.append(amt, box, dayLabel);
    return col;
  });

  chartEl.replaceChildren(...cols);
}

function renderHistoryTable() {
  const tbody = document.getElementById('expense-tbody');
  const emptyState = document.getElementById('empty-state');
  const tableRegion = document.getElementById('table-region');
  const summaryLine = document.getElementById('history-summary-line');
  const seedBtn = document.getElementById('btn-seed-demo');

  const rows = getFilteredItems();
  const totalFiltered = rows.reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);
  summaryLine.textContent = `Menampilkan ${rows.length} transaksi • Total ${formatRupiah(totalFiltered)}`;

  if (rows.length === 0) {
    tbody.replaceChildren();
    tableRegion.hidden = true;
    emptyState.hidden = false;
    seedBtn.hidden = isSheetsConnected() || state.items.length > 0;
    return;
  }

  tableRegion.hidden = false;
  emptyState.hidden = true;

  const trNodes = rows.map((item) => {
    const tr = document.createElement('tr');

    // Kolom 1: Row header Tanggal (sticky di desktop & header kartu di mobile)
    const thDate = document.createElement('th');
    thDate.scope = 'row';
    thDate.className = 'tabular-nums';
    thDate.textContent = DateCal.formatDisplayDate(item.tanggal);

    // Kolom 2: Deskripsi & Catatan
    const tdDesc = document.createElement('td');
    const descMain = document.createElement('div');
    descMain.className = 'cell-desc-main';
    descMain.textContent = item.deskripsi;
    tdDesc.append(descMain);
    if (item.catatan) {
      const descNote = document.createElement('div');
      descNote.className = 'cell-desc-note';
      descNote.textContent = item.catatan;
      tdDesc.append(descNote);
    }

    // Kolom 3: Kategori
    const tdCat = document.createElement('td');
    const catBadge = document.createElement('span');
    catBadge.className = 'badge-tag';
    catBadge.dataset.catIndex = String(getCategoryIndex(item.kategori));
    catBadge.textContent = item.kategori;
    tdCat.append(catBadge);

    // Kolom 4: Metode
    const tdMethod = document.createElement('td');
    tdMethod.textContent = item.metode;

    // Kolom 5: Nominal
    const tdAmount = document.createElement('td');
    tdAmount.className = 'cell-amount tabular-nums';
    tdAmount.textContent = formatRupiah(item.nominal);

    // Kolom 6: Aksi
    const tdActions = document.createElement('td');
    const actionWrap = document.createElement('div');
    actionWrap.className = 'row-actions';

    const editBtn = document.createElement('button');
    editBtn.type = 'button';
    editBtn.className = 'btn-table';
    editBtn.textContent = 'Edit';
    editBtn.setAttribute('aria-label', `Edit pengeluaran ${item.deskripsi}`);
    editBtn.addEventListener('click', () => openEditDialog(item));

    const deleteBtn = document.createElement('button');
    deleteBtn.type = 'button';
    deleteBtn.className = 'btn-table btn-table-danger';
    deleteBtn.textContent = 'Hapus';
    deleteBtn.setAttribute('aria-label', `Hapus pengeluaran ${item.deskripsi}`);
    deleteBtn.addEventListener('click', () => openDeleteDialog(item));

    actionWrap.append(editBtn, deleteBtn);
    tdActions.append(actionWrap);

    tr.append(thDate, tdDesc, tdCat, tdMethod, tdAmount, tdActions);
    return tr;
  });

  tbody.replaceChildren(...trNodes);
}

/* ==========================================================================
   9. CRUD Pengeluaran (Lokal & Sinkronisasi Google Sheets)
   ========================================================================== */

async function syncFromSheets({ silent = false } = {}) {
  const syncBtn = document.getElementById('btn-sync-now');
  if (!isSheetsConnected()) {
    state.items = loadLocalItems();
    setConnectionBadge('local', 'Mode Lokal');
    if (syncBtn) syncBtn.hidden = true;
    renderDashboard();
    return;
  }

  state.isSyncing = true;
  if (syncBtn) {
    syncBtn.hidden = false;
    syncBtn.disabled = true;
  }
  setConnectionBadge('syncing', 'Menyinkronkan...');

  try {
    const res = await SheetsClient.list(state.config.webAppUrl, state.config.token);
    state.items = Array.isArray(res.items) ? res.items : [];
    state.lastSyncedAt = Date.now();
    setConnectionBadge('sheets', 'Terhubung Google Sheets');
    renderDashboard();
    if (!silent) {
      showToast(`Sinkronisasi berhasil (${state.items.length} transaksi).`, 'success');
    }
  } catch (err) {
    setConnectionBadge('error', 'Gagal Koneksi Sheets');
    renderDashboard();
    showToast(err.message || 'Gagal menyinkronkan dengan Google Sheets.', 'error');
  } finally {
    state.isSyncing = false;
    if (syncBtn) syncBtn.disabled = false;
  }
}

async function createExpense(item) {
  if (isSheetsConnected()) {
    setConnectionBadge('syncing', 'Menyimpan ke Sheets...');
    try {
      const res = await SheetsClient.create(state.config.webAppUrl, state.config.token, item);
      const saved = res.item || item;
      state.items = [saved, ...state.items];
      setConnectionBadge('sheets', 'Terhubung Google Sheets');
      renderDashboard();
      showToast(`Tersimpan ke Google Sheets: ${saved.deskripsi}`, 'success');
      return saved;
    } catch (err) {
      setConnectionBadge('error', 'Gagal Koneksi Sheets');
      throw err;
    }
  }

  const nowIso = new Date().toISOString();
  const saved = { ...item, createdAt: nowIso, updatedAt: nowIso };
  state.items = [saved, ...state.items];
  saveLocalItems(state.items);
  renderDashboard();
  showToast(`Tersimpan di Mode Lokal: ${saved.deskripsi}`, 'success');
  return saved;
}

async function updateExpense(updatedItem) {
  if (isSheetsConnected()) {
    setConnectionBadge('syncing', 'Memperbarui Sheets...');
    const res = await SheetsClient.update(state.config.webAppUrl, state.config.token, updatedItem);
    const saved = res.item || updatedItem;
    const idx = state.items.findIndex((x) => x.id === saved.id);
    if (idx !== -1) state.items = state.items.with(idx, saved);
    setConnectionBadge('sheets', 'Terhubung Google Sheets');
    renderDashboard();
    return saved;
  }

  const idx = state.items.findIndex((x) => x.id === updatedItem.id);
  const existing = idx !== -1 ? state.items[idx] : {};
  const saved = {
    ...existing,
    ...updatedItem,
    updatedAt: new Date().toISOString(),
  };
  if (idx !== -1) state.items = state.items.with(idx, saved);
  saveLocalItems(state.items);
  renderDashboard();
  return saved;
}

async function deleteExpense(item) {
  if (isSheetsConnected()) {
    setConnectionBadge('syncing', 'Menghapus di Sheets...');
    try {
      await SheetsClient.remove(state.config.webAppUrl, state.config.token, item.id);
      state.items = state.items.filter((x) => x.id !== item.id);
      setConnectionBadge('sheets', 'Terhubung Google Sheets');
      renderDashboard();
      showToast(`Dihapus dari Google Sheets: ${item.deskripsi}`, 'info');
      return;
    } catch (err) {
      setConnectionBadge('error', 'Gagal Koneksi Sheets');
      showToast(err.message || 'Gagal menghapus dari Google Sheets.', 'error');
      return;
    }
  }

  state.items = state.items.filter((x) => x.id !== item.id);
  saveLocalItems(state.items);
  renderDashboard();
  showToast(`Dihapus dari Mode Lokal: ${item.deskripsi}`, 'info');
}

/* ==========================================================================
   10. Dialogs: Edit, Delete, Settings, dan Guide
   ========================================================================== */

function setDialogStatus(el, tone, message) {
  if (!el) return;
  if (!message) {
    el.hidden = true;
    el.textContent = '';
    delete el.dataset.tone;
    return;
  }
  el.hidden = false;
  el.dataset.tone = tone;
  el.textContent = message;
}

const SIM_PRESETS = Object.freeze({
  mybca: {
    app: 'myBCA',
    title: 'Pembayaran QRIS Berhasil',
    text: 'Pembayaran QRIS di KOPI KENANGAN sebesar Rp 25.000,00 berhasil pada 11/12/2026. Ref: 20261211001',
  },
  gopay: {
    app: 'GoPay',
    title: 'Pembayaran berhasil!',
    text: 'Pembayaran Rp28.000 di MIE GACOAN berhasil. Sisa saldo Rp540.000',
  },
  shopeepay: {
    app: 'ShopeePay',
    title: 'Pembayaran Berhasil',
    text: 'Pembayaran sebesar Rp 18.000 di MIXUE ICE CREAM via QRIS berhasil.',
  },
  jago_gofood: {
    app: 'Bank Jago',
    title: 'Pembayaran Berhasil',
    text: 'Pembayaran Rp 48.000 ke GoFood dari Kantong Jago berhasil.',
  },
  shopeepay_transfer: {
    app: 'ShopeePay',
    title: 'Transaksi Berhasil',
    text: 'Transfer ke Bank Jago sebesar Rp 50.000 berhasil.',
  },
  promo: {
    app: 'DANA',
    title: 'Promo Spesial QRIS!',
    text: 'Diskon hingga Rp 25.000 bayar pakai QRIS sekarang! Klaim voucher.',
  },
});

function parseIdrNumberPreview(rawNum) {
  const s = String(rawNum || '').trim().replace(/[.,]+$/, '');
  if (!s) return NaN;

  let val = NaN;
  if (/^\d{1,3}(\.\d{3})+,\d{1,2}$/.test(s)) {
    val = Math.round(Number(s.replace(/\./g, '').replace(',', '.')));
  } else if (/^\d{1,3}(,\d{3})+\.\d{1,2}$/.test(s)) {
    val = Math.round(Number(s.replace(/,/g, '')));
  } else if (/^\d{1,3}(\.\d{3})+$/.test(s)) {
    val = Number.parseInt(s.replace(/\./g, ''), 10);
  } else if (/^\d{1,3}(,\d{3})+$/.test(s)) {
    val = Number.parseInt(s.replace(/,/g, ''), 10);
  } else if (/^\d+[.,]\d{1,2}$/.test(s)) {
    val = Math.round(Number(s.replace(',', '.')));
  } else if (s.includes('.') && s.includes(',')) {
    const decIdx = Math.max(s.lastIndexOf('.'), s.lastIndexOf(','));
    const tail = s.slice(decIdx + 1);
    if (tail.length >= 1 && tail.length <= 2) {
      val = Math.round(Number(`${s.slice(0, decIdx).replace(/[.,]/g, '')}.${tail}`));
    } else {
      val = Number.parseInt(s.replace(/[.,]/g, ''), 10);
    }
  } else if (s.includes('.') || s.includes(',')) {
    val = Number.parseInt(s.replace(/[.,]/g, ''), 10);
  } else {
    val = Number.parseInt(s, 10);
  }

  return Number.isFinite(val) && val >= 1 && val <= 1_000_000_000_000 ? val : NaN;
}

function parseNotificationPreview({ app = '', title = '', text = '', filterMode = 'qris_smart' } = {}) {
  const cleanApp = String(app || '').trim();
  const cleanTitle = String(title || '').trim();
  const cleanBody = String(text || '').trim();
  const rawContext = [cleanTitle, cleanBody].filter(Boolean).join('\n').trim();

  if (!rawContext) {
    return { matched: false, reason: 'Teks notifikasi kosong.' };
  }

  if (/\b(?:kode\s*otp|\botp\b|kode\s+verifikasi|verification\s+code|login\s+berhasil|perangkat\s+baru)\b/i.test(rawContext)) {
    return { matched: false, reason: 'Notifikasi OTP/keamanan diabaikan.' };
  }

  if (/\b(?:gagal|dibatalkan|batal|ditolak|kadaluarsa|kedaluwarsa|expired|menunggu\s+pembayaran|waiting\s+for\s+payment|pending|belum\s+dibayar|unpaid|failed|cancelled|canceled|declined|unsuccessful|tidak\s+berhasil)\b/i.test(rawContext)) {
    return { matched: false, reason: 'Status pembayaran gagal/pending/dibatalkan.' };
  }

  const hasCompletedCue = /\b(?:berhasil|sukses|selesai|successful|successfully|succeeded|completed|paid|terpotong|terdebet|terdebit|didebet)\b/i.test(rawContext);
  const isPromoPhrase = /\b(?:diskon\s+hingga|hemat\s+hingga|klaim\s+sekarang|gunakan\s+voucher|kode\s+promo|gratis\s+ongkir|menangkan|raih\s+hadiah|promo\s+spesial)\b/i.test(rawContext);
  if (isPromoPhrase || (/\b(?:promo|voucher|kupon)\b/i.test(rawContext) && !hasCompletedCue)) {
    return { matched: false, reason: 'Notifikasi promo/marketing diabaikan.' };
  }

  const hasQrisCue = /\b(?:qris|qr\s*payment|bayar\s*qr|scan\s*qr|qr\s*code)\b/i.test(rawContext);
  if (
    !hasQrisCue &&
    /\b(?:top[\s\-]*up|isi\s+(?:ulang\s+)?saldo|pengisian\s+saldo|tarik\s+(?:saldo|dana)|penarikan\s+(?:saldo|dana)|pindah(?:kan)?\s+(?:saldo|dana|kantong)|move\s+(?:money|funds)|withdraw(?:al)?)\b/i.test(rawContext)
  ) {
    return { matched: false, reason: 'Notifikasi top-up/pindah saldo diabaikan.' };
  }

  if (
    /\b(?:terima\s+dana|dana\s+masuk|uang\s+masuk|saldo\s+masuk|saldo\s+bertambah|bertambah\s+sebesar|masuk\s+ke\s+(?:kantong|rekening|dompet|saldo)|diterima\s+di\s+(?:kantong|rekening)|kamu\s+menerima|anda\s+menerima|menerima\s+transfer|menerima\s+pembayaran|transfer\s+masuk|uang\s+diterima|dana\s+diterima|pembayaran\s+diterima|you\s+received|received\s+(?:rp\.?|idr)|credited\s+to|incoming\s+transfer|money\s+in|added\s+to\s+(?:your\s+)?(?:pocket|account|balance)|transferred\s+to\s+your|deposit\s+(?:of|berhasil|sukses|successful)|pencairan|refund|pengembalian\s+dana)\b/i.test(rawContext)
  ) {
    return { matched: false, reason: 'Notifikasi dana masuk/refund diabaikan.' };
  }

  const hasTransferOrBankMoveCue =
    /\b(?:transfer(?:\s+(?:ke|antar|dana|saldo|bank|rekening|sesama|keluar|berhasil|sukses))?|kirim\s+(?:uang|dana|saldo)|bank\s+transfer|virtual\s+account|\bva\b|bi-?fast|skn|rtgs|tarik\s+tunai|setor\s+tunai|\batm\b|auto\s*debit|kartu\s+kredit|credit\s+card)\b/i.test(rawContext);

  const hasStrongOutgoing =
    /\b(?:pembayaran(?:\s+qris)?|bayar(?:\s+qris)?|membayar|transaksi\s+(?:qris|gofood|go-?food|gojek|grabfood|shopeefood)|qris\s+payment|payment\s+(?:of|to|successful)|you\s+paid|paid\s+(?:rp\.?|idr|to|at)|saldo\s+(?:[a-z0-9_]+\s+)?terpotong|terpotong|terdebet|terdebit|didebet)\b/i.test(rawContext);
  if (/\b(?:cashback|bonus\s+saldo)\b/i.test(rawContext) && !hasStrongOutgoing) {
    return { matched: false, reason: 'Notifikasi cashback/bonus diabaikan.' };
  }

  const candidates = [];
  for (const m of rawContext.matchAll(/(?:rp\.?|idr)\s*([0-9][0-9.,]*)/gi)) {
    const val = parseIdrNumberPreview(m[1]);
    if (Number.isFinite(val)) candidates.push({ val, index: m.index });
  }
  if (candidates.length === 0) {
    for (const m of rawContext.matchAll(/\b([1-9][0-9.,]*)\s*(?:idr|rupiah)\b/gi)) {
      const val = parseIdrNumberPreview(m[1]);
      if (Number.isFinite(val)) candidates.push({ val, index: m.index });
    }
  }

  let best = null;
  for (const cand of candidates) {
    const before = rawContext.slice(Math.max(0, cand.index - 45), cand.index).toLowerCase();
    let score = 0;
    if (/(?:sisa\s+saldo|saldo\s+(?:[a-z0-9_]+\s+)?(?:akhir|tersisa|sekarang|anda|utama|tersedia|saat\s+ini)|tersisa|remaining\s+balance|ending\s+balance|current\s+balance|available\s+balance)/i.test(before)) {
      score -= 25;
    }
    if (/(?:cashback|diskon|potongan|hemat|voucher|bonus|poin|point|biaya\s+admin|admin\s+fee)/i.test(before.slice(-28))) {
      score -= 20;
    }
    if (/(?:sebesar|senilai|nominal|total|bayar|pembayaran|transaksi|qris|terpotong|terdebet|terdebit|didebet|paid|payment|amount|of)/i.test(before.slice(-35))) {
      score += 10;
    }
    if (!best || score > best.score) best = { val: cand.val, score };
  }
  const nominal = best && best.score >= 0 ? best.val : NaN;
  if (!Number.isFinite(nominal)) {
    return { matched: false, reason: 'Nominal Rupiah pembayaran tidak ditemukan.' };
  }

  const hasOutgoingCue =
    hasStrongOutgoing ||
    /\b(?:pembayaran|bayar|transaksi\s+berhasil|payment\s+successful|paid|terpotong|terdebet|terdebit|didebet|purchase|belanja)\b/i.test(rawContext);
  const isInAppOrderCue =
    /\b(?:gofood|go-?food|grabfood|grab-?food|shopeefood|shopee-?food|goride|go-?ride|gocar|go-?car|gosend|gomart|gojek|grabcar|grabbike|tokopedia|lazada|blibli|tiktok\s*shop|google\s*play|app\s*store|netflix|spotify|kantong\s*jago|jago\s*pocket)\b/i.test(rawContext);

  const mode = String(filterMode || 'qris_smart').trim().toLowerCase();
  let metode = 'QRIS';
  if (mode === 'qris_only') {
    if (!hasQrisCue) {
      return { matched: false, reason: 'Mode qris_only: kata kunci QRIS tidak ditemukan.' };
    }
  } else if (mode === 'all_expenses') {
    if (!hasQrisCue && !hasOutgoingCue && !/\btransfer\b/i.test(rawContext)) {
      return { matched: false, reason: 'Bukan notifikasi pengeluaran yang terverifikasi.' };
    }
    if (!hasQrisCue) {
      if (/\b(?:transfer|kirim\s+(?:uang|dana|saldo)|virtual\s+account|\bva\b|bi-?fast|skn|rtgs)\b/i.test(rawContext)) metode = 'Transfer Bank';
      else if (/\b(?:kartu\s+kredit|kartu\s+debit|credit\s+card|debit\s+card)\b/i.test(rawContext)) metode = 'Kartu';
      else if (isInAppOrderCue || /gopay|ovo|dana|shopeepay|linkaja|astrapay|i\.?saku|sakuku/i.test(cleanApp)) metode = 'E-Wallet';
    }
  } else {
    if (!hasQrisCue && !(hasOutgoingCue && !hasTransferOrBankMoveCue)) {
      return {
        matched: false,
        reason: hasTransferOrBankMoveCue
          ? 'Transfer/pindah saldo antar rekening diabaikan pada mode QRIS.'
          : 'Bukan pembayaran QRIS/merchant (sinyal pembayaran kurang).',
      };
    }
    if (!hasQrisCue && isInAppOrderCue) {
      metode = 'E-Wallet';
    }
  }

  const acronyms = new Set([
    'QRIS', 'SPBU', 'XXI', 'CGV', 'KFC', 'PLN', 'PDAM', 'BPJS', 'RSUD',
    'BRI', 'BCA', 'BNI', 'BSI', 'OVO', 'ATM', 'KRL', 'MRT', 'LRT',
    'ID', 'PT', 'CV', 'GM', 'K24', 'RS', 'JKT', 'BDG', 'SBY',
  ]);
  const brandCase = {
    GOFOOD: 'GoFood',
    GRABFOOD: 'GrabFood',
    SHOPEEFOOD: 'ShopeeFood',
    GOJEK: 'Gojek',
    GOPAY: 'GoPay',
    GORIDE: 'GoRide',
    GOCAR: 'GoCar',
    GOSEND: 'GoSend',
    GOMART: 'GoMart',
    SHOPEEPAY: 'ShopeePay',
    SEABANK: 'SeaBank',
  };
  const cleanCandidate = (raw) => {
    let s = String(raw || '').trim().split(/\s*[|\n•;!]|\.\s+/)[0].trim();
    s = s.replace(
      /\s+(?:telah\s+berhasil|sudah\s+berhasil|sukses\s+dilakukan|berhasil|sukses|selesai|telah|sudah|sebesar|senilai|nominal|dengan|menggunakan|pakai|via|melalui|dari\s+(?:kantong|rekening|saldo|akun|dompet|gopay|jago)|from\s+(?:your\s+)?(?:pocket|account|gopay|jago)|pada\s+(?:tanggal|tgl|pukul|jam)|ref(?:\s*id)?|no\.?\s*ref|id\s*transaksi|sisa\s+saldo|saldo|was\s+successful|successfully|succeeded|completed|using|with|(?:rp\.?|idr)\s*[0-9])\b.*$/i,
      '',
    );
    s = s.replace(/[\s,.\-–—:]+$/, '').replace(/^[\s:;\-–—•|,."']+|[\s:;\-–—•|,."']+$/g, '').trim();
    if (!s || s.length < 2 || /^[0-9\s.,:/\-]+$/.test(s)) return '';
    if (/^(?:qris|merchant|toko|penerima|rekening|aplikasi|saldo|tanggal|akun|dompet|pembayaran|transaksi|anda|kamu|berhasil|sukses|kantong)$/i.test(s)) {
      return '';
    }
    if (s === s.toUpperCase() && /[A-Z]/.test(s) && s.length > 3) {
      s = s
        .split(/\s+/)
        .map((w) => {
          const cleanWord = w.replace(/[^A-Z0-9]/g, '');
          if (Object.hasOwn(brandCase, cleanWord)) return w.replace(cleanWord, brandCase[cleanWord]);
          if (acronyms.has(cleanWord)) return w;
          return w.charAt(0).toUpperCase() + w.slice(1).toLowerCase();
        })
        .join(' ');
    }
    return s.slice(0, 120);
  };

  let merchant = '';
  for (const src of [cleanBody, cleanTitle]) {
    if (!src) continue;
    const labeled = /(?:merchant|toko|penerima|tujuan|nama\s+merchant)\s*[:\-]\s*([^\n|•;]+)/i.exec(src);
    if (labeled) {
      const cleaned = cleanCandidate(labeled[1]);
      if (cleaned) {
        merchant = cleaned;
        break;
      }
    }
  }
  if (!merchant) {
    for (const src of [cleanBody, cleanTitle]) {
      if (!src) continue;
      for (const m of src.matchAll(/\b(?:di|ke|pada|at|to)\s+/gi)) {
        const rest = src.slice(m.index + m[0].length);
        if (/^qris\s+(?:di|ke|pada|at|to)\b/i.test(rest)) continue;
        const cleaned = cleanCandidate(rest);
        if (cleaned) {
          merchant = cleaned;
          break;
        }
      }
      if (merchant) break;
    }
  }
  if (!merchant) {
    for (const src of [cleanBody, cleanTitle]) {
      if (!src) continue;
      for (const m of src.matchAll(/\buntuk\s+(?:pembayaran\s+|bayar\s+|transaksi\s+|pesanan\s+)?/gi)) {
        const cleaned = cleanCandidate(src.slice(m.index + m[0].length));
        if (cleaned) {
          merchant = cleaned;
          break;
        }
      }
      if (merchant) break;
    }
  }
  if (!merchant) {
    merchant = metode === 'QRIS'
      ? (cleanApp ? `Pembayaran QRIS (${cleanApp})` : 'Pembayaran QRIS')
      : (cleanApp ? `Pembayaran (${cleanApp})` : 'Pembayaran Otomatis');
  }

  const catRules = [
    ['Makan & Minum', /\b(?:gofood|go-?food|grabfood|grab-?food|shopeefood|shopee-?food|kopi|coffee|cafe|kafe|resto|restaurant|warung|warteg|bakmi|mie|bakso|soto|sate|geprek|ayam|nasi|padang|sushi|ramen|boba|tea|teh|chatime|mixue|starbucks|janji\s*jiwa|kenangan|fore|tuku|point\s*coffee|kfc|mcd|mcdonald|burger|pizza|hokben|solaria|richeese|gacoan|kuliner|makan|makanan|minum|jajan|roti|bakery|snack|kantin|food)\b/i],
    ['Transportasi', /\b(?:goride|go-?ride|gocar|go-?car|gosend|grabcar|grabbike|grabexpress|grab|maxim|bluebird|taksi|taxi|ojek|spbu|pertamina|shell|bp|vivo|bensin|bbm|pertamax|pertalite|parkir|parking|tol|e-?toll|etoll|krl|commuter|mrt|lrt|transjakarta|kai|kereta|busway|travel|tiket|pesawat|bandara|bengkel|tambal\s*ban|servis\s*motor|cuci\s*mobil)\b/i],
    ['Belanja Harian', /\b(?:gomart|grabmart|indomaret|alfamart|alfamidi|superindo|hypermart|transmart|lotte|ranch\s*market|farmers|familymart|lawson|circle\s*k|minimarket|supermarket|swalayan|kelontong|sembako|sayur|buah|pasar|\bshopee\b|tokopedia|lazada|blibli|belanja|[a-z0-9]+mart)\b/i],
    ['Tagihan & Utilitas', /\b(?:pln|listrik|token|pdam|air|bpjs|telkom|indihome|biznet|myrepublic|wifi|internet|pulsa|paket\s*data|telkomsel|indosat|\bxl\b|axis|smartfren|tagihan|iuran|pajak|pbb|asuransi)\b/i],
    ['Kesehatan', /\b(?:apotek|apotik|kimia\s*farma|k24|century|guardian|watsons|klinik|puskesmas|rumah\s*sakit|\brs\b|rsud|dokter|gigi|halodoc|alodokter|obat|vitamin|prodia|kesehatan)\b/i],
    ['Hiburan', /\b(?:xxi|cgv|cinepolis|bioskop|cinema|nonton|tiket\.com|traveloka|netflix|spotify|youtube|disney|vidio|game|steam|playstation|valorant|mobile\s*legends|karaoke|billiard|wisata|wahana|rekreasi|konser)\b/i],
    ['Pendidikan', /\b(?:buku|gramedia|alat\s*tulis|atk|fotokopi|fotocopy|print|cetak|kursus|les|bimbel|ruangguru|udemy|coursera|sekolah|kampus|kuliah|spp|ukt|pendidikan)\b/i],
  ];
  let kategori = 'Lainnya';
  for (const sample of [merchant, rawContext]) {
    if (!sample) continue;
    const hit = catRules.find(([, rx]) => rx.test(sample));
    if (hit) {
      kategori = hit[0];
      break;
    }
  }

  const refMatch = /(?:no\.?\s*ref(?:erensi)?|ref(?:erensi)?|rrn|id\s*transaksi|trx\s*id|transaction\s*id)\s*[:#\-]?\s*([A-Za-z0-9\-_]{5,40})/i.exec(rawContext);
  const refId = refMatch ? refMatch[1].trim() : '';
  const safeRef = refId.replace(/[^A-Za-z0-9_-]/g, '').toLowerCase();
  const id = safeRef && safeRef.length <= 48 ? `qris-ref-${safeRef}` : createExpenseId();
  const noteParts = [metode === 'QRIS' ? 'Auto QRIS' : 'Auto Notif'];
  if (cleanApp) noteParts.push(cleanApp);
  let catatan = noteParts.join(' • ');
  if (refId) catatan += ` | Ref: ${refId}`;

  return {
    matched: true,
    item: {
      id,
      tanggal: DateCal.todayIso(),
      kategori,
      deskripsi: merchant,
      nominal,
      metode,
      catatan,
    },
    meta: {
      app: cleanApp,
      refId,
      filterMode: mode,
      matchedBy: hasQrisCue ? 'qris_keyword' : (isInAppOrderCue ? 'in_app_payment' : 'payment_cue'),
    },
  };
}

function openEditDialog(item) {
  const dialog = document.getElementById('edit-dialog');
  const editForm = document.getElementById('edit-form');
  const statusEl = document.getElementById('edit-status');
  editForm.reset();
  setDialogStatus(statusEl, '', '');

  document.getElementById('edit-id').value = item.id;
  document.getElementById('edit-tanggal').value = item.tanggal;
  document.getElementById('edit-kategori').value = item.kategori;
  document.getElementById('edit-nominal').value = formatNominalDisplay(item.nominal);
  document.getElementById('edit-deskripsi').value = item.deskripsi;
  document.getElementById('edit-catatan').value = item.catatan || '';

  const methodRadios = document.querySelectorAll('#edit-form input[name="metode"]');
  let matched = false;
  methodRadios.forEach((radio) => {
    const isMatch = radio.value === item.metode;
    radio.checked = isMatch;
    if (isMatch) matched = true;
  });
  if (!matched && methodRadios[0]) {
    methodRadios[0].checked = true;
  }

  dialog.showModal();
}

function openDeleteDialog(item) {
  state.pendingDeleteItem = item;
  const dialog = document.getElementById('delete-dialog');
  const summary = document.getElementById('delete-summary');
  summary.textContent =
    `${DateCal.formatDisplayDate(item.tanggal)} — ${item.deskripsi} (${formatRupiah(item.nominal)} • ${item.kategori})`;
  dialog.showModal();
}

function refreshSettingsDialogButtons() {
  const urlInput = document.getElementById('setting-url');
  const pushBtn = document.getElementById('btn-push-local');
  const disconnectBtn = document.getElementById('btn-disconnect-sheets');
  const localItems = loadLocalItems();
  const hasUrl = urlInput.value.trim().startsWith('https://script.google.com/');

  pushBtn.hidden = !(hasUrl && localItems.length > 0);
  if (localItems.length > 0) {
    pushBtn.textContent = `Migrasi ${localItems.length} Data Lokal ke Sheets`;
  }
  disconnectBtn.hidden = !isSheetsConnected();
}

function populateSettingsDialog() {
  document.getElementById('setting-url').value = state.config.webAppUrl || '';
  document.getElementById('setting-token').value = state.config.token || '';
  document.getElementById('setting-budget').value =
    state.config.dailyBudget > 0 ? formatNominalDisplay(state.config.dailyBudget) : '';
  setDialogStatus(document.getElementById('settings-status'), '', '');
  refreshSettingsDialogButtons();
}

function setupDialogs(syncAria) {
  // 1. Delete dialog close handler (selalu reset returnValue setelah dibaca)
  const deleteDialog = document.getElementById('delete-dialog');
  deleteDialog.addEventListener('close', async () => {
    const action = deleteDialog.returnValue;
    deleteDialog.returnValue = '';
    const target = state.pendingDeleteItem;
    state.pendingDeleteItem = null;
    if (action === 'delete' && target) {
      await deleteExpense(target);
    }
  });

  // 2. Edit dialog
  const editDialog = document.getElementById('edit-dialog');
  const editForm = document.getElementById('edit-form');
  const editNominal = document.getElementById('edit-nominal');
  const editSaveBtn = document.getElementById('btn-save-edit');
  const editStatus = document.getElementById('edit-status');
  attachNominalValidation(editNominal);

  editForm.addEventListener('submit', async (event) => {
    event.preventDefault();
    if (!editForm.checkValidity()) {
      editForm.reportValidity();
      return;
    }

    const data = new FormData(editForm);
    const nominal = parseNominalInput(data.get('nominal'));
    if (!Number.isFinite(nominal) || nominal <= 0) {
      editNominal.setCustomValidity('Nominal harus lebih dari 0.');
      syncAria(editNominal, true);
      editNominal.focus();
      return;
    }

    const updated = {
      id: String(data.get('id') || '').trim(),
      tanggal: String(data.get('tanggal') || '').trim(),
      kategori: String(data.get('kategori') || '').trim(),
      deskripsi: String(data.get('deskripsi') || '').trim(),
      nominal,
      metode: String(data.get('metode') || 'QRIS').trim(),
      catatan: String(data.get('catatan') || '').trim(),
    };

    editSaveBtn.disabled = true;
    editSaveBtn.textContent = 'Menyimpan...';
    setDialogStatus(editStatus, '', '');

    try {
      await updateExpense(updated);
      editDialog.close('saved');
      showToast(`Perubahan disimpan: ${updated.deskripsi}`, 'success');
    } catch (err) {
      setDialogStatus(editStatus, 'error', err.message || 'Gagal menyimpan perubahan.');
    } finally {
      editSaveBtn.disabled = false;
      editSaveBtn.textContent = 'Simpan Perubahan';
    }
  });

  // 3. Settings dialog
  const settingsDialog = document.getElementById('settings-dialog');
  const settingsForm = document.getElementById('settings-form');
  const urlInput = document.getElementById('setting-url');
  const tokenInput = document.getElementById('setting-token');
  const budgetInput = document.getElementById('setting-budget');
  const statusEl = document.getElementById('settings-status');
  const testBtn = document.getElementById('btn-test-connection');
  const pushBtn = document.getElementById('btn-push-local');
  const disconnectBtn = document.getElementById('btn-disconnect-sheets');
  const saveBtn = document.getElementById('btn-save-settings');
  const toggleTokenBtn = document.getElementById('toggle-token-btn');

  attachNominalValidation(budgetInput, { allowEmpty: true });

  // Isi ulang nilai saat modal pengaturan dibuka
  const observer = new MutationObserver(() => {
    if (settingsDialog.hasAttribute('open')) {
      populateSettingsDialog();
    }
  });
  observer.observe(settingsDialog, { attributes: true, attributeFilter: ['open'] });

  urlInput.addEventListener('input', refreshSettingsDialogButtons);

  toggleTokenBtn.addEventListener('click', () => {
    const show = tokenInput.type === 'password';
    tokenInput.type = show ? 'text' : 'password';
    toggleTokenBtn.setAttribute('aria-pressed', String(show));
    toggleTokenBtn.setAttribute('aria-label', show ? 'Sembunyikan token' : 'Tampilkan token');
    toggleTokenBtn.textContent = show ? 'Tutup' : 'Lihat';
  });

  testBtn.addEventListener('click', async () => {
    const url = urlInput.value.trim();
    const token = tokenInput.value.trim();
    if (!url) {
      setDialogStatus(statusEl, 'error', 'Isi URL Web App terlebih dahulu sebelum menguji koneksi.');
      urlInput.focus();
      return;
    }

    testBtn.disabled = true;
    setDialogStatus(statusEl, 'info', 'Menguji koneksi ke Google Apps Script...');

    try {
      const info = await SheetsClient.ping(url, token);
      const versionTag = info.version ? `v${info.version}` : 'v1.0.0';
      let qrisNote = 'Auto-QRIS belum aktif (perbarui & deploy New version Code.gs v1.2.0).';
      if (info.supportsNotificationIngest) {
        qrisNote = info.supportsCrossAppDedup
          ? 'Auto-QRIS + Anti-Duplikat Lintas App aktif.'
          : 'Auto-QRIS aktif (tersedia update v1.2.0 untuk anti-duplikat lintas app & GoFood).';
      }
      setDialogStatus(
        statusEl,
        'success',
        `Terhubung ke "${info.spreadsheetName}" (sheet "${info.sheetName}", ${info.totalRows} baris • ${versionTag} • ${qrisNote})`,
      );
    } catch (err) {
      setDialogStatus(statusEl, 'error', err.message || 'Koneksi gagal.');
    } finally {
      testBtn.disabled = false;
    }
  });

  pushBtn.addEventListener('click', async () => {
    const url = urlInput.value.trim();
    const token = tokenInput.value.trim();
    const localItems = loadLocalItems();
    if (!url || localItems.length === 0) return;

    pushBtn.disabled = true;
    setDialogStatus(statusEl, 'info', `Mengirim ${localItems.length} transaksi lokal ke Google Sheets...`);

    try {
      const res = await SheetsClient.bulkCreate(url, token, localItems.slice(0, 200));
      setDialogStatus(
        statusEl,
        'success',
        `Migrasi selesai: ${res.addedCount} ditambahkan, ${res.skippedCount} sudah ada sebelumnya.`,
      );
      if (isSheetsConnected()) {
        await syncFromSheets({ silent: true });
      }
    } catch (err) {
      setDialogStatus(statusEl, 'error', err.message || 'Gagal migrasi data lokal.');
    } finally {
      pushBtn.disabled = false;
    }
  });

  disconnectBtn.addEventListener('click', () => {
    saveLocalConfig({
      ...state.config,
      webAppUrl: '',
      token: '',
    });
    settingsDialog.close('disconnected');
    syncFromSheets({ silent: true });
    showToast('Beralih ke Mode Lokal. Data lokal Anda tetap aman.', 'info');
  });

  settingsForm.addEventListener('submit', async (event) => {
    event.preventDefault();
    if (!settingsForm.checkValidity()) {
      settingsForm.reportValidity();
      return;
    }

    let webAppUrl = urlInput.value.trim();
    const token = tokenInput.value.trim();
    const rawBudget = budgetInput.value.trim();
    const dailyBudget = rawBudget ? (parseNominalInput(rawBudget) || 0) : 0;

    saveBtn.disabled = true;
    saveBtn.textContent = 'Menyimpan...';

    if (webAppUrl) {
      setDialogStatus(statusEl, 'info', 'Memverifikasi koneksi Google Sheets...');
      try {
        webAppUrl = normalizeWebAppUrl(webAppUrl);
        await SheetsClient.ping(webAppUrl, token);
      } catch (err) {
        setDialogStatus(statusEl, 'error', err.message || 'URL atau token tidak valid.');
        saveBtn.disabled = false;
        saveBtn.textContent = 'Simpan Pengaturan';
        return;
      }
    }

    saveLocalConfig({ webAppUrl, token, dailyBudget });
    saveBtn.disabled = false;
    saveBtn.textContent = 'Simpan Pengaturan';
    settingsDialog.close('saved');

    await syncFromSheets({ silent: true });
    showToast(
      webAppUrl ? 'Pengaturan disimpan & terhubung ke Google Sheets.' : 'Pengaturan disimpan (Mode Lokal).',
      'success',
    );
  });

  // 4. Guide dialog: salin kode Code.gs, konfigurasi MacroDroid, dan Simulator QRIS
  const guideDialog = document.getElementById('guide-dialog');
  const copyGasBtn = document.getElementById('btn-copy-gas');
  const copyGasStatus = document.getElementById('guide-copy-status');
  copyGasBtn.addEventListener('click', async () => {
    copyGasBtn.disabled = true;
    copyGasStatus.textContent = 'Memuat kode...';
    try {
      if (!state.cachedGasCode) {
        const res = await fetch('./apps-script/Code.gs', { signal: AbortSignal.timeout(8_000) });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        state.cachedGasCode = await res.text();
      }
      await navigator.clipboard.writeText(state.cachedGasCode);
      copyGasStatus.textContent = 'Kode Code.gs berhasil disalin ke clipboard!';
    } catch {
      copyGasStatus.textContent = 'Gagal menyalin otomatis. Buka file apps-script/Code.gs secara manual.';
    } finally {
      copyGasBtn.disabled = false;
    }
  });

  const endpointTextEl = document.getElementById('macrodroid-endpoint-text');
  const tokenHintEl = document.getElementById('macrodroid-token-hint');
  const copyMacroBtn = document.getElementById('btn-copy-macrodroid');
  const copyTaskerBtn = document.getElementById('btn-copy-tasker-json');
  const qrisCopyStatus = document.getElementById('guide-qris-copy-status');

  const updateMacrodroidPreview = () => {
    if (endpointTextEl) {
      endpointTextEl.textContent =
        state.config.webAppUrl || 'https://script.google.com/macros/s/.../exec (atur di Pengaturan)';
    }
    if (tokenHintEl) {
      tokenHintEl.textContent = state.config.token
        ? '(gunakan Token Rahasia Anda di Pengaturan)'
        : 'GANTI_TOKEN_RAHASIA_ANDA';
    }
  };

  updateMacrodroidPreview();
  if (guideDialog) {
    const guideObserver = new MutationObserver(() => {
      if (guideDialog.hasAttribute('open')) {
        updateMacrodroidPreview();
      }
    });
    guideObserver.observe(guideDialog, { attributes: true, attributeFilter: ['open'] });
  }

  copyMacroBtn?.addEventListener('click', async () => {
    const targetUrl = state.config.webAppUrl || 'https://script.google.com/macros/s/DEPLOYMENT_ID/exec';
    const summary = [
      '=== Konfigurasi MacroDroid Auto-QRIS KasHarian ===',
      'Trigger: Device Events -> Notification -> Notification Received (pilih aplikasi bank & e-wallet)',
      'Action: Web Interactions -> HTTP Request',
      'Method: POST',
      `URL: ${targetUrl}`,
      'Tab Query Params:',
      '  action = ingest_notification',
      '  token = <ISI_TOKEN_RAHASIA_ANDA>',
      '  app = [not_app_name]',
      '  title = [not_title]',
      '  text = [notification]',
      '  bigText = [not_text_big]',
    ].join('\n');

    try {
      await navigator.clipboard.writeText(summary);
      if (qrisCopyStatus) qrisCopyStatus.textContent = 'Ringkasan MacroDroid berhasil disalin!';
    } catch {
      if (qrisCopyStatus) qrisCopyStatus.textContent = 'Gagal menyalin ke clipboard.';
    }
  });

  copyTaskerBtn?.addEventListener('click', async () => {
    const jsonTemplate = JSON.stringify(
      {
        action: 'ingest_notification',
        token: '<ISI_TOKEN_RAHASIA_ANDA>',
        app: '%evtprm1',
        title: '%evtprm2',
        text: '%evtprm3',
        filterMode: 'qris_smart',
      },
      null,
      2,
    );

    try {
      await navigator.clipboard.writeText(jsonTemplate);
      if (qrisCopyStatus) qrisCopyStatus.textContent = 'Template JSON (Tasker/Automate) berhasil disalin!';
    } catch {
      if (qrisCopyStatus) qrisCopyStatus.textContent = 'Gagal menyalin template JSON.';
    }
  });

  const simAppInput = document.getElementById('sim-app');
  const simTitleInput = document.getElementById('sim-title');
  const simTextInput = document.getElementById('sim-text');
  const simModeSelect = document.getElementById('sim-filter-mode');
  const simPreviewBtn = document.getElementById('btn-sim-preview');
  const simSendBtn = document.getElementById('btn-sim-send');
  const simResultEl = document.getElementById('sim-result');

  const renderSimResult = (tone, lines) => {
    if (!simResultEl) return;
    if (!lines || lines.length === 0) {
      simResultEl.hidden = true;
      simResultEl.replaceChildren();
      delete simResultEl.dataset.tone;
      return;
    }
    simResultEl.hidden = false;
    simResultEl.dataset.tone = tone;
    const nodes = lines.map((line, idx) => {
      const p = document.createElement('p');
      if (idx === 0) p.className = 'sim-result-lead';
      p.textContent = line;
      return p;
    });
    simResultEl.replaceChildren(...nodes);
  };

  const readSimulatorInput = () => ({
    app: simAppInput?.value.trim() || '',
    title: simTitleInput?.value.trim() || '',
    text: simTextInput?.value.trim() || '',
    filterMode: simModeSelect?.value || 'qris_smart',
  });

  document.querySelectorAll('[data-sim-preset]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const preset = SIM_PRESETS[btn.dataset.simPreset];
      if (!preset) return;
      if (simAppInput) simAppInput.value = preset.app;
      if (simTitleInput) simTitleInput.value = preset.title;
      if (simTextInput) simTextInput.value = preset.text;
      renderSimResult('', []);
    });
  });

  simPreviewBtn?.addEventListener('click', async () => {
    const input = readSimulatorInput();
    if (!input.title && !input.text) {
      renderSimResult('info', ['Isi judul/isi notifikasi terlebih dahulu atau klik salah satu contoh di atas.']);
      return;
    }

    if (isSheetsConnected()) {
      simPreviewBtn.disabled = true;
      renderSimResult('info', ['Menguji parser di Google Apps Script...']);
      try {
        const res = await SheetsClient.ingestNotification(state.config.webAppUrl, state.config.token, {
          ...input,
          dryRun: true,
        });
        if (res.status === 'dry_run' && res.item) {
          renderSimResult('success', [
            `Cocok (Server Apps Script): ${res.item.deskripsi} — ${formatRupiah(res.item.nominal)}`,
            `Kategori: ${res.item.kategori} • Metode: ${res.item.metode} • Tanggal: ${DateCal.formatDisplayDate(res.item.tanggal)}`,
            `Catatan: ${res.item.catatan}`,
          ]);
        } else {
          renderSimResult('info', [`Diabaikan (Server Apps Script): ${res.reason || 'Tidak cocok sebagai pembayaran.'}`]);
        }
      } catch (err) {
        if (/tidak dikenali|UNKNOWN_ACTION/i.test(err?.message || '')) {
          const localParsed = parseNotificationPreview(input);
          if (localParsed.matched) {
            renderSimResult('info', [
              'Server Apps Script masih versi lama (v1.0.0) — salin & deploy New version Code.gs v1.2.0.',
              `Simulasi lokal: ${localParsed.item.deskripsi} — ${formatRupiah(localParsed.item.nominal)} (${localParsed.item.kategori}, ${localParsed.item.metode})`,
            ]);
          } else {
            renderSimResult('info', [
              'Server Apps Script masih versi lama (v1.0.0) — salin & deploy New version Code.gs v1.2.0.',
              `Simulasi lokal: Diabaikan (${localParsed.reason})`,
            ]);
          }
        } else {
          renderSimResult('error', [err?.message || 'Gagal menguji parser di server Apps Script.']);
        }
      } finally {
        simPreviewBtn.disabled = false;
      }
      return;
    }

    const parsed = parseNotificationPreview(input);
    if (parsed.matched) {
      renderSimResult('success', [
        `Cocok (Simulasi Lokal): ${parsed.item.deskripsi} — ${formatRupiah(parsed.item.nominal)}`,
        `Kategori: ${parsed.item.kategori} • Metode: ${parsed.item.metode} • Tanggal: ${DateCal.formatDisplayDate(parsed.item.tanggal)}`,
        `Catatan: ${parsed.item.catatan}`,
      ]);
    } else {
      renderSimResult('info', [`Diabaikan: ${parsed.reason}`]);
    }
  });

  simSendBtn?.addEventListener('click', async () => {
    const input = readSimulatorInput();
    if (!input.title && !input.text) {
      renderSimResult('info', ['Isi judul/isi notifikasi terlebih dahulu atau klik salah satu contoh di atas.']);
      return;
    }

    simSendBtn.disabled = true;
    try {
      if (isSheetsConnected()) {
        renderSimResult('info', ['Mengirim notifikasi simulasi ke Google Sheets...']);
        const res = await SheetsClient.ingestNotification(state.config.webAppUrl, state.config.token, {
          ...input,
          dryRun: false,
        });
        if (res.status === 'saved' && res.item) {
          await syncFromSheets({ silent: true });
          renderSimResult('success', [
            `Tersimpan ke Google Sheets: ${res.item.deskripsi} — ${formatRupiah(res.item.nominal)}`,
            `Kategori: ${res.item.kategori} • Metode: ${res.item.metode} • ID: ${res.item.id}`,
            `Catatan: ${res.item.catatan}`,
          ]);
        } else if (res.status === 'duplicate' && res.merged && res.item) {
          await syncFromSheets({ silent: true });
          renderSimResult('success', [
            `Digabung lintas aplikasi ke ${res.duplicateOf}: ${res.item.deskripsi} — ${formatRupiah(res.item.nominal)}`,
            `Kategori: ${res.item.kategori} • Metode: ${res.item.metode}`,
            `Catatan: ${res.item.catatan}`,
          ]);
        } else if (res.status === 'duplicate') {
          renderSimResult(
            'info',
            [
              `Dilewati (duplikat dari ${res.duplicateOf || 'transaksi sebelumnya'}).`,
              res.item ? `${res.item.deskripsi} — ${formatRupiah(res.item.nominal)}` : '',
            ].filter(Boolean),
          );
        } else {
          renderSimResult('info', [`Diabaikan: ${res.reason || 'Notifikasi tidak cocok sebagai pembayaran.'}`]);
        }
        return;
      }

      const parsed = parseNotificationPreview(input);
      if (!parsed.matched) {
        renderSimResult('info', [`Diabaikan: ${parsed.reason}`]);
        return;
      }

      const nowMs = Date.now();
      const targetDesc = parsed.item.deskripsi.trim().toLowerCase();
      const dupItem = state.items.find((x) => {
        if (x.id === parsed.item.id) return true;
        const sameCore =
          x.tanggal === parsed.item.tanggal &&
          Number(x.nominal) === parsed.item.nominal &&
          x.metode === parsed.item.metode &&
          String(x.deskripsi || '').trim().toLowerCase() === targetDesc;
        if (!sameCore) return false;
        const createdMs = Date.parse(x.createdAt || '');
        return Number.isFinite(createdMs) && Math.abs(nowMs - createdMs) <= 120_000;
      });
      if (dupItem) {
        renderSimResult('info', [
          `Dilewati (duplikat transaksi lokal ${dupItem.id}).`,
          `${parsed.item.deskripsi} — ${formatRupiah(parsed.item.nominal)}`,
        ]);
        return;
      }

      const saved = await createExpense(parsed.item);
      renderSimResult('success', [
        `Tersimpan (Mode Lokal): ${saved.deskripsi} — ${formatRupiah(saved.nominal)}`,
        `Kategori: ${saved.kategori} • Metode: ${saved.metode} • Tanggal: ${DateCal.formatDisplayDate(saved.tanggal)}`,
        `Catatan: ${saved.catatan}`,
      ]);
    } catch (err) {
      renderSimResult('error', [err?.message || 'Gagal memproses notifikasi simulasi.']);
    } finally {
      simSendBtn.disabled = false;
    }
  });
}

/* ==========================================================================
   11. Ekspor CSV (UTF-8 BOM dengan TextEncoder + anti formula injection)
   ========================================================================== */

function csvSafeCell(value) {
  let str = String(value ?? '').replace(/\r?\n/g, ' ');
  if (/^[=+\-@\t]/.test(str)) {
    str = `'${str}`;
  }
  return `"${str.replace(/"/g, '""')}"`;
}

function exportFilteredCsv() {
  const rows = getFilteredItems();
  if (rows.length === 0) {
    showToast('Tidak ada data pada filter aktif untuk diekspor.', 'info');
    return;
  }

  const header = ['ID', 'Tanggal', 'Kategori', 'Deskripsi', 'Nominal', 'Metode', 'Catatan'];
  const lines = [
    header.map(csvSafeCell).join(','),
    ...rows.map((item) =>
      [
        item.id,
        item.tanggal,
        item.kategori,
        item.deskripsi,
        item.nominal,
        item.metode,
        item.catatan || '',
      ]
        .map(csvSafeCell)
        .join(','),
    ),
  ];

  // UTF-8 BOM agar Excel membuka huruf dan Rupiah tanpa mojibake
  const bytes = new TextEncoder().encode(`\uFEFF${lines.join('\r\n')}`);
  const blob = new Blob([bytes], { type: 'text/csv;charset=utf-8' });
  const blobUrl = URL.createObjectURL(blob);

  const link = document.createElement('a');
  const suffix = state.filters.month || DateCal.todayIso();
  link.href = blobUrl;
  link.download = `pengeluaran-${suffix}.csv`;
  document.body.append(link);
  link.click();
  link.remove();

  setTimeout(() => URL.revokeObjectURL(blobUrl), 2_000);
  showToast(`Berhasil mengekspor ${rows.length} transaksi ke CSV.`, 'success');
}

/* ==========================================================================
   12. Data Contoh (Mode Lokal) & Event Handlers Utama
   ========================================================================== */

function seedDemoData() {
  if (isSheetsConnected() || state.items.length > 0) return;

  const days = DateCal.lastNDaysIso(5);
  const nowIso = new Date().toISOString();
  const sample = [
    {
      id: createExpenseId(),
      tanggal: days[4],
      kategori: 'Makan & Minum',
      deskripsi: 'Makan siang ayam geprek + es teh',
      nominal: 28000,
      metode: 'QRIS',
      catatan: 'Warung Mbak Yanti',
      createdAt: nowIso,
      updatedAt: nowIso,
    },
    {
      id: createExpenseId(),
      tanggal: days[4],
      kategori: 'Transportasi',
      deskripsi: 'Isi bensin motor Pertamax',
      nominal: 35000,
      metode: 'Tunai',
      catatan: 'SPBU terdekat',
      createdAt: nowIso,
      updatedAt: nowIso,
    },
    {
      id: createExpenseId(),
      tanggal: days[3],
      kategori: 'Belanja Harian',
      deskripsi: 'Sabun, beras 5kg, dan minyak goreng',
      nominal: 112000,
      metode: 'E-Wallet',
      catatan: 'Minimarket',
      createdAt: nowIso,
      updatedAt: nowIso,
    },
    {
      id: createExpenseId(),
      tanggal: days[2],
      kategori: 'Tagihan & Utilitas',
      deskripsi: 'Token listrik prabayar',
      nominal: 102500,
      metode: 'Transfer Bank',
      catatan: 'Token bulanan',
      createdAt: nowIso,
      updatedAt: nowIso,
    },
    {
      id: createExpenseId(),
      tanggal: days[0],
      kategori: 'Makan & Minum',
      deskripsi: 'Kopi susu gula aren',
      nominal: 22000,
      metode: 'QRIS',
      catatan: '',
      createdAt: nowIso,
      updatedAt: nowIso,
    },
  ];

  state.items = sample;
  saveLocalItems(state.items);
  state.filters.month = DateCal.currentYearMonth();
  document.getElementById('filter-month').value = state.filters.month;
  renderDashboard();
  showToast('5 contoh pengeluaran lokal ditambahkan.', 'success');
}

function setupMainForm(syncAria) {
  const form = document.getElementById('expense-form');
  const dateInput = document.getElementById('input-tanggal');
  const nominalInput = document.getElementById('input-nominal');
  const submitBtn = document.getElementById('submit-expense-btn');

  dateInput.value = DateCal.todayIso();
  attachNominalValidation(nominalInput);

  // Chip tambah nominal cepat (+10rb, +20rb, dst.)
  document.querySelectorAll('[data-add-amount]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const delta = Number(btn.dataset.addAmount) || 0;
      const current = parseNominalInput(nominalInput.value);
      const next = (Number.isFinite(current) ? current : 0) + delta;
      nominalInput.value = formatNominalDisplay(next);
      nominalInput.setCustomValidity('');
      syncAria(nominalInput, false);
    });
  });

  document.querySelector('[data-reset-amount]')?.addEventListener('click', () => {
    nominalInput.value = '';
    nominalInput.setCustomValidity('');
    syncAria(nominalInput, false);
    nominalInput.focus();
  });

  form.addEventListener('submit', async (event) => {
    event.preventDefault();
    if (!form.checkValidity()) {
      form.reportValidity();
      return;
    }

    const data = new FormData(form);
    const nominal = parseNominalInput(data.get('nominal'));
    if (!Number.isFinite(nominal) || nominal <= 0) {
      nominalInput.setCustomValidity('Masukkan nominal Rupiah lebih dari 0.');
      syncAria(nominalInput, true);
      nominalInput.focus();
      return;
    }

    const newItem = {
      id: createExpenseId(),
      tanggal: String(data.get('tanggal') || DateCal.todayIso()).trim(),
      kategori: String(data.get('kategori') || '').trim(),
      deskripsi: String(data.get('deskripsi') || '').trim(),
      nominal,
      metode: String(data.get('metode') || 'QRIS').trim(),
      catatan: String(data.get('catatan') || '').trim(),
    };

    submitBtn.disabled = true;
    submitBtn.textContent = isSheetsConnected() ? 'Menyimpan ke Sheets...' : 'Menyimpan...';

    try {
      await createExpense(newItem);

      // Pastikan filter bulan berpindah ke bulan transaksi yang baru ditambahkan agar langsung terlihat
      const itemMonth = newItem.tanggal.slice(0, 7);
      if (state.filters.month && state.filters.month !== itemMonth) {
        state.filters.month = itemMonth;
        document.getElementById('filter-month').value = itemMonth;
        renderDashboard();
      }

      const preservedDate = newItem.tanggal;
      const preservedMethod = newItem.metode;
      form.reset();
      dateInput.value = preservedDate;
      const methodRadio = form.querySelector(`input[name="metode"][value="${CSS.escape(preservedMethod)}"]`);
      if (methodRadio) methodRadio.checked = true;
      nominalInput.focus();
    } catch (err) {
      showToast(err.message || 'Gagal menyimpan pengeluaran.', 'error');
    } finally {
      submitBtn.disabled = false;
      submitBtn.textContent = 'Simpan Pengeluaran';
    }
  });
}

function setupFiltersAndUtilities() {
  const monthInput = document.getElementById('filter-month');
  const catSelect = document.getElementById('filter-category');
  const methodSelect = document.getElementById('filter-method');
  const queryInput = document.getElementById('filter-query');
  const sortSelect = document.getElementById('filter-sort');

  const currentMonth = DateCal.currentYearMonth();
  state.filters.month = currentMonth;
  monthInput.value = currentMonth;

  monthInput.addEventListener('change', () => {
    state.filters.month = monthInput.value;
    renderDashboard();
  });

  document.getElementById('btn-this-month')?.addEventListener('click', () => {
    const current = DateCal.currentYearMonth();
    state.filters.month = current;
    monthInput.value = current;
    renderDashboard();
  });

  catSelect.addEventListener('change', () => {
    state.filters.category = catSelect.value;
    renderHistoryTable();
  });

  methodSelect.addEventListener('change', () => {
    state.filters.method = methodSelect.value;
    renderHistoryTable();
  });

  queryInput.addEventListener('input', () => {
    state.filters.query = queryInput.value;
    renderHistoryTable();
  });

  sortSelect.addEventListener('change', () => {
    state.filters.sort = sortSelect.value;
    renderHistoryTable();
  });

  document.getElementById('btn-sync-now').addEventListener('click', () => {
    syncFromSheets({ silent: false });
  });

  document.getElementById('btn-export-csv').addEventListener('click', exportFilteredCsv);
  document.getElementById('btn-seed-demo').addEventListener('click', seedDemoData);
}

/* ==========================================================================
   13. Pengelola 2 Tab Utama (Input Cepat vs Statistik & Data)
   ========================================================================== */

function setupTabs() {
  const tablist = document.querySelector('.tablist');
  const tabs = [...document.querySelectorAll('.tablist .tab-btn')];
  const panels = [...document.querySelectorAll('.tab-panel')];
  if (!tablist || tabs.length === 0) return;

  const activateTab = (tabId, { focus = false, updateHash = true } = {}) => {
    const selectedTab = tabs.find((t) => t.id === tabId) || tabs[0];
    const targetPanelId = selectedTab.dataset.panel;

    for (const tab of tabs) {
      const isSelected = tab === selectedTab;
      tab.setAttribute('aria-selected', String(isSelected));
      tab.toggleAttribute('focusgroupstart', isSelected);
      if (tab.hasAttribute('tabindex')) {
        tab.tabIndex = isSelected ? 0 : -1;
      }
    }

    for (const panel of panels) {
      const isTarget = panel.id === targetPanelId;
      if (isTarget) {
        panel.hidden = false;
      } else {
        panel.hidden = 'until-found';
      }
    }

    try {
      selectedTab.scrollIntoView({ block: 'nearest', inline: 'nearest', container: 'nearest' });
    } catch {
      selectedTab.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }

    if (updateHash) {
      const nextHash = selectedTab.id === 'tab-stats' ? '#statistik' : '#input';
      if (window.location.hash !== nextHash) {
        history.replaceState(null, '', nextHash);
      }
    }

    if (focus) {
      selectedTab.focus();
    }
  };

  tabs.forEach((tab) => {
    tab.addEventListener('click', () => {
      activateTab(tab.id, { focus: false });
    });

    // Selection follows focus untuk navigasi panah keyboard
    tab.addEventListener('focus', () => {
      if (tab.getAttribute('aria-selected') !== 'true') {
        activateTab(tab.id, { focus: false });
      }
    });
  });

  // Sinkronisasi otomatis saat Ctrl+F find-in-page mencocokkan konten tersembunyi
  panels.forEach((panel) => {
    panel.addEventListener('beforematch', () => {
      const ownerTab = tabs.find((t) => t.dataset.panel === panel.id);
      if (ownerTab) {
        activateTab(ownerTab.id, { focus: false });
      }
    });
  });

  const openStatsFromButton = () => {
    activateTab('tab-stats', { focus: false });
    const reduceMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    window.scrollTo({ top: 0, behavior: reduceMotion ? 'auto' : 'smooth' });
  };

  document.getElementById('btn-go-stats')?.addEventListener('click', openStatsFromButton);
  document.getElementById('btn-last-open-stats')?.addEventListener('click', openStatsFromButton);

  if (window.location.hash === '#statistik') {
    activateTab('tab-stats', { focus: false, updateHash: false });
  } else {
    activateTab('tab-input', { focus: false, updateHash: false });
  }
}

/* ==========================================================================
   14. Bootstrapping
   ========================================================================== */

async function init() {
  await loadConditionalFeatures();

  state.config = loadLocalConfig();
  setupThemeController();
  setupTabs();
  const { syncAria } = setupFormValidationAndAria();
  setupMainForm(syncAria);
  setupFiltersAndUtilities();
  setupDialogs(syncAria);

  await syncFromSheets({ silent: true });

  document.addEventListener('visibilitychange', () => {
    if (
      document.visibilityState === 'visible' &&
      isSheetsConnected() &&
      !state.isSyncing &&
      !document.querySelector('dialog:modal') &&
      Date.now() - state.lastSyncedAt > 15_000
    ) {
      syncFromSheets({ silent: true });
    }
  });
}

init();
