/**
 * KasHarian — Dashboard Pengeluaran Interaktif × Google Spreadsheets
 * Vanilla ES Module tanpa build step.
 */

const STORAGE_CONFIG_KEY = 'kasharian_config_v1';
const STORAGE_DATA_KEY = 'kasharian_local_expenses_v1';
const THEME_STORAGE_KEY = 'kasharian_theme_v2';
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

const PAYMENT_METHODS = [
  'QRIS',
  'E-Wallet',
  'Transfer Bank',
  'Tunai',
  'Kartu',
];

const state = {
  config: structuredClone(DEFAULT_CONFIG),
  items: [],
  scope: 'month', // 'month' | 'all'
  trendMode: 'daily', // 'daily' | '7days' (khusus scope 'month')
  selectedDate: '', // YYYY-MM-DD saat user mengklik batang harian
  selectedTrendMonth: '', // YYYY-MM saat user mengklik batang bulanan di scope 'all'
  filters: {
    month: '',
    category: 'ALL',
    method: 'ALL',
    query: '',
    sort: 'newest',
  },
  topCategory: '',
  topMethod: '',
  highestMonth: '',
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

  await Promise.allSettled(tasks);
  installClosedByFallback();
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

  shiftYearMonth(yearMonthStr, deltaMonths) {
    if (!/^\d{4}-\d{2}$/.test(yearMonthStr)) return this.currentYearMonth();
    const [y, m] = yearMonthStr.split('-').map(Number);
    const probe = new Date(Date.UTC(y, m - 1 + deltaMonths, 1));
    const py = String(probe.getUTCFullYear());
    const pm = String(probe.getUTCMonth() + 1).padStart(2, '0');
    return `${py}-${pm}`;
  },

  daysInMonth(yearMonthStr) {
    if (!/^\d{4}-\d{2}$/.test(yearMonthStr)) return 30;
    if (typeof Temporal !== 'undefined') {
      return Temporal.PlainYearMonth.from(yearMonthStr).daysInMonth;
    }
    const [y, m] = yearMonthStr.split('-').map(Number);
    return new Date(Date.UTC(y, m, 0)).getUTCDate();
  },

  allDaysInMonthIso(yearMonthStr) {
    const totalDays = this.daysInMonth(yearMonthStr);
    const out = [];
    for (let day = 1; day <= totalDays; day += 1) {
      out.push(`${yearMonthStr}-${String(day).padStart(2, '0')}`);
    }
    return out;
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

  formatShortMonth(yearMonthStr) {
    if (!/^\d{4}-\d{2}$/.test(yearMonthStr)) return yearMonthStr;
    const [y, m] = yearMonthStr.split('-').map(Number);
    const shortMon = new Intl.DateTimeFormat('id-ID', {
      month: 'short',
      timeZone: 'UTC',
    }).format(new Date(Date.UTC(y, m - 1, 15, 12)));
    return `${shortMon} '${String(y).slice(-2)}`;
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
  if (n === 0) return '0';
  if (n >= 1_000_000) return `${(n / 1_000_000).toFixed(1).replace(/\.0$/, '')}jt`;
  if (n >= 1_000) return `${Math.round(n / 1_000)}rb`;
  return `${n}`;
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
   4. Validasi Form Interaktif & Sinkronisasi ARIA (Modal Pengaturan & Edit)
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

  const isFieldUserInvalid = (el) => (
    supportsUserInvalid ? el.matches(':user-invalid') : el.classList.contains('user-invalid-fallback')
  );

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
   5. Tema 3-State (Default Pastel Terang / Ikuti Sistem / Gelap Lembut)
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
      if (saved === 'dark') return 'dark';
      if (saved === 'light dark') return 'system';
      return 'light';
    } catch {
      return 'light';
    }
  };

  const applyThemeUI = (mode) => {
    const metaValue = mode === 'system' ? 'light dark' : mode;
    if (meta) meta.content = metaValue;

    if (themeLightMeta && themeDarkMeta) {
      if (mode === 'dark') {
        themeLightMeta.content = '#121619';
        themeDarkMeta.content = '#121619';
      } else if (mode === 'light') {
        themeLightMeta.content = '#fbf8fb';
        themeDarkMeta.content = '#fbf8fb';
      } else {
        themeLightMeta.content = '#fbf8fb';
        themeDarkMeta.content = '#121619';
      }
    }

    const currentSystemText = darkQuery.matches ? 'Gelap Lembut' : 'Pastel Terang';
    if (systemLabel) {
      systemLabel.textContent = `Ikuti Sistem (saat ini ${currentSystemText})`;
    }

    radios.forEach((radio) => {
      radio.checked = radio.value === mode;
    });
  };

  const setThemeMode = (mode) => {
    try {
      const storedVal = mode === 'system' ? 'light dark' : mode;
      localStorage.setItem(THEME_STORAGE_KEY, storedVal);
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
  toast.style.insetBlockEnd = `calc(1rem + ${stackIndex * 4.4}rem)`;
  state.activeToasts.push(toast);

  const repositionToasts = () => {
    state.activeToasts.forEach((node, idx) => {
      node.style.insetBlockEnd = `calc(1rem + ${idx * 4.4}rem)`;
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
   8. Scope & Cross-Filter Helpers
   ========================================================================== */

function setConnectionBadge(status, labelText) {
  const badge = document.getElementById('connection-badge');
  if (!badge) return;
  badge.dataset.status = status;
  badge.textContent = labelText;
}

function getCategoryIndex(category) {
  const idx = CATEGORIES.indexOf(category);
  return idx >= 0 ? idx : CATEGORIES.length - 1;
}

function getMethodIndex(method) {
  const idx = PAYMENT_METHODS.indexOf(method);
  return idx >= 0 ? idx : PAYMENT_METHODS.length - 1;
}

function getScopeItems() {
  if (state.scope === 'all') {
    return state.items;
  }
  const activeMonth = state.filters.month || DateCal.currentYearMonth();
  return state.items.filter((item) => String(item.tanggal || '').startsWith(activeMonth));
}

function getFilteredItems() {
  const { category, method, query, sort } = state.filters;
  const q = query.trim().toLowerCase();
  const base = getScopeItems();

  const filtered = base.filter((item) => {
    if (state.scope === 'month' && state.selectedDate && item.tanggal !== state.selectedDate) return false;
    if (state.scope === 'all' && state.selectedTrendMonth && !String(item.tanggal || '').startsWith(state.selectedTrendMonth)) {
      return false;
    }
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

function hasActiveSubFilters() {
  return Boolean(
    state.filters.category !== 'ALL' ||
    state.filters.method !== 'ALL' ||
    state.filters.query.trim() !== '' ||
    (state.scope === 'month' && state.selectedDate) ||
    (state.scope === 'all' && state.selectedTrendMonth),
  );
}

function syncFilterControlsFromState() {
  const catEl = document.getElementById('filter-category');
  const metEl = document.getElementById('filter-method');
  const queryEl = document.getElementById('filter-query');
  const sortEl = document.getElementById('filter-sort');
  const monthEl = document.getElementById('filter-month');
  if (catEl) catEl.value = state.filters.category;
  if (metEl) metEl.value = state.filters.method;
  if (queryEl) queryEl.value = state.filters.query;
  if (sortEl) sortEl.value = state.filters.sort;
  if (monthEl && state.filters.month) monthEl.value = state.filters.month;
}

function resetAllSubFilters() {
  state.filters.category = 'ALL';
  state.filters.method = 'ALL';
  state.filters.query = '';
  state.selectedDate = '';
  state.selectedTrendMonth = '';
  syncFilterControlsFromState();
  renderDashboard();
}

function toggleCategoryFilter(category) {
  state.filters.category = state.filters.category === category ? 'ALL' : category;
  syncFilterControlsFromState();
  renderDashboard();
}

function toggleMethodFilter(method) {
  state.filters.method = state.filters.method === method ? 'ALL' : method;
  syncFilterControlsFromState();
  renderDashboard();
}

function jumpToMonth(yearMonth) {
  if (!/^\d{4}-\d{2}$/.test(yearMonth)) return;
  state.scope = 'month';
  state.filters.month = yearMonth;
  state.selectedDate = '';
  state.selectedTrendMonth = '';
  syncScopeUI();
  syncFilterControlsFromState();
  renderDashboard();
}

function syncScopeUI({ updateHash = true } = {}) {
  const isMonth = state.scope === 'month';
  const monthBtn = document.getElementById('scope-month-btn');
  const allBtn = document.getElementById('scope-all-btn');
  const monthNav = document.getElementById('month-nav-group');
  const rangeBadge = document.getElementById('all-range-badge');
  const trendToggle = document.getElementById('trend-mode-toggle');

  if (monthBtn) monthBtn.setAttribute('aria-selected', String(isMonth));
  if (allBtn) allBtn.setAttribute('aria-selected', String(!isMonth));
  if (monthNav) monthNav.hidden = !isMonth;
  if (rangeBadge) rangeBadge.hidden = isMonth;
  if (trendToggle) trendToggle.hidden = !isMonth;

  if (updateHash) {
    const nextHash = isMonth ? '#bulan-ini' : '#keseluruhan';
    if (window.location.hash !== nextHash) {
      history.replaceState(null, '', nextHash);
    }
  }
}

/* ==========================================================================
   9. Interactive Dashboard Rendering (Hero, KPIs, Donut, Trend, Methods, Table)
   ========================================================================== */

function computeMonthlyBuckets(items) {
  const byMonth = new Map();
  for (const item of items) {
    const ym = String(item.tanggal || '').slice(0, 7);
    if (!/^\d{4}-\d{2}$/.test(ym)) continue;
    const prev = byMonth.get(ym) || { ym, total: 0, count: 0 };
    prev.total += Number(item.nominal) || 0;
    prev.count += 1;
    byMonth.set(ym, prev);
  }
  return [...byMonth.values()].toSorted((a, b) => a.ym.localeCompare(b.ym));
}

function renderDashboard() {
  const todayIso = DateCal.todayIso();
  const currentYm = DateCal.currentYearMonth();
  const activeMonth = state.filters.month || currentYm;
  const isMonthScope = state.scope === 'month';

  const thisMonthBtn = document.getElementById('btn-this-month');
  if (thisMonthBtn) {
    thisMonthBtn.hidden = !isMonthScope || activeMonth === currentYm;
  }

  const scopeItems = getScopeItems();
  const scopeTotal = scopeItems.reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);
  const allMonths = computeMonthlyBuckets(state.items);

  // All-time date range badge
  const rangeBadge = document.getElementById('all-range-badge');
  if (rangeBadge) {
    if (allMonths.length >= 2) {
      rangeBadge.textContent = `${DateCal.formatShortMonth(allMonths[0].ym)} – ${DateCal.formatShortMonth(allMonths[allMonths.length - 1].ym)} • ${allMonths.length} bulan`;
    } else if (allMonths.length === 1) {
      rangeBadge.textContent = `${DateCal.formatDisplayMonth(allMonths[0].ym)} • 1 bulan`;
    } else {
      rangeBadge.textContent = 'Belum ada data tercatat';
    }
  }

  // Category aggregation
  const groupedByCat = Object.groupBy(scopeItems, (item) => item.kategori || 'Lainnya');
  const categoryStats = CATEGORIES
    .filter((cat) => Object.hasOwn(groupedByCat, cat))
    .map((cat) => {
      const list = groupedByCat[cat] ?? [];
      const total = list.reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);
      return { category: cat, count: list.length, total };
    })
    .toSorted((a, b) => b.total - a.total);

  // Payment method aggregation
  const groupedByMethod = Object.groupBy(scopeItems, (item) => item.metode || 'QRIS');
  const methodKeys = [...new Set([...PAYMENT_METHODS, ...Object.keys(groupedByMethod)])];
  const methodStats = methodKeys
    .filter((m) => Object.hasOwn(groupedByMethod, m))
    .map((method) => {
      const list = groupedByMethod[method] ?? [];
      const total = list.reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);
      return { method, count: list.length, total };
    })
    .toSorted((a, b) => b.total - a.total);

  const topCat = categoryStats[0] || null;
  const topMethod = methodStats[0] || null;
  const maxTx = scopeItems.toSorted((a, b) => (Number(b.nominal) || 0) - (Number(a.nominal) || 0))[0] || null;

  state.topCategory = topCat ? topCat.category : '';
  state.topMethod = topMethod ? topMethod.method : '';

  // Hero & Side Mini-Panel
  const heroEyebrow = document.getElementById('hero-eyebrow');
  const heroHeading = document.getElementById('dashboard-heading');
  const heroAmount = document.getElementById('hero-total-amount');
  const heroDelta = document.getElementById('hero-delta-chip');
  const heroSubline = document.getElementById('hero-subline');
  const sideLabel = document.getElementById('hero-side-label');
  const sideCount = document.getElementById('hero-side-count');
  const sideValue = document.getElementById('hero-side-value');
  const sideFoot = document.getElementById('hero-side-foot');
  const budgetWrap = document.getElementById('budget-progress-wrap');
  const budgetFill = document.getElementById('budget-progress-fill');
  const budgetLabel = document.getElementById('budget-progress-label');

  const kpi1Label = document.getElementById('kpi-1-label');
  const kpi1Value = document.getElementById('kpi-1-value');
  const kpi1Meta = document.getElementById('kpi-1-meta');
  const kpi2Value = document.getElementById('kpi-2-value');
  const kpi2Meta = document.getElementById('kpi-2-meta');
  const kpi3Card = document.getElementById('kpi-card-3');
  const kpi3Label = document.getElementById('kpi-3-label');
  const kpi3Value = document.getElementById('kpi-3-value');
  const kpi3Meta = document.getElementById('kpi-3-meta');
  const kpi4Value = document.getElementById('kpi-4-value');
  const kpi4Meta = document.getElementById('kpi-4-meta');

  if (isMonthScope) {
    const elapsedDays = activeMonth === currentYm
      ? Number(todayIso.slice(8, 10)) || 1
      : DateCal.daysInMonth(activeMonth);
    const avgPerDay = scopeTotal / Math.max(1, elapsedDays);

    heroEyebrow.textContent = activeMonth === currentYm ? 'Ringkasan Bulan Ini' : 'Ringkasan Bulan Dipilih';
    heroHeading.textContent = `Pengeluaran ${DateCal.formatDisplayMonth(activeMonth)}`;
    heroAmount.textContent = formatRupiah(scopeTotal);
    heroSubline.textContent = `${scopeItems.length} transaksi • rata-rata ${formatRupiah(avgPerDay)}/hari`;

    // Comparison vs previous month
    const prevYm = DateCal.shiftYearMonth(activeMonth, -1);
    const prevTotal = state.items
      .filter((item) => String(item.tanggal || '').startsWith(prevYm))
      .reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);

    if (prevTotal > 0) {
      const pctDiff = Math.round(((scopeTotal - prevTotal) / prevTotal) * 100);
      heroDelta.hidden = false;
      if (pctDiff < 0) {
        heroDelta.dataset.trend = 'down';
        heroDelta.textContent = `↓ ${Math.abs(pctDiff)}% dari ${DateCal.formatShortMonth(prevYm)}`;
      } else if (pctDiff > 0) {
        heroDelta.dataset.trend = 'up';
        heroDelta.textContent = `↑ ${pctDiff}% dari ${DateCal.formatShortMonth(prevYm)}`;
      } else {
        heroDelta.dataset.trend = 'neutral';
        heroDelta.textContent = `Sama dengan ${DateCal.formatShortMonth(prevYm)}`;
      }
    } else {
      heroDelta.hidden = true;
    }

    // Side card: Hari Ini + daily budget progress
    const todayItems = state.items.filter((item) => item.tanggal === todayIso);
    const todayTotal = todayItems.reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);
    sideLabel.textContent = `Hari Ini (${DateCal.formatDisplayDate(todayIso)})`;
    sideCount.textContent = `${todayItems.length} transaksi`;
    sideValue.textContent = formatRupiah(todayTotal);

    const dailyBudget = Number(state.config.dailyBudget) || 0;
    if (dailyBudget > 0) {
      const pct = Math.round((todayTotal / dailyBudget) * 100);
      budgetWrap.hidden = false;
      budgetWrap.classList.toggle('is-over', todayTotal > dailyBudget);
      budgetFill.style.inlineSize = `${Math.min(100, Math.max(0, pct))}%`;
      budgetLabel.textContent = `${pct}% dari batas ${formatRupiah(dailyBudget)}`;
      sideFoot.hidden = true;
    } else {
      budgetWrap.hidden = true;
      sideFoot.hidden = false;
      sideFoot.textContent = 'Atur target anggaran harian di menu Pengaturan';
    }

    // KPI 1: Rata-rata Harian
    kpi1Label.textContent = 'Rata-rata Harian';
    kpi1Value.textContent = formatRupiah(avgPerDay);
    kpi1Meta.textContent = activeMonth === currentYm
      ? `Dari ${elapsedDays} hari berjalan bulan ini`
      : `Dari ${elapsedDays} hari pada bulan tersebut`;

    // KPI 3: Metode Terbanyak (clickable)
    state.highestMonth = '';
    kpi3Card.setAttribute('role', 'button');
    kpi3Card.tabIndex = 0;
    kpi3Card.setAttribute('aria-label', 'Filter berdasarkan metode pembayaran terbanyak');
    kpi3Label.textContent = 'Metode Terbanyak';
    if (topMethod && scopeTotal > 0) {
      const share = Math.round((topMethod.total / scopeTotal) * 100);
      kpi3Value.textContent = topMethod.method;
      kpi3Meta.textContent = `${formatRupiah(topMethod.total)} (${share}% • ${topMethod.count}×)`;
    } else {
      kpi3Value.textContent = 'Belum ada data';
      kpi3Meta.textContent = '0 transaksi';
    }
  } else {
    // Scope: Keseluruhan
    const activeMonthsCount = Math.max(1, allMonths.length);
    const avgPerMonth = allMonths.length > 0 ? scopeTotal / activeMonthsCount : 0;
    const currentMonthItems = state.items.filter((item) => String(item.tanggal || '').startsWith(currentYm));
    const currentMonthTotal = currentMonthItems.reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);
    const currentMonthShare = scopeTotal > 0 ? Math.round((currentMonthTotal / scopeTotal) * 100) : 0;

    heroEyebrow.textContent = 'Ringkasan Keseluruhan';
    heroHeading.textContent = 'Total Pengeluaran Keseluruhan';
    heroAmount.textContent = formatRupiah(scopeTotal);
    heroSubline.textContent = `${scopeItems.length} transaksi • ${allMonths.length} bulan tercatat • rata-rata ${formatRupiah(avgPerMonth)}/bulan`;

    if (scopeTotal > 0 && currentMonthTotal > 0) {
      heroDelta.hidden = false;
      heroDelta.dataset.trend = 'neutral';
      heroDelta.textContent = `Bulan ini ${currentMonthShare}% dari total`;
    } else {
      heroDelta.hidden = true;
    }

    // Side card: Bulan Ini vs Keseluruhan
    sideLabel.textContent = `Bulan Ini (${DateCal.formatShortMonth(currentYm)})`;
    sideCount.textContent = `${currentMonthItems.length} transaksi`;
    sideValue.textContent = formatRupiah(currentMonthTotal);
    budgetWrap.hidden = true;
    sideFoot.hidden = false;
    sideFoot.textContent = scopeTotal > 0
      ? `Menyumbang ${currentMonthShare}% dari seluruh pengeluaran`
      : 'Belum ada transaksi bulan ini';

    // KPI 1: Rata-rata Bulanan
    kpi1Label.textContent = 'Rata-rata Bulanan';
    kpi1Value.textContent = formatRupiah(avgPerMonth);
    kpi1Meta.textContent = allMonths.length > 0
      ? `Dari ${allMonths.length} bulan aktif`
      : 'Belum ada data bulanan';

    // KPI 3: Bulan Tertinggi (klik untuk langsung loncat ke bulan tersebut!)
    const highestBucket = allMonths.toSorted((a, b) => b.total - a.total)[0] || null;
    state.highestMonth = highestBucket ? highestBucket.ym : '';
    kpi3Label.textContent = 'Bulan Tertinggi';
    if (highestBucket) {
      kpi3Card.setAttribute('role', 'button');
      kpi3Card.tabIndex = 0;
      kpi3Card.setAttribute('aria-label', `Buka detail bulan ${DateCal.formatDisplayMonth(highestBucket.ym)}`);
      kpi3Value.textContent = DateCal.formatShortMonth(highestBucket.ym);
      kpi3Meta.textContent = `${formatRupiah(highestBucket.total)} (${highestBucket.count}×) • ketuk untuk buka`;
    } else {
      kpi3Card.removeAttribute('role');
      kpi3Card.removeAttribute('tabindex');
      kpi3Value.textContent = 'Belum ada data';
      kpi3Meta.textContent = '0 transaksi';
    }
  }

  // KPI 2: Kategori Terbesar (berlaku di kedua scope)
  if (topCat && scopeTotal > 0) {
    const share = Math.round((topCat.total / scopeTotal) * 100);
    kpi2Value.textContent = topCat.category;
    kpi2Meta.textContent = `${formatRupiah(topCat.total)} (${share}% porsi)`;
  } else {
    kpi2Value.textContent = 'Belum ada data';
    kpi2Meta.textContent = '0% dari total';
  }

  // KPI 4: Transaksi Terbesar
  if (maxTx) {
    kpi4Value.textContent = formatRupiah(maxTx.nominal);
    kpi4Meta.textContent = `${maxTx.deskripsi} • ${DateCal.formatDisplayDate(maxTx.tanggal)}`;
  } else {
    kpi4Value.textContent = formatRupiah(0);
    kpi4Meta.textContent = 'Belum ada transaksi';
  }

  // Chart subtitle
  const insightsLabel = document.getElementById('insights-period-label');
  if (insightsLabel) {
    insightsLabel.textContent = isMonthScope
      ? `${DateCal.formatDisplayMonth(activeMonth)} • ketuk kategori untuk filter`
      : 'Semua periode • ketuk kategori untuk filter';
  }

  renderCategoryDonutAndList(categoryStats, scopeTotal, scopeItems.length);
  renderTrendChart(scopeItems, allMonths, activeMonth, todayIso);
  renderPaymentMethods(methodStats, scopeTotal);
  renderTopMerchants(scopeItems);
  renderActiveFilterChips();
  renderHistoryTable();
}

function renderCategoryDonutAndList(categoryStats, totalAmount, totalCount) {
  const svg = document.getElementById('category-donut');
  const listEl = document.getElementById('category-breakdown');
  const centerLabel = document.getElementById('donut-center-label');
  const centerValue = document.getElementById('donut-center-value');
  const centerSub = document.getElementById('donut-center-sub');
  const clearBtn = document.getElementById('btn-clear-cat');

  const activeCat = state.filters.category;
  if (clearBtn) {
    clearBtn.hidden = activeCat === 'ALL';
  }

  const showCenter = (label, amount, sub) => {
    centerLabel.textContent = label;
    centerValue.textContent = formatRupiah(amount);
    centerSub.textContent = sub;
  };

  const resetCenter = () => {
    if (activeCat !== 'ALL') {
      const hit = categoryStats.find((s) => s.category === activeCat);
      if (hit) {
        const pct = totalAmount > 0 ? Math.round((hit.total / totalAmount) * 100) : 0;
        showCenter(hit.category, hit.total, `${pct}% • ${hit.count}×`);
        return;
      }
    }
    showCenter(state.scope === 'month' ? 'Total Bulan' : 'Keseluruhan', totalAmount, `${totalCount} transaksi`);
  };

  resetCenter();

  const NS = 'http://www.w3.org/2000/svg';
  const radius = 78;
  const circumference = 2 * Math.PI * radius;

  const track = document.createElementNS(NS, 'circle');
  track.setAttribute('class', 'donut-track');
  track.setAttribute('cx', '110');
  track.setAttribute('cy', '110');
  track.setAttribute('r', String(radius));

  if (categoryStats.length === 0 || totalAmount <= 0) {
    svg.replaceChildren(track);
    const empty = document.createElement('li');
    empty.className = 'category-empty';
    empty.textContent = 'Belum ada pengeluaran pada periode ini.';
    listEl.replaceChildren(empty);
    return;
  }

  const slices = [track];
  let cumulative = 0;

  categoryStats.forEach((stat) => {
    const fraction = stat.total / totalAmount;
    const rawArc = fraction * circumference;
    const gap = categoryStats.length > 1 ? Math.min(3.5, rawArc * 0.18) : 0;
    const segLen = Math.max(2, rawArc - gap);
    const offset = -(cumulative * circumference);
    cumulative += fraction;

    const catIdx = getCategoryIndex(stat.category);
    const pct = Math.max(1, Math.round(fraction * 100));

    const circle = document.createElementNS(NS, 'circle');
    circle.setAttribute('class', 'donut-slice');
    circle.setAttribute('cx', '110');
    circle.setAttribute('cy', '110');
    circle.setAttribute('r', String(radius));
    circle.setAttribute('stroke', `var(--cat-${catIdx})`);
    circle.setAttribute('stroke-dasharray', `${segLen.toFixed(2)} ${(circumference - segLen).toFixed(2)}`);
    circle.setAttribute('stroke-dashoffset', offset.toFixed(2));
    circle.setAttribute('tabindex', '0');
    circle.setAttribute('role', 'button');
    circle.setAttribute('aria-label', `${stat.category}: ${formatRupiah(stat.total)} (${pct}%)`);
    circle.dataset.category = stat.category;

    if (activeCat !== 'ALL') {
      circle.classList.toggle('is-selected', activeCat === stat.category);
      circle.classList.toggle('is-dimmed', activeCat !== stat.category);
    }

    const previewThis = () => showCenter(stat.category, stat.total, `${pct}% • ${stat.count}×`);
    circle.addEventListener('pointerenter', previewThis);
    circle.addEventListener('focus', previewThis);
    circle.addEventListener('pointerleave', resetCenter);
    circle.addEventListener('blur', resetCenter);
    circle.addEventListener('click', () => toggleCategoryFilter(stat.category));
    circle.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        toggleCategoryFilter(stat.category);
      }
    });

    slices.push(circle);
  });

  svg.replaceChildren(...slices);

  const listNodes = categoryStats.map((stat) => {
    const pct = Math.max(1, Math.round((stat.total / totalAmount) * 100));
    const catIdx = getCategoryIndex(stat.category);
    const isSelected = activeCat === stat.category;

    const li = document.createElement('li');
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'category-item-btn';
    btn.setAttribute('aria-pressed', String(isSelected));

    const top = document.createElement('div');
    top.className = 'category-row-top';

    const nameWrap = document.createElement('span');
    nameWrap.className = 'category-name-wrap';

    const dot = document.createElement('span');
    dot.className = 'cat-dot';
    dot.dataset.catIndex = String(catIdx);

    const name = document.createElement('span');
    name.className = 'category-name';
    name.textContent = stat.category;

    nameWrap.append(dot, name);

    const stats = document.createElement('span');
    stats.className = 'category-stats tabular-nums';
    stats.textContent = `${formatRupiah(stat.total)} (${pct}%)`;

    top.append(nameWrap, stats);

    const barTrack = document.createElement('div');
    barTrack.className = 'category-track';
    const fill = document.createElement('div');
    fill.className = 'category-fill';
    fill.dataset.catIndex = String(catIdx);
    fill.style.inlineSize = `${Math.max(3, pct)}%`;
    barTrack.append(fill);

    btn.append(top, barTrack);

    const preview = () => {
      showCenter(stat.category, stat.total, `${pct}% • ${stat.count}×`);
      svg.querySelectorAll('.donut-slice').forEach((node) => {
        node.classList.toggle('is-hovered', node.dataset.category === stat.category);
      });
    };
    const clearPreview = () => {
      resetCenter();
      svg.querySelectorAll('.donut-slice.is-hovered').forEach((node) => node.classList.remove('is-hovered'));
    };

    btn.addEventListener('pointerenter', preview);
    btn.addEventListener('focus', preview);
    btn.addEventListener('pointerleave', clearPreview);
    btn.addEventListener('blur', clearPreview);
    btn.addEventListener('click', () => toggleCategoryFilter(stat.category));

    li.append(btn);
    return li;
  });

  listEl.replaceChildren(...listNodes);
}

function renderTrendChart(scopeItems, allMonths, activeMonth, todayIso) {
  const chartEl = document.getElementById('trend-chart');
  const titleEl = document.getElementById('trend-chart-heading');
  const subEl = document.getElementById('trend-chart-subtitle');
  const calloutEl = document.getElementById('trend-callout');
  const calloutText = document.getElementById('trend-callout-text');
  const actionBtn = document.getElementById('btn-trend-action');

  const isMonthScope = state.scope === 'month';
  let buckets = [];

  if (isMonthScope) {
    const is7Days = state.trendMode === '7days';
    titleEl.textContent = is7Days ? 'Tren 7 Hari Terakhir' : `Tren Harian ${DateCal.formatDisplayMonth(activeMonth)}`;
    subEl.textContent = 'Ketuk batang tanggal untuk memfilter riwayat transaksi';

    const days = is7Days ? DateCal.lastNDaysIso(7) : DateCal.allDaysInMonthIso(activeMonth);
    const sourceItems = is7Days ? state.items : scopeItems;
    const grouped = Object.groupBy(sourceItems, (item) => item.tanggal);

    buckets = days.map((iso) => {
      const items = Object.hasOwn(grouped, iso) ? grouped[iso] : [];
      const total = items.reduce((sum, x) => sum + (Number(x.nominal) || 0), 0);
      return {
        key: iso,
        shortLabel: is7Days ? DateCal.formatShortDay(iso) : String(Number(iso.slice(8, 10))),
        fullLabel: DateCal.formatDisplayDate(iso),
        total,
        count: items.length,
        isToday: iso === todayIso,
      };
    });
    chartEl.classList.toggle('is-dense', !is7Days);
  } else {
    titleEl.textContent = 'Tren Pengeluaran per Bulan';
    subEl.textContent = 'Ketuk bulan untuk menyaring atau buka detail bulanan';
    chartEl.classList.remove('is-dense');

    const currentYm = DateCal.currentYearMonth();
    buckets = allMonths.map((b) => ({
      key: b.ym,
      shortLabel: DateCal.formatShortMonth(b.ym),
      fullLabel: DateCal.formatDisplayMonth(b.ym),
      total: b.total,
      count: b.count,
      isToday: b.ym === currentYm,
    }));
  }

  const maxTotal = Math.max(...buckets.map((b) => b.total), 0);

  const setDefaultCallout = () => {
    if (isMonthScope && state.selectedDate) {
      const hit = buckets.find((b) => b.key === state.selectedDate);
      calloutEl.classList.add('is-active');
      calloutText.textContent = hit
        ? `Filter aktif: ${hit.fullLabel} • ${formatRupiah(hit.total)} (${hit.count} transaksi)`
        : `Filter aktif: ${DateCal.formatDisplayDate(state.selectedDate)}`;
      actionBtn.hidden = false;
      actionBtn.textContent = 'Hapus Filter Tanggal';
      actionBtn.onclick = () => {
        state.selectedDate = '';
        renderDashboard();
      };
      return;
    }

    if (!isMonthScope && state.selectedTrendMonth) {
      const hit = buckets.find((b) => b.key === state.selectedTrendMonth);
      calloutEl.classList.add('is-active');
      calloutText.textContent = hit
        ? `${hit.fullLabel} • ${formatRupiah(hit.total)} (${hit.count} transaksi)`
        : DateCal.formatDisplayMonth(state.selectedTrendMonth);
      actionBtn.hidden = false;
      actionBtn.textContent = 'Buka Bulan Ini →';
      actionBtn.onclick = () => jumpToMonth(state.selectedTrendMonth);
      return;
    }

    calloutEl.classList.remove('is-active');
    actionBtn.hidden = true;
    actionBtn.onclick = null;
    if (maxTotal > 0) {
      const peak = buckets.find((b) => b.total === maxTotal);
      calloutText.textContent = peak
        ? `Puncak pengeluaran: ${peak.fullLabel} (${formatRupiah(peak.total)})`
        : 'Ketuk batang grafik untuk detail';
    } else {
      calloutText.textContent = 'Belum ada transaksi untuk ditampilkan pada grafik.';
    }
  };

  setDefaultCallout();

  if (buckets.length === 0) {
    const empty = document.createElement('p');
    empty.className = 'category-empty';
    empty.textContent = 'Belum ada data pengeluaran bulanan.';
    chartEl.replaceChildren(empty);
    return;
  }

  const nodes = buckets.map((bucket) => {
    const isSelected = isMonthScope
      ? state.selectedDate === bucket.key
      : state.selectedTrendMonth === bucket.key;
    const isPeak = maxTotal > 0 && bucket.total === maxTotal;

    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'trend-col';
    if (bucket.isToday) btn.classList.add('is-today');
    if (isPeak) btn.classList.add('is-peak');
    btn.setAttribute('role', 'listitem');
    btn.setAttribute('aria-pressed', String(isSelected));
    btn.setAttribute('aria-label', `${bucket.fullLabel}: ${formatRupiah(bucket.total)} (${bucket.count} transaksi)`);
    btn.title = `${bucket.fullLabel}: ${formatRupiah(bucket.total)} (${bucket.count} transaksi)`;

    const amt = document.createElement('span');
    amt.className = 'trend-amount tabular-nums';
    amt.textContent = bucket.total > 0 ? formatCompactRupiah(bucket.total) : '';

    const box = document.createElement('div');
    box.className = 'trend-bar-box';

    const bar = document.createElement('div');
    bar.className = bucket.total === 0 ? 'trend-bar is-zero' : 'trend-bar';
    const heightPct = bucket.total === 0 ? 0 : Math.max(8, Math.round((bucket.total / Math.max(1, maxTotal)) * 100));
    bar.style.blockSize = `${heightPct}%`;
    box.append(bar);

    const lbl = document.createElement('span');
    lbl.className = 'trend-day tabular-nums';
    lbl.textContent = bucket.shortLabel;

    btn.append(amt, box, lbl);

    const previewBar = () => {
      calloutEl.classList.add('is-active');
      calloutText.textContent = `${bucket.fullLabel} • ${formatRupiah(bucket.total)} (${bucket.count} transaksi)`;
    };

    btn.addEventListener('pointerenter', previewBar);
    btn.addEventListener('focus', previewBar);
    btn.addEventListener('pointerleave', setDefaultCallout);
    btn.addEventListener('blur', setDefaultCallout);
    btn.addEventListener('click', () => {
      if (isMonthScope) {
        state.selectedDate = state.selectedDate === bucket.key ? '' : bucket.key;
      } else {
        state.selectedTrendMonth = state.selectedTrendMonth === bucket.key ? '' : bucket.key;
      }
      renderDashboard();
    });

    return btn;
  });

  chartEl.replaceChildren(...nodes);
}

function renderPaymentMethods(methodStats, scopeTotal) {
  const meterEl = document.getElementById('method-meter');
  const listEl = document.getElementById('method-breakdown');

  if (methodStats.length === 0 || scopeTotal <= 0) {
    meterEl.replaceChildren();
    const empty = document.createElement('li');
    empty.className = 'category-empty';
    empty.textContent = 'Belum ada data metode pembayaran.';
    listEl.replaceChildren(empty);
    return;
  }

  const segs = methodStats.map((stat) => {
    const pct = Math.max(2, (stat.total / scopeTotal) * 100);
    const seg = document.createElement('div');
    seg.className = 'meter-seg';
    seg.dataset.methodIndex = String(getMethodIndex(stat.method));
    seg.style.inlineSize = `${pct.toFixed(2)}%`;
    seg.title = `${stat.method}: ${formatRupiah(stat.total)} (${Math.round(pct)}%)`;
    return seg;
  });
  meterEl.replaceChildren(...segs);

  const rows = methodStats.map((stat) => {
    const pct = Math.max(1, Math.round((stat.total / scopeTotal) * 100));
    const isSelected = state.filters.method === stat.method;

    const li = document.createElement('li');
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'method-row-btn';
    btn.setAttribute('aria-pressed', String(isSelected));

    const left = document.createElement('span');
    left.className = 'method-left';
    const dot = document.createElement('span');
    dot.className = 'method-dot';
    dot.dataset.methodIndex = String(getMethodIndex(stat.method));
    const name = document.createElement('span');
    name.textContent = stat.method;
    left.append(dot, name);

    const right = document.createElement('span');
    right.className = 'method-right tabular-nums';
    right.textContent = `${formatRupiah(stat.total)} • ${pct}% (${stat.count}×)`;

    btn.append(left, right);
    btn.addEventListener('click', () => toggleMethodFilter(stat.method));
    li.append(btn);
    return li;
  });

  listEl.replaceChildren(...rows);
}

function renderTopMerchants(scopeItems) {
  const listEl = document.getElementById('merchant-breakdown');
  if (scopeItems.length === 0) {
    const empty = document.createElement('li');
    empty.className = 'category-empty';
    empty.textContent = 'Belum ada merchant atau pos pengeluaran.';
    listEl.replaceChildren(empty);
    return;
  }

  const byKey = new Map();
  for (const item of scopeItems) {
    const label = String(item.deskripsi || '').trim() || 'Lainnya';
    const key = label.toLowerCase();
    const entry = byKey.get(key) || { label, total: 0, count: 0 };
    entry.total += Number(item.nominal) || 0;
    entry.count += 1;
    byKey.set(key, entry);
  }

  const top = [...byKey.values()]
    .toSorted((a, b) => b.total - a.total)
    .slice(0, 6);
  const maxVal = Math.max(...top.map((m) => m.total), 1);
  const activeQuery = state.filters.query.trim().toLowerCase();

  const rows = top.map((m) => {
    const isSelected = activeQuery !== '' && activeQuery === m.label.toLowerCase();
    const widthPct = Math.max(6, Math.round((m.total / maxVal) * 100));

    const li = document.createElement('li');
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'merchant-row-btn';
    btn.setAttribute('aria-pressed', String(isSelected));

    const topRow = document.createElement('div');
    topRow.className = 'merchant-top';

    const name = document.createElement('span');
    name.className = 'merchant-name';
    name.textContent = m.label;

    const val = document.createElement('span');
    val.className = 'merchant-val tabular-nums';
    val.textContent = `${formatRupiah(m.total)} • ${m.count}×`;

    topRow.append(name, val);

    const track = document.createElement('div');
    track.className = 'merchant-track';
    const fill = document.createElement('div');
    fill.className = 'merchant-fill';
    fill.style.inlineSize = `${widthPct}%`;
    track.append(fill);

    btn.append(topRow, track);
    btn.addEventListener('click', () => {
      state.filters.query = isSelected ? '' : m.label;
      syncFilterControlsFromState();
      renderDashboard();
    });

    li.append(btn);
    return li;
  });

  listEl.replaceChildren(...rows);
}

function renderActiveFilterChips() {
  const wrap = document.getElementById('active-filter-chips');
  if (!wrap) return;

  const chips = [];

  if (state.scope === 'month' && state.selectedDate) {
    chips.push({
      label: `Tanggal: ${DateCal.formatDisplayDate(state.selectedDate)}`,
      onClear: () => { state.selectedDate = ''; renderDashboard(); },
    });
  }
  if (state.scope === 'all' && state.selectedTrendMonth) {
    chips.push({
      label: `Bulan: ${DateCal.formatDisplayMonth(state.selectedTrendMonth)}`,
      onClear: () => { state.selectedTrendMonth = ''; renderDashboard(); },
    });
  }
  if (state.filters.category !== 'ALL') {
    chips.push({
      label: `Kategori: ${state.filters.category}`,
      onClear: () => { state.filters.category = 'ALL'; syncFilterControlsFromState(); renderDashboard(); },
    });
  }
  if (state.filters.method !== 'ALL') {
    chips.push({
      label: `Metode: ${state.filters.method}`,
      onClear: () => { state.filters.method = 'ALL'; syncFilterControlsFromState(); renderDashboard(); },
    });
  }
  if (state.filters.query.trim()) {
    chips.push({
      label: `Cari: "${state.filters.query.trim()}"`,
      onClear: () => { state.filters.query = ''; syncFilterControlsFromState(); renderDashboard(); },
    });
  }

  if (chips.length === 0) {
    wrap.hidden = true;
    wrap.replaceChildren();
    return;
  }

  wrap.hidden = false;
  const nodes = chips.map((chip) => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'filter-chip';
    btn.textContent = `${chip.label} ✕`;
    btn.addEventListener('click', chip.onClear);
    return btn;
  });

  if (chips.length >= 2) {
    const resetBtn = document.createElement('button');
    resetBtn.type = 'button';
    resetBtn.className = 'filter-chip filter-chip-reset';
    resetBtn.textContent = 'Reset Semua';
    resetBtn.addEventListener('click', resetAllSubFilters);
    nodes.push(resetBtn);
  }

  wrap.replaceChildren(...nodes);
}

function renderHistoryTable() {
  const tbody = document.getElementById('expense-tbody');
  const emptyState = document.getElementById('empty-state');
  const emptyTitle = document.getElementById('empty-state-message');
  const emptyDesc = document.getElementById('empty-state-desc');
  const tableRegion = document.getElementById('table-region');
  const summaryLine = document.getElementById('history-summary-line');
  const seedBtn = document.getElementById('btn-seed-demo');
  const resetEmptyBtn = document.getElementById('btn-empty-reset-filter');

  const rows = getFilteredItems();
  const totalFiltered = rows.reduce((sum, item) => sum + (Number(item.nominal) || 0), 0);
  summaryLine.textContent = `Menampilkan ${rows.length} transaksi • Total ${formatRupiah(totalFiltered)}`;

  if (rows.length === 0) {
    tbody.replaceChildren();
    tableRegion.hidden = true;
    emptyState.hidden = false;

    const filteredOut = hasActiveSubFilters();
    if (filteredOut) {
      emptyTitle.textContent = 'Tidak ada transaksi yang cocok dengan filter aktif.';
      emptyDesc.textContent = 'Coba hapus sebagian filter kategori, metode, tanggal, atau kata kunci pencarian.';
      seedBtn.hidden = true;
      resetEmptyBtn.hidden = false;
    } else if (isSheetsConnected()) {
      emptyTitle.textContent = 'Belum ada transaksi pada periode ini.';
      emptyDesc.textContent = 'Pembayaran QRIS dari MacroDroid Android akan otomatis muncul di sini. Anda juga bisa beralih ke tab Keseluruhan.';
      seedBtn.hidden = true;
      resetEmptyBtn.hidden = true;
    } else {
      emptyTitle.textContent = state.items.length > 0
        ? 'Tidak ada pengeluaran pada bulan ini.'
        : 'Dashboard Mode Lokal masih kosong.';
      emptyDesc.textContent = state.items.length > 0
        ? 'Pindah ke tab Keseluruhan atau pilih bulan lain untuk melihat transaksi tersimpan.'
        : 'Hubungkan Google Sheets di menu Pengaturan, atau isi data contoh 3 bulan untuk mencoba grafik interaktif.';
      seedBtn.hidden = state.items.length > 0;
      resetEmptyBtn.hidden = true;
    }
    return;
  }

  tableRegion.hidden = false;
  emptyState.hidden = true;

  const trNodes = rows.map((item) => {
    const tr = document.createElement('tr');

    const thDate = document.createElement('th');
    thDate.scope = 'row';
    thDate.className = 'tabular-nums';
    thDate.textContent = DateCal.formatDisplayDate(item.tanggal);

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

    const tdCat = document.createElement('td');
    const catBadge = document.createElement('span');
    catBadge.className = 'badge-tag';
    catBadge.dataset.catIndex = String(getCategoryIndex(item.kategori));
    catBadge.textContent = item.kategori;
    tdCat.append(catBadge);

    const tdMethod = document.createElement('td');
    const methodBadge = document.createElement('span');
    methodBadge.className = 'method-pill-tag';
    methodBadge.textContent = item.metode;
    tdMethod.append(methodBadge);

    const tdAmount = document.createElement('td');
    tdAmount.className = 'cell-amount tabular-nums';
    tdAmount.textContent = formatRupiah(item.nominal);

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
   10. Sinkronisasi Google Sheets, Edit, & Hapus Transaksi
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
    setConnectionBadge('sheets', 'Terhubung Sheets');
    renderDashboard();
    if (!silent) {
      showToast(`Sinkronisasi berhasil (${state.items.length} transaksi).`, 'success');
    }
  } catch (err) {
    setConnectionBadge('error', 'Gagal Koneksi');
    renderDashboard();
    showToast(err.message || 'Gagal menyinkronkan dengan Google Sheets.', 'error');
  } finally {
    state.isSyncing = false;
    if (syncBtn) syncBtn.disabled = false;
  }
}

async function saveSimulatedLocalExpense(item) {
  const nowIso = new Date().toISOString();
  const saved = { ...item, createdAt: nowIso, updatedAt: nowIso };
  state.items = [saved, ...state.items];
  saveLocalItems(state.items);
  renderDashboard();
  return saved;
}

async function updateExpense(updatedItem) {
  if (isSheetsConnected()) {
    setConnectionBadge('syncing', 'Memperbarui...');
    const res = await SheetsClient.update(state.config.webAppUrl, state.config.token, updatedItem);
    const saved = res.item || updatedItem;
    const idx = state.items.findIndex((x) => x.id === saved.id);
    if (idx !== -1) state.items = state.items.with(idx, saved);
    setConnectionBadge('sheets', 'Terhubung Sheets');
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
    setConnectionBadge('syncing', 'Menghapus...');
    try {
      await SheetsClient.remove(state.config.webAppUrl, state.config.token, item.id);
      state.items = state.items.filter((x) => x.id !== item.id);
      setConnectionBadge('sheets', 'Terhubung Sheets');
      renderDashboard();
      showToast(`Dihapus dari Google Sheets: ${item.deskripsi}`, 'info');
      return;
    } catch (err) {
      setConnectionBadge('error', 'Gagal Koneksi');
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
   11. Simulator Notifikasi QRIS & Dialogs (Edit, Delete, Settings, Guide)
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

  // Guide dialog: salin Code.gs, konfigurasi MacroDroid, & Simulator QRIS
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

      const saved = await saveSimulatedLocalExpense(parsed.item);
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
   12. Ekspor CSV (UTF-8 BOM + Anti Formula Injection)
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

  const bytes = new TextEncoder().encode(`\uFEFF${lines.join('\r\n')}`);
  const blob = new Blob([bytes], { type: 'text/csv;charset=utf-8' });
  const blobUrl = URL.createObjectURL(blob);

  const link = document.createElement('a');
  const suffix = state.scope === 'all' ? 'keseluruhan' : (state.filters.month || DateCal.currentYearMonth());
  link.href = blobUrl;
  link.download = `pengeluaran-${suffix}.csv`;
  document.body.append(link);
  link.click();
  link.remove();

  setTimeout(() => URL.revokeObjectURL(blobUrl), 2_000);
  showToast(`Berhasil mengekspor ${rows.length} transaksi ke CSV.`, 'success');
}

/* ==========================================================================
   13. Data Contoh 3 Bulan (Mode Lokal) & Event Handlers Dashboard
   ========================================================================== */

function seedDemoData() {
  if (isSheetsConnected() || state.items.length > 0) return;

  const todayIso = DateCal.todayIso();
  const curYm = DateCal.currentYearMonth();
  const prevYm1 = DateCal.shiftYearMonth(curYm, -1);
  const prevYm2 = DateCal.shiftYearMonth(curYm, -2);
  const todayDay = Math.min(28, Number(todayIso.slice(8, 10)) || 10);
  const mkDate = (ym, d) => `${ym}-${String(Math.min(DateCal.daysInMonth(ym), Math.max(1, d))).padStart(2, '0')}`;
  const nowIso = new Date().toISOString();

  const entries = [
    // Bulan ini
    [todayIso, 'Makan & Minum', 'GoFood • Ayam Geprek Bensu', 48000, 'E-Wallet', 'Auto Notif • Bank Jago + Gojek'],
    [todayIso, 'Makan & Minum', 'Kopi Kenangan', 25000, 'QRIS', 'Auto QRIS • ShopeePay'],
    [mkDate(curYm, Math.max(1, todayDay - 1)), 'Belanja Harian', 'Indomaret Sudirman', 64500, 'QRIS', 'Auto QRIS • ShopeePay'],
    [mkDate(curYm, Math.max(1, todayDay - 2)), 'Transportasi', 'SPBU Pertamina', 40000, 'QRIS', 'Auto QRIS • myBCA'],
    [mkDate(curYm, Math.max(1, todayDay - 3)), 'Makan & Minum', 'Mie Gacoan', 32000, 'QRIS', 'Auto QRIS • GoPay'],
    [mkDate(curYm, Math.max(1, todayDay - 4)), 'Tagihan & Utilitas', 'Token Listrik PLN', 152500, 'Transfer Bank', 'Listrik bulanan'],
    [mkDate(curYm, Math.max(1, todayDay - 5)), 'Makan & Minum', 'Mixue Ice Cream', 18000, 'QRIS', 'Auto QRIS • ShopeePay'],
    [mkDate(curYm, Math.max(1, todayDay - 6)), 'Kesehatan', 'Apotek K24', 54000, 'QRIS', 'Auto QRIS • Bank Jago'],
    [mkDate(curYm, 2), 'Hiburan', 'Spotify Premium', 54990, 'E-Wallet', 'Langganan bulanan'],
    // 1 Bulan lalu
    [mkDate(prevYm1, 26), 'Makan & Minum', 'GoFood • Sate Khas Senayan', 78000, 'E-Wallet', 'Auto Notif • Bank Jago + Gojek'],
    [mkDate(prevYm1, 21), 'Belanja Harian', 'Superindo', 185000, 'QRIS', 'Auto QRIS • myBCA'],
    [mkDate(prevYm1, 16), 'Transportasi', 'SPBU Shell', 55000, 'QRIS', 'Auto QRIS • ShopeePay'],
    [mkDate(prevYm1, 12), 'Tagihan & Utilitas', 'IndiHome Internet', 315000, 'Transfer Bank', 'Tagihan WiFi'],
    [mkDate(prevYm1, 8), 'Makan & Minum', 'Kopi Kenangan', 25000, 'QRIS', 'Auto QRIS • ShopeePay'],
    [mkDate(prevYm1, 4), 'Hiburan', 'Bioskop XXI', 95000, 'QRIS', 'Auto QRIS • GoPay'],
    // 2 Bulan lalu
    [mkDate(prevYm2, 24), 'Belanja Harian', 'Alfamart', 112000, 'QRIS', 'Auto QRIS • ShopeePay'],
    [mkDate(prevYm2, 18), 'Makan & Minum', 'GoFood • Bakmi GM', 62000, 'E-Wallet', 'Auto Notif • Bank Jago + Gojek'],
    [mkDate(prevYm2, 10), 'Pendidikan', 'Gramedia Buku & ATK', 145000, 'Kartu', 'Buku kerja'],
    [mkDate(prevYm2, 5), 'Tagihan & Utilitas', 'Token Listrik PLN', 152500, 'Transfer Bank', 'Listrik bulanan'],
  ];

  state.items = entries.map(([tanggal, kategori, deskripsi, nominal, metode, catatan]) => ({
    id: createExpenseId(),
    tanggal,
    kategori,
    deskripsi,
    nominal,
    metode,
    catatan,
    createdAt: nowIso,
    updatedAt: nowIso,
  }));

  saveLocalItems(state.items);
  state.filters.month = curYm;
  syncFilterControlsFromState();
  renderDashboard();
  showToast('19 transaksi contoh (3 bulan) berhasil dimuat di Mode Lokal.', 'success');
}

function setupDashboardControls() {
  const scopeMonthBtn = document.getElementById('scope-month-btn');
  const scopeAllBtn = document.getElementById('scope-all-btn');
  const monthInput = document.getElementById('filter-month');
  const prevMonthBtn = document.getElementById('btn-prev-month');
  const nextMonthBtn = document.getElementById('btn-next-month');
  const thisMonthBtn = document.getElementById('btn-this-month');
  const catSelect = document.getElementById('filter-category');
  const methodSelect = document.getElementById('filter-method');
  const queryInput = document.getElementById('filter-query');
  const sortSelect = document.getElementById('filter-sort');

  const currentMonth = DateCal.currentYearMonth();
  state.filters.month = currentMonth;
  monthInput.value = currentMonth;

  const setScope = (nextScope) => {
    if (state.scope === nextScope) return;
    state.scope = nextScope;
    state.selectedDate = '';
    state.selectedTrendMonth = '';
    syncScopeUI();
    renderDashboard();
  };

  scopeMonthBtn?.addEventListener('click', () => setScope('month'));
  scopeAllBtn?.addEventListener('click', () => setScope('all'));

  const scopeGroup = document.querySelector('.scope-segmented');
  scopeGroup?.addEventListener('keydown', (e) => {
    if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
      e.preventDefault();
      const target = state.scope === 'month' ? scopeAllBtn : scopeMonthBtn;
      target?.click();
      target?.focus();
    }
  });

  monthInput.addEventListener('change', () => {
    state.filters.month = monthInput.value || DateCal.currentYearMonth();
    state.selectedDate = '';
    renderDashboard();
  });

  prevMonthBtn?.addEventListener('click', () => {
    state.filters.month = DateCal.shiftYearMonth(state.filters.month || currentMonth, -1);
    state.selectedDate = '';
    monthInput.value = state.filters.month;
    renderDashboard();
  });

  nextMonthBtn?.addEventListener('click', () => {
    state.filters.month = DateCal.shiftYearMonth(state.filters.month || currentMonth, 1);
    state.selectedDate = '';
    monthInput.value = state.filters.month;
    renderDashboard();
  });

  thisMonthBtn?.addEventListener('click', () => {
    const current = DateCal.currentYearMonth();
    state.filters.month = current;
    state.selectedDate = '';
    monthInput.value = current;
    renderDashboard();
  });

  document.querySelectorAll('[data-trend-mode]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const mode = btn.dataset.trendMode;
      if (!mode || state.trendMode === mode) return;
      state.trendMode = mode;
      state.selectedDate = '';
      document.querySelectorAll('[data-trend-mode]').forEach((node) => {
        node.setAttribute('aria-pressed', String(node.dataset.trendMode === mode));
      });
      renderDashboard();
    });
  });

  // Interactive KPI cards
  const topCatCard = document.getElementById('kpi-card-top-cat');
  const activateTopCat = () => {
    if (state.topCategory) toggleCategoryFilter(state.topCategory);
  };
  topCatCard?.addEventListener('click', activateTopCat);
  topCatCard?.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      activateTopCat();
    }
  });

  const kpi3Card = document.getElementById('kpi-card-3');
  const activateKpi3 = () => {
    if (state.scope === 'month' && state.topMethod) {
      toggleMethodFilter(state.topMethod);
    } else if (state.scope === 'all' && state.highestMonth) {
      jumpToMonth(state.highestMonth);
    }
  };
  kpi3Card?.addEventListener('click', activateKpi3);
  kpi3Card?.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      activateKpi3();
    }
  });

  document.getElementById('btn-clear-cat')?.addEventListener('click', () => {
    state.filters.category = 'ALL';
    syncFilterControlsFromState();
    renderDashboard();
  });

  catSelect.addEventListener('change', () => {
    state.filters.category = catSelect.value;
    renderDashboard();
  });

  methodSelect.addEventListener('change', () => {
    state.filters.method = methodSelect.value;
    renderDashboard();
  });

  queryInput.addEventListener('input', () => {
    state.filters.query = queryInput.value;
    renderActiveFilterChips();
    renderTopMerchants(getScopeItems());
    renderHistoryTable();
  });

  sortSelect.addEventListener('change', () => {
    state.filters.sort = sortSelect.value;
    renderHistoryTable();
  });

  document.getElementById('btn-sync-now')?.addEventListener('click', () => {
    syncFromSheets({ silent: false });
  });

  document.getElementById('btn-export-csv')?.addEventListener('click', exportFilteredCsv);
  document.getElementById('btn-seed-demo')?.addEventListener('click', seedDemoData);
  document.getElementById('btn-empty-reset-filter')?.addEventListener('click', resetAllSubFilters);

  if (window.location.hash === '#keseluruhan') {
    state.scope = 'all';
  } else {
    state.scope = 'month';
  }
  syncScopeUI({ updateHash: false });
}

/* ==========================================================================
   14. Bootstrapping
   ========================================================================== */

async function init() {
  await loadConditionalFeatures();

  state.config = loadLocalConfig();
  setupThemeController();
  const { syncAria } = setupFormValidationAndAria();
  setupDashboardControls();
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
