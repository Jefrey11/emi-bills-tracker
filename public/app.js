// Minimal, dependency-free app logic for EMI/Bills tracker using Google Sheets API

/*
Setup instructions:
1) Copy public/config.sample.json to public/config.json and fill clientId + spreadsheetId.
2) Ensure OAuth consent + web client are configured, and your host is whitelisted.
*/

// Use var so reloading the script doesn't throw redeclaration errors
var accessToken = typeof accessToken !== 'undefined' ? accessToken : null;
var tokenClient = typeof tokenClient !== 'undefined' ? tokenClient : null;
var spreadsheetId = typeof spreadsheetId !== 'undefined' ? spreadsheetId : null;
var clientId = typeof clientId !== 'undefined' ? clientId : null;
var scopes = typeof scopes !== 'undefined' ? scopes : 'https://www.googleapis.com/auth/spreadsheets';

const els = {
  signinBtn: document.getElementById('signinBtn'),
  signoutBtn: document.getElementById('signoutBtn'),
  userEmail: document.getElementById('userEmail'),
  monthSelect: document.getElementById('monthSelect'),
  refreshBtn: document.getElementById('refreshBtn'),
  createMonthBtn: document.getElementById('createMonthBtn'),
  populateDefaultsBtn: document.getElementById('populateDefaultsBtn'),
  moveToNextBtn: document.getElementById('moveToNextBtn'),
  tableBody: document.getElementById('tableBody'),
  totalAmount: document.getElementById('totalAmount'),
  unpaidTotal: document.getElementById('unpaidTotal'),
  addForm: document.getElementById('addForm'),
  enableAdd: document.getElementById('enableAdd'),
  addDate: document.getElementById('addDate'),
  addCategory: document.getElementById('addCategory'),
  addAmount: document.getElementById('addAmount'),
  addNotes: document.getElementById('addNotes'),
  emptyState: document.getElementById('emptyState'),
  toast: document.getElementById('toast'),
};

// Utils
function showToast(message) {
  els.toast.textContent = message;
  els.toast.classList.add('show');
  setTimeout(() => els.toast.classList.remove('show'), 2200);
}

function yyyymm(date = new Date()) {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  return `${y}-${m}`;
}

async function loadConfig() {
  if (window.APP_CONFIG) return window.APP_CONFIG;
  const res = await fetch('config.json');
  if (!res.ok) throw new Error('Missing config.json. Copy config.sample.json');
  const cfg = await res.json();
  window.APP_CONFIG = cfg;
  return cfg;
}

// Google Identity Services
async function initAuth() {
  const cfg = await loadConfig();
  clientId = cfg.clientId; spreadsheetId = cfg.spreadsheetId;
  await loadScript('https://accounts.google.com/gsi/client');
  tokenClient = google.accounts.oauth2.initTokenClient({
    client_id: clientId,
    scope: scopes,
    callback: (resp) => {
      accessToken = resp.access_token;
      els.signinBtn.hidden = true;
      els.signoutBtn.hidden = false;
      // We cannot get email directly without extra scopes; we keep it blank.
      onSignedIn();
    },
  });
  // Enable sign-in after auth is ready
  els.signinBtn.disabled = false;
}

function signIn() {
  if (!tokenClient) {
    // Lazy-init if not ready
    initAuth().then(() => tokenClient.requestAccessToken({ prompt: '' }))
      .catch((e) => { console.error(e); showToast('Auth init failed'); });
    return;
  }
  tokenClient.requestAccessToken({ prompt: '' });
}

function signOut() {
  accessToken = null;
  els.signinBtn.hidden = false;
  els.signoutBtn.hidden = true;
  els.monthSelect.innerHTML = '';
  els.tableBody.innerHTML = '';
  els.totalAmount.textContent = '0';
  els.unpaidTotal.textContent = '0';
  showToast('Signed out');
}

function loadScript(src) {
  return new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = src; s.async = true; s.onload = resolve; s.onerror = reject;
    document.head.appendChild(s);
  });
}

// Sheets API helper
async function sheets(path, init = {}) {
  if (!accessToken) throw new Error('Not signed in');
  const res = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${path}` , {
    ...init,
    headers: {
      'Authorization': `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
      ...(init.headers || {}),
    },
  });
  if (!res.ok) {
    const text = await res.text();
    throw new Error(text || res.statusText);
  }
  return res.json();
}

// Data operations
async function listSheets() {
  const meta = await sheets(`${spreadsheetId}`);
  return meta.sheets.map(s => ({ id: s.properties.sheetId, title: s.properties.title }));
}

async function getSheetIdByTitle(title) {
  const list = await listSheets();
  const found = list.find(s => s.title === title);
  return found ? found.id : null;
}

async function readMonth(title) {
  const range = encodeURIComponent(`${title}!A2:E`);
  const data = await sheets(`${spreadsheetId}/values/${range}?valueRenderOption=FORMATTED_VALUE`);
  return data.values || [];
}

async function updateCell(title, a1, value) {
  const range = encodeURIComponent(`${title}!${a1}`);
  return sheets(`${spreadsheetId}/values/${range}?valueInputOption=USER_ENTERED`, {
    method: 'PUT',
    body: JSON.stringify({ range: `${title}!${a1}`, values: [[ value ]] })
  });
}

async function appendRow(title, values) {
  const range = encodeURIComponent(`${title}!A:E`);
  return sheets(`${spreadsheetId}/values/${range}:append?valueInputOption=USER_ENTERED`, {
    method: 'POST',
    body: JSON.stringify({ values: [ values ] })
  });
}

async function appendRows(title, valuesArr) {
  const range = encodeURIComponent(`${title}!A:E`);
  return sheets(`${spreadsheetId}/values/${range}:append?valueInputOption=USER_ENTERED`, {
    method: 'POST',
    body: JSON.stringify({ values: valuesArr })
  });
}

async function duplicateMonth(fromSheetId, newTitle) {
  // Duplicate sheet
  await sheets(`${spreadsheetId}:batchUpdate`, {
    method: 'POST',
    body: JSON.stringify({ requests: [{ duplicateSheet: { sourceSheetId: fromSheetId, newSheetName: newTitle } }] })
  });
  // Clear Done column to FALSE
  const range = encodeURIComponent(`${newTitle}!D2:D`);
  await sheets(`${spreadsheetId}/values/${range}?valueInputOption=USER_ENTERED`, {
    method: 'PUT',
    body: JSON.stringify({ range: `${newTitle}!D2:D`, values: [[ 'FALSE' ]] })
  });
}

async function deleteRow(title, rowIndex1Based) {
  const sheetId = await getSheetIdByTitle(title);
  if (sheetId == null) throw new Error('Sheet not found');
  // Sheets API uses 0-based indices; endIndex is exclusive
  const startIndex = rowIndex1Based - 1;
  const endIndex = rowIndex1Based;
  await sheets(`${spreadsheetId}:batchUpdate`, {
    method: 'POST',
    body: JSON.stringify({ requests: [{
      deleteDimension: { range: { sheetId, dimension: 'ROWS', startIndex, endIndex } }
    }] })
  });
}

async function clearMonthData(title) {
  // Clear A2:E (keep headers)
  const range = encodeURIComponent(`${title}!A2:E`);
  await sheets(`${spreadsheetId}/values/${range}:clear`, { method: 'POST' });
}

// UI logic
async function onSignedIn() {
  try {
    const sheetsList = await listSheets();
    populateMonths(sheetsList);
    const def = findDefaultMonth(sheetsList) || (sheetsList[0] && sheetsList[0].title);
    if (def) {
      els.monthSelect.value = def;
      await loadAndRender(def);
    }
  } catch (e) {
    console.error(e);
    showToast('Failed to load sheets');
  }
}

function populateMonths(sheetsList) {
  els.monthSelect.innerHTML = '';
  const sorted = [...sheetsList].sort((a,b) => a.title.localeCompare(b.title));
  for (const s of sorted) {
    const opt = document.createElement('option');
    opt.value = s.title; opt.textContent = s.title;
    els.monthSelect.appendChild(opt);
  }
}

function findDefaultMonth(sheetsList) {
  const t = yyyymm();
  const has = sheetsList.find(s => s.title === t);
  return has ? has.title : null;
}

// Defaults to populate per month
const DEFAULTS_BY_DAY = {
  1: [
    ['Hathway', 961], ['Jhome', 5000], ['Phome', 5000], ['Jacc', 0], ['Pacc', 4258],
    ['One', 1739], ['Hcc', 0], ['JYcc', 0], ['SYcc', 14374], ['shcc', 1000]
  ],
  2: [ ['Aditya', 38324], ['JSIP(T)', 10000], ['SSIP(T)', 4100] ],
  3: [ ['PL&T', 50781], ['JL&T', 23914], ['fibe', 18568] ],
  5: [ ['Jsf', 24323], ['Schola', 11040], ['jchola', 5713], ['pem', 5664], ['Milk', 3000], ['sful', 20480] ],
  17: [ ['debt', 14000], ['hnet', 1005] ]
};

function parseYearMonthFromTitleOrRows(monthTitle, rows) {
  // Prefer YYYY-MM tab naming if available
  const m1 = /^(\d{4})-(\d{2})$/.exec(monthTitle);
  if (m1) return { y: Number(m1[1]), m: Number(m1[2]) - 1 };
  // Otherwise, infer from existing dates like 1-Oct-25
  const months = { Jan:0, Feb:1, Mar:2, Apr:3, May:4, Jun:5, Jul:6, Aug:7, Sep:8, Oct:9, Nov:10, Dec:11 };
  if (rows && rows.length) {
    for (const r of rows) {
      const a = r[0];
      if (typeof a === 'string') {
        const m2 = a.match(/\b(\d{1,2})-([A-Za-z]{3})-(\d{2,4})\b/);
        if (m2) {
          const monKey = m2[2].slice(0,3);
          if (months.hasOwnProperty(monKey)) {
            const yy = Number(m2[3]);
            const year = yy < 100 ? 2000 + yy : yy;
            return { y: year, m: months[monKey] };
          }
        }
      }
    }
  }
  const now = new Date();
  return { y: now.getFullYear(), m: now.getMonth() };
}

function formatSheetDate(day, monthTitle /* maybe YYYY-MM or other */) {
  // Format like 1-Oct-25 to align with your sheet style
  const ym = parseYearMonthFromTitleOrRows(monthTitle, window.__lastRows || []);
  const d = new Date(ym.y, ym.m, day);
  const mon = d.toLocaleString('en-US', { month: 'short' });
  const yy = String(d.getFullYear()).slice(-2);
  return `${day}-${mon}-${yy}`;
}

function nextMonthTitleFrom(title) {
  // Try YYYY-MM first
  const m = /^(\d{4})-(\d{2})$/.exec(title);
  if (m) {
    let y = Number(m[1]); let mo = Number(m[2]);
    mo += 1; if (mo > 12) { mo = 1; y += 1; }
    return `${y}-${String(mo).padStart(2,'0')}`;
  }
  // Fallback: infer from existing rows
  const ym = parseYearMonthFromTitleOrRows(title, window.__lastRows || []);
  let y = ym.y, mo = ym.m + 1; mo += 1; if (mo > 12) { mo = 1; y += 1; }
  return `${y}-${String(mo).padStart(2,'0')}`;
}

async function updateDatesInSheet(title, fromMonthTitle, toMonthTitle) {
  // Read all rows first
  const rows = await readMonth(title);
  if (!rows || rows.length === 0) return;
  // Parse source month to infer year/month
  const fromYM = parseYearMonthFromTitleOrRows(fromMonthTitle, rows);
  // Calculate target month (next month)
  let toY = fromYM.y, toM = fromYM.m + 1;
  if (toM > 11) { toM = 0; toY += 1; }
  const months = { Jan:0, Feb:1, Mar:2, Apr:3, May:4, Jun:5, Jul:6, Aug:7, Sep:8, Oct:9, Nov:10, Dec:11 };
  const monthNames = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  // Build updates: change dates like 1-Oct-25 to 1-Nov-25
  const updates = [];
  rows.forEach((row, i) => {
    const dateStr = row[0] || '';
    const m = dateStr.match(/\b(\d{1,2})-([A-Za-z]{3})-(\d{2,4})\b/);
    if (m) {
      const day = Number(m[1]);
      const monKey = m[2].slice(0,3);
      const yy = Number(m[3]);
      const year = yy < 100 ? 2000 + yy : yy;
      // Only update if it matches the source month
      if (months.hasOwnProperty(monKey) && months[monKey] === fromYM.m && year === fromYM.y) {
        const newMon = monthNames[toM];
        const newYY = String(toY).slice(-2);
        const newDate = `${day}-${newMon}-${newYY}`;
        updates.push({ row: i + 2, date: newDate }); // row 2 is first data row
      }
    }
  });
  // Batch update all dates
  if (updates.length === 0) return;
  await Promise.all(updates.map(u => updateCell(title, `A${u.row}`, u.date)));
}

async function populateDefaults(title) {
  const rows = [];
  Object.entries(DEFAULTS_BY_DAY).forEach(([dayStr, items]) => {
    const day = Number(dayStr);
    const dateText = formatSheetDate(day, title);
    items.forEach(([cat, amt]) => {
      rows.push([dateText, String(cat), Number(amt), 'FALSE', '']);
    });
  });
  if (!rows.length) return;
  await appendRows(title, rows);
}

async function loadAndRender(title) {
  const rows = await readMonth(title);
  renderTable(title, rows);
}

function renderTable(title, rows) {
  els.tableBody.innerHTML = '';
  let total = 0; let unpaid = 0;

  if (!rows.length) {
    els.emptyState.hidden = false;
  } else {
    els.emptyState.hidden = true;
  }

  // keep last loaded rows for month inference when populating defaults
  window.__lastRows = rows;

  rows.forEach((cols, i) => {
    const rowIndex = i + 2; // sheet row number (header is row 1)
    const [date, category, amountStr, doneStr, notes] = [
      cols[0] || '', cols[1] || '', cols[2] || '', cols[3] || '', cols[4] || ''
    ];
    const amount = Number(amountStr || 0) || 0;
    const done = String(doneStr).toUpperCase() === 'TRUE';

    total += amount;
    if (!done) unpaid += amount;

    const tr = document.createElement('tr');

    const tdDate = document.createElement('td'); tdDate.setAttribute('data-label','Date');
    const dateInput = document.createElement('input'); dateInput.type = 'text'; dateInput.value = date; dateInput.disabled = true;
    tdDate.appendChild(dateInput);

    const tdCat = document.createElement('td'); tdCat.setAttribute('data-label','Category');
    const catInput = document.createElement('input'); catInput.type = 'text'; catInput.value = category; catInput.disabled = true;
    tdCat.appendChild(catInput);
    const tdAmt = document.createElement('td'); tdAmt.className = 'numeric'; tdAmt.setAttribute('data-label','Amount');
    const amtInput = document.createElement('input');
    amtInput.type = 'number'; amtInput.step = '0.01'; amtInput.value = amount || '';
    amtInput.className = 'amount-input'; amtInput.disabled = true;
    tdAmt.appendChild(amtInput);

    const tdDone = document.createElement('td'); tdDone.setAttribute('data-label','Done');
    const cb = document.createElement('input'); cb.type = 'checkbox'; cb.checked = done;
    cb.addEventListener('change', async () => {
      try {
        await updateCell(title, `D${rowIndex}`, cb.checked ? 'TRUE' : 'FALSE');
        showToast(cb.checked ? 'Marked done' : 'Marked not done');
        await loadAndRender(title);
      } catch (e) { showToast('Failed to update'); cb.checked = !cb.checked; }
    });
    tdDone.appendChild(cb);

    const tdNotes = document.createElement('td'); tdNotes.setAttribute('data-label','Notes');
    const notesInput = document.createElement('input'); notesInput.type = 'text'; notesInput.value = notes; notesInput.disabled = true;
    tdNotes.appendChild(notesInput);

    const tdActions = document.createElement('td'); tdActions.setAttribute('data-label','Actions');
    const edit = document.createElement('button'); edit.className = 'btn btn-small'; edit.textContent = 'Edit';
    const save = document.createElement('button'); save.className = 'btn btn-small'; save.textContent = 'Save'; save.style.display = 'none';
    const cancel = document.createElement('button'); cancel.className = 'btn btn-secondary btn-small'; cancel.textContent = 'Cancel'; cancel.style.display = 'none';
    const del = document.createElement('button'); del.className = 'btn btn-secondary btn-small'; del.textContent = 'Delete';

    function setEditMode(on) {
      dateInput.disabled = !on; catInput.disabled = !on; amtInput.disabled = !on; notesInput.disabled = !on;
      edit.style.display = on ? 'none' : '';
      save.style.display = on ? '' : 'none';
      cancel.style.display = on ? '' : 'none';
    }

    edit.addEventListener('click', () => setEditMode(true));
    cancel.addEventListener('click', () => { setEditMode(false); dateInput.value = date; catInput.value = category; amtInput.value = amount || ''; notesInput.value = notes; });
    save.addEventListener('click', async () => {
      try {
        const ops = [];
        if (dateInput.value !== date) ops.push(updateCell(title, `A${rowIndex}`, dateInput.value));
        if (catInput.value !== category) ops.push(updateCell(title, `B${rowIndex}`, catInput.value));
        if ((amtInput.value || '') !== String(amount || '')) ops.push(updateCell(title, `C${rowIndex}`, amtInput.value || '0'));
        if (notesInput.value !== notes) ops.push(updateCell(title, `E${rowIndex}`, notesInput.value));
        if (ops.length) await Promise.all(ops);
        showToast('Row saved');
        await loadAndRender(title);
      } catch (e) { showToast('Failed to save'); }
    });

    tdActions.appendChild(edit);
    tdActions.appendChild(save);
    tdActions.appendChild(cancel);
    del.addEventListener('click', async () => {
      if (!confirm('Delete this row?')) return;
      try { await deleteRow(title, rowIndex); showToast('Row deleted'); await loadAndRender(title); }
      catch (e) { console.error(e); showToast('Failed to delete'); }
    });
    tdActions.appendChild(del);

    tr.appendChild(tdDate); tr.appendChild(tdCat); tr.appendChild(tdAmt); tr.appendChild(tdDone); tr.appendChild(tdNotes); tr.appendChild(tdActions);
    els.tableBody.appendChild(tr);
  });

  els.totalAmount.textContent = total.toFixed(2);
  els.unpaidTotal.textContent = unpaid.toFixed(2);
}

// Button handlers
els.signinBtn.addEventListener('click', () => signIn());
els.signoutBtn.addEventListener('click', () => signOut());
els.monthSelect.addEventListener('change', async () => {
  const title = els.monthSelect.value; await loadAndRender(title);
});
els.refreshBtn.addEventListener('click', async () => {
  if (els.monthSelect.value) await loadAndRender(els.monthSelect.value);
});

els.addForm.addEventListener('submit', async (e) => {
  e.preventDefault();
  const title = els.monthSelect.value;
  if (!title) return;
  const values = [
    els.addDate.value.trim(),
    els.addCategory.value.trim(),
    els.addAmount.value ? Number(els.addAmount.value) : 0,
    'FALSE',
    els.addNotes.value.trim()
  ];
  try {
    await appendRow(title, values);
    els.addForm.reset();
    await loadAndRender(title);
    showToast('Row added');
  } catch (e2) {
    console.error(e2); showToast('Failed to add row');
  }
});

// Toggle Add Row visibility
els.enableAdd.addEventListener('change', () => {
  els.addForm.hidden = !els.enableAdd.checked;
});

els.createMonthBtn.addEventListener('click', async () => {
  try {
    const all = await listSheets();
    if (!all.length) return;
    const sorted = [...all].sort((a,b) => a.title.localeCompare(b.title));
    const last = sorted[sorted.length - 1];
    const next = yyyymm();
    if (all.find(s => s.title === next)) {
      showToast('This month already exists');
      return;
    }
    await duplicateMonth(last.id, next);
    const updated = await listSheets();
    populateMonths(updated);
    els.monthSelect.value = next;
    await loadAndRender(next);
    showToast('Month created');
  } catch (e) {
    console.error(e); showToast('Failed to create month');
  }
});

els.populateDefaultsBtn.addEventListener('click', async () => {
  const title = els.monthSelect.value;
  if (!title) { showToast('Select a month first'); return; }
  if (!confirm('Populate default monthly rows into this month?')) return;
  try {
    await populateDefaults(title);
    await loadAndRender(title);
    showToast('Defaults added');
  } catch (e) {
    console.error(e); showToast('Failed to add defaults');
  }
});

els.moveToNextBtn.addEventListener('click', async () => {
  const current = els.monthSelect.value;
  if (!current) { showToast('Select a month first'); return; }
  if (!confirm('Copy current month to next month? Current month data will be kept.')) return;
  try {
    const currentId = await getSheetIdByTitle(current);
    const newTitle = nextMonthTitleFrom(current);
    await duplicateMonth(currentId, newTitle);
    // Update all dates to next month (e.g., 1-Oct-25 -> 1-Nov-25)
    await updateDatesInSheet(newTitle, current, newTitle);
    // clear DONE in new sheet
    const range = encodeURIComponent(`${newTitle}!D2:D`);
    await sheets(`${spreadsheetId}/values/${range}?valueInputOption=USER_ENTERED`, {
      method: 'PUT', body: JSON.stringify({ range: `${newTitle}!D2:D`, values: [[ 'FALSE' ]] })
    });
    // refresh lists and switch to new month
    const updated = await listSheets();
    populateMonths(updated);
    els.monthSelect.value = newTitle;
    await loadAndRender(newTitle);
    showToast('Copied to next month');
  } catch (e) {
    console.error(e); showToast('Failed to copy to next month');
  }
});

// Init
(async function bootstrap() {
  try {
    // Disable sign-in until ready
    els.signinBtn.disabled = true;
    await initAuth();
  } catch (e) {
    console.error(e);
    showToast('Init failed. Check config.json');
  }
})();

// Duplicate block removed


