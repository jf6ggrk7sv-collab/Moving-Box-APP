const DB_KEY = 'moving_box_qr_cloud_boxes_v4';
const SETTINGS_KEY = 'moving_box_qr_cloud_settings_v4';
const CONFIG = window.MOVING_BOX_CONFIG || {};

let boxes = loadBoxes();
let deferredPrompt = null;
let msalApp = null;
let account = null;
let isCloudReady = false;
let saveTimer = null;
let isHandlingRedirect = false;

const $ = (id) => document.getElementById(id);
const strip = (s) => String(s || '').trim();
const today = () => new Date().toISOString();

window.addEventListener('beforeinstallprompt', (e) => {
  e.preventDefault();
  deferredPrompt = e;
  $('installBtn').classList.remove('hidden');
});

$('installBtn').addEventListener('click', async () => {
  if (!deferredPrompt) return;
  deferredPrompt.prompt();
  await deferredPrompt.userChoice;
  deferredPrompt = null;
  $('installBtn').classList.add('hidden');
});

if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
  navigator.serviceWorker.register('./sw.js?v=4-clean').catch(() => {});
}

document.addEventListener('DOMContentLoaded', async () => {
  loadSettings();
  initMicrosoftAuth();
  renderBoxes();
  await handleRedirectIfNeeded();
  await restoreExistingSession();
  await renderFromHashIfPresent();
});

function initMicrosoftAuth() {
  if (!CONFIG.clientId || CONFIG.clientId.includes('PASTE_')) {
    $('setupWarning').classList.remove('hidden');
    return;
  }
  if (typeof msal === 'undefined') {
    showStatus('Microsoft sign-in library did not load. Refresh the page or check the MSAL script in index.html.');
    return;
  }
  msalApp = new msal.PublicClientApplication({
    auth: {
      clientId: CONFIG.clientId,
      authority: CONFIG.authority || 'https://login.microsoftonline.com/common',
      redirectUri: getRedirectUri(),
      navigateToLoginRequestUrl: false
    },
    cache: {
      cacheLocation: 'localStorage',
      storeAuthStateInCookie: false
    }
  });
}

function getRedirectUri() {
  return window.location.origin + window.location.pathname;
}

async function handleRedirectIfNeeded() {
  if (!msalApp) return;
  try {
    isHandlingRedirect = true;
    const response = await msalApp.handleRedirectPromise();
    if (response && response.account) {
      account = response.account;
      msalApp.setActiveAccount(account);
      await afterSignIn();
    }
  } catch (err) {
    showStatus('Microsoft sign-in failed: ' + err.message);
  } finally {
    isHandlingRedirect = false;
  }
}

async function restoreExistingSession() {
  if (!msalApp || isHandlingRedirect) return;
  const accounts = msalApp.getAllAccounts();
  if (accounts.length) {
    account = accounts[0];
    msalApp.setActiveAccount(account);
    await afterSignIn();
  }
}

async function afterSignIn() {
  try {
    setCloudButtons(true);
    const me = await graphJson('/me?$select=displayName,mail,userPrincipalName');
    const email = me.mail || me.userPrincipalName || account.username || 'signed in';
    $('accountStatus').innerHTML = `Signed in as <strong>${escapeHtml(email)}</strong>. Sync file: <code>OneDrive / Apps / Moving Box QR / ${escapeHtml(CONFIG.cloudFileName)}</code>`;
    await cloudLoad(true);
    await renderFromHashIfPresent();
  } catch (err) {
    showStatus('Signed in, but OneDrive load failed: ' + err.message);
  }
}

function setCloudButtons(enabled) {
  isCloudReady = enabled;
  $('signInBtn').classList.toggle('hidden', enabled);
  $('signOutBtn').classList.toggle('hidden', !enabled);
  $('cloudLoadBtn').disabled = !enabled;
  $('cloudSaveBtn').disabled = !enabled;
}

$('signInBtn').addEventListener('click', async () => {
  if (!msalApp) {
    $('setupWarning').classList.remove('hidden');
    return;
  }
  try {
    if (/iPhone|iPad|iPod|Safari/i.test(navigator.userAgent) && !/Chrome|CriOS|Edg/i.test(navigator.userAgent)) {
      await msalApp.loginRedirect({ scopes: CONFIG.graphScopes });
    } else {
      const result = await msalApp.loginPopup({ scopes: CONFIG.graphScopes });
      account = result.account;
      msalApp.setActiveAccount(account);
      await afterSignIn();
    }
  } catch (err) {
    showStatus('Microsoft sign-in failed: ' + err.message);
  }
});

$('signOutBtn').addEventListener('click', async () => {
  if (!msalApp || !account) return;
  await msalApp.logoutRedirect({ account, postLogoutRedirectUri: getRedirectUri() });
});

$('cloudLoadBtn').addEventListener('click', () => cloudLoad(false));
$('cloudSaveBtn').addEventListener('click', () => cloudSave(false));

async function getToken() {
  if (!msalApp || !account) throw new Error('Not signed in');
  const request = { scopes: CONFIG.graphScopes, account };
  try {
    return (await msalApp.acquireTokenSilent(request)).accessToken;
  } catch (err) {
    if (err instanceof msal.InteractionRequiredAuthError) {
      if (/iPhone|iPad|iPod|Safari/i.test(navigator.userAgent) && !/Chrome|CriOS|Edg/i.test(navigator.userAgent)) {
        await msalApp.acquireTokenRedirect(request);
        return null;
      }
      return (await msalApp.acquireTokenPopup(request)).accessToken;
    }
    throw err;
  }
}

async function graphFetch(path, options = {}) {
  const token = await getToken();
  if (!token) throw new Error('Authentication redirect started');
  const res = await fetch('https://graph.microsoft.com/v1.0' + path, {
    ...options,
    headers: {
      Authorization: `Bearer ${token}`,
      ...(options.headers || {})
    }
  });
  return res;
}

async function graphJson(path) {
  const res = await graphFetch(path);
  if (!res.ok) throw new Error(await res.text());
  return await res.json();
}

async function ensureAppFolder() {
  const res = await graphFetch('/me/drive/special/approot');
  if (!res.ok) throw new Error('Could not open OneDrive app folder: ' + await res.text());
}

async function cloudLoad(silent) {
  try {
    await ensureAppFolder();
    const res = await graphFetch(`/me/drive/special/approot:/${encodeURIComponent(CONFIG.cloudFileName)}:/content`);
    if (res.status === 404) {
      if (!silent) alert('No cloud file exists yet. Create a box and use Save to OneDrive first.');
      return;
    }
    if (!res.ok) throw new Error(await res.text());
    const data = await res.json();
    boxes = Array.isArray(data) ? data : (data.boxes || []);
    saveBoxes(false);
    renderBoxes();
    showStatus('Loaded from OneDrive.');
  } catch (err) {
    if (!silent) alert('Load from OneDrive failed: ' + err.message);
  }
}

async function cloudSave(silent) {
  try {
    await ensureAppFolder();
    const payload = JSON.stringify({ version: 4, exportedAt: today(), boxes }, null, 2);
    const res = await graphFetch(`/me/drive/special/approot:/${encodeURIComponent(CONFIG.cloudFileName)}:/content`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: payload
    });
    if (!res.ok) throw new Error(await res.text());
    if (!silent) alert('Saved to OneDrive.');
    else showStatus('Saved to OneDrive.');
  } catch (err) {
    if (!silent) alert('Save to OneDrive failed: ' + err.message);
  }
}

function showStatus(message) {
  $('accountStatus').innerHTML = escapeHtml(message);
}

$('boxForm').addEventListener('submit', async (e) => {
  e.preventDefault();
  const photoData = await readPhoto($('photo').files[0]);
  const id = strip($('boxId').value);
  const existing = boxes.find(b => b.id === id);
  const old = boxes.find(b => b.id === $('editingId').value);
  const box = {
    id,
    room: strip($('room').value),
    priority: $('priority').value,
    status: $('status').value,
    contents: $('contents').value.split('\n').map(strip).filter(Boolean),
    notes: strip($('notes').value),
    photo: photoData || (old?.photo || existing?.photo || ''),
    updatedAt: today()
  };
  boxes = boxes.filter(b => b.id !== $('editingId').value && b.id !== id);
  boxes.push(box);
  boxes.sort((a, b) => String(a.id).localeCompare(String(b.id), undefined, { numeric: true }));
  saveBoxes(true);
  resetForm();
  renderBoxes();
  showBox(box.id);
});

$('resetForm').addEventListener('click', resetForm);
$('newAutoBox').addEventListener('click', () => { resetForm(); $('boxId').value = nextBoxId(); $('boxId').focus(); });
$('search').addEventListener('input', renderBoxes);
$('closeDialog').addEventListener('click', () => $('boxDialog').close());
$('exportJson').addEventListener('click', exportJson);
$('importJson').addEventListener('change', importJson);
$('exportCsv').addEventListener('click', exportCsv);
$('printAll').addEventListener('click', printAll);
$('saveSettings').addEventListener('click', saveSettings);
$('clearLocalBtn').addEventListener('click', clearLocalData);

function loadBoxes() {
  try { return JSON.parse(localStorage.getItem(DB_KEY)) || []; } catch { return []; }
}

function saveBoxes(autoCloud) {
  localStorage.setItem(DB_KEY, JSON.stringify(boxes));
  if (autoCloud && isCloudReady) {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => cloudSave(true), 700);
  }
}

function loadSettings() {
  const s = JSON.parse(localStorage.getItem(SETTINGS_KEY) || '{}');
  $('publicUrl').value = s.publicUrl || '';
}

function saveSettings() {
  const url = normalizeUrl($('publicUrl').value);
  $('publicUrl').value = url;
  localStorage.setItem(SETTINGS_KEY, JSON.stringify({ publicUrl: url }));
  alert('App URL saved. Generate QR codes again after changing it.');
}

function normalizeUrl(value) {
  let url = strip(value);
  if (!url) return '';
  if (!/^https?:\/\//i.test(url)) url = 'https://' + url;
  if (!url.endsWith('/')) url += '/';
  return url;
}

function resetForm() {
  $('boxForm').reset();
  $('editingId').value = '';
  $('priority').value = 'Normal';
  $('status').value = 'Pending';
}

function nextBoxId() {
  const nums = boxes.map(b => parseInt(String(b.id).replace(/\D/g, ''), 10)).filter(n => !isNaN(n));
  const n = nums.length ? Math.max(...nums) + 1 : 1;
  return String(n).padStart(3, '0');
}

function readPhoto(file) {
  return new Promise(resolve => {
    if (!file) return resolve('');
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.readAsDataURL(file);
  });
}

function renderBoxes() {
  const q = strip($('search').value).toLowerCase();
  const filtered = boxes.filter(b => [b.id, b.room, b.priority, b.status, b.notes, ...b.contents].join(' ').toLowerCase().includes(q));
  $('summary').textContent = `${boxes.length} box${boxes.length === 1 ? '' : 'es'} saved`;
  const root = $('boxes');
  root.innerHTML = '';
  if (!filtered.length) {
    root.innerHTML = '<div class="empty">No boxes match your search.</div>';
    return;
  }
  for (const b of filtered) {
    const div = document.createElement('div');
    div.className = 'card';
    div.innerHTML = `<h3>Box ${escapeHtml(b.id)}</h3><div class="meta">${escapeHtml(b.room || 'No room set')}</div><div class="chips"><span class="chip ${escapeHtml(b.priority)}">${escapeHtml(b.priority)}</span><span class="chip">${escapeHtml(b.status)}</span></div><ul class="items">${b.contents.slice(0,5).map(i => `<li>${escapeHtml(i)}</li>`).join('')}${b.contents.length > 5 ? `<li>+ ${b.contents.length - 5} more</li>` : ''}</ul><div class="card-actions"><button class="secondary" data-show="${escapeHtml(b.id)}">View QR</button><button class="ghost" data-edit="${escapeHtml(b.id)}">Edit</button><button class="ghost" data-print="${escapeHtml(b.id)}">Print</button><button class="danger ghost" data-delete="${escapeHtml(b.id)}">Delete</button></div>`;
    root.appendChild(div);
  }
  root.querySelectorAll('[data-show]').forEach(btn => btn.onclick = () => showBox(btn.dataset.show));
  root.querySelectorAll('[data-edit]').forEach(btn => btn.onclick = () => editBox(btn.dataset.edit));
  root.querySelectorAll('[data-print]').forEach(btn => btn.onclick = () => printOne(btn.dataset.print));
  root.querySelectorAll('[data-delete]').forEach(btn => btn.onclick = () => deleteBox(btn.dataset.delete));
}

function editBox(id) {
  const b = boxes.find(x => x.id === id);
  if (!b) return;
  $('editingId').value = b.id;
  $('boxId').value = b.id;
  $('room').value = b.room || '';
  $('priority').value = b.priority || 'Normal';
  $('status').value = b.status || 'Pending';
  $('contents').value = (b.contents || []).join('\n');
  $('notes').value = b.notes || '';
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

function deleteBox(id) {
  if (!confirm(`Delete box ${id}?`)) return;
  boxes = boxes.filter(b => b.id !== id);
  saveBoxes(true);
  renderBoxes();
}

function qrText(b) {
  const publicUrl = normalizeUrl($('publicUrl').value || (JSON.parse(localStorage.getItem(SETTINGS_KEY) || '{}').publicUrl || ''));
  if (publicUrl) return publicUrl.replace(/#.*$/, '') + '#boxId=' + encodeURIComponent(b.id);
  return `BOX ${b.id}`;
}

function makeQrDataUrl(text) {
  if (typeof qrcode !== 'function') {
    alert('QR library is not loaded. Refresh the page.');
    return '';
  }
  const qr = qrcode(0, 'M');
  qr.addData(text);
  qr.make();
  return qr.createDataURL(8, 2);
}

function showBox(id) {
  const b = boxes.find(x => x.id === id);
  if (!b) {
    alert('Box not found on this device or OneDrive. Sign in and load from OneDrive.');
    return;
  }
  const img = makeQrDataUrl(qrText(b));
  const qrValue = qrText(b);
  $('dialogContent').innerHTML = `<h2>Box ${escapeHtml(b.id)}</h2><div class="detail-grid"><div><p><strong>Room:</strong> ${escapeHtml(b.room || '')}</p><p><strong>Priority:</strong> ${escapeHtml(b.priority)} · <strong>Status:</strong> ${escapeHtml(b.status)}</p><h3>Contents</h3><ul>${b.contents.map(i => `<li>${escapeHtml(i)}</li>`).join('')}</ul>${b.notes ? `<h3>Notes</h3><p>${escapeHtml(b.notes)}</p>` : ''}${b.photo ? `<img class="photo-preview" src="${b.photo}" alt="Photo for box ${escapeHtml(b.id)}" />` : ''}</div><div><img class="qr" src="${img}" alt="QR code for box ${escapeHtml(b.id)}"/><p class="meta">Secure QR: it contains only the box ID.</p><p class="meta"><strong>QR starts with:</strong><br>${escapeHtml(qrValue.slice(0, 80))}${qrValue.length > 80 ? '...' : ''}</p><button class="secondary" onclick="downloadQr('${escapeJs(b.id)}')">Download QR</button></div></div>`;
  $('boxDialog').showModal();
}

window.downloadQr = function(id) {
  const b = boxes.find(x => x.id === id);
  if (!b) return;
  download(`qr-box-${b.id}.png`, makeQrDataUrl(qrText(b)));
};

async function renderFromHashIfPresent() {
  if (!location.hash.startsWith('#boxId=')) return;
  const id = decodeURIComponent(location.hash.slice(7));
  if (isCloudReady) await cloudLoad(true);
  setTimeout(() => showBox(id), 250);
}

function exportJson() {
  const data = JSON.stringify({ version: 4, exportedAt: today(), boxes }, null, 2);
  blobDownload('moving-data.json', data, 'application/json');
}

function importJson(ev) {
  const file = ev.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    try {
      const data = JSON.parse(reader.result);
      boxes = Array.isArray(data) ? data : (data.boxes || []);
      saveBoxes(true);
      renderBoxes();
      alert('Data imported successfully.');
    } catch {
      alert('The JSON file could not be read.');
    }
  };
  reader.readAsText(file);
  ev.target.value = '';
}

function exportCsv() {
  const rows = [['Box','Room','Priority','Status','Contents','Notes','Updated']].concat(boxes.map(b => [b.id,b.room,b.priority,b.status,(b.contents || []).join(' | '),b.notes,b.updatedAt]));
  const csv = rows.map(r => r.map(v => `"${String(v || '').replaceAll('"','""')}"`).join(',')).join('\n');
  blobDownload('moving-boxes.csv', csv, 'text/csv;charset=utf-8');
}

function printOne(id) {
  const b = boxes.find(x => x.id === id);
  if (!b) return;
  printLabels([b]);
}

function printAll() {
  printLabels(boxes);
}

function printLabels(list) {
  const area = document.createElement('div');
  area.className = 'print-area';
  area.innerHTML = list.map(b => `<section class="label"><img src="${makeQrDataUrl(qrText(b))}"/><h2>Box ${escapeHtml(b.id)}</h2><div class="room">${escapeHtml(b.room || '')}</div><p><strong>${escapeHtml(b.priority)}</strong> · ${escapeHtml(b.status)}</p><ul>${(b.contents || []).slice(0,12).map(i => `<li>${escapeHtml(i)}</li>`).join('')}</ul>${b.notes ? `<p><strong>Notes:</strong> ${escapeHtml(b.notes)}</p>` : ''}</section>`).join('');
  document.body.appendChild(area);
  window.print();
  setTimeout(() => area.remove(), 500);
}

function clearLocalData() {
  if (!confirm('Clear local data on this device? Your OneDrive cloud file will not be deleted.')) return;
  localStorage.removeItem(DB_KEY);
  boxes = [];
  renderBoxes();
}

function blobDownload(name, text, type) {
  const url = URL.createObjectURL(new Blob([text], { type }));
  download(name, url, true);
}

function download(name, href, revoke = false) {
  const a = document.createElement('a');
  a.href = href;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  if (revoke) setTimeout(() => URL.revokeObjectURL(href), 500);
}

function escapeHtml(s) {
  return String(s || '').replace(/[&<>'"]/g, c => ({
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    "'": '&#39;',
    '"': '&quot;'
  }[c]));
}

function escapeJs(s) {
  return String(s || '').replace(/['\\]/g, '\\$&');
}
