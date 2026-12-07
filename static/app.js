const fileInput = document.getElementById('fileInput');
const dropzone = document.getElementById('dropzone');
const fileName = document.getElementById('fileName');
const previewButton = document.getElementById('previewButton');
const downloadButton = document.getElementById('downloadButton');
const downloadTopButton = document.getElementById('downloadTopButton');
const sampleButton = document.getElementById('sampleButton');
const statusMessage = document.getElementById('statusMessage');
const warningsPanel = document.getElementById('warningsPanel');
const warningsList = document.getElementById('warningsList');
const rulesTable = document.getElementById('rulesTable');
const resultsSubtitle = document.getElementById('resultsSubtitle');
const jsonPanel = document.getElementById('jsonPanel');
const jsonPreview = document.getElementById('jsonPreview');
const saveConfigButton = document.getElementById('saveConfigButton');
const saveStatus = document.getElementById('saveStatus');
const importConfigButton = document.getElementById('importConfigButton');
const configImportInput = document.getElementById('configImportInput');
const importConfigStatus = document.getElementById('importConfigStatus');

const EXPORT_CONFIG_FIELDS = [
  'client_name',
  'client_key',
  'site_code',
  'site_name',
  'rule_prefix',
  'status',
  'exported_by'
];
const EXPORT_CONFIG_SAVED_KEY = 'traffordTool.exportConfig.saved';
const EXPORT_CONFIG_DRAFT_KEY = 'traffordTool.exportConfig.draft';
const STATUS_DRAFT_MIGRATION_KEY = 'traffordTool.exportConfig.statusDraftMigration';
const AUTH_SESSION_KEY = 'traffordTool.supabaseAuthSession';
const configAuthEmail = document.getElementById('configAuthEmail');
const configAuthPassword = document.getElementById('configAuthPassword');
const configSignInButton = document.getElementById('configSignInButton');
const configSignUpButton = document.getElementById('configSignUpButton');
const configSignOutButton = document.getElementById('configSignOutButton');
const configAuthStatus = document.getElementById('configAuthStatus');
let cachedSupabaseConfig = null;

function setStatus(text, type = '') {
  statusMessage.textContent = text;
  statusMessage.className = 'status ' + type;
}

function selectedFile() {
  const file = fileInput.files && fileInput.files[0];
  if (!file) {
    setStatus('Please choose an Excel .xlsx file first.', 'error');
    return null;
  }
  return file;
}

function formDataWithFile() {
  const file = selectedFile();
  if (!file) return null;
  const data = new FormData();
  data.append('file', file);
  const config = new FormData(document.getElementById('configForm'));
  for (const [key, value] of config.entries()) data.append(key, value);
  return data;
}

function updateFileName(file) {
  fileName.textContent = file ? file.name : 'No file selected';
}

fileInput.addEventListener('change', () => {
  updateFileName(fileInput.files[0]);
  setStatus('File selected. Run Preview Rules to inspect the conversion.');
});

['dragenter', 'dragover'].forEach(eventName => {
  dropzone.addEventListener(eventName, event => {
    event.preventDefault();
    dropzone.classList.add('dragging');
  });
});
['dragleave', 'drop'].forEach(eventName => {
  dropzone.addEventListener(eventName, event => {
    event.preventDefault();
    dropzone.classList.remove('dragging');
  });
});
dropzone.addEventListener('drop', event => {
  const file = event.dataTransfer.files && event.dataTransfer.files[0];
  if (!file) return;
  if (!file.name.toLowerCase().endsWith('.xlsx')) {
    setStatus('Only .xlsx files are supported.', 'error');
    return;
  }
  const transfer = new DataTransfer();
  transfer.items.add(file);
  fileInput.files = transfer.files;
  updateFileName(file);
  setStatus('File selected. Run Preview Rules to inspect the conversion.');
});

function renderSummary(data) {
  document.getElementById('statRows').textContent = data.inputRows;
  document.getElementById('statActionable').textContent = data.actionableClauses;
  document.getElementById('statRules').textContent = data.ruleCount;
  document.getElementById('statWarnings').textContent = data.warningCount;
  resultsSubtitle.textContent = `Showing ${data.ruleCount} generated rules from ${data.filename}`;

  if (!data.warnings.length) {
    warningsPanel.classList.add('hidden');
    warningsList.innerHTML = '';
  } else {
    warningsPanel.classList.remove('hidden');
    warningsList.innerHTML = data.warnings.map(warning => `<li>${escapeHtml(warning)}</li>`).join('');
  }

  if (!data.rules.length) {
    rulesTable.innerHTML = '<tr class="empty-row"><td colspan="6">No actionable rules found</td></tr>';
  } else {
    rulesTable.innerHTML = data.rules.map(rule => `
      <tr>
        <td><span class="rule-name">${escapeHtml(rule.name)}</span><span class="rule-id">${escapeHtml(rule.ruleId)}</span></td>
        <td><span class="badge ${rule.type === 'defaults' ? 'defaults' : ''}">${escapeHtml(rule.type)}</span></td>
        <td><div class="list-text">${escapeHtml(rule.inputs.join(', '))}</div></td>
        <td><div class="list-text">${escapeHtml(rule.outputs.join(', '))}</div></td>
        <td>${rule.decisionRows}</td>
        <td>${escapeHtml(rule.sourceRows.join(', '))}</td>
      </tr>
    `).join('');
  }

  if (data.firstRulePreview) {
    jsonPanel.classList.remove('hidden');
    jsonPreview.textContent = JSON.stringify(data.firstRulePreview, null, 2);
  } else {
    jsonPanel.classList.add('hidden');
    jsonPreview.textContent = '';
  }
}


function exportConfigPayload() {
  return Object.fromEntries(new FormData(document.getElementById('configForm')).entries());
}


function readStoredConfig(key) {
  try {
    const raw = localStorage.getItem(key);
    return raw ? JSON.parse(raw) : null;
  } catch (error) {
    return null;
  }
}

function writeStoredConfig(key, payload) {
  try {
    localStorage.setItem(key, JSON.stringify(payload));
  } catch (error) {
  }
}

function removeStoredConfig(key) {
  try {
    localStorage.removeItem(key);
  } catch (error) {
  }
}

function applyStoredConfig(payload) {
  for (const field of EXPORT_CONFIG_FIELDS) {
    if (payload && Object.prototype.hasOwnProperty.call(payload, field)) {
      configField(field).value = String(payload[field] == null ? '' : payload[field]);
    }
  }
}


function migrateStoredStatusesToDraft() {
  try {
    if (localStorage.getItem(STATUS_DRAFT_MIGRATION_KEY)) return;
    [EXPORT_CONFIG_SAVED_KEY, EXPORT_CONFIG_DRAFT_KEY].forEach((key) => {
      const raw = localStorage.getItem(key);
      if (!raw) return;
      const config = JSON.parse(raw);
      if (config && config.status === 'approved') {
        config.status = 'draft';
        localStorage.setItem(key, JSON.stringify(config));
      }
    });
    localStorage.setItem(STATUS_DRAFT_MIGRATION_KEY, 'done');
  } catch (error) {
  }
}

function restoreStoredConfiguration() {
  const draft = readStoredConfig(EXPORT_CONFIG_DRAFT_KEY);
  const saved = readStoredConfig(EXPORT_CONFIG_SAVED_KEY);
  const stored = draft || saved;
  if (!stored) return;
  applyStoredConfig(stored);
  if (draft) {
    setImportStatus('Unsaved imported configuration restored.');
    setSaveStatus('Not saved yet');
  } else {
    setSaveStatus('Last saved configuration restored.', 'success');
  }
}

function setSaveStatus(text, type = '') {
  saveStatus.textContent = text;
  saveStatus.className = 'save-status ' + type;
}


function setImportStatus(text, type = '') {
  importConfigStatus.textContent = text;
  importConfigStatus.className = 'import-status ' + type;
}

function configField(name) {
  return document.getElementById('configForm').elements[name];
}

function importDefault(name) {
  const field = configField(name);
  return field.dataset.importDefault || field.value;
}

function entriesFromConfigObject(value, label) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new Error(label + ' was not found in the import file.');
  }
  const entries = Object.entries(value)
    .map(([key, item]) => [String(key).trim(), String(item == null ? '' : item).trim()])
    .filter(([key, item]) => key && item);
  if (!entries.length) throw new Error(label + ' does not contain a usable key/value entry.');
  return entries;
}

async function importConfiguration(file) {
  if (!/\.(trf|json)$/i.test(file.name)) {
    setImportStatus('Please choose a .trf or .json export file.', 'error');
    return;
  }
  setImportStatus('Reading ' + file.name + '…');
  try {
    const text = await file.text();
    const data = JSON.parse(text);
    const clients = entriesFromConfigObject(data.clientNames, 'clientNames');
    const sites = entriesFromConfigObject(data.siteNames, 'siteNames');
    const [clientKey, clientName] = clients[0];
    const [siteCode, siteName] = sites[0];

    configField('client_name').value = clientName;
    configField('client_key').value = clientKey;
    configField('site_code').value = siteCode;
    configField('site_name').value = siteName;
    configField('rule_prefix').value = importDefault('rule_prefix');
    configField('status').value = importDefault('status');
    configField('exported_by').value = importDefault('exported_by');

    writeStoredConfig(EXPORT_CONFIG_DRAFT_KEY, exportConfigPayload());
    const extra = clients.length > 1 || sites.length > 1 ? ' First client/site entry used.' : '';
    setImportStatus('Imported ' + clientName + ' / ' + siteName + '.' + extra, 'success');
    setSaveStatus('Not saved yet');
    setStatus('Export configuration imported. Review it before preview or export.', 'success');
  } catch (error) {
    setImportStatus(error instanceof SyntaxError ? 'The import file is not valid JSON.' : error.message, 'error');
  }
}


function setAuthStatus(text, type = '') {
  configAuthStatus.textContent = text;
  configAuthStatus.className = 'auth-status ' + type;
}

function readAuthSession() {
  try {
    const raw = localStorage.getItem(AUTH_SESSION_KEY);
    return raw ? JSON.parse(raw) : null;
  } catch (error) {
    return null;
  }
}

function writeAuthSession(data) {
  if (!data || !data.access_token) return null;
  const expiresAt = data.expires_at || Math.floor(Date.now() / 1000) + (data.expires_in || 3600);
  const session = {
    access_token: data.access_token,
    refresh_token: data.refresh_token || '',
    expires_at: expiresAt,
    email: data.user && data.user.email ? data.user.email : ''
  };
  try {
    localStorage.setItem(AUTH_SESSION_KEY, JSON.stringify(session));
  } catch (error) {
  }
  return session;
}

function clearAuthSession() {
  try {
    localStorage.removeItem(AUTH_SESSION_KEY);
  } catch (error) {
  }
}

function updateAuthUi() {
  const signedIn = Boolean(readAuthSession() && readAuthSession().access_token);
  configAuthEmail.hidden = signedIn;
  configAuthPassword.hidden = signedIn;
  configSignInButton.hidden = signedIn;
  configSignUpButton.hidden = signedIn;
  configSignOutButton.hidden = !signedIn;
}

async function browserSupabaseConfig() {
  if (cachedSupabaseConfig) return cachedSupabaseConfig;
  const response = await fetch('/api/supabase-browser-config');
  const payload = await response.json();
  if (!response.ok || !payload.configured) throw new Error('Supabase authentication is not configured on the server.');
  cachedSupabaseConfig = payload;
  return payload;
}

async function supabaseAuthRequest(path, payload, accessToken) {
  const config = await browserSupabaseConfig();
  const headers = {
    apikey: config.publishableKey,
    'Content-Type': 'application/json'
  };
  if (accessToken) headers.Authorization = 'Bearer ' + accessToken;
  const response = await fetch(config.url + '/auth/v1' + path, {
    method: 'POST',
    headers,
    body: JSON.stringify(payload || {})
  });
  const result = await response.json().catch(() => ({}));
  if (!response.ok) {
    throw new Error(result.error_description || result.msg || result.message || 'Supabase authentication failed');
  }
  return result;
}

async function validAccessToken() {
  const session = readAuthSession();
  if (!session || !session.access_token) return null;
  const now = Math.floor(Date.now() / 1000);
  if (session.expires_at && session.expires_at > now + 30) return session.access_token;
  if (!session.refresh_token) {
    clearAuthSession();
    updateAuthUi();
    return null;
  }
  try {
    const refreshed = await supabaseAuthRequest('/token?grant_type=refresh_token', {
      refresh_token: session.refresh_token
    });
    const stored = writeAuthSession(refreshed);
    return stored ? stored.access_token : null;
  } catch (error) {
    clearAuthSession();
    updateAuthUi();
    return null;
  }
}

function authCredentials() {
  const email = configAuthEmail.value.trim();
  const password = configAuthPassword.value;
  if (!email || !password) {
    setAuthStatus('Enter your Supabase email and password.', 'error');
    return null;
  }
  return { email, password };
}

async function restoreLatestConfiguration() {
  const token = await validAccessToken();
  if (!token) {
    setAuthStatus('Sign in to save and restore across devices.');
    return false;
  }
  try {
    const response = await fetch('/api/export-config/latest', {
      headers: { Authorization: 'Bearer ' + token }
    });
    const result = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(result.error || 'Configuration restore failed');
    if (result.record) {
      applyStoredConfig(result.record);
      writeStoredConfig(EXPORT_CONFIG_SAVED_KEY, result.record);
      removeStoredConfig(EXPORT_CONFIG_DRAFT_KEY);
      setSaveStatus('Restored from Supabase.', 'success');
      setAuthStatus('Signed in. Latest configuration restored.', 'success');
    } else {
      setAuthStatus('Signed in. No saved configuration exists for this environment yet.', 'success');
    }
    return true;
  } catch (error) {
    setAuthStatus(error.message, 'error');
    return false;
  }
}

async function signInConfiguration() {
  const credentials = authCredentials();
  if (!credentials) return;
  configSignInButton.disabled = true;
  setAuthStatus('Signing in…');
  try {
    const result = await supabaseAuthRequest('/token?grant_type=password', credentials);
    if (!writeAuthSession(result)) throw new Error('Supabase did not return a session.');
    configAuthPassword.value = '';
    updateAuthUi();
    await restoreLatestConfiguration();
  } catch (error) {
    setAuthStatus(error.message, 'error');
  } finally {
    configSignInButton.disabled = false;
  }
}

async function signUpConfiguration() {
  const credentials = authCredentials();
  if (!credentials) return;
  configSignUpButton.disabled = true;
  setAuthStatus('Creating Supabase user…');
  try {
    const result = await supabaseAuthRequest('/signup', credentials);
    if (writeAuthSession(result)) {
      configAuthPassword.value = '';
      updateAuthUi();
      await restoreLatestConfiguration();
    } else {
      setAuthStatus('User created. Confirm the email if required, then sign in.', 'success');
    }
  } catch (error) {
    setAuthStatus(error.message, 'error');
  } finally {
    configSignUpButton.disabled = false;
  }
}

async function signOutConfiguration() {
  const token = await validAccessToken();
  if (token) {
    try {
      await supabaseAuthRequest('/logout', {}, token);
    } catch (error) {
    }
  }
  clearAuthSession();
  updateAuthUi();
  setAuthStatus('Signed out. Browser-restored values remain on this device.', 'success');
}

async function initializeConfigurationAuth() {
  updateAuthUi();
  if (!readAuthSession()) {
    setAuthStatus('Sign in to save and restore across devices.');
    return;
  }
  setAuthStatus('Restoring configuration…');
  await restoreLatestConfiguration();
}

async function saveConfiguration() {
  const payload = exportConfigPayload();
  const missing = Object.entries(payload).find(([, value]) => !String(value).trim());
  if (missing) {
    setSaveStatus('All configuration fields are required.', 'error');
    return;
  }
  const token = await validAccessToken();
  if (!token) {
    setSaveStatus('Sign in before saving the configuration.', 'error');
    setAuthStatus('Sign in before saving the configuration.', 'error');
    return;
  }
  saveConfigButton.disabled = true;
  setSaveStatus('Saving…');
  try {
    const response = await fetch('/api/export-config', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + token },
      body: JSON.stringify(payload)
    });
    const result = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(result.error || 'Configuration save failed');
    writeStoredConfig(EXPORT_CONFIG_SAVED_KEY, payload);
    removeStoredConfig(EXPORT_CONFIG_DRAFT_KEY);
    setSaveStatus('Saved to Supabase.', 'success');
    setStatus('Export configuration saved to Supabase.', 'success');
  } catch (error) {
    setSaveStatus(error.message, 'error');
  } finally {
    saveConfigButton.disabled = false;
  }
}

async function previewRules() {
  const data = formDataWithFile();
  if (!data) return;
  previewButton.disabled = true;
  setStatus('Parsing Excel and generating preview…');
  try {
    const response = await fetch('/api/preview', { method: 'POST', body: data });
    const payload = await response.json();
    if (!response.ok) throw new Error(payload.error || 'Preview failed');
    renderSummary(payload);
    setStatus(`Preview complete: ${payload.ruleCount} rules generated.`, payload.warningCount ? '' : 'success');
  } catch (error) {
    setStatus(error.message, 'error');
  } finally {
    previewButton.disabled = false;
  }
}

async function downloadTrf() {
  const data = formDataWithFile();
  if (!data) return;
  downloadButton.disabled = true;
  downloadTopButton.disabled = true;
  setStatus('Generating TRF export…');
  try {
    const response = await fetch('/api/generate', { method: 'POST', body: data });
    if (!response.ok) {
      const payload = await response.json().catch(() => ({}));
      throw new Error(payload.error || 'TRF generation failed');
    }
    const blob = await response.blob();
    const disposition = response.headers.get('Content-Disposition') || '';
    const match = disposition.match(/filename="?([^";]+)"?/);
    const name = match ? match[1] : 'RULES-output.trf';
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = name;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    setStatus('TRF export downloaded.', 'success');
  } catch (error) {
    setStatus(error.message, 'error');
  } finally {
    downloadButton.disabled = false;
    downloadTopButton.disabled = false;
  }
}

function escapeHtml(value) {
  return String(value)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#039;');
}

migrateStoredStatusesToDraft();
restoreStoredConfiguration();
initializeConfigurationAuth();

configSignInButton.addEventListener('click', signInConfiguration);
configSignUpButton.addEventListener('click', signUpConfiguration);
configSignOutButton.addEventListener('click', signOutConfiguration);
importConfigButton.addEventListener('click', () => configImportInput.click());
configImportInput.addEventListener('change', async event => {
  const file = event.target.files && event.target.files[0];
  if (file) await importConfiguration(file);
  configImportInput.value = '';
});
saveConfigButton.addEventListener('click', saveConfiguration);
previewButton.addEventListener('click', previewRules);
downloadButton.addEventListener('click', downloadTrf);
downloadTopButton.addEventListener('click', downloadTrf);
sampleButton.addEventListener('click', () => {
  window.location.href = '/sample-input';
});
