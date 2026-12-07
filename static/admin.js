const SESSION_KEY = 'traffordTool.supabaseAuthSession';
const adminEmail = document.getElementById('adminEmail');
const adminPassword = document.getElementById('adminPassword');
const adminSignInButton = document.getElementById('adminSignInButton');
const adminSignOutButton = document.getElementById('adminSignOutButton');
const adminAuthStatus = document.getElementById('adminAuthStatus');
const newUserEmail = document.getElementById('newUserEmail');
const addUserButton = document.getElementById('addUserButton');
const addUserStatus = document.getElementById('addUserStatus');
const approvedUsersList = document.getElementById('approvedUsersList');
let config = null;

function setStatus(element, text, type = '') {
  element.textContent = text;
  element.className = 'auth-status ' + type;
}
function readSession() {
  try { return JSON.parse(localStorage.getItem(SESSION_KEY) || 'null'); } catch (error) { return null; }
}
function writeSession(data) {
  if (!data || !data.access_token) return null;
  const session = {
    access_token: data.access_token,
    refresh_token: data.refresh_token || '',
    expires_at: data.expires_at || Math.floor(Date.now() / 1000) + (data.expires_in || 3600),
    email: data.user && data.user.email ? data.user.email : ''
  };
  localStorage.setItem(SESSION_KEY, JSON.stringify(session));
  return session;
}
function updateUi() {
  const signedIn = Boolean(readSession() && readSession().access_token);
  adminEmail.hidden = signedIn;
  adminPassword.hidden = signedIn;
  adminSignInButton.hidden = signedIn;
  adminSignOutButton.hidden = !signedIn;
}
async function browserConfig() {
  if (config) return config;
  const response = await fetch('/api/supabase-browser-config');
  config = await response.json();
  if (!config.configured) throw new Error('Supabase authentication is not configured.');
  return config;
}
async function authRequest(path, payload, token) {
  const cfg = await browserConfig();
  const headers = { apikey: cfg.publishableKey, 'Content-Type': 'application/json' };
  if (token) headers.Authorization = 'Bearer ' + token;
  const response = await fetch(cfg.url + '/auth/v1' + path, { method: 'POST', headers, body: JSON.stringify(payload || {}) });
  const result = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(result.error_description || result.msg || result.message || 'Authentication failed');
  return result;
}
async function validToken() {
  const session = readSession();
  if (!session) return null;
  if (session.expires_at > Math.floor(Date.now() / 1000) + 30) return session.access_token;
  if (!session.refresh_token) { localStorage.removeItem(SESSION_KEY); updateUi(); return null; }
  try {
    const refreshed = await authRequest('/token?grant_type=refresh_token', { refresh_token: session.refresh_token });
    return writeSession(refreshed).access_token;
  } catch (error) {
    localStorage.removeItem(SESSION_KEY); updateUi(); return null;
  }
}
async function apiRequest(path, options = {}) {
  const token = await validToken();
  if (!token) throw new Error('Sign in as an admin first.');
  const headers = Object.assign({}, options.headers || {}, { Authorization: 'Bearer ' + token });
  const response = await fetch(path, Object.assign({}, options, { headers }));
  const result = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(result.error || 'Admin request failed');
  return result;
}
function renderUsers(users) {
  approvedUsersList.innerHTML = '';
  if (!users.length) {
    const item = document.createElement('li');
    item.textContent = 'No approved users found.';
    approvedUsersList.appendChild(item);
    return;
  }
  users.forEach((user) => {
    const item = document.createElement('li');
    item.textContent = user.email;
    approvedUsersList.appendChild(item);
  });
}
async function loadUsers() {
  try {
    const result = await apiRequest('/api/admin/export-config-users');
    renderUsers(result.users || []);
    setStatus(adminAuthStatus, 'Signed in as an admin.', 'success');
  } catch (error) {
    renderUsers([]);
    setStatus(adminAuthStatus, error.message, 'error');
  }
}
async function signIn() {
  if (!adminEmail.value.trim() || !adminPassword.value) {
    setStatus(adminAuthStatus, 'Enter the admin email and password.', 'error');
    return;
  }
  try {
    const result = await authRequest('/token?grant_type=password', { email: adminEmail.value.trim(), password: adminPassword.value });
    writeSession(result);
    adminPassword.value = '';
    updateUi();
    await loadUsers();
  } catch (error) {
    setStatus(adminAuthStatus, error.message, 'error');
  }
}
async function signOut() {
  const token = await validToken();
  if (token) { try { await authRequest('/logout', {}, token); } catch (error) {} }
  localStorage.removeItem(SESSION_KEY);
  renderUsers([]);
  updateUi();
  setStatus(adminAuthStatus, 'Signed out.', 'success');
}
async function addUser() {
  const email = newUserEmail.value.trim();
  if (!email) { setStatus(addUserStatus, 'Enter an email address.', 'error'); return; }
  addUserButton.disabled = true;
  try {
    await apiRequest('/api/admin/export-config-users', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ email })
    });
    newUserEmail.value = '';
    setStatus(addUserStatus, 'User approved.', 'success');
    await loadUsers();
  } catch (error) {
    setStatus(addUserStatus, error.message, 'error');
  } finally {
    addUserButton.disabled = false;
  }
}

adminSignInButton.addEventListener('click', signIn);
adminSignOutButton.addEventListener('click', signOut);
addUserButton.addEventListener('click', addUser);
updateUi();
if (readSession()) loadUsers();
