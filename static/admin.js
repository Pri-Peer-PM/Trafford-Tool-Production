const SESSION_KEY = 'traffordTool.supabaseAuthSession';
const adminEmail = document.getElementById('adminEmail');
const adminPassword = document.getElementById('adminPassword');
const adminSignInButton = document.getElementById('adminSignInButton');
const adminSignOutButton = document.getElementById('adminSignOutButton');
const adminResetPasswordButton = document.getElementById('adminResetPasswordButton');
const adminAuthStatus = document.getElementById('adminAuthStatus');
const newUserEmail = document.getElementById('newUserEmail');
const newUserRole = document.getElementById('newUserRole');
const createUserButton = document.getElementById('createUserButton');
const userActionStatus = document.getElementById('userActionStatus');
const userTableBody = document.getElementById('userTableBody');
const currentUserSummary = document.getElementById('currentUserSummary');
let config = null;

function setAdminStatus(element, text, type = '') {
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
  adminResetPasswordButton.hidden = signedIn;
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
    const stored = writeSession(refreshed);
    return stored ? stored.access_token : null;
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
  if (!response.ok) throw new Error(result.error || 'User management request failed');
  return result;
}
function emptyUsers(message) {
  userTableBody.innerHTML = '';
  const row = document.createElement('tr');
  const cell = document.createElement('td');
  cell.colSpan = 3;
  cell.textContent = message;
  row.appendChild(cell);
  userTableBody.appendChild(row);
}
function renderUsers(users) {
  userTableBody.innerHTML = '';
  if (!users.length) { emptyUsers('No approved users found.'); return; }
  users.forEach((user) => {
    const row = document.createElement('tr');
    const emailCell = document.createElement('td');
    const roleCell = document.createElement('td');
    const actionsCell = document.createElement('td');
    const input = document.createElement('input');
    input.type = 'email';
    input.value = user.email;
    const roleSelect = document.createElement('select');
    const userOption = document.createElement('option');
    userOption.value = 'user';
    userOption.textContent = 'User';
    const adminOption = document.createElement('option');
    adminOption.value = 'admin';
    adminOption.textContent = 'Admin';
    roleSelect.appendChild(userOption);
    roleSelect.appendChild(adminOption);
    roleSelect.value = user.role === 'admin' ? 'admin' : 'user';
    const editLink = document.createElement('button');
    editLink.className = 'action-link';
    editLink.type = 'button';
    editLink.textContent = 'Edit';
    editLink.addEventListener('click', () => updateUser(user.email, input.value, roleSelect.value));
    const passwordLink = document.createElement('button');
    passwordLink.className = 'action-link';
    passwordLink.type = 'button';
    passwordLink.textContent = 'Update Password';
    passwordLink.addEventListener('click', () => sendUserPasswordReset(user.email));
    const deleteLink = document.createElement('button');
    deleteLink.className = 'action-link danger-link';
    deleteLink.type = 'button';
    deleteLink.textContent = 'Delete';
    deleteLink.addEventListener('click', () => deleteUser(user.email));
    emailCell.appendChild(input);
    roleCell.appendChild(roleSelect);
    actionsCell.appendChild(editLink);
    actionsCell.appendChild(passwordLink);
    actionsCell.appendChild(deleteLink);
    row.appendChild(emailCell);
    row.appendChild(roleCell);
    row.appendChild(actionsCell);
    userTableBody.appendChild(row);
  });
}


async function loadCurrentUser() {
  const token = await validToken();
  if (!token) {
    currentUserSummary.textContent = 'Not signed in';
    currentUserSummary.className = 'current-user-summary';
    return null;
  }
  try {
    const response = await fetch('/api/export-config/current-user', {
      headers: { Authorization: 'Bearer ' + token }
    });
    const result = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(result.error || 'Unable to load the current user');
    const user = result.user || {};
    const email = user.email || (readSession() && readSession().email) || 'unknown email';
    const role = user.role || 'not approved';
    currentUserSummary.textContent = 'Signed in as ' + email + ' — role: ' + role;
    currentUserSummary.className = 'current-user-summary ' + (role === 'admin' ? 'success' : 'error');
    return user;
  } catch (error) {
    const session = readSession();
    currentUserSummary.textContent = 'Signed in as ' + ((session && session.email) || 'unknown email') + ' — role unavailable';
    currentUserSummary.className = 'current-user-summary error';
    return null;
  }
}

async function loadUsers() {
  const currentUserPromise = loadCurrentUser();
  try {
    const result = await apiRequest('/api/admin/export-config-users');
    renderUsers(result.users || []);
    setAdminStatus(adminAuthStatus, 'Signed in as an admin.', 'success');
  } catch (error) {
    emptyUsers('Unable to load users.');
    setAdminStatus(adminAuthStatus, error.message, 'error');
  }
  await currentUserPromise;
}

async function requestAdminPasswordReset() {
  const email = adminEmail.value.trim();
  if (!email) { setAdminStatus(adminAuthStatus, 'Enter the admin email first.', 'error'); return; }
  adminResetPasswordButton.disabled = true;
  try {
    const cfg = await browserConfig();
    const redirectTo = encodeURIComponent(window.location.origin + '/');
    const response = await fetch(cfg.url + '/auth/v1/recover?redirect_to=' + redirectTo, {
      method: 'POST',
      headers: { apikey: cfg.publishableKey, 'Content-Type': 'application/json' },
      body: JSON.stringify({ email })
    });
    if (!response.ok) {
      const result = await response.json().catch(() => ({}));
      throw new Error(result.error_description || result.msg || result.message || 'Password reset request failed');
    }
    setAdminStatus(adminAuthStatus, 'If the account exists, a password reset email has been sent.', 'success');
  } catch (error) {
    setAdminStatus(adminAuthStatus, error.message, 'error');
  } finally {
    adminResetPasswordButton.disabled = false;
  }
}

async function signIn() {
  if (!adminEmail.value.trim() || !adminPassword.value) {
    setAdminStatus(adminAuthStatus, 'Enter the admin email and password.', 'error');
    return;
  }
  try {
    const result = await authRequest('/token?grant_type=password', { email: adminEmail.value.trim(), password: adminPassword.value });
    writeSession(result);
    adminPassword.value = '';
    updateUi();
    await loadUsers();
  } catch (error) {
    setAdminStatus(adminAuthStatus, error.message, 'error');
  }
}
async function signOut() {
  const token = await validToken();
  if (token) { try { await authRequest('/logout', {}, token); } catch (error) {} }
  localStorage.removeItem(SESSION_KEY);
  emptyUsers('Sign in to view users.');
  currentUserSummary.textContent = 'Not signed in';
  currentUserSummary.className = 'current-user-summary';
  updateUi();
  setAdminStatus(adminAuthStatus, 'Signed out.', 'success');
}
async function createUser() {
  const email = newUserEmail.value.trim();
  if (!email) { setAdminStatus(userActionStatus, 'Enter an email address.', 'error'); return; }
  createUserButton.disabled = true;
  try {
    await apiRequest('/api/admin/export-config-users', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ email, role: newUserRole.value })
    });
    newUserEmail.value = '';
    setAdminStatus(userActionStatus, 'User created.', 'success');
    await loadUsers();
  } catch (error) {
    setAdminStatus(userActionStatus, error.message, 'error');
  } finally {
    createUserButton.disabled = false;
  }
}
async function updateUser(oldEmail, newEmail, role) {
  if (!newEmail.trim()) { setAdminStatus(userActionStatus, 'Enter a replacement email address.', 'error'); return; }
  try {
    await apiRequest('/api/admin/export-config-users', {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ old_email: oldEmail, new_email: newEmail.trim(), role })
    });
    setAdminStatus(userActionStatus, 'User updated.', 'success');
    await loadUsers();
  } catch (error) {
    setAdminStatus(userActionStatus, error.message, 'error');
  }
}
async function sendUserPasswordReset(email) {
  try {
    const cfg = await browserConfig();
    const redirectTo = encodeURIComponent(window.location.origin + '/');
    const response = await fetch(cfg.url + '/auth/v1/recover?redirect_to=' + redirectTo, {
      method: 'POST',
      headers: { apikey: cfg.publishableKey, 'Content-Type': 'application/json' },
      body: JSON.stringify({ email })
    });
    if (!response.ok) {
      const result = await response.json().catch(() => ({}));
      throw new Error(result.error_description || result.msg || result.message || 'Password update email failed');
    }
    setAdminStatus(userActionStatus, 'Password update email sent to ' + email + '.', 'success');
  } catch (error) {
    setAdminStatus(userActionStatus, error.message, 'error');
  }
}

async function deleteUser(email) {
  if (!confirm('Delete access for ' + email + '?')) return;
  try {
    await apiRequest('/api/admin/export-config-users', {
      method: 'DELETE',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ email })
    });
    setAdminStatus(userActionStatus, 'User deleted.', 'success');
    await loadUsers();
  } catch (error) {
    setAdminStatus(userActionStatus, error.message, 'error');
  }
}

adminSignInButton.addEventListener('click', signIn);
adminResetPasswordButton.addEventListener('click', requestAdminPasswordReset);
adminSignOutButton.addEventListener('click', signOut);
createUserButton.addEventListener('click', createUser);
emptyUsers('Sign in to view users.');
updateUi();
window.loadExportConfigUsers = loadUsers;
if (readSession()) loadUsers();
