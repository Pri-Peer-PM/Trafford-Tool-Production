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

function setSaveStatus(text, type = '') {
  saveStatus.textContent = text;
  saveStatus.className = 'save-status ' + type;
}

async function saveConfiguration() {
  const payload = exportConfigPayload();
  const missing = Object.entries(payload).find(([, value]) => !String(value).trim());
  if (missing) {
    setSaveStatus('All configuration fields are required.', 'error');
    return;
  }
  saveConfigButton.disabled = true;
  setSaveStatus('Saving…');
  try {
    const response = await fetch('/api/export-config', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
    const result = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(result.error || 'Configuration save failed');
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

saveConfigButton.addEventListener('click', saveConfiguration);
previewButton.addEventListener('click', previewRules);
downloadButton.addEventListener('click', downloadTrf);
downloadTopButton.addEventListener('click', downloadTrf);
sampleButton.addEventListener('click', () => {
  window.location.href = '/sample-input';
});
