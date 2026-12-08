const sapTasksFileInput = document.getElementById('sapTasksFileInput');
const sapTasksDropzone = document.getElementById('sapTasksDropzone');
const sapTasksFileName = document.getElementById('sapTasksFileName');
const sapTasksPreviewButton = document.getElementById('sapTasksPreviewButton');
const sapTasksDownloadButton = document.getElementById('sapTasksDownloadButton');
const sapTasksSampleButton = document.getElementById('sapTasksSampleButton');
const sapTasksStatusMessage = document.getElementById('sapTasksStatusMessage');
const sapTasksWarningsPanel = document.getElementById('sapTasksWarningsPanel');
const sapTasksWarningsList = document.getElementById('sapTasksWarningsList');
const sapTasksRulesTable = document.getElementById('sapTasksRulesTable');
const sapTasksResultsSubtitle = document.getElementById('sapTasksResultsSubtitle');
const sapTasksJsonPanel = document.getElementById('sapTasksJsonPanel');
const sapTasksJsonPreview = document.getElementById('sapTasksJsonPreview');

function setSapTasksStatus(text, type = '') {
  sapTasksStatusMessage.textContent = text;
  sapTasksStatusMessage.className = 'status ' + type;
}

function sapTasksEscapeHtml(value) {
  return String(value)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#039;');
}

function selectedSapTasksFile() {
  const file = sapTasksFileInput.files && sapTasksFileInput.files[0];
  if (!file) {
    setSapTasksStatus('Please choose an Excel .xlsx SAP Tasks file first.', 'error');
    return null;
  }
  return file;
}

function sapTasksFormDataWithFile() {
  const file = selectedSapTasksFile();
  if (!file) return null;
  const data = new FormData();
  data.append('file', file);
  const config = new FormData(document.getElementById('configForm'));
  for (const [key, value] of config.entries()) data.append(key, value);
  return data;
}

const initialSapTasksPreview = { subtitle: sapTasksResultsSubtitle.textContent, table: sapTasksRulesTable.innerHTML };

function resetSapTasksPreview() {
  ['Rows', 'Actionable', 'Rules', 'Warnings'].forEach(name => {
    document.getElementById('sapTasksStat' + name).textContent = '0';
  });
  sapTasksResultsSubtitle.textContent = initialSapTasksPreview.subtitle;
  sapTasksRulesTable.innerHTML = initialSapTasksPreview.table;
  sapTasksWarningsPanel.classList.add('hidden');
  sapTasksWarningsList.innerHTML = '';
  sapTasksJsonPanel.classList.add('hidden');
  sapTasksJsonPreview.textContent = '';
}

function updateSapTasksFileName(file) {
  sapTasksFileName.textContent = file ? file.name : 'No file selected';
  resetSapTasksPreview();
}

function renderSapTasksSummary(data) {
  document.getElementById('sapTasksStatRows').textContent = data.inputRows;
  document.getElementById('sapTasksStatActionable').textContent = data.actionableClauses;
  document.getElementById('sapTasksStatRules').textContent = data.ruleCount;
  document.getElementById('sapTasksStatWarnings').textContent = data.warningCount;
  sapTasksResultsSubtitle.textContent = `Showing ${data.ruleCount} generated SAP Task rules from ${data.filename}`;

  if (!data.warnings.length) {
    sapTasksWarningsPanel.classList.add('hidden');
    sapTasksWarningsList.innerHTML = '';
  } else {
    sapTasksWarningsPanel.classList.remove('hidden');
    sapTasksWarningsList.innerHTML = data.warnings.map(warning => `<li>${sapTasksEscapeHtml(warning)}</li>`).join('');
  }

  if (!data.rules.length) {
    sapTasksRulesTable.innerHTML = '<tr class="empty-row"><td colspan="6">No actionable SAP Task rules found</td></tr>';
  } else {
    sapTasksRulesTable.innerHTML = data.rules.map(rule => `
      <tr>
        <td><span class="rule-name">${sapTasksEscapeHtml(rule.name)}</span><span class="rule-id">${sapTasksEscapeHtml(rule.ruleId)}</span></td>
        <td><span class="badge">${sapTasksEscapeHtml(rule.type)}</span></td>
        <td><div class="list-text">${sapTasksEscapeHtml(rule.inputs.join(', '))}</div></td>
        <td><div class="list-text">${sapTasksEscapeHtml(rule.outputs.join(', '))}</div></td>
        <td>${rule.decisionRows}</td>
        <td>${sapTasksEscapeHtml(rule.sourceLabel || rule.sourceRows.join(', '))}</td>
      </tr>
    `).join('');
  }

  if (data.firstRulePreview) {
    sapTasksJsonPanel.classList.remove('hidden');
    sapTasksJsonPreview.textContent = JSON.stringify(data.firstRulePreview, null, 2);
  } else {
    sapTasksJsonPanel.classList.add('hidden');
    sapTasksJsonPreview.textContent = '';
  }
}

async function previewSapTasksRules() {
  const data = sapTasksFormDataWithFile();
  if (!data) return;
  sapTasksPreviewButton.disabled = true;
  setSapTasksStatus('Parsing SAP Tasks workbook and generating preview…');
  try {
    const response = await fetch('/api/sap-tasks/preview', { method: 'POST', body: data });
    const payload = await response.json();
    if (!response.ok) throw new Error(payload.error || 'SAP Task preview failed');
    renderSapTasksSummary(payload);
    setSapTasksStatus(`SAP Task preview complete: ${payload.ruleCount} rules generated.`, payload.warningCount ? '' : 'success');
  } catch (error) {
    setSapTasksStatus(error.message, 'error');
  } finally {
    sapTasksPreviewButton.disabled = false;
  }
}

async function downloadSapTasksTrf() {
  const data = sapTasksFormDataWithFile();
  if (!data) return;
  sapTasksDownloadButton.disabled = true;
  setSapTasksStatus('Generating SAP Task TRF export…');
  try {
    const response = await fetch('/api/sap-tasks/generate', { method: 'POST', body: data });
    if (!response.ok) {
      const payload = await response.json().catch(() => ({}));
      throw new Error(payload.error || 'SAP Task TRF generation failed');
    }
    const blob = await response.blob();
    const disposition = response.headers.get('Content-Disposition') || '';
    const match = disposition.match(/filename="?([^";]+)"?/);
    const name = match ? match[1] : 'SAP-Tasks-Billables-rules-export.trf';
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = name;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    setSapTasksStatus('SAP Task TRF export downloaded.', 'success');
  } catch (error) {
    setSapTasksStatus(error.message, 'error');
  } finally {
    sapTasksDownloadButton.disabled = false;
  }
}

sapTasksFileInput.addEventListener('change', () => {
  updateSapTasksFileName(sapTasksFileInput.files[0]);
  setSapTasksStatus('File selected. Run Preview SAP Task Rules to inspect the conversion.');
});

['dragenter', 'dragover'].forEach(eventName => {
  sapTasksDropzone.addEventListener(eventName, event => {
    event.preventDefault();
    sapTasksDropzone.classList.add('dragging');
  });
});
['dragleave', 'drop'].forEach(eventName => {
  sapTasksDropzone.addEventListener(eventName, event => {
    event.preventDefault();
    sapTasksDropzone.classList.remove('dragging');
  });
});
sapTasksDropzone.addEventListener('drop', event => {
  const file = event.dataTransfer.files && event.dataTransfer.files[0];
  if (!file) return;
  if (!file.name.toLowerCase().endsWith('.xlsx')) {
    setSapTasksStatus('Only .xlsx files are supported.', 'error');
    return;
  }
  const transfer = new DataTransfer();
  transfer.items.add(file);
  sapTasksFileInput.files = transfer.files;
  updateSapTasksFileName(file);
  setSapTasksStatus('File selected. Run Preview SAP Task Rules to inspect the conversion.');
});

sapTasksPreviewButton.addEventListener('click', previewSapTasksRules);
sapTasksDownloadButton.addEventListener('click', downloadSapTasksTrf);
sapTasksSampleButton.addEventListener('click', () => {
  window.location.href = '/sample-sap-tasks-input';
});
