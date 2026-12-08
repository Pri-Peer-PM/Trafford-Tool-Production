const colorFileInput = document.getElementById('colorFileInput');
const colorDropzone = document.getElementById('colorDropzone');
const colorFileName = document.getElementById('colorFileName');
const colorPreviewButton = document.getElementById('colorPreviewButton');
const colorDownloadButton = document.getElementById('colorDownloadButton');
const colorSampleButton = document.getElementById('colorSampleButton');
const colorStatusMessage = document.getElementById('colorStatusMessage');
const colorWarningsPanel = document.getElementById('colorWarningsPanel');
const colorWarningsList = document.getElementById('colorWarningsList');
const colorRulesTable = document.getElementById('colorRulesTable');
const colorResultsSubtitle = document.getElementById('colorResultsSubtitle');
const colorJsonPanel = document.getElementById('colorJsonPanel');
const colorJsonPreview = document.getElementById('colorJsonPreview');

function setColorStatus(text, type = '') {
  colorStatusMessage.textContent = text;
  colorStatusMessage.className = 'status ' + type;
}

function colorEscapeHtml(value) {
  return String(value)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#039;');
}

function selectedColorFile() {
  const file = colorFileInput.files && colorFileInput.files[0];
  if (!file) {
    setColorStatus('Please choose an Excel .xlsx color file first.', 'error');
    return null;
  }
  return file;
}

function colorFormDataWithFile() {
  const file = selectedColorFile();
  if (!file) return null;
  const data = new FormData();
  data.append('file', file);
  const config = new FormData(document.getElementById('configForm'));
  for (const [key, value] of config.entries()) data.append(key, value);
  return data;
}

const initialColorPreview = { subtitle: colorResultsSubtitle.textContent, table: colorRulesTable.innerHTML };

function resetColorPreview() {
  ['Rows', 'Actionable', 'Rules', 'Warnings'].forEach(name => {
    document.getElementById('colorStat' + name).textContent = '0';
  });
  colorResultsSubtitle.textContent = initialColorPreview.subtitle;
  colorRulesTable.innerHTML = initialColorPreview.table;
  colorWarningsPanel.classList.add('hidden');
  colorWarningsList.innerHTML = '';
  colorJsonPanel.classList.add('hidden');
  colorJsonPreview.textContent = '';
}

function updateColorFileName(file) {
  colorFileName.textContent = file ? file.name : 'No file selected';
  resetColorPreview();
}

function renderColorSummary(data) {
  document.getElementById('colorStatRows').textContent = data.inputRows;
  document.getElementById('colorStatActionable').textContent = data.actionableClauses;
  document.getElementById('colorStatRules').textContent = data.ruleCount;
  document.getElementById('colorStatWarnings').textContent = data.warningCount;
  colorResultsSubtitle.textContent = `Showing ${data.ruleCount} generated color rules from ${data.filename}`;

  if (!data.warnings.length) {
    colorWarningsPanel.classList.add('hidden');
    colorWarningsList.innerHTML = '';
  } else {
    colorWarningsPanel.classList.remove('hidden');
    colorWarningsList.innerHTML = data.warnings.map(warning => `<li>${colorEscapeHtml(warning)}</li>`).join('');
  }

  if (!data.rules.length) {
    colorRulesTable.innerHTML = '<tr class="empty-row"><td colspan="6">No actionable color rules found</td></tr>';
  } else {
    colorRulesTable.innerHTML = data.rules.map(rule => `
      <tr>
        <td><span class="rule-name">${colorEscapeHtml(rule.name)}</span><span class="rule-id">${colorEscapeHtml(rule.ruleId)}</span></td>
        <td><span class="badge">${colorEscapeHtml(rule.type)}</span></td>
        <td><div class="list-text">${colorEscapeHtml(rule.inputs.join(', '))}</div></td>
        <td><div class="list-text">${colorEscapeHtml(rule.outputs.join(', '))}</div></td>
        <td>${rule.decisionRows}</td>
        <td>${colorEscapeHtml(rule.sourceLabel || rule.sourceRows.join(', '))}</td>
      </tr>
    `).join('');
  }

  if (data.firstRulePreview) {
    colorJsonPanel.classList.remove('hidden');
    colorJsonPreview.textContent = JSON.stringify(data.firstRulePreview, null, 2);
  } else {
    colorJsonPanel.classList.add('hidden');
    colorJsonPreview.textContent = '';
  }
}

async function previewColorRules() {
  const data = colorFormDataWithFile();
  if (!data) return;
  colorPreviewButton.disabled = true;
  setColorStatus('Parsing color workbook and generating preview…');
  try {
    const response = await fetch('/api/color/preview', { method: 'POST', body: data });
    const payload = await response.json();
    if (!response.ok) throw new Error(payload.error || 'Color preview failed');
    renderColorSummary(payload);
    setColorStatus(`Color preview complete: ${payload.ruleCount} rules generated.`, payload.warningCount ? '' : 'success');
  } catch (error) {
    setColorStatus(error.message, 'error');
  } finally {
    colorPreviewButton.disabled = false;
  }
}

async function downloadColorTrf() {
  const data = colorFormDataWithFile();
  if (!data) return;
  colorDownloadButton.disabled = true;
  setColorStatus('Generating color TRF export…');
  try {
    const response = await fetch('/api/color/generate', { method: 'POST', body: data });
    if (!response.ok) {
      const payload = await response.json().catch(() => ({}));
      throw new Error(payload.error || 'Color TRF generation failed');
    }
    const blob = await response.blob();
    const disposition = response.headers.get('Content-Disposition') || '';
    const match = disposition.match(/filename="?([^";]+)"?/);
    const name = match ? match[1] : 'COLOR-rules-export.trf';
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = name;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    setColorStatus('Color TRF export downloaded.', 'success');
  } catch (error) {
    setColorStatus(error.message, 'error');
  } finally {
    colorDownloadButton.disabled = false;
  }
}

colorFileInput.addEventListener('change', () => {
  updateColorFileName(colorFileInput.files[0]);
  setColorStatus('File selected. Run Preview Color Rules to inspect the conversion.');
});

['dragenter', 'dragover'].forEach(eventName => {
  colorDropzone.addEventListener(eventName, event => {
    event.preventDefault();
    colorDropzone.classList.add('dragging');
  });
});
['dragleave', 'drop'].forEach(eventName => {
  colorDropzone.addEventListener(eventName, event => {
    event.preventDefault();
    colorDropzone.classList.remove('dragging');
  });
});
colorDropzone.addEventListener('drop', event => {
  const file = event.dataTransfer.files && event.dataTransfer.files[0];
  if (!file) return;
  if (!file.name.toLowerCase().endsWith('.xlsx')) {
    setColorStatus('Only .xlsx files are supported.', 'error');
    return;
  }
  const transfer = new DataTransfer();
  transfer.items.add(file);
  colorFileInput.files = transfer.files;
  updateColorFileName(file);
  setColorStatus('File selected. Run Preview Color Rules to inspect the conversion.');
});

colorPreviewButton.addEventListener('click', previewColorRules);
colorDownloadButton.addEventListener('click', downloadColorTrf);
colorSampleButton.addEventListener('click', () => {
  window.location.href = '/sample-color-input';
});
