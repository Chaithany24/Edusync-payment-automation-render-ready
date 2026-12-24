const $ = (selector) => document.querySelector(selector);
const money = (value) => new Intl.NumberFormat(undefined, {style: 'currency', currency: 'INR', maximumFractionDigits: 2}).format(Number(value || 0));
let currentBatch = null;
let config = null;

async function api(url, options = {}) {
  const response = await fetch(url, options);
  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    const detail = data.detail;
    if (detail && typeof detail === 'object' && detail.expected && detail.received) {
      const expected = detail.expected.map((value) => value ?? '(blank)').join(' | ');
      const received = detail.received.map((value) => value ?? '(blank)').join(' | ');
      throw new Error(`${detail.message}\nExpected: ${expected}\nFound: ${received}`);
    }
    throw new Error(typeof detail === 'string' ? detail : detail?.message || JSON.stringify(detail) || `Request failed (${response.status})`);
  }
  return data;
}

function displayBreakdown(target, values, formatter = (v) => money(v)) {
  const element = $(target);
  const entries = Object.entries(values || {}).sort((a, b) => b[1] - a[1]);
  element.innerHTML = entries.length ? entries.map(([label, amount]) => `<div class="breakdown-item"><span>${escapeHtml(label)}</span><b>${formatter(amount)}</b></div>`).join('') : '<div class="breakdown-item"><span>No uploaded records</span><b>—</b></div>';
}

function updateDashboard(batch) {
  const records = batch.records;
  const amountByMode = {};
  const amountByDate = {};
  const amountByAdmission = {};
  let totalAmount = 0;
  for (const row of records) {
    const amount = Number(String(row.Amount ?? 0).replaceAll(',', '')) || 0;
    totalAmount += amount;
    const mode = String(row.ModeOfPayment || 'Unspecified');
    const receiptDate = dateValue(row.ReceiptDate) || 'Unspecified';
    const admissionNo = String(row.AdmissionNo || 'Unspecified');
    amountByMode[mode] = (amountByMode[mode] || 0) + amount;
    amountByDate[receiptDate] = (amountByDate[receiptDate] || 0) + amount;
    amountByAdmission[admissionNo] = (amountByAdmission[admissionNo] || 0) + amount;
  }
  $('#total-records').textContent = records.length.toLocaleString();
  $('#total-amount').textContent = money(totalAmount);
  $('#pending-count').textContent = batch.status === 'pending' ? '1' : '0';
  $('#approved-count').textContent = batch.status === 'approved' ? '1' : '0';
  displayBreakdown('#mode-breakdown', amountByMode);
  displayBreakdown('#date-breakdown', amountByDate);
  displayBreakdown('#admission-breakdown', amountByAdmission);
}

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, (char) => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[char]));
}

function dateValue(value) {
  if (!value) return '';
  const match = String(value).match(/^(\d{4}-\d{2}-\d{2})/);
  return match ? match[1] : '';
}

function cellInput(row, field) {
  const value = row[field] ?? '';
  if (field === 'ModeOfPayment') {
    const modeOptions = [...new Set([...config.modes, ...currentBatch.records.map((record) => record.ModeOfPayment).filter(Boolean)])];
    return `<select data-id="${row._id}" data-field="${field}" aria-label="Mode of payment for row ${row._row}"><option value="">Select mode</option>${modeOptions.map(mode => `<option ${value === mode ? 'selected' : ''} value="${escapeHtml(mode)}">${escapeHtml(mode)}</option>`).join('')}</select>`;
  }
  if (field === 'ReceiptDate') {
    return `<input type="date" value="${escapeHtml(dateValue(value))}" data-id="${row._id}" data-field="${field}" aria-label="Receipt date for row ${row._row}">`;
  }
  return `<input type="text" value="${escapeHtml(value)}" data-id="${row._id}" data-field="${field}" aria-label="Admission number for row ${row._row}" maxlength="80">`;
}

function renderBatch(batch) {
  currentBatch = batch;
  updateDashboard(batch);
  $('#review-section').classList.remove('hidden');
  $('#batch-title').textContent = batch.original_name;
  const sheetCount = new Set(batch.records.map((row) => row._sheet || 'Sheet1')).size;
  $('#batch-meta').textContent = `${batch.records.length} records · ${sheetCount} payment sheet(s) · ${batch.status} · uploaded ${new Date(batch.created_at).toLocaleString()}`;
  $('#record-count').textContent = `${batch.records.length} payment records`;
  const editable = new Set(['AdmissionNo', 'ReceiptDate', 'ModeOfPayment']);
  $('#table-head').innerHTML = `<tr><th>Worksheet</th><th>Excel row</th>${config.columns.map(column => `<th>${escapeHtml(column)}</th>`).join('')}<th>Validation</th></tr>`;
  $('#table-body').innerHTML = batch.records.map(row => {
    const issue = row._issues?.length ? `<span class="issue">${row._issues.map(escapeHtml).join(' · ')}</span>` : '<span class="readonly">Valid</span>';
    const cells = config.columns.map(column => {
      let value = row[column];
      if (editable.has(column) && batch.status === 'pending') {
        value = cellInput(row, column);
        if (column === 'ReceiptDate' && row._date_filled) value += '<span class="filled-tag">filled</span>';
        if (column === 'AdmissionNo' && row._admission_filled) value += '<span class="filled-tag">filled down</span>';
        if (column === 'ModeOfPayment' && row._mode_filled) value += '<span class="filled-tag">filled down</span>';
        return `<td>${value}</td>`;
      }
      const fillTag = (column === 'Remarks' && row._remarks_filled) || (column === 'AdmissionNo' && row._admission_filled) || (column === 'ModeOfPayment' && row._mode_filled) ? '<span class="filled-tag">filled down</span>' : '';
      return `<td class="readonly">${escapeHtml(value ?? '—')} ${fillTag}</td>`;
    }).join('');
    return `<tr class="${row._issues?.length ? 'row-error' : ''}"><td>${escapeHtml(row._sheet || 'Sheet1')}</td><td>${row._row}</td>${cells}<td>${issue}</td></tr>`;
  }).join('');
  const pending = batch.status === 'pending';
  $('#fill-admission-button').disabled = !pending;
  $('#approve-button').disabled = !pending;
  $('#approve-button').textContent = pending ? 'Approve records →' : 'Approved';
  $('#review-alert').classList.add('hidden');
}

$('#workbook').addEventListener('change', (event) => {
  $('#file-label').textContent = event.target.files[0]?.name || 'Choose an Excel file';
});

$('#upload-form').addEventListener('submit', async (event) => {
  event.preventDefault();
  const file = $('#workbook').files[0];
  if (!file) return;
  const button = event.currentTarget.querySelector('button');
  const message = $('#upload-message');
  button.disabled = true;
  message.className = 'message';
  message.textContent = 'Processing workbook…';
  try {
    const form = new FormData();
    form.append('file', file, file.name);
    const batch = await api('/api/batches/upload', {method: 'POST', body: form});
    renderBatch(batch);
    message.className = 'message success';
    message.textContent = `Processed ${batch.records.length} records. Review highlighted items before approval.`;
    $('#review-section').scrollIntoView({behavior: 'smooth', block: 'start'});
  } catch (error) {
    message.className = 'message error';
    message.textContent = error.message;
  } finally {
    button.disabled = false;
  }
});

$('#table-body').addEventListener('change', async (event) => {
  const input = event.target.closest('[data-id][data-field]');
  if (!input || !currentBatch) return;
  input.disabled = true;
  try {
    currentBatch = await api(`/api/batches/${currentBatch.id}/records`, {
      method: 'PATCH', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({changes: [{id: input.dataset.id, field: input.dataset.field, value: input.value}]})
    });
    renderBatch(currentBatch);
  } catch (error) {
    input.disabled = false;
    const alert = $('#review-alert');
    alert.textContent = error.message;
    alert.classList.remove('hidden');
  }
});

$('#fill-admission-button').addEventListener('click', async () => {
  if (!currentBatch) return;
  let previousAdmissionNo = null;
  let previousSheet = null;
  const changes = [];
  for (const row of currentBatch.records) {
    const sheet = row._sheet || 'Sheet1';
    if (sheet !== previousSheet) {
      previousAdmissionNo = null;
      previousSheet = sheet;
    }
    const admissionNo = String(row.AdmissionNo || '').trim();
    if (admissionNo) {
      previousAdmissionNo = admissionNo;
    } else if (previousAdmissionNo) {
      changes.push({id: row._id, field: 'AdmissionNo', value: previousAdmissionNo});
    }
  }
  if (!changes.length) {
    const alert = $('#review-alert');
    alert.textContent = 'No blank AdmissionNo cells with a preceding value were found.';
    alert.classList.remove('hidden');
    return;
  }
  if (!confirm(`Fill ${changes.length} blank AdmissionNo cell(s) with the most recent number above? This can assign the wrong student if the blank rows belong to someone else. Review every filled value before approval.`)) return;
  const button = $('#fill-admission-button');
  button.disabled = true;
  try {
    currentBatch = await api(`/api/batches/${currentBatch.id}/records`, {
      method: 'PATCH', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({changes})
    });
    renderBatch(currentBatch);
    const alert = $('#review-alert');
    alert.textContent = `Filled ${changes.length} blank AdmissionNo cell(s) from the preceding value. Review every row before approval.`;
    alert.classList.remove('hidden');
  } catch (error) {
    const alert = $('#review-alert');
    alert.textContent = error.message;
    alert.classList.remove('hidden');
    button.disabled = false;
  }
});

$('#approve-button').addEventListener('click', async () => {
  if (!currentBatch || !confirm(`Approve ${currentBatch.records.length} records? This does not submit them to the company API.`)) return;
  const button = $('#approve-button');
  button.disabled = true;
  try {
    const result = await api(`/api/batches/${currentBatch.id}/approve`, {method: 'POST'});
    $('#review-alert').textContent = result.message;
    $('#review-alert').classList.remove('hidden');
    currentBatch.status = result.status;
    renderBatch(currentBatch);
  } catch (error) {
    $('#review-alert').textContent = error.message;
    $('#review-alert').classList.remove('hidden');
    button.disabled = false;
  }
});

$('#download-button').addEventListener('click', () => {
  if (currentBatch) window.location.href = `/api/batches/${currentBatch.id}/export`;
});

(async function init() {
  try {
    config = await api('/api/config');
    displayBreakdown('#mode-breakdown', {});
    displayBreakdown('#date-breakdown', {});
    displayBreakdown('#admission-breakdown', {});
  } catch (error) {
    $('#upload-message').className = 'message error';
    $('#upload-message').textContent = `Cannot load application: ${error.message}`;
  }
})();
