const form = document.getElementById('uploadForm');
const sourceInput = document.getElementById('sourceExcel');
const targetInput = document.getElementById('targetExcel');
const messageEl = document.getElementById('message');
const submitBtn = form.querySelector('button[type="submit"]');
const previewBtn = document.getElementById('previewBtn');
const sourcePreviewEl = document.getElementById('sourcePreview');
const targetPreviewEl = document.getElementById('targetPreview');

function setMessage(type, text) {
  if (!messageEl) return;
  messageEl.textContent = text;
  messageEl.className = 'message';
  if (text) {
    messageEl.classList.add('show');
    if (type === 'error') messageEl.classList.add('error');
    if (type === 'success') messageEl.classList.add('success');
  }
}

function setLoading(isLoading) {
  if (!submitBtn) return;
  if (isLoading) {
    submitBtn.classList.add('loading');
    submitBtn.disabled = true;
  } else {
    submitBtn.classList.remove('loading');
    submitBtn.disabled = false;
  }
}

function bindFileLabel(input) {
  const wrapper = input.closest('.file-input');
  if (!wrapper) return;
  const labelSpan = wrapper.querySelector('.file-label');
  if (!labelSpan) return;

  input.addEventListener('change', () => {
    const file = input.files?.[0];
    labelSpan.textContent = file ? file.name : labelSpan.dataset.placeholder;
  });
}

bindFileLabel(sourceInput);
bindFileLabel(targetInput);

function renderPreview(container, data) {
  if (!container || !data) return;
  const { headers = [], rows = [] } = data;

  const table = document.createElement('table');
  table.className = 'preview-table';

  const thead = document.createElement('thead');
  const headRow = document.createElement('tr');
  headers.forEach((h) => {
    const th = document.createElement('th');
    th.textContent = h ?? '';
    headRow.appendChild(th);
  });
  thead.appendChild(headRow);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  rows.forEach((row) => {
    const tr = document.createElement('tr');
    let nonEmptyCount = 0;
    let nonEmptyIndex = -1;

    headers.forEach((_, idx) => {
      const value = row[idx];
      if (value != null && value !== '') {
        nonEmptyCount += 1;
        nonEmptyIndex = idx;
      }
    });

    let isSectionRow = false;
    if (nonEmptyCount === 1 && nonEmptyIndex !== -1) {
      const headerLabel = headers[nonEmptyIndex] || '';
      const cellText = String(row[nonEmptyIndex] || '');
      const h = (headerLabel || '').toLowerCase();
      const v = cellText.toLowerCase();
      const headerLooksLikeNameCol =
        h.includes('fruits') ||
        h.includes('legumes') ||
        h.includes('légumes') ||
        h.includes('libell') ||
        h.includes('designation') ||
        h.includes('article') ||
        h.includes('produit');
      const valueLooksLikeFamily =
        v === 'fruits' || v === 'legumes' || v === 'légumes';

      if (headerLooksLikeNameCol && valueLooksLikeFamily) {
        isSectionRow = true;
        tr.classList.add('preview-section-row');
      }
    }

    headers.forEach((_, idx) => {
      const td = document.createElement('td');
      const value = row[idx];
      td.textContent = value == null ? '' : String(value);
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  table.appendChild(tbody);

  const wrapper = document.createElement('div');
  wrapper.className = 'preview-table-wrapper';
  wrapper.appendChild(table);

  container.innerHTML = '';
  container.appendChild(wrapper);
}

if (previewBtn) {
  previewBtn.addEventListener('click', async () => {
    setMessage('', '');

    if (!sourceInput.files.length || !targetInput.files.length) {
      setMessage('error', 'Please select both source and target Excel files.');
      return;
    }

    const formData = new FormData();
    formData.append('sourceExcel', sourceInput.files[0]);
    formData.append('targetExcel', targetInput.files[0]);

    previewBtn.disabled = true;
    previewBtn.textContent = 'Loading preview...';

    try {
      const res = await fetch('/preview', {
        method: 'POST',
        body: formData
      });

      if (!res.ok) {
        let errorText = 'Failed to generate preview.';
        try {
          const data = await res.json();
          if (data?.error) errorText = data.error;
        } catch (_) {
          // ignore
        }
        throw new Error(errorText);
      }

      const json = await res.json();
      renderPreview(sourcePreviewEl, json.source);
      renderPreview(targetPreviewEl, json.target);

      // auto-expand both cards
      document
        .querySelectorAll('.preview-card')
        .forEach((card) => card.classList.add('expanded'));

      document
        .querySelectorAll('.toggle-preview')
        .forEach((btn) => (btn.textContent = 'Collapse'));

      setMessage(
        'success',
        'Preview loaded. Check the data, then click "Process & Download".'
      );
    } catch (err) {
      console.error(err);
      setMessage('error', err.message || 'Unexpected error while loading preview.');
    } finally {
      previewBtn.disabled = false;
      previewBtn.textContent = 'Preview Excel files';
    }
  });
}

document.querySelectorAll('.toggle-preview').forEach((btn) => {
  btn.addEventListener('click', () => {
    const target = btn.getAttribute('data-target');
    const card = document.querySelector(
      `.preview-card[data-kind="${target}"]`
    );
    if (!card) return;
    const expanded = card.classList.toggle('expanded');
    btn.textContent = expanded ? 'Collapse' : 'Expand';
  });
});

form.addEventListener('submit', async (e) => {
  e.preventDefault();
  setMessage('', '');

  if (!sourceInput.files.length || !targetInput.files.length) {
    setMessage('error', 'Please select both source and target Excel files.');
    return;
  }

  const formData = new FormData();
  formData.append('sourceExcel', sourceInput.files[0]);
  formData.append('targetExcel', targetInput.files[0]);

  setLoading(true);
  try {
    const response = await fetch('/upload', {
      method: 'POST',
      body: formData
    });

    if (!response.ok) {
      let errorText = 'Upload or processing failed.';
      try {
        const data = await response.json();
        if (data?.error) errorText = data.error;
      } catch (_) {
        // ignore JSON parse errors
      }
      throw new Error(errorText);
    }

    const blob = await response.blob();
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'processed-target.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    window.URL.revokeObjectURL(url);

    setMessage('success', 'Processing complete. The file has been downloaded.');
  } catch (err) {
    console.error(err);
    setMessage('error', err.message || 'Unexpected error occurred.');
  } finally {
    setLoading(false);
  }
});


