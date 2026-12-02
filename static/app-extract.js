// -----------------------------------------------------------------------
// Extraction API Call
// -----------------------------------------------------------------------
function updateExtractButton() {
  const btn = document.getElementById('extract-btn');
  const label = document.getElementById('extract-btn-label');
  btn.disabled = !queue.length || isExtracting || addingCount > 0 || removingIds.size > 0;
  if (isExtracting) label.textContent = 'Extracting...';
  else if (addingCount > 0) label.textContent = 'Preparing images...';
  else label.textContent = `Extract & Preview (${queue.length})`;
}

// Nothing that feeds a running extraction can be changed.
function setExtracting(active) {
  isExtracting = active;
  ['dropzone', 'mode-group', 'queue-panel'].forEach((id) => {
    const el = document.getElementById(id);
    el.inert = active;
    el.classList.toggle('opacity-60', active);
  });
  document.getElementById('extract-spinner')?.classList.toggle('hidden', !active);
  document.getElementById('extract-icon')?.classList.toggle('hidden', active);
  updateExtractButton();
}

function describeError(detail, fallback) {
  if (typeof detail === 'string' && detail) return detail;
  if (Array.isArray(detail) && detail.length) {
    // FastAPI validation errors: [{ loc: [...], msg: '...' }]
    const problems = detail.slice(0, 3).map((d) => {
      const where = (d.loc || []).filter((part) => part !== 'body').join(' > ');
      return where ? `${d.msg} (at ${where})` : d.msg;
    });
    const more = detail.length > 3 ? ` (and ${detail.length - 3} more)` : '';
    return `${fallback} ${problems.join('; ')}${more}`;
  }
  if (detail?.failed_pages?.length) {
    const reasons = detail.failed_pages
      .map((p) => `Page ${p.page_index + 1} (${p.filename}): ${p.reason}`)
      .join(' | ');
    return `${detail.message || fallback} — ${reasons}`;
  }
  return detail?.message || fallback;
}

// Fetch that fails with a message fit to show the user.
async function request(url, options, fallback) {
  let res;
  try {
    res = await fetch(url, options);
  } catch {
    throw new Error(`${fallback} The server could not be reached.`);
  }
  if (!res.ok) {
    const data = await res.json().catch(() => null);
    throw new Error(describeError(data?.detail, `${fallback} (server error ${res.status})`));
  }
  return res;
}

async function runExtraction() {
  if (!queue.length || isExtracting || addingCount > 0 || removingIds.size > 0) return;
  setExtracting(true);

  try {
    const formData = new FormData();
    queue.forEach((item) => formData.append('files', item.blob, item.name));
    formData.append('mode', selectedMode);

    const res = await request('/extract', { method: 'POST', body: formData }, 'Extraction failed.');
    const data = await res.json();

    currentPayload = data;
    activeSheetIdx = 0;
    refPageIdx = 0;
    enterStage2();
    showToast(
      `Extracted ${data.pages_processed} page(s) into ${data.output_format === 'excel' ? 'Excel' : 'Word'} preview.`,
      'success',
      'Extraction Complete'
    );
  } catch (err) {
    showError(err.message || 'An unexpected error occurred.');
  } finally {
    setExtracting(false);
  }
}
