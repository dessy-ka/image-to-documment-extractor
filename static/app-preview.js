// -----------------------------------------------------------------------
// Stage 2: Preview & Interactive Editing
// -----------------------------------------------------------------------
function enterStage2() {
  const s1 = document.getElementById('stage-1');
  const s2 = document.getElementById('stage-2');
  s1.classList.add('hidden');
  s2.classList.remove('hidden');
  document.getElementById('stage-badge').textContent = 'Step 2 of 2 \u00b7 Review & Export';

  const isExcel = currentPayload.output_format === 'excel';
  document.getElementById('filename-input').value = currentPayload.filename || 'extracted_document';
  document.getElementById('ext-badge').textContent = isExcel ? '.xlsx' : '.docx';
  document.getElementById('export-btn-label').textContent = isExcel
    ? 'Download Excel (.xlsx)'
    : 'Download Word (.docx)';
  document.getElementById('pages-processed-badge').textContent =
    `${currentPayload.pages_processed} page(s) extracted`;

  renderFailedBanner();
  renderReferenceImage();
  renderEditor();
  animateStageEnter(s2);
}

function renderFailedBanner() {
  const banner = document.getElementById('failed-banner');
  const list = document.getElementById('failed-list');
  const failed = currentPayload?.failed_pages || [];

  if (!failed.length) {
    banner.classList.add('hidden');
    list.innerHTML = '';
    return;
  }

  banner.classList.remove('hidden');
  list.innerHTML = failed
    .map(
      (err) => `
      <li class="flex flex-wrap items-center justify-between gap-2 bg-ui-surface border border-warn-border rounded-lg px-3 py-2 text-xs">
        <div>
          <span class="font-semibold text-warn-text">Page ${err.page_index + 1} (${escapeHtml(err.filename)}):</span>
          <span class="text-ink-primary">${escapeHtml(err.reason)}</span>
        </div>
        <button
          type="button"
          data-replace-page="${err.page_index}"
          onclick="chooseReplacement(${err.page_index})"
          class="px-2.5 py-1 rounded bg-warn hover:bg-warn-text text-ui-surface font-medium transition-colors focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-cobalt"
        >Replace &amp; Re-Extract</button>
      </li>`
    )
    .join('');
}

function dismissFailedBanner() {
  document.getElementById('failed-banner').classList.add('hidden');
}

function chooseReplacement(pageIndex) {
  if (activeReplacement) return;
  replacePageIndex = pageIndex;
  document.getElementById('replace-input').click();
}

document.getElementById('replace-input').addEventListener('change', (e) => {
  const file = e.target.files?.[0];
  e.target.value = '';
  if (file) replaceFailedPage(replacePageIndex, file);
});

// Edits made while the server builds the new document would be overwritten,
// so the editor is locked until it answers. Start Over stays available.
function setReplacing(job, pageIndex = null) {
  activeReplacement = job;
  ['failed-banner', 'editor-pane', 'filename-input', 'export-btn'].forEach((id) => {
    const el = document.getElementById(id);
    el.inert = Boolean(job);
    el.classList.toggle('opacity-60', Boolean(job));
  });
  const button = document.querySelector(`[data-replace-page="${pageIndex}"]`);
  if (button) button.textContent = 'Re-extracting...';
}

async function replaceFailedPage(pageIndex, file) {
  if (activeReplacement || !currentPayload) return;
  const job = {};
  setReplacing(job, pageIndex);
  try {
    const item = await compressImage(file);
    const formData = new FormData();
    formData.append('file', item.blob, item.name);
    formData.append('page_index', pageIndex);
    formData.append(
      'document',
      new Blob([JSON.stringify(currentPayload)], { type: 'application/json' }),
      'document.json'
    );

    const res = await request(
      '/replace-page',
      { method: 'POST', body: formData },
      `Page ${pageIndex + 1} could not be re-extracted.`
    );
    const data = await res.json();
    if (activeReplacement !== job) return; // the user started over

    if (queue[pageIndex]?.previewUrl) URL.revokeObjectURL(queue[pageIndex].previewUrl);
    queue[pageIndex] = item;

    currentPayload = data;
    refPageIdx = pageIndex;
    const landed = (data.sheets || []).findIndex(
      (s) => s.kind !== 'notes' && s.row_pages.includes(pageIndex + 1)
    );
    if (landed !== -1) activeSheetIdx = landed;

    document.getElementById('pages-processed-badge').textContent =
      `${currentPayload.pages_processed} page(s) extracted`;
    renderFailedBanner();
    renderReferenceImage();
    renderEditor();
    showToast(`Page ${pageIndex + 1} added in its place.`, 'success', 'Page Replaced');
  } catch (err) {
    if (activeReplacement === job) showError(err.message);
  } finally {
    if (activeReplacement === job) {
      setReplacing(null);
      renderFailedBanner();
    }
  }
}

function renderReferenceImage() {
  if (!queue.length) return;
  refPageIdx = Math.max(0, Math.min(refPageIdx, queue.length - 1));
  const item = queue[refPageIdx];
  document.getElementById('ref-image').src = item.previewUrl;
  document.getElementById('ref-filename').textContent = item.name;
  document.getElementById('ref-page-label').textContent = `${refPageIdx + 1} / ${queue.length}`;
}

function prevRefPage() {
  if (refPageIdx > 0) {
    refPageIdx--;
    renderReferenceImage();
  }
}

function nextRefPage() {
  if (refPageIdx < queue.length - 1) {
    refPageIdx++;
    renderReferenceImage();
  }
}

function setMobileTab(tab) {
  mobileTab = tab;
  const viewer = document.getElementById('viewer-pane');
  const editor = document.getElementById('editor-pane');
  const tabEd = document.getElementById('mob-tab-editor');
  const tabIm = document.getElementById('mob-tab-image');

  if (tab === 'image') {
    viewer.classList.remove('hidden');
    editor.classList.add('hidden', 'lg:block');
    tabIm.className = 'flex-1 py-2 text-xs font-semibold rounded-md bg-ui-surface text-ink-primary border border-line-subtle';
    tabEd.className = 'flex-1 py-2 text-xs font-semibold rounded-md text-ink-secondary';
  } else {
    viewer.classList.add('hidden', 'lg:block');
    editor.classList.remove('hidden');
    tabEd.className = 'flex-1 py-2 text-xs font-semibold rounded-md bg-ui-surface text-ink-primary border border-line-subtle';
    tabIm.className = 'flex-1 py-2 text-xs font-semibold rounded-md text-ink-secondary';
  }
}

function updateFilename(val) {
  if (currentPayload) currentPayload.filename = val;
}

function renderEditor() {
  const excelEl = document.getElementById('excel-editor');
  const wordEl = document.getElementById('word-editor');

  if (currentPayload.output_format === 'excel') {
    wordEl.classList.add('hidden');
    excelEl.classList.remove('hidden');
    renderExcelEditor();
  } else {
    excelEl.classList.add('hidden');
    wordEl.classList.remove('hidden');
    renderWordEditor(true);
  }
}
