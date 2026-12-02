// -----------------------------------------------------------------------
// Stage 3: Export & Reset
// -----------------------------------------------------------------------
async function exportDocument() {
  if (!currentPayload) return;
  const btn = document.getElementById('export-btn');
  btn.disabled = true;

  try {
    const res = await request(
      '/export',
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(currentPayload),
      },
      'Export failed.'
    );

    const blob = await res.blob();
    const ext = currentPayload.output_format === 'excel' ? 'xlsx' : 'docx';
    const safeName = (currentPayload.filename || 'extracted_document').trim() || 'extracted_document';
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${safeName}.${ext}`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    showToast(`Downloaded ${safeName}.${ext}`, 'success', 'Export Ready');
  } catch (err) {
    showError(err.message);
  } finally {
    btn.disabled = false;
  }
}

function startOver() {
  setReplacing(null);
  clearQueue();
  currentPayload = null;
  activeSheetIdx = 0;
  refPageIdx = 0;
  document.getElementById('stage-2').classList.add('hidden');
  const s1 = document.getElementById('stage-1');
  s1.classList.remove('hidden');
  document.getElementById('stage-badge').textContent = 'Step 1 of 2 \u00b7 Queue';
  animateStageEnter(s1);
}
