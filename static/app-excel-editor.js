// -----------------------------------------------------------------------
// Excel Editor
// -----------------------------------------------------------------------
function renderExcelEditor() {
  const container = document.getElementById('excel-editor');
  const sheets = currentPayload.sheets || [];
  if (!sheets.length) {
    container.innerHTML = '<p class="text-sm text-ink-secondary">No sheets available.</p>';
    return;
  }
  activeSheetIdx = Math.max(0, Math.min(activeSheetIdx, sheets.length - 1));
  const sheet = sheets[activeSheetIdx];

  const tabsHtml =
    sheets.length > 1
      ? `<div class="flex flex-wrap gap-1.5 border-b border-line-subtle pb-3">
          ${sheets
            .map(
              (s, i) => `
              <button
                onclick="switchSheet(${i})"
                class="px-3 py-1.5 rounded-md text-xs font-semibold transition-colors ${
                  i === activeSheetIdx
                    ? 'bg-cobalt text-ui-surface'
                    : 'bg-ui-recessed text-ink-primary hover:bg-ui-focus'
                }"
              >${escapeHtml(s.sheet_name)}</button>`
            )
            .join('')}
        </div>`
      : '';

  const headerCells = sheet.headers
    .map(
      (h, cIdx) => `
      <th
        contenteditable="true"
        oninput="updateExcelHeader(${cIdx}, this.innerText)"
        class="px-3 py-2 text-left text-xs font-semibold text-ui-surface bg-cobalt-dark border border-cobalt-hover min-w-[110px]"
      >${escapeHtml(h)}</th>`
    )
    .join('');

  const bodyRows = sheet.rows
    .map(
      (row, rIdx) => `
      <tr class="${rIdx % 2 === 1 ? 'bg-ui-recessed/50' : 'bg-ui-surface'} hover:bg-ui-focus transition-colors">
        ${sheet.headers
          .map(
            (_, cIdx) => `
            <td
              contenteditable="true"
              oninput="updateExcelCell(${rIdx}, ${cIdx}, this.innerText)"
              class="px-3 py-2 text-xs sm:text-sm text-ink-primary border border-line-subtle"
            >${escapeHtml(row[cIdx] ?? '')}</td>`
          )
          .join('')}
        <td class="px-2 py-2 border border-line-subtle text-center w-10">
          <button
            onclick="deleteExcelRow(${rIdx})"
            title="Delete row"
            class="text-danger hover:text-ink-primary inline-flex items-center justify-center"
          ><i data-lucide="x" class="w-3.5 h-3.5"></i></button>
        </td>
      </tr>`
    )
    .join('');

  container.innerHTML = `
    ${tabsHtml}
    <div class="flex flex-wrap items-center justify-between gap-2">
      <span class="text-xs text-ink-secondary">Click any cell or header to edit.</span>
      <div class="flex items-center gap-2">
        <button onclick="addExcelColumn()" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md border border-line-strong bg-ui-surface hover:bg-ui-recessed text-xs font-medium text-ink-primary transition-colors">
          <i data-lucide="plus" class="w-3.5 h-3.5"></i>
          <span>Add Column</span>
        </button>
        <button onclick="addExcelRow()" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md bg-cobalt hover:bg-cobalt-hover text-xs font-medium text-ui-surface transition-colors">
          <i data-lucide="plus" class="w-3.5 h-3.5"></i>
          <span>Add Row</span>
        </button>
      </div>
    </div>
    <div class="overflow-x-auto rounded-lg border border-line-subtle">
      <table class="w-full border-collapse">
        <thead>
          <tr>
            ${headerCells}
            <th class="px-2 py-2 bg-cobalt-dark border border-cobalt-hover text-ui-surface text-xs w-10"></th>
          </tr>
        </thead>
        <tbody>${bodyRows}</tbody>
      </table>
    </div>
  `;
  renderIcons();
}

function switchSheet(idx) {
  activeSheetIdx = idx;
  renderExcelEditor();
}
function updateExcelHeader(cIdx, val) {
  currentPayload.sheets[activeSheetIdx].headers[cIdx] = val;
}
function updateExcelCell(rIdx, cIdx, val) {
  currentPayload.sheets[activeSheetIdx].rows[rIdx][cIdx] = val;
}
// row_pages records which page each row came from, so a replaced page can be
// inserted in the right place.
function addExcelRow() {
  const sheet = currentPayload.sheets[activeSheetIdx];
  const pages = sheet.row_pages || (sheet.row_pages = []);
  pages.push(pages[pages.length - 1] ?? sheet.source_page ?? 0);
  sheet.rows.push(new Array(sheet.headers.length).fill(''));
  renderExcelEditor();
}
function deleteExcelRow(rIdx) {
  const sheet = currentPayload.sheets[activeSheetIdx];
  sheet.rows.splice(rIdx, 1);
  sheet.row_pages?.splice(rIdx, 1);
  renderExcelEditor();
}
function addExcelColumn() {
  const sheet = currentPayload.sheets[activeSheetIdx];
  sheet.headers.push(`Column_${sheet.headers.length + 1}`);
  sheet.rows.forEach((r) => r.push(''));
  renderExcelEditor();
}
