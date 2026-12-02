// -----------------------------------------------------------------------
// Word Editor
// -----------------------------------------------------------------------
function renderWordEditor(animateCards = false) {
  const container = document.getElementById('word-editor');
  const pages = currentPayload.pages || [];
  if (!pages.length) {
    container.innerHTML = '<p class="text-sm text-ink-secondary">No pages available.</p>';
    return;
  }

  container.innerHTML = pages
    .map((blocks, pIdx) => {
      const blocksHtml = blocks
        .map((b, bIdx) => renderWordBlock(pIdx, bIdx, b))
        .join('');
      return `
        <div class="word-page-card border border-line-subtle rounded-xl p-4 sm:p-5 bg-ui-focus space-y-3">
          <div class="flex items-center justify-between border-b border-line-subtle pb-2">
            <span class="text-xs font-semibold text-ink-secondary">Page ${currentPayload.page_numbers?.[pIdx] ?? pIdx + 1}</span>
            <button
              onclick="addWordParagraph(${pIdx})"
              class="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-ui-surface hover:bg-ui-recessed border border-line-subtle text-xs font-medium text-ink-primary transition-colors"
            ><i data-lucide="plus" class="w-3.5 h-3.5"></i><span>Add Paragraph</span></button>
          </div>
          <div class="space-y-3">${blocksHtml}</div>
        </div>
      `;
    })
    .join('');
  renderIcons();
  if (animateCards) {
    animateStaggerCards('.word-page-card');
  }
}

function renderWordBlock(pIdx, bIdx, block) {
  if (block.kind === 'single') {
    const alignClass =
      block.alignment === 'center'
        ? 'text-center'
        : block.alignment === 'right'
        ? 'text-right'
        : 'text-left';
    const boldClass = block.is_bold ? 'font-bold' : 'font-normal';
    return `
      <div class="border border-line-subtle rounded-lg p-2 bg-ui-surface">
        <div class="flex items-center justify-end gap-1 mb-1.5">
          ${['left', 'center', 'right']
            .map(
              (a) => `
              <button
                onclick="setWordAlign(${pIdx}, ${bIdx}, '${a}')"
                aria-label="Align ${a}"
                class="p-1 rounded border transition-colors ${
                  block.alignment === a
                    ? 'bg-cobalt text-ui-surface border-cobalt'
                    : 'bg-ui-focus text-ink-secondary border-line-subtle hover:bg-ui-recessed'
                }"
              ><i data-lucide="align-${a}" class="w-3.5 h-3.5"></i></button>`
            )
            .join('')}
          <button
            onclick="toggleWordBold(${pIdx}, ${bIdx})"
            aria-label="Toggle bold"
            class="p-1 rounded border transition-colors ${
              block.is_bold
                ? 'bg-ink-primary text-ui-surface border-ink-primary'
                : 'bg-ui-focus text-ink-secondary border-line-subtle hover:bg-ui-recessed'
            }"
          ><i data-lucide="bold" class="w-3.5 h-3.5"></i></button>
          <button
            onclick="deleteWordBlock(${pIdx}, ${bIdx})"
            aria-label="Delete block"
            class="p-1 rounded border border-danger-border bg-danger-bg text-danger hover:bg-danger hover:text-ui-surface transition-colors"
          ><i data-lucide="x" class="w-3.5 h-3.5"></i></button>
        </div>
        <div
          contenteditable="true"
          oninput="updateWordText(${pIdx}, ${bIdx}, this.innerText)"
          class="p-2 rounded border border-line-subtle bg-ui-focus text-sm text-ink-primary whitespace-pre-wrap ${alignClass} ${boldClass}"
        >${escapeHtml(block.text)}</div>
      </div>
    `;
  }

  if (block.kind === 'split_row') {
    return `
      <div class="border border-line-subtle rounded-lg p-2.5 bg-ui-recessed space-y-1.5">
        <div class="flex items-center justify-between">
          <span class="text-[11px] font-semibold text-ink-secondary">Split Row</span>
          <button onclick="deleteWordBlock(${pIdx}, ${bIdx})" class="text-danger hover:text-ink-primary inline-flex items-center"><i data-lucide="x" class="w-3.5 h-3.5"></i></button>
        </div>
        <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
          <input
            type="text"
            value="${escapeAttr(block.left_text)}"
            oninput="updateSplitRow(${pIdx}, ${bIdx}, 'left_text', this.value)"
            class="px-2.5 py-1.5 text-sm border border-line-subtle rounded bg-ui-surface text-ink-primary text-left focus:outline-none focus:ring-2 focus:ring-cobalt"
          />
          <input
            type="text"
            value="${escapeAttr(block.right_text)}"
            oninput="updateSplitRow(${pIdx}, ${bIdx}, 'right_text', this.value)"
            class="px-2.5 py-1.5 text-sm border border-line-subtle rounded bg-ui-surface text-ink-primary sm:text-right focus:outline-none focus:ring-2 focus:ring-cobalt"
          />
        </div>
      </div>
    `;
  }

  // Embedded table
  const headers = block.table_headers || [];
  const rows = block.table_rows || [];
  const cols = Math.max(headers.length, ...rows.map((r) => r.length), 1);
  return `
    <div class="border border-line-subtle rounded-lg p-3 bg-ui-recessed space-y-2">
      <div class="flex items-center justify-between">
        <span class="text-[11px] font-semibold text-ink-secondary">Embedded Table</span>
        <div class="flex items-center gap-2">
          <button onclick="addWordTableRow(${pIdx}, ${bIdx})" class="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium rounded bg-cobalt hover:bg-cobalt-hover text-ui-surface transition-colors"><i data-lucide="plus" class="w-3 h-3"></i><span>Row</span></button>
          <button onclick="deleteWordBlock(${pIdx}, ${bIdx})" class="text-danger hover:text-ink-primary inline-flex items-center"><i data-lucide="x" class="w-3.5 h-3.5"></i></button>
        </div>
      </div>
      <div class="overflow-x-auto rounded border border-line-subtle">
        <table class="w-full border-collapse bg-ui-surface text-xs">
          <thead>
            <tr>
              ${Array.from({ length: cols })
                .map(
                  (_, cIdx) => `
                  <th
                    contenteditable="true"
                    oninput="updateWordTableHeader(${pIdx}, ${bIdx}, ${cIdx}, this.innerText)"
                    class="px-2.5 py-1.5 border border-cobalt-hover bg-cobalt-dark text-ui-surface text-left font-semibold"
                  >${escapeHtml(headers[cIdx] ?? '')}</th>`
                )
                .join('')}
              <th class="w-8 border border-cobalt-hover bg-cobalt-dark"></th>
            </tr>
          </thead>
          <tbody>
            ${rows
              .map(
                (row, rIdx) => `
                <tr>
                  ${Array.from({ length: cols })
                    .map(
                      (_, cIdx) => `
                      <td
                        contenteditable="true"
                        oninput="updateWordTableCell(${pIdx}, ${bIdx}, ${rIdx}, ${cIdx}, this.innerText)"
                        class="px-2.5 py-1.5 border border-line-subtle text-ink-primary"
                      >${escapeHtml(row[cIdx] ?? '')}</td>`
                    )
                    .join('')}
                  <td class="border border-line-subtle text-center">
                    <button onclick="deleteWordTableRow(${pIdx}, ${bIdx}, ${rIdx})" class="text-danger inline-flex items-center"><i data-lucide="x" class="w-3.5 h-3.5"></i></button>
                  </td>
                </tr>`
              )
              .join('')}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

function updateWordText(pIdx, bIdx, val) {
  currentPayload.pages[pIdx][bIdx].text = val;
}
function setWordAlign(pIdx, bIdx, align) {
  currentPayload.pages[pIdx][bIdx].alignment = align;
  renderWordEditor();
}
function toggleWordBold(pIdx, bIdx) {
  currentPayload.pages[pIdx][bIdx].is_bold = !currentPayload.pages[pIdx][bIdx].is_bold;
  renderWordEditor();
}
function deleteWordBlock(pIdx, bIdx) {
  currentPayload.pages[pIdx].splice(bIdx, 1);
  renderWordEditor();
}
function addWordParagraph(pIdx) {
  currentPayload.pages[pIdx].push({
    kind: 'single',
    text: '',
    alignment: 'left',
    is_bold: false,
    left_text: '',
    right_text: '',
    table_headers: [],
    table_rows: [],
  });
  renderWordEditor();
}
function updateSplitRow(pIdx, bIdx, field, val) {
  currentPayload.pages[pIdx][bIdx][field] = val;
}
// A cell past the end of a short row must not leave gaps before it.
function setCell(cells, idx, val) {
  while (cells.length < idx) cells.push('');
  cells[idx] = val;
}
function updateWordTableHeader(pIdx, bIdx, cIdx, val) {
  const b = currentPayload.pages[pIdx][bIdx];
  setCell(b.table_headers || (b.table_headers = []), cIdx, val);
}
function updateWordTableCell(pIdx, bIdx, rIdx, cIdx, val) {
  setCell(currentPayload.pages[pIdx][bIdx].table_rows[rIdx], cIdx, val);
}
function addWordTableRow(pIdx, bIdx) {
  const b = currentPayload.pages[pIdx][bIdx];
  const cols = Math.max(b.table_headers?.length || 0, ...b.table_rows.map((r) => r.length), 1);
  b.table_rows.push(new Array(cols).fill(''));
  renderWordEditor();
}
function deleteWordTableRow(pIdx, bIdx, rIdx) {
  currentPayload.pages[pIdx][bIdx].table_rows.splice(rIdx, 1);
  renderWordEditor();
}
