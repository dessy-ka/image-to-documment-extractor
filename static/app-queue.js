// -----------------------------------------------------------------------
// Client-Side Image Compression
// -----------------------------------------------------------------------
function compressImage(file) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    const objectUrl = URL.createObjectURL(file);
    img.onload = () => {
      URL.revokeObjectURL(objectUrl);
      let { width, height } = img;
      const longest = Math.max(width, height);
      if (longest > MAX_EDGE) {
        const scale = MAX_EDGE / longest;
        width = Math.round(width * scale);
        height = Math.round(height * scale);
      }
      const canvas = document.createElement('canvas');
      canvas.width = width;
      canvas.height = height;
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, width, height);
      ctx.drawImage(img, 0, 0, width, height);
      canvas.toBlob(
        (blob) => {
          if (!blob) return reject(new Error('Canvas compression failed.'));
          const baseName = file.name.replace(/\.[^.]+$/, '') || 'page';
          resolve({
            id: crypto.randomUUID ? crypto.randomUUID() : String(Date.now() + Math.random()),
            sourceKey: `${file.name}::${file.size}::${file.lastModified}`,
            name: `${baseName}.jpg`,
            blob,
            previewUrl: URL.createObjectURL(blob),
          });
        },
        'image/jpeg',
        JPEG_QUALITY
      );
    };
    img.onerror = () => {
      URL.revokeObjectURL(objectUrl);
      reject(new Error(`Could not read image "${file.name}".`));
    };
    img.src = objectUrl;
  });
}

async function handleFiles(fileList) {
  const files = Array.from(fileList || []);
  if (!files.length) return;
  if (isExtracting) {
    showToast('Wait for extraction to finish before changing the queue.', 'info', 'Queue Locked');
    return;
  }

  const existingKeys = new Set(queue.map((q) => q.sourceKey).filter(Boolean));
  const uniqueFiles = [];
  let skippedDuplicates = 0;

  for (const f of files) {
    const key = `${f.name}::${f.size}::${f.lastModified}`;
    if (existingKeys.has(key)) {
      skippedDuplicates++;
      continue;
    }
    existingKeys.add(key);
    uniqueFiles.push(f);
  }

  if (skippedDuplicates > 0) {
    showToast(
      `Skipped ${skippedDuplicates} duplicate image${skippedDuplicates > 1 ? 's' : ''} already in the queue.`,
      'info',
      'Duplicate Skipped'
    );
  }

  if (!uniqueFiles.length) return;

  const remaining = MAX_BATCH - queue.length;
  if (remaining <= 0) {
    showError(`Maximum batch size of ${MAX_BATCH} images reached.`);
    return;
  }

  const slice = uniqueFiles.slice(0, remaining);
  if (uniqueFiles.length > remaining) {
    showError(`Only added ${remaining} image(s) to stay within the ${MAX_BATCH}-image limit.`);
  }

  const addedIds = new Set();
  addingCount++;
  updateExtractButton();
  try {
    for (const f of slice) {
      try {
        const item = await compressImage(f);
        if (queue.length >= MAX_BATCH) break;
        queue.push(item);
        addedIds.add(item.id);
      } catch (err) {
        showError(err.message);
      }
    }
  } finally {
    addingCount--;
    renderQueue({ newIds: addedIds });
  }
}

// Drag & drop + file inputs
const dropzone = document.getElementById('dropzone');
const fileInput = document.getElementById('file-input');
const cameraInput = document.getElementById('camera-input');

function setDropzoneActive(active) {
  if (active) {
    dropzone.classList.add('border-cobalt', 'bg-ui-focus');
    dropzone.classList.remove('border-line-strong', 'bg-ui-recessed');
  } else {
    dropzone.classList.remove('border-cobalt', 'bg-ui-focus');
    dropzone.classList.add('border-line-strong', 'bg-ui-recessed');
  }
  if (!prefersReducedMotion() && window.Motion?.animate) {
    window.Motion.animate(
      '#dropzone-icon',
      { y: active ? -4 : 0, scale: active ? 1.06 : 1 },
      { duration: 0.18 }
    );
  }
}

dropzone.addEventListener('dragover', (e) => {
  e.preventDefault();
  setDropzoneActive(true);
});
dropzone.addEventListener('dragleave', () => {
  setDropzoneActive(false);
});
dropzone.addEventListener('drop', (e) => {
  e.preventDefault();
  setDropzoneActive(false);
  handleFiles(e.dataTransfer.files);
});
dropzone.addEventListener('click', (e) => {
  if (!e.target.closest('button')) fileInput.click(); // buttons open their own picker
});
// A file dropped outside the drop area, or on it while locked, must not
// make the browser leave the page and open the image.
['dragover', 'drop'].forEach((type) => {
  window.addEventListener(type, (e) => {
    if (e.dataTransfer?.types?.includes('Files')) e.preventDefault();
  });
});
fileInput.addEventListener('change', (e) => {
  handleFiles(e.target.files);
  e.target.value = '';
});
cameraInput.addEventListener('change', (e) => {
  handleFiles(e.target.files);
  e.target.value = '';
});

// -----------------------------------------------------------------------
// Queue Rendering, Carousel & Drag-to-Reorder Controls
// -----------------------------------------------------------------------
function scrollCarousel(dir) {
  const strip = document.getElementById('thumbnail-strip');
  if (!strip) return;
  strip.scrollBy({ left: dir * 320, behavior: 'smooth' });
}

function onQueueDragStart(e, idx) {
  dragSourceIdx = idx;
  e.dataTransfer.effectAllowed = 'move';
  e.dataTransfer.setData('text/plain', String(idx));
  e.currentTarget.classList.add('opacity-50', 'scale-95');
}

function onQueueDragOver(e, idx) {
  if (dragSourceIdx === null || dragSourceIdx === idx) return;
  e.preventDefault();
  e.dataTransfer.dropEffect = 'move';
  e.currentTarget.classList.add('border-cobalt', 'ring-2', 'ring-cobalt');
}

function onQueueDragLeave(e) {
  e.currentTarget.classList.remove('border-cobalt', 'ring-2', 'ring-cobalt');
}

function onQueueDrop(e, targetIdx) {
  e.preventDefault();
  e.stopPropagation();
  e.currentTarget.classList.remove('border-cobalt', 'ring-2', 'ring-cobalt');
  if (isExtracting || dragSourceIdx === null || dragSourceIdx === targetIdx) return;

  const flipRects = captureQueueRects();
  const [moved] = queue.splice(dragSourceIdx, 1);
  queue.splice(targetIdx, 0, moved);
  dragSourceIdx = null;
  renderQueue({ flipRects });
}

function onQueueDragEnd(e) {
  dragSourceIdx = null;
  document.querySelectorAll('#thumbnail-strip .queue-card').forEach((el) => {
    el.classList.remove('opacity-50', 'scale-95', 'border-cobalt', 'ring-2', 'ring-cobalt');
  });
}

function renderQueue(options = {}) {
  const { newIds = null, flipRects = null } = options;
  const container = document.getElementById('queue-container');
  const emptyEl = document.getElementById('queue-empty');
  const clearBtn = document.getElementById('clear-queue-btn');
  const carouselControls = document.getElementById('carousel-controls');
  const strip = document.getElementById('thumbnail-strip');
  const countEl = document.getElementById('queue-count');

  countEl.textContent = queue.length;
  updateExtractButton();

  if (queue.length === 0) {
    container.classList.add('hidden');
    emptyEl.classList.remove('hidden');
    clearBtn.classList.add('hidden');
    carouselControls.classList.add('hidden');
    carouselControls.classList.remove('flex');
    strip.innerHTML = '';
    return;
  }

  emptyEl.classList.add('hidden');
  container.classList.remove('hidden');
  clearBtn.classList.remove('hidden');
  carouselControls.classList.remove('hidden');
  carouselControls.classList.add('flex');

  strip.innerHTML = queue
    .map(
      (item, idx) => `
      <div
        data-id="${escapeAttr(item.id)}"
        draggable="true"
        ondragstart="onQueueDragStart(event, ${idx})"
        ondragover="onQueueDragOver(event, ${idx})"
        ondragleave="onQueueDragLeave(event)"
        ondrop="onQueueDrop(event, ${idx})"
        ondragend="onQueueDragEnd(event)"
        class="queue-card w-36 sm:w-44 shrink-0 cursor-grab active:cursor-grabbing select-none bg-ui-focus border border-line-subtle rounded-lg p-2 flex flex-col gap-1.5 hover:border-line-strong transition-colors"
      >
        <div class="relative aspect-[3/4] rounded-md overflow-hidden bg-ui-recessed">
          <img src="${item.previewUrl}" alt="Page ${idx + 1}" class="w-full h-full object-cover pointer-events-none" />
          <span class="absolute top-1.5 left-1.5 px-1.5 py-0.5 rounded bg-ink-primary text-ui-surface text-[11px] font-semibold tabular-nums pointer-events-none">
            #${idx + 1}
          </span>
          <button
            onclick="removeQueueItem(${idx})"
            title="Remove page"
            aria-label="Remove page ${idx + 1}"
            class="absolute top-1.5 right-1.5 w-6 h-6 rounded bg-danger hover:bg-ink-primary text-ui-surface flex items-center justify-center transition-colors"
          ><i data-lucide="x" class="w-3.5 h-3.5"></i></button>
        </div>
        <div class="flex items-center gap-1">
          <button
            onclick="moveQueueItem(${idx}, -1)"
            ${idx === 0 ? 'disabled' : ''}
            class="flex-1 py-1 rounded border border-line-subtle bg-ui-surface hover:bg-ui-recessed disabled:opacity-35 disabled:cursor-not-allowed text-ink-primary flex items-center justify-center transition-colors"
            title="Move left"
            aria-label="Move page ${idx + 1} left"
          ><i data-lucide="arrow-left" class="w-3.5 h-3.5"></i></button>
          <button
            onclick="moveQueueItem(${idx}, 1)"
            ${idx === queue.length - 1 ? 'disabled' : ''}
            class="flex-1 py-1 rounded border border-line-subtle bg-ui-surface hover:bg-ui-recessed disabled:opacity-35 disabled:cursor-not-allowed text-ink-primary flex items-center justify-center transition-colors"
            title="Move right"
            aria-label="Move page ${idx + 1} right"
          ><i data-lucide="arrow-right" class="w-3.5 h-3.5"></i></button>
        </div>
      </div>`
    )
    .join('');

  renderIcons();

  if (newIds && newIds.size > 0) {
    strip.scrollTo({ left: strip.scrollWidth, behavior: 'smooth' });
  }

  if (!prefersReducedMotion() && window.Motion?.animate) {
    if (newIds && newIds.size > 0) {
      const newEls = Array.from(strip.querySelectorAll('.queue-card')).filter((el) =>
        newIds.has(el.dataset.id)
      );
      if (newEls.length) {
        window.Motion.animate(
          newEls,
          { opacity: [0, 1], y: [10, 0], scale: [0.97, 1] },
          { delay: window.Motion.stagger(0.03), duration: 0.22, easing: [0.22, 1, 0.36, 1] }
        );
      }
    } else if (flipRects) {
      strip.querySelectorAll('.queue-card').forEach((el) => {
        const prev = flipRects.get(el.dataset.id);
        if (!prev) return;
        const next = el.getBoundingClientRect();
        const dx = prev.left - next.left;
        const dy = prev.top - next.top;
        if (dx !== 0 || dy !== 0) {
          window.Motion.animate(
            el,
            { x: [dx, 0], y: [dy, 0] },
            { duration: 0.22, easing: [0.22, 1, 0.36, 1] }
          );
        }
      });
    }
  }
}

function captureQueueRects() {
  const map = new Map();
  document.querySelectorAll('#thumbnail-strip .queue-card').forEach((el) => {
    map.set(el.dataset.id, el.getBoundingClientRect());
  });
  return map;
}

async function removeQueueItem(idx) {
  const item = queue[idx];
  if (isExtracting || !item || removingIds.has(item.id)) return;
  const card = document.querySelectorAll('#thumbnail-strip .queue-card')[idx];
  const flipRects = captureQueueRects();
  removingIds.add(item.id);
  updateExtractButton();
  try {
    if (card && !prefersReducedMotion() && window.Motion?.animate) {
      const fade = window.Motion.animate(
        card,
        { opacity: [1, 0], scale: [1, 0.92] },
        { duration: 0.14, easing: [0.22, 1, 0.36, 1] }
      ).finished;
      // An interrupted animation may never report that it finished.
      await Promise.race([fade, new Promise((done) => setTimeout(done, 400))]);
    }
  } finally {
    removingIds.delete(item.id);
    // Look the item up again: the queue may have changed during the animation.
    const at = queue.indexOf(item);
    if (at !== -1) {
      queue.splice(at, 1);
      if (item.previewUrl) URL.revokeObjectURL(item.previewUrl);
    }
    renderQueue({ flipRects });
  }
}

function moveQueueItem(idx, delta) {
  const target = idx + delta;
  if (isExtracting || target < 0 || target >= queue.length) return;
  const flipRects = captureQueueRects();
  [queue[idx], queue[target]] = [queue[target], queue[idx]];
  renderQueue({ flipRects });
}

function clearQueue() {
  if (isExtracting) return;
  queue.forEach((item) => item.previewUrl && URL.revokeObjectURL(item.previewUrl));
  queue = [];
  renderQueue();
}

function setMode(mode) {
  selectedMode = mode;
  document.querySelectorAll('.mode-btn').forEach((btn) => {
    const active = btn.dataset.mode === mode;
    const icon = btn.querySelector('svg, i');
    if (icon) {
      icon.classList.toggle('text-cobalt', active);
    }
    btn.className = active
      ? 'mode-btn inline-flex items-center justify-center gap-1.5 py-2 px-3.5 text-xs sm:text-sm font-semibold rounded-md transition-colors bg-ui-surface text-ink-primary border border-line-subtle'
      : 'mode-btn inline-flex items-center justify-center gap-1.5 py-2 px-3.5 text-xs sm:text-sm font-medium rounded-md transition-colors text-ink-secondary hover:text-ink-primary';
  });
}
