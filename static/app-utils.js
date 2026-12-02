// -----------------------------------------------------------------------
// Utilities & Toasts
// -----------------------------------------------------------------------
function showToast(msg, type = 'error', title = '') {
  const container = document.getElementById('toast-container');
  const styles = {
    error: {
      badge: 'bg-danger text-ui-surface',
      icon: 'x',
    },
    success: {
      badge: 'bg-pine text-ui-surface',
      icon: 'check',
    },
    info: {
      badge: 'bg-cobalt text-ui-surface',
      icon: 'info',
    },
  }[type] || {
    badge: 'bg-ink-primary text-ui-surface',
    icon: 'info',
  };

  const toast = document.createElement('div');
  toast.className = 'pointer-events-auto rounded-xl bg-ui-surface border border-line-subtle shadow-lg px-4 py-2.5 flex items-center gap-3 max-w-md';
  toast.innerHTML = `
    <span class="w-5 h-5 rounded-full flex items-center justify-center shrink-0 ${styles.badge}">
      <i data-lucide="${styles.icon}" class="w-3.5 h-3.5" stroke-width="2.5"></i>
    </span>
    <p class="text-sm font-medium text-ink-primary leading-snug max-h-24 overflow-y-auto break-words">${escapeHtml(msg)}</p>
    <button type="button" aria-label="Dismiss" class="text-ink-muted hover:text-ink-primary ml-1 shrink-0 p-0.5 transition-colors">
      <i data-lucide="x" class="w-3.5 h-3.5"></i>
    </button>
  `;

  const duration = type === 'error' ? 10000 : 3800;
  let timer = setTimeout(() => dismissToast(toast), duration);

  toast.addEventListener('mouseenter', () => clearTimeout(timer));
  toast.addEventListener('mouseleave', () => {
    timer = setTimeout(() => dismissToast(toast), 2500);
  });
  toast.querySelector('button').addEventListener('click', () => {
    clearTimeout(timer);
    dismissToast(toast);
  });

  container.appendChild(toast);
  renderIcons();
  animateToastIn(toast);
  while (container.children.length > 3) {
    container.firstElementChild.remove();
  }
}
async function dismissToast(el) {
  if (!el || !el.parentNode || el.dataset.dismissing) return;
  el.dataset.dismissing = '1';
  if (!prefersReducedMotion() && window.Motion?.animate) {
    await window.Motion.animate(
      el,
      { opacity: [1, 0], y: [0, -18], scale: [1, 0.94] },
      { duration: 0.18, easing: [0.4, 0, 1, 1] }
    ).finished;
  }
  el.remove();
}
function showError(msg) {
  showToast(msg, 'error');
}
function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
function escapeAttr(str) {
  return escapeHtml(str).replace(/'/g, '&#39;');
}
