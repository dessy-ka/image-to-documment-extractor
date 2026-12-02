// -----------------------------------------------------------------------
// Application State & Animation Helpers
// -----------------------------------------------------------------------
const MAX_BATCH = 15;
const MAX_EDGE = 1600;
const JPEG_QUALITY = 0.85;

let queue = []; // Array of { id, sourceKey, name, blob, previewUrl }
let dragSourceIdx = null;
let selectedMode = 'auto';
let currentPayload = null;
let isExtracting = false; // the queue is locked while true
let addingCount = 0; // image batches still being compressed
const removingIds = new Set(); // queued pages still animating out
let replacePageIndex = null; // page the replacement picker was opened for
let activeReplacement = null; // set while a replacement is running
let activeSheetIdx = 0;
let refPageIdx = 0;
let mobileTab = 'editor';

const prefersReducedMotion = () =>
  window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;

function renderIcons() {
  if (window.lucide && typeof window.lucide.createIcons === 'function') {
    window.lucide.createIcons();
  }
}

function animateStageEnter(el) {
  if (!el || prefersReducedMotion() || !window.Motion?.animate) return;
  window.Motion.animate(
    el,
    { opacity: [0, 1], y: [12, 0] },
    { duration: 0.28, easing: [0.22, 1, 0.36, 1] }
  );
}

function animateStaggerCards(selector) {
  if (prefersReducedMotion() || !window.Motion?.animate || !window.Motion?.stagger) return;
  const els = document.querySelectorAll(selector);
  if (!els.length) return;
  window.Motion.animate(
    els,
    { opacity: [0, 1], y: [10, 0], scale: [0.97, 1] },
    { delay: window.Motion.stagger(0.03), duration: 0.24, easing: [0.22, 1, 0.36, 1] }
  );
}

function animateToastIn(el) {
  if (!el || prefersReducedMotion() || !window.Motion?.animate) return;
  window.Motion.animate(
    el,
    { opacity: [0, 1], y: [-32, 0], scale: [0.92, 1] },
    { duration: 0.28, easing: [0.22, 1, 0.36, 1] }
  );
}

// -----------------------------------------------------------------------
// Document images are never stored in the browser. Earlier versions kept the
// queue in IndexedDB; delete anything they left behind.
// -----------------------------------------------------------------------
function purgeStoredImages() {
  try {
    indexedDB?.deleteDatabase('image_doc_extractor_db');
  } catch (err) {
    console.warn('Could not clear old stored images:', err);
  }
}

function initCameraButtonVisibility() {
  const cameraBtn = document.getElementById('camera-btn');
  if (!cameraBtn) return;
  const isMobileOrTablet =
    /Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(navigator.userAgent) ||
    (navigator.maxTouchPoints > 1 && window.matchMedia && window.matchMedia('(pointer: coarse)').matches);
  if (isMobileOrTablet) {
    cameraBtn.classList.remove('hidden');
    cameraBtn.classList.add('inline-flex');
  }
}

document.addEventListener('DOMContentLoaded', () => {
  initCameraButtonVisibility();
  renderIcons();
  animateStageEnter(document.getElementById('stage-1'));
  purgeStoredImages();
});
