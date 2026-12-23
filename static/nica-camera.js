/* NICA Camera Upload Helper
   Adds an explicit, user-initiated camera action beside image-capable uploads.
   Existing gallery/file inputs remain unchanged. */
(function () {
  'use strict';
  function supportsImages(input) {
    const accept = (input.getAttribute('accept') || '').toLowerCase();
    return accept.includes('image') || /\.(png|jpe?g|webp|heic|heif)/.test(accept);
  }
  function addCameraAction(input) {
    if (!supportsImages(input) || input.hasAttribute('capture') || input.dataset.nicaCameraReady === '1') return;
    input.dataset.nicaCameraReady = '1';

    const cameraInput = document.createElement('input');
    cameraInput.type = 'file';
    cameraInput.accept = 'image/*';
    cameraInput.setAttribute('capture', 'environment');
    cameraInput.hidden = true;
    cameraInput.setAttribute('aria-hidden', 'true');
    const anchor = input.closest('label') || input;
    anchor.insertAdjacentElement('afterend', cameraInput);

    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'nica-camera-action';
    button.textContent = '📷 Take photo';
    button.style.cssText = 'display:inline-flex;align-items:center;gap:7px;margin:7px 8px 7px 0;padding:9px 13px;border:1px solid #8b78b8;border-radius:9px;background:#f5f0ff;color:#49366f;font-weight:600;cursor:pointer;';
    anchor.insertAdjacentElement('afterend', button);
    button.addEventListener('click', function (event) {
      event.preventDefault();
      event.stopPropagation();
      cameraInput.click();
    });
    cameraInput.addEventListener('change', function () {
      if (!cameraInput.files || !cameraInput.files.length) return;
      try {
        const transfer = new DataTransfer();
        if (input.multiple) Array.from(input.files || []).forEach(file => transfer.items.add(file));
        Array.from(cameraInput.files).forEach(file => transfer.items.add(file));
        input.files = transfer.files;
        input.dispatchEvent(new Event('change', { bubbles: true }));
      } catch (error) {
        // Fallback for older browsers: keep the captured photo in the dedicated input.
        cameraInput.name = input.name;
        cameraInput.required = input.required;
        input.required = false;
      }
    });
  }
  function scan(root) {
    (root || document).querySelectorAll('input[type="file"]').forEach(addCameraAction);
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', () => scan());
  else scan();
  new MutationObserver(records => records.forEach(record => record.addedNodes.forEach(node => {
    if (node.nodeType === 1) {
      if (node.matches && node.matches('input[type="file"]')) addCameraAction(node);
      scan(node);
    }
  }))).observe(document.documentElement, { childList: true, subtree: true });
})();
