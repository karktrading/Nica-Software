/* NICA global form navigation and scroll restoration. */
(function () {
  'use strict';

  var STORAGE_KEY = 'nica_pending_form_scroll_v1';
  var MAX_AGE_MS = 30000;

  function visible(el) {
    return !!(el.offsetWidth || el.offsetHeight || el.getClientRects().length);
  }

  function isTextEntry(el) {
    if (!el || el.disabled || el.readOnly || !visible(el)) return false;
    if (el.isContentEditable || el.tagName === 'TEXTAREA') return false;
    if (el.tagName !== 'INPUT') return false;
    return !/^(hidden|submit|button|reset|image|checkbox|radio|file|range|color)$/i.test(el.type || 'text');
  }

  // Enter advances through fields on multi-field forms instead of submitting
  // prematurely. On the final field, normal form submission is preserved.
  document.addEventListener('keydown', function (event) {
    if (event.key !== 'Enter' || event.defaultPrevented || event.shiftKey || event.isComposing) return;
    var current = event.target;
    if (!isTextEntry(current)) return;
    var form = current.form;
    if (!form) return;

    var fields = Array.prototype.filter.call(form.elements, isTextEntry);
    if (fields.length < 2) return;
    var index = fields.indexOf(current);
    if (index < 0 || index >= fields.length - 1) return;

    event.preventDefault();
    fields[index + 1].focus();
    if (typeof fields[index + 1].select === 'function') fields[index + 1].select();
  }, true);

  // Save the current scroll position immediately before any valid form submit.
  document.addEventListener('submit', function (event) {
    try {
      sessionStorage.setItem(STORAGE_KEY, JSON.stringify({
        y: window.scrollY || window.pageYOffset || 0,
        from: window.location.origin + window.location.pathname,
        at: Date.now()
      }));
    } catch (_) { /* Storage may be unavailable; normal submission still works. */ }
  }, true);

  // Restore only after a same-site form navigation, not ordinary link clicks.
  try {
    var raw = sessionStorage.getItem(STORAGE_KEY);
    if (raw) {
      sessionStorage.removeItem(STORAGE_KEY);
      var saved = JSON.parse(raw);
      var ref = document.referrer ? new URL(document.referrer) : null;
      var recent = saved && Date.now() - saved.at <= MAX_AGE_MS;
      var sameSite = ref && ref.origin === window.location.origin;
      var cameFromSubmittingPage = sameSite && saved.from === (ref.origin + ref.pathname);
      if (recent && cameFromSubmittingPage && Number.isFinite(Number(saved.y))) {
        var y = Math.max(0, Number(saved.y));
        requestAnimationFrame(function () {
          requestAnimationFrame(function () { window.scrollTo(0, y); });
        });
      }
    }
  } catch (_) {
    try { sessionStorage.removeItem(STORAGE_KEY); } catch (__) {}
  }
})();

/* NICA unsaved-form protection: warn before leaving a page with unsaved edits. */
(function () {
  'use strict';
  var dirtyForms = new WeakSet();
  var dirtyCount = 0;

  function eligibleForm(form) {
    if (!form || form.tagName !== 'FORM') return false;
    if ((form.method || 'get').toLowerCase() === 'get') return false;
    if (form.hasAttribute('data-no-unsaved-warning')) return false;
    return true;
  }

  function markDirty(form) {
    if (!eligibleForm(form) || dirtyForms.has(form)) return;
    dirtyForms.add(form);
    dirtyCount += 1;
  }

  function clearDirty(form) {
    if (!form || !dirtyForms.has(form)) return;
    dirtyForms.delete(form);
    dirtyCount = Math.max(0, dirtyCount - 1);
  }

  document.addEventListener('input', function (event) {
    var target = event.target;
    if (!target || !target.form) return;
    if (/^(submit|button|reset|hidden)$/i.test(target.type || '')) return;
    markDirty(target.form);
  }, true);

  document.addEventListener('change', function (event) {
    var target = event.target;
    if (target && target.form) markDirty(target.form);
  }, true);

  document.addEventListener('submit', function (event) {
    if (event.target && event.target.tagName === 'FORM') clearDirty(event.target);
  }, true);

  document.addEventListener('reset', function (event) {
    var form = event.target;
    window.setTimeout(function () { clearDirty(form); }, 0);
  }, true);

  window.addEventListener('beforeunload', function (event) {
    if (dirtyCount > 0) {
      event.preventDefault();
      event.returnValue = '';
      return '';
    }
  });
})();

/* NICA usability layer: safe local drafts, table quick-search, loading feedback,
   duplicate-submit protection and basic numeric validation. */
(function () {
  'use strict';
  var DRAFT_PREFIX = 'nica_form_draft_v1:';
  var DRAFT_DELAY = 650;
  var timers = new WeakMap();
  var submitted = new WeakSet();

  function formKey(form) {
    var action = form.getAttribute('action') || location.pathname;
    var id = form.getAttribute('id') || form.getAttribute('name') || '';
    return DRAFT_PREFIX + location.pathname + '|' + action + '|' + id;
  }
  function safeField(el) {
    if (!el.name || el.disabled || el.type === 'file' || el.type === 'password' || el.type === 'hidden' ||
        /pin|password|token|csrf|secret/i.test(el.name)) return false;
    if (/^(submit|button|reset|image)$/i.test(el.type || '')) return false;
    return true;
  }
  function readForm(form) {
    var data = {};
    Array.prototype.forEach.call(form.elements, function (el) {
      if (!safeField(el)) return;
      if (el.type === 'checkbox') data[el.name] = el.checked;
      else if (el.type === 'radio') { if (el.checked) data[el.name] = el.value; }
      else data[el.name] = el.value;
    });
    return data;
  }
  function applyDraft(form, data) {
    Array.prototype.forEach.call(form.elements, function (el) {
      if (!safeField(el) || !(el.name in data)) return;
      if (el.type === 'checkbox') el.checked = !!data[el.name];
      else if (el.type === 'radio') el.checked = el.value === data[el.name];
      else if (!el.value) el.value = data[el.name];
    });
  }
  function showDraftPrompt(form, key, data) {
    var bar = document.createElement('div');
    bar.className = 'nica-draft-banner';
    bar.innerHTML = '<span>A saved draft is available for this form.</span><button type="button" data-action="restore">Restore draft</button><button type="button" data-action="discard">Discard</button>';
    form.parentNode.insertBefore(bar, form);
    bar.addEventListener('click', function (e) {
      var action = e.target && e.target.getAttribute('data-action');
      if (action === 'restore') { applyDraft(form, data); bar.remove(); }
      if (action === 'discard') { try { localStorage.removeItem(key); } catch (_) {} bar.remove(); }
    });
  }
  function setupDrafts() {
    document.querySelectorAll('form').forEach(function (form) {
      if ((form.method || 'get').toLowerCase() === 'get' || form.hasAttribute('data-no-draft') ||
          form.querySelector('input[type="password"],input[name*="pin" i]')) return;
      var key = formKey(form);
      try {
        var saved = JSON.parse(localStorage.getItem(key) || 'null');
        if (saved && saved.data && Date.now() - saved.at < 7 * 24 * 60 * 60 * 1000) {
          var current = readForm(form);
          var hasInput = Object.keys(current).some(function (k) { return current[k] !== '' && current[k] !== false; });
          if (!hasInput) showDraftPrompt(form, key, saved.data);
        } else if (saved) localStorage.removeItem(key);
      } catch (_) {}
      form.addEventListener('input', scheduleSave);
      form.addEventListener('change', scheduleSave);
      function scheduleSave() {
        clearTimeout(timers.get(form));
        timers.set(form, setTimeout(function () {
          try { localStorage.setItem(key, JSON.stringify({ at: Date.now(), data: readForm(form) })); } catch (_) {}
        }, DRAFT_DELAY));
      }
      form.addEventListener('submit', function () {
        clearTimeout(timers.get(form));
        try { localStorage.removeItem(key); } catch (_) {}
      }, true);
      form.addEventListener('reset', function () {
        setTimeout(function () { try { localStorage.removeItem(key); } catch (_) {} }, 0);
      });
    });
  }

  function setupTableSearch() {
    document.querySelectorAll('table').forEach(function (table, index) {
      if (table.closest('.no-quick-search') || table.rows.length < 6 || table.parentNode.querySelector('.nica-table-search')) return;
      var input = document.createElement('input');
      input.type = 'search'; input.className = 'nica-table-search';
      input.placeholder = 'Search this table…'; input.setAttribute('aria-label', 'Search table');
      table.parentNode.insertBefore(input, table);
      input.addEventListener('input', function () {
        var q = input.value.trim().toLowerCase();
        Array.prototype.forEach.call(table.tBodies, function (body) {
          Array.prototype.forEach.call(body.rows, function (row) {
            row.hidden = q && !row.textContent.toLowerCase().includes(q);
          });
        });
      });
    });
  }

  function setupSubmitSafety() {
    document.addEventListener('submit', function (event) {
      var form = event.target;
      if (!form || form.tagName !== 'FORM') return;
      if (submitted.has(form)) { event.preventDefault(); return; }
      // Prevent accidental double clicks while retaining browser validation.
      if (form.checkValidity && !form.checkValidity()) return;
      submitted.add(form);
      var buttons = form.querySelectorAll('button[type="submit"],input[type="submit"]');
      buttons.forEach(function (button) {
        if (button.dataset.originalText === undefined) button.dataset.originalText = button.tagName === 'INPUT' ? button.value : button.textContent;
        button.disabled = true;
        if (button.tagName === 'INPUT') button.value = 'Please wait…';
        else button.textContent = 'Please wait…';
        button.classList.add('nica-loading');
      });
      // If navigation is cancelled or validation fails later, re-enable controls.
      setTimeout(function () {
        if (document.visibilityState === 'visible') {
          submitted.delete(form);
          buttons.forEach(function (button) {
            button.disabled = false;
            if (button.tagName === 'INPUT') button.value = button.dataset.originalText;
            else button.textContent = button.dataset.originalText;
            button.classList.remove('nica-loading');
          });
        }
      }, 12000);
    }, true);
  }

  function setupNumericValidation() {
    document.addEventListener('input', function (event) {
      var el = event.target;
      if (!el || el.tagName !== 'INPUT' || el.type !== 'number') return;
      if (el.min !== '' && Number(el.value) < Number(el.min)) el.setCustomValidity('Value cannot be less than ' + el.min + '.');
      else if (el.max !== '' && Number(el.value) > Number(el.max)) el.setCustomValidity('Value cannot be greater than ' + el.max + '.');
      else el.setCustomValidity('');
    });
  }

  function setupFlashMessages() {
    document.querySelectorAll('.flash,.flash-message,[role="status"]').forEach(function (el) {
      if (!el.classList.contains('nica-message')) el.classList.add('nica-message');
      if (!el.matches('.error,.danger,[class*="error"]')) el.setAttribute('aria-live', 'polite');
    });
  }

  document.addEventListener('DOMContentLoaded', function () {
    setupDrafts(); setupTableSearch(); setupSubmitSafety(); setupNumericValidation(); setupFlashMessages();
  });
})();
