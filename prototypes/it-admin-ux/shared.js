/** Gemeinsame UI-Helfer für IT-Admin UX-Mockups (keine echten Aktionen). */
(function () {
  function $(sel, root) {
    return (root || document).querySelector(sel);
  }
  function $all(sel, root) {
    return Array.from((root || document).querySelectorAll(sel));
  }

  window.mockToast = function (msg) {
    var el = $('#mockToast');
    if (!el) {
      el = document.createElement('div');
      el.id = 'mockToast';
      el.className = 'toast';
      document.body.appendChild(el);
    }
    el.textContent = msg || 'Nur Mockup – keine echte Aktion.';
    el.classList.add('is-on');
    clearTimeout(window.__mockToastT);
    window.__mockToastT = setTimeout(function () {
      el.classList.remove('is-on');
    }, 2200);
  };

  window.wireMockActions = function (root) {
    $all('[data-mock-action]', root || document).forEach(function (btn) {
      btn.addEventListener('click', function (e) {
        e.preventDefault();
        window.mockToast(btn.getAttribute('data-mock-action') || 'Nur Mockup.');
      });
    });
  };

  window.wireTabs = function (tablist) {
    if (!tablist) return;
    var tabs = $all('[role="tab"]', tablist);
    tabs.forEach(function (tab) {
      tab.addEventListener('click', function () {
        var panelId = tab.getAttribute('aria-controls');
        tabs.forEach(function (t) {
          t.setAttribute('aria-selected', t === tab ? 'true' : 'false');
        });
        $all('[role="tabpanel"]', tablist.parentElement).forEach(function (p) {
          p.hidden = p.id !== panelId;
        });
      });
    });
  };

  window.wireChips = function (host, onChange) {
    if (!host) return;
    $all('.chip', host).forEach(function (chip) {
      chip.addEventListener('click', function () {
        $all('.chip', host).forEach(function (c) {
          c.setAttribute('aria-pressed', c === chip ? 'true' : 'false');
        });
        if (typeof onChange === 'function') onChange(chip.getAttribute('data-filter') || 'all');
      });
    });
  };

  document.addEventListener('DOMContentLoaded', function () {
    window.wireMockActions();
  });
})();
