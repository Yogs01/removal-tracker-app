// Light / dark view toggle. Include in <head> so the saved theme applies before the page paints.
// The choice is saved per browser (localStorage 'theme'). Default: light.
(function () {
  var root = document.documentElement;
  try { if (localStorage.getItem('theme') === 'dark') root.setAttribute('data-theme', 'dark'); } catch (_) {}

  function isDark() { return root.getAttribute('data-theme') === 'dark'; }

  function chartTheme() {
    if (!window.Chart) return;
    Chart.defaults.color = isDark() ? '#9aa3b2' : '#718096';
    Chart.defaults.borderColor = isDark() ? '#262a33' : 'rgba(0,0,0,0.1)';
    Object.values(Chart.instances || {}).forEach(function (ch) { ch.update(); });
  }

  function syncButton() {
    var b = document.getElementById('themeToggle');
    if (!b) return;
    b.innerHTML = isDark() ? '☀️<span> Light view</span>' : '🌙<span> Dark view</span>';
    b.title = isDark() ? 'Switch to light view' : 'Switch to dark view';
  }

  window.toggleTheme = function () {
    if (isDark()) root.removeAttribute('data-theme'); else root.setAttribute('data-theme', 'dark');
    try { localStorage.setItem('theme', isDark() ? 'dark' : 'light'); } catch (_) {}
    syncButton();
    chartTheme();
  };

  document.addEventListener('DOMContentLoaded', function () {
    if (!document.getElementById('themeToggle')) {
      var b = document.createElement('button');
      b.id = 'themeToggle';
      b.type = 'button';
      b.className = 'theme-toggle';
      b.setAttribute('aria-label', 'Switch light or dark view');
      b.onclick = window.toggleTheme;
      var sidebar = document.querySelector('.sidebar');
      var navRight = document.querySelector('.nav-right');
      if (sidebar) { b.classList.add('theme-toggle-sidebar'); sidebar.appendChild(b); }
      else if (navRight) { navRight.insertBefore(b, navRight.firstChild); }
      else { b.classList.add('theme-toggle-float'); document.body.appendChild(b); }
    }
    syncButton();
    chartTheme();
  });
})();
