/* Shared chart styling (visual only - never touches the data).
   - one series  -> one colour (blue)
   - several     -> fixed colour order, the same in every app
   - ordered categories (age buckets) -> one blue ramp, light to dark
   - thin rounded bars, 2px lines, hairline grid, light and dark steps
   A chart can opt out with options.plugins.uiTheme = { mode: 'keep' }
   or ask for the ramp with { mode: 'ordinal' }. */
(function () {
  if (!window.Chart) return;
  var LIGHT = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'];
  var DARK  = ['#338ced', '#e76624', '#00a888', '#d28e05', '#e24d8b', '#0aac23', '#9887ef', '#eb6263'];
  var RAMP_L = ['#9dc8f7', '#6aabf1', '#338ced', '#2370cd', '#1757ac', '#0e3d7e'];
  var RAMP_D = ['#1757ac', '#2370cd', '#338ced', '#519ced', '#84b9f3', '#cce3fd'];
  function isDark() { return document.documentElement.getAttribute('data-theme') === 'dark'; }
  function pick(ramp, i, n) { return ramp[n <= 1 ? 2 : Math.round(i * (ramp.length - 1) / (n - 1))]; }
  function alpha(hex, a) { var n = parseInt(hex.slice(1), 16);
    return 'rgba(' + (n >> 16 & 255) + ',' + (n >> 8 & 255) + ',' + (n & 255) + ',' + a + ')'; }

  var d = Chart.defaults;
  d.font.family = '"Inter", system-ui, -apple-system, "Segoe UI", Roboto, sans-serif';
  d.font.size = 11;
  d.plugins.legend.labels.usePointStyle = true;
  d.plugins.legend.labels.pointStyle = 'rectRounded';
  d.plugins.legend.labels.boxWidth = 8; d.plugins.legend.labels.boxHeight = 8;
  d.plugins.tooltip.padding = 10; d.plugins.tooltip.cornerRadius = 6;
  d.plugins.tooltip.boxPadding = 4; d.plugins.tooltip.usePointStyle = true;
  d.interaction.mode = 'index'; d.interaction.intersect = false;

  Chart.register({
    id: 'uiTheme',
    beforeUpdate: function (c) {
      var opt = (c.config.options && c.config.options.plugins && c.config.options.plugins.uiTheme) || {};
      var dark = isDark(), P = dark ? DARK : LIGHT, R = dark ? RAMP_D : RAMP_L;
      var surface = dark ? '#191919' : '#ffffff';
      var grid = dark ? '#2a2a2a' : '#ececec', axis = dark ? '#474747' : '#c2c2c2';
      var ink2 = dark ? '#9c9c9c' : '#666666';
      var type = c.config.type, sets = c.data.datasets || [];

      if (opt.mode === 'keep' && (type === 'doughnut' || type === 'pie'))
        sets.forEach(function (s) { s.borderColor = surface; s.borderWidth = 2; });
      if (opt.mode !== 'keep') {
        if (type === 'doughnut' || type === 'pie') {
          sets.forEach(function (s) {
            var n = (s.data || []).length;
            s.backgroundColor = (s.data || []).map(function (_, i) { return opt.mode === 'ordinal' ? pick(R, i, n) : P[i % 8]; });
            s.borderColor = surface; s.borderWidth = 2; s.hoverOffset = 4;
          });
        } else {
          sets.forEach(function (s, i) {
            var t = s.type || type, col = P[i % 8];
            if (opt.mode === 'ordinal') col = sets.length > 1 ? pick(R, i, sets.length) : null;
            if (t === 'line') {
              s.borderColor = col; s.pointBackgroundColor = col; s.pointBorderColor = col;
              s.backgroundColor = s.fill ? alpha(col, .12) : col;
              s.borderWidth = 2; s.pointRadius = 0; s.pointHoverRadius = 4; s.borderDash = [];
            } else {
              s.backgroundColor = col || (s.data || []).map(function (_, k) { return pick(R, k, s.data.length); });
              s.borderWidth = 0; s.borderRadius = 4; s.maxBarThickness = 32;
              s.borderSkipped = c.config.options && c.config.options.scales && c.config.options.scales.x && c.config.options.scales.x.stacked ? false : 'start';
            }
          });
        }
      }
      var o = c.config.options || (c.config.options = {});
      var cat = o.indexAxis === 'y' ? 'y' : 'x';
      if (type !== 'doughnut' && type !== 'pie') {
        o.scales = o.scales || {};
        if (!o.scales.x) o.scales.x = {};
        if (!o.scales.y) o.scales.y = {};
      }
      Object.keys(o.scales || {}).forEach(function (k) {
        var sc = o.scales[k];
        sc.grid = sc.grid || {}; sc.border = sc.border || {}; sc.ticks = sc.ticks || {};
        sc.grid.color = grid; sc.grid.tickColor = 'transparent';
        sc.border.color = axis; sc.border.dash = [];
        sc.ticks.color = ink2;
        if (sc.title) sc.title.color = ink2;
        if (k === cat) sc.grid.display = false;
      });
      o.plugins = o.plugins || {}; o.plugins.legend = o.plugins.legend || {};
      o.plugins.legend.labels = o.plugins.legend.labels || {};
      o.plugins.legend.labels.color = ink2;
    }
  });
})();
