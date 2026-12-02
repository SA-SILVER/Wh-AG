// "איפה הכסף" – puts the chosen design on before anything is drawn, so the app never flashes in another design.
// It reads only the name of the design, which is kept on this phone (settings › תצוגה › עיצוב). No data, nothing sent.
(function () {
  var BG = {today: '#FFFCF8', grid: '#FFFFFF', card: '#FFF9F2', garden: '#F7F5FF'};
  var t = 'today';
  try { t = localStorage.getItem('kesef-theme') || 'today'; } catch (e) {}
  if (!BG[t]) t = 'today';
  if (t !== 'today') document.documentElement.setAttribute('data-theme', t);
  var m = document.querySelector('meta[name="theme-color"]'); if (m) m.setAttribute('content', BG[t]);
})();
