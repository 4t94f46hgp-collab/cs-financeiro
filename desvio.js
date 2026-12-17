// O login da Microsoft volta sempre para esta página. Se quem pediu foi o CS Notas, devolve para lá.
(function () {
  try {
    const q = new URLSearchParams(location.search), p = JSON.parse(localStorage.getItem('cs-notas-pkce'));
    if (p && q.get('state') && p.state === q.get('state')) { window.CS_DESVIO = true; location.replace('notas/' + location.search); }
  } catch (e) { /* segue normal */ }
})();
