// Modo "ocultar valores": cobre todo valor em dinheiro que aparecer na tela, em qualquer parte do aplicativo.
(function (raiz) {
  const K = 'cs-notas-oculto', TAMPA = 'R$ ••••';
  // "R$ 1.234,56", "(1.234,56)", "-R$ 10" e números soltos com centavos.
  const DINHEIRO = /[-−(]?\s?R\$\s?[-−]?\d[\d.]*(?:,\d+)?\)?|[-−(]?\d[\d.]*,\d{2}(?!\d)\)?/g;
  const cobrir = (t) => t.replace(DINHEIRO, (m) => (/^\s/.test(m) ? ' ' : '') + (m.includes('R$') ? TAMPA : '••••'));
  if (typeof module !== 'undefined') { module.exports = { cobrir }; return; }

  const ligado = () => document.body.classList.contains('oculto');
  const texto = (n) => {
    const p = n.parentElement; if (!p || p.closest('textarea,script,style')) return;
    const novo = p.matches('.barras b') && n.data.trim() ? '••••' : cobrir(n.data);
    if (novo !== n.data) n.data = novo;
  };
  const rotulo = (x) => { for (const a of ['aria-label', 'title']) { const v = x.getAttribute(a); if (v) { const n = cobrir(v); if (n !== v) x.setAttribute(a, n); } } };
  function varrer(n) {
    if (n.nodeType === 3) return texto(n);
    if (n.nodeType !== 1) return;
    rotulo(n); n.querySelectorAll('[aria-label],[title]').forEach(rotulo);
    const w = document.createTreeWalker(n, NodeFilter.SHOW_TEXT); while (w.nextNode()) texto(w.currentNode);
  }
  // O navegador chama isto antes de desenhar, então o valor não chega a piscar na tela.
  const olho = new MutationObserver((l) => { for (const m of l) { if (m.type === 'characterData') texto(m.target); else m.addedNodes.forEach(varrer); } });
  function por(sim) {
    document.body.classList.toggle('oculto', sim);
    if (sim) { varrer(document.body); olho.observe(document.body, { childList: true, subtree: true, characterData: true }); } else olho.disconnect();
    try { localStorage.setItem(K, sim ? '1' : ''); } catch (e) { /* cheio */ }
  }
  let antes = ''; try { antes = localStorage.getItem(K); } catch (e) { /* bloqueado */ }
  if (antes) por(true);
  raiz.Oculto = { ligado, por };
})(typeof window !== 'undefined' ? window : globalThis);
