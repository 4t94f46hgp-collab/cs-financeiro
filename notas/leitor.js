// Lê e mostra PDFs dentro do aplicativo (PDF.js, guardado em pdf/).
(function () {
  let lib;
  const url = (x) => new URL(x, document.baseURI).href;
  const carregar = () => (lib ||= import(url('pdf/pdf.min.mjs')).then((m) => { m.GlobalWorkerOptions.workerSrc = url('pdf/pdf.worker.min.mjs'); return m; })
    .catch(() => { lib = null; throw new Error('Não consegui abrir o visualizador. Confira a internet e tente de novo.'); }));
  const abrir = async (blob) => (await carregar()).getDocument({ data: new Uint8Array(await blob.arrayBuffer()), standardFontDataUrl: url('pdf/fontes/') }).promise;
  async function texto(blob) {
    const d = await abrir(blob);
    try {
      let t = '';
      for (let i = 1; i <= Math.min(d.numPages, 5); i++) t += (await (await d.getPage(i)).getTextContent()).items.map((x) => x.str).join(' ') + '\n';
      return t;
    } finally { d.loadingTask.destroy(); }
  }
  // Texto linha a linha, com a posição: as tabelas dos relatórios dependem da ordem das colunas.
  async function linhas(blob) {
    const d = await abrir(blob), saida = [];
    try {
      for (let i = 1; i <= d.numPages; i++) {
        const l = [];
        for (const x of (await (await d.getPage(i)).getTextContent()).items) {
          if (!x.str || !x.str.trim()) continue;
          const px = x.transform[4], py = x.transform[5]; let a = l.find((o) => Math.abs(o.y - py) < 2.5);
          if (!a) l.push((a = { y: py, p: [] })); a.p.push([px, x.str.trim()]);
        }
        for (const a of l.sort((m, n) => n.y - m.y)) { a.p.sort((m, n) => m[0] - n[0]); saida.push({ x: a.p[0][0], t: a.p.map((z) => z[1]).join(' ').replace(/\s+/g, ' ') }); }
      }
      return saida;
    } finally { d.loadingTask.destroy(); }
  }
  async function desenhar(blob, alvo) {
    const d = await abrir(blob);
    try {
      const folhas = document.createDocumentFragment();
      for (let i = 1; i <= d.numPages && alvo.isConnected; i++) {
        const p = await d.getPage(i), base = p.getViewport({ scale: 1 }), c = document.createElement('canvas');
        const vp = p.getViewport({ scale: Math.min(4, (Math.max(alvo.clientWidth, 700) * Math.min(devicePixelRatio || 1, 2) * 1.3) / base.width) });
        c.width = vp.width; c.height = vp.height; c.setAttribute('role', 'img'); c.setAttribute('aria-label', `Página ${i} de ${d.numPages}`);
        await p.render({ canvas: c, viewport: vp }).promise;
        folhas.append(c);
      }
      alvo.replaceChildren(folhas);
    } finally { d.loadingTask.destroy(); }
  }
  window.Leitor = { texto, linhas, desenhar };
})();
