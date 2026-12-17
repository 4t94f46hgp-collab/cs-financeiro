// Resumo semanal: o que entrou, o que saiu, o que vence e o que a contabilidade mandou.
(function (raiz) {
  const P = typeof module !== 'undefined' ? require('../parse.js') : raiz.CSParse;
  const A = typeof module !== 'undefined' ? require('./agenda.js') : raiz.Agenda;
  const dia = (iso) => new Date(iso).toLocaleDateString('en-CA', { timeZone: 'America/Sao_Paulo' });
  const num = (s) => { s = String(s).replace(/[.,]$/, ''); return /,\d{1,2}$/.test(s) ? +s.replace(/\./g, '').replace(',', '.') : +s.replace(/,/g, ''); };
  const limpo = (t) => String(t || '').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ');
  const isoBR = (s) => { const m = /(\d{2})\/(\d{2})\/(\d{4})/.exec(s || ''); return m ? `${m[3]}-${m[2]}-${m[1]}` : null; };

  function relatorio(assunto, corpo, quando, link) {
    const c = /Relat[oó]rio Movo (\d{2})\/(\d{4})/i.exec(assunto || '');
    if (!c) return null;
    const t = limpo(corpo), g = (re) => { const m = re.exec(t); return m ? num(m[1]) : null; };
    const r = P.parseRelatorio(`${c[2]}-${c[1]}`, corpo, link);
    return {
      competencia: r.competencia, recebido: dia(quando), link, faturamento: r.faturamento, impostos: r.impostos,
      despesas: r.despesas, sobrou: r.sobrou, a_receber: r.a_receber,
      prolabore: g(/R\$\s*([\d.,]+)\s*(?:do seu pr[oó]-labore l[ií]quido|que j[aá] ca[ií]ram na sua conta como pr[oó]-labore)/i),
      dividendos: r.dividendos ?? g(/retirou\s*R\$\s*([\d.,]+)\s*como distribui[cç][aã]o de lucros/i),
    };
  }

  // Mensagem avulsa da contabilidade que traz uma conta a pagar (ex.: taxa da Prefeitura).
  function avulsa(assunto, corpo, quando, link, id) {
    const t = limpo(corpo), v = /R\$\s*([\d.,]+)/.exec(t), x = /Vencimento:?\s*(?:em\s*)?(\d{2}\/\d{2}\/\d{4})/i.exec(t);
    const nome = String(assunto || '').replace(/^.*?[–—]\s*/, '').trim() || 'Mensagem da contabilidade';
    return { id, documento: nome, recebido: dia(quando), link, valor: v && x ? num(v[1]) : null, vencimento: x ? isoBR(x[1]) : null };
  }

  // Escritório virtual: a fatura do mês vira conta a pagar; a nota fiscal, documento. O resto (lembretes, avisos) fica de fora.
  function escritorio(assunto, resumo, quando, link, id) {
    const t = String(resumo || '').replace(/\s+/g, ' '), base = { id, recebido: dia(quando), link, valor: null, vencimento: null };
    if (/nota fiscal est[aá] pronta/i.test(assunto || '')) {
      const u = /https:\/\/meres\.conexa\.app\/index\.php\?r=nfse\/imprimir&id=[a-f0-9]{16,64}/i.exec(t);
      return { ...base, documento: 'Nota fiscal da Mères (escritório)', url: u ? u[0] : null };
    }
    if (/fatura chegou/i.test(assunto || '')) {
      const v = /Total a pagar\s*(?:R\$\s*)?([\d.]*\d,\d{2})/i.exec(t), x = /Vencimento:\s*(\d{2}\/\d{2}\/\d{4})/i.exec(t);
      return { ...base, documento: 'Fatura da Mères (escritório)', valor: v ? num(v[1]) : null, vencimento: x ? isoBR(x[1]) : null, quem: /MERES/i, juros: true, site: 'Pagar no site' };
    }
    return null;
  }

  function obrigacoes(docs, avulsas, banco, hoje) {
    const lista = [], pagos = banco.filter((r) => r.tipo === 'Saída').map((r) => ({ ...r, usado: false }));
    for (const x of docs) {
      const das = x.documento === 'Guia do Simples (DAS)';
      if (x.competencia && (das || x.documento === 'DCTFWeb / guia do INSS')) {
        lista.push({ nome: das ? 'Simples Nacional (DAS)' : 'INSS do pró-labore (DCTFWeb)', competencia: x.competencia,
          quem: das ? /MINISTERIO DA FAZENDA|RECEITA FEDERAL|^DAS\b|SIMPLES NACIONAL/i : /MINISTERIO DA FAZENDA|RECEITA FEDERAL|\bDARF\b|DCTF|\bINSS\b/i,
          valor: x.valor, vencimento: x.vencimento, desde: x.recebido, link: x.link, email: x.id });
      }
    }
    for (const x of avulsas) if (x.valor && x.vencimento) lista.push({ nome: x.documento, valor: x.valor, vencimento: x.vencimento, desde: x.recebido, link: x.link, email: x.id, quem: x.quem, juros: x.juros, site: x.site });
    const vistos = new Set();
    for (const r of banco) {
      const id = r.contraparte + r.vencimento;
      if (r.tipo !== 'Boleto a vencer' || vistos.has(id)) continue;
      vistos.add(id);
      const primeiro = banco.filter((b) => b.tipo === r.tipo && b.contraparte + b.vencimento === id).map((b) => b.data).sort()[0];
      lista.push({ nome: 'Boleto ' + r.contraparte, quem: new RegExp(r.contraparte.split(/\s+/)[0].replace(/[^\p{L}\d]/gu, '.'), 'i'), email: r.id, site: 'Ver boleto', valor: r.valor, vencimento: r.vencimento, desde: primeiro, link: r.link });
    }
    const repetida = new Set();
    const unicas = lista.filter((o) => { const k = [o.nome, o.competencia, o.vencimento, o.valor].join('|'); return !repetida.has(k) && repetida.add(k); });
    for (const o of unicas.sort((a, b) => (a.valor == null) - (b.valor == null) || (a.desde < b.desde ? -1 : 1))) {
      const ini = A.somar(o.desde, -2), fim = A.somar(o.vencimento || o.desde, 60);
      const p = pagos.filter((x) => !x.usado && (!o.quem || o.quem.test(x.contraparte)) &&
        (o.valor == null || Math.abs(x.valor - o.valor) < 0.01 || (o.juros && x.valor > o.valor && x.valor <= o.valor * 1.1)) && x.data >= ini && x.data <= fim).sort((a, b) => (a.data < b.data ? -1 : 1))[0];
      if (p) { p.usado = true; o.pago_em = p.data; o.valor ??= p.valor; }
      o.atraso = p && o.vencimento && p.data > o.vencimento ? Math.round((new Date(p.data) - new Date(o.vencimento)) / 864e5) : 0;
      o.situacao = p ? 'pago' : !o.vencimento ? 'conferir' : o.vencimento < hoje ? 'vencido' : o.vencimento <= A.somar(hoje, 7) ? 'proximo' : 'futuro';
    }
    return unicas.sort((a, b) => ((a.vencimento || '9') < (b.vencimento || '9') ? -1 : 1));
  }

  function montar(d, ini, fim, hoje) {
    const na = (x) => x >= ini && x <= fim, soma = (l) => Math.round(l.reduce((s, r) => s + r.valor, 0) * 100) / 100;
    const mov = d.banco.filter((r) => r.tipo !== 'Boleto a vencer' && na(r.data));
    const entradas = mov.filter((r) => r.tipo === 'Entrada'), saidas = mov.filter((r) => r.tipo === 'Saída');
    const todas = obrigacoes(d.docs, d.avulsas, d.banco, hoje);
    const abertas = todas.filter((o) => o.situacao !== 'pago'), pagas = todas.filter((o) => o.pago_em && na(o.pago_em));
    const brl = (v) => v.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }), br = (s) => s.split('-').reverse().slice(0, 2).join('/');
    const de = (s) => abertas.filter((o) => o.situacao === s);
    const dizer = (o, verbo) => `${o.nome} de ${brl(o.valor)} ${verbo} dia ${br(o.vencimento)} e ainda está sem pagamento`;
    const titulo = de('vencido').length ? de('vencido').map((o) => dizer(o, 'venceu')).join('. ') + '.'
      : de('proximo').length ? de('proximo').map((o) => dizer(o, 'vence')).join('. ') + '.' : 'Nada vence nos próximos 7 dias.';
    const cert = Math.round((new Date('2027-09-30') - new Date(hoje)) / 864e5);
    return {
      titulo, alerta: de('vencido').length ? 'bad' : de('proximo').length ? 'warn' : 'ok', entradas, saidas,
      total_entradas: soma(entradas), total_saidas: soma(saidas), abertas, pagas,
      documentos: [...d.docs, ...d.avulsas].filter((x) => na(x.recebido)).sort((a, b) => (a.recebido < b.recebido ? 1 : -1)),
      relatorio: d.relatorios.find((r) => na(r.recebido)) || null, certificado: cert < 60 ? cert : null,
    };
  }
  const api = { montar, relatorio, avulsa, escritorio, obrigacoes };
  if (typeof module !== 'undefined') module.exports = api; else raiz.Resumo = api;
})(typeof window !== 'undefined' ? window : globalThis);
