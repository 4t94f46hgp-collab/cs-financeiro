// DRE, balanço e plano de contas, lidos dos PDFs mensais da contabilidade (Omie).
(function (raiz) {
  const V = '\\(?-?\\d[\\d.]*,\\d{2}\\)?';
  const num = (t) => { const n = +t.replace(/[^\d,]/g, '').replace(',', '.'); return n && /^\(|^-/.test(t) ? -n : n; };
  const cent = (n) => Math.round(n * 100) / 100 || 0, igual = (a, b) => Math.abs(a - b) < 0.01;
  const periodo = (linhas) => { for (const l of linhas) { const m = /De \d{2}\/(\d{2})\/(\d{4}) at[ée] \d{2}\/(\d{2})\/(\d{4})/.exec(l.t); if (m) return { mes: `${m[4]}-${m[3]}`, unico: m[1] === m[3] && m[2] === m[4] }; } return null; };
  const nivel = (c) => c.split('.').length;

  // Cada linha chega como { x, t }: posição na página e texto.
  function balancete(linhas) {
    const p = periodo(linhas), re = new RegExp(`^(\\d+(?:\\.\\d+)*)\\s+(.+?)\\s+(${V})\\s+(${V})\\s+(${V})\\s+(${V})$`), contas = [], resumo = {};
    if (!p || !linhas.some((l) => /BALANCETE/i.test(l.t))) return null;
    for (const { t } of linhas) {
      const m = re.exec(t);
      if (m) { contas.push({ codigo: m[1], nome: m[2].trim(), anterior: num(m[3]), debito: num(m[4]), credito: num(m[5]), saldo: num(m[6]) }); continue; }
      const r = new RegExp(`^(Resultado do (?:per[íi]odo|m[êe]s))\\s+(${V})$`, 'i').exec(t);
      if (r) resumo[/m[êe]s$/i.test(r[1]) ? 'mes' : 'periodo'] = num(r[2]);
    }
    if (!contas.length) return null;
    for (const c of contas) c.analitica = !contas.some((o) => o.codigo.startsWith(c.codigo + '.'));
    // As contas de baixo têm que somar a de cima; se não somarem, alguma linha não foi lida.
    const completo = contas.filter((c) => nivel(c.codigo) === 1).every((c) => ['saldo', 'debito', 'credito'].every((k) => igual(c[k], contas.filter((o) => o.analitica && (o === c || o.codigo.startsWith(c.codigo + '.'))).reduce((s, o) => s + o[k], 0))));
    const resultado = cent(contas.filter((c) => nivel(c.codigo) === 1 && !/^[12]$/.test(c.codigo)).reduce((s, c) => s + c.saldo, 0));
    return { mes: p.mes, contas, resumo, resultado, completo };
  }

  function dre(linhas) {
    const p = periodo(linhas);
    if (!p || !linhas.some((l) => /DEMONSTRA[ÇC][ÃA]O DO RESULTADO/i.test(l.t))) return null;
    const re = new RegExp(`^(.+?)\\s+(${V})\\s*([CD])$`), itens = [];
    for (const { x, t } of linhas) { const m = re.exec(t); if (m) itens.push({ x, nome: m[1].trim().replace(/^Resultando/, 'Resultado'), valor: m[3] === 'D' ? -Math.abs(num(m[2])) : num(m[2]) }); }
    const base = Math.min(...itens.map((i) => i.x));
    for (const i of itens) { i.filho = i.x > base + 3; i.total = /^\(=\)|^Resultado/.test(i.nome); delete i.x; }
    const acha = (r) => (itens.find((i) => r.test(i.nome)) || { valor: 0 }).valor;
    return { mes: p.mes, unico: p.unico, itens, receita: acha(/^Receita Operacional$/i), lucro: acha(/Lucro L[íi]quido|Preju[íi]zo L[íi]quido|L[íi]quido do Exerc/i) };
  }

  // Junta as linhas de vários meses, mantendo a ordem do documento.
  function tabelaDre(porMes, meses) {
    const ls = [];
    for (const m of meses) { let pos = -1; for (const i of (porMes[m] || { itens: [] }).itens) {
      const k = (i.filho ? '>' : '') + i.nome; let n = ls.findIndex((l, j) => l.k === k && j > pos);
      if (n < 0) { n = pos + 1; ls.splice(n, 0, { k, nome: i.nome, filho: i.filho, total: i.total, v: {} }); }
      ls[n].v[m] = i.valor; pos = n;
    } }
    for (const l of ls) l.soma = cent(meses.reduce((s, m) => s + (l.v[m] || 0), 0));
    return ls;
  }

  const ordem = (a, b) => { const x = a.codigo.split('.'), y = b.codigo.split('.'); for (let i = 0; i < Math.min(x.length, y.length); i++) if (x[i] !== y[i]) return x[i] < y[i] ? -1 : 1; return x.length - y.length; };
  function plano(porMes, meses) {
    const por = {};
    for (const m of meses) for (const c of (porMes[m] || { contas: [] }).contas) { const o = (por[c.codigo] ||= { codigo: c.codigo, nivel: nivel(c.codigo), meses: {} }); o.nome = c.nome; o.meses[m] = c; }
    const l = Object.values(por).sort(ordem);
    for (const c of l) c.analitica = !l.some((o) => o.codigo.startsWith(c.codigo + '.'));
    return l;
  }

  // Balanço: ativo de um lado; passivo e patrimônio do outro, com o resultado que o balancete ainda mostra separado.
  function balanco(porMes, meses) {
    const l = plano(porMes, meses), val = (c, m) => (c.meses[m] ? c.meses[m].saldo : 0);
    const lin = (c, extra = {}) => ({ nome: c.nome, nivel: Math.min(c.nivel, 4), v: Object.fromEntries(meses.map((m) => [m, val(c, m)])), ...extra });
    const pl = l.find((c) => c.nivel === 2 && c.codigo.startsWith('2.') && /patrim[oô]nio l[ií]quido/i.test(c.nome)), res = Object.fromEntries(meses.map((m) => [m, porMes[m] ? porMes[m].resultado : 0]));
    const lado = (raizCod) => {
      const saida = [];
      for (const c of l) {
        if (!(c.codigo === raizCod || c.codigo.startsWith(raizCod + '.')) || (c.nivel > 3 && !c.analitica)) continue;
        const pai = l.find((o) => o.nivel === 3 && c.codigo.startsWith(o.codigo + '.'));
        if (c.nivel > 3 && pai && pai.nome === c.nome) continue;
        saida.push(lin(c, { cod: c.codigo }));
      }
      return saida;
    };
    const ativo = lado('1'), passivo = lado('2'), somar = (x) => { for (const m of meses) x.v[m] = cent(x.v[m] + res[m]); };
    if (passivo[0]) { passivo[0].nome = 'Passivo e patrimônio líquido'; somar(passivo[0]); }
    const r = { nome: 'Resultado acumulado', nivel: 3, calculado: true, v: { ...res } };
    if (pl) { const i = passivo.findIndex((x) => x.cod === pl.codigo); somar(passivo[i]); } else passivo.push({ nome: 'Patrimônio líquido', nivel: 2, v: { ...res } });
    const i = pl ? passivo.findLastIndex((x) => x.cod && (x.cod === pl.codigo || x.cod.startsWith(pl.codigo + '.'))) : passivo.length - 1;
    passivo.splice(i + 1, 0, r);
    const limpa = (x) => x.filter((c) => c.nivel < 2 || meses.some((m) => !igual(c.v[m], 0)));
    return { ativo: limpa(ativo), passivo: limpa(passivo), patrimonio: pl ? Object.fromEntries(meses.map((m) => [m, cent(val(pl, m) + res[m])])) : res };
  }

  // Confere um mês: balanço fechado, balancete lido por inteiro e lucro igual nos dois documentos.
  function conferir(b, d) {
    const f = [];
    if (b) {
      const t = (c) => (b.contas.find((x) => x.codigo === c) || { saldo: 0 }).saldo;
      if (!b.completo) f.push('há contas do balancete que não somam');
      if (!igual(t('1'), t('2') + b.resultado)) f.push('o ativo não bate com o passivo');
      if (d && d.unico && b.resumo.mes != null && !igual(d.lucro, b.resumo.mes)) f.push('o lucro da DRE é diferente do balancete');
    }
    return f;
  }
  const api = { balancete, dre, tabelaDre, balanco, plano, conferir };
  if (typeof module !== 'undefined') module.exports = api; else raiz.Contabil = api;
})(typeof window !== 'undefined' ? window : globalThis);
