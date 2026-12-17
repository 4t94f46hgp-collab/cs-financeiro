// Datas das notas recorrentes: dias úteis, feriados e próximas ocorrências. Datas sempre em AAAA-MM-DD.
(function (raiz) {
  const d = (s) => new Date(s + 'T12:00:00Z');
  const iso = (x) => x.toISOString().slice(0, 10);
  const somar = (s, n) => { const x = d(s); x.setUTCDate(x.getUTCDate() + n); return iso(x); };
  const hoje = () => new Date().toLocaleDateString('en-CA', { timeZone: 'America/Sao_Paulo' });
  const ultimoDia = (a, m) => new Date(Date.UTC(a, m, 0)).getUTCDate(); // m de 1 a 12
  const MESES = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
  const SEMANA = ['domingo', 'segunda', 'terça', 'quarta', 'quinta', 'sexta', 'sábado'];

  function pascoa(a) {
    const g = a % 19, c = Math.floor(a / 100), h = (c - Math.floor(c / 4) - Math.floor((8 * c + 13) / 25) + 19 * g + 15) % 30;
    const i = h - Math.floor(h / 28) * (1 - Math.floor(29 / (h + 1)) * Math.floor((21 - g) / 11));
    const l = i - ((a + Math.floor(a / 4) + i + 2 - c + Math.floor(c / 4)) % 7);
    const m = 3 + Math.floor((l + 40) / 44);
    return `${a}-${String(m).padStart(2, '0')}-${String(l + 28 - 31 * Math.floor(m / 4)).padStart(2, '0')}`;
  }
  // Nacionais, do estado e da cidade de São Paulo, mais Carnaval e Corpus Christi.
  const guardados = {};
  function feriados(a) {
    if (!guardados[a]) {
      const p = pascoa(a);
      guardados[a] = new Set(['01-01', '01-25', '04-21', '05-01', '07-09', '09-07', '10-12', '11-02', '11-15', '11-20', '12-25']
        .map((x) => `${a}-${x}`).concat([somar(p, -48), somar(p, -47), somar(p, -2), somar(p, 60)]));
    }
    return guardados[a];
  }
  const util = (s) => ![0, 6].includes(d(s).getUTCDay()) && !feriados(+s.slice(0, 4)).has(s);

  function ajustar(s, modo) {
    if (modo === 'antes') { do s = somar(s, -1); while (!util(s)); return s; }
    const passo = modo === 'util_depois' ? 1 : modo === 'util_antes' ? -1 : 0;
    while (passo && !util(s)) s = somar(s, passo);
    return s;
  }

  // Todas as ocorrências de uma recorrência até uma data (ou as primeiras "max").
  function ocorrencias(r, ate, max = 400) {
    const saida = [], cada = Math.max(1, parseInt(r.intervalo, 10) || 1);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(r.inicio || '')) return saida;
    const limite = [ate, r.fim].filter(Boolean).sort()[0];
    if (r.unidade === 'semana') {
      let s = r.inicio;
      while (d(s).getUTCDay() !== +r.dia_semana) s = somar(s, 1);
      for (let i = 0; i < max * 4 && saida.length < max; i++, s = somar(s, 7 * cada)) {
        const x = ajustar(s, r.ajuste);
        if (limite && x > limite) break;
        if (x >= r.inicio) saida.push(x);
      }
      return saida;
    }
    let [a, m] = r.inicio.split('-').map(Number);
    for (let i = 0; i < max + 2 && saida.length < max; i++) {
      const dia = Math.min(+r.dia || 1, ultimoDia(a, m));
      const x = ajustar(`${a}-${String(m).padStart(2, '0')}-${String(dia).padStart(2, '0')}`, r.ajuste);
      if (limite && x > limite) break;
      if (x >= r.inicio) saida.push(x);
      m += cada; a += Math.floor((m - 1) / 12); m = ((m - 1) % 12) + 1;
    }
    return saida;
  }
  const resolvida = (r, x) => !!(r.feitas && r.feitas[x]) || (r.puladas || []).includes(x);
  const pendentes = (r, h = hoje()) => (r.ativa ? ocorrencias(r, h).filter((x) => !resolvida(r, x)) : []);
  const proximas = (r, n = 5, h = hoje()) => (r.ativa ? ocorrencias(r, null).filter((x) => x > h && !resolvida(r, x)).slice(0, n) : []);

  function frase(r) {
    const n = Math.max(1, parseInt(r.intervalo, 10) || 1);
    if (r.unidade === 'semana') {
      const dia = SEMANA[+r.dia_semana] || '', todo = [0, 6].includes(+r.dia_semana) ? 'Todo' : 'Toda';
      return (n === 1 ? `${todo} ${dia}` : `A cada ${n} semanas, ${dia}`) +
        (r.ajuste === 'util_antes' ? ' (antes, se for feriado)' : r.ajuste === 'util_depois' ? ' (depois, se for feriado)' : '');
    }
    const quando = { antes: `no dia útil anterior ao dia ${r.dia}`, util_antes: `no dia ${r.dia} ou no dia útil anterior`,
      util_depois: `no dia ${r.dia} ou no dia útil seguinte` }[r.ajuste] || (+r.dia === 31 ? 'no último dia' : `no dia ${r.dia}`);
    return ({ 1: 'Todo mês', 12: 'Todo ano' }[n] || `A cada ${n} meses`) + `, ${quando}`;
  }

  // Troca {mes}, {ano}, {primeiro_dia}... pelos valores da data da nota.
  function preencher(txt, data) {
    const [a, m, x] = data.split('-'), ult = String(ultimoDia(+a, +m)).padStart(2, '0');
    const v = { mes: m, ano: a, dia: x, nome_do_mes: MESES[+m - 1], primeiro_dia: `01/${m}/${a}`, ultimo_dia: `${ult}/${m}/${a}`, data: `${x}/${m}/${a}` };
    return String(txt || '').replace(/\{(\w+)\}/g, (t, k) => v[k] ?? t);
  }

  const api = { hoje, somar, util, feriados, ajustar, ocorrencias, pendentes, proximas, frase, preencher, MESES, SEMANA, pascoa };
  if (typeof module !== 'undefined') module.exports = api; else raiz.Agenda = api;
})(typeof window !== 'undefined' ? window : globalThis);
