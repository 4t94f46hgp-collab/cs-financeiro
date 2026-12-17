// Código de barras de guias e boletos: acha no texto, confere os dígitos e lê o valor.
(function (raiz) {
  const mod10 = (s) => { let t = 0, p = 2; for (const c of [...s].reverse()) { const x = +c * p; t += x > 9 ? x - 9 : x; p = 3 - p; } return (10 - (t % 10)) % 10; };
  const resto11 = (s) => { let t = 0, p = 2; for (const c of [...s].reverse()) { t += +c * p; p = p === 9 ? 2 : p + 1; } return t % 11; };
  const dv11 = (s) => { const r = resto11(s); return r < 2 ? 0 : 11 - r; };
  // Guias de impostos e taxas: 4 blocos de 11 números + 1 dígito.
  function guia(blocos) {
    if (blocos[0][0] !== '8') return null;
    const id = blocos[0][2], dv = '67'.includes(id) ? mod10 : '89'.includes(id) ? dv11 : null;
    if (!dv || blocos.some((b) => dv(b.slice(0, 11)) !== +b[11])) return null;
    const barra = blocos.map((b) => b.slice(0, 11)).join('');
    if (dv(barra.slice(0, 3) + barra.slice(4)) !== +barra[3]) return null;
    return { linha: blocos.join(''), mostrar: blocos.map((b) => `${b.slice(0, 11)}-${b[11]}`).join(' '), valor: '68'.includes(id) ? +barra.slice(4, 15) / 100 : null };
  }
  // Boletos de banco: 47 números.
  function boleto(n) {
    const c = [n.slice(0, 10), n.slice(10, 21), n.slice(21, 32)];
    if (n.length !== 47 || c.some((x) => mod10(x.slice(0, -1)) !== +x.slice(-1))) return null;
    const r = resto11(n.slice(0, 4) + n.slice(33) + n.slice(4, 9) + n.slice(10, 20) + n.slice(21, 31));
    if ((r < 2 || r === 10 ? 1 : 11 - r) !== +n[32]) return null;
    return { linha: n, mostrar: `${n.slice(0, 5)}.${n.slice(5, 10)} ${n.slice(10, 15)}.${n.slice(15, 21)} ${n.slice(21, 26)}.${n.slice(26, 32)} ${n[32]} ${n.slice(33)}`, valor: +n.slice(37) / 100 || null };
  }
  // Devolve o código só quando existe um único código válido no texto.
  function achar(texto) {
    const t = String(texto || '').replace(/\s+/g, ' '), ok = new Map();
    for (const m of t.matchAll(/(?<!\d)(?=(8\d{10}) ?-? ?(\d) (\d{11}) ?-? ?(\d) (\d{11}) ?-? ?(\d) (\d{11}) ?-? ?(\d)(?!\d))/g)) { const x = guia([m[1] + m[2], m[3] + m[4], m[5] + m[6], m[7] + m[8]]); if (x) ok.set(x.linha, x); }
    for (const m of t.matchAll(/(?<!\d)\d{5}\.?\d{5} \d{5}\.?\d{6} \d{5}\.?\d{6} \d \d{14}(?!\d)/g)) { const x = boleto(m[0].replace(/\D/g, '')); if (x) ok.set(x.linha, x); }
    return ok.size === 1 ? [...ok.values()][0] : null;
  }
  function vencimento(texto) {
    const m = /Pagar at[eé]:?\s*(\d{2})\/(\d{2})\/(\d{4})/i.exec(texto) || /\bAT[EÉ]\s+(\d{2})\/(\d{2})\/(\d{4})/.exec(texto);
    return m ? `${m[3]}-${m[2]}-${m[1]}` : null;
  }
  const api = { achar, vencimento, mod10, dv11 };
  if (typeof module !== 'undefined') module.exports = api; else raiz.Codigo = api;
})(typeof window !== 'undefined' ? window : globalThis);
