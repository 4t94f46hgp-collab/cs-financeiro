// node --test testes/   (dados inventados)
const test = require('node:test'), assert = require('node:assert');
const A = require('../notas/agenda.js'), R = require('../notas/resumo.js'), P = require('../parse.js');

test('feriados e dia útil anterior ao dia 20', () => {
  assert.equal(A.pascoa(2027), '2027-03-28');
  assert.equal(A.util('2027-02-09'), false); // Carnaval
  const r = { unidade: 'mes', intervalo: 1, dia: 20, ajuste: 'antes', inicio: '2027-01-01', ativa: true };
  assert.deepEqual(A.ocorrencias(r, '2027-06-30'), ['2027-01-19', '2027-02-19', '2027-03-19', '2027-04-19', '2027-05-19', '2027-06-18']);
  assert.equal(A.frase(r), 'Todo mês, no dia útil anterior ao dia 20');
});
test('último dia, intervalos, semana, pular e fim', () => {
  const b = { inicio: '2027-01-01', ativa: true };
  assert.deepEqual(A.ocorrencias({ ...b, unidade: 'mes', intervalo: 1, dia: 31, ajuste: 'exato' }, '2027-03-31'), ['2027-01-31', '2027-02-28', '2027-03-31']);
  assert.deepEqual(A.ocorrencias({ ...b, unidade: 'mes', intervalo: 3, dia: 5, ajuste: 'exato', inicio: '2026-11-10', fim: '2027-06-01' }), ['2027-02-05', '2027-05-05']);
  const s = { ...b, unidade: 'semana', intervalo: 2, dia_semana: 5, ajuste: 'util_antes' };
  assert.deepEqual(A.ocorrencias(s, '2027-02-01'), ['2027-01-15', '2027-01-29']);
  assert.deepEqual(A.pendentes({ ...s, inicio: '2027-01-02', feitas: { '2027-01-08': 'x' }, puladas: ['2027-01-22'] }, '2027-02-05'), ['2027-02-05']);
  assert.deepEqual(A.pendentes({ ...s, ativa: false }, '2027-02-05'), []);
});
test('textos com a data', () => {
  assert.equal(A.preencher('NF {mes}/{ano} de {nome_do_mes} {x}, até {ultimo_dia}', '2027-02-19'), 'NF 02/2027 de fevereiro {x}, até 28/02/2027');
});

const m = (subject, bodyPreview, receivedDateTime) => ({ id: subject + receivedDateTime, subject, bodyPreview, receivedDateTime, webLink: null });
const banco = P.parseBanco([
  m('Sua transferência Pix foi realizada com sucesso!', 'ESCRITORIO CONTABIL LTDA - R$ 100,00\r\n\r\nTransferência', '2026-12-14T15:00:00Z'),
  m('Você tem um boleto de cobrança de Escritorio Contabil para 10/12/2026', 'boleto no valor de R$ 100,00 irá vencer', '2026-12-08T10:00:00Z'),
  m('Você tem um boleto de cobrança de Escritorio Contabil para 10/12/2026', 'boleto no valor de R$ 100,00 irá vencer', '2026-12-03T10:00:00Z'),
  m('Você recebeu uma transferência Pix!', 'recebeu uma transferência Pix no valor de R$ 5000,00 de CLIENTE SA.', '2026-12-12T01:00:00Z'),
]);
const docs = P.parseContabil([
  m('Guia do Simples Nacional de 11/2026', 'com vencimento em 21/12/2026 no valor de R$ 300,00, o relatório', '2026-12-02T23:00:00Z'),
  m('DCTF Web - Mensal de 11/2026', 'Segue', '2026-11-30T06:00:00Z'),
]);
test('resumo da semana', () => {
  const avulsas = [R.avulsa('Empresa – Taxa da Prefeitura', '<div>TFE: R$ 50,35</div><div>Vencimento: 11/01/2027</div>', '2026-12-12T01:19:00Z', null)];
  const r = R.montar({ banco, docs, avulsas, relatorios: [] }, '2026-12-11', '2026-12-17', '2026-12-17');
  assert.equal(r.titulo.replace(/\s/g, ' '), 'Simples Nacional (DAS) de R$ 300,00 vence dia 21/12 e ainda está sem pagamento.');
  assert.equal(r.total_entradas, 5000); assert.equal(r.total_saidas, 100);
  assert.deepEqual(r.pagas.map((o) => [o.nome, o.atraso]), [['Boleto Escritorio Contabil', 4]]);
  assert.deepEqual(r.abertas.map((o) => o.situacao).sort(), ['conferir', 'futuro', 'proximo']);
  assert.deepEqual(r.documentos.map((x) => x.documento), ['Taxa da Prefeitura']);
});
test('relatório com os dois textos que a contabilidade já usou', () => {
  const a = R.relatorio('Relatório Movo 11/2026 - X', '<b>SOBROU NO SEU BOLSO ESTE MÊS</b> R$ 900,10 Sendo <b>R$ 100,00</b> que já caíram na sua conta como pró-labore. <b>ENTROU NO MÊS</b><br/>R$ 1.000,00 IMPOSTOS R$ 70,00 DESPESAS R$ 29,90 você retirou <strong>R$ 800,00</strong> como distribuição de lucros', '2026-12-02T23:36:00Z');
  assert.deepEqual([a.faturamento, a.impostos, a.sobrou, a.prolabore, a.dividendos], [1000, 70, 900.1, 100, 800]);
  assert.equal(R.relatorio('Outro assunto', '', '2026-12-02T23:36:00Z'), null);
});

const C = require('../notas/codigo.js');
test('código de guia: acha, confere e recusa o que não bate', () => {
  const b = ['85870000001', '00000385260', '52071626334', '38077844828'].join('');
  const c = (b.slice(0, 3) + C.dv11(b.slice(0, 3) + b.slice(4)) + b.slice(4)).match(/\d{11}/g).map((x) => `${x}-${C.dv11(x)}`).join('  ');
  const r = C.achar(`Documento 100000000017 ${c} AUTENTICAÇÃO 100000000017 ${c} CNPJ`);
  assert.equal(r.linha.length, 48); assert.equal(r.valor, 100);
  assert.equal(C.achar(c.replace('38077844828', '38077844829')), null);
  assert.equal(C.vencimento('Pagar até: 18/12/2026'), '2026-12-18');
  assert.equal(C.achar('nada aqui'), null);
});
test('pagamentos de guia com o nome que o banco usa', () => {
  const b = P.parseBanco([
    m('Seu pagamento foi confirmado!', 'O seu pagamento da empresa X para Das - Simples Nacional no valor de R$ 300,00 foi efetuado', '2026-12-17T11:49:59Z'),
    m('Seu pagamento foi confirmado!', 'O seu pagamento da empresa X para Darf/darf-simples 0385 no valor de R$ 50,00 foi efetuado', '2026-12-17T11:49:41Z'),
    m('Sua transferência Pix foi realizada com sucesso!', 'CASA DAS FLORES - R$ 300,00\r\n', '2026-12-16T11:49:41Z')]);
  assert.deepEqual(b.map((x) => x.categoria).sort(), ['Impostos', 'Impostos', 'Outras despesas']);
  const r = R.montar({ banco: b, docs, avulsas: [], relatorios: [] }, '2026-12-11', '2026-12-17', '2026-12-17');
  assert.deepEqual(r.abertas, []); assert.deepEqual(r.pagas.map((o) => o.pago_em), ['2026-12-17', '2026-12-17']);
  assert.deepEqual(P.obrigacoes(docs, b, '2026-12-17').map((o) => o.situacao), ['Pago', 'Pago']);
});
test('escritório: fatura paga com juros e nota fiscal', () => {
  const f = R.escritorio('X - Sua fatura chegou', 'Total a pagar\r\n\r\n59,00\r\n\r\nVencimento: 28/11/2026\r\n', '2026-11-13T14:59:03Z', null, 'f');
  assert.deepEqual([f.valor, f.vencimento], [59, '2026-11-28']);
  const n = R.escritorio('Sua nota fiscal está pronta - Y', 'Link para visualizar: https://meres.conexa.app/index.php?r=nfse/imprimir&id=0123456789abcdef0123456789abcdef\r\n', '2026-12-11T09:58:01Z', null, 'n');
  assert.ok(n.url.endsWith('0123456789abcdef0123456789abcdef'));
  assert.equal(R.escritorio('Sua nota fiscal está pronta', 'https://outro.site/index.php?r=nfse/imprimir&id=0123456789abcdef', '2026-12-11T09:58:01Z').url, null);
  assert.equal(R.escritorio('Sua fatura vence em 3 dias', '59,00', '2026-11-25T09:58:01Z'), null);
  const b = P.parseBanco([m('Sua transferência Pix foi realizada com sucesso!', 'MERES ESCRITORIOS LTDA - R$ 60,34\r\n', '2026-12-08T18:00:00Z')]);
  const o = R.obrigacoes([], [f, n], b, '2026-12-17');
  assert.deepEqual(o.map((x) => [x.situacao, x.atraso]), [['pago', 10]]);
  assert.deepEqual(R.montar({ banco: b, docs: [], avulsas: [f, n], relatorios: [] }, '2026-12-11', '2026-12-17', '2026-12-17').documentos.map((x) => x.documento), ['Nota fiscal da Mères (escritório)']);
});

// Contábil, com uma empresa inventada.
const Ct = require('../notas/contabil.js');
const L = (s) => s.trim().split('\n').map((l) => ({ x: l.search(/\S/), t: l.trim() }));
const BAL = L(`BALANCETE CONTÁBIL
De 01/03/2030 até 31/03/2030
1 Ativo 100,00 900,00 100,00 900,00
1.1 Circulante 100,00 900,00 100,00 900,00
1.1.01 Disponível 100,00 900,00 100,00 900,00
1.1.01.005 Bancos - Conta Corrente 100,00 900,00 100,00 900,00
1.1.01.005.009 Banco 24 Horas 100,00 900,00 100,00 900,00
2 Passivo 100,00 50,00 0,00 50,00
2.1 Passivo Circulante (0,00) 0,00 0,00 (0,00)
2.3 Patrimônio Líquido 100,00 50,00 0,00 50,00
2.3.01 Capital Social 100,00 0,00 0,00 100,00
2.3.01.001 Capital Social 100,00 0,00 0,00 100,00
2.3.02 Reservas (0,00) 50,00 0,00 (50,00)
2.3.02.004 Dividendos (0,00) 50,00 0,00 (50,00)
3 Receitas (0,00) 0,00 900,00 900,00
5 Despesas (0,00) 50,00 0,00 (50,00)
Resultado do período 850,00
Resultado do mês 850,00`);
const DRE = L(`DEMONSTRAÇÃO DO RESULTADO DO EXERCÍCIO
De 01/03/2030 até 31/03/2030
Receita Operacional 900,00 C
     Venda de Serviços 900,00 C
(+/-) Despesas Operacionais 50,00 D
Resultando Antes da CSLL e IRPJ 850,00 C
(=) Lucro Líquido do Exercício 850,00 C`);
test('balancete vira balanço fechado', () => {
  const b = Ct.balancete(BAL), p = Ct.balanco({ '2030-03': b }, ['2030-03']), v = (l, n) => l.find((x) => x.nome === n).v['2030-03'];
  assert.equal(b.mes, '2030-03'); assert.equal(b.completo, true); assert.equal(b.resultado, 850); assert.equal(b.contas.find((c) => c.codigo === '1.1.01.005.009').nome, 'Banco 24 Horas');
  assert.equal(v(p.ativo, 'Ativo'), 900); assert.equal(v(p.passivo, 'Passivo e patrimônio líquido'), 900); assert.equal(p.patrimonio['2030-03'], 900);
  assert.deepEqual(p.passivo.map((x) => x.nome), ['Passivo e patrimônio líquido', 'Patrimônio Líquido', 'Capital Social', 'Reservas', 'Dividendos', 'Resultado acumulado']);
  assert.deepEqual(Ct.conferir(b, Ct.dre(DRE)), []);
  assert.deepEqual(Ct.conferir(Ct.balancete(BAL.filter((l) => !l.t.startsWith('1.1.01.005.009') && !l.t.startsWith('2.3.02'))), null), ['há contas do balancete que não somam']);
  assert.deepEqual(Ct.conferir(b, { ...Ct.dre(DRE), lucro: 1 }), ['o lucro da DRE é diferente do balancete']);
});
test('DRE de vários meses', () => {
  const d = Ct.dre(DRE), v = { ...d, itens: [{ nome: 'Receita Operacional', valor: 100 }, { nome: '(-) Deduções', valor: -10 }, { nome: '(=) Lucro Líquido do Exercício', valor: 90, total: true }] };
  assert.equal(d.receita, 900); assert.equal(d.lucro, 850); assert.equal(d.itens[1].filho, true); assert.equal(d.itens[2].valor, -50); assert.equal(d.itens[3].nome, 'Resultado Antes da CSLL e IRPJ');
  const t = Ct.tabelaDre({ a: d, b: v, c: Ct.dre(DRE.slice(0, 2)) }, ['c', 'a', 'b']);
  assert.equal(t.filter((l) => l.nome.includes('Lucro')).length, 1); assert.equal(t.at(-1).soma, 940); assert.equal(Ct.dre(BAL), null); assert.equal(Ct.balancete(DRE), null);
});
test('pedidos ao Outlook em fila, com nova tentativa', async () => {
  const vm = require('node:vm'), fs = require('node:fs'), path = require('node:path');
  let juntos = 0, pico = 0, recusas = 2, n = 0;
  const guardado = { acesso: 'x', ate: Date.now() + 9e6, conta: 'a@b.c' };
  const ctx = { console, URL, URLSearchParams, Blob, Uint8Array, atob, Date, Math, Promise, setTimeout: (f) => setTimeout(f, 1), location: { origin: 'https://x', pathname: '/', search: '' }, window: { CS_CONFIG: { CLIENT_ID: 'c' } },
    localStorage: { getItem: () => JSON.stringify(guardado), setItem() {}, removeItem() {} }, sessionStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    fetch: async () => { n++; pico = Math.max(pico, ++juntos); await new Promise((r) => setTimeout(r, 3)); juntos--; if (recusas-- > 0) return { ok: false, status: 429, headers: new Map(), json: async () => ({}) }; return { ok: true, status: 200, json: async () => ({ value: [] }) }; } };
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, '../notas/outlook.js'), 'utf8'), ctx);
  const r = await Promise.all(Array.from({ length: 12 }, (_, i) => ctx.window.Outlook.anexos('m' + i)));
  assert.equal(r.length, 12); assert.equal(pico, 3); assert.equal(n, 14);
});

test('ocultar valores', () => {
  const { cobrir } = require('../notas/oculto.js');
  assert.equal(cobrir('DAS de R$ 1.518,00 vence dia 21/12/2026'), 'DAS de R$ •••• vence dia 21/12/2026');
  for (const v of ['R$\u00a024.000,01', '-R$\u00a0428,31', 'R$ 300']) assert.equal(cobrir(v), 'R$ ••••');
  for (const v of ['32.000,00', '(1.920,00)', '0,01']) assert.equal(cobrir(v), '••••');
  for (const v of ['Nota nº 3', '69.388.555/0001-59', '1.1.01.005.009', '17/12/2026', '286 dias', 'Total 2026', '(=) Lucro']) assert.equal(cobrir(v), v);
});
