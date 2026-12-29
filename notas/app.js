(function () {
  'use strict';
  const $ = (s, r = document) => r.querySelector(s), $$ = (s, r = document) => [...r.querySelectorAll(s)];
  const e = (t) => String(t ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const ic = (n) => `<svg class="i" aria-hidden="true"><use href="#i-${n}"/></svg>`;
  const brl = (v) => (v === null || v === undefined || v === '' || isNaN(+v) ? '—' : (+v).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }));
  const br = (s) => (s ? s.slice(0, 10).split('-').reverse().join('/') : '—');
  const curta = (s) => br(s).slice(0, 5);
  const numero = (t) => { t = String(t ?? '').replace(/[^\d.,]/g, ''); if (t.includes(',')) t = t.replace(/\./g, '').replace(',', '.'); else if (/^\d{1,3}(\.\d{3})+$/.test(t)) t = t.replace(/\./g, ''); return t === '' ? NaN : +t; };
  const campoValor = (v) => (v === '' || v == null || isNaN(+v) ? '' : (+v).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }));
  const so = (t) => String(t || '').toUpperCase().replace(/[^0-9A-Z]/g, '');
  const doc = (d) => (d && d.length === 14 ? `${d.slice(0, 2)}.${d.slice(2, 5)}.${d.slice(5, 8)}/${d.slice(8, 12)}-${d.slice(12)}` : d && d.length === 11 ? `${d.slice(0, 3)}.${d.slice(3, 6)}.${d.slice(6, 9)}-${d.slice(9)}` : d || '—');
  const emailOk = (t) => { const l = String(t || '').split(/[;,\s]+/).filter(Boolean); return l.length > 0 && l.every((x) => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x)); };
  const guarda = { ler: (k, p) => { try { return JSON.parse(localStorage.getItem(k)) ?? p; } catch (x) { return p; } }, por: (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (x) { /* cheio */ } } };
  const A = Agenda, MENSAGEM = 'Olá, tudo bem?\n\nSegue em anexo a nota fiscal referente aos serviços prestados em {nome_do_mes}/{ano}.\n\nQualquer dúvida, fico à disposição.\n\nObrigado,\nCarlos Souza';

  const S = { amb: localStorage.getItem('cs-notas-amb') || 'homologacao', empresa: null, recs: [], envios: [], indice: { notas: [], sincronizado: {} }, carregado: false, erro: '',
    ver: 'producao', semana: 0, mail: null, comAnexo: new Set(), lixo: new Set(), guias: {}, mailErro: '', ctb: null, ctbVer: 'dre', ctbAno: '', ctbBusca: '', busca: '', rascunho: {} };
  const prod = () => S.amb === 'producao';
  const clientes = () => (S.empresa && S.empresa.clientes) || {};
  const nomeCli = (k) => (clientes()[k] || {}).nome || k;
  const notas = (amb = 'producao') => S.indice.notas.filter((n) => n.ambiente === amb);
  const idNota = (n) => `${n.ambiente}|${n.id_dps}`;
  const envioDe = (chave) => S.envios.filter((x) => x.chave === chave).pop();

  // ---------------------------------------------------------------- dados
  async function carregar(aviso) {
    if (!GH.ligado()) { S.carregado = false; return pintar(); }
    try {
      const [emp, recs, env, ind] = await Promise.all([GH.ler('empresa.json'), GH.ler('app/recorrencias.json', []), GH.ler('app/envios.json', []), GH.ler('historico/notas.json', { notas: [], sincronizado: {} })]);
      Object.assign(S, { empresa: emp.dados, recs: recs.dados, envios: env.dados, indice: ind.dados, carregado: true, erro: '' });
      guarda.por('cs-notas-dados', { empresa: S.empresa, recs: S.recs, envios: S.envios, indice: S.indice });
      if (aviso) toast('Dados atualizados.');
    } catch (x) { S.erro = x.message; }
    pintar();
  }
  const gravarRecs = async (f, msg) => { S.recs = await GH.gravar('app/recorrencias.json', f, msg, []); avisosAgenda(); };

  // Põe um lembrete na agenda do Outlook para as próximas datas de cada recorrência.
  let avisando = false;
  async function avisosAgenda() {
    if (avisando || !Outlook.ligado() || !S.carregado || guarda.ler('cs-notas-agenda', true) === false) return;
    avisando = true;
    try {
      const quer = {};
      for (const r of S.recs) for (const x of A.proximas(r, 6)) quer[`${r.id}|${x}|${r.valor}`] = { data: x, titulo: `Conferir e emitir a nota: ${nomeCli(r.cliente)}, ${brl(r.valor)}`,
        texto: `A nota está pronta para você conferir e aprovar no CS Notas:\n${location.origin + location.pathname}` };
      const { dados: atual } = await GH.ler('app/avisos.json', {});
      const novos = Object.keys(quer).filter((k) => !atual[k]), velhos = Object.keys(atual).filter((k) => !quer[k] && k.split('|')[1] > A.hoje());
      if (!novos.length && !velhos.length) return;
      const criados = {};
      try { for (const k of novos) criados[k] = await Outlook.avisar(quer[k]); for (const k of velhos) await Outlook.desavisar(atual[k]); } finally {
        await GH.gravar('app/avisos.json', (d) => { Object.assign(d, criados); for (const k of Object.keys(d)) if (velhos.includes(k) || k.split('|')[1] < A.hoje()) delete d[k]; }, 'Avisos na agenda', {});
      }
    } catch (x) { console.warn('Agenda:', x.message); } finally { avisando = false; }
  }

  // ---------------------------------------------------------------- estrutura
  const TELAS = [['inicio', 'home', 'Início'], ['emitir', 'mais', 'Emitir nota'], ['notas', 'file', 'Notas emitidas'], ['clientes', 'users', 'Clientes'], ['recorrencias', 'cal', 'Recorrências'], ['semana', 'chart', 'Resumo semanal'], ['contabil', 'livro', 'Contábil'], null, ['ajustes', 'gear', 'Ajustes']];
  const tela = () => { const t = location.hash.slice(1); return TELAS.some((x) => x && x[0] === t) ? t : 'inicio'; };
  const pendencias = () => S.recs.flatMap((r) => A.pendentes(r).map((data) => ({ r, data })));
  const naoEnviadas = () => notas().filter((n) => n.situacao === 'autorizada' && n.origem === 'servidor' && !envioDe(n.chave));

  function hero(titulo, sub, botoes = '') {
    const fiscal = !['semana', 'notas', 'contabil'].includes(tela());
    return `<header class="hero"><div class="hero-row"><div><h1>${titulo}</h1><p class="sub">${sub}</p>${!fiscal ? '' : `<span class="badge${prod() ? ' valendo' : ''}">${prod() ? 'Valendo: notas com valor fiscal' : 'Modo teste: notas sem valor fiscal'}</span>`}</div>
      <div class="who">${!fiscal ? '' : `<div class="seg" role="group" aria-label="Modo"><button data-act="modo" data-v="homologacao" aria-pressed="${!prod()}">Teste</button><button data-act="modo" data-v="producao" aria-pressed="${prod()}">Valendo</button></div>`}${botoes}<button class="hbtn olho" data-act="ocultar" title="${Oculto.ligado() ? 'Mostrar' : 'Ocultar'} valores" aria-label="${Oculto.ligado() ? 'Mostrar' : 'Ocultar'} valores">${ic(Oculto.ligado() ? 'olho-x' : 'olho')}</button></div></div></header>`;
  }
  const cartao = (icone, titulo, corpo, lado = '', desc = '') => `<section class="card"><div class="ch"><span class="ic">${ic(icone)}</span><h2>${titulo}</h2><span class="esp"></span>${lado}</div>${desc ? `<p class="desc">${desc}</p>` : ''}${corpo}</section>`;

  function pintar() {
    const t = tela(), nome = TELAS.find((x) => x && x[0] === t)[2], pend = S.carregado ? pendencias().length + naoEnviadas().length : 0;
    $('#nav').innerHTML = TELAS.map((x) => (x ? `<a class="nbt${x[0] === t ? ' on' : ''}" href="#${x[0]}"${x[0] === t ? ' aria-current="page"' : ''} title="${x[2]}">${ic(x[1])}<span class="l">${x[2]}</span>${x[0] === 'inicio' && pend ? `<span class="n" aria-label="${pend} pendentes">${pend}</span>` : ''}</a>` : '<span class="esp"></span><hr>')).join('') +
      `<button class="nbt" data-act="tema" title="Trocar tema">${ic('moon')}<span class="l">Tema ${document.documentElement.dataset.theme === 'dark' ? 'claro' : 'escuro'}</span></button>`;
    $('#obtn').innerHTML = ic(Oculto.ligado() ? 'olho-x' : 'olho'); $('#obtn').setAttribute('aria-label', Oculto.ligado() ? 'Mostrar valores' : 'Ocultar valores');
    $('#mtitulo').textContent = nome; document.title = nome + ' · CS Notas';
    if (!S.carregado && !['ajustes', 'semana', 'contabil'].includes(t)) { $('#view').innerHTML = boasVindas(); return; }
    const falha = S.erro ? `<div class="note bad" role="alert">${e(S.erro)} ${S.carregado ? 'Mostrando os últimos dados salvos.' : ''} <button class="btn sm" data-act="atualizar">Tentar de novo</button></div>` : '';
    $('#view').innerHTML = VISTAS[t]().replace('</header>', '</header>' + falha);
    $$('#view .meses').forEach((x) => { x.scrollLeft = x.scrollWidth; });
  }

  // ---------------------------------------------------------------- telas
  const passoGH = () => `<div class="passo${GH.ligado() ? ' ok' : ''}"><span class="no">${GH.ligado() ? ic('check') : 1}</span><b>Ligar ao seu GitHub</b>${GH.ligado() ? '<p>Ligado. É lá que ficam o certificado e o registro das notas.</p>' : `
      <p>O aplicativo pede as emissões ao seu repositório privado, onde está o certificado.</p>
      <ol><li>Abra a página da chave. Nome, validade e permissões já vêm preenchidos.</li><li>Em <b>Repository access</b>, marque <b>Only select repositories</b> e escolha <b>faturamento-nfse</b>.</li><li>Clique em <b>Generate token</b>, copie e cole aqui.</li></ol>
      <div class="acoes"><a class="btn" target="_blank" rel="noopener noreferrer" href="${e(GH.criarChave())}">Criar a chave no GitHub</a></div>
      <form data-form="chave" class="form col"><label>Chave copiada<input class="f" name="token" type="password" autocomplete="off" spellcheck="false" required></label><button class="btn pri">Ligar</button></form>`}</div>`;
  const passoMS = (n = 2) => `<div class="passo${Outlook.ligado() ? ' ok' : ''}"><span class="no">${Outlook.ligado() ? ic('check') : n}</span><b>Entrar no Outlook</b>${Outlook.ligado() ? `<p>Conectado como ${e(Outlook.conta())}.</p>` : `
      <p>Para enviar as notas do seu e-mail, montar o resumo semanal e pôr os avisos na sua agenda. A Microsoft vai mostrar essas permissões para você aceitar.</p>
      <div class="acoes"><button class="btn pri" data-act="entrar-ms">${Outlook.vencido() ? 'Entrar de novo' : 'Entrar com a conta Microsoft'}</button></div>`}</div>`;
  // No iPhone, o navegador e o ícone da Tela de Início guardam os logins em lugares diferentes.
  const iphone = /iPhone|iPad/.test(navigator.userAgent) || (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1), instalado = navigator.standalone === true || matchMedia('(display-mode: standalone)').matches;
  const avisoInstalar = () => (iphone && !instalado ? '<div class="note warn" role="note"><b>Instale antes de fazer login.</b> O login feito aqui no navegador não passa para o ícone do app. No Safari, toque em Compartilhar, depois em Adicionar à Tela de Início, e entre pelo ícone novo.</div>' : '');
  function boasVindas() {
    if (GH.ligado() && !S.erro) return `<header class="hero"><h1>Carregando suas notas</h1></header><div class="roda"><i></i><span>Lendo os dados do seu repositório.</span></div>`;
    return `<header class="hero"><h1>Suas notas, <b>em um lugar só</b></h1><p class="sub">Emita, consulte e envie as notas da CS Serviços Administrativos. São dois passos, uma vez só neste aparelho.</p></header>
      ${S.erro ? `<div class="note bad" role="alert">${e(S.erro)} <button class="btn sm" data-act="atualizar">Tentar de novo</button> ${GH.ligado() ? '<button class="btn sm" data-act="sair-gh">Trocar a chave</button>' : ''}</div>` : ''}
      ${avisoInstalar()}<section class="card"><div class="passos">${passoGH()}${passoMS()}</div></section>`;
  }

  const itemPend = ({ r, data }) => `<div class="it"><div class="tx"><b>${e(nomeCli(r.cliente))}</b><span>${data === A.hoje() ? 'Para hoje' : 'Era para ' + br(data)} · ${e(A.frase(r))}</span></div><div class="vl">${brl(r.valor)}</div>
      <div class="ac"><button class="btn sm" data-act="pular" data-id="${e(r.id)}" data-d="${data}">Pular esta</button><button class="btn pri sm" data-act="aprovar" data-id="${e(r.id)}" data-d="${data}">Conferir e emitir</button></div></div>`;
  function proximasLista(n) {
    return S.recs.flatMap((r) => A.proximas(r, n).map((data) => ({ r, data }))).sort((a, b) => (a.data < b.data ? -1 : 1)).slice(0, n);
  }
  const avisoTravado = () => (prod() && !S.indice.producao_liberada ? `<div class="note warn"><b>A emissão valendo ainda está travada.</b> Para liberar, crie no GitHub a variável LIBERAR_PRODUCAO com o valor SIM e depois toque em Conferir. Consultar e enviar notas já funciona.<br><a class="btn sm" target="_blank" rel="noopener noreferrer" href="https://github.com/${GH.REPO}/settings/variables/actions/new">Abrir no GitHub</a> <button class="btn sm" data-act="testar">Conferir</button></div>` : '');
  const ibsOk = () => { const i = (S.empresa || {}).ibscbs || {}; return ['cst', 'classificacao', 'indicador_operacao', 'indicador_consumidor_final'].every((k) => i[k]); };
  const avisoIbs = () => (!ibsOk() && A.hoje() >= '2027-02-01' ? `<div class="note warn"><b>Faltam os códigos de IBS/CBS.</b> Notas com competência a partir de 01/03/2027 ficam bloqueadas até você preencher os quatro códigos que o contador passar. <a href="#ajustes">Preencher em Ajustes</a></div>` : '');

  const snOk = () => { const x = (S.empresa || {}).simples || {}; return x.envio === 'nao' || !!(x.regime_ibscbs && x.atividade); };
  const avisoSn = () => (S.carregado && !snOk() ? `<div class="note warn"><b>Faltam dois códigos do Simples.</b> O governo prevê exigir, a partir de 15/01/2027, o regime do IBS/CBS e a atividade no Simples. Peça ao contador. <a href="#ajustes">Preencher em Ajustes</a></div>` : '');
  const ATIV_SN = [['07', '07: serviço só do Anexo III'], ['08', '08: contábil com ISS fixo'], ['09', '09: serviço sujeito ao Fator R'], ['10', '10: transporte municipal'], ['11', '11: locação e serviço sem ISS'], ['12', '12: construção, Anexo III'], ['13', '13: construção, Anexo IV'], ['14', '14: serviço do Anexo IV'], ['90', '90: não tributada']];
  const REG_SN = [['1', '1: IBS e CBS pelo Simples'], ['2', '2: só a CBS pelo Simples'], ['3', '3: IBS e CBS fora do Simples']];
  const VISTAS = {
    inicio() {
      const h = A.hoje(), val = notas().filter((n) => n.situacao === 'autorizada'), soma = (f) => val.filter((n) => f(n.competencia || '')).reduce((s, n) => s + +n.valor_bruto, 0);
      const pend = pendencias(), prox = proximasLista(4), ne = naoEnviadas(), cert = diasCert();
      const meses = Array.from({ length: 6 }, (_, i) => { const d = new Date(h.slice(0, 7) + '-15T12:00:00Z'); d.setUTCMonth(d.getUTCMonth() - 5 + i); return d.toISOString().slice(0, 7); });
      const vs = meses.map((m) => soma((c) => c.startsWith(m))), max = Math.max(...vs, 1);
      return hero('Olá, <b>Carlos</b>', pend.length ? `${pend.length === 1 ? 'Uma nota espera' : pend.length + ' notas esperam'} seu OK.` : prox.length ? `Nada para aprovar. A próxima nota é dia ${curta(prox[0].data)}.` : 'Nada para aprovar.', `<a class="hbtn lime" href="#emitir">${ic('mais')}Emitir nota</a>`) +
        avisoTravado() + avisoIbs() + avisoSn() +
        (!Outlook.ligado() ? `<section class="card"><div class="passos">${passoMS(1)}</div></section>` : '') +
        (pend.length ? cartao('clock', 'Esperando seu OK', pend.map(itemPend).join(''), '', 'Nada é emitido nem enviado sem você conferir e confirmar.') : '') +
        (ne.length ? cartao('mail', 'Emitidas e ainda não enviadas', ne.map((n) => `<div class="it"><div class="tx"><b>${e(n.tomador_nome)}</b><span>Nota ${e(n.numero)} · ${br(n.emitida_em)}</span></div><div class="vl">${brl(n.valor_bruto)}</div><div class="ac"><button class="btn pri sm" data-act="enviar" data-c="${e(n.chave)}">Enviar</button></div></div>`).join('')) : '') +
        `<div class="kp"><div class="k"><small>Notas de ${A.MESES[+h.slice(5, 7) - 1]}</small><b>${brl(soma((c) => c.startsWith(h.slice(0, 7))))}</b></div><div class="k"><small>Notas de ${h.slice(0, 4)}</small><b>${brl(soma((c) => c.startsWith(h.slice(0, 4))))}</b><span>${S.indice.sincronizado.producao ? '' : 'Falta buscar as do portal'}</span></div>
          <div class="k"><small>Próxima nota</small><b>${prox[0] ? br(prox[0].data) : '—'}</b><span>${prox[0] ? e(nomeCli(prox[0].r.cliente)) : 'Nenhuma recorrência ativa'}</span></div><div class="k"><small>Certificado digital</small><b>${cert === null ? '—' : cert + ' dias'}</b><span>${cert === null ? 'Conferido na próxima execução' : cert < 60 ? 'Hora de renovar' : 'até vencer'}</span></div></div>` +
        `<div class="grid g2">${cartao('chart', 'Notas por mês', `<div class="barras" role="img" aria-label="${meses.map((m, i) => `${m.slice(5)}/${m.slice(0, 4)}: ${brl(vs[i])}`).join('; ')}">${meses.map((m, i) => `<div><b>${vs[i] ? (vs[i] / 1000).toLocaleString('pt-BR', { maximumFractionDigits: 1 }) + ' mil' : ''}</b><i class="${vs[i] ? '' : 'z'}" style="height:${Math.round((vs[i] / max) * 72)}%"></i>${A.MESES[+m.slice(5) - 1].slice(0, 3)}</div>`).join('')}</div>`, '', 'Pelo mês de competência.')}
        ${cartao('cal', 'Próximas notas', prox.length ? prox.map(({ r, data }) => `<div class="it"><div class="tx"><b>${e(nomeCli(r.cliente))}</b><span>${br(data)}, ${A.SEMANA[new Date(data + 'T12:00:00Z').getUTCDay()]}</span></div><div class="vl">${brl(r.valor)}</div></div>`).join('') : '<p class="empty">Cadastre uma recorrência para ver as próximas notas aqui.</p>', '<a class="btn sm" href="#recorrencias">Ver todas</a>')}</div>`;
    },

    emitir() {
      const ks = Object.keys(clientes()), r = S.rascunho, c = r.cliente || ks[0];
      return hero('Emitir <b>nota</b>', 'Preencha, confira o resumo e confirme. Só depois disso a nota sai.') + avisoTravado() + avisoIbs() + avisoSn() +
        (ks.length ? cartao('file', 'Dados da nota', `<form data-form="emitir"><div class="form">
          <label class="todo">Cliente<select class="f" name="cliente">${ks.map((k) => `<option value="${e(k)}"${k === c ? ' selected' : ''}>${e(nomeCli(k))}</option>`).join('')}</select></label>
          <label>Valor do serviço (R$)<input class="f valor" name="valor" inputmode="decimal" placeholder="0,00" required value="${e(r.valor || '')}"></label>
          <label>Competência<input class="f" name="competencia" type="date" max="${A.hoje()}" value="${e(r.competencia || A.hoje())}" required></label>
          <label class="todo">Descrição do serviço<textarea class="f" name="descricao" maxlength="2000" required>${e(r.descricao || 'Serviços prestados entre {primeiro_dia} e {ultimo_dia}')}</textarea><span class="small">{primeiro_dia}, {ultimo_dia}, {nome_do_mes}, {mes} e {ano} são trocados pela data da competência.</span></label></div>
          <details class="mais"${r.extra ? ' open' : ''}><summary>Desconto, ISS retido e código do serviço</summary>${camposExtras(r)}</details>
          <div class="acoes"><button class="btn pri">${ic('check')}Conferir a nota</button></div></form>`, '<button class="btn sm" data-act="cliente">Novo cliente</button>') : cartao('users', 'Cadastre o primeiro cliente', '<div class="acoes"><button class="btn pri" data-act="cliente">Novo cliente</button></div>'));
    },

    notas() {
      const q = S.busca.toLowerCase(), l = notas(S.ver).filter((n) => !q || [n.numero, n.tomador_nome, n.tomador_documento, n.descricao, n.chave, br(n.competencia)].join(' ').toLowerCase().includes(q)), s = S.indice.sincronizado[S.ver];
      return hero('Notas <b>emitidas</b>', `Todas as notas da empresa no sistema do governo, feitas por aqui ou pelo portal. ${s ? 'Última busca no governo em ' + new Date(s).toLocaleString('pt-BR', { dateStyle: 'short', timeStyle: 'short' }) + '.' : 'Toque em Buscar no governo para trazer a lista.'}`, `<button class="hbtn lime" data-act="sincronizar">${ic('refresh')}Buscar no governo</button>`) +
        cartao('file', S.ver === 'producao' ? 'Notas com valor fiscal' : 'Notas de teste', `<div class="filtros"><div class="busca">${ic('search')}<input class="f" id="busca" type="search" placeholder="Número, cliente ou descrição" aria-label="Buscar nota" value="${e(S.busca)}"></div><div class="pills" role="group" aria-label="Quais notas mostrar">${[['producao', 'Com valor fiscal'], ['homologacao', 'De teste']].map(([v, r]) => `<button class="pill" data-act="ver" data-v="${v}" aria-pressed="${S.ver === v}">${r}</button>`).join('')}</div></div>
          ${l.length ? `<div class="scroll"><table class="stack"><thead><tr><th>Nota</th><th>Cliente</th><th>Emissão</th><th>Competência</th><th class="n">Valor</th><th>Situação</th><th>E-mail</th></tr></thead><tbody>${l.map(linhaNota).join('')}</tbody></table></div>` : `<p class="empty">${q ? 'Nenhuma nota com essa busca.' : 'Nenhuma nota aqui ainda.'}</p>`}`);
    },

    clientes() {
      const ks = Object.keys(clientes());
      return hero('Seus <b>clientes</b>', 'Os dados que saem na nota e o e-mail que cada um recebe.', `<button class="hbtn lime" data-act="cliente">${ic('mais')}Novo cliente</button>`) +
        cartao('users', 'Clientes', ks.length ? ks.map((k) => { const c = clientes()[k]; return `<div class="it"><div class="tx"><button class="lk" data-act="cliente" data-k="${e(k)}">${e(c.nome)}</button><br><span>${doc(so(c.documento))} · ${e((c.envio || {}).para || c.email || 'sem e-mail')}</span></div><div class="ac"><button class="btn sm" data-act="cliente" data-k="${e(k)}">Editar</button><button class="btn pri sm" data-act="emitir-para" data-k="${e(k)}">Emitir nota</button></div></div>`; }).join('') : '<p class="empty">Nenhum cliente cadastrado.</p>');
    },

    recorrencias() {
      return hero('Notas <b>recorrentes</b>', 'Você escolhe a frequência. No dia, a nota aparece no Início para você conferir e confirmar.', `<button class="hbtn lime" data-act="rec">${ic('mais')}Nova recorrência</button>`) +
        cartao('cal', 'Recorrências', S.recs.length ? S.recs.map((r) => { const p = A.proximas(r, 1)[0]; return `<div class="it"><div class="tx"><button class="lk" data-act="rec" data-id="${e(r.id)}">${e(nomeCli(r.cliente))}</button><br><span>${e(A.frase(r))}${r.ativa ? (p ? ` · próxima em ${br(p)}` : ' · sem próximas datas') : ''}</span></div><div class="vl">${brl(r.valor)}</div><div class="ac"><span class="st ${r.ativa ? 'ok' : ''}">${r.ativa ? 'Ativa' : 'Pausada'}</span><button class="btn sm" data-act="pausar" data-id="${e(r.id)}">${r.ativa ? 'Pausar' : 'Retomar'}</button><button class="btn sm" data-act="rec" data-id="${e(r.id)}">Editar</button></div></div>`; }).join('') : '<p class="empty">Nenhuma recorrência. Crie uma para ser lembrado de emitir.</p>', '', Outlook.ligado() && guarda.ler('cs-notas-agenda', true) ? 'As próximas datas também viram lembrete na agenda do seu Outlook, às 9h.' : '');
    },

    semana() {
      const fim = A.somar(A.hoje(), -7 * S.semana), ini = A.somar(fim, -6);
      const topo = hero('Resumo <b>semanal</b>', `De ${br(ini)} a ${br(fim)}, lido dos e-mails da Cora, da Omie, da Movo e da Mères.`, `<button class="hbtn" data-act="semana" data-n="1">Semana anterior</button><button class="hbtn" data-act="semana" data-n="-1"${S.semana ? '' : ' disabled'}>Próxima</button>${Outlook.ligado() ? `<button class="hbtn lime" data-act="ler-mail">${ic('refresh')}Atualizar</button>` : ''}`);
      if (!Outlook.ligado()) return topo + `<section class="card"><div class="passos">${passoMS(1)}</div></section>`;
      if (S.mailErro) return topo + `<div class="note bad" role="alert">${e(S.mailErro)} <button class="btn sm" data-act="ler-mail">Tentar de novo</button></div>`;
      if (!S.mail) { lerMail(); return topo + '<div class="roda"><i></i><span>Lendo os e-mails da empresa.</span></div>'; }
      const r = Resumo.montar(S.mail, ini, fim, A.hoje());
      // Padrão das linhas: valor, situação e sempre um botão só, "Abrir". O resto fica na tela que ele abre.
      const abrirDoc = (x, id, guia) => (id && (guia || x.url || S.comAnexo.has(id)) ? `<button class="btn sm" data-act="documento" data-m="${e(id)}" data-t="${e(x.nome || x.documento)}"${guia ? ' data-guia="1"' : ''}${x.url ? ` data-u="${e(x.url)}"` : ''} aria-label="Abrir ${e(x.nome || x.documento)}">Abrir</button>` : '');
      const mov = (l, vazio) => (l.length ? l.map((x) => `<div class="it"><div class="tx"><b>${e(x.contraparte)}</b><span>${br(x.data)} · ${e(x.categoria)}</span></div><div class="vl">${brl(x.valor)}</div></div>`).join('') : `<p class="empty">${vazio}</p>`);
      const ST = { pago: ['ok', 'Pago'], vencido: ['bad', 'Vencido'], proximo: ['warn', 'Vence logo'], futuro: ['', 'A vencer'], conferir: ['warn', 'Conferir'] };
      const ob = (o) => `<div class="it conta"><div class="tx"><b>${e(o.nome)}</b><span>${[o.competencia && `Competência ${o.competencia.slice(5)}/${o.competencia.slice(0, 4)}`, o.vencimento && 'Vence ' + br(o.vencimento), S.lixo.has(o.email) && 'O e-mail estava no Lixo Eletrônico', o.pago_em && 'Pago em ' + br(o.pago_em) + (o.atraso ? `, ${o.atraso} dia${o.atraso > 1 ? 's' : ''} depois do vencimento` : '')].filter(Boolean).join(' · ')}</span></div><div class="vl">${brl(o.valor)}</div><div class="si"><span class="st ${ST[o.situacao][0]}">${ST[o.situacao][1]}</span></div><div class="ac">${abrirDoc(o, o.email, true)}</div></div>`;
      const R = r.relatorio;
      return topo + `<div class="note ${r.alerta}"><b>${e(r.titulo)}</b></div>` + (r.certificado !== null ? `<div class="note warn">O certificado digital vence em ${r.certificado} dias (30/09/2027).</div>` : '') +
        `<div class="kp"><div class="k"><small>Entrou</small><b>${brl(r.total_entradas)}</b></div><div class="k"><small>Saiu</small><b>${brl(r.total_saidas)}</b></div><div class="k"><small>Diferença</small><b>${brl(r.total_entradas - r.total_saidas)}</b></div></div>
        <div class="grid g2">${cartao('down', 'Entradas', mov(r.entradas, 'Nenhuma entrada na semana.'))}${cartao('sobe', 'Saídas', mov(r.saidas, 'Nenhuma saída na semana.'))}</div>` +
        cartao('alert', 'Contas e obrigações', r.abertas.concat(r.pagas).map(ob).join('') || '<p class="empty">Nenhuma guia ou boleto encontrado.</p>', '', 'Em aberto hoje e pagas na semana, conferidas com os pagamentos avisados pela Cora.') +
        (R ? cartao('chart', `Relatório da Movo de ${R.competencia.slice(5)}/${R.competencia.slice(0, 4)}`, `<dl class="rs">${[['Faturamento', R.faturamento], ['Impostos', R.impostos], ['Despesas', R.despesas], ['Pró-labore líquido', R.prolabore], ['Dividendos', R.dividendos], ['A receber', R.a_receber], ['Sobrou para você', R.sobrou]].filter((x) => x[1] != null).map((x) => `<div><dt>${x[0]}</dt><dd class="n">${brl(x[1])}</dd></div>`).join('')}</dl>`) : '') +
        cartao('file', 'Documentos da contabilidade', r.documentos.length ? r.documentos.map((x) => `<div class="it docu"><div class="tx"><b>${e(x.documento)}</b><span>${[x.competencia && `Competência ${x.competencia.slice(5)}/${x.competencia.slice(0, 4)}`, 'Recebido ' + br(x.recebido)].filter(Boolean).join(' · ')}</span></div><div class="ac">${abrirDoc(x, x.id)}</div></div>`).join('') : '<p class="empty">Nenhum documento novo na semana.</p>') +
        '<p class="desc">Entradas e saídas vêm dos avisos da Cora por e-mail. Não é o saldo da conta.</p>';
    },

    contabil() {
      const topo = hero('Dados <b>contábeis</b>', 'DRE, balanço patrimonial e plano de contas, lidos dos PDFs que a Movo manda todo mês.', Outlook.ligado() ? `<button class="hbtn lime" data-act="ler-mail">${ic('refresh')}Atualizar</button>` : '');
      const roda2 = topo + '<div class="roda"><i></i><span>Lendo os documentos da contabilidade.</span></div>';
      if (!Outlook.ligado()) return topo + `<section class="card"><div class="passos">${passoMS(1)}</div></section>`;
      if (S.mailErro) return topo + `<div class="note bad" role="alert">${e(S.mailErro)} <button class="btn sm" data-act="ler-mail">Tentar de novo</button></div>`;
      if (!S.mail) { lerMail(); return roda2; }
      if (!S.ctb) lerContabil(S.mail);
      if (S.ctb.lendo) return roda2;
      const C = S.ctb, todos = mesesCtb(), falhas = C.falhas.length ? `<div class="note warn" role="alert">Não consegui ler ${C.falhas.map((d) => `${e(d.documento)} de ${d.competencia ? mesAno(d.competencia) : br(d.recebido)}`).join(', ')}. Os números abaixo estão sem esse documento. <button class="btn sm" data-act="ctb-de-novo">Tentar de novo</button></div>` : '';
      if (!todos.length) return topo + falhas + '<p class="empty">Nenhuma DRE ou balancete encontrado nos e-mails da contabilidade.</p>';
      const anos = [...new Set(todos.map((m) => m.slice(0, 4)))], ano = anos.includes(S.ctbAno) ? S.ctbAno : anos[anos.length - 1], ms = todos.filter((m) => m.startsWith(ano)), u = ms[ms.length - 1], comBal = ms.filter((m) => C.bal[m]), ub = comBal[comBal.length - 1];
      const erros = ms.flatMap((m) => { const f = Contabil.conferir(C.bal[m], C.dre[m]); return f.length ? [`${mesAno(m)}: ${f.join('; ')}`] : []; });
      const bp = ub ? Contabil.balanco(C.bal, comBal) : null, D = C.dre[u];
      const pills = (l, act, v, rot) => `<div class="pills" role="group" aria-label="${rot}">${l.map(([k, r]) => `<button class="pill" data-act="${act}" data-v="${k}" aria-pressed="${k === v}">${r}</button>`).join('')}</div>`;
      const tab = (cab, linhas) => `<div class="scroll meses"><table class="ctb"><thead><tr><th>${cab[0]}</th>${cab.slice(1).map((x) => `<th class="n">${x}</th>`).join('')}</tr></thead><tbody>${linhas.join('')}</tbody></table></div>`;
      const lin = (nome, nv, vs, forte) => `<tr class="${forte ? 'tot' : ''}"><td class="nv${nv}">${e(nome)}</td>${vs.map((v) => `<td class="n">${cont(v)}</td>`).join('')}</tr>`;
      const VER = {
        dre: () => cartao('chart', 'Demonstração do resultado', Contabil.tabelaDre(C.dre, ms).length ? tab(['Valores em reais', ...ms.map(mesAno), 'Total ' + ano], Contabil.tabelaDre(C.dre, ms).map((l) => lin(l.nome, l.filho ? 2 : 1, [...ms.map((m) => l.v[m]), l.soma], l.total))) : '<p class="empty">Sem movimento no período.</p>', '', 'Receita e despesa de cada mês. Entre parênteses, o que diminui o resultado.'),
        bp: () => (!bp ? '<p class="empty">Nenhum balancete neste ano.</p>' : ['ativo', 'passivo'].map((k) => cartao(k === 'ativo' ? 'sobe' : 'down', k === 'ativo' ? 'Ativo' : 'Passivo e patrimônio líquido', tab(['Valores em reais', ...comBal.map(mesAno)], bp[k].map((x) => lin(x.nome, x.nivel, comBal.map((m) => x.v[m]), x.nivel < 3))), '', k === 'ativo' ? 'O que a empresa tem, no último dia de cada mês.' : 'O que a empresa deve e o que é do sócio.')).join('') +
          '<p class="desc">A Movo manda o balancete, não o balanço pronto. Este foi montado a partir dele: o resultado acumulado, que o balancete mostra em receitas e despesas, entra aqui no patrimônio líquido. Não substitui o balanço assinado pelo contador.</p>'),
        plano() {
          const q = S.ctbBusca.trim().toLowerCase(), l = Contabil.plano(C.bal, ms).filter((c) => !q || c.nome.toLowerCase().includes(q) || c.codigo.startsWith(q));
          return cartao('livro', 'Plano de contas', `<div class="filtros"><div class="busca">${ic('search')}<input class="f" id="ctb-busca" type="search" placeholder="Código ou nome da conta" aria-label="Buscar conta" value="${e(S.ctbBusca)}"></div></div>${l.length ? `<div class="scroll"><table class="ctb plano"><thead><tr><th>Código</th><th>Conta</th><th class="n">Saldo em ${ub ? mesAno(ub) : ''}</th></tr></thead><tbody>${l.map((c) => `<tr class="cl${c.analitica ? '' : ' tot'}" data-act="conta" data-k="${e(c.codigo)}"><td class="cd">${e(c.codigo)}</td><td class="nv${q ? 1 : Math.min(c.nivel, 6)}"><button class="lk" data-act="conta" data-k="${e(c.codigo)}">${e(c.nome)}</button></td><td class="n">${cont(c.meses[ub] && c.meses[ub].saldo)}</td></tr>`).join('')}</tbody></table></div>` : `<p class="empty">${q ? 'Nenhuma conta com essa busca.' : 'Nenhuma conta neste ano.'}</p>`}`, '', 'Só as contas que já apareceram nos balancetes. Toque em uma para ver o movimento mês a mês. O plano completo, com as contas ainda sem uso, precisa ser pedido à Movo.');
        },
      };
      const docs = ms.slice().reverse().flatMap((m) => (C.docs[m] || []).map((x) => ({ m, x })));
      return topo + falhas + (erros.length ? `<div class="note warn" role="alert"><b>Os documentos não fecham.</b> ${e(erros.join('. '))}. Vale perguntar à Movo.</div>` : '') +
        `<div class="kp"><div class="k"><small>Receita de ${mesAno(u)}</small><b>${D ? brl(D.receita) : '—'}</b></div><div class="k"><small>Lucro de ${mesAno(u)}</small><b>${D ? brl(D.lucro) : '—'}</b></div><div class="k"><small>Patrimônio líquido${ub ? ' em ' + mesAno(ub) : ''}</small><b>${bp ? brl(bp.patrimonio[ub]) : '—'}</b></div></div>
        <div class="filtros ctbf">${pills([['dre', 'DRE'], ['bp', 'Balanço'], ['plano', 'Plano de contas']], 'ctb-ver', S.ctbVer, 'O que mostrar')}${anos.length > 1 ? pills(anos.map((a) => [a, a]), 'ctb-ano', ano, 'Ano') : ''}</div>` + VER[S.ctbVer]() +
        cartao('file', 'Documentos originais', docs.map(({ m, x }) => `<div class="it docu"><div class="tx"><b>${x.nome} de ${mesAno(m)}</b><span>Recebido ${br(x.recebido)}</span></div><div class="ac"><button class="btn sm" data-act="doc-ctb" data-k="${m}" data-n="${C.docs[m].indexOf(x)}" aria-label="Abrir ${x.nome} de ${mesAno(m)}">Abrir</button></div></div>`).join(''));
    },

    ajustes() {
      const i = ((S.empresa || {}).ibscbs) || {}, cert = diasCert(), s = ((S.empresa || {}).servico_padrao) || {}, sn = ((S.empresa || {}).simples) || {};
      return hero('<b>Ajustes</b>', 'Conexões, códigos fiscais e avisos.') + avisoTravado() +
        cartao('link', 'Conexões', `<div class="passos">${passoGH()}${passoMS()}</div><div class="acoes">${GH.ligado() ? '<button class="btn" data-act="testar">Testar certificado e governo</button><button class="btn" data-act="sair-gh">Desligar do GitHub</button>' : ''}${Outlook.conta() ? '<button class="btn" data-act="sair-ms">Sair do Outlook</button>' : ''}</div>
          <p class="desc">${[GH.ligado() && GH.vence() ? 'A chave do GitHub vence em ' + br(GH.vence()) + '.' : '', cert !== null ? `O certificado digital vence em ${cert} dias.` : ''].join(' ')}</p>`, '', 'A chave e o login ficam só neste aparelho. Se trocar de aparelho, refaça os dois passos.') +
        (S.carregado ? cartao('file', 'Códigos de IBS/CBS', `<form data-form="ibs"><div class="form"><label>CST (3 números)<input class="f" name="cst" inputmode="numeric" pattern="\\d{3}" value="${e(i.cst)}"></label><label>Classificação tributária (6 números)<input class="f" name="classificacao" inputmode="numeric" pattern="\\d{6}" value="${e(i.classificacao)}"></label><label>Indicador da operação (6 números)<input class="f" name="indicador_operacao" inputmode="numeric" pattern="\\d{6}" value="${e(i.indicador_operacao)}"></label><label>O cliente é consumidor final?<select class="f" name="indicador_consumidor_final"><option value="">Não informado</option><option value="0"${i.indicador_consumidor_final === '0' ? ' selected' : ''}>Não</option><option value="1"${i.indicador_consumidor_final === '1' ? ' selected' : ''}>Sim</option></select></label></div><div class="acoes"><button class="btn pri">Salvar códigos</button></div></form>`, '', 'Peça os quatro ao contador. Obrigatórios para competência a partir de 01/03/2027.') +
          cartao('file', 'Códigos do Simples', `<form data-form="simples"><div class="form"><label>Regime do IBS/CBS<select class="f" name="regime_ibscbs"><option value="">Não informado</option>${REG_SN.map(([k, n]) => `<option value="${k}"${sn.regime_ibscbs === k ? ' selected' : ''}>${n}</option>`).join('')}</select></label><label>Atividade no Simples<select class="f" name="atividade"><option value="">Não informada</option>${ATIV_SN.map(([k, n]) => `<option value="${k}"${sn.atividade === k ? ' selected' : ''}>${n}</option>`).join('')}</select></label><label class="ck todo"><input type="checkbox" name="segurar"${sn.envio === 'nao' ? ' checked' : ''}><span>Não enviar ainda (use só se o governo adiar a regra e recusar a nota)</span></label></div><div class="acoes"><button class="btn pri">Salvar códigos</button></div></form>`, '', 'Peça os dois ao contador. Eles só são enviados a partir de 15/01/2027, data prevista pelo governo.') +
          cartao('gear', 'Padrão das notas', `<form data-form="padrao"><div class="form"><label>Código do serviço<input class="f" name="codigo_nacional" inputmode="numeric" pattern="\\d{6}" required value="${e(s.codigo_nacional)}"></label><label>Código municipal<input class="f" name="codigo_municipal" inputmode="numeric" pattern="\\d{3}" value="${e(s.codigo_municipal)}"></label><label>NBS<input class="f" name="nbs" inputmode="numeric" pattern="\\d{9}" value="${e(s.nbs)}"></label><label>Alíquota aproximada do Simples (%)<input class="f" name="aliquota_simples" inputmode="decimal" required value="${e(s.aliquota_simples)}"></label></div><div class="acoes"><button class="btn pri">Salvar padrão</button></div></form>`, '', 'São os códigos usados na nota de dezembro. Mude só com orientação do contador.') : '') +
        cartao('cal', 'Avisos na agenda', `<label class="ck" style="margin-top:14px"><input type="checkbox" data-act="agenda"${guarda.ler('cs-notas-agenda', true) ? ' checked' : ''}><span>Pôr as próximas notas recorrentes na agenda do meu Outlook, com lembrete às 9h</span></label>`);
    },
  };
  const diasCert = () => { const d = S.indice.certificado_dias, q = S.indice.certificado_conferido_em; return d && q ? d - Math.round((new Date(A.hoje()) - new Date(q)) / 864e5) : null; };
  const sitNota = (n) => ({ autorizada: ['ok', 'Autorizada'], cancelada: ['bad', 'Cancelada'] }[n.situacao] || ['warn', 'Sem confirmação']);
  const linhaNota = (n) => { const s = sitNota(n), v = envioDe(n.chave); return `<tr class="cl" data-act="nota" data-i="${e(idNota(n))}"><td data-l="Nota"><button class="lk" data-act="nota" data-i="${e(idNota(n))}">${n.numero ? 'Nº ' + e(n.numero) : 'Ver'}</button></td><td data-l="Cliente">${e(n.tomador_nome || doc(n.tomador_documento))}</td><td data-l="Emissão">${br(n.emitida_em)}</td><td data-l="Competência">${br(n.competencia)}</td><td class="n" data-l="Valor">${brl(n.valor_bruto)}</td><td data-l="Situação"><span class="st ${s[0]}">${s[1]}</span></td><td data-l="E-mail">${v ? `Enviada ${curta(v.quando)}` : '<span class="muted">Sem registro</span>'}</td></tr>`; };
  const camposExtras = (r) => `<div class="form"><label>Desconto (R$)<input class="f" name="desconto" inputmode="decimal" value="${e(r.desconto || '')}"></label><label>Alíquota do ISS retido (%)<input class="f" name="aliquota_iss" inputmode="decimal" value="${e(r.aliquota_iss || '')}"></label>
      <label>Código do serviço<input class="f" name="codigo_nacional" inputmode="numeric" placeholder="${e(((S.empresa || {}).servico_padrao || {}).codigo_nacional)}" value="${e(r.codigo_nacional || '')}"></label><label>Código municipal<input class="f" name="codigo_municipal" inputmode="numeric" placeholder="${e(((S.empresa || {}).servico_padrao || {}).codigo_municipal)}" value="${e(r.codigo_municipal || '')}"></label><label>NBS<input class="f" name="nbs" inputmode="numeric" placeholder="${e(((S.empresa || {}).servico_padrao || {}).nbs)}" value="${e(r.nbs || '')}"></label>
      <label class="ck todo"><input type="checkbox" name="iss_retido"${r.iss_retido ? ' checked' : ''}><span>O cliente retém o ISS desta nota</span></label></div>`;

  async function lerMail() {
    S.mailErro = ''; S.mail = null; S.ctb = null;
    const C = window.CS_CONFIG;
    try {
      const [b, o, m, w] = await Promise.all([Outlook.doRemetente(C.REMETENTE_BANCO, C.DESDE), Outlook.doRemetente(C.REMETENTE_CONTABIL, C.DESDE), Outlook.doRemetente(C.REMETENTE_RELATORIO, C.DESDE, true), C.REMETENTE_ESCRITORIO ? Outlook.doRemetente(C.REMETENTE_ESCRITORIO, C.DESDE) : []]);
      const rel = [], av = [];
      for (const x of m) { const t = (x.body || {}).content || x.bodyPreview, r = Resumo.relatorio(x.subject, t, x.receivedDateTime, x.webLink); if (r) rel.push(r); else av.push(Resumo.avulsa(x.subject, t, x.receivedDateTime, x.webLink, x.id)); }
      for (const x of w) { const d = Resumo.escritorio(x.subject, x.bodyPreview, x.receivedDateTime, x.webLink, x.id); if (d) av.push(d); }
      const lixo = await Outlook.pastaLixo().catch(() => null);
      S.lixo = new Set([...b, ...o, ...m, ...w].filter((x) => lixo && x.parentFolderId === lixo).map((x) => x.id));
      S.comAnexo = new Set([...o, ...m, ...w].filter((x) => x.hasAttachments).map((x) => x.id));
      const mail = { banco: CSParse.parseBanco(b), docs: CSParse.parseContabil(o), relatorios: rel, avulsas: av };
      S.mail = mail; lerGuias(mail);
    } catch (x) { S.mailErro = x.message; }
    if (['semana', 'contabil'].includes(tela())) pintar();
  }

  // ---------------------------------------------------------------- contábil
  // Lê a DRE e o balancete de cada mês. Se a contabilidade reenviar um mês, vale o mais novo.
  async function lerContabil(mail) {
    const c = (S.ctb = { lendo: true, dre: {}, bal: {}, docs: {}, falhas: [] });
    const ds = mail.docs.filter((d) => /DRE|Balancete/.test(d.documento) && S.comAnexo.has(d.id));
    const lidos = await Promise.all(ds.map(async (d) => {
      try {
        const as = (await Outlook.anexos(d.id)).filter((a) => ePdf(a) && /dre|balancete/i.test(a.name));
        return await Promise.all(as.map(async (a) => { const l = await Leitor.linhas(await pegar(d.id, a)), r = Contabil.balancete(l), x = r ? null : Contabil.dre(l); if (!r && !x) throw new Error('Formato novo: ' + a.name); return { d, a, r, x }; }));
      } catch (x) { console.warn('Contábil:', x.message); c.falhas.push(d); return []; }
    }));
    for (const { d, a, r, x } of lidos.flat()) { const onde = r ? c.bal : c.dre, v = r || x; if (onde[v.mes]) continue; onde[v.mes] = v; (c.docs[v.mes] ||= []).push({ id: d.id, a, nome: r ? 'Balancete' : 'DRE', recebido: d.recebido }); }
    c.lendo = false;
    if (S.ctb === c && tela() === 'contabil' && !$('#drawer').classList.contains('open')) pintar();
  }
  const MES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'], mesAno = (m) => `${MES[+m.slice(5) - 1]}/${m.slice(2, 4)}`;
  const cont = (v) => (v == null || Math.abs(v) < 0.005 ? '<span class="muted">–</span>' : v < 0 ? `(${campoValor(-v)})` : campoValor(v));
  const mesesCtb = () => [...new Set([...Object.keys(S.ctb.dre), ...Object.keys(S.ctb.bal)])].sort();
  function verConta(k) {
    const ms = mesesCtb(), c = Contabil.plano(S.ctb.bal, ms).find((x) => x.codigo === k); if (!c) return;
    abrir(`<h2>${e(c.nome)}</h2><p class="desc">Conta ${e(c.codigo)} · ${c.analitica ? 'analítica, recebe lançamentos' : 'sintética, soma as contas de baixo'}</p>
      <div class="scroll"><table class="ctb"><thead><tr><th>Mês</th><th class="n">Saldo anterior</th><th class="n">Débito</th><th class="n">Crédito</th><th class="n">Saldo final</th></tr></thead><tbody>${ms.filter((m) => c.meses[m]).reverse().map((m) => { const x = c.meses[m]; return `<tr><td>${mesAno(m)}</td><td class="n">${cont(x.anterior)}</td><td class="n">${cont(x.debito)}</td><td class="n">${cont(x.credito)}</td><td class="n"><b>${cont(x.saldo)}</b></td></tr>`; }).join('')}</tbody></table></div>
      <p class="desc">Valores em reais. Entre parênteses, saldo negativo, como no balancete.</p>`);
  }

  // ---------------------------------------------------------------- gaveta e avisos
  let antes = null, presa = false;
  function abrir(html) { aberto = null; $('#drawer').classList.remove('largo'); if (!$('#drawer').classList.contains('open')) antes = document.activeElement; $('#dw').innerHTML = html; $('#drawer').classList.add('open'); document.body.classList.add('gaveta'); $('#drawer .pan').scrollTop = 0; $('#drawer .pan').focus(); }
  function fechar() {
    if (presa) return toast('Espere terminar: o pedido está em andamento.');
    $('#drawer').classList.remove('open', 'largo'); aberto = null; document.body.classList.remove('gaveta'); $('#dw').innerHTML = ''; if (antes && antes.isConnected) antes.focus(); pintar();
  }
  let tt; function toast(t) { const x = $('#toast'); x.textContent = t; x.classList.add('on'); clearTimeout(tt); tt = setTimeout(() => x.classList.remove('on'), 4500); }
  const roda = (t) => `<div class="roda" role="status"><i></i><span id="anda">${t}</span></div>`;
  const listaErros = (r) => `<div class="note bad" role="alert"><b>${e(r.mensagem || 'Não deu certo.')}</b>${(r.erros || []).length ? `<ul>${r.erros.map((x) => `<li>${typeof x === 'string' ? e(x) : `${e(x.o_que_fazer)} <span class="small">(${e(x.codigo)}: ${e(x.mensagem_oficial)})</span>`}</li>`).join('')}</ul>` : ''}</div>`;
  const tabela = (resumo) => `<dl class="rs">${resumo.split('\n').filter((l) => !l.startsWith('ATENÇÃO')).map((l) => { const i = l.indexOf(':'); return `<div class="${/^VALOR LÍQUIDO/.test(l) ? 'tot' : ''}"><dt>${e(i < 0 ? 'Nota' : l.slice(0, i))}</dt><dd>${e(i < 0 ? l : l.slice(i + 1).trim())}</dd></div>`; }).join('')}</dl>`;

  // Executa no motor mostrando o andamento e lembrando o pedido, caso a página feche no meio.
  async function motor(acao, dados, titulo, ctx = {}) {
    presa = true;
    abrir(`<h2>${titulo}</h2>${roda('Enviando o pedido.')}<p class="desc">Costuma levar menos de um minuto.</p>`);
    try {
      return await GH.executar(acao, dados, (fase, pedido) => {
        guarda.por('cs-notas-pedido', { pedido, acao, titulo, quando: Date.now(), ctx });
        const x = $('#anda'); if (x) x.textContent = fase === 'fila' ? 'Na fila para começar.' : acao === 'confirmar' ? 'Falando com o governo. Não feche esta página.' : 'Trabalhando.';
      });
    } finally { presa = false; localStorage.removeItem('cs-notas-pedido'); }
  }
  const falhou = (titulo, x) => abrir(`<h2>${titulo}</h2><div class="note bad" role="alert">${e(x.message || x)}</div><div class="acoes"><button class="btn" data-act="fechar">Fechar</button></div>`);

  // ---------------------------------------------------------------- emitir
  let atual = null;
  async function preparar(d) {
    atual = d;
    try {
      const dados = { ambiente: S.amb, cliente: d.cliente, valor: campoValor(d.valor), descricao: A.preencher(d.descricao, d.competencia), competencia: d.competencia, segunda_nota: d.segunda ? 'true' : 'false' };
      if (d.desconto) dados.desconto = campoValor(d.desconto);
      if (d.iss_retido) Object.assign(dados, { iss_retido: 'true', aliquota_iss: d.aliquota_iss });
      if (d.servico && Object.values(d.servico).some(Boolean)) dados.servico = d.servico;
      const r = await motor('preparar', dados, 'Preparando a nota');
      if (r.situacao === 'possivel_duplicidade') return abrir(`<h2>Já existe nota neste mês</h2><div class="note warn"><ul>${r.avisos.map((x) => `<li>${e(x)}</li>`).join('')}</ul></div><p class="desc">Se for a mesma cobrança, não emita de novo.</p><div class="acoes"><button class="btn pri" data-act="fechar">Não emitir</button><button class="btn" data-act="segunda">É outra nota mesmo, continuar</button></div>`);
      if (!r.ok) return abrir(`<h2>A nota não passou na conferência</h2>${listaErros(r)}<div class="acoes"><button class="btn pri" data-act="fechar">Corrigir</button></div>`);
      Object.assign(atual, { codigo: r.id_previa, ate: Date.now() + 29 * 60e3 });
      const av = r.resumo.split('\n').filter((l) => l.startsWith('ATENÇÃO: ')).map((l) => l.slice(9));
      abrir(`<h2>Confira a nota</h2>${tabela(r.resumo)}${av.length ? `<div class="note warn"><ul>${av.map((x) => `<li>${e(x)}</li>`).join('')}</ul></div>` : ''}${prod() && !S.indice.producao_liberada ? '<div class="note bad">A emissão valendo ainda está travada. Veja como liberar no Início.</div>' : ''}
        <form data-form="confirmar"><h3>E-mail ao cliente</h3>${camposEmail(emailPadrao(d.cliente, d.competencia, d.envio), true)}
        <div class="acoes"><button class="btn pri">${ic('check')}Confirmar emissão</button><button type="button" class="btn" data-act="fechar">Voltar sem emitir</button></div></form><p class="desc">Nada foi enviado ainda. Esta conferência vale por 30 minutos.</p>`);
    } catch (x) { falhou('A nota não foi preparada', x); }
  }
  function emailPadrao(cli, data, extra) {
    const c = clientes()[cli] || {}, v = { ...(c.envio || {}), ...Object.fromEntries(Object.entries(extra || {}).filter((x) => x[1])) };
    return { para: v.para || c.email || '', cc: v.cc || '', assunto: A.preencher(v.assunto || 'NF {mes}/{ano} | CARLOS SOUZA', data), mensagem: A.preencher(v.mensagem || MENSAGEM, data) };
  }
  function camposEmail(m, opcional) {
    const on = Outlook.ligado();
    return (opcional ? `<label class="ck" style="margin-top:12px"><input type="checkbox" name="mandar"${on ? ' checked' : ' disabled'}><span>Enviar por e-mail assim que a nota for autorizada</span></label>` : '') +
      (!on ? `<div class="note warn">Entre no Outlook para o sistema enviar a nota. <button type="button" class="btn sm" data-act="entrar-ms">Entrar agora</button></div>` : '') +
      (!prod() ? `<div class="note">No modo teste, o e-mail vai só para você${on ? ` (${e(Outlook.conta())})` : ''}, nunca para o cliente.</div>` : '') +
      `<div class="form"><label>Para<input class="f" name="para" inputmode="email" autocomplete="off" value="${e(m.para)}"></label><label>Cópia<input class="f" name="cc" inputmode="email" autocomplete="off" value="${e(m.cc)}"></label><label class="todo">Assunto<input class="f" name="assunto" value="${e(m.assunto)}"></label><label class="todo">Mensagem<textarea class="f" name="mensagem" rows="7">${e(m.mensagem)}</textarea></label></div>`;
  }
  function lerEmail(f) {
    const m = Object.fromEntries(['para', 'cc', 'assunto', 'mensagem'].map((k) => [k, f[k].value.trim()]));
    if (!emailOk(m.para) || (m.cc && !emailOk(m.cc))) { f[emailOk(m.para) ? 'cc' : 'para'].classList.add('erro'); throw new Error('Confira o endereço de e-mail.'); }
    if (!m.assunto) throw new Error('Falta o assunto do e-mail.');
    return m;
  }
  async function confirmar(f) {
    const d = atual, ctx = { amb: S.amb };
    if (!d || !d.codigo) return;
    if (Date.now() > d.ate) { toast('A conferência venceu. Preparando de novo.'); return preparar(d); }
    let mail = null;
    if (f.mandar && f.mandar.checked) {
      try { mail = lerEmail(f); await Outlook.acesso(); } catch (x) { return toast(x.message + ' A nota não foi emitida.'); }
    }
    const codigo = d.codigo; d.codigo = null;
    let r;
    try { r = await motor('confirmar', { codigo, frase: 'Confirmar emissão' }, 'Emitindo a nota', { rec: d.rec, amb: ctx.amb }); } catch (x) { carregar(); return falhou('Não consegui saber o resultado', x); }
    if (!r.ok) {
      carregar();
      const t = { incerta: 'O governo ainda não respondeu', rejeitada: 'O governo recusou a nota' }[r.situacao] || 'A nota não foi emitida';
      return abrir(`<h2>${t}</h2>${listaErros(r)}${r.situacao === 'incerta' ? '<p class="desc">Não emita outra. Espere uns 10 minutos e toque em Buscar no governo, em Notas emitidas.</p>' : ''}<div class="acoes"><button class="btn pri" data-act="fechar">Fechar</button></div>`);
    }
    await emitida(r, d, mail, ctx.amb);
  }
  async function emitida(r, d, mail, amb) {
    let obs = '';
    if (d.rec && amb === 'producao') {
      try { await gravarRecs((l) => { const x = l.find((y) => y.id === d.rec.id); if (x) (x.feitas ||= {})[d.rec.data] = r.chave; }, 'Nota recorrente emitida'); } catch (x) { obs += `<div class="note warn">A nota saiu, mas não consegui marcar a recorrência como feita. Use "Pular esta" no Início para ela não aparecer de novo.</div>`; }
    }
    await carregar();
    if (mail) {
      abrir(`<h2>Nota ${e(r.numero)} autorizada</h2>${roda('Enviando o e-mail.')}`);
      try { const para = await mandar(S.indice.notas.find((n) => n.chave === r.chave) || { chave: r.chave, numero: r.numero, ambiente: amb }, mail); obs += `<div class="note ok">E-mail enviado para ${e(para)}.</div>`; } catch (x) { obs += `<div class="note bad" role="alert"><b>A nota saiu, mas o e-mail não foi.</b> ${e(x.message)} Abra a nota e toque em Enviar por e-mail.</div>`; }
    }
    S.rascunho = {};
    abrir(`<h2>Nota ${e(r.numero)} autorizada</h2>${obs}<dl class="rs"><div><dt>Ambiente</dt><dd>${amb === 'producao' ? 'Valendo' : 'Teste, sem valor fiscal'}</dd></div><div><dt>Valor líquido</dt><dd>${brl(r.valor_liquido)}</dd></div><div><dt>Chave</dt><dd>${e(r.chave)}</dd></div></dl><div class="acoes"><button class="btn pri" data-act="pdf" data-c="${e(r.chave)}">Ver PDF</button><button class="btn" data-act="nota" data-i="${e(amb + '|' + r.id_dps)}">Abrir a nota</button><button class="btn" data-act="fechar">Fechar</button></div>`);
  }

  // ---------------------------------------------------------------- notas e envio
  // O número da DPS se repete entre teste e valendo: por isso o ambiente entra na busca.
  const doAmb = (id) => S.indice.notas.find((n) => idNota(n) === id);
  const achar = (chave) => S.indice.notas.find((n) => n.chave === chave);
  const nomeArq = (n, ext) => `NFS-e ${n.numero || n.chave}${n.ambiente === 'producao' ? '' : ' TESTE'}.${ext}`;
  function verNota(id) {
    const n = doAmb(id); if (!n) return;
    const s = sitNota(n), env = S.envios.filter((x) => x.chave === n.chave), vale = n.situacao === 'autorizada';
    abrir(`<h2>${n.numero ? 'Nota nº ' + e(n.numero) : 'Nota sem confirmação'}</h2><p style="margin-top:8px"><span class="st ${s[0]}">${s[1]}</span> ${n.ambiente === 'producao' ? '' : '<span class="st">Teste</span>'}</p>
      <dl class="rs"><div><dt>Cliente</dt><dd>${e(n.tomador_nome)}<br><span class="muted small">${doc(n.tomador_documento)}</span></dd></div><div><dt>Descrição</dt><dd>${e(n.descricao)}</dd></div><div><dt>Emissão</dt><dd>${br(n.emitida_em)}</dd></div><div><dt>Competência</dt><dd>${br(n.competencia)}</dd></div><div class="tot"><dt>Valor</dt><dd>${brl(n.valor_bruto)}</dd></div>${n.chave ? `<div><dt>Chave de acesso</dt><dd>${e(n.chave)}</dd></div>` : ''}</dl>
      <div class="acoes">${n.pdf ? `<button class="btn pri" data-act="pdf" data-c="${e(n.chave)}">Ver PDF</button>` : ''}${n.pdf && n.xml ? `<button class="btn" data-act="enviar" data-c="${e(n.chave)}">${ic('mail')}Enviar por e-mail</button>` : ''}${n.xml ? `<button class="btn" data-act="xml" data-c="${e(n.chave)}">${ic('down')}XML</button>` : ''}
        <button class="btn" data-act="consultar" data-i="${e(idNota(n))}">Conferir no governo</button>${n.chave && n.ambiente === 'producao' ? `<a class="btn" target="_blank" rel="noopener noreferrer" href="https://www.nfse.gov.br/ConsultaPublica/?tpc=1&amp;chave=${encodeURIComponent(n.chave)}">Portal nacional</a>` : ''}${vale ? `<button class="btn bad" data-act="cancelar" data-c="${e(n.chave)}">Cancelar a nota</button>` : ''}</div>
      <h3>Envios por e-mail</h3>${env.length ? env.map((x) => `<div class="it"><div class="tx"><b>${e(x.para)}</b><span>${new Date(x.quando).toLocaleString('pt-BR', { dateStyle: 'short', timeStyle: 'short' })} · ${e(x.assunto)}</span></div></div>`).join('') : '<p class="desc">Nenhum envio registrado por aqui.</p>'}`);
  }
  function telaEnviar(chave) {
    const n = achar(chave); if (!n) return;
    const cli = Object.keys(clientes()).find((k) => so(clientes()[k].documento) === n.tomador_documento), v = envioDe(chave);
    abrir(`<h2>Enviar a nota ${e(n.numero)}</h2>${n.situacao === 'cancelada' ? '<div class="note bad">Esta nota está cancelada.</div>' : ''}${v ? `<div class="note warn">Esta nota já foi enviada para ${e(v.para)} em ${br(v.quando)}.</div>` : ''}<form data-form="enviar" data-c="${e(chave)}">${camposEmail(emailPadrao(cli, n.competencia))}
      <div class="form"><label class="todo">Trocar o PDF pelo baixado no portal (opcional)<input class="f" type="file" name="outro" accept="application/pdf"></label></div><p class="desc">Vão em anexo o PDF e o XML da nota.</p><div class="acoes"><button class="btn pri"${Outlook.ligado() ? '' : ' disabled'}>${ic('mail')}Enviar agora</button></div></form>`);
  }
  // Envia e registra. No modo teste, o destinatário é sempre a própria conta.
  async function mandar(n, m, outro) {
    const teste = n.ambiente !== 'producao', para = teste ? Outlook.conta() : m.para;
    if (!n.pdf || !n.xml) throw new Error('Os arquivos da nota ainda não estão prontos.');
    const [pdf, xml] = await Promise.all([outro || GH.arquivo(n.pdf), GH.arquivo(n.xml)]);
    const comTipo = (b, tipo) => new Blob([b], { type: tipo });
    await Outlook.enviar({ para, cc: teste ? '' : m.cc, assunto: (teste ? '[TESTE] ' : '') + m.assunto, mensagem: m.mensagem, anexos: [{ nome: nomeArq(n, 'pdf'), blob: comTipo(pdf, 'application/pdf') }, { nome: nomeArq(n, 'xml'), blob: comTipo(xml, 'application/xml') }] });
    const reg = { chave: n.chave, para, cc: teste ? '' : m.cc, assunto: m.assunto, quando: new Date().toISOString() };
    S.envios.push(reg);
    try { S.envios = await GH.gravar('app/envios.json', (l) => { l.push(reg); }, 'Nota enviada por e-mail', []); } catch (x) { toast('E-mail enviado, mas não consegui registrar o envio.'); }
    return para;
  }
  // ---------------------------------------------------------------- documentos na tela
  const nomeDoc = (n) => { const t = String(n || 'Documento').replace(/\.[a-z0-9]{2,4}$/i, '').replace(/_+/g, ' ').replace(/\s*69388555000159/g, '').replace(/\s+-\s+/g, ': ').trim(); return t.charAt(0).toUpperCase() + t.slice(1); };
  const baixarBlob = (blob, nome) => { const u = URL.createObjectURL(blob); Object.assign(document.createElement('a'), { href: u, download: nome }).click(); setTimeout(() => URL.revokeObjectURL(u), 120e3); };
  const ePdf = (a) => /\.pdf$/i.test(a.name || ''), lidos = new Map();
  async function pegar(id, a) { const k = id + a.id; if (!lidos.has(k)) lidos.set(k, (await Outlook.anexo(id, a)).blob); return lidos.get(k); }
  // De vários anexos, a conta é o que tem "guia" no nome.
  const aGuia = (l) => (l.length === 1 ? l[0] : l.find((a) => /guia|boleto|darf/i.test(a.name)));
  let aberto = null;
  async function visualizar(titulo, obter, { voltar, extra = '' } = {}) {
    const eu = { voltar };
    abrir(`<h2>${e(titulo)}</h2>${extra}<div class="acoes">${voltar ? '<button class="btn" data-act="voltar-doc">Voltar</button>' : ''}<button class="btn" data-act="zoom" aria-pressed="false" disabled>${ic('search')}Ampliar</button><button class="btn" data-act="baixar-doc" disabled>${ic('down')}Baixar</button></div><div class="folhas" tabindex="0" aria-label="Documento">${roda('Abrindo o documento.')}</div>`);
    $('#drawer').classList.add('largo'); aberto = eu;
    try {
      Object.assign(eu, await obter());
      if (aberto !== eu) return;
      await Leitor.desenhar(eu.blob, $('#dw .folhas'));
      if (aberto === eu) $$('#dw .acoes .btn').forEach((b) => { b.disabled = false; });
    } catch (x) {
      if (aberto !== eu) return;
      const b = $('#dw [data-act=baixar-doc]'); if (b) b.disabled = !eu.blob;
      $('#dw .folhas').innerHTML = `<div class="note bad" role="alert" style="margin:0">${e(x.codigo ? x.message : 'Não consegui mostrar este documento.' + (eu.blob ? ' Use Baixar.' : ' Tente de novo.'))}</div>`;
    }
  }
  const conta = (id) => (S.mail ? Resumo.obrigacoes(S.mail.docs, S.mail.avulsas, S.mail.banco, A.hoje()).find((o) => o.email === id) : null);
  // Só devolve o código de conta em aberto e com o valor igual ao do e-mail.
  const codigoDe = (o) => { const g = o && S.guias[o.email], c = g && g.codigo; return c && !S.lixo.has(o.email) && o.situacao !== 'pago' && (o.valor == null || c.valor == null || Math.abs(c.valor - o.valor) < 0.01) ? c : null; };
  function quadroCodigo(o) {
    const site = (pri) => (o.site ? `<button class="btn${pri ? ' pri' : ''}" data-act="cobranca" data-m="${e(o.email)}">${o.situacao === 'pago' && o.site === 'Pagar no site' ? 'Ver no site' : e(o.site)}</button>` : '');
    if (o.situacao === 'pago') return `<div class="note ok">Esta conta já foi paga em ${br(o.pago_em)}. Não pague de novo.</div>${o.site ? `<div class="acoes">${site()}</div>` : ''}`;
    const lixo = S.lixo.has(o.email) ? '<div class="note warn"><b>Este e-mail estava no Lixo Eletrônico.</b> Confira o favorecido no banco antes de pagar.</div>' : '';
    if (o.site && !codigoDe(o)) return lixo + `<div class="cod"><span class="muted small">${brl(o.valor)}${o.vencimento ? ' · vence ' + br(o.vencimento) : ''}</span><b>Esta conta é paga pela página da cobrança.</b>${site(true)}</div>`;
    if (lixo) return lixo;
    const c = codigoDe(o), velha = o.situacao === 'vencido' && !o.site ? '<div class="note bad">Esta guia já venceu. Peça outra ao contador, com o valor atualizado.</div>' : '';
    if (!c) return velha + '<div class="note warn">Não consegui ler o código desta guia com segurança. Use o que está no documento.</div>';
    return velha + `<div class="cod"><span class="muted small">Código de barras · ${brl(c.valor ?? o.valor)}${o.vencimento ? ' · vence ' + br(o.vencimento) : ''}</span><b>${e(c.mostrar)}</b><button class="btn pri" data-act="copiar" data-m="${e(o.email)}">Copiar código</button> ${site()}</div>`;
  }
  async function verAnexo(id, a, titulo, voltar) {
    if (!ePdf(a)) return baixarBlob(await pegar(id, a), a.name);
    const o = conta(id), guia = o && (!voltar || /guia/i.test(a.name));
    return visualizar(titulo, async () => ({ blob: await pegar(id, a), nome: a.name }), { voltar, extra: guia ? quadroCodigo(o) : '' });
  }
  // Conta ou nota que chega só com um link: a mesma tela, com os dados e o botão do link.
  function semAnexo(id, titulo, url) {
    const o = url ? null : conta(id), dados = o ? [['Valor', brl(o.valor)], o.vencimento && ['Vencimento', br(o.vencimento)], o.pago_em && ['Pago em', br(o.pago_em)]].filter(Boolean) : [];
    abrir(`<h2>${e(titulo)}</h2>${dados.length ? `<dl class="rs">${dados.map((x) => `<div><dt>${x[0]}</dt><dd>${x[1]}</dd></div>`).join('')}</dl>` : ''}${o ? quadroCodigo(o) : ''}
      <p class="desc">O e-mail não trouxe o documento em anexo, só um link. Ele abre em outra aba.</p>${url ? `<div class="acoes"><a class="btn pri" target="_blank" rel="noopener noreferrer" href="${e(url)}">Ver nota no site</a></div>` : ''}`);
  }
  // Abre a guia, se for uma conta, ou a lista, se o e-mail trouxer vários documentos.
  async function documento(b) {
    const { m: id, t: titulo, guia, u } = b.dataset;
    if (!S.comAnexo.has(id)) return semAnexo(id, titulo, u);
    const l = await Outlook.anexos(id), certo = l.length === 1 ? l[0] : guia ? aGuia(l) : null;
    if (certo) return verAnexo(id, certo, titulo);
    const lista = () => { abrir(`<h2>${e(titulo)}</h2>${l.length ? l.map((a, i) => `<div class="it"><div class="tx"><b>${e(nomeDoc(a.name))}</b></div><div class="ac"><button class="btn sm" data-act="anexo" data-n="${i}">Abrir</button></div></div>`).join('') : '<p class="empty">Este e-mail não tem documento anexado.</p>'}`); aberto = { id, l, lista }; };
    lista();
  }
  // Lê as guias em aberto depois dos e-mails, para o código, o valor e o vencimento já saírem na lista.
  async function lerGuias(mail) {
    const h = A.hoje(), semValor = mail.docs.filter((d) => /^DCTFWeb/.test(d.documento) && d.valor == null && d.recebido >= A.somar(h, -45)).map((d) => d.id);
    const abertas = Resumo.obrigacoes(mail.docs, mail.avulsas, mail.banco, h).filter((o) => o.situacao !== 'pago' && o.email).map((o) => o.email);
    const ids = [...new Set([...semValor, ...abertas])];
    await Promise.all(ids.map(async (id) => {
      try {
        if (!S.guias[id]) {
          let t;
          if (S.comAnexo.has(id)) { const a = aGuia(await Outlook.anexos(id)); if (!a || !ePdf(a)) return; t = await Leitor.texto(await pegar(id, a)); } else t = await Outlook.corpo(id);
          S.guias[id] = { codigo: Codigo.achar(t), vencimento: Codigo.vencimento(t) };
        }
        const d = mail.docs.find((x) => x.id === id && x.valor == null), g = S.guias[id];
        if (d && g.codigo) { d.valor = g.codigo.valor; d.vencimento ||= g.vencimento; }
      } catch (x) { console.warn('Guia:', x.message); }
    }));
    if (ids.length && S.mail === mail && tela() === 'semana' && !$('#drawer').classList.contains('open')) pintar();
  }

  // ---------------------------------------------------------------- formulários de cliente e recorrência
  function telaCliente(k) {
    const c = clientes()[k] || {}, n = c.endereco || {}, v = c.envio || {};
    abrir(`<h2>${k ? e(c.nome) : 'Novo cliente'}</h2><form data-form="cliente" data-k="${e(k || '')}"><div class="form"><label>CNPJ ou CPF<input class="f" name="documento" required value="${e(c.documento ? doc(so(c.documento)) : '')}"></label><div class="lb"><span>&nbsp;</span><button type="button" class="btn" data-act="cnpj">${ic('search')}Buscar dados do CNPJ</button></div>
      <label class="todo">Razão social<input class="f" name="nome" required value="${e(c.nome)}"></label><label>CEP<input class="f" name="cep" inputmode="numeric" required value="${e(n.cep)}"></label><label>Endereço<input class="f" name="logradouro" required value="${e(n.logradouro)}"></label><label>Número<input class="f" name="numero" required value="${e(n.numero)}"></label><label>Complemento<input class="f" name="complemento" value="${e(n.complemento)}"></label><label>Bairro<input class="f" name="bairro" required value="${e(n.bairro)}"></label><label>Cidade<input class="f" name="cidade" required value="${e(n.cidade)}"></label><label>Código IBGE da cidade<input class="f" name="municipio_ibge" inputmode="numeric" required value="${e(n.municipio_ibge)}"></label><label>E-mail que sai na nota<input class="f" name="email" inputmode="email" value="${e(c.email)}"></label></div>
      <h3>E-mail com a nota</h3><div class="form"><label>Enviar para<input class="f" name="para" inputmode="email" required value="${e(v.para || c.email)}"></label><label>Cópia<input class="f" name="cc" inputmode="email" value="${e(v.cc)}"></label><label class="todo">Assunto<input class="f" name="assunto" value="${e(v.assunto || 'NF {mes}/{ano} | CARLOS SOUZA')}"></label><label class="todo">Mensagem<textarea class="f" name="mensagem" rows="7">${e(v.mensagem || MENSAGEM)}</textarea><span class="small">{mes}, {ano} e {nome_do_mes} são trocados pela competência da nota.</span></label></div>
      <div class="acoes"><button class="btn pri">Salvar cliente</button>${k ? `<button type="button" class="btn bad" data-act="apagar-cliente" data-k="${e(k)}">Apagar</button>` : ''}</div></form>`);
  }
  async function buscarCnpj(f) {
    const d = so(f.documento.value);
    if (d.length !== 14) return toast('Digite o CNPJ completo.');
    try {
      const r = await fetch('https://brasilapi.com.br/api/cnpj/v1/' + d); if (!r.ok) throw 0;
      const j = await r.json(), por = (k, v) => { if (v) f[k].value = v; };
      por('nome', j.razao_social); por('cep', String(j.cep || '').padStart(8, '0')); por('logradouro', [j.descricao_tipo_de_logradouro, j.logradouro].filter(Boolean).join(' ')); por('numero', j.numero); por('complemento', j.complemento); por('bairro', j.bairro); por('cidade', j.municipio); por('municipio_ibge', j.codigo_municipio_ibge); por('email', (j.email || '').toLowerCase());
      toast('Dados preenchidos. Confira antes de salvar.');
    } catch (x) { toast('Não achei esse CNPJ. Preencha os dados à mão.'); }
  }
  async function buscarCep(f) {
    const c = so(f.cep.value); if (c.length !== 8 || f.municipio_ibge.value) return;
    try { const j = await (await fetch(`https://viacep.com.br/ws/${c}/json/`)).json(); if (j.erro) return; for (const [k, v] of [['logradouro', j.logradouro], ['bairro', j.bairro], ['cidade', j.localidade], ['municipio_ibge', j.ibge]]) if (v && !f[k].value) f[k].value = v; } catch (x) { /* preenche à mão */ }
  }
  function telaRec(id) {
    const r = S.recs.find((x) => x.id === id) || { unidade: 'mes', intervalo: 1, dia: 20, dia_semana: 5, ajuste: 'antes', inicio: A.hoje(), descricao: 'Serviços prestados entre {primeiro_dia} e {ultimo_dia}', ativa: true };
    const op = (l, v) => l.map(([a, b]) => `<option value="${a}"${String(a) === String(v) ? ' selected' : ''}>${b}</option>`).join(''), freq = `${r.unidade}:${r.intervalo}`, prontas = [['semana:1', 'Toda semana'], ['semana:2', 'A cada 2 semanas'], ['mes:1', 'Todo mês'], ['mes:2', 'A cada 2 meses'], ['mes:3', 'A cada 3 meses'], ['mes:6', 'A cada 6 meses'], ['mes:12', 'Uma vez por ano']];
    abrir(`<h2>${id ? 'Editar recorrência' : 'Nova recorrência'}</h2><form data-form="rec" data-id="${e(id || '')}"><div class="form"><label class="todo">Cliente<select class="f" name="cliente">${op(Object.keys(clientes()).map((k) => [e(k), e(nomeCli(k))]), r.cliente)}</select></label>
      <label>Valor (R$)<input class="f valor" name="valor" inputmode="decimal" required value="${campoValor(r.valor)}"></label><label>Frequência<select class="f" name="freq">${op(prontas.some((x) => x[0] === freq) ? prontas.concat([['outra', 'Outra']]) : prontas.concat([['outra', 'Outra']]), prontas.some((x) => x[0] === freq) ? freq : 'outra')}</select></label>
      <label data-so="outra">Repetir a cada<input class="f" name="intervalo" type="number" min="1" max="52" value="${+r.intervalo || 1}"></label><label data-so="outra">Período<select class="f" name="unidade">${op([['semana', 'semanas'], ['mes', 'meses']], r.unidade)}</select></label>
      <label data-so="mes">Dia do mês<select class="f" name="dia">${op(Array.from({ length: 30 }, (_, i) => [i + 1, i + 1]).concat([[31, 'Último dia']]), r.dia || 20)}</select></label><label data-so="semana">Dia da semana<select class="f" name="dia_semana">${op(A.SEMANA.map((x, i) => [i, x]), r.dia_semana ?? 5)}</select></label>
      <label>Quando cair<select class="f" name="ajuste"></select></label><label>Começa em<input class="f" type="date" name="inicio" required value="${e(r.inicio)}"></label><label>Termina em (opcional)<input class="f" type="date" name="fim" value="${e(r.fim)}"></label>
      <label class="todo">Descrição do serviço<textarea class="f" name="descricao" required maxlength="2000">${e(r.descricao)}</textarea></label></div>
      <h3>Próximas datas</h3><p class="desc" id="datas"></p>
      <div class="acoes"><button class="btn pri">Salvar recorrência</button>${id ? `<button type="button" class="btn bad" data-act="apagar-rec" data-id="${e(id)}">Apagar</button>` : ''}</div></form>`);
    ajustarRec($('#dw form'), r.ajuste);
  }
  const lerRec = (f) => { const [u, n] = f.freq.value === 'outra' ? [f.unidade.value, f.intervalo.value] : f.freq.value.split(':'); return { cliente: f.cliente.value, valor: numero(f.valor.value), descricao: f.descricao.value.trim(), unidade: u, intervalo: Math.max(1, parseInt(n, 10) || 1), dia: +f.dia.value, dia_semana: +f.dia_semana.value, ajuste: f.ajuste.value, inicio: f.inicio.value, fim: f.fim.value }; };
  function ajustarRec(f, forcar) {
    const r = lerRec(f), a = forcar || f.ajuste.value, d = r.dia === 31 ? 'no último dia' : 'no dia ' + r.dia;
    const l = r.unidade === 'mes' ? [['antes', `No dia útil anterior ao dia ${r.dia === 31 ? 'final' : r.dia}`], ['util_antes', `${d[0].toUpperCase() + d.slice(1)}; se não for útil, antes`], ['util_depois', `${d[0].toUpperCase() + d.slice(1)}; se não for útil, depois`], ['exato', `Sempre ${d}`]] : [['util_antes', 'Se for feriado, antes'], ['util_depois', 'Se for feriado, depois'], ['exato', 'Sempre nesse dia']];
    f.ajuste.innerHTML = l.map(([v, t]) => `<option value="${v}"${v === a ? ' selected' : ''}>${t}</option>`).join('');
    $$('[data-so]', f).forEach((x) => { x.hidden = x.dataset.so !== r.unidade && !(x.dataset.so === 'outra' && f.freq.value === 'outra'); });
    const p = A.ocorrencias(lerRec(f), null, 400).filter((x) => x >= A.hoje()).slice(0, 5);
    $('#datas').textContent = p.length ? p.map(br).join(', ') : 'Nenhuma data com essas regras.';
  }

  // ---------------------------------------------------------------- ações
  const FORM = {
    async chave(f) { await GH.entrar(f.token.value.trim()); f.reset(); toast('GitHub ligado.'); await carregar(); avisosAgenda(); },
    async emitir(f) {
      const g = (k) => f[k].value.trim(), v = numero(g('valor'));
      S.rascunho = { cliente: g('cliente'), valor: g('valor'), competencia: g('competencia'), descricao: g('descricao'), desconto: g('desconto'), aliquota_iss: g('aliquota_iss'), iss_retido: f.iss_retido.checked, codigo_nacional: g('codigo_nacional'), codigo_municipal: g('codigo_municipal'), nbs: g('nbs') };
      if (!(v > 0)) { f.valor.classList.add('erro'); f.valor.focus(); throw new Error('Informe o valor da nota.'); }
      const r = S.rascunho;
      S.rascunho.extra = !!(r.desconto || r.iss_retido || r.codigo_nacional);
      await preparar({ cliente: r.cliente, valor: v, descricao: r.descricao, competencia: r.competencia, desconto: r.desconto ? numero(r.desconto) : 0, iss_retido: r.iss_retido, aliquota_iss: r.aliquota_iss, servico: { codigo_nacional: so(r.codigo_nacional), codigo_municipal: so(r.codigo_municipal), nbs: so(r.nbs) } });
    },
    confirmar,
    async enviar(f) {
      const m = lerEmail(f), n = achar(f.dataset.c), outro = f.outro.files[0];
      await Outlook.acesso(); presa = true; abrir(`<h2>Enviar a nota ${e(n.numero)}</h2>${roda('Enviando o e-mail.')}`);
      let para; try { para = await mandar(n, m, outro); } catch (x) { presa = false; return falhou('O e-mail não foi enviado', x); }
      presa = false; fechar(); toast('E-mail enviado para ' + para + '.');
    },
    async cliente(f) {
      const g = (k) => f[k].value.trim(), d = so(g('documento'));
      if (![11, 14].includes(d.length)) throw new Error('O CNPJ deve ter 14 caracteres e o CPF, 11.');
      if (so(g('cep')).length !== 8) throw new Error('O CEP deve ter 8 números.');
      if (so(g('municipio_ibge')).length !== 7) throw new Error('O código IBGE da cidade deve ter 7 números.');
      if (!emailOk(g('para')) || (g('cc') && !emailOk(g('cc'))) || (g('email') && !emailOk(g('email')))) throw new Error('Confira os endereços de e-mail.');
      const igual = Object.keys(clientes()).find((x) => so(clientes()[x].documento) === d);
      if (igual && igual !== f.dataset.k) throw new Error('Já existe um cliente com esse documento: ' + nomeCli(igual) + '.');
      const c = { documento: d, nome: g('nome'), email: g('email'), endereco: { logradouro: g('logradouro'), numero: g('numero'), complemento: g('complemento'), bairro: g('bairro'), cep: so(g('cep')), cidade: g('cidade'), municipio_ibge: so(g('municipio_ibge')) }, envio: { para: g('para'), cc: g('cc'), assunto: g('assunto'), mensagem: g('mensagem') } };
      const base = g('nome').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 30) || 'cliente';
      S.empresa = await GH.gravar('empresa.json', (x) => { x.clientes ||= {}; let k = f.dataset.k || base; for (let i = 2; !f.dataset.k && x.clientes[k]; i++) k = `${base}-${i}`; x.clientes[k] = c; }, 'Cadastro de cliente');
      fechar(); toast('Cliente salvo.');
    },
    async rec(f) {
      const r = lerRec(f), id = f.dataset.id;
      if (!(r.valor > 0)) throw new Error('Informe o valor da nota.');
      if (!r.cliente) throw new Error('Cadastre um cliente antes.');
      if (r.fim && r.fim < r.inicio) throw new Error('A data final vem antes da inicial.');
      r.valor = r.valor.toFixed(2);
      await gravarRecs((l) => { const x = l.find((y) => y.id === id); if (x) Object.assign(x, r); else l.push({ id: `${r.cliente}-${Date.now().toString(36)}`, ...r, ativa: true, feitas: {}, puladas: [] }); }, 'Recorrência salva');
      fechar(); toast('Recorrência salva.');
    },
    async ibs(f) {
      const v = Object.fromEntries(['cst', 'classificacao', 'indicador_operacao', 'indicador_consumidor_final'].map((k) => [k, f[k].value.trim()])), n = Object.values(v).filter(Boolean).length;
      if (n && n < 4) throw new Error('Preencha os quatro códigos, ou deixe todos vazios.');
      S.empresa = await GH.gravar('empresa.json', (x) => { x.ibscbs = v; }, 'Códigos de IBS/CBS'); pintar(); toast('Códigos salvos.');
    },
    async simples(f) {
      const v = { regime_ibscbs: f.regime_ibscbs.value, atividade: f.atividade.value, ...(f.segurar.checked ? { envio: 'nao' } : {}) };
      if (!v.regime_ibscbs !== !v.atividade) throw new Error('Preencha os dois códigos, ou deixe os dois vazios.');
      S.empresa = await GH.gravar('empresa.json', (x) => { x.simples = v; }, 'Códigos do Simples'); pintar(); toast('Códigos salvos.');
    },
    async padrao(f) { S.empresa = await GH.gravar('empresa.json', (x) => { for (const k of ['codigo_nacional', 'codigo_municipal', 'nbs', 'aliquota_simples']) x.servico_padrao[k] = f[k].value.trim(); }, 'Padrão das notas'); toast('Padrão salvo.'); },
    async cancelar(f) {
      const r = await motor('cancelar', { ambiente: achar(f.dataset.c).ambiente, chave: f.dataset.c, motivo: f.motivo.value, justificativa: f.just.value.trim() }, 'Preparando o cancelamento');
      if (!r.id_previa) return abrir(`<h2>Não deu para cancelar</h2>${listaErros(r)}<div class="acoes"><button class="btn" data-act="fechar">Fechar</button></div>`);
      atual = { cancelar: r.id_previa };
      abrir(`<h2>Confira o cancelamento</h2><div class="note bad"><b>O cancelamento não pode ser desfeito.</b></div>${tabela(r.resumo)}<div class="acoes"><button class="btn bad" data-act="confirmar-cancelamento">Confirmar cancelamento</button><button class="btn pri" data-act="fechar">Manter a nota</button></div>`);
    },
  };

  const ACAO = {
    menu() { const on = document.body.classList.toggle('menu'); $('#mbtn').setAttribute('aria-expanded', on); },
    ocultar() {
      if (presa) return toast('Espere terminar: o pedido está em andamento.');
      const sim = !Oculto.ligado(); Oculto.por(sim); fechar(); toast(sim ? 'Valores ocultos. Continuam assim até você tocar no olho de novo.' : 'Valores visíveis.');
    },
    fechar, tema() { const t = document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark'; document.documentElement.dataset.theme = t; localStorage.setItem('cs-notas-tema', t); pintar(); },
    modo(b) { S.amb = b.dataset.v; localStorage.setItem('cs-notas-amb', S.amb); pintar(); },
    ver(b) { S.ver = b.dataset.v; pintar(); },
    atualizar: () => carregar(true), 'entrar-ms': () => Outlook.entrar(), 'ler-mail': () => { lerMail(); pintar(); },
    'ctb-ver'(b) { S.ctbVer = b.dataset.v; pintar(); }, 'ctb-ano'(b) { S.ctbAno = b.dataset.v; pintar(); }, 'ctb-de-novo'() { S.ctb = null; pintar(); }, conta: (b) => verConta(b.dataset.k),
    semana(b) { S.semana = Math.max(0, S.semana + +b.dataset.n); pintar(); },
    'sair-gh'() { GH.sair(); localStorage.removeItem('cs-notas-dados'); Object.assign(S, { carregado: false, erro: '' }); pintar(); },
    'sair-ms'() { Outlook.sair(); S.mail = null; S.ctb = null; pintar(); },
    agenda(b) { guarda.por('cs-notas-agenda', b.checked); if (b.checked) avisosAgenda(); toast(b.checked ? 'Avisos ligados.' : 'Avisos desligados. Os que já estão na agenda continuam lá.'); },
    cliente: (b) => telaCliente(b.dataset.k), rec: (b) => telaRec(b.dataset.id), nota: (b) => verNota(b.dataset.i), enviar: (b) => telaEnviar(b.dataset.c),
    cnpj: (b) => buscarCnpj(b.form), 'emitir-para'(b) { S.rascunho = { cliente: b.dataset.k }; location.hash = 'emitir'; },
    pdf: (b) => { const n = achar(b.dataset.c); return visualizar(`Nota nº ${n.numero}`, async () => ({ blob: await GH.arquivo(n.pdf), nome: nomeArq(n, 'pdf') }), { voltar: () => verNota(idNota(n)) }); }, async xml(b) { const n = achar(b.dataset.c); baixarBlob(await GH.arquivo(n.xml), nomeArq(n, 'xml')); },
    'doc-ctb'(b) { const x = S.ctb.docs[b.dataset.k][+b.dataset.n]; return verAnexo(x.id, x.a, `${x.nome} de ${mesAno(b.dataset.k)}`); },
    documento, anexo: (b) => { const { id, l, lista } = aberto, a = l[+b.dataset.n]; return verAnexo(id, a, nomeDoc(a.name), lista); },
    'voltar-doc': () => aberto.voltar(), 'baixar-doc': () => baixarBlob(aberto.blob, aberto.nome),
    zoom(b) { const on = $('#dw .folhas').classList.toggle('zoom'); b.setAttribute('aria-pressed', on); b.lastChild.textContent = on ? 'Reduzir' : 'Ampliar'; },
    async cobranca(b) {
      const w = window.open('', '_blank');
      try { const u = await Outlook.linkCobranca(b.dataset.m); if (!u) throw new Error('Não achei o link da cobrança neste e-mail.'); if (w) { w.opener = null; w.location = u; } else location.assign(u); } catch (x) { if (w) w.close(); throw x; }
    },
    async copiar(b) {
      const o = conta(b.dataset.m), c = codigoDe(o); if (!c) throw new Error('Não achei o código desta conta.');
      try { await navigator.clipboard.writeText(c.linha); } catch (x) { throw new Error('O navegador não deixou copiar. Abra a guia e copie o código de lá.'); }
      toast(`Código copiado: ${o.nome}, ${brl(c.valor ?? o.valor)}. Cole no banco, em pagar boleto.`);
    },
    segunda: () => preparar({ ...atual, segunda: true }),
    aprovar(b) { const r = S.recs.find((x) => x.id === b.dataset.id); return preparar({ cliente: r.cliente, valor: +r.valor, descricao: r.descricao, competencia: A.hoje(), envio: r.enviar, rec: { id: r.id, data: b.dataset.d } }); },
    async pular(b) { if (!duas(b, 'Pular mesmo?')) return; await gravarRecs((l) => { (l.find((x) => x.id === b.dataset.id).puladas ||= []).push(b.dataset.d); }, 'Recorrência pulada'); pintar(); },
    async pausar(b) { await gravarRecs((l) => { const r = l.find((x) => x.id === b.dataset.id); r.ativa = !r.ativa; if (r.ativa && r.inicio < A.hoje()) r.inicio = A.hoje(); }, 'Recorrência pausada ou retomada'); pintar(); },
    async 'apagar-rec'(b) { if (!duas(b, 'Apagar mesmo?')) return; await gravarRecs((l) => l.filter((x) => x.id !== b.dataset.id), 'Recorrência apagada'); fechar(); },
    async 'apagar-cliente'(b) {
      if (S.recs.some((r) => r.cliente === b.dataset.k)) throw new Error('Este cliente tem recorrência. Apague a recorrência antes.');
      if (!duas(b, 'Apagar mesmo?')) return;
      S.empresa = await GH.gravar('empresa.json', (x) => { delete x.clientes[b.dataset.k]; }, 'Cliente apagado'); fechar();
    },
    async sincronizar() { const r = await motor('sincronizar', { ambiente: S.ver }, 'Buscando suas notas no governo'); await carregar(); if (!r.ok) return falhou('A busca não terminou', r.mensagem); fechar(); toast(r.mensagem); },
    async testar() { const r = await motor('testar', { ambiente: S.amb }, 'Testando a conexão'); await carregar(); if (!r.ok) return falhou('O teste não passou', r.mensagem); fechar(); toast(r.mensagem); },
    async consultar(b) { const n = doAmb(b.dataset.i), r = await motor('consultar', { ambiente: n.ambiente, identificador: n.chave || n.id_dps }, 'Conferindo no governo'); await carregar(); if (!r.ok) return falhou('A consulta não deu certo', r.mensagem); if (doAmb(idNota(n))) verNota(idNota(n)); else fechar(); toast(r.mensagem || 'Conferida: ' + r.situacao + '.'); },
    cancelar(b) { const n = achar(b.dataset.c); abrir(`<h2>Cancelar a nota ${e(n.numero)}</h2><div class="note warn">Combine antes com o cliente e o contador. Depois do prazo da prefeitura, o cancelamento é recusado.</div><form data-form="cancelar" data-c="${e(n.chave)}" class="form col"><label>Motivo<select class="f" name="motivo"><option value="1">Erro na emissão</option><option value="2">Serviço não prestado</option><option value="9">Outro</option></select></label><label>Justificativa (de 15 a 255 letras)<textarea class="f" name="just" minlength="15" maxlength="255" required></textarea></label><div class="acoes"><button class="btn pri">Continuar</button><button type="button" class="btn" data-act="fechar">Desistir</button></div></form>`); },
    async 'confirmar-cancelamento'() { const id = atual.cancelar; atual = null; const r = await motor('confirmar', { codigo: id, frase: 'Confirmar cancelamento' }, 'Cancelando a nota'); await carregar(); if (!r.ok) return abrir(`<h2>A nota não foi cancelada</h2>${listaErros(r)}<div class="acoes"><button class="btn" data-act="fechar">Fechar</button></div>`); fechar(); toast('Nota cancelada.'); },
  };
  // Pede um segundo toque para ações que apagam ou pulam algo.
  function duas(b, t) { if (b.dataset.certeza) return true; b.dataset.certeza = 1; const o = b.textContent; b.textContent = t; setTimeout(() => { if (b.isConnected) { b.textContent = o; delete b.dataset.certeza; } }, 4000); return false; }
  async function rodar(alvo, f) {
    const b = alvo.matches('form') ? alvo.querySelector('.btn.pri') : alvo;
    if (b && b.disabled) return;
    if (b) b.disabled = true;
    try { await f(); } catch (x) {
      if (x.codigo === 'login') pintar();
      if ($('#drawer .roda')) falhou('Não deu certo', x); else toast(x.message);
    } finally { if (b && b.isConnected) b.disabled = false; }
  }
  // Com os valores ocultos, não abre documento nem código de barras (mostram valores) e não emite nem cancela nota sem ver o valor.
  const TRANCA = ['documento', 'anexo', 'doc-ctb', 'pdf', 'xml', 'baixar-doc', 'copiar', 'cobranca', 'aprovar', 'segunda', 'cancelar', 'confirmar-cancelamento'], AVISO_OCULTO = 'Os valores estão ocultos. Para isso, toque antes no olho, no topo da tela.';
  document.addEventListener('click', (ev) => {
    const fora = ev.target.closest('#drawer a[target=_blank], #view a[target=_blank]');
    if (fora && Oculto.ligado() && /nfse|conexa/i.test(fora.href) && !/github\.com/.test(fora.host)) { ev.preventDefault(); return toast(AVISO_OCULTO); }
    const b = ev.target.closest('[data-act]');
    if (!b || !ACAO[b.dataset.act]) { if (ev.target.closest('#nav a')) document.body.classList.remove('menu'); return; }
    if (Oculto.ligado() && TRANCA.includes(b.dataset.act)) return toast(AVISO_OCULTO);
    rodar(b, () => ACAO[b.dataset.act](b));
  });
  document.addEventListener('submit', (ev) => { const f = ev.target.closest('[data-form]'); ev.preventDefault(); if (f && Oculto.ligado() && ['emitir', 'confirmar', 'cancelar'].includes(f.dataset.form)) return toast(AVISO_OCULTO); if (f) rodar(f, () => FORM[f.dataset.form](f)); });
  document.addEventListener('input', (ev) => {
    const t = ev.target; t.classList.remove('erro');
    if (t.id === 'ctb-busca') { S.ctbBusca = t.value; const p = t.selectionStart; pintar(); const x = $('#ctb-busca'); x.focus(); x.setSelectionRange(p, p); }
    if (t.id === 'busca') { S.busca = t.value; const p = t.selectionStart; pintar(); const x = $('#busca'); x.focus(); x.setSelectionRange(p, p); }
    const f = t.closest('form[data-form=rec]'); if (f) ajustarRec(f);
  });
  document.addEventListener('change', (ev) => { const f = ev.target.closest('form[data-form=cliente]'); if (f && ev.target.name === 'cep') buscarCep(f); });
  document.addEventListener('focusout', (ev) => { if (ev.target.classList && ev.target.classList.contains('valor')) { const v = numero(ev.target.value); if (v > 0) ev.target.value = campoValor(v); } });
  document.addEventListener('keydown', (ev) => {
    if (ev.key === 'Escape') { if ($('#drawer').classList.contains('open')) fechar(); else document.body.classList.remove('menu'); }
    if (ev.key === 'Tab' && $('#drawer').classList.contains('open')) {
      const l = $$('#drawer button, #drawer a[href], #drawer input, #drawer select, #drawer textarea, #drawer summary').filter((x) => !x.disabled && x.offsetParent);
      if (ev.shiftKey && (document.activeElement === l[0] || document.activeElement === $('#drawer .pan'))) { ev.preventDefault(); l[l.length - 1].focus(); } else if (!ev.shiftKey && document.activeElement === l[l.length - 1]) { ev.preventDefault(); l[0].focus(); }
    }
  });
  addEventListener('hashchange', () => { document.body.classList.remove('menu'); pintar(); scrollTo(0, 0); });
  addEventListener('beforeunload', (ev) => { if (presa) ev.preventDefault(); });
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && S.carregado && !presa && !$('#drawer').classList.contains('open') && Date.now() - ultimo > 10 * 60e3) { ultimo = Date.now(); carregar(); } });
  let ultimo = Date.now();

  // Se a página fechou no meio de um pedido, espera a resposta e mostra o que aconteceu.
  async function retomar() {
    const p = guarda.ler('cs-notas-pedido'); if (!p || Date.now() - p.quando > 60 * 60e3) return;
    localStorage.removeItem('cs-notas-pedido');
    if (p.acao !== 'confirmar') return;
    presa = true; abrir(`<h2>${e(p.titulo)}</h2>${roda('Buscando o resultado do pedido anterior.')}`);
    try { const r = await GH.executar(p.acao, {}, () => {}, p.pedido); presa = false; if (r.situacao === 'autorizada') return emitida(r, { rec: p.ctx.rec }, null, p.ctx.amb); await carregar(); abrir(`<h2>Resultado do pedido anterior</h2>${r.ok ? `<div class="note ok">${e(r.situacao)}</div>` : listaErros(r)}<div class="acoes"><button class="btn" data-act="fechar">Fechar</button></div>`); } catch (x) { presa = false; falhou('Não consegui saber o resultado', x); }
  }

  async function iniciar() {
    document.documentElement.dataset.theme = localStorage.getItem('cs-notas-tema') || (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light');
    if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
    if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
    const g = guarda.ler('cs-notas-dados'); if (g && GH.ligado()) Object.assign(S, g, { carregado: true });
    pintar();
    try { if (await Outlook.concluir()) toast('Outlook conectado.'); } catch (x) { toast(x.message); }
    // O login da Microsoft vence todo dia. Renova sem perguntar, uma vez por sessão.
    if (Outlook.ligado()) { try { await Outlook.acesso(); } catch (x) { /* tratado abaixo */ } }
    if (Outlook.vencido() && navigator.onLine && !sessionStorage.getItem('cs-notas-renovou')) { sessionStorage.setItem('cs-notas-renovou', '1'); return Outlook.entrar(true); }
    await carregar();
    await retomar();
    avisosAgenda();
  }
  iniciar();
})();
