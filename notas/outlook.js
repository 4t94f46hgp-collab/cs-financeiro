// Conta Microsoft: lê os e-mails do banco e da contabilidade, envia as notas e põe avisos na agenda.
(function () {
  const AUT = 'https://login.microsoftonline.com/consumers/oauth2/v2.0', G = 'https://graph.microsoft.com/v1.0';
  const ESCOPO = 'openid profile email offline_access Mail.Read Mail.Send Calendars.ReadWrite', K = 'cs-notas-ms', PK = 'cs-notas-pkce';
  const cfg = window.CS_CONFIG;
  // O endereço registrado na Microsoft é o da página principal, que devolve o login para cá.
  const volta = () => cfg.REDIRECT_URI || new URL('../', location.href.split(/[?#]/)[0]).href;
  const url64 = (b) => btoa(String.fromCharCode(...new Uint8Array(b))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  const sorteio = (n) => url64(crypto.getRandomValues(new Uint8Array(n)));
  const ler = (k) => { try { return JSON.parse(localStorage.getItem(k)); } catch (e) { return null; } };
  const erro = (msg, codigo) => Object.assign(new Error(msg), { codigo });
  const semLogin = () => erro('Entre de novo na conta do Outlook (em Ajustes).', 'login');

  async function entrar(silencioso) {
    const nonce = await GH.desafio(), verifier = sorteio(48), state = sorteio(16), conta = (ler(K) || {}).conta;
    localStorage.setItem(PK, JSON.stringify({ verifier, state, quando: Date.now(), silencioso: !!silencioso, tela: location.hash }));
    const p = new URLSearchParams({ client_id: cfg.CLIENT_ID, response_type: 'code', redirect_uri: volta(), response_mode: 'query', scope: ESCOPO,
      code_challenge: url64(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier))), code_challenge_method: 'S256', state, nonce });
    if (silencioso) p.set('prompt', 'none'); else if (!conta) p.set('prompt', 'select_account');
    if (conta) p.set('login_hint', conta);
    location.assign(`${AUT}/authorize?${p}`);
  }
  async function trocar(corpo) {
    const r = await fetch(`${AUT}/token`, { method: 'POST', body: new URLSearchParams({ client_id: cfg.CLIENT_ID, scope: ESCOPO, ...corpo }) });
    const j = await r.json();
    // Falha passageira da Microsoft não apaga a conexão; só a recusa do login apaga.
    if (!r.ok) throw r.status >= 500 || r.status === 429 || j.error === 'temporarily_unavailable' ? erro('A Microsoft está fora do ar. Tente de novo em instantes.', 'rede') : erro(j.error_description || 'A Microsoft recusou o login.', 'login');
    let conta = (ler(K) || {}).conta;
    if (j.id_token) {
      const c = JSON.parse(new TextDecoder().decode(Uint8Array.from(atob(j.id_token.split('.')[1].replace(/-/g, '+').replace(/_/g, '/')), (x) => x.charCodeAt(0))));
      conta = c.preferred_username || c.email || conta;
    }
    const t = { acesso: j.access_token, renovar: j.refresh_token || (ler(K) || {}).renovar, ate: Date.now() + (j.expires_in - 120) * 1000, conta, escopos: j.scope || '' };
    localStorage.setItem(K, JSON.stringify(t));
    // O mesmo login abre a sessão no servidor.
    if (corpo.grant_type === 'authorization_code') await GH.entrar(j.id_token);
    return t;
  }
  // Conclui o login quando a Microsoft devolve a pessoa ao aplicativo.
  async function concluir() {
    const q = new URLSearchParams(location.search);
    if (!q.get('code') && !q.get('error')) return null;
    const pk = ler(PK) || {};
    localStorage.removeItem(PK);
    history.replaceState(null, '', location.pathname + (pk.tela || ''));
    if (pk.state !== q.get('state')) throw erro('Login interrompido. Tente entrar de novo.', 'login');
    if (q.get('error')) {
      if (pk.silencioso) return null;
      throw erro(q.get('error') === 'access_denied' ? 'O acesso não foi autorizado.' : q.get('error_description') || q.get('error'), 'login');
    }
    return trocar({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: volta(), code_verifier: pk.verifier });
  }
  async function acesso() {
    const t = ler(K);
    if (!t) throw semLogin();
    if (t.acesso && Date.now() < t.ate) return t.acesso;
    if (!navigator.onLine) throw erro('Sem conexão com a internet.', 'rede');
    try { return (await trocar({ grant_type: 'refresh_token', refresh_token: t.renovar })).acesso; } catch (e) {
      if (e.codigo !== 'login') throw erro('Sem conexão com o Outlook. Tente de novo.', 'rede');
      localStorage.setItem(K, JSON.stringify({ conta: t.conta, vencido: true }));
      throw semLogin();
    }
  }
  // O Outlook recusa muitos pedidos ao mesmo tempo. Passam três por vez, e a leitura recusada por excesso é repetida.
  let ativos = 0; const fila = [];
  async function graph(rota, op = {}) {
    if (ativos >= 3) await new Promise((ok) => fila.push(ok)); else ativos++;
    try {
      for (let i = 0; ; i++) {
        try { return await pedir(rota, op); } catch (x) {
          if (x.codigo !== 429 || (op.metodo || 'GET') !== 'GET' || i >= 4) throw x;
          await new Promise((ok) => setTimeout(ok, Math.min(x.espera || 2 ** i, 20) * 1000));
        }
      }
    } finally { const p = fila.shift(); if (p) p(); else ativos--; }
  }
  async function pedir(rota, { metodo = 'GET', corpo, extra } = {}) {
    const token = await acesso();
    let r;
    try {
      r = await fetch(rota.startsWith('https://') ? rota : G + rota, { method: metodo, body: corpo ? JSON.stringify(corpo) : undefined,
        headers: { Authorization: `Bearer ${token}`, ...(corpo ? { 'Content-Type': 'application/json' } : {}), ...extra } });
    } catch (e) { throw erro('Sem conexão com o Outlook. Tente de novo.', 'rede'); }
    if (r.status === 401) throw semLogin();
    const j = r.status === 202 || r.status === 204 ? null : await r.json().catch(() => null);
    if (r.status === 429) throw Object.assign(erro('O Outlook está recebendo muitos pedidos. Espere um minuto e tente de novo.', 429), { espera: +r.headers.get('Retry-After') || 0 });
    if (!r.ok) throw erro(`O Outlook recusou: ${(j && j.error && j.error.message) || 'erro ' + r.status}`, r.status);
    return j;
  }

  async function doRemetente(quem, desde, corpo) {
    const campos = 'id,subject,bodyPreview,receivedDateTime,webLink,hasAttachments,parentFolderId' + (corpo ? ',body' : ''), saida = [];
    let url = '/me/messages?' + new URLSearchParams({ $filter: `receivedDateTime ge ${desde}T00:00:00Z and from/emailAddress/address eq '${quem}'`,
      $orderby: 'receivedDateTime desc', $select: campos, $top: corpo ? '25' : '100' });
    for (let i = 0; url && i < 8; i++) {
      const j = await graph(url, { extra: corpo ? { Prefer: 'outlook.body-content-type="text"' } : {} });
      saida.push(...j.value);
      url = j['@odata.nextLink'];
    }
    return saida;
  }
  // Documentos que vieram anexados a um e-mail (sem as imagens da assinatura).
  const anexos = async (id) => (await graph(`/me/messages/${encodeURIComponent(id)}/attachments?$select=id,name,contentType,size,isInline`)).value
    .filter((a) => !a.isInline && !/^image\//.test(a.contentType || ''));
  async function anexo(id, a) {
    const j = await graph(`/me/messages/${encodeURIComponent(id)}/attachments/${encodeURIComponent(a.id)}`), pdf = /\.pdf$/i.test(a.name || '');
    return { pdf, blob: new Blob([Uint8Array.from(atob(j.contentBytes), (c) => c.charCodeAt(0))], { type: pdf ? 'application/pdf' : 'application/octet-stream' }) };
  }
  const corpo = async (id) => (await graph(`/me/messages/${encodeURIComponent(id)}?$select=body`, { extra: { Prefer: 'outlook.body-content-type="text"' } })).body.content;
  // Endereço da cobrança que vem no e-mail. Só aceita os sites conhecidos da Cora e da Mères.
  async function linkCobranca(id) {
    const html = (await graph(`/me/messages/${encodeURIComponent(id)}?$select=body`)).body.content;
    for (const a of new DOMParser().parseFromString(html, 'text/html').querySelectorAll('a[href]')) {
      const t = a.textContent.trim(), m = /^https:\/\/meres\.conexa\.app\/index\.php\?r=cobranca\/fatura&id=[a-f0-9]{16,64}/i.exec(t);
      if (m) return m[0];
      try { const u = new URL(a.getAttribute('href')); if (/^(visualizar|ver) boleto/i.test(t) && u.protocol === 'https:' && /(^|\.)(hubspotlinks\.com|cora\.com\.br)$/i.test(u.hostname)) return u.href; } catch (e) { /* link inválido */ }
    }
    return null;
  }
  const pastaLixo = async () => (await graph('/me/mailFolders/junkemail?$select=id')).id;
  const b64 = (blob) => new Promise((ok, nao) => { const l = new FileReader(); l.onload = () => ok(l.result.split(',')[1]); l.onerror = nao; l.readAsDataURL(blob); });
  const pessoas = (t) => String(t || '').split(/[;,\s]+/).filter(Boolean).map((address) => ({ emailAddress: { address } }));

  async function enviar({ para, cc, assunto, mensagem, anexos }) {
    const attachments = [];
    for (const a of anexos) attachments.push({ '@odata.type': '#microsoft.graph.fileAttachment', name: a.nome, contentType: a.blob.type || a.tipo, contentBytes: await b64(a.blob) });
    await graph('/me/sendMail', { metodo: 'POST', corpo: { saveToSentItems: true, message: { subject: assunto, body: { contentType: 'Text', content: mensagem },
      toRecipients: pessoas(para), ccRecipients: pessoas(cc), attachments } } });
  }
  const avisar = async ({ data, titulo, texto }) => (await graph('/me/events', { metodo: 'POST', corpo: { subject: titulo, body: { contentType: 'Text', content: texto },
    start: { dateTime: `${data}T09:00:00`, timeZone: 'America/Sao_Paulo' }, end: { dateTime: `${data}T09:15:00`, timeZone: 'America/Sao_Paulo' },
    showAs: 'free', isReminderOn: true, reminderMinutesBeforeStart: 0 } })).id;
  const desavisar = (id) => graph(`/me/events/${encodeURIComponent(id)}`, { metodo: 'DELETE' }).catch((e) => { if (e.codigo !== 404) throw e; });

  const conta = () => ler(K);
  window.Outlook = { entrar, concluir, acesso, doRemetente, anexos, anexo, corpo, linkCobranca, pastaLixo, enviar, avisar, desavisar, pessoas, volta, conta: () => (conta() || {}).conta,
    ligado: () => !!(conta() || {}).acesso, vencido: () => !!(conta() || {}).vencido, sair: () => localStorage.removeItem(K) };
})();
