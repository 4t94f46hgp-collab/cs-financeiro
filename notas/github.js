// Conversa com o repositório privado: lê cadastros e notas e pede as execuções ao motor de emissão.
(function () {
  const REPO = '4t94f46hgp-collab/faturamento-nfse', API = `https://api.github.com/repos/${REPO}`, K = 'cs-notas-gh';
  const chave = () => localStorage.getItem(K);
  const espera = (ms) => new Promise((r) => setTimeout(r, ms));
  const erro = (msg, codigo) => Object.assign(new Error(msg), { codigo });

  async function pedir(rota, { metodo = 'GET', corpo, aceita = 'application/vnd.github+json', token = chave() } = {}) {
    if (!token) throw erro('Falta ligar o aplicativo ao GitHub.', 'sem-chave');
    let r;
    try {
      r = await fetch(API + rota, { method: metodo, cache: 'no-store', body: corpo ? JSON.stringify(corpo) : undefined,
        headers: { Authorization: `Bearer ${token}`, Accept: aceita, 'X-GitHub-Api-Version': '2022-11-28' } });
    } catch (e) { throw erro('Sem conexão com o GitHub. Confira a internet e tente de novo.', 'rede'); }
    const vence = r.headers.get('github-authentication-token-expiration');
    if (vence) localStorage.setItem('cs-notas-gh-vence', vence);
    if (r.ok) return r;
    if (r.status === 401) throw erro('A chave do GitHub venceu ou foi apagada. Crie outra em Ajustes.', 'chave');
    if (r.status === 403) throw erro('A chave do GitHub não tem a permissão necessária. Confira as permissões em Ajustes.', 'permissao');
    if (r.status === 404) throw erro('Não encontrado no GitHub. Se for a primeira vez, confira se a chave inclui o repositório faturamento-nfse.', 'nao-achei');
    throw erro(`O GitHub respondeu com erro ${r.status}. Tente de novo em instantes.`, r.status);
  }

  const texto = (b64) => new TextDecoder().decode(Uint8Array.from(atob(b64.replace(/\s/g, '')), (c) => c.charCodeAt(0)));
  const b64 = (t) => { let s = ''; new TextEncoder().encode(t).forEach((c) => { s += String.fromCharCode(c); }); return btoa(s); };

  async function ler(arq, padrao) {
    try {
      const j = await (await pedir(`/contents/${arq}?ref=main`)).json();
      return { dados: JSON.parse(texto(j.content)), sha: j.sha };
    } catch (e) {
      if (e.codigo === 'nao-achei' && padrao !== undefined) return { dados: padrao, sha: undefined };
      throw e;
    }
  }
  // Lê a versão mais nova, aplica a mudança e grava. Repete se outra gravação entrou no meio.
  async function gravar(arq, mudar, mensagem, padrao) {
    for (let i = 0; ; i++) {
      const { dados, sha } = await ler(arq, padrao);
      const novo = mudar(dados) ?? dados;
      try {
        await pedir(`/contents/${arq}`, { metodo: 'PUT', corpo: { message: mensagem, branch: 'main', sha, content: b64(JSON.stringify(novo, null, 2) + '\n') } });
        return novo;
      } catch (e) {
        if (![409, 422].includes(e.codigo) || i >= 4) throw e;
        await espera(600 * (i + 1));
      }
    }
  }
  const arquivo = async (arq) => (await pedir(`/contents/${arq}?ref=main`, { aceita: 'application/vnd.github.raw+json' })).blob();

  // Pede uma ação ao motor e espera a resposta. "andamento" recebe 'fila' ou 'rodando'.
  async function executar(acao, dados, andamento = () => {}, anterior) {
    const pedido = anterior || Array.from(crypto.getRandomValues(new Uint8Array(8)), (b) => b.toString(16).padStart(2, '0')).join('');
    if (!anterior) {
      await pedir('/actions/workflows/app.yml/dispatches', { metodo: 'POST', corpo: { ref: 'main', inputs: { acao, pedido, dados: JSON.stringify(dados) } } });
    }
    andamento('fila', pedido);
    const fim = Date.now() + 15 * 60e3;
    let id = null, falhas = 0;
    while (Date.now() < fim) {
      await espera(id ? 3000 : 2500);
      let run;
      try {
        if (id) run = await (await pedir(`/actions/runs/${id}`)).json();
        else run = (await (await pedir('/actions/workflows/app.yml/runs?per_page=30')).json()).workflow_runs.find((x) => (x.display_title || '').includes(pedido));
        falhas = 0;
      } catch (e) { if (e.codigo !== 'rede' || ++falhas > 10) throw e; continue; }
      if (!run) { if (anterior && Date.now() > fim - 14 * 60e3) break; continue; }
      id = run.id;
      andamento(run.status === 'in_progress' ? 'rodando' : 'fila', pedido);
      if (run.status !== 'completed') continue;
      for (let i = 0; i < 4; i++) {
        try { return (await ler(`historico/app/${pedido}.json`)).dados; } catch (e) { if (e.codigo !== 'nao-achei') throw e; await espera(1500); }
      }
      throw erro('A execução terminou sem deixar resposta. Se era uma emissão, abra Notas emitidas e toque em Buscar no governo antes de tentar de novo.', 'sem-resposta');
    }
    throw erro('A execução demorou mais que o normal. Se era uma emissão, toque em Buscar no governo antes de tentar de novo.', 'demorou');
  }

  async function entrar(token) {
    await pedir('', { token });
    await pedir('/actions/workflows/app.yml', { token });
    localStorage.setItem(K, token);
  }
  const criarChave = () => 'https://github.com/settings/personal-access-tokens/new?' + new URLSearchParams({
    name: 'CS Notas', description: 'Aplicativo de notas', target_name: REPO.split('/')[0], expires_in: '365', contents: 'write', actions: 'write' });

  window.GH = { REPO, ler, gravar, arquivo, executar, entrar, criarChave, ligado: () => !!chave(),
    vence: () => localStorage.getItem('cs-notas-gh-vence'), sair: () => { localStorage.removeItem(K); localStorage.removeItem('cs-notas-gh-vence'); } };
})();
