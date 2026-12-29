// Conversa com o servidor do CS Notas. A chave do GitHub mora lá: aqui só existe a sessão, em cookie que esta página não consegue ler.
(function () {
  const REPO = '4t94f46hgp-collab/faturamento-nfse', K = 'cs-notas-sessao';
  // Limpa a chave que versões antigas guardavam no navegador.
  for (const k of ['cs-notas-gh', 'cs-notas-gh-vence']) try { localStorage.removeItem(k); } catch (e) { /* bloqueado */ }
  const espera = (ms) => new Promise((r) => setTimeout(r, ms));
  const erro = (msg, codigo) => Object.assign(new Error(msg), { codigo });
  // Só a hora em que a sessão termina, para a tela saber se mostra o login. Não abre nada.
  let ate = 0; try { ate = +localStorage.getItem(K) || 0; } catch (e) { /* bloqueado */ }
  const marcar = (v) => { ate = v; try { if (v) localStorage.setItem(K, v); else localStorage.removeItem(K); } catch (e) { /* bloqueado */ } };
  const MSG = { SEM_SESSAO: ['Sua sessão terminou. Entre de novo.', 'sem-chave'], NAO_ACHEI: ['Não encontrado no registro de notas.', 'nao-achei'], MUDOU: ['O registro mudou enquanto você salvava. Tente de novo.', 409],
    CHAVE_DO_SERVIDOR: ['A chave que o servidor usa no GitHub venceu ou foi apagada. Troque no painel da Cloudflare.', 'chave'], NAO_LIGADO: ['O servidor ainda não foi configurado.', 'chave'],
    PARADO: ['A emissão está pausada. Nada foi enviado.', 'parado'], MUITOS_PEDIDOS: ['Muitos pedidos seguidos. Espere um minuto.', 'rede'], PRESTADOR_FIXO: ['O CNPJ de quem emite não pode mudar por aqui.', 'fixo'], LOGIN: ['Esta conta Microsoft não abre o CS Notas.', 'login'] };

  async function pedir(rota, { metodo = 'GET', corpo } = {}) {
    let r;
    try { r = await fetch('/api' + rota, { method: metodo, cache: 'no-store', credentials: 'same-origin', headers: corpo ? { 'Content-Type': 'application/json' } : {}, body: corpo ? JSON.stringify(corpo) : undefined }); } catch (e) { throw erro('Sem conexão. Confira a internet e tente de novo.', 'rede'); }
    if (r.ok) return r;
    const c = (await r.json().catch(() => ({}))).erro, m = MSG[c];
    if (c === 'SEM_SESSAO') marcar(0);
    throw m ? erro(...m) : erro(`O servidor respondeu com erro ${r.status}. Tente de novo em instantes.`, r.status >= 500 ? 'rede' : r.status);
  }

  const texto = (b64) => new TextDecoder().decode(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));
  async function ler(arq, padrao) {
    try { const j = await (await pedir(`/arquivo/${arq}`)).json(); return { dados: JSON.parse(texto(j.conteudo)), sha: j.versao }; } catch (e) {
      if (e.codigo === 'nao-achei' && padrao !== undefined) return { dados: padrao, sha: undefined };
      throw e;
    }
  }
  // Lê a versão mais nova, aplica a mudança e grava. Repete se outra gravação entrou no meio.
  async function gravar(arq, mudar, mensagem, padrao) {
    for (let i = 0; ; i++) {
      const { dados, sha } = await ler(arq, padrao);
      const novo = mudar(dados) ?? dados;
      try { await pedir(`/arquivo/${arq}`, { metodo: 'PUT', corpo: { dados: novo, versao: sha } }); return novo; } catch (e) {
        if (e.codigo !== 409 || i >= 4) throw e;
        await espera(600 * (i + 1));
      }
    }
  }
  const arquivo = async (arq) => (await pedir(`/arquivo/${arq}`)).blob();

  // Pede uma ação ao motor e espera a resposta. "andamento" recebe 'fila' ou 'rodando'.
  async function executar(acao, dados, andamento = () => {}, anterior) {
    const pedido = anterior || Array.from(crypto.getRandomValues(new Uint8Array(8)), (b) => b.toString(16).padStart(2, '0')).join('');
    if (!anterior) await pedir('/pedido', { metodo: 'POST', corpo: { acao, pedido, dados } });
    andamento('fila', pedido);
    const fim = Date.now() + 15 * 60e3;
    let achou = false, falhas = 0;
    while (Date.now() < fim) {
      await espera(achou ? 3000 : 2500);
      let s;
      try { s = (await (await pedir(`/pedido/${pedido}`)).json()).situacao; falhas = 0; } catch (e) { if (e.codigo !== 'rede' || ++falhas > 10) throw e; continue; }
      if (s === 'nada') { if (anterior && Date.now() > fim - 14 * 60e3) break; continue; }
      achou = true;
      andamento(s === 'rodando' ? 'rodando' : 'fila', pedido);
      if (s !== 'terminou') continue;
      for (let i = 0; i < 4; i++) {
        try { return (await ler(`historico/app/${pedido}.json`)).dados; } catch (e) { if (e.codigo !== 'nao-achei') throw e; await espera(1500); }
      }
      throw erro('A execução terminou sem deixar resposta. Se era uma emissão, abra Notas emitidas e toque em Buscar no governo antes de tentar de novo.', 'sem-resposta');
    }
    throw erro('A execução demorou mais que o normal. Se era uma emissão, toque em Buscar no governo antes de tentar de novo.', 'demorou');
  }

  // O servidor cria um desafio, a Microsoft o devolve assinado no comprovante de login, e só então a sessão abre.
  const desafio = async () => (await (await pedir('/desafio', { metodo: 'POST' })).json()).desafio;
  async function entrar(comprovante) { await pedir('/entrar', { metodo: 'POST', corpo: { comprovante } }); await conferir(); }
  async function conferir() { try { marcar((await (await pedir('/eu')).json()).ate); } catch (e) { if (e.codigo !== 'rede') marcar(0); } return ligado(); }
  const ligado = () => ate > Date.now();
  const sair = () => { marcar(0); return pedir('/sair', { metodo: 'POST' }).catch(() => {}); };
  window.GH = { REPO, ler, gravar, arquivo, executar, desafio, entrar, conferir, ligado, sair };
})();
