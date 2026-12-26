const CAMPOS = ['id', 'data', 'tipo', 'titulo', 'autor', 'upou', 'marcados', 'notas', 'comentarios', 'capa', 'editora', 'reacoes', 'temporadaVista', 'ultimaTempAvisada'];

// A senha fica em Configurações do projeto > Propriedades do script > SENHA.
// Sem essa propriedade, o app abre sem senha.
function doPost(e) {
  let saida;
  try {
    const p = JSON.parse(e.postData.contents);
    const senha = PropertiesService.getScriptProperties().getProperty('SENHA');
    if (senha && p.senha !== senha) saida = { erro: 'senha' };
    else {
      saida = { dados: p.op ? operar(p.op) : carregar() };
      if (p.op) try { notificar_(p.op, saida.dados); } catch (e) { console.log(e); }
    }
  } catch (err) {
    saida = { erro: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(saida))
    .setMimeType(ContentService.MimeType.JSON);
}

function aba_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('planilha_v2');
  
  if (id) {
    return SpreadsheetApp.openById(id).getSheets()[0];
  }
  
  const ss = SpreadsheetApp.create('Diário 2027 - Compartilhado');
  props.setProperty('planilha_v2', ss.getId());
  const aba = ss.getSheets()[0];
  aba.appendRow(['ID', 'Data', 'Tipo', 'Título', 'Autor/Diretor', 'Quem Upou', 'Marcados', 'Notas (JSON)', 'Comentários', 'Capa', 'Editora', 'Reações', 'Temporada vista', 'Última temporada avisada']);
  aba.setFrozenRows(1);
  return aba;
}

function carregar() {
  const linhas = aba_().getDataRange().getDisplayValues().slice(1);
  return linhas.map(l => {
    const item = {};
    CAMPOS.forEach((c, i) => item[c] = l[i] || '');
    
    try {
      item.marcados = item.marcados ? JSON.parse(item.marcados) : [];
    } catch (e) {
      item.marcados = [];
    }
    
    try {
      item.reacoes = item.reacoes ? JSON.parse(item.reacoes) : {};
    } catch (e) {
      item.reacoes = {};
    }
    
    ['temporadaVista', 'ultimaTempAvisada'].forEach(k => {
      let v = {};
      try { v = JSON.parse(item[k] || '{}'); } catch (e) {}
      item[k] = v && typeof v === 'object' ? v : {};
    });

    try {
      const rawNotas = item.notas ? JSON.parse(item.notas) : {};
      Object.keys(rawNotas).forEach(k => {
        const val = Number(rawNotas[k]);
        if (!isNaN(val)) {
          rawNotas[k] = val;
        }
      });
      item.notas = rawNotas;
    } catch (e) {
      item.notas = {};
    }
    
    try {
      const parsed = item.comentarios ? JSON.parse(item.comentarios) : [];
      if (Array.isArray(parsed)) {
        item.comentarios = parsed.map((c, idx) => ({
          id: c.id || (String(item.id || Date.now()) + '_' + idx),
          user: c.user || 'Nota',
          texto: c.texto || '',
          ts: Number(c.ts) || 0,
          respostas: Array.isArray(c.respostas) ? c.respostas.map((r, rIdx) => ({
            id: r.id || (String(item.id || Date.now()) + '_' + idx + '_' + rIdx),
            user: r.user || 'Nota',
            texto: r.texto || '',
            ts: Number(r.ts) || 0
          })) : []
        }));
      } else if (typeof parsed === 'object' && parsed !== null) {
        item.comentarios = Object.keys(parsed).map((k, idx) => ({
          id: String(item.id || Date.now()) + '_' + idx,
          user: k,
          texto: parsed[k],
          ts: 0,
          respostas: []
        }));
      } else {
        item.comentarios = [];
      }
    } catch (e) {
      item.comentarios = item.comentarios
        ? [{ id: String(item.id || Date.now()) + '_0', user: item.upou || 'Nota', texto: item.comentarios, ts: 0, respostas: [] }]
        : [];
    }
    
    return item;
  });
}

// Em livros, o ano da edição no fim do título não separa os cards.
function mesmoTitulo_(tipo, t) {
  t = String(t).toLowerCase();
  return (tipo === 'Livro' ? t.replace(/\s*\(\d{4}\)\s*$/, '') : t).trim();
}

// Toda gravação passa por aqui: trava, lê a planilha atual, aplica só a mudança.
function operar(op) {
  const trava = LockService.getScriptLock();
  trava.waitLock(20000);
  try {
    let itens = carregar();
    if (op.tipo === 'restaurar') {
      itens = op.itens;
    } else if (op.tipo === 'apagar') {
      // cada um apaga só a própria parte; o card só some se não sobrar nada de outra pessoa
      if (!op.eu) throw new Error('App desatualizado.');
      const item = itens.find(i => i.id === op.id);
      if (item) {
        if (temDeOutros_(item, op.eu)) {
          delete item.notas[op.eu];
          if (item.temporadaVista) delete item.temporadaVista[op.eu];
          if (item.reacoes) delete item.reacoes[op.eu];
          item.marcados = item.marcados.filter(u => u !== op.eu);
          item.comentarios = item.comentarios.filter(c => c.user !== op.eu || c.respostas.length);
          item.comentarios.forEach(c => { if (c.user === op.eu) c.texto = '(comentário apagado)'; });
        } else if (item.upou === op.eu || item.notas[op.eu] !== undefined) {
          itens = itens.filter(i => i !== item);
        }
      }
    } else if (op.tipo === 'novo') {
      const n = op.item;
      const igual = itens.find(i => i.tipo === n.tipo && mesmoTitulo_(n.tipo, i.titulo) === mesmoTitulo_(n.tipo, n.titulo));
      if (igual) {
        igual.notas[op.eu] = n.notas[op.eu];
        Object.assign(igual.temporadaVista = igual.temporadaVista || {}, n.temporadaVista);
        igual.marcados = Array.from(new Set(igual.marcados.concat(n.marcados)));
        igual.comentarios = igual.comentarios.concat(n.comentarios);
      } else {
        itens.unshift(n);
      }
    } else {
      const item = itens.find(i => i.id === op.id);
      if (!item) throw new Error('Item apagado por outra pessoa.');
      if (op.tipo === 'reagir') {
        // reacoes[dono da avaliação][quem reagiu] = emoji; repetir o emoji desfaz
        if (!['Atlas', 'Yan', 'Adriel'].includes(op.alvo) || op.alvo === op.eu) throw new Error('Reaja à avaliação de um amigo.');
        if (!['👍', '👎', '❤️', '😂', '👀', ''].includes(op.emoji)) throw new Error('Reação inválida.');
        item.reacoes = item.reacoes || {};
        const r = item.reacoes[op.alvo] = item.reacoes[op.alvo] || {};
        if (op.emoji) r[op.eu] = op.emoji;
        else delete r[op.eu];
      } else if (op.tipo === 'corrigir') {
        // só os dados da obra: não mexe em nota, comentário nem marcados
        const d = op.dados || {};
        if (!String(d.titulo || '').trim()) throw new Error('O título não pode ficar vazio.');
        ['tipo', 'titulo', 'autor', 'editora'].forEach(k => item[k] = String(d[k] || '').trim());
      } else if (op.tipo === 'capa') {
        if (op.url && !/^https:\/\//.test(op.url)) throw new Error('O link precisa começar com https://');
        item.capa = op.url;
      } else if (op.tipo === 'avaliar') {
        const campos = Object.assign({}, op.campos);
        delete campos.notas;
        delete campos.comentarios;
        if (op.eu !== item.upou) delete campos.marcados; // só quem postou muda os marcados
        Object.assign(item, campos);
        item.notas[op.eu] = op.nota;
        if (op.temporada) Object.assign(item.temporadaVista = item.temporadaVista || {}, { [op.eu]: op.temporada });
        const c = item.comentarios.find(c => c.user === op.eu);
        const ts = Date.now();
        if (c) {
          if (op.texto) {
            if (c.texto !== op.texto) { c.texto = op.texto; c.ts = ts; }
          } else if (c.respostas.length) {
            c.texto = '(comentário apagado)';
          } else {
            item.comentarios.splice(item.comentarios.indexOf(c), 1);
          }
        } else if (op.texto) {
          item.comentarios.push({ id: String(ts), user: op.eu, texto: op.texto, ts: ts, respostas: [] });
        }
      } else {
        const c = item.comentarios.find(c => c.id === op.comId);
        if (!c) throw new Error('Comentário apagado por outra pessoa.');
        if (op.tipo === 'apagarComentario') {
          if (c.user !== op.eu) throw new Error('Você só pode apagar o seu comentário.');
          item.comentarios = item.comentarios.filter(x => x !== c);
        }
        if (op.tipo === 'responder') c.respostas.push(op.resposta);
        if (op.tipo === 'apagarResposta' && c.respostas.some(r => r.id === op.respId && r.user !== op.eu)) {
          throw new Error('Você só pode apagar a sua resposta.');
        }
        if (op.tipo === 'apagarResposta') c.respostas = c.respostas.filter(r => r.id !== op.respId);
      }
    }
    gravarTudo_(itens);
    SpreadsheetApp.flush();
    return carregar();
  } finally {
    trava.releaseLock();
  }
}

function temDeOutros_(item, eu) {
  return Object.keys(item.notas).some(u => u !== eu) ||
    item.comentarios.some(c => (c.user !== eu && c.texto !== '(comentário apagado)') ||
      c.respostas.some(r => r.user !== eu));
}

function gravarTudo_(itens) {
  const aba = aba_();
  if (aba.getLastRow() > 1) {
    aba.getRange(2, 1, aba.getLastRow() - 1, CAMPOS.length).clearContent();
  }
  if (!itens.length) return;
  
  const linhas = itens.map(item => [
    String(item.id || Date.now()),
    String(item.data || ''),
    String(item.tipo || ''),
    String(item.titulo || ''),
    String(item.autor || ''),
    String(item.upou || ''),
    JSON.stringify(item.marcados || []),
    JSON.stringify(item.notas || {}),
    JSON.stringify(item.comentarios || []),
    String(item.capa || ''),
    String(item.editora || ''),
    JSON.stringify(item.reacoes || {}),
    JSON.stringify(item.temporadaVista || {}),
    JSON.stringify(item.ultimaTempAvisada || {})
  ]);
  
  aba.getRange(2, 1, linhas.length, CAMPOS.length)
    .setNumberFormat('@')
    .setValues(linhas);
}

// Notificações pelo OneSignal. Propriedades: ONESIGNAL_APP_ID e ONESIGNAL_KEY.
function notificar_(op, itens) {
  const item = itens.find(i => i.id === (op.id || (op.item && op.item.id)));
  const titulo = (item && item.titulo) || (op.item && op.item.titulo) || '';
  const outros = ['Atlas', 'Yan', 'Adriel'].filter(u => u !== op.eu);
  let para = [], texto = '';
  const tipo = (item && item.tipo) || (op.item && op.item.tipo);
  const obra = ({ 'Livro': 'o livro', 'Filme': 'o filme', 'Série': 'a série' }[tipo] || 'a obra') + ' ' + titulo;
  if (op.tipo === 'novo' || (op.tipo === 'avaliar' && (!op.campos || op.nova))) {
    para = outros;
    texto = 'Miau! Você viu que ' + op.eu + ' acabou de avaliar ' + obra + '?';
  } else if (op.tipo === 'responder' && item) {
    const c = item.comentarios.find(c => c.id === op.comId);
    if (c) para = outros.filter(u => u === c.user);
    if (c) texto = 'Ei, psiu! Você viu que ' + op.eu + ' respondeu ao comentário de ' + c.user + ' em ' + obra + '?';
  } else if (op.tipo === 'reagir' && op.emoji) {
    para = outros.filter(u => u === op.alvo);
    texto = 'Miau! Você viu que ' + op.eu + ' reagiu ' + op.emoji + ' à avaliação de ' + op.alvo + ' em ' + obra + '?';
  }
  // quem fez a ação não recebe
  if (texto && para.length) enviar_(para, texto);
}

function enviar_(para, texto) {
  const props = PropertiesService.getScriptProperties();
  const app = props.getProperty('ONESIGNAL_APP_ID');
  const chave = props.getProperty('ONESIGNAL_KEY');
  if (!app || !chave) return 'Sem configuração do OneSignal';
  const corpo = { app_id: app, target_channel: 'push',
    include_aliases: { external_id: para }, headings: { en: 'Chefinho enviou uma mensagem' }, contents: { en: texto } };
  // SITE_URL: endereço do app, terminado em /
  const site = props.getProperty('SITE_URL');
  if (site) {
    corpo.chrome_web_icon = corpo.firefox_icon = site + 'notificacao.png';
    corpo.chrome_web_badge = site + 'badge.png';
  }
  return UrlFetchApp.fetch('https://api.onesignal.com/notifications', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Key ' + chave },
    payload: JSON.stringify(corpo),
    muteHttpExceptions: true
  }).getContentText();
}

// Rode uma vez no editor para autorizar o envio.
function testarNotificacao() {
  Logger.log(enviar_(['Atlas', 'Yan', 'Adriel'], 'Teste de notificação'));
}

// Temporadas novas: a Wikipédia dá o título original, o TVmaze conta só as que já estrearam.
function limpa_(t) {
  return String(t || '').replace(/\(.*?\)/g, '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toLowerCase().replace(/&/g, 'and').replace(/[^a-z0-9]+/g, ' ').trim();
}

function json_(url) {
  return JSON.parse(UrlFetchApp.fetch(url).getContentText());
}

function tituloOriginal_(titulo) {
  const j = json_('https://pt.wikipedia.org/w/api.php?action=query&format=json&generator=search&gsrlimit=8' +
    '&prop=langlinks&lllang=en&lllimit=max&gsrsearch=' + encodeURIComponent(titulo + ' série'));
  const p = Object.values((j.query || {}).pages || {}).sort((a, b) => a.index - b.index)
    .find(p => limpa_(p.title) === limpa_(titulo) && p.langlinks);
  return p ? p.langlinks[0]['*'].replace(/\(.*?\)/g, '').trim() : '';
}

function totalTemporadas_(serie) {
  const titulo = serie.titulo.replace(/\(.*?\)/g, '').trim();
  const ano = (serie.titulo.match(/\((\d{4})\)/) || [])[1] || '';
  const nomes = [titulo, tituloOriginal_(titulo)].filter(Boolean);
  for (const nome of nomes.slice().reverse()) {
    const achado = json_('https://api.tvmaze.com/search/shows?q=' + encodeURIComponent(nome))
      .map(r => r.show)
      .find(s => nomes.some(n => limpa_(n) === limpa_(s.name)) && (!ano || String(s.premiered).startsWith(ano)));
    if (!achado) continue;
    const hoje = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd');
    return json_('https://api.tvmaze.com/shows/' + achado.id + '/seasons')
      .filter(t => t.premiereDate && t.premiereDate <= hoje).length;
  }
  return 0;
}

function verificarNovasTemporadas() {
  carregar().filter(i => i.tipo === 'Série' && Object.keys(i.temporadaVista).length).forEach(serie => {
    let total = 0;
    try { total = totalTemporadas_(serie); } catch (e) { console.log(serie.titulo + ': ' + e); }
    console.log(serie.titulo + ': ' + (total || 'não encontrada'));
    if (!total) return;
    const trava = LockService.getScriptLock();
    trava.waitLock(20000);
    try {
      const itens = carregar();
      const item = itens.find(i => i.id === serie.id);
      if (!item) return;
      const participantes = [item.upou].concat(item.marcados, Object.keys(item.notas));
      const para = Array.from(new Set(participantes)).filter(u => item.temporadaVista[u] &&
        total > item.temporadaVista[u] && total > (item.ultimaTempAvisada[u] || 0));
      if (!para.length) return;
      const resposta = enviar_(para, 'Miau! Você viu que tem temporada nova de ' + item.titulo + ' (Temporada ' + total + ')? 🐾');
      console.log(resposta);
      if (!/"id":"[^"]+"/.test(resposta)) return; // não saiu: tenta de novo amanhã
      para.forEach(u => item.ultimaTempAvisada[u] = total);
      gravarTudo_(itens);
    } finally {
      trava.releaseLock();
    }
  });
}

// Rode uma única vez no editor para agendar a verificação diária.
function criarGatilhoDiario() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'verificarNovasTemporadas')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('verificarNovasTemporadas').timeBased().everyDays(1).atHour(9).create();
}
