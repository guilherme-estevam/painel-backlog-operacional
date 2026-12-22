// ═════════════════════════════════════════════════════════════════
//  PAINEL BACKLOG OPERACIONAL — empresa.
//  Code.gs — versão com doPost + LockService + merge seguro de
//  histórico diário + persistência de Capacidade/Headcount
//  + aba isolada "motivos_ontem" (não mexe em nada do histórico)
//
//  >>> PAINEL OFICIAL (nasceu como homolog em out/2026) — SPREADSHEET_ID aponta
//  para a planilha "backup - HOMOLOG", que passou a ser a planilha oficial.
// ══════════════════════════════════════════════════════════════════

var SPREADSHEET_ID  = 'COLE_AQUI_O_ID_DA_PLANILHA';
var ABA_ESTADO      = 'estado';
var ABA_HISTORICO   = 'historico';
var ABA_COMENTARIOS = 'comentarios';
var ABA_CAPACIDADE  = 'capacidade';
var ABA_HEADCOUNT   = 'headcount';
var ABA_MOTIVOS_ONTEM = 'motivos_ontem'; // NOVO: só guarda 1 foto (a de ontem), sempre sobrescrita - isolado do histórico

// ── ROTEADOR GET ─────────────────────────────────────────────────
function doGet(e) {
  // n8n confirma um pedido de recuperação da aba Motivos (código de uso único criado pelo painel)
  // 16/11: o n8n confere de manhã se o histórico de ontem foi salvo; se não, já devolve o pedido de recuperação do dia
  if (e && e.parameter && e.parameter.action === 'auto_recuperar_dia') {
    return ContentService.createTextOutput(JSON.stringify(autoRecuperarDiaOntem_(e.parameter.dia))).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.action === 'validar_motivos') {
    return ContentService.createTextOutput(JSON.stringify(validarPedidoMotivos_(e.parameter.nonce))).setMimeType(ContentService.MimeType.JSON);
  }
  // n8n confirma um pedido de reprocessamento (código de uso único criado pelo painel)
  if (e && e.parameter && e.parameter.action === 'validar_reprocesso') {
    return ContentService.createTextOutput(JSON.stringify(validarPedidoReprocesso_(e.parameter.nonce))).setMimeType(ContentService.MimeType.JSON);
  }
  // n8n lê as regras editáveis (lista de lote) antes das consultas: ?action=config
  if (e && e.parameter && e.parameter.action === 'config') {
    return ContentService.createTextOutput(JSON.stringify(configParaN8n_())).setMimeType(ContentService.MimeType.JSON);
  }
  // Databricks/n8n chama ?action=pollDados para ler o state atual
  if (e && e.parameter && e.parameter.action === 'pollDados') {
    // Leitura pura do Sheets - não precisa de lock de aplicação.
    try {
      var estado       = lerCelulao(getSheet(ABA_ESTADO));
      var comentarios  = lerCelulao(getSheet(ABA_COMENTARIOS));
      var historico    = lerCelulao(getSheet(ABA_HISTORICO));
      var capacidade   = lerCelulao(getSheet(ABA_CAPACIDADE));
      var headcount    = lerCelulao(getSheet(ABA_HEADCOUNT));
      var motivosOntem = lerCelulao(getSheet(ABA_MOTIVOS_ONTEM));
      var result = JSON.stringify({
        estado:       estado       ? JSON.parse(estado)       : {},
        comentarios:  comentarios  ? JSON.parse(comentarios)  : {},
        historico:    historico    ? JSON.parse(historico)    : [],
        capacidade:   capacidade   ? JSON.parse(capacidade)   : {rows:[], hc:{}},
        headcount:    headcount    ? JSON.parse(headcount)    : {},
        motivos_ontem: motivosOntem ? JSON.parse(motivosOntem) : {},
        producao_dias: listarDiasProducaoSeguro_()
      });
      return ContentService
        .createTextOutput(result)
        .setMimeType(ContentService.MimeType.JSON);
    } catch(err) {
      return ContentService
        .createTextOutput(JSON.stringify({estado:{}, comentarios:{}, historico:[], capacidade:{rows:[],hc:{}}, headcount:{}, motivos_ontem:{}, erro: err.message}))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  // Caso padrão: serve o painel HTML
  return HtmlService
    .createHtmlOutputFromFile('painel')
    .setTitle('Performance Hub - Backlog Operacional')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

// ── LEITURA/ESCRITA DE JSON GRANDE (divide entre várias células) ──
// Cada célula do Google Sheets aceita no máximo 50.000 caracteres.
// Com a chegada do "motivosSla" (aba Motivos hora a hora), o STATE
// passou a se aproximar desse teto ao longo do dia - e uma gravação
// acima do limite é RECUSADA pelo Sheets, o que fazia o painel parar
// de atualizar em silêncio (o n8n não confere a resposta do POST).
//
// Estas duas funções quebram o texto em pedaços de 45.000 caracteres
// gravados em A1, A2, A3... e remontam na leitura. É transparente:
// o n8n e o painel.html continuam mandando/recebendo o JSON inteiro,
// sem saber que ele está dividido. Deixa de existir teto prático.
var CHUNK_MAX = 45000;

function lerCelulao(sh) {
  var last = sh.getLastRow();
  if (last < 1) return '';
  if (last === 1) return String(sh.getRange(1, 1).getValue() || '');
  var vals = sh.getRange(1, 1, last, 1).getValues();
  var out = '';
  for (var i = 0; i < vals.length; i++) out += String(vals[i][0] || '');
  return out;
}

function gravarCelulao(sh, texto) {
  prodCacheBump_(); // 10/10: qualquer gravação de estado/config invalida o cache de produção
  texto = String(texto == null ? '' : texto);
  var partes = [];
  if (texto.length <= CHUNK_MAX) {
    partes = [texto];
  } else {
    for (var i = 0; i < texto.length; i += CHUNK_MAX) {
      partes.push(texto.substring(i, i + CHUNK_MAX));
    }
  }
  var lastAntes = sh.getLastRow();
  var linhas = [];
  for (var j = 0; j < partes.length; j++) linhas.push([partes[j]]);
  // Gravação ATÔMICA: um único setValues cobre tanto os pedaços novos
  // quanto as sobras de uma gravação anterior maior (preenchidas com '').
  // Assim nunca fica célula velha abaixo das novas, mesmo que a execução
  // seja interrompida - o que corromperia o JSON na leitura seguinte.
  var total = Math.max(linhas.length, lastAntes);
  while (linhas.length < total) linhas.push(['']);
  var alvo = sh.getRange(1, 1, total, 1);
  // Força formato TEXTO antes de gravar. Sem isso, um pedaço que por
  // acaso comece com "=", "+", "-" ou "@" seria interpretado pelo Sheets
  // como fórmula/número e o JSON quebraria em silêncio na leitura.
  alvo.setNumberFormat('@');
  alvo.setValues(linhas);
}

// ── RECEBE DADOS VIA HTTP POST (chamado pelo Databricks/n8n) ──────
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000); // espera até 10s se houver outra execução escrevendo/lendo
    var payload = JSON.parse(e.postData.contents);

    // Lista de tickets abertos da rodada (alimenta a lista que abre ao clicar num número das tabelas)
    // 14/10: fotos do Slack (e-mail → foto), enviadas 1x por dia pelo n8n "HUB - Fotos Slack (Painel Backlog)"
    if (payload.fotos_slack) {
      return ContentService.createTextOutput(JSON.stringify(salvarFotosSlack_(payload.fotos_slack))).setMimeType(ContentService.MimeType.JSON);
    }
    if (payload.tickets_lista) {
      return ContentService.createTextOutput(JSON.stringify(salvarListaTickets_(payload.tickets_lista))).setMimeType(ContentService.MimeType.JSON);
    }

    if (payload.estado) {
      var novoEstado = JSON.parse(payload.estado);
      var shEstado = getSheet(ABA_ESTADO);
      var estadoAtualRaw = lerCelulao(shEstado);
      var estadoAtual = estadoAtualRaw ? JSON.parse(estadoAtualRaw) : {};
      // Corrige uma condição de corrida: o node "Destino A" (que salva o
      // estado logo após montar o STATE de cada hora) sempre manda
      // slack_thread_ts vazio na primeira execução do dia, porque a
      // thread do Slack ainda nem foi criada nesse momento. O node
      // separado "HTTP Request1" (que roda DEPOIS de criar a thread)
      // manda o ts de verdade. Como os dois escrevem na mesma célula e
      // não há garantia de ordem entre eles, preservamos o ts já salvo
      // sempre que o payload novo não trouxer um valor válido - assim,
      // não importa qual dos dois grava por último, o ts correto nunca
      // é apagado.
      if (!novoEstado.slack_thread_ts && estadoAtual.slack_thread_ts) {
        novoEstado.slack_thread_ts = estadoAtual.slack_thread_ts;
      }
      gravarCelulao(shEstado, JSON.stringify(novoEstado));
      // 23/10: grava a foto da fila do dia a cada rodada (a das 20h40 fica como foto final do dia)
      try { gravarFilaDiaSemLock_(); } catch (eFila) { console.error('foto da fila do dia: ' + eFila.message); }
      // Produção do dia por pessoa (Customer = Headcount Consolidado) -> aba producao_diaria.
      // Nunca deixa uma falha aqui derrubar a gravação do estado.
      try { salvarProducaoDiaria_(novoEstado); } catch (errPD) { console.error('producao_diaria: ' + errPD); }
      // Horas de hoje que ficaram sem dados: pede a recuperação sozinho (só age com AUTO_RECUPERAR ligado).
      try { autoRecuperarHoras_(novoEstado); } catch (errAR) { console.error('auto-recuperar: ' + errAR); }
    }

    // Recuperação de dias passados: {producao_backfill: '<json com lastLoad + state>'}
    // Só grava na aba producao_diaria; não toca no estado nem no histórico.
    if (payload.pedido_erro) {
      var pe = JSON.parse(payload.pedido_erro);
      jobMarcar_(pe.job, {estado: 'erro', msg: String(pe.msg || 'erro sem mensagem').slice(0, 400), no: String(pe.no || '').replace(/^(Reprocessar|Motivos|Recuperar horas) · /, '')});
      var jj = jobLer_(pe.job); if (jj) CacheService.getScriptCache().remove(jj.tipo === 'motivos' ? 'mot_em_andamento' : 'rep_em_andamento');
    }

    if (payload.producao_backfill) {
      var bf = JSON.parse(payload.producao_backfill);
      // 07/10: reprocessar o dia de hoje grava o horário real (e não 20h40, que vale para dias encerrados)
      try { var lb0 = String(bf.lastLoad || ''); if (lb0.slice(8, 10) + '/' + lb0.slice(5, 7) + '/' + lb0.slice(0, 4) === hojeBRT_()) bf.lastLoad = Utilities.formatDate(new Date(), 'America/Sao_Paulo', "yyyy-MM-dd'T'HH:mm:ss.000-03:00"); } catch (eLb) {}
      salvarProducaoDiaria_(bf);
      // Reprocessar de hoje (botão do n8n): também coloca a produção parcial no painel.
      // A Emergência (origem 'manual') faz isso ela mesma depois, para devolver até que hora gravou.
      if (payload.origem !== 'manual') {
        try {
          var llb = String(bf.lastLoad || '');
          if (llb.slice(8, 10) + '/' + llb.slice(5, 7) + '/' + llb.slice(0, 4) === hojeBRT_()) { conferirEstadoDeHoje_(); aplicarProducaoHoje_(bf, true); }
        } catch (errHj) { console.error('parcial de hoje: ' + errHj); }
      }
      if (payload.job) {
        var jb = jobLer_(payload.job);
        if (jb) { var f = (jb.feitos || 0) + 1, ultimo = bf && bf.lastLoad ? String(bf.lastLoad).slice(8, 10) + '/' + String(bf.lastLoad).slice(5, 7) : '';
          jobMarcar_(payload.job, {feitos: f, estado: f >= jb.total ? 'ok' : 'rodando', msg: f >= jb.total ? jb.total + ' dia(s) reprocessado(s) · ' + jb.detalhe : 'último dia gravado: ' + ultimo});
          if (f >= jb.total) CacheService.getScriptCache().remove('rep_em_andamento'); }
      }
    }

    // Recuperação do D0 do Histórico (botão Reprocessar): {historico_d0_backfill: '{data, linhas}'}
    // Regrava só a linha "D0" daquele dia (produção de D0 por área); não toca na linha "Backlog".
    if (payload.historico_d0_backfill) {
      var hb = JSON.parse(payload.historico_d0_backfill);
      // 07/10: o dia de hoje ainda não terminou — a linha do Histórico Diário só é gravada pela última rodada do dia
      var hbData = String(hb.data || ''), hbBR = /^\d{4}-\d{2}-\d{2}$/.test(hbData) ? hbData.slice(8, 10) + '/' + hbData.slice(5, 7) + '/' + hbData.slice(0, 4) : hbData;
      if (hbBR !== hojeBRT_()) salvarHistoricoD0_(hb.data, hb.linhas || []);
    }

    // Reset diário (novo dia) - sempre sobrescreve por completo, sem
    // preservar nada. Diferente do bloco "payload.estado" acima, aqui
    // a intenção de zerar o slack_thread_ts é sempre legítima (é o
    // início de um novo dia), então não faz sentido aplicar a mesma
    // lógica de preservação.
    if (payload.estado_reset) {
      gravarCelulao(getSheet(ABA_ESTADO), payload.estado_reset);
    }

    // recebe comentarios gerados automaticamente pelo n8n (analise IA)
    if (payload.comentarios) {
      gravarCelulao(getSheet(ABA_COMENTARIOS), payload.comentarios);
    }

    // Overwrite total (mantido por compatibilidade, mas prefira historico_add)
    if (payload.historico) {
      gravarCelulao(getSheet(ABA_HISTORICO), payload.historico);
    }
    if (payload.capacidade) {
      gravarCelulao(getSheet(ABA_CAPACIDADE), payload.capacidade);
    }

    // merge seguro — recebe só as linhas novas do dia e funde
    // com o que já existe na planilha, sem sobrescrever o resto.
    if (payload.historico_add && Array.isArray(payload.historico_add)) {
      var sh = getSheet(ABA_HISTORICO);
      var atualRaw = lerCelulao(sh);
      var atual = atualRaw ? JSON.parse(atualRaw) : [];

      var novos = payload.historico_add;
      // remove qualquer linha existente com mesma data+tipo das novas
      // (evita duplicar se essa execução já tiver rodado antes)
      atual = atual.filter(function(r) {
        return !novos.some(function(n) {
          return n.data === r.data && n.tipo === r.tipo;
        });
      });
      atual = atual.concat(novos);
      // ordena mais recente primeiro (mesmo critério do painel.html)
      atual.sort(function(a, b) {
        var da = a.data.split('/').reverse().join('');
        var db = b.data.split('/').reverse().join('');
        return db.localeCompare(da);
      });

      gravarCelulao(sh, JSON.stringify(atual));
    }

    // NOVO, isolado: foto de Motivos de ontem - sempre sobrescreve
    // (nunca acumula, é só 1 valor por vez). Não toca em nada do
    // histórico acima - aba própria, payload próprio.
    // Recuperação da aba Motivos (botão da aba Upload): mescla só os campos de Motivos no estado de hoje
    // Pacote do caminho de emergência (consultas + código do n8n). Só aceito com a senha de uso único criada no editor.
    if (payload.emergencia_pacote) {
      var tkE = CacheService.getScriptCache().get('emerg_token');
      if (tkE && payload.token === tkE) { gravarCelulao(getSheet(ABA_EMERGENCIA), String(payload.emergencia_pacote)); CacheService.getScriptCache().remove('emerg_token'); }
    }

    if (payload.motivos_recuperar) {
      var mr = JSON.parse(payload.motivos_recuperar);
      var rr = salvarMotivosRecuperados_(mr) || {};
      if (payload.job) {
        if (rr.erro) jobMarcar_(payload.job, {estado: 'erro', no: 'Gravação no painel', msg: rr.erro});
        else {
          var hs = Object.keys(mr.horas || {}).sort(function(a, b) { return a - b; });
          var itTxt = (function(i) { i = i || {motivos: true}; var l = []; if (i.backlog) l.push('backlog'); if (i.faixas) l.push('faixas de SLA'); if (i.motivos) l.push('Motivos'); return l.join(', '); })(mr.itens);
          var msg = mr.modo === 'dia'
            ? 'Histórico de ' + mr.data + ' refeito (início ' + ((mr.versoes || {})['8'] || '—') + ' · fim ' + ((mr.versoes || {})['20'] || '—') + ')' + (mr.gravarOntem ? ' + Motivos de ontem' : '')
            : (hs.length && itTxt ? itTxt + ' · ' : '') + (hs.length ? hs.map(function(h) { return h + 'h (carga das ' + (mr.versoes || {})[h] + ')'; }).join(', ') : '') + (mr.ontem ? (hs.length ? ' + ' : '') + 'Motivos de ontem (' + (mr.ontemVersao || '') + ')' : '');
          if (rr.novoDia) msg += ' · o painel ainda estava com o dia anterior, então o dia de hoje foi iniciado com as horas recuperadas';
          if ((mr.avisos || []).length) msg += ' · ⚠ ' + mr.avisos.join('; ');
          jobMarcar_(payload.job, {estado: 'ok', feitos: mr.modo === 'dia' ? 1 : hs.length + (mr.ontem ? 1 : 0), msg: msg});
        }
      }
    }

    if (payload.motivos_ontem) {
      gravarCelulao(getSheet(ABA_MOTIVOS_ONTEM), payload.motivos_ontem);
    }

    lock.releaseLock();
    return ContentService
      .createTextOutput(JSON.stringify({ok: true}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    lock.releaseLock();
    try { var pj = JSON.parse(e.postData.contents); if (pj && pj.job) jobMarcar_(pj.job, {estado: 'erro', msg: 'Apps Script: ' + err.message, no: 'Gravação no painel'}); } catch (x) {}
    return ContentService
      .createTextOutput(JSON.stringify({ok: false, erro: err.message}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── HELPERS DA PLANILHA ──────────────────────────────────────────
var _ssCache = null;
function getSheet(nome) {
  // Abre a planilha uma vez por execução em vez de reabrir a cada aba.
  if (!_ssCache) _ssCache = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = _ssCache.getSheetByName(nome);
  if (!sh) sh = _ssCache.insertSheet(nome);
  return sh;
}

// ── RECEBE DADOS DO BOTÃO "PUBLICAR" (via google.script.run) ─────
function receberDados(estado, comentarios, historico) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (estado)      gravarCelulao(getSheet(ABA_ESTADO), estado);
    if (comentarios) gravarCelulao(getSheet(ABA_COMENTARIOS), comentarios);
    if (historico)   gravarCelulao(getSheet(ABA_HISTORICO), historico);
    lock.releaseLock();
  } catch(e) {
    lock.releaseLock();
    console.error('receberDados falhou: ' + e.message);
  }
}

// ── SALVAR INDIVIDUALMENTE (chamado automaticamente pelo painel) ──
function salvarEstado(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    gravarCelulao(getSheet(ABA_ESTADO), payload);
    lock.releaseLock();
    return true;
  } catch(e) {
    lock.releaseLock();
    console.error('salvarEstado falhou: ' + e.message);
    throw new Error('Não foi possível salvar no servidor: ' + e.message);
  }
}
function salvarComentarios(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    gravarCelulao(getSheet(ABA_COMENTARIOS), payload);
    lock.releaseLock();
    return true;
  } catch(e) {
    lock.releaseLock();
    console.error('salvarComentarios falhou: ' + e.message);
    return false;
  }
}
function salvarHistorico(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    gravarCelulao(getSheet(ABA_HISTORICO), payload);
    lock.releaseLock();
    return true;
  } catch(e) {
    lock.releaseLock();
    console.error('salvarHistorico falhou: ' + e.message);
    return false;
  }
}

// NOVO: salva os dados da aba "Produção - Capacidade x Realizado"
// (payload = JSON.stringify({rows: CAP, hc: CAP_HC}))
function salvarCapacidade(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    gravarCelulao(getSheet(ABA_CAPACIDADE), payload);
    lock.releaseLock();
    return true;
  } catch(e) {
    lock.releaseLock();
    console.error('salvarCapacidade falhou: ' + e.message);
    return false;
  }
}

// NOVO: salva o Headcount por dia (payload = JSON.stringify(HC_DIA))
function salvarHeadcount(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    gravarCelulao(getSheet(ABA_HEADCOUNT), payload);
    lock.releaseLock();
    return true;
  } catch(e) {
    lock.releaseLock();
    console.error('salvarHeadcount falhou: ' + e.message);
    return false;
  }
}

// ── GERAÇÃO DE COMENTÁRIO VIA N8N (OPENAI) ───────────────────────
// Antes chamava o Gemini direto com chave pessoal (sujeito a limite de
// quota). Agora chama um Webhook do n8n, que por sua vez chama o
// OpenAI usando a credencial de produção já configurada no n8n.
function gerarComentario(prompt) {
  var url = 'https://exemplo.invalid';

  var payload = { prompt: prompt };

  var options = {
    method: 'POST',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  try {
    var resp = UrlFetchApp.fetch(url, options);
    var data = JSON.parse(resp.getContentText());
    if (data.texto) {
      return data.texto;
    }
    if (data.erro) {
      return 'Erro n8n: ' + data.erro;
    }
    return 'Sem resposta da API.';
  } catch (e) {
    return 'Erro na chamada ao n8n: ' + e.message;
  }
}

// ── POLLING — painel chama isso a cada 30s ────────────────────────
function pollDados() {
  // Leitura pura - sem lock (roda a cada 60s por aba aberta do painel).
  try {
    var estado       = lerCelulao(getSheet(ABA_ESTADO));
    var comentarios  = lerCelulao(getSheet(ABA_COMENTARIOS));
    var historico    = lerCelulao(getSheet(ABA_HISTORICO));
    var capacidade   = lerCelulao(getSheet(ABA_CAPACIDADE));
    var headcount    = lerCelulao(getSheet(ABA_HEADCOUNT));
    var motivosOntem = lerCelulao(getSheet(ABA_MOTIVOS_ONTEM));
    return JSON.stringify({
      estado:       estado       ? JSON.parse(estado)       : {},
      comentarios:  comentarios  ? JSON.parse(comentarios)  : {},
      historico:    historico    ? JSON.parse(historico)    : [],
      capacidade:   capacidade   ? JSON.parse(capacidade)   : {rows:[], hc:{}},
      headcount:    headcount    ? JSON.parse(headcount)    : {},
      motivos_ontem: motivosOntem ? JSON.parse(motivosOntem) : {},
      producao_dias: listarDiasProducaoSeguro_()
    });
  } catch(e) {
    return JSON.stringify({estado:{}, comentarios:{}, historico:[], capacidade:{rows:[],hc:{}}, headcount:{}, motivos_ontem:{}, erro: e.message});
  }
}

// ── PRODUÇÃO DO CUSTOMER POR PESSOA (aba producao_diaria) ────────
// Uma linha por data: coluna A = dd/MM/yyyy, colunas B.. = JSON do dia
// (quebrado em pedaços de CHUNK_MAX). Gravado a cada rodada do n8n, a
// partir do state (detalhe_* por área/hora/pessoa). Guarda nome, e-mail
// e coordenação do momento, então quem for desligado depois continua
// aparecendo nos dias passados.
var ABA_PRODUCAO_DIARIA = 'producao_diaria';
var HEADCOUNT_SS_ID     = 'ID_REMOVIDO';
var HEADCOUNT_GID       = 456209400;

function normNome_(s) {
  s = String(s || '');
  try { s = s.normalize('NFD').replace(/[\u0300-\u036f]/g, ''); } catch (e) {}
  return s.toLowerCase().replace(/[^a-z ]/g, ' ').replace(/\s+/g, ' ').trim();
}

// "IA & Automação" não é coordenação própria: quem está nela fica sob o Coordenação A.
function normCoord_(c) {
  var s = String(c || '').trim();
  var n = normNome_(s);
  // IA & Automação e Rotinas ficam sob o Coordenação A; nomes do histórico de gestão igualados aos do Headcount
  var ALIAS = cfg_().aliasesNorm;
  return ALIAS[n] || s;
}

// 15/10: data de admissão por e-mail (Headcount Consolidado, coluna "admissao", dd/mm/aaaa) — tempo de casa calculado na tela
// 16/10: foto da fila do dia (faixas de SLA e motivos no início e no fim do dia), uma linha por dia × área na aba "fila_dia"
var ABA_FILA_DIA = 'fila_dia';
function filaDoEstado_() {
  var est = {}; try { est = JSON.parse(lerCelulao(getSheet(ABA_ESTADO)) || '{}'); } catch (e) {}
  var st = est.state || {}, ll = est.lastLoad ? new Date(est.lastLoad) : null;
  if (!ll || isNaN(ll)) return null;
  var tz = 'America/Sao_Paulo', out = {dia: Utilities.formatDate(ll, tz, 'dd/MM/yyyy'), atualizado: Utilities.formatDate(ll, tz, 'HH:mm'), areas: {}};
  Object.keys(st).forEach(function(a) {
    var s = st[a] || {}, sla = s.sla || {}, hs = Object.keys(sla).map(Number).filter(function(h) { return !isNaN(h); }).sort(function(x, y) { return x - y; });
    if (!hs.length) return;
    out.areas[a] = {ini: hs[0], fim: hs[hs.length - 1], slaIni: sla[hs[0]] || {}, slaFim: sla[hs[hs.length - 1]] || {}, motIni: s.motivosBase || {}, motFim: s.motivosAtual || {}};
  });
  return out;
}
// 23/10: núcleo sem trava (chamado pelo doPost da rodada, que já segura a trava)
function gravarFilaDiaSemLock_() {
  var f = filaDoEstado_(); if (!f) return {ok: false, motivo: 'estado sem lastLoad'};
    var sh = getSheet(ABA_FILA_DIA), last = sh.getLastRow();
    if (last < 1) { sh.getRange(1, 1, 1, 4).setValues([['dia', 'area', 'atualizado', 'json']]); last = 1; }
    var vals = last > 1 ? sh.getRange(2, 1, last - 1, 2).getDisplayValues() : [];
    for (var i = vals.length - 1; i >= 0; i--) if (vals[i][0] === f.dia) sh.deleteRow(i + 2);
    var linhas = Object.keys(f.areas).map(function(a) { return [f.dia, a, f.atualizado, JSON.stringify(f.areas[a])]; });
    if (linhas.length) { sh.getRange(sh.getLastRow() + 1, 1, linhas.length, 4).setNumberFormat('@').setValues(linhas); }
    try { CacheService.getScriptCache().remove('fila_' + f.dia.replace(/\//g, '')); } catch (e) {}
    return {ok: true, dia: f.dia, atualizado: f.atualizado, areas: linhas.length};
}
function gravarFilaDia() {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { return gravarFilaDiaSemLock_(); } finally { lock.releaseLock(); }
}
function getFilaDia(dia) {
  dia = String(dia || ''); var k = 'fila_' + dia.replace(/\//g, ''), cache = CacheService.getScriptCache();
  try { var c = cache.get(k); if (c) return c; } catch (e) {}
  var sh = getSheet(ABA_FILA_DIA), last = sh.getLastRow(); if (last < 2) return '';
  var vals = sh.getRange(2, 1, last - 1, 4).getValues(), out = {dia: dia, atualizado: '', areas: {}}; /* gravado como texto: getValues é mais rápido que getDisplayValues */
  vals.forEach(function(r) { if (String(r[0]) !== dia) return; out.atualizado = String(r[2]); try { out.areas[String(r[1])] = JSON.parse(String(r[3])); } catch (e) {} });
  if (!Object.keys(out.areas).length) return '';
  var s = JSON.stringify(out); try { if (s.length < 95000) cache.put(k, s, 21600); } catch (e) {}
  return s;
}

// 19/10: dia em andamento = hoje até 20h50 (a última rodada é às 20h40); depois disso o dia conta como fechado
function diaEmAndamentoBRT_() {
  var agora = new Date(), hm = Utilities.formatDate(agora, 'America/Sao_Paulo', 'HH:mm');
  return hm >= '20:50' ? '' : hojeBRT_();
}

function getAdmissoes() {
  var cache = CacheService.getScriptCache(), k = 'adm_v1';
  try { var c = cache.get(k); if (c) return JSON.parse(c); } catch (e) {}
  var out = {};
  try { lerHeadcountCustomer_().forEach(function(h) { if (h.email && h.adm && /^\d{2}\/\d{2}\/\d{4}$/.test(h.adm)) out[h.email] = h.adm; }); } catch (e) { console.error('getAdmissoes ' + e); }
  try { cache.put(k, JSON.stringify(out), 21600); } catch (e) {}
  return out;
}

function lerHeadcountCustomer_() {
  var ss = SpreadsheetApp.openById(HEADCOUNT_SS_ID);
  var sh = null;
  ss.getSheets().forEach(function(s) { if (s.getSheetId() === HEADCOUNT_GID) sh = s; });
  if (!sh) throw new Error('aba do Headcount Consolidado não encontrada (gid ' + HEADCOUNT_GID + ')');
  var v = sh.getDataRange().getDisplayValues();
  var H = v[0].map(function(x) { return String(x).trim(); });
  var iN = H.indexOf('colaborador'), iE = H.indexOf('email'), iC = H.indexOf('Coordenação/Gerencia'), iF = H.indexOf('funcao'), iA = H.indexOf('admissao') /* 15/10: data de admissão */;
  if (iN < 0 || iE < 0) throw new Error('colunas colaborador/email não encontradas no headcount');
  var out = [];
  for (var r = 1; r < v.length; r++) {
    var em = String(v[r][iE] || '').trim().toLowerCase(), nm = String(v[r][iN] || '').trim();
    if (!em && !nm) continue;
    out.push({email: em, nome: nm, coord: normCoord_(iC >= 0 ? String(v[r][iC] || '').trim() : ''),
              funcao: iF >= 0 ? String(v[r][iF] || '').trim() : '', adm: iA >= 0 ? String(v[r][iA] || '').trim() : '', tok: normNome_(nm).split(' ')});
  }
  return out;
}

// 1º pelo e-mail; se não achar, pelo nome (o headcount pode ter o nome
// completo e a produção só parte dele). Só vincula quando há um único
// candidato cujo primeiro nome é igual e que contém todos os nomes da
// produção. Para chaves que são e-mail, usa a parte local (nome.sobrenome)
// e só aceita se o e-mail do candidato não aparece ele mesmo na produção.
function casarHeadcount_(chave, hc, idxEmail, chavesProducao) {
  var k = String(chave || '').trim(), kl = k.toLowerCase();
  var ehEmail = kl.indexOf('@') > 0;
  if (ehEmail && idxEmail[kl]) return {h: idxEmail[kl], via: 'email'};
  var base = ehEmail ? kl.split('@')[0].replace(/[._\d-]+/g, ' ') : k;
  var tk = normNome_(base).split(' ').filter(function(t) { return t.length > 1; });
  if (tk.length < 2) return null;
  var cands = hc.filter(function(h) {
    return h.tok[0] === tk[0] && tk.every(function(t) { return h.tok.indexOf(t) >= 0; });
  });
  if (cands.length !== 1) return null;
  if (ehEmail && cands[0].email && chavesProducao[cands[0].email]) return null;
  return {h: cands[0], via: 'nome'};
}

function salvarProducaoDiaria_(estado) {
  var st = estado && estado.state;
  if (!st || !estado.lastLoad) return;
  var ll = String(estado.lastLoad);
  var data = ll.substr(8, 2) + '/' + ll.substr(5, 2) + '/' + ll.substr(0, 4);
  var hc = lerHeadcountCustomer_();
  var idx = {}; hc.forEach(function(h) { if (h.email) idx[h.email] = h; });
  var fontes = [['detalhe_agentes', 'ag', 'E'], ['detalhe_transf', 'ag', 'T'],
                ['detalhe_lote_enc', 'lt', 'E'], ['detalhe_lote_transf', 'lt', 'T'],
                ['detalhe_encfinal', 'ag', 'F'], ['detalhe_reab', 'ag', 'R'], ['detalhe_reab_lote', 'lt', 'R'],
                ['detalhe_res', 'ag', 'S'], ['detalhe_res_lote', 'lt', 'S'],
                ['detalhe_pa', 'ag', 'P'], ['detalhe_pa_lote', 'lt', 'P']]; // P = Pendente Cliente + Abandono // 07/10: S = resolvidos (Concluído/Fechado) // F = encerramentos finais, R = reaberturas (Query 11)
  var bruto = {};
  Object.keys(st).forEach(function(area) {
    if (area === 'Triagem') return; // triagem (distribuição do início do dia) não é produção do Customer
    var o = st[area] || {};
    fontes.forEach(function(f) {
      var det = o[f[0]] || {};
      Object.keys(det).forEach(function(h) {
        var mm = det[h] || {};
        Object.keys(mm).forEach(function(k) {
          var q = Number(mm[k]) || 0; if (!q) return;
          var b = bruto[k] || (bruto[k] = {ag: {E: 0, T: 0, a: {}}, lt: {E: 0, T: 0, a: {}}});
          var g = b[f[1]]; g[f[2]] = (g[f[2]] || 0) + q;
          var aa = g.a[area] || (g.a[area] = {E: 0, T: 0}); aa[f[2]] = (aa[f[2]] || 0) + q;
        });
      });
    });
  });
  var chavesProducao = {}; Object.keys(bruto).forEach(function(k) { chavesProducao[k.toLowerCase()] = 1; });
  var pessoas = {};
  Object.keys(bruto).forEach(function(k) {
    // Rotinas automáticas (Rotina Cancelamento, Rotina Quitação...) contam como Customer.
    var cc = contaCustomer_(k);
    var c = /^rotina\b/i.test(String(k).trim())
      ? {h: {email: '', nome: String(k).trim(), coord: 'Coordenação A', funcao: 'Rotina (automação)'}, via: 'rotina'}
      : (cc ? {h: {email: String(k).trim().toLowerCase(), nome: cc.nome, coord: cc.coord, funcao: cc.funcao}, via: 'conta_customer'}
            : casarHeadcount_(k, hc, idx, chavesProducao));
    var ehEmail = k.indexOf('@') > 0;
    var id = c ? (c.h.email || c.h.nome) : k;
    var p = pessoas[id] || (pessoas[id] = {
      email: c ? c.h.email : (ehEmail ? k.toLowerCase() : ''), nome: c ? c.h.nome : (ehEmail ? '' : k),
      coord: c ? c.h.coord : '', funcao: c ? c.h.funcao : '', hc: !!c, via: c ? c.via : '', orig: [],
      ag: {E: 0, T: 0, a: {}}, lt: {E: 0, T: 0, a: {}}});
    if (p.orig.indexOf(k) < 0) p.orig.push(k);
    if (c && c.via === 'nome') p.via = 'nome';
    ['ag', 'lt'].forEach(function(t) {
      var s = bruto[k][t], d = p[t];
      d.E += s.E; d.T += s.T;
      if (s.F) d.F = (d.F || 0) + s.F; if (s.R) d.R = (d.R || 0) + s.R; if (s.S) d.S = (d.S || 0) + s.S; if (s.P) d.P = (d.P || 0) + s.P; // 07/10: S = resolvidos
      Object.keys(s.a).forEach(function(ar) {
        var x = d.a[ar] || (d.a[ar] = {E: 0, T: 0}); x.E += s.a[ar].E; x.T += s.a[ar].T;
        if (s.a[ar].F) x.F = (x.F || 0) + s.a[ar].F; if (s.a[ar].R) x.R = (x.R || 0) + s.a[ar].R; if (s.a[ar].S) x.S = (x.S || 0) + s.a[ar].S; if (s.a[ar].P) x.P = (x.P || 0) + s.a[ar].P;
      });
    });
  });
  gravarLinhaProducao_(data, JSON.stringify({data: data, atualizado: ll, pessoas: pessoas}));
}

function gravarLinhaProducao_IMPL_(data, json) {
  var sh = getSheet(ABA_PRODUCAO_DIARIA);
  var partes = [];
  for (var i = 0; i < json.length; i += CHUNK_MAX) partes.push(json.substring(i, i + CHUNK_MAX));
  if (!partes.length) partes = [''];
  var last = sh.getLastRow(), row = -1;
  if (last > 0) {
    var col = sh.getRange(1, 1, last, 1).getDisplayValues();
    for (var r = 0; r < col.length; r++) { if (col[r][0] === data) { row = r + 1; break; } }
  }
  var largAntiga = (row > 0) ? Math.max(sh.getLastColumn() - 1, 0) : 0;
  if (row < 0) row = last + 1;
  var larg = Math.max(partes.length, largAntiga, 1);
  var linha = [data];
  for (var j = 0; j < larg; j++) linha.push(partes[j] || '');
  var rg = sh.getRange(row, 1, 1, linha.length);
  rg.setNumberFormat('@');
  rg.setValues([linha]);
}

// Lê primeiro só a coluna de datas e depois apenas o bloco de linhas que interessa.
// Com a aba em ordem cronológica (ver ordenarProducaoDiaria), cada dia/mês é um bloco contínuo.
function lerLinhasProducao_(filtro) {
  var sh = getSheet(ABA_PRODUCAO_DIARIA);
  var last = sh.getLastRow(); if (last < 1) return [];
  var datas = sh.getRange(1, 1, last, 1).getDisplayValues();
  var idx = [];
  for (var r = 0; r < datas.length; r++) { if (filtro(String(datas[r][0]))) idx.push(r + 1); }
  if (!idx.length) return [];
  var ini = idx[0], fim = idx[idx.length - 1], larg = Math.max(2, sh.getLastColumn());
  var v = sh.getRange(ini, 1, fim - ini + 1, larg).getDisplayValues();
  return v.filter(function(row) { return filtro(String(row[0])); });
}

// Chamado pelo painel (google.script.run) ao clicar na data do Histórico.
// 14/10: férias do Customer — planilha "Performance Hub - Férias", aba Consolidado/26 (nome, setor, vínculo, início, fim, dias, e-mail)
var FERIAS_PLANILHA_ID = 'ID_REMOVIDO';
function feriasNorm_(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/\s+/g, ' ').trim(); }
function feriasTok_(s) { var ign = {DA: 1, DE: 1, DO: 1, DAS: 1, DOS: 1, E: 1}; return feriasNorm_(s).split(' ').filter(function(t) { return t && !ign[t]; }); }
// mesmo primeiro nome e todas as palavras do nome mais curto presentes no outro (ex.: "VALERIA CARVALHO DA SILVA" x "VALERIA CARVALHO DA SILVA PORTELA")
function feriasNomeCasa_(a, b) { var A = feriasTok_(a), B = feriasTok_(b); if (A.length < 2 || B.length < 2 || A[0] !== B[0]) return false; var me = A.length <= B.length ? A : B, ma = me === A ? B : A; return me.every(function(t) { return ma.indexOf(t) >= 0; }); }
function feriasDtTxt_(d, tz) { return Utilities.formatDate(d, tz || 'America/Sao_Paulo', 'dd/MM/yyyy'); } // 14/10: usa o fuso da planilha de férias (evita data 1 dia antes)
function feriasDtNum_(s) { var p = String(s).split('/'); return +(p[2] + p[1] + p[0]); }
function feriasLista_() {
  var c = CacheService.getScriptCache(), raw = null; try { raw = c.get('ferias_v3'); } catch (e) {}
  if (raw) { try { return JSON.parse(raw); } catch (e) {} }
  var ss = SpreadsheetApp.openById(FERIAS_PLANILHA_ID), sh = ss.getSheetByName('Consolidado/26'), tzF = ss.getSpreadsheetTimeZone() || 'UTC'; // planilha sem fuso: datas vêm como meia-noite UTC
  var hc = ss.getSheetByName('Headcount Consolidado'), hcL = [];
  if (hc && hc.getLastRow() > 1) hc.getRange(2, 2, hc.getLastRow() - 1, 3).getValues().forEach(function(r) { var em = String(r[2] || '').toLowerCase().trim(); if (r[0] && /@/.test(em)) hcL.push({nome: String(r[0]), email: em}); });
  var vals = sh.getDataRange().getValues(), out = [], vistos = {};
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i]; if (!r[0] || !(r[3] instanceof Date) || !(r[4] instanceof Date)) continue;
    var em = String(r[6] || '').toLowerCase().trim(), via = 'email';
    if (!/@/.test(em)) { var cand = {}; hcL.forEach(function(h) { if (feriasNomeCasa_(h.nome, r[0])) cand[h.email] = 1; }); var ks = Object.keys(cand); em = ks.length === 1 ? ks[0] : ''; via = em ? 'nome (headcount)' : ''; }
    var ini = feriasDtTxt_(r[3], tzF), fim = feriasDtTxt_(r[4], tzF), chave = (em || feriasNorm_(r[0])) + '|' + ini + '|' + fim;
    if (vistos[chave]) continue; vistos[chave] = 1;
    out.push({nome: String(r[0]), email: em, ini: ini, fim: fim, dias: +r[5] || null, via: via});
  }
  try { c.put('ferias_v3', JSON.stringify(out), 21600); } catch (e) {}
  return out;
}
// férias que tocam o mês, por e-mail das pessoas com produção no mês (cruza por e-mail; se não houver, pelas palavras do nome, candidato único)
function feriasDoMes_(mes, pessoas) {
  var L = feriasLista_(), m1 = +(mes.slice(3) + mes.slice(0, 2) + '01'), m2 = +(mes.slice(3) + mes.slice(0, 2) + '31'), porEmail = {}, out = {};
  Object.keys(pessoas || {}).forEach(function(k) { var p = pessoas[k]; if (p && p.email) porEmail[String(p.email).toLowerCase()] = p; });
  L.forEach(function(f) {
    if (feriasDtNum_(f.fim) < m1 || feriasDtNum_(f.ini) > m2) return;
    var em = f.email && porEmail[f.email] ? f.email : '';
    if (!em) { var cand = {}; Object.keys(porEmail).forEach(function(e2) { var p = porEmail[e2]; if (p.nome && feriasNomeCasa_(p.nome, f.nome)) cand[e2] = 1; }); var ks = Object.keys(cand); if (ks.length === 1) em = ks[0]; }
    if (!em) return;
    (out[em] = out[em] || []).push({ini: f.ini, fim: f.fim, dias: f.dias});
  });
  return out;
}
function feriasSeguro_(mes, pessoas) { try { return feriasDoMes_(mes, pessoas); } catch (e) { return {}; } }
// 14/10: fotos do Slack — guardadas na aba fotos_slack (e-mail, foto, atualizado); lidas com cache de 6h
var ABA_FOTOS_SLACK = 'fotos_slack';
function salvarFotosSlack_(lista) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID), sh = ss.getSheetByName(ABA_FOTOS_SLACK) || ss.insertSheet(ABA_FOTOS_SLACK);
  var agora = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');
  var linhas = [['email', 'foto', 'atualizado']];
  (lista || []).forEach(function(x) { var em = String(x && x.email || '').toLowerCase().trim(), ft = String(x && x.foto || '').trim(); if (em && /^https:\/\//.test(ft)) linhas.push([em, ft, agora]); });
  sh.clearContents(); sh.getRange(1, 1, linhas.length, 3).setValues(linhas);
  try { CacheService.getScriptCache().remove('fotos_slack_map'); } catch (e) {}
  return {ok: true, total: linhas.length - 1};
}
function fotoSlack_(email) {
  var c = CacheService.getScriptCache(), raw = null, m = null;
  try { raw = c.get('fotos_slack_map'); } catch (e) {}
  if (raw) { try { m = JSON.parse(raw); } catch (e) { m = null; } }
  if (!m) {
    m = {}; var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(ABA_FOTOS_SLACK);
    if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function(r) { if (r[0] && r[1]) m[String(r[0]).toLowerCase()] = String(r[1]); });
    try { c.put('fotos_slack_map', JSON.stringify(m), 21600); } catch (e) {}
  }
  return m[String(email || '').toLowerCase()] || '';
}
// 14/10: detalhe de UMA pessoa no mês (dia a dia, por área), com a coordenação de cada dia (histórico de gestão)
function getAgenteMes(mes, email) {
  email = String(email || '').toLowerCase();
  var hojeA = diaEmAndamentoBRT_(), rows = lerLinhasProducao_(function(d) { return d.slice(3) === mes && d !== hojeA; }); // 15/10: só dias fechados
  var ctx = contextoHistorico_(), out = {email: email, nome: '', funcao: '', dias: []};
  var lim = function(g) { g = g || {}; var a = {}; Object.keys(g.a || {}).forEach(function(ar) { var x = g.a[ar] || {}; a[ar] = {E: +x.E || 0, T: +x.T || 0, S: +x.S || 0, P: +x.P || 0, R: +x.R || 0}; }); return {E: +g.E || 0, T: +g.T || 0, S: +g.S || 0, P: +g.P || 0, R: +g.R || 0, F: +g.F || 0, a: a}; };
  rows.forEach(function(r) {
    var reg; try { reg = JSON.parse(r.slice(1).join('')); reclassificarReg_(reg, ctx); } catch (e) { return; }
    var P = reg.pessoas || {};
    Object.keys(P).forEach(function(k) {
      var p = P[k]; if (String(p.email || '').toLowerCase() !== email) return;
      if (p.nome) out.nome = p.nome; if (p.funcao) out.funcao = p.funcao;
      out.dias.push({d: String(r[0]), coord: p.coord || '', ag: lim(p.ag), lt: lim(p.lt)});
    });
  });
  out.dias.sort(function(a, b) { return dataNum_(a.d) - dataNum_(b.d); });
  try { out.foto = fotoSlack_(email); } catch (e) { out.foto = ''; }
  try { var pp = {}; pp[email] = {email: email, nome: out.nome}; out.ferias = (feriasDoMes_(mes, pp)[email]) || []; } catch (e) { out.ferias = []; } // 14/10: férias da pessoa no mês
  return JSON.stringify(out);
}
function getProducaoDiaCalc_(data) {
  var rows = lerLinhasProducao_(function(d) { return d === data; });
  if (!rows.length) return '';
  var raw = rows[0].slice(1).join('');
  try { var reg = JSON.parse(raw); reclassificarReg_(reg, contextoHistorico_()); return JSON.stringify(reg); } catch (e) { return raw; }
}

// Uso único (pelo editor): deixa a aba producao_diaria em ordem cronológica.
function ordenarProducaoDiaria() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = getSheet(ABA_PRODUCAO_DIARIA);
    var last = sh.getLastRow(); if (last < 2) return;
    var larg = sh.getLastColumn();
    var v = sh.getRange(1, 1, last, larg).getDisplayValues();
    v.sort(function(a, b) { return dataNum_(a[0]) - dataNum_(b[0]); });
    var rg = sh.getRange(1, 1, last, larg);
    rg.setNumberFormat('@');
    rg.setValues(v);
    console.log('producao_diaria ordenada: ' + last + ' linhas, de ' + v[0][0] + ' a ' + v[last - 1][0]);
  } finally { lock.releaseLock(); }
}

function listarDiasProducaoSeguro_() {
  try {
    var sh = getSheet(ABA_PRODUCAO_DIARIA);
    var last = sh.getLastRow(); if (last < 1) return [];
    return sh.getRange(1, 1, last, 1).getDisplayValues().map(function(x) { return x[0]; }).filter(String);
  } catch (e) { return []; }
}

// ── CONSOLIDADO MENSAL da produção do Customer (soma feita no servidor) ──
// mes = 'MM/yyyy'. Devolve o mês pedido agregado (por pessoa, por dia,
// por coordenação e totais) e os totais do mês anterior para comparação.
// 08/10: produção de agentes e de lote por área e por dia (encerrados + transferidos), para a aba Capacidade x Realizado
function getProducaoAreasDias(dias) {
  var set = {}; (dias || []).forEach(function(d) { set[String(d)] = 1; });
  var v = lerLinhasProducao_(function(d) { return !!set[d]; });
  var ctx = contextoHistorico_(), out = {};
  for (var r = 0; r < v.length; r++) {
    var d = String(v[r][0] || '');
    try {
      var reg = JSON.parse(v[r].slice(1).join('')); if (!reg || !reg.pessoas) continue;
      reclassificarReg_(reg, ctx);
      var o = out[d] = {};
      Object.keys(reg.pessoas).forEach(function(id) {
        var p = reg.pessoas[id];
        if (!p.hc) return; // 08/10: mesmo critério do Consolidado — quem não está no Headcount fica fora (contas de sistema/automação)
        ['ag', 'lt'].forEach(function(t) {
          // 10/10: o detalhe por área pode contar a mesma ação em duas áreas (ex.: transferência na origem e no destino).
          // Para bater com o total da pessoa (igual à Produção do dia), cada área recebe a sua proporção do total.
          var g = p[t] || {}, aa = g.a || {}, totP = (Number(g.E) || 0) + (Number(g.T) || 0), soma = 0, porArea = {};
          Object.keys(aa).forEach(function(ar) { var x = aa[ar] || {}; var val = (Number(x.E) || 0) + (Number(x.T) || 0); if (val) { porArea[ar] = val; soma += val; } });
          if (!soma || !totP) return;
          Object.keys(porArea).forEach(function(ar) { var z = o[ar] = o[ar] || {ag: 0, lt: 0}; z[t] += porArea[ar] * totP / soma; });
        });
      });
    } catch (e) {}
  }
  Object.keys(out).forEach(function(d) { Object.keys(out[d]).forEach(function(ar) { out[d][ar].ag = Math.round(out[d][ar].ag); out[d][ar].lt = Math.round(out[d][ar].lt); }); });
  return JSON.stringify(out);
}

function getProducaoMesCalc_(mes) {
  var p = String(mes || '').split('/'); var mm = parseInt(p[0], 10), yy = parseInt(p[1], 10);
  if (!mm || !yy) return '';
  var pm = mm === 1 ? 12 : mm - 1, py = mm === 1 ? yy - 1 : yy;
  var kAtual = ('0' + mm).slice(-2) + '/' + yy, kPrev = ('0' + pm).slice(-2) + '/' + py;
  // Mês em andamento: o mês anterior entra só até o mesmo dia de hoje (mesmo período), para a comparação ser justa.
  var hoje = hojeBRT_(), aberto = diaEmAndamentoBRT_(), emAndamento = hoje.slice(3) === kAtual, ateDia = emAndamento ? parseInt(hoje.slice(0, 2), 10) - (aberto ? 1 : 0) : 31; /* 19/10: hoje entra depois das 20h50 */ // 15/10: só dias fechados (até ontem)
  var v = lerLinhasProducao_(function(d) { var k = d.slice(3); return (k === kAtual && d !== aberto) || (k === kPrev && parseInt(d.slice(0, 2), 10) <= ateDia); });
  if (!v.length) return '';
  var ctx = contextoHistorico_();
  var atual = agregarMes_(v, kAtual, ctx), prev = agregarMes_(v, kPrev, ctx);
  return JSON.stringify({mes: kAtual, atual: atual, ferias: feriasSeguro_(kAtual, atual.pessoas), anterior: prev ? {totais: prev.totais, coords: prev.coords, pessoas: prev.pessoas} : null, mesAnterior: kPrev, periodoAnterior: emAndamento ? ('01 a ' + ('0' + ateDia).slice(-2) + '/' + kPrev.slice(0, 2)) : ''});
}

function agregarMes_(v, key, ctx) {
  var regs = [];
  for (var r = 0; r < v.length; r++) {
    var d = String(v[r][0] || ''); if (d.slice(3) !== key) continue;
    try { var reg = JSON.parse(v[r].slice(1).join('')); if (reg && reg.pessoas) { reclassificarReg_(reg, ctx); regs.push(reg); } } catch (e) {}
  }
  if (!regs.length) return null;
  regs.sort(function(a, b) { return a.data < b.data ? -1 : 1; });
  var pessoas = {}, porDia = [], coords = {}, ultimo = '';
  regs.forEach(function(reg) {
    var dia = {data: reg.data, E: 0, T: 0, ag: 0, lt: 0, agE: 0, agT: 0, ltE: 0, ltT: 0, agR: 0, ltR: 0, agF: 0, agS: 0, ltS: 0, agP: 0, ltP: 0, agentes: 0, fora: 0, coords: {}}; // 22/10: + ltR (reabertura do lote)
    var agDia = {};
    Object.keys(reg.pessoas).forEach(function(id) {
      var p = reg.pessoas[id];
      p.coord = normCoord_(p.coord);
      var ag = (p.ag.E || 0) + (p.ag.T || 0), lt = (p.lt.E || 0) + (p.lt.T || 0), t = ag + lt;
      var rR = (p.ag && p.ag.R) || 0, rF = (p.ag && p.ag.F) || 0, lR = (p.lt && p.lt.R) || 0;
    var rS = (p.ag && p.ag.S) || 0, lS = (p.lt && p.lt.S) || 0, rP = (p.ag && p.ag.P) || 0, lP = (p.lt && p.lt.P) || 0; // 07/10: resolvidos (Concluído/Fechado)
      if (!t && !rR && !rF) return;
      var kP = id + '|' + (p.coord || ''); // 13/10: uma linha por pessoa × coordenação (quem mudou de coordenação no mês fica com os dias certos em cada uma)
      var P = pessoas[kP] || (pessoas[kP] = {pid: id, email: p.email, nome: p.nome, coord: p.coord, funcao: p.funcao || '', hc: !!p.hc, via: p.via || '', orig: p.orig || [],
                                            dias: 0, diasAg: 0, diasLt: 0, ag: {E: 0, T: 0, a: {}}, lt: {E: 0, T: 0, a: {}}});
      if (p.nome) P.nome = p.nome; if (p.coord) P.coord = p.coord; if (p.hc) P.hc = true; if (p.funcao) P.funcao = p.funcao; // 14/10: cargo
      var dN = dataNum_(reg.data); if (!P.diN || dN < P.diN) { P.diN = dN; P.di = reg.data; } if (!P.dfN || dN > P.dfN) { P.dfN = dN; P.df = reg.data; } // 13/10: período nesta coordenação
      var dnP = dataNum_(reg.data); if (!P.d1n || dnP < P.d1n) { P.d1n = dnP; P.d1 = String(reg.data).slice(0, 5); } if (!P.d2n || dnP > P.d2n) { P.d2n = dnP; P.d2 = String(reg.data).slice(0, 5); } // 13/10: dias na coordenação
      if (p.via === 'historico') P.via = 'historico'; if (p.saida) P.saida = p.saida;
      if (t) { P.dias++; if (ag) P.diasAg++; if (lt) P.diasLt++; }
      if (rR) P.ag.R = (P.ag.R || 0) + rR; if (lR) P.lt.R = (P.lt.R || 0) + lR; if (rF) P.ag.F = (P.ag.F || 0) + rF;
    if (rS) P.ag.S = (P.ag.S || 0) + rS; if (lS) P.lt.S = (P.lt.S || 0) + lS; if (rP) P.ag.P = (P.ag.P || 0) + rP; if (lP) P.lt.P = (P.lt.P || 0) + lP;
      ['ag', 'lt'].forEach(function(k) {
        P[k].E += p[k].E || 0; P[k].T += p[k].T || 0;
        Object.keys(p[k].a || {}).forEach(function(ar) { var x = P[k].a[ar] || (P[k].a[ar] = {E: 0, T: 0}); x.E += p[k].a[ar].E || 0; x.T += p[k].a[ar].T || 0;
          if (p[k].a[ar].F) x.F = (x.F || 0) + p[k].a[ar].F; if (p[k].a[ar].R) x.R = (x.R || 0) + p[k].a[ar].R;
          if (p[k].a[ar].S) x.S = (x.S || 0) + p[k].a[ar].S; if (p[k].a[ar].P) x.P = (x.P || 0) + p[k].a[ar].P; }); // 10/10: resolvidos e pend./aband. por área (a dica do Consolidado lê daqui)
      });
      if (!p.hc) { dia.fora += t; return; }
      dia.agR += rR; dia.ltR += lR; dia.agF += rF; dia.agS += rS; dia.ltS += lS; dia.agP += rP; dia.ltP += lP;
      var cr = p.coord || '(sem coordenação)';
      var CR = coords[cr] || (coords[cr] = {E: 0, T: 0, ag: 0, lt: 0, agE: 0, agT: 0, ltE: 0, ltT: 0, agentes: {}, diasAgente: 0, dias: {}});
      CR.agR = (CR.agR || 0) + rR; CR.ltR = (CR.ltR || 0) + lR; CR.agF = (CR.agF || 0) + rF; CR.agS = (CR.agS || 0) + rS; CR.ltS = (CR.ltS || 0) + lS; CR.agP = (CR.agP || 0) + rP; CR.ltP = (CR.ltP || 0) + lP;
      if (!t) return;
      dia.E += (p.ag.E || 0) + (p.lt.E || 0); dia.T += (p.ag.T || 0) + (p.lt.T || 0); dia.ag += ag; dia.lt += lt;
      dia.agE += p.ag.E || 0; dia.agT += p.ag.T || 0; dia.ltE += p.lt.E || 0; dia.ltT += p.lt.T || 0;
      if (ag) agDia[id] = 1;
      var c = p.coord || '(sem coordenação)';
      var dc = dia.coords[c] || (dia.coords[c] = {ag: 0, lt: 0, E: 0, T: 0, agentes: 0});
      dc.ag += ag; dc.lt += lt; dc.E += (p.ag.E || 0) + (p.lt.E || 0); dc.T += (p.ag.T || 0) + (p.lt.T || 0); if (ag) dc.agentes++;
      var C = coords[c] || (coords[c] = {E: 0, T: 0, ag: 0, lt: 0, agE: 0, agT: 0, ltE: 0, ltT: 0, agentes: {}, diasAgente: 0, dias: {}});
      C.E += (p.ag.E || 0) + (p.lt.E || 0); C.T += (p.ag.T || 0) + (p.lt.T || 0); C.ag += ag; C.lt += lt;
      C.agE += p.ag.E || 0; C.agT += p.ag.T || 0; C.ltE += p.lt.E || 0; C.ltT += p.lt.T || 0;
      if (ag) { C.agentes[id] = 1; C.diasAgente++; } C.dias[reg.data] = 1;
    });
    dia.agentes = Object.keys(agDia).length;
    porDia.push(dia);
    if (String(reg.atualizado || '') > ultimo) ultimo = String(reg.atualizado || '');
  });
  var tot = {E: 0, T: 0, ag: 0, lt: 0, agE: 0, agT: 0, ltE: 0, ltT: 0, agR: 0, ltR: 0, agF: 0, agS: 0, ltS: 0, diasS: 0, baseS: 0, baseE: 0, agP: 0, ltP: 0, diasP: 0, contasLote: 0, total: 0, dias: porDia.length, agentes: 0, diasAgente: 0, fora: 0};
  porDia.forEach(function(d) { tot.E += d.E; tot.T += d.T; tot.ag += d.ag; tot.lt += d.lt; tot.fora += d.fora;
    tot.agE += d.agE; tot.agT += d.agT; tot.ltE += d.ltE; tot.ltT += d.ltT; tot.agR += d.agR || 0; tot.ltR += d.ltR || 0; tot.agF += d.agF || 0; tot.agS += d.agS || 0; tot.ltS += d.ltS || 0; tot.agP += d.agP || 0; tot.ltP += d.ltP || 0; if ((d.agP || 0) + (d.ltP || 0) > 0) tot.diasP++; if ((d.agS || 0) + (d.ltS || 0) > 0) { tot.diasS++; tot.baseS += (d.ag || 0) + (d.lt || 0); tot.baseE += (d.E || 0); } });
  var ltSet = {}; Object.keys(pessoas).forEach(function(k) { var q = pessoas[k].lt || {}; if ((q.E || 0) + (q.T || 0) > 0) ltSet[pessoas[k].pid || k] = 1; }); tot.contasLote = Object.keys(ltSet).length; // 13/10: pessoas distintas
  tot.total = tot.ag + tot.lt;
  var agSet = {}; Object.keys(pessoas).forEach(function(k) { var P = pessoas[k]; if (P.hc && (P.ag.E + P.ag.T) > 0) { if (!agSet[P.pid || k]) { agSet[P.pid || k] = 1; tot.agentes++; } tot.diasAgente += P.diasAg; } }); // 13/10: agentes distintos
  tot.mediaDia = tot.dias ? tot.total / tot.dias : 0;
  tot.mediaAgenteDia = tot.diasAgente ? tot.ag / tot.diasAgente : 0;
  var coordsOut = {};
  Object.keys(coords).forEach(function(c) {
    var C = coords[c];
    coordsOut[c] = {E: C.E, T: C.T, ag: C.ag, lt: C.lt, agE: C.agE, agT: C.agT, ltE: C.ltE, ltT: C.ltT, agR: C.agR || 0, ltR: C.ltR || 0, agF: C.agF || 0, agS: C.agS || 0, ltS: C.ltS || 0, agP: C.agP || 0, ltP: C.ltP || 0, total: C.ag + C.lt, agentes: Object.keys(C.agentes).length, diasAgente: C.diasAgente,
                    dias: Object.keys(C.dias).length, mediaAgenteDia: C.diasAgente ? C.ag / C.diasAgente : 0};
  });
  return {dias: porDia, pessoas: pessoas, coords: coordsOut, totais: tot, ultimo: ultimo};
}

// ── HISTÓRICO DE GESTÃO: ex-Customer (desligados / saíram do time) ──
// Quem não está mais no Headcount atual volta a contar como Customer nos
// dias em que, pela planilha de histórico de gestão, estava numa coordenação
// do Customer (= coordenações que existem hoje no Headcount). Aplicado na
// leitura, então vale para todos os dias já salvos.
var HIST_GESTAO_SS_ID = 'ID_REMOVIDO';
var HIST_GESTAO_GID   = 1774657778;


function dataNum_(s) {
  var p = String(s || '').trim().split(/[\/\-\.]/);
  if (p.length !== 3) return 0;
  var y = +String(p[2]).replace(/\D.*$/, ''); if (y < 100) y += 2000; // 13/10: ano com 2 dígitos
  return y * 10000 + (+p[1]) * 100 + (+p[0]);
}

function lerHistGestao_() {
  var ss = SpreadsheetApp.openById(HIST_GESTAO_SS_ID), sh = null;
  ss.getSheets().forEach(function(s) { if (s.getSheetId() === HIST_GESTAO_GID) sh = s; });
  if (!sh) return null;
  var v = sh.getDataRange().getDisplayValues();
  var H = v[0].map(function(x) { return normNome_(x); });
  var iE = H.indexOf('email do analista'), iL = H.indexOf('lider'), iC = H.indexOf('coordenacao'),
      iI = H.indexOf('data inicio'), iF = H.indexOf('data fim'), iM = H.indexOf('motivo');
  if (iE < 0) iE = 0; if (iL < 0) iL = 2; if (iC < 0) iC = 3; if (iI < 0) iI = 5; if (iF < 0) iF = 6; if (iM < 0) iM = 7;
  var porEmail = {}, lider = {};
  for (var r = 1; r < v.length; r++) {
    var em = String(v[r][iE] || '').trim().toLowerCase(); if (!em) continue;
    var row = {lider: String(v[r][iL] || '').trim(), coord: normCoord_(String(v[r][iC] || '').trim()),
               ini: dataNum_(v[r][iI]), fim: dataNum_(v[r][iF]), fimTxt: String(v[r][iF] || '').trim(), motivo: String(v[r][iM] || '').trim()};
    (porEmail[em] = porEmail[em] || []).push(row);
    if (row.lider && row.coord) { var kl = normNome_(row.lider); (lider[kl] = lider[kl] || []).push({ini: row.ini, coord: row.coord}); }
  }
  return {porEmail: porEmail, lider: lider};
}

// Coordenação do período: a da própria linha; se vazia, a do líder na data mais próxima.
function coordDoPeriodo_(hg, row) {
  if (row.coord) return row.coord;
  var l = hg.lider[normNome_(row.lider)]; if (!l || !l.length) return '';
  var melhor = '', dist = Infinity;
  l.forEach(function(x) { var d = Math.abs(x.ini - row.ini); if (d < dist) { dist = d; melhor = x.coord; } });
  return melhor;
}

// Índice compacto dos ex-Customer, montado a partir do Headcount + histórico de gestão.
// Fica em cache por 10 minutos: ler as duas planilhas externas leva 3–5 s, o cache ~0,1 s.
var CTX_HIST_TTL = 600;
function montarContextoHistorico_() {
  var coords = {}, hcEmails = {};
  lerHeadcountCustomer_().forEach(function(h) { if (h.coord) coords[h.coord] = 1; if (h.email) hcEmails[h.email] = h.coord || 1; });
  coords['Coordenação A'] = 1;
  var hg = lerHistGestao_(), idx = {};
  if (hg) Object.keys(hg.porEmail).forEach(function(em) {
    var rows = hg.porEmail[em], per = [];
    // Quem não está no Headcount só volta a contar se de fato SAIU (último período encerrado).
    // Quem segue ativo em outro time (período em aberto) não é Customer — vale o Headcount.
    var ultimo = rows.reduce(function(x, y) { return (y.ini > x.ini) ? y : x; });
    if (!hcEmails[em] && !ultimo.fim && !/desligamento/i.test(ultimo.motivo || '')) return; // 22/10: desligamento sem Data Fim também conta como saída
    // [início, fim, coordenação, 1 se é o período atual (em aberto)]
    rows.forEach(function(r) { var c = coordDoPeriodo_(hg, r); if (c && coords[c] && r.ini) per.push([r.ini, r.fim || 0, c, r.fim ? 0 : 1]); });
    if (!per.length) return;
    var s = '';
    if (!hcEmails[em]) {
      var ult = rows.reduce(function(x, y) { return (y.ini > x.ini) ? y : x; });
      s = /desligamento/i.test(ult.motivo) ? (ult.fimTxt ? 'desligado em ' + ult.fimTxt.slice(0, 5) : 'desligado')
        : (ult.fim ? 'saiu do Customer em ' + ult.fimTxt.slice(0, 5) : 'não está no headcount atual');
    }
    idx[em] = {p: per, s: s, hc: hcEmails[em] ? 1 : 0};
  });
  // 22/10: Headcount atual (coordenação, cargo, nome e admissão) para quem entrou no Headcount depois de já ter produção gravada
  var hcAtual = {};
  lerHeadcountCustomer_().forEach(function(h) { if (h.email && h.coord) hcAtual[String(h.email).toLowerCase()] = {c: h.coord, f: h.funcao || '', n: h.nome || '', a: dataNum_(h.adm || '')}; });
  return {coords: coords, idx: idx, hcAtual: hcAtual};
}

function contextoHistorico_() {
  var cache = CacheService.getScriptCache();
  try {
    var n = cache.get('ctxhist3_n');
    if (n) {
      var keys = []; for (var i = 0; i < +n; i++) keys.push('ctxhist3_' + i);
      var parts = cache.getAll(keys), s = '';
      for (var j = 0; j < +n; j++) { if (parts['ctxhist3_' + j] == null) { s = null; break; } s += parts['ctxhist3_' + j]; }
      if (s) return JSON.parse(s);
    }
  } catch (e) {}
  var ctx = montarContextoHistorico_();
  try {
    var str = JSON.stringify(ctx), obj = {}, k = 0;
    for (var p = 0; p < str.length; p += 40000) { obj['ctxhist3_' + k] = str.substring(p, p + 40000); k++; }
    obj['ctxhist3_n'] = String(k);
    cache.putAll(obj, CTX_HIST_TTL);
  } catch (e) { console.error('cache ctxhist: ' + e); }
  return ctx;
}

// Rodar pelo editor para forçar releitura imediata (ex.: logo após editar o histórico de gestão).
function limparCacheHistorico() {
  var cache = CacheService.getScriptCache(), n = +(cache.get('ctxhist3_n') || 0), keys = ['ctxhist3_n'];
  for (var i = 0; i < Math.max(n, 20); i++) keys.push('ctxhist3_' + i);
  cache.removeAll(keys);
  console.log('cache do histórico de gestão limpo');
}

var COORD_SEMPRE_HEADCOUNT_ = {'pessoa@exemplo.com': 1, 'pessoa@exemplo.com': 1, 'pessoa@exemplo.com': 1};
// 22/10: quem entrou no Headcount depois de já ter produção gravada (ex.: novatos cadastrados com atraso).
// O dia gravado sem coordenação passa para a coordenação do Headcount atual, desde a data de admissão.
// Vale para todos os dias já salvos, porque é aplicado na leitura.
function reclassificarPeloHeadcount_(p, em, d, ctx) {
  var h = ctx && ctx.hcAtual && ctx.hcAtual[em]; if (!h || !h.c) return false;
  if (h.a && d && d < h.a) return false; // antes da admissão não muda
  p.hc = true; p.coord = h.c; if (!p.funcao) p.funcao = h.f; if (!p.nome) p.nome = h.n; p.via = 'hc_posterior';
  return true;
}

function reclassificarReg_(reg, ctx) {
  if (!ctx || !ctx.idx || !reg || !reg.pessoas) return reg;
  var d = dataNum_(reg.data);
  Object.keys(reg.pessoas).forEach(function(id) {
    var p = reg.pessoas[id]; if (!p.email) return;
    // Contas fixas do Customer (fora do Headcount, como as rotinas): valem para todos os dias, inclusive os já gravados.
    var ccFixa = contaCustomer_(p.email);
    if (ccFixa) { p.hc = true; p.coord = ccFixa.coord; p.funcao = ccFixa.funcao; if (!p.nome) p.nome = ccFixa.nome; p.via = 'conta_customer'; delete p.saida; return; }
    if (p.hc) {
      // Quem já conta como Customer: nos períodos encerrados usa a coordenação da época;
      // no período atual (em aberto) mantém a do Headcount, que é a fonte oficial de hoje.
      var eh = ctx.idx[String(p.email).toLowerCase()];
      if (!eh) return;
      var perH = null; eh.p.forEach(function(x) { if (x[0] <= d && (!x[1] || d <= x[1]) && (!perH || x[0] >= perH[0])) perH = x; }); // 14/10: se mais de uma linha cobre o dia, vale a de início mais recente
      // 13/10: a linha sem data fim do histórico de gestão é a coordenação ATUAL da pessoa (vale sobre o Headcount);
      // exceções combinadas: Pessoa D, Pessoa E e Pessoa F ficam sempre com a coordenação do Headcount.
      if (perH && perH[2] && perH[2] !== p.coord && !COORD_SEMPRE_HEADCOUNT_[String(p.email).toLowerCase()]) { p.coordHoje = p.coord; p.coord = perH[2]; }
      return;
    }
    var em = String(p.email).toLowerCase();
    var e = ctx.idx[em];
    if (!e) { reclassificarPeloHeadcount_(p, em, d, ctx); return; } // 22/10
    var c = '';
    var cIni = 0; e.p.forEach(function(x) { if (x[0] <= d && (!x[1] || d <= x[1]) && x[0] >= cIni) { c = x[2]; cIni = x[0]; } }); // 14/10: idem
    // 22/10: produção depois do desligamento conta para a última coordenação da pessoa (não fica sem coordenação)
    if (!c && !e.hc && /^desligado/.test(e.s || '')) { var ult = null; e.p.forEach(function(x) { if (x[1] && x[1] < d && (!ult || x[1] > ult[1])) ult = x; }); if (ult) c = ult[2]; }
    if (!c) { reclassificarPeloHeadcount_(p, em, d, ctx); return; } // 22/10
    p.hc = true; p.coord = c;
    if (e.hc) { p.via = 'hc_posterior'; }   // está no headcount hoje, mas não estava quando o dia foi gravado
    else { p.via = 'historico'; if (e.s) p.saida = e.s; }
  });
  return reg;
}

// ── DIAGNÓSTICO: tamanho da planilha (rodar pelo editor) ──
function diagnosticoPlanilha() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var out = [], totCelulas = 0, totChars = 0;
  ss.getSheets().forEach(function(sh) {
    var mr = sh.getMaxRows(), mc = sh.getMaxColumns(), lr = sh.getLastRow(), lc = sh.getLastColumn();
    var chars = 0, maxCel = 0;
    if (lr > 0 && lc > 0) {
      sh.getRange(1, 1, lr, lc).getDisplayValues().forEach(function(row) { row.forEach(function(c) { var n = String(c).length; chars += n; if (n > maxCel) maxCel = n; }); });
    }
    totCelulas += mr * mc; totChars += chars;
    out.push({aba: sh.getName(), gradeLinhas: mr, gradeColunas: mc, celulasAlocadas: mr * mc, linhasUsadas: lr, colunasUsadas: lc, caracteres: chars, maiorCelula: maxCel});
  });
  console.log(JSON.stringify({totalCelulasAlocadas: totCelulas, limiteCelulas: 10000000, totalCaracteres: totChars, CHUNK_MAX: CHUNK_MAX, abas: out}));
}

// ── DIAGNÓSTICO: tempo de cada etapa ao abrir um dia (rodar pelo editor) ──
function diagnosticoTempos() {
  var r = {}, t;
  t = Date.now(); limparCacheHistorico(); getProducaoDia('25/09/2026'); r.abrirDia_semCache = Date.now() - t;
  t = Date.now(); getProducaoDia('25/09/2026'); r.abrirDia_comCache = Date.now() - t;
  t = Date.now(); getProducaoDia('10/09/2026'); r.abrirOutroDia_comCache = Date.now() - t;
  t = Date.now(); getProducaoMes('09/2026'); r.abrirMes_comCache = Date.now() - t;
  console.log(JSON.stringify(r));
}

function versaoCodigo() { console.log("Code.gs painel oficial (ex-homolog)"); }

// ── CONFIGURAÇÕES EDITÁVEIS (aba "config"; editadas na aba Upload do painel) ──
var ABA_CONFIG = 'config';
var CONFIG_PADRAO = {
  lote: ['usuario.01','usuario.02','usuario.03','usuario.04','usuario.05','usuario.06',
         'usuario.07','usuario.08','usuario.09','usuario.10','usuario.11','usuario.12',
         'usuario.13','usuario.14','usuario.15','usuario.16','usuario.17','usuario.18',
         'usuario.19','usuario.20','conta.teste','usuario.21','usuario.22','usuario.23','usuario.24']
        .map(function(u) { return u + '@exemplo.com'; }),
  aliases: [['IA & Automação', 'Coordenação A'], ['Rotinas', 'Coordenação A'], ['Pessoa B', 'Pessoa B Sobrenome'], ['Pessoa C', 'Pessoa C Sobrenome']]
};
var RE_EMAIL_MT = /^[a-z0-9._-]+@empresa\.app$/;
var __CFG = null;

function limparConfig_(c) {
  c = c || {};
  var emails = function(lst) {
    var vistos = {}, out = [];
    (lst || []).forEach(function(x) {
      var e = String(x || '').trim().toLowerCase(); if (!e) return;
      if (e.indexOf('@') < 0) e += '@exemplo.com';
      if (RE_EMAIL_MT.test(e) && !vistos[e]) { vistos[e] = 1; out.push(e); }
    });
    return out;
  };
  return {lote: emails(c.lote)};
}

function lerConfig_() {
  var cache = CacheService.getScriptCache(), s = cache.get('cfg_painel');
  if (s) { try { return JSON.parse(s); } catch (e) {} }
  var c = null;
  try { var raw = lerCelulao(getSheet(ABA_CONFIG)); if (raw) c = JSON.parse(raw); } catch (e) {}
  c = limparConfig_(c || CONFIG_PADRAO);
  if (!c.lote.length) c.lote = limparConfig_(CONFIG_PADRAO).lote; // nunca deixa a lista de lote vazia
  try { cache.put('cfg_painel', JSON.stringify(c), 300); } catch (e) {}
  return c;
}

function cfg_() {
  if (!__CFG) {
    var c = lerConfig_(), an = {};
    CONFIG_PADRAO.aliases.forEach(function(p) { an[normNome_(p[0])] = p[1]; });
    c.aliasesNorm = an; __CFG = c;
  }
  return __CFG;
}

// Chamado pelo painel (aba Upload).
function getConfig() { return JSON.stringify(lerConfig_()); }

function salvarConfig(json) {
  var c = limparConfig_(JSON.parse(json));
  if (!c.lote.length) throw new Error('A lista de contas de lote não pode ficar vazia.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { gravarCelulao(getSheet(ABA_CONFIG), JSON.stringify(c)); } finally { lock.releaseLock(); }
  CacheService.getScriptCache().remove('cfg_painel'); __CFG = null;
  limparCacheHistorico();
  return JSON.stringify({ok: true, lote: c.lote.length});
}

// Formato lido pelo n8n: lista de lote já pronta para o SQL (só e-mails validados).
function configParaN8n_() {
  var c = lerConfig_();
  return {lote: c.lote, lote_sql: c.lote.map(function(e) { return "'" + e + "'"; }).join(','), atualizado: new Date().toISOString()};
}

// ── REPROCESSAR PRODUÇÃO DO CUSTOMER (botão da aba Upload) ──
// Sem senha guardada: o painel pede um código de uso único (10 min) com as datas; o n8n recebe só o código
// e confirma com o Apps Script (validar_reprocesso) quais datas processar. O código é apagado ao ser usado.
var REPROCESSO_WEBHOOK = 'https://exemplo.invalid';

function criarPedidoReprocesso(ini, fim) {
  bloquearNaRodada_();
  var re = /^(\d{2})\/(\d{2})\/(\d{4})$/, a = re.exec(String(ini || '')), b = re.exec(String(fim || ''));
  if (!a || !b) throw new Error('Datas inválidas.');
  var d0 = new Date(+a[3], +a[2] - 1, +a[1]), d1 = new Date(+b[3], +b[2] - 1, +b[1]);
  var hoje = new Date(); hoje.setHours(0, 0, 0, 0);
  if (d1 < d0) throw new Error('A data final é anterior à inicial.');
  if (d1 > hoje) throw new Error('A data final ainda não chegou.'); // hoje entra como parcial (até a última hora fechada)
  if ((d1 - d0) / 86400000 > 45) throw new Error('Máximo de 45 dias por vez.');
  var cache = CacheService.getScriptCache();
  if (cache.get('rep_em_andamento')) throw new Error('Já existe um reprocessamento iniciado há poucos minutos. Aguarde ele terminar.');
  var nonce = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  cache.put('rep_' + nonce, JSON.stringify({data_ini: ini, data_fim: fim}), 600);
  var dias = 0; for (var d = new Date(d0); d <= d1; d.setDate(d.getDate() + 1)) if (d.getDay() !== 0) dias++;
  jobCriar_(nonce, 'reprocessar', dias, ini + ' a ' + fim);
  return JSON.stringify({nonce: nonce, url: REPROCESSO_WEBHOOK, dias: dias});
}

function validarPedidoReprocesso_(nonce) {
  if (!nonce || !/^[a-f0-9]{64}$/.test(String(nonce))) return {ok: false};
  var cache = CacheService.getScriptCache(), s = cache.get('rep_' + nonce);
  if (!s) return {ok: false};
  cache.remove('rep_' + nonce);
  var p = JSON.parse(s);
  cache.put('rep_em_andamento', '1', 300); // evita dois reprocessamentos ao mesmo tempo
  jobMarcar_(nonce, {estado: 'rodando'});
  return {ok: true, data_ini: p.data_ini, data_fim: p.data_fim};
}

// ── RECUPERAÇÃO DO D0 DO HISTÓRICO ──
// Mesma regra do n8n (Montar STATE + Montar historico de hoje): produção de tickets abertos no dia,
// só de agentes do Headcount, por área e hora (até as 20h). Campos _pa (acumulado), _ph (última hora)
// e prod::/prodph:: por área. As fotos de SLA (_i/_f) já gravadas são preservadas.
function salvarHistoricoD0_(data, linhas) {
  if (!/^\d{2}\/\d{2}\/\d{4}$/.test(String(data || ''))) return;
  var emails = {}; lerHeadcountCustomer_().forEach(function(h) { if (h.email) emails[h.email] = 1; });
  var d0 = {};
  (linhas || []).forEach(function(r) {
    var area = String(r.area_resolvedora || '').trim(); if (!area || area === 'None' || area === 'null') return;
    var em = String(r.agente_email || '').trim().toLowerCase(); if (!emails[em]) return;
    var h = parseInt(String(r.hora || '').split(':')[0], 10); if (isNaN(h) || h > 20) return;
    var q = parseInt(r.tickets_produzidos, 10) || 0; if (!q) return;
    var o = d0[area] || (d0[area] = {}); o[h] = (o[h] || 0) + q;
  });
  var MAPA = {'Nível 1': 'N1', 'Nível 2': 'N2', 'Nível 3': 'N3', 'Cobrança': 'Cobr', 'Reclame aqui': 'RA', 'Tratamento em lote': 'TLote', 'Resolução automática': 'ResAut'};
  var acum = function(o) { var ks = Object.keys(o || {}); return ks.length ? ks.reduce(function(s, k) { return s + o[k]; }, 0) : null; };
  var ultH = function(o) { var ks = Object.keys(o || {}).map(Number); return ks.length ? o[Math.max.apply(null, ks)] : null; };
  var sh = getSheet(ABA_HISTORICO), raw = lerCelulao(sh), H = raw ? JSON.parse(raw) : [];
  var idx = -1; H.forEach(function(r, i) { if (r.data === data && r.tipo === 'D0') idx = i; });
  var row = idx >= 0 ? H[idx] : {data: data, tipo: 'D0'};
  Object.keys(row).forEach(function(k) { if (k.indexOf('prod::') === 0 || k.indexOf('prodph::') === 0) delete row[k]; });
  Object.keys(MAPA).forEach(function(area) {
    var c = MAPA[area];
    if (!(c + '_i' in row)) row[c + '_i'] = null;
    if (!(c + '_f' in row)) row[c + '_f'] = null;
    row[c + '_pa'] = acum(d0[area]); row[c + '_ph'] = ultH(d0[area]);
  });
  Object.keys(d0).forEach(function(area) { row['prod::' + area] = acum(d0[area]); row['prodph::' + area] = ultH(d0[area]); });
  row.recalculado = true;
  if (idx < 0) H.push(row);
  var dn = function(s) { var p = String(s).split('/'); return (+p[2]) * 10000 + (+p[1]) * 100 + (+p[0]); };
  var ordem = {Backlog: 0, D0: 1};
  H.sort(function(x, y) { return (dn(y.data) - dn(x.data)) || ((ordem[x.tipo] != null ? ordem[x.tipo] : 9) - (ordem[y.tipo] != null ? ordem[y.tipo] : 9)); });
  gravarCelulao(sh, JSON.stringify(H));
}

// ── CONTAS FIXAS DO CUSTOMER ──
// Contas que contam como Customer sob uma coordenação mesmo sem estar no Headcount (igual às rotinas).
// A conta de lote conta.teste fica sob o Coordenação A; a de lote em si é controlada na aba Upload → Contas de lote.
var CONTAS_CUSTOMER = {
  'pessoa@exemplo.com': {nome: 'conta.teste (conta de lote)', coord: 'Coordenação A', funcao: 'Conta de lote (automação)'}
};
function contaCustomer_(k) { return CONTAS_CUSTOMER[String(k || '').trim().toLowerCase()] || null; }

// ── RECUPERAR MOTIVOS (botão da aba Upload) ──
// O n8n refaz as Queries 4, 5 e 6 lendo a tabela de acompanhamento como ela estava em cada hora (time travel)
// e manda só os campos da aba Motivos. Nada de backlog, SLA, D0 ou produção é tocado.
// ── Motivos x SLA: lista de tickets de uma célula (área × motivo × faixa × hora) ──────────────────────
// O painel pede a lista; o Apps Script filtra a foto dos tickets abertos daquela hora (gravada pelo n8n a cada
// rodada na aba tickets_lista) e devolve na hora — sem chamar o n8n, então funciona fora da VPN.
var TKM_AREAS = ['Nível 1','Nível 2','Nível 3','Customer Atendimento','Reclame aqui','Tratamento em lote','Resolução automática'];
var TKM_FAIXAS = ['d0','1 dia','2 dias','3 dias','4-5 dias','6-10 dias','11-20 dias','maior 20 dias','backlog','total'];
function getTicketsMotivoCalc_(area, motivo, faixa, hora, ultimaHora, data) {
  hora = Number(hora); ultimaHora = Number(ultimaHora);
  if (TKM_AREAS.indexOf(area) < 0 || TKM_FAIXAS.indexOf(faixa) < 0 || !(hora >= 8 && hora <= 20) || !(ultimaHora >= 8 && ultimaHora <= 20)
      || !/^\d{4}-\d{2}-\d{2}$/.test(String(data)) || String(motivo || '').length > 300) {
    return JSON.stringify({ok: false, erro: 'Pedido inválido.'});
  }
  return JSON.stringify(filtrarListaTickets_(String(data), hora, {modo: 'motivo', areas: [area], motivo: String(motivo || ''), faixa: faixa, bonus: Number(hora) === 8 ? bonusTkDoDia_(String(data), [area]) : null}));
}
// Faixas de SLA (abas N1-N2-N3, Customer e Demais Áreas): todos os motivos de 1 ou mais áreas.
// 06/10: origem do D0 EM ABERTO numa hora (a soma bate com a célula D0 da tabela por hora).
// Usa as fotos gravadas a cada hora: onde o ticket apareceu primeiro e a hora de abertura.
// 07/10: tickets do bônus das 8h (Triagem e sem área), gravados pelo n8n no estado: {id: {area, tipo: 'd0'|'bl'}}
function bonusTkDoDia_(data, areas) {
  var out = {};
  try {
    if (String(data).slice(8, 10) + '/' + String(data).slice(5, 7) + '/' + String(data).slice(0, 4) !== hojeBRT_()) return out;
    var est = JSON.parse(lerCelulao(getSheet(ABA_ESTADO)) || '{}');
    areas.forEach(function(a) {
      var b = ((est.state || est)[a] || {}).bonus_tk || {};
      (b.d0 || []).forEach(function(id) { out[String(id)] = {area: a, tipo: 'd0'}; });
      (b.bl || []).forEach(function(id) { if (!out[String(id)]) out[String(id)] = {area: a, tipo: 'bl'}; });
    });
  } catch (e) { console.error('bonusTkDoDia_: ' + e); }
  return out;
}
function getD0Origem(areas, hora, data) {
  hora = Number(hora);
  if (!Array.isArray(areas)) areas = [];
  areas = areas.map(String);
  var reArea = /^[A-Za-zÀ-ÿ0-9 _.\-\/()&]{1,80}$/;
  if (!areas.length || areas.length > 60 || areas.some(function(x) { return !reArea.test(x); })
      || !(hora >= 8 && hora <= 20) || !/^\d{4}-\d{2}-\d{2}$/.test(String(data))) {
    return JSON.stringify({ok: false, erro: 'Pedido inválido.'});
  }
  data = String(data);
  var listas = {};
  for (var k = 8; k <= Math.min(hora + 1, 20); k++) { try { listas[k] = lerListaTickets_(data, k); } catch (e) { listas[k] = null; } }
  if (!listas[hora]) return JSON.stringify({ok: false, erro: 'A lista de tickets das ' + ('0' + hora).slice(-2) + ':00 não está gravada.'});
  var primeira = {};
  for (var k2 = 8; k2 <= hora; k2++) {
    if (!listas[k2]) continue;
    listas[k2].linhas.forEach(function(r) { var id = String(r[0]); if (!primeira[id]) primeira[id] = {h: k2, area: String(r[1])}; });
  }
  var sig = areas.length === 1 ? ({'Nível 1': 'N1', 'Nível 2': 'N2', 'Nível 3': 'N3'}[areas[0]] || areas[0]) : 'Fila';
  var visto = {}, cont = {}, total = 0;
  function soma(o) { cont[o] = (cont[o] || 0) + 1; total++; }
  listas[hora].linhas.forEach(function(r) {
    var id = String(r[0]), ab = String(r[3] || '');
    if (areas.indexOf(String(r[1])) < 0 || visto[id] || ab.slice(0, 10) !== data) return;
    visto[id] = 1;
    var p = primeira[id];
    if (p && areas.indexOf(p.area) < 0) soma(p.area === 'Triagem' ? 'Triagem' : 'Veio de ' + p.area);
    else if (ab.slice(11, 16) < '08:00') soma(sig + ' antes das 8h');
    else soma('Concierge');
  });
  // às 8h o painel soma o bônus (tickets D0 da Triagem e sem área, direcionados pelo mapa de motivos do n8n)
  if (hora === 8 && listas[8]) {
    var bmap = bonusTkDoDia_(data, areas), onde = {};
    listas[8].linhas.forEach(function(r) { onde[String(r[0])] = String(r[1]); });
    Object.keys(bmap).forEach(function(id) {
      if (bmap[id].tipo !== 'd0' || visto[id]) return;
      visto[id] = 1; soma(onde[id] === 'Triagem' ? 'Triagem' : 'Sem área resolvedora');
    });
  }
  var linhas = Object.keys(cont).map(function(o) { return {origem: o, qtd: cont[o]}; }).sort(function(a, b) { return b.qtd - a.qtd; });
  return JSON.stringify({ok: true, total: total, linhas: linhas});
}
function getTicketsFaixaCalc_(areas, faixa, hora, ultimaHora, data) {
  hora = Number(hora); ultimaHora = Number(ultimaHora);
  if (!Array.isArray(areas)) areas = [];
  areas = areas.map(String);
  var reArea = /^[A-Za-zÀ-ÿ0-9 _.\-\/()&]{1,80}$/;
  if (!areas.length || areas.length > 60 || areas.some(function(x) { return !reArea.test(x); }) || TKM_FAIXAS.indexOf(faixa) < 0
      || !(hora >= 8 && hora <= 20) || !(ultimaHora >= 8 && ultimaHora <= 20) || !/^\d{4}-\d{2}-\d{2}$/.test(String(data))) {
    return JSON.stringify({ok: false, erro: 'Pedido inválido.'});
  }
  var res = filtrarListaTickets_(String(data), hora, {modo: 'sla', areas: areas, faixa: faixa, bonus: hora === 8 ? bonusTkDoDia_(String(data), areas) : null});
  return JSON.stringify(res);
}
// ── Lista de tickets abertos por hora (aba tickets_lista) ─────────────────────────────────────
// O n8n envia, a cada rodada, a foto dos tickets abertos (mesma tabela da rodada). Fica compactada (gzip + base64)
// numa linha por hora: A = 'AAAA-MM-DD HH', B = nº de pedaços, C… = pedaços de até 45.000 caracteres.
// Linhas: [ticketid, área, motivo, abertura 'AAAA-MM-DD HH:MM', status, responsável, personid, última mov., q6]
var ABA_TICKETS_LISTA = 'tickets_lista';
function salvarListaTickets_(o) {
  tklCacheBump_(); // 10/10: lista nova gravada → cache das listas de tickets descartado
  if (!o || !/^\d{4}-\d{2}-\d{2}$/.test(String(o.data)) || !(Number(o.hora) >= 0 && Number(o.hora) <= 23) || !Array.isArray(o.linhas)) return {ok: false, erro: 'lista inválida'};
  var chave = o.data + ' ' + ('0' + Number(o.hora)).slice(-2);
  var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify({data: o.data, hora: Number(o.hora), linhas: o.linhas}), 'application/json')).getBytes());
  var pedacos = []; for (var i = 0; i < b64.length; i += 45000) pedacos.push(b64.slice(i, i + 45000));
  var sh = getSheet(ABA_TICKETS_LISTA);
  var ult = sh.getLastRow(), chaves = ult ? sh.getRange(1, 1, ult, 1).getValues().map(function(r) { return String(r[0]); }) : [];
  // dia novo: limpa as horas do dia anterior
  if (chaves.length && chaves.some(function(k) { return k && k.slice(0, 10) !== o.data; })) { sh.clear(); chaves = []; }
  var linha = chaves.indexOf(chave) + 1; if (!linha) linha = chaves.length + 1;
  sh.getRange(linha, 1, 1, sh.getMaxColumns()).clearContent();
  if (sh.getMaxColumns() < pedacos.length + 2) sh.insertColumnsAfter(sh.getMaxColumns(), pedacos.length + 2 - sh.getMaxColumns());
  sh.getRange(linha, 1, 1, pedacos.length + 2).setValues([[chave, pedacos.length].concat(pedacos)]);
  return {ok: true, chave: chave, tickets: o.linhas.length, pedacos: pedacos.length};
}
function lerListaTickets_IMPL_(data, hora) {
  var sh = getSheet(ABA_TICKETS_LISTA), ult = sh.getLastRow(); if (!ult) return null;
  var chave = data + ' ' + ('0' + Number(hora)).slice(-2);
  var chaves = sh.getRange(1, 1, ult, 1).getValues().map(function(r) { return String(r[0]); });
  var linha = chaves.indexOf(chave) + 1; if (!linha) return null;
  var n = Number(sh.getRange(linha, 2).getValue()); if (!n) return null;
  var b64 = sh.getRange(linha, 3, 1, n).getValues()[0].join('');
  return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip')).getDataAsString());
}
// Mesmo critério das tabelas: Motivos x SLA = Query 6 (1 linha por ticket); Faixas de SLA = Query 2 (tickets distintos por área)
function filtrarListaTickets_(data, hora, f) {
  var lista = lerListaTickets_(data, hora);
  if (!lista) return {ok: false, erro: 'A lista de tickets das ' + ('0' + hora).slice(-2) + ':00 não está gravada. Ela passa a ser gravada a cada rodada; as horas anteriores à ativação deste recurso não têm lista.'};
  var FX = {'d0': [0, 0], '1 dia': [1, 1], '2 dias': [2, 2], '3 dias': [3, 3], '4-5 dias': [4, 5], '6-10 dias': [6, 10], '11-20 dias': [11, 20], 'maior 20 dias': [21, 99999], 'backlog': [1, 99999], 'total': [0, 99999]};
  var fx = FX[f.faixa]; if (!fx) return {ok: false, erro: 'Faixa inválida.'};
  var dRef = new Date(data + 'T12:00:00Z').getTime(), vistos = {}, out = [];
  lista.linhas.forEach(function(r) {
    var bz = f.bonus ? f.bonus[String(r[0])] : null, ehBonus = !!bz && f.areas.indexOf(r[1]) < 0;
    if (f.areas.indexOf(r[1]) < 0 && !ehBonus) return;
    if (f.modo === 'motivo' && (r[8] !== 1 || r[2] !== f.motivo)) return;
    var ab = String(r[3] || ''); if (!ab) return;
    var idade = Math.round((dRef - new Date(ab.slice(0, 10) + 'T12:00:00Z').getTime()) / 86400000);
    if (idade < fx[0] || idade > fx[1]) return;
    var k = r[0] + '|' + r[1]; if (vistos[k]) return; vistos[k] = 1;
    out.push({ticketid: r[0], area: ehBonus ? bz.area + ' (' + (r[1] === 'Triagem' ? 'Triagem' : 'sem área') + ' às 8h)' : r[1], motivo: r[2], abertura: ab + ':00', status: r[4], responsavel: r[5], personid: r[6], ult_mov: r[7] ? r[7] + ':00' : '', chegada: r[9] ? r[9] + ':00' : ''});
  });
  return {ok: true, total: out.length, voltouNoTempo: true, foto: data + ' ' + ('0' + hora).slice(-2) + ':40', tickets: out};
}

var MOTIVOS_WEBHOOK = 'https://exemplo.invalid';

function hojeBRT_() { return Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy'); }
function horaBRT_() { return parseInt(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'H'), 10); }
function diaOperacaoAnterior_() {
  var d = new Date(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy/MM/dd') + ' 12:00:00');
  d.setDate(d.getDate() - 1); if (d.getDay() === 0) d.setDate(d.getDate() - 1); // domingo não tem operação
  return Utilities.formatDate(d, 'America/Sao_Paulo', 'dd/MM/yyyy');
}

// Recuperação automática das horas atrasadas (pedido de 05/10/2026).
// A cada rodada gravada, confere se alguma hora de hoje antes da atual ficou sem backlog e, se ficou,
// pede ao n8n o mesmo "Recuperar horas" do botão (backlog, faixas de SLA e motivos, pela foto daquela hora).
// Cada hora é tentada no máximo uma vez por dia (não entra em laço); horas sem carga da tabela continuam vazias.
// Ligada em 05/10/2026, quando o n8n voltou a acessar o Databricks (false desliga).
var AUTO_RECUPERAR = false; // 28/10: desligado. O Google não alcança o n8n; a auto-recuperação agora roda dentro do n8n ("Auto-recuperar · Horas faltando")
function autoRecuperarHoras_(est) {
  // 12/10: a hora só conta como resolvida quando o n8n aceita o pedido; se a chamada falhar, tenta de novo nas próximas rodadas (até 3 vezes)
  if (!AUTO_RECUPERAR || !est || !est.state || !est.lastLoad) return;
  var hoje = hojeBRT_();
  if (Utilities.formatDate(new Date(est.lastLoad), 'America/Sao_Paulo', 'dd/MM/yyyy') !== hoje) return;
  var agora = horaBRT_(), ref = (est.state['Nível 1'] || {}).evo || {}, faltam = [];
  for (var h = 8; h < Math.min(agora, 21); h++) { var x = ref[String(h)]; if (!x || x.backlog == null) faltam.push(h); }
  if (!faltam.length) return;
  var props = PropertiesService.getScriptProperties(), chave = 'autorec2_' + hoje.replace(/\//g, '');
  var cont = {}; try { cont = JSON.parse(props.getProperty(chave) || '{}') || {}; } catch (e) { cont = {}; }
  var novas = faltam.filter(function(hh) { return (cont[hh] || 0) < 3; });
  if (!novas.length || CacheService.getScriptCache().get('mot_em_andamento')) return;
  var codigo = 0;
  try {
    var r = JSON.parse(criarPedidoMotivos(novas, false, {backlog: true, faixas: true, motivos: true}, null, true));
    var resp = UrlFetchApp.fetch(r.url + '?nonce=' + encodeURIComponent(r.nonce), {muteHttpExceptions: true, followRedirects: true});
    codigo = resp.getResponseCode();
  } catch (eF) { console.error('auto-recuperar: chamada falhou: ' + eF); }
  var aceito = codigo >= 200 && codigo < 300;
  novas.forEach(function(hh) { cont[hh] = aceito ? 99 : (cont[hh] || 0) + 1; });
  props.setProperty(chave, JSON.stringify(cont));
  console.log('auto-recuperar ' + novas.join(', ') + 'h · n8n respondeu ' + codigo + (aceito ? ' (aceito)' : ' (vai tentar de novo na próxima rodada)'));
}
function criarPedidoMotivos(horas, ontem, itens, dataDia, auto) {
  if (!auto) bloquearNaRodada_(); // a recuperação automática roda dentro da própria rodada
  // Dia anterior: refaz o que o painel guarda de um dia já passado (Histórico: início 8h e fim 20h) — ver salvarDiaRecuperado_
  if (dataDia && dataDia !== hojeBRT_()) return criarPedidoDia_(dataDia, !!ontem);
  // itens = o que recuperar em cada hora: {backlog, faixas, motivos}. Sem itens = só Motivos (compatível com o botão antigo).
  itens = itens ? {backlog: !!itens.backlog, faixas: !!itens.faixas, motivos: !!itens.motivos} : {backlog: false, faixas: false, motivos: true};
  if (!itens.backlog && !itens.faixas && !itens.motivos && !ontem) throw new Error('Escolha o que recuperar: Backlog, Faixas de SLA ou Motivos.');
  var agora = horaBRT_();
  var lst = [];
  (horas || []).forEach(function(h) { h = parseInt(h, 10); if (h >= 8 && h <= 20 && lst.indexOf(h) < 0) lst.push(h); });
  lst.sort(function(a, b) { return a - b; });
  var futuras = lst.filter(function(h) { return h > agora || (h === agora && parseInt(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'm'), 10) < 40); });
  if (futuras.length) throw new Error('A hora ' + futuras[0] + 'h ainda não chegou (a rodada é às h:40).');
  if (!lst.length && !ontem) throw new Error('Escolha pelo menos uma hora ou "Motivos de ontem".');
  if (lst.length && !itens.backlog && !itens.faixas && !itens.motivos) throw new Error('Escolha o que recuperar nas horas marcadas.');
  var cache = CacheService.getScriptCache();
  if (cache.get('mot_em_andamento')) throw new Error('Já existe uma recuperação em andamento. Aguarde ela terminar (o aviso no canto da tela mostra quando).');
  var nonce = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  // "Motivos de ontem" = o que a aba motivos_ontem deve guardar agora: até a rodada das 20h40 é o dia de
  // operação anterior; depois dela a aba já passa a guardar o início de hoje (que vira o "ontem" de amanhã).
  var dow = parseInt(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'u'), 10); // 7 = domingo
  var min = parseInt(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'm'), 10);
  var depoisDaUltima = agora > 20 || (agora === 20 && min >= 40);
  var ontemData = (depoisDaUltima && dow !== 7) ? hojeBRT_() : diaOperacaoAnterior_();
  var ped = {data: hojeBRT_(), horas: lst, ontem: !!ontem, ontemData: ontemData, itens: itens};
  cache.put('mot_' + nonce, JSON.stringify(ped), 600);
  jobCriar_(nonce, 'motivos', lst.length + (ontem ? 1 : 0), '');
  return JSON.stringify({nonce: nonce, url: MOTIVOS_WEBHOOK, horas: lst, ontem: !!ontem, ontemData: ped.ontemData});
}

function validarPedidoMotivos_(nonce) {
  if (!nonce || !/^[a-f0-9]{64}$/.test(String(nonce))) return {ok: false};
  var cache = CacheService.getScriptCache(), s = cache.get('mot_' + nonce);
  if (!s) return {ok: false};
  cache.remove('mot_' + nonce);
  cache.put('mot_em_andamento', '1', 300);
  jobMarcar_(nonce, {estado: 'rodando'});
  var p = JSON.parse(s); p.ok = true;
  return p;
}

// r = {data, horas: {h: {area: {sla, base?, atual}}}, versoes: {h: 'hh:mm'}, ontem?: {N1, N2, N3}, ontemVersao?}
function temChaves_(o) { return !!(o && typeof o === 'object' && Object.keys(o).length); }
function salvarMotivosRecuperados_(r) {
  if (!r || !/^\d{2}\/\d{2}\/\d{4}$/.test(String(r.data || ''))) return;
  if (r.modo === 'dia') salvarDiaRecuperado_(r);
  var sh = getSheet(ABA_ESTADO), raw = lerCelulao(sh), est = raw ? JSON.parse(raw) : {};
  var ll = String(est.lastLoad || ''), dataEst = ll ? (ll.substr(8, 2) + '/' + ll.substr(5, 2) + '/' + ll.substr(0, 4)) : '';
  var horas = Object.keys(r.horas || {}).map(Number).sort(function(a, b) { return a - b; });
  var it = r.itens || {motivos: true};
  var novoDia = false;
  if (horas.length && r.modo !== 'dia' && dataEst !== r.data) {
    if (r.data !== hojeBRT_()) { CacheService.getScriptCache().remove('mot_em_andamento'); return {erro: 'O painel está com o dia ' + (dataEst || '—') + ' e o pedido era de ' + r.data + ': nada foi gravado.'}; }
    // A primeira rodada de hoje não aconteceu (o estado ainda é do dia anterior): começa o dia de hoje com as
    // horas recuperadas, como a primeira rodada faria. As próximas rodadas completam o resto normalmente.
    var hMax = horas[horas.length - 1], pd = r.data.split('/');
    est = Object.assign({}, est, {state: {}, lastLoad: pd[2] + '-' + pd[1] + '-' + pd[0] + 'T' + String(hMax).padStart(2, '0') + ':40:00.000-03:00'});
    delete est.motivos_rec; dataEst = r.data; novoDia = true;
  }
  if (horas.length && dataEst === r.data) {
    var st = est.state || (est.state = {});
    horas.forEach(function(h) {
      var porArea = r.horas[h] || {};
      Object.keys(porArea).forEach(function(area) {
        var x = porArea[area] || {}, s = st[area] || (st[area] = {evo: {}, sla: {}, d0prod: {}});
        // Motivos só são gravados onde a área tem Motivos (áreas sem Motivos vêm vazias no backlog/SLA)
        if (it.motivos) {
          if (temChaves_(x.sla)) { if (!s.motivosSla) s.motivosSla = {}; s.motivosSla[String(h)] = x.sla; }
          if (h === 8 && temChaves_(x.base)) s.motivosBase = x.base;
        }
        // Backlog da hora (Query 1): mantém as entradas (D0 no dia), que vêm de outra consulta
        if (it.backlog && x.backlog != null) { if (!s.evo) s.evo = {}; var ant = s.evo[String(h)] || {}; s.evo[String(h)] = ant.entradas != null ? {backlog: x.backlog, entradas: ant.entradas} : {backlog: x.backlog}; }
        // Faixas de SLA da hora (Query 2): substitui as da hora inteira, para não sobrar faixa antiga
        if (it.faixas && x.faixas) { if (!s.sla) s.sla = {}; s.sla[String(h)] = x.faixas; }
      });
    });
    // "Hora atual" só é trocada se a hora recuperada for a mais recente que existe no dia
    var maxRec = horas[horas.length - 1];
    Object.keys(st).forEach(function(area) {
      var s = st[area], x = (r.horas[maxRec] || {})[area];
      if (!it.motivos || !x || !temChaves_(x.atual)) return;
      var hs = Object.keys(s.motivosSla || {}).map(Number), maxDia = hs.length ? Math.max.apply(null, hs) : maxRec;
      if (maxRec >= maxDia) s.motivosAtual = x.atual;
    });
    // limpeza: tira entradas de Motivos vazias (não significam nada no painel)
    Object.keys(st).forEach(function(area) {
      var s = st[area];
      if (s.motivosSla) { Object.keys(s.motivosSla).forEach(function(k) { if (!temChaves_(s.motivosSla[k])) delete s.motivosSla[k]; }); if (!temChaves_(s.motivosSla)) delete s.motivosSla; }
      if (s.motivosAtual && !temChaves_(s.motivosAtual)) delete s.motivosAtual;
    });
    est.motivos_rec = {em: Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM HH:mm'), horas: r.versoes || {}, ontem: !!r.ontem, ontemVersao: r.ontemVersao || '', itens: it};
    gravarCelulao(sh, JSON.stringify(est));
  } else if (r.ontem) {
    est.motivos_rec = {em: Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM HH:mm'), horas: {}, ontem: true, ontemVersao: r.ontemVersao || ''};
    gravarCelulao(sh, JSON.stringify(est));
  }
  if (r.ontem && typeof r.ontem === 'object') gravarCelulao(getSheet(ABA_MOTIVOS_ONTEM), JSON.stringify(r.ontem));
  CacheService.getScriptCache().remove('mot_em_andamento');
  return {novoDia: novoDia};
}

// ── SITUAÇÃO DOS PEDIDOS (Reprocessar / Recuperar Motivos) ──
// enviado → rodando → ok | erro. O n8n informa progresso, conclusão e erros; o painel consulta com statusPedido().
function jobLer_(id) { if (!id) return null; var s = CacheService.getScriptCache().get('job_' + id); return s ? JSON.parse(s) : null; }
function jobCriar_(id, tipo, total, detalhe) {
  CacheService.getScriptCache().put('job_' + id, JSON.stringify({tipo: tipo, estado: 'enviado', total: total || 0, feitos: 0, detalhe: detalhe || '', msg: '', no: '', criado: Date.now(), atualizado: Date.now()}), 21600);
}
function jobMarcar_(id, patch) {
  var j = jobLer_(id); if (!j) return;
  if (j.estado === 'erro' && patch.estado && patch.estado !== 'erro') return; // um erro não é apagado por um progresso atrasado
  Object.keys(patch).forEach(function(k) { j[k] = patch[k]; }); j.atualizado = Date.now();
  CacheService.getScriptCache().put('job_' + id, JSON.stringify(j), 21600);
}
function statusPedido(id) {
  if (!id || !/^[a-f0-9]{64}$/.test(String(id))) return JSON.stringify({estado: 'desconhecido'});
  var j = jobLer_(id); if (!j) return JSON.stringify({estado: 'desconhecido'});
  j.agora = Date.now(); return JSON.stringify(j);
}

// ── RECUPERAR UM DIA ANTERIOR ──
// O painel só guarda de um dia passado o Histórico: Backlog e D0 do início (8h) e do fim (20h) e a linha de Motivos.
// O n8n refaz as horas 8 e 20 daquele dia (time travel) e aqui as linhas são refeitas com a mesma lógica da
// rodada das 20h40 ("Montar historico de hoje"). A produção D0 (_pa, _ph, prod::) é preservada: ela vem do Reprocessar.
function criarPedidoDia_(dataDia, querOntem) {
  var re = /^(\d{2})\/(\d{2})\/(\d{4})$/, a = re.exec(String(dataDia || ''));
  if (!a) throw new Error('Data inválida.');
  var d = new Date(+a[3], +a[2] - 1, +a[1]), hoje = new Date(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy/MM/dd') + ' 00:00:00');
  var dias = Math.round((hoje - d) / 86400000);
  if (dias < 0) throw new Error('Esse dia ainda não aconteceu.');
  if (dias === 0 && Number(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'H')) < 21) throw new Error('Para o dia de hoje, escolha as horas (a recuperação do dia inteiro de hoje fica disponível depois das 21h).'); // 25/11: depois das 21h o dia já fechou
  if (dias > 6) throw new Error('Só dá para recuperar até 6 dias atrás (é o período que o Databricks guarda).');
  if (d.getDay() === 0 && d < new Date(2026, 10, 2)) throw new Error('Domingo não tem operação.'); // 09/11: a partir de 02/11 há operação aos domingos
  var cache = CacheService.getScriptCache();
  if (cache.get('mot_em_andamento')) throw new Error('Já existe uma recuperação em andamento. Aguarde alguns minutos.');
  // "Motivos de ontem" só é regravado se esse dia for o que a aba motivos_ontem deve guardar agora
  var agora = horaBRT_(), min = parseInt(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'm'), 10);
  var dow = parseInt(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'u'), 10);
  var alvoOntem = ((agora > 20 || (agora === 20 && min >= 40)) && dow !== 7) ? hojeBRT_() : diaOperacaoAnterior_();
  var nonce = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  var ped = {data: dataDia, horas: [8, 20], ontem: false, ontemData: dataDia, itens: {backlog: true, faixas: true, motivos: true}, modo: 'dia', gravarOntem: !!querOntem && dataDia === alvoOntem};
  cache.put('mot_' + nonce, JSON.stringify(ped), 600);
  jobCriar_(nonce, 'motivos', 1, dataDia);
  return JSON.stringify({nonce: nonce, url: MOTIVOS_WEBHOOK, horas: [], ontem: ped.gravarOntem, ontemData: dataDia, modo: 'dia', data: dataDia});
}

function salvarDiaRecuperado_(r) {
  var h8 = (r.horas || {})['8'] || {}, h20 = (r.horas || {})['20'] || {};
  var colMap = {'Nível 1': 'N1', 'Nível 2': 'N2', 'Nível 3': 'N3', 'Cobrança': 'Cobr', 'Reclame aqui': 'RA', 'Tratamento em lote': 'TLote', 'Resolução automática': 'ResAut'};
  var sh = getSheet(ABA_HISTORICO), raw = lerCelulao(sh), H = raw ? JSON.parse(raw) : [];
  function linha(tipo) { for (var i = 0; i < H.length; i++) if (H[i].data === r.data && H[i].tipo === tipo) return H[i]; return null; }
  var bl = linha('Backlog') || {data: r.data, tipo: 'Backlog'}, d0 = linha('D0') || {data: r.data, tipo: 'D0'}, ms = linha('MotivosSLA');
  var msAnt = {}; try { msAnt = ms && ms.dados ? JSON.parse(ms.dados) : {}; } catch (e) { msAnt = {}; }
  function somaFaixas(porFaixa) { if (!porFaixa) return null; var t = 0; Object.keys(porFaixa).forEach(function(f) { if (f !== 'd0') t += (porFaixa[f] || 0); }); return t; }
  var motivos = {};
  Object.keys(colMap).forEach(function(area) {
    var col = colMap[area], a8 = h8[area] || {}, a20 = h20[area] || {};
    var ini = a8.backlog != null ? a8.backlog : null, fim = a20.backlog != null ? a20.backlog : null;
    if (ini != null || fim != null) { bl[col + '_i'] = ini; bl[col + '_f'] = fim; bl[col + '_pa'] = (ini != null && fim != null) ? ini - fim : null; bl[col + '_ph'] = null; }
    var di = a8.faixas && a8.faixas.d0 != null ? a8.faixas.d0 : null, df = a20.faixas && a20.faixas.d0 != null ? a20.faixas.d0 : null;
    if (di != null) d0[col + '_i'] = di;
    if (df != null) d0[col + '_f'] = df;
    // mesma regra da rodada: início = primeira foto que existe, fim = última foto que existe (se só há uma, é a mesma)
    var s8 = a8.sla || {}, s20 = a20.sla || {}, t8 = temChaves_(s8), t20 = temChaves_(s20);
    if (t8 || t20) {
      var sI = t8 ? s8 : s20, sF = t20 ? s20 : s8, linhas = {};
      Object.keys(Object.assign({}, sI, sF)).forEach(function(mot) { var i = somaFaixas(sI[mot]), f = somaFaixas(sF[mot]); linhas[mot] = {inicio: i, fim: f, diferenca: (i != null && f != null) ? i - f : null}; });
      motivos[area] = {linhas: linhas, fotos: (msAnt[area] && msAnt[area].fotos) || ((t8 && t20) ? 2 : 1), hora_inicio: t8 ? 8 : 20, hora_fim: t20 ? 20 : 8};
    }
  });
  var novas = [bl, d0]; if (temChaves_(motivos)) novas.push({data: r.data, tipo: 'MotivosSLA', dados: JSON.stringify(motivos)});
  H = H.filter(function(x) { return !novas.some(function(n) { return n.data === x.data && n.tipo === x.tipo; }); }).concat(novas);
  H.sort(function(a, b) { return b.data.split('/').reverse().join('').localeCompare(a.data.split('/').reverse().join('')); });
  gravarCelulao(sh, JSON.stringify(H));
  if (r.gravarOntem) { var mo = {}; [['Nível 1', 'N1'], ['Nível 2', 'N2'], ['Nível 3', 'N3']].forEach(function(p) { mo[p[1]] = (h8[p[0]] || {}).base || {}; }); gravarCelulao(getSheet(ABA_MOTIVOS_ONTEM), JSON.stringify(mo)); }
  // o registro de recuperação aparece no cartão
  var shE = getSheet(ABA_ESTADO), rawE = lerCelulao(shE), est = rawE ? JSON.parse(rawE) : {};
  est.motivos_rec = {em: Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM HH:mm'), horas: {}, dia: r.data, ontem: !!r.gravarOntem, ontemVersao: '', itens: {backlog: true, faixas: true, motivos: true}};
  gravarCelulao(shE, JSON.stringify(est));
}

// Recusa pedidos de recuperação/reprocessamento durante a rodada normal (h:38–h:47), para ela não sobrescrever o resultado
function bloquearNaRodada_() {
  var h = horaBRT_(), mi = parseInt(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'm'), 10), dow = parseInt(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'u'), 10);
  if (dow !== 7 && h >= 8 && h <= 20 && mi >= 38 && mi <= 47) throw new Error('A rodada das ' + h + 'h40 está acontecendo agora. Tente de novo a partir das ' + h + 'h48, para ela não sobrescrever o que for recuperado.');
}

// ── EMERGÊNCIA: n8n fora do ar ──
// O painel monta uma consulta única (Queries 1, 2, 4, 5 e 6 com time travel), a pessoa roda no Databricks e sobe o CSV.
// O painel roda o MESMO código do n8n (bônus da Triagem + montagem da hora), guardado aqui no pacote, e grava pela
// mesma rotina do Recuperar horas. O mapeamento motivo → área vem direto da planilha, sem passar pelo n8n.
var ABA_EMERGENCIA = 'emergencia_codigo';
var MAPEAMENTO_MOTIVOS = {doc: 'ID_REMOVIDO', aba: 'motivos'};
function getPacoteEmergencia() { return lerCelulao(getSheet(ABA_EMERGENCIA)) || ''; }
// Mesmo formato que o nó "Google Sheets - Ler mapeamento motivos" do n8n entrega (cabeçalho = chave, com row_number)
function getMapeamentoMotivos() {
  var sh = SpreadsheetApp.openById(MAPEAMENTO_MOTIVOS.doc).getSheetByName(MAPEAMENTO_MOTIVOS.aba);
  if (!sh) throw new Error('Aba "' + MAPEAMENTO_MOTIVOS.aba + '" do mapeamento não encontrada.');
  var val = sh.getDataRange().getDisplayValues(), cab = val[0] || [], out = [];
  for (var i = 1; i < val.length; i++) {
    if (val[i].join('') === '') continue;
    var o = {row_number: i + 1}; cab.forEach(function(c, j) { if (c !== '') o[c] = val[i][j]; }); out.push(o);
  }
  return JSON.stringify(out);
}
function salvarRecuperacaoManual(json) {
  bloquearNaRodada_();
  var r = JSON.parse(json);
  if (!r || r.data !== hojeBRT_()) throw new Error('A emergência grava só o dia de hoje (' + hojeBRT_() + ').');
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var res = salvarMotivosRecuperados_(r) || {};
    if (res.erro) throw new Error(res.erro);
    return JSON.stringify(res);
  } finally { lock.releaseLock(); }
}

// ── EMERGÊNCIA: Reprocessar produção com o n8n fora do ar ──
// O painel monta a consulta (Queries 10, 11 e 3 do ramo Reprocessar, uma por dia), a pessoa roda no Databricks e sobe
// o CSV; o painel roda o mesmo "Montar dia" do n8n e manda o resultado para a MESMA gravação do botão Reprocessar (doPost).
function getLoteSqlEmergencia() { return configParaN8n_().lote_sql; }
function salvarReprocessoManual(json) {
  bloquearNaRodada_();
  var p = JSON.parse(json);
  if (!p || !p.producao_backfill) throw new Error('Nada para gravar.');
  var bf = JSON.parse(p.producao_backfill), ll = String(bf.lastLoad || '');
  var data = ll.slice(8, 10) + '/' + ll.slice(5, 7) + '/' + ll.slice(0, 4);
  if (!/^\d{2}\/\d{2}\/\d{4}$/.test(data)) throw new Error('Dia inválido no arquivo.');
  var dd = new Date(+ll.slice(0, 4), +ll.slice(5, 7) - 1, +ll.slice(8, 10)), hoje = new Date(Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy/MM/dd') + ' 00:00:00');
  if (dd > hoje) throw new Error('O arquivo é de um dia que ainda não começou (' + data + ').');
  var ehHoje = dd.getTime() === hoje.getTime();
  if (ehHoje) conferirEstadoDeHoje_(); // hoje: grava a produção parcial (até a última hora fechada) também no painel
  var out = doPost({postData: {contents: JSON.stringify({producao_backfill: p.producao_backfill, historico_d0_backfill: p.historico_d0_backfill || null, origem: 'manual'})}});
  var r = {}; try { r = JSON.parse(out.getContent()); } catch (e) {}
  if (!r.ok) throw new Error('Apps Script: ' + (r.erro || 'não gravou'));
  var parcial = ehHoje ? aplicarProducaoHoje_(bf) : null;
  return JSON.stringify({ok: true, data: data, parcial: parcial});
}

// Reprocessar parcial de hoje: só grava se o painel já estiver no dia de hoje
// (senão a produção cairia em cima de outro dia).
function conferirEstadoDeHoje_() {
  var raw = lerCelulao(getSheet(ABA_ESTADO)), est = raw ? JSON.parse(raw) : {};
  var dia = est.lastLoad ? Utilities.formatDate(new Date(est.lastLoad), 'America/Sao_Paulo', 'dd/MM/yyyy') : '';
  if (dia !== hojeBRT_()) throw new Error('O painel ainda está no dia ' + (dia || 'sem dados') + '. Grave primeiro as horas de hoje (Emergência → Horas de hoje) e depois a produção parcial.');
}

// Coloca no painel a produção de hoje vinda do Reprocessar (parcial até a última hora fechada).
// Mexe só nos campos de produção: detalhe por pessoa e as somas por hora, iguais às da rodada
// (prod_agentes, prod_transf, lote_enc, lote_transf, prod_lote). Backlog, faixas e motivos ficam como estão.
function aplicarProducaoHoje_(bf, jaTemLock) {
  var lock = jaTemLock ? null : LockService.getScriptLock(); if (lock) lock.waitLock(30000); // dentro do doPost a trava já está com a execução
  try {
    var sh = getSheet(ABA_ESTADO), raw = lerCelulao(sh), est = raw ? JSON.parse(raw) : {};
    var MAPA = {detalhe_agentes: 'prod_agentes', detalhe_transf: 'prod_transf', detalhe_lote_enc: 'lote_enc', detalhe_lote_transf: 'lote_transf', detalhe_encfinal: null, detalhe_reab: null, detalhe_reab_lote: null, detalhe_res: null, detalhe_res_lote: null, detalhe_pa: null, detalhe_pa_lote: null};
    var src = (bf && bf.state) || {}, hMax = null;
    est.state = est.state || {};
    Object.keys(src).forEach(function(area) {
      var o = src[area] || {}, d = est.state[area] || (est.state[area] = {});
      Object.keys(MAPA).forEach(function(k) {
        var det = o[k]; if (!det) return;
        var soma = MAPA[k];
        d[k] = d[k] || {}; if (soma) d[soma] = d[soma] || {};
        Object.keys(det).forEach(function(h) {
          var hk = String(parseFloat(h)), pess = det[h] || {}, t = 0;
          Object.keys(pess).forEach(function(em) { t += Number(pess[em]) || 0; });
          d[k][hk] = pess;
          if (soma) d[soma][hk] = t;
          if (hMax === null || +hk > hMax) hMax = +hk;
        });
      });
      var horas = {};
      ['lote_enc', 'lote_transf', 'detalhe_agentes', 'detalhe_transf'].forEach(function(k) { Object.keys(d[k] || {}).forEach(function(h) { horas[h] = true; }); });
      Object.keys(horas).forEach(function(h) {
        if ((d.lote_enc && d.lote_enc[h] != null) || (d.lote_transf && d.lote_transf[h] != null)) {
          d.prod_lote = d.prod_lote || {};
          d.prod_lote[h] = ((d.lote_enc || {})[h] || 0) + ((d.lote_transf || {})[h] || 0);
        }
        var ag = {};
        [d.detalhe_agentes, d.detalhe_transf].forEach(function(x) { Object.keys((x || {})[h] || {}).forEach(function(em) { ag[em] = true; }); });
        d.headcount = d.headcount || {};
        if (Object.keys(ag).length && d.headcount[h] == null) d.headcount[h] = Object.keys(ag).length;
      });
    });
    est.prodParcial = {ate: hMax, gravadoEm: new Date().toISOString()};
    gravarCelulao(sh, JSON.stringify(est));
    return hMax;
  } finally { if (lock) lock.releaseLock(); }
}




// ===== 10/10: cache da Produção do dia e do Consolidado do mês =====
// O resultado pronto fica no CacheService (até 6 h) e é descartado sempre que a produção
// ou qualquer configuração do painel é gravada (a versão muda e a chave antiga deixa de valer).
function prodCacheVer_() { try { return PropertiesService.getScriptProperties().getProperty('PROD_VER') || '0'; } catch (e) { return '0'; } }
function prodCacheBump_() { try { PropertiesService.getScriptProperties().setProperty('PROD_VER', String(Date.now())); } catch (e) {} }
function cacheGetBig_(key) {
  try {
    var c = CacheService.getScriptCache(), n = parseInt(c.get(key + ':n'), 10);
    if (!n) return null;
    var ks = []; for (var i = 0; i < n; i++) ks.push(key + ':' + i);
    var m = c.getAll(ks), s = '';
    for (var j = 0; j < n; j++) { var p = m[key + ':' + j]; if (p == null) return null; s += p; }
    return s;
  } catch (e) { return null; }
}
function cachePutBig_(key, str, ttl) {
  try {
    var TAM = 40000, n = Math.ceil(str.length / TAM); if (!n || n > 60) return;
    var parts = {}; for (var i = 0; i < n; i++) parts[key + ':' + i] = str.substr(i * TAM, TAM);
    parts[key + ':n'] = String(n);
    CacheService.getScriptCache().putAll(parts, ttl || 21600);
  } catch (e) {}
}
function getProducaoMes(mes) {
  var k = 'pm11:' + mes + ':' + hojeBRT_() + ':' + prodCacheVer_(), c = cacheGetBig_(k);
  if (c != null) return c;
  var r = getProducaoMesCalc_(mes);
  if (r) cachePutBig_(k, r, 21600);
  return r;
}
function getProducaoDia(data) {
  var k = 'pd3:' + data + ':' + prodCacheVer_(), c = cacheGetBig_(k);
  if (c != null) return c;
  var r = getProducaoDiaCalc_(data);
  if (r) cachePutBig_(k, r, 21600);
  return r;
}
function gravarLinhaProducao_() { prodCacheBump_(); return gravarLinhaProducao_IMPL_.apply(this, arguments); }


// ===== 10/10: cache das listas de tickets (faixas de SLA e motivos) =====
function tklCacheVer_() { try { return PropertiesService.getScriptProperties().getProperty('TKL_VER') || '0'; } catch (e) { return '0'; } }
function tklCacheBump_() { try { PropertiesService.getScriptProperties().setProperty('TKL_VER', String(Date.now())); } catch (e) {} }
function lerListaTickets_(data, hora) {
  var k = 'tkl3:' + data + ':' + hora + ':' + tklCacheVer_(), c = cacheGetBig_(k);
  if (c != null) { try { return JSON.parse(c); } catch (e) {} }
  var r = lerListaTickets_IMPL_(data, hora);
  if (r) cachePutBig_(k, JSON.stringify(r), 21600);
  return r;
}
function tkCacheResp_(nome, args, calc) {
  var k = 'tkr3:' + nome + ':' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(args))) + ':' + tklCacheVer_();
  var c = cacheGetBig_(k); if (c != null) return c;
  var r = calc();
  try { var o = JSON.parse(r); if (o && o.ok !== false) cachePutBig_(k, r, 21600); } catch (e) {}
  return r;
}
function getTicketsFaixa(areas, faixa, hora, ultimaHora, data) {
  var a = [].slice.call(arguments);
  return tkCacheResp_('faixa', a, function() { return getTicketsFaixaCalc_.apply(null, a); });
}
function getTicketsMotivo() {
  var a = [].slice.call(arguments);
  return tkCacheResp_('motivo', a, function() { return getTicketsMotivoCalc_.apply(null, a); });
}













// 16/11: se a rodada das 20h40 cair, o histórico do dia fica sem início/fim/D0/Motivos.
// O n8n chama isto toda manhã: confere o dia anterior e, se faltar, cria o pedido de recuperação do dia (modo 'dia').
// 25/11: dia=hoje (usado pelo noturno das 21h30) confere o dia de hoje; sem parâmetro confere ontem (recuperação das 5h15)
function autoRecuperarDiaOntem_(opcao) {
  var tz = 'America/Sao_Paulo';
  var hojeNoite = (opcao === 'hoje');
  if (hojeNoite && Number(Utilities.formatDate(new Date(), tz, 'H')) < 21) return {acao: 'nada', data: Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy'), motivo: 'o dia de hoje ainda não fechou (só depois das 21h)'};
  var ontem = hojeNoite ? Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy') : Utilities.formatDate(new Date(new Date().getTime() - 24 * 3600 * 1000), tz, 'dd/MM/yyyy');
  try {
    var H = JSON.parse(lerCelulao(getSheet(ABA_HISTORICO)) || '[]');
    var bl = null, d0 = null;
    for (var i = 0; i < H.length; i++) { if (H[i].data === ontem && H[i].tipo === 'Backlog') bl = H[i]; if (H[i].data === ontem && H[i].tipo === 'D0') d0 = H[i]; }
    var completo = bl && bl.N1_i !== null && bl.N1_i !== undefined && bl.N1_f !== null && bl.N1_f !== undefined && d0 && d0.N1_f !== null && d0.N1_f !== undefined;
    if (completo) return {acao: 'nada', data: ontem, motivo: hojeNoite ? 'histórico de hoje já está salvo' : 'histórico de ontem já está salvo'};
    var r = criarPedidoDia_(ontem, false); var o = (typeof r === 'string') ? JSON.parse(r) : r;
    return {acao: 'recuperar', data: ontem, nonce: o.nonce, motivo: bl ? 'histórico de ontem incompleto' : 'histórico de ontem não foi salvo'};
  } catch (err) { return {acao: 'erro', data: ontem, motivo: String(err && err.message || err)}; }
}
