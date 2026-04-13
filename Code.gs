/**
 * Auto-Evolução — Apps Script (orquestração IA + Sheets + GitHub)
 *
 * Propriedades do script (Projeto > Propriedades):
 *   GITHUB_TOKEN         — Personal Access Token (escopo repo)
 *   IA_PROVIDER          — "openai" | "gemini"
 *   OPENAI_API_KEY       — se IA_PROVIDER=openai
 *   GEMINI_API_KEY       — se IA_PROVIDER=gemini
 *   OPENAI_MODEL         — opcional (default gpt-4o-mini)
 *   GEMINI_MODEL         — opcional (default gemini-1.5-flash)
 *   ADMIN_SECRET         — senha do painel admin (obrigatória para criar/reparar abas e triggers)
 *   MINUTOS_PARA_VALER   — opcional (default 5): texto de espera no painel do cliente após alteração
 *   MASTER_TOKEN         — token de 6+ dígitos para acesso de teste irrestrito (ex: 999999)
 *   MASTER_EMAIL         — e-mail associado ao master token (ex: admin@seudominio.com)
 *
 * Planilha: "Controle" (repo por token), "Alvos" (nome amigável → caminho Git oculto do cliente), "Logs", "Config".
 */

var SHEET_CONTROLE = 'Controle';
var SHEET_ALVOS = 'Alvos';
var SHEET_LOGS = 'Logs';
var SHEET_CONFIG = 'Config';

/** Cabeçalhos oficiais (fonte única para criar/reparar colunas). */
var SCHEMA_CONTROLE = ['Token', 'Status', 'Repositorio', 'Email', 'Permite_Script', 'ID_Cliente', 'Notas'];
/** Caminho_Git nunca é exibido ao cliente — só Nome_Exibicao. */
var SCHEMA_ALVOS = ['Token', 'Nome_Exibicao', 'Caminho_Git', 'Ativo', 'Permite_Criar_Novo'];
var SCHEMA_LOGS = ['Timestamp', 'Token', 'Arquivo', 'SHA_Anterior', 'Status', 'Detalhes'];
var SCHEMA_CONFIG = ['Chave', 'Valor', 'Atualizado'];

var TRIGGER_FUNC_VERIFICACAO = 'rotinaVerificacaoEstrutura_';
var TRIGGER_FUNC_ROTINA = 'rotinaAutomacaoDiaria_';

/** Propriedades do script para o modo de teste (Master Token). */
var MASTER_TOKEN_PROP = 'MASTER_TOKEN';
var MASTER_EMAIL_PROP = 'MASTER_EMAIL';
var MAX_DESC_LENGTH = 2000;

/**
 * Verifica se token+email correspondem às credenciais master configuradas.
 * As propriedades MASTER_TOKEN e MASTER_EMAIL devem ser definidas pelo admin.
 */
function isMaster_(token, email) {
  var p = PropertiesService.getScriptProperties();
  var mt = String(p.getProperty(MASTER_TOKEN_PROP) || '').trim();
  var me = normalizeEmail_(p.getProperty(MASTER_EMAIL_PROP) || '');
  if (!mt || !me) return false;
  return String(token || '').trim() === mt && normalizeEmail_(email) === me;
}

function doGet() {
  return HtmlService.createTemplateFromFile('interface')
    .evaluate()
    .setTitle('Atualizar app')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// --- Painel Admin: estrutura da planilha e automação ---

/**
 * Estado público (sem senha) para a UI: quais abas existem e se admin está configurável.
 */
function adminObterEstadoPlanilha() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var c = ss.getSheetByName(SHEET_CONTROLE);
    var a = ss.getSheetByName(SHEET_ALVOS);
    var l = ss.getSheetByName(SHEET_LOGS);
    var cfg = ss.getSheetByName(SHEET_CONFIG);
    var p = PropertiesService.getScriptProperties();
    return {
      ok: true,
      controle: !!c,
      alvos: !!a,
      logs: !!l,
      config: !!cfg,
      adminSecretDefinido: !!p.getProperty('ADMIN_SECRET'),
      masterTokenDefinido: !!(p.getProperty(MASTER_TOKEN_PROP) && p.getProperty(MASTER_EMAIL_PROP)),
      triggersInstalados: listarTriggersAutoEvolucao_().length
    };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

function adminValidarSenha_(senha) {
  var expected = PropertiesService.getScriptProperties().getProperty('ADMIN_SECRET');
  if (!expected) {
    return { ok: false, error: 'Defina ADMIN_SECRET nas propriedades do script antes de usar o painel admin.' };
  }
  if (String(senha || '') !== String(expected)) {
    return { ok: false, error: 'Senha admin inválida.' };
  }
  return { ok: true };
}

/**
 * Cria abas Controle, Logs e Config com cabeçalhos; repara colunas faltantes sem apagar dados.
 * @param {string} senha
 * @param {{ incluirConfig?: boolean, linhaExemplo?: boolean }} opcoes
 */
function adminInicializarEstrutura(senha, opcoes) {
  var auth = adminValidarSenha_(senha);
  if (!auth.ok) return auth;
  opcoes = opcoes || {};
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var relatorio = [];
    relatorio.push(criarOuRepararAba_(ss, SHEET_CONTROLE, SCHEMA_CONTROLE));
    relatorio.push(criarOuRepararAba_(ss, SHEET_ALVOS, SCHEMA_ALVOS));
    relatorio.push(criarOuRepararAba_(ss, SHEET_LOGS, SCHEMA_LOGS));
    if (opcoes.incluirConfig !== false) {
      relatorio.push(criarOuRepararAba_(ss, SHEET_CONFIG, SCHEMA_CONFIG));
      escreverConfig_(ss, 'ultima_inicializacao', new Date().toISOString());
    }
    if (opcoes.linhaExemplo) {
      var shC = ss.getSheetByName(SHEET_CONTROLE);
      if (shC && shC.getLastRow() < 2) {
        var ex = ['123456', 'ativo', 'usuario/repositorio', 'cliente@exemplo.com', 'não', '', 'Linha exemplo — apague ou edite'];
        shC.getRange(2, 1, 2, ex.length).setValues([ex]);
        relatorio.push('Linha de exemplo inserida em Controle.');
      }
    }
    formatarCabecalhos_(ss.getSheetByName(SHEET_CONTROLE));
    if (ss.getSheetByName(SHEET_ALVOS)) formatarCabecalhos_(ss.getSheetByName(SHEET_ALVOS));
    formatarCabecalhos_(ss.getSheetByName(SHEET_LOGS));
    if (ss.getSheetByName(SHEET_CONFIG)) formatarCabecalhos_(ss.getSheetByName(SHEET_CONFIG));
    return {
      ok: true,
      message: 'Estrutura criada ou reparada.',
      detalhes: relatorio
    };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

/**
 * Instala trigger diário (verificação de abas + heartbeat em Config).
 */
function adminInstalarAutomacaoDiaria(senha, horaUtc) {
  var auth = adminValidarSenha_(senha);
  if (!auth.ok) return auth;
  horaUtc = Math.min(23, Math.max(0, parseInt(horaUtc, 10) || 3));
  try {
    removerTriggersPorFuncao_([TRIGGER_FUNC_VERIFICACAO, TRIGGER_FUNC_ROTINA]);
    ScriptApp.newTrigger(TRIGGER_FUNC_ROTINA)
      .timeBased()
      .everyDays(1)
      .atHour(horaUtc)
      .create();
    return {
      ok: true,
      message: 'Automação diária instalada (UTC hora ' + horaUtc + '). Função: ' + TRIGGER_FUNC_ROTINA
    };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

function adminRemoverAutomacao(senha) {
  var auth = adminValidarSenha_(senha);
  if (!auth.ok) return auth;
  try {
    var n = removerTriggersPorFuncao_([TRIGGER_FUNC_VERIFICACAO, TRIGGER_FUNC_ROTINA]);
    return { ok: true, message: 'Removidos ' + n + ' gatilho(s).' };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

/**
 * Gera token numérico de 6 dígitos que ainda não existe em Controle.
 */
function adminGerarTokenNovo(senha) {
  var auth = adminValidarSenha_(senha);
  if (!auth.ok) return auth;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(SHEET_CONTROLE);
    if (!sh || sh.getLastRow() < 1) {
      return { ok: false, error: 'Crie a estrutura (Controle) antes de gerar tokens.' };
    }
    var data = sh.getDataRange().getValues();
    var headers = data[0].map(function (h) {
      return String(h).toLowerCase().trim().replace(/\s+/g, '_');
    });
    var iTok = headers.indexOf('token');
    if (iTok < 0) return { ok: false, error: 'Coluna Token não encontrada em Controle.' };
    var used = {};
    for (var r = 1; r < data.length; r++) {
      used[String(data[r][iTok] || '').trim()] = true;
    }
    for (var attempt = 0; attempt < 80; attempt++) {
      var tok = String(Math.floor(100000 + Math.random() * 900000));
      if (!used[tok]) return { ok: true, token: tok };
    }
    return { ok: false, error: 'Não foi possível gerar um token único.' };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

/**
 * Adiciona linha em Controle: código de 6 dígitos, e-mail do cliente e repo GitHub.
 * @param {boolean} [permiteScriptAvancado] — se true, cliente pode pedir alterações em arquivos .gs via IA
 */
function adminAdicionarProjeto(senha, repositorio, emailCliente, idCliente, notas, permiteScriptAvancado) {
  var auth = adminValidarSenha_(senha);
  if (!auth.ok) return auth;
  repositorio = String(repositorio || '').trim();
  emailCliente = normalizeEmail_(emailCliente);
  if (!repositorio) return { ok: false, error: 'Informe usuario/nome-do-repo.' };
  if (!emailCliente || !emailValido_(emailCliente)) {
    return { ok: false, error: 'Informe o e-mail do cliente (usado para confirmar o projeto no painel).' };
  }
  try {
    parseRepo_(repositorio);
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
  var g = adminGerarTokenNovo(senha);
  if (!g.ok) return g;
  var tok = g.token;
  var ps = permiteScriptAvancado === true || permiteScriptAvancado === 'sim' ? 'sim' : 'não';
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(SHEET_CONTROLE);
    if (!sh) return { ok: false, error: 'Aba Controle inexistente. Inicialize a estrutura primeiro.' };
    var row = [];
    for (var c = 0; c < SCHEMA_CONTROLE.length; c++) {
      var name = SCHEMA_CONTROLE[c].toLowerCase().replace(/\s+/g, '_');
      if (name === 'token') row.push(tok);
      else if (name === 'status') row.push('ativo');
      else if (name === 'repositorio') row.push(repositorio);
      else if (name === 'email') row.push(emailCliente);
      else if (name === 'permite_script') row.push(ps);
      else if (name === 'id_cliente') row.push(String(idCliente || '').trim());
      else if (name === 'notas') row.push(String(notas || '').trim());
      else row.push('');
    }
    sh.appendRow(row);
    return {
      ok: true,
      token: tok,
      message:
        'Projeto registrado. Código: ' +
        tok +
        '. Cadastre em "Alvos" o que o cliente pode editar (nome na tela → caminho real). Ao cliente, envie só o código e o e-mail.'
    };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

/**
 * Registra uma linha em Alvos: o cliente vê só Nome_Exibicao; Caminho_Git fica oculto no painel.
 */
function adminAdicionarArea(senha, tokenProjeto, nomeExibicao, caminhoGit, permiteCriarNovo) {
  var auth = adminValidarSenha_(senha);
  if (!auth.ok) return auth;
  nomeExibicao = String(nomeExibicao || '').trim();
  caminhoGit = normalizePath_(caminhoGit);
  if (!nomeExibicao) return { ok: false, error: 'Informe o nome amigável que o cliente verá.' };
  if (!caminhoGit) return { ok: false, error: 'Informe o caminho interno do arquivo (visível só na planilha Alvos).' };
  tokenProjeto = String(tokenProjeto || '').trim();
  if (!/^\d{6}$/.test(tokenProjeto)) return { ok: false, error: 'Informe o código (token) de 6 dígitos do projeto.' };
  var pc = permiteCriarNovo === true || permiteCriarNovo === 'sim' ? 'sim' : 'não';
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    criarOuRepararAba_(ss, SHEET_ALVOS, SCHEMA_ALVOS);
    var sh = ss.getSheetByName(SHEET_ALVOS);
    sh.appendRow([tokenProjeto, nomeExibicao, caminhoGit, 'sim', pc]);
    formatarCabecalhos_(sh);
    return { ok: true, message: 'Área "' + nomeExibicao + '" vinculada ao token ' + tokenProjeto + '.' };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

function listarTriggersAutoEvolucao_() {
  var out = [];
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    var fn = triggers[i].getHandlerFunction();
    if (fn === TRIGGER_FUNC_VERIFICACAO || fn === TRIGGER_FUNC_ROTINA) {
      out.push(fn);
    }
  }
  return out;
}

function removerTriggersPorFuncao_(nomesFuncs) {
  var removed = 0;
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = triggers.length - 1; i >= 0; i--) {
    var fn = triggers[i].getHandlerFunction();
    for (var j = 0; j < nomesFuncs.length; j++) {
      if (fn === nomesFuncs[j]) {
        ScriptApp.deleteTrigger(triggers[i]);
        removed++;
        break;
      }
    }
  }
  return removed;
}

/**
 * Cria aba se não existir; garante cabeçalhos na linha 1 (mescla colunas à direita se faltar).
 * @returns {string} linha de relatório
 */
function criarOuRepararAba_(ss, nomeAba, headers) {
  var sh = ss.getSheetByName(nomeAba);
  if (!sh) {
    sh = ss.insertSheet(nomeAba);
  }
  var lastCol = Math.max(sh.getLastColumn(), headers.length);
  if (sh.getLastRow() < 1) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    return 'Aba "' + nomeAba + '" criada com cabeçalhos.';
  }
  var row1 = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var map = {};
  for (var c = 0; c < row1.length; c++) {
    var key = String(row1[c] || '')
      .toLowerCase()
      .trim()
      .replace(/\s+/g, '_');
    if (key) map[key] = c;
  }
  var nextCol = row1.length;
  var adicionados = [];
  for (var h = 0; h < headers.length; h++) {
    var need = headers[h];
    var nk = String(need)
      .toLowerCase()
      .replace(/\s+/g, '_');
    if (map[nk] === undefined) {
      sh.getRange(1, nextCol + 1).setValue(need);
      adicionados.push(need);
      map[nk] = nextCol;
      nextCol++;
    }
  }
  if (adicionados.length) {
    return 'Aba "' + nomeAba + '": colunas adicionadas: ' + adicionados.join(', ');
  }
  return 'Aba "' + nomeAba + '": cabeçalhos já compatíveis.';
}

function formatarCabecalhos_(sh) {
  if (!sh || sh.getLastRow() < 1) return;
  var n = sh.getLastColumn();
  var rng = sh.getRange(1, 1, 1, n);
  rng.setFontWeight('bold');
  rng.setBackground('#1e3a5f');
  rng.setFontColor('#ffffff');
  sh.setFrozenRows(1);
}

function escreverConfig_(ss, chave, valor) {
  var sh = ss.getSheetByName(SHEET_CONFIG);
  if (!sh) {
    criarOuRepararAba_(ss, SHEET_CONFIG, SCHEMA_CONFIG);
    sh = ss.getSheetByName(SHEET_CONFIG);
  }
  if (!sh) return;
  var data = sh.getDataRange().getValues();
  var now = new Date();
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0] || '').trim() === chave) {
      sh.getRange(r + 1, 2).setValue(valor);
      sh.getRange(r + 1, 3).setValue(now);
      return;
    }
  }
  sh.appendRow([chave, valor, now]);
}

function lerConfig_(ss, chave) {
  var sh = ss.getSheetByName(SHEET_CONFIG);
  if (!sh) return '';
  var data = sh.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0] || '').trim() === chave) {
      return String(data[r][1] != null ? data[r][1] : '');
    }
  }
  return '';
}

/**
 * Gatilho agendado: verifica estrutura e registra última execução (aba Config).
 * Não expor ao cliente.
 */
function rotinaAutomacaoDiaria_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    criarOuRepararAba_(ss, SHEET_CONTROLE, SCHEMA_CONTROLE);
    criarOuRepararAba_(ss, SHEET_ALVOS, SCHEMA_ALVOS);
    criarOuRepararAba_(ss, SHEET_LOGS, SCHEMA_LOGS);
    criarOuRepararAba_(ss, SHEET_CONFIG, SCHEMA_CONFIG);
    escreverConfig_(ss, 'ultima_rotina_diaria', new Date().toISOString());
    escreverConfig_(ss, 'ultima_rotina_ok', 'sim');
  } catch (e) {
    try {
      var ss2 = SpreadsheetApp.getActiveSpreadsheet();
      criarOuRepararAba_(ss2, SHEET_CONFIG, SCHEMA_CONFIG);
      escreverConfig_(ss2, 'ultima_rotina_ok', 'nao');
      escreverConfig_(ss2, 'ultima_rotina_erro', String(e.message || e).substring(0, 500));
    } catch (e2) {}
  }
}

function rotinaVerificacaoEstrutura_() {
  rotinaAutomacaoDiaria_();
}

/** Menu na planilha (ao abrir): atalho para administração. */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Auto-Evolução')
      .addItem('Abrir app publicado (Web)', 'menuAbrirApp_')
      .addSeparator()
      .addItem('Documentação: propriedades do script', 'menuDocProps_')
      .addToUi();
  } catch (e) {}
}

function menuAbrirApp_() {
  var html =
    '<p>Implante o script como <b>App da Web</b> e abra o URL da implantação.</p>' +
    '<p>O painel admin fica na mesma página do cliente (seção recolhível).</p>';
  SpreadsheetApp.getUi().alert('Auto-Evolução', html, SpreadsheetApp.getUi().ButtonSet.OK);
}

function menuDocProps_() {
  SpreadsheetApp.getUi().alert(
    'Configure em Extensões > Apps Script > Projeto > Propriedades: GITHUB_TOKEN, chaves de IA, ADMIN_SECRET.'
  );
}

function getScriptProps_() {
  var p = PropertiesService.getScriptProperties();
  return {
    githubToken: p.getProperty('GITHUB_TOKEN'),
    iaProvider: (p.getProperty('IA_PROVIDER') || 'openai').toLowerCase(),
    openaiKey: p.getProperty('OPENAI_API_KEY'),
    geminiKey: p.getProperty('GEMINI_API_KEY'),
    openaiModel: p.getProperty('OPENAI_MODEL') || 'gpt-4o-mini',
    geminiModel: p.getProperty('GEMINI_MODEL') || 'gemini-1.5-flash'
  };
}

/** Minutos mostrados ao cliente após enviar alteração (propriedade MINUTOS_PARA_VALER). */
function getMinutosPropagacao_() {
  var raw = PropertiesService.getScriptProperties().getProperty('MINUTOS_PARA_VALER');
  var m = parseInt(raw != null ? raw : '5', 10);
  if (isNaN(m) || m < 1) m = 5;
  if (m > 120) m = 120;
  return m;
}

function mensagemSucessoCliente_(minutos, caminhoInterno, permiteScript) {
  var base =
    'Alterações registradas com sucesso. Aguarde cerca de ' +
    minutos +
    ' minuto(s) antes de ver o efeito no seu app; depois desse tempo, atualize a página ou abra o app de novo.';
  if (/\.gs$/i.test(String(caminhoInterno || '')) && permiteScript) {
    base += ' Se o projeto usar serviços do Google, a atualização pode levar alguns minutos extra.';
  }
  return base;
}

function normalizeEmail_(e) {
  return String(e || '')
    .trim()
    .toLowerCase();
}

function emailValido_(e) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(e || '').trim());
}

function lerPermiteScriptDaLinha_(headers, row) {
  var i = headers.indexOf('permite_script');
  if (i < 0) return false;
  var v = String(row[i] || '')
    .toLowerCase()
    .trim();
  return v === 'sim' || v === 's' || v === 'yes' || v === 'true' || v === '1';
}

/**
 * Valida código do projeto (6 dígitos) + e-mail cadastrado em Controle.
 * @returns {{ ok: boolean, row?: Object, error?: string }}
 */
function validarProjetoCliente(codigoProjeto, emailInformado) {
  var token = String(codigoProjeto || '').trim();
  var email = normalizeEmail_(emailInformado);
  if (!/^\d{6}$/.test(token)) {
    return { ok: false, error: 'Código do projeto deve ter 6 dígitos (enviado na compra).' };
  }
  if (!email || !emailValido_(email)) {
    return { ok: false, error: 'Informe o e-mail usado na compra para confirmar o projeto.' };
  }
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONTROLE);
  if (!sh) {
    return { ok: false, error: 'Aba "' + SHEET_CONTROLE + '" não encontrada.' };
  }
  var data = sh.getDataRange().getValues();
  if (data.length < 2) {
    return { ok: false, error: 'Nenhum projeto cadastrado ainda.' };
  }
  var headers = data[0].map(function (h) {
    return String(h).toLowerCase().trim();
  });
  var idxToken = headers.indexOf('token');
  var idxStatus = headers.indexOf('status');
  var idxRepo = headers.indexOf('repositorio');
  if (idxToken < 0 || idxStatus < 0 || idxRepo < 0) {
    return { ok: false, error: 'Colunas obrigatórias na planilha: Token, Status, Repositorio.' };
  }
  var idxEmail = headers.indexOf('email');
  if (idxEmail < 0) idxEmail = headers.indexOf('e-mail');
  if (idxEmail < 0) {
    return {
      ok: false,
      error: 'A planilha precisa da coluna Email. No painel admin, use "Criar / reparar abas e colunas".'
    };
  }

  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    var t = String(row[idxToken] || '').trim();
    if (t !== token) continue;
    var st = String(row[idxStatus] || '')
      .toLowerCase()
      .trim();
    if (st !== 'ativo') {
      return { ok: false, error: 'Este projeto existe mas está inativo. Contate o suporte.' };
    }
    var repo = String(row[idxRepo] || '').trim();
    if (!repo) {
      return { ok: false, error: 'Repositório não configurado para este projeto.' };
    }
    if (idxEmail >= 0) {
      var cad = normalizeEmail_(row[idxEmail]);
      if (!cad) {
        return { ok: false, error: 'E-mail ainda não associado a este projeto. Peça ao fornecedor para completar o cadastro.' };
      }
      if (cad !== email) {
        return { ok: false, error: 'E-mail não confere com o cadastro deste projeto. Verifique o endereço informado na compra.' };
      }
    }
    var idCliente = idxCliente_(headers, row);
    var permiteScript = lerPermiteScriptDaLinha_(headers, row);
    return {
      ok: true,
      row: {
        token: token,
        repositorio: repo,
        email: email,
        idCliente: idCliente,
        permiteScript: permiteScript
      }
    };
  }
  return { ok: false, error: 'Código não encontrado. Confira os 6 dígitos ou contate o suporte.' };
}

/**
 * Lista áreas editáveis (só nome amigável — sem caminhos nem repositório).
 * @returns {{ ok: boolean, areas?: Array<{id:string,nome:string,podeCriar:boolean}>, minutosPropagacao?: number, error?: string }}
 */
function listarAreasCliente(token, emailCliente) {
  // Modo master: acesso irrestrito para testes
  if (isMaster_(token, emailCliente)) {
    return { ok: true, masterMode: true, areas: [], minutosPropagacao: getMinutosPropagacao_() };
  }
  var v = validarProjetoCliente(token, emailCliente);
  if (!v.ok) return v;
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ALVOS);
  if (!sh || sh.getLastRow() < 2) {
    return { ok: false, error: 'Nenhuma área foi configurada para o seu projeto ainda. Contate o suporte.' };
  }
  var data = sh.getDataRange().getValues();
  var headers = data[0].map(function (h) {
    return String(h).toLowerCase().trim().replace(/\s+/g, '_');
  });
  var iTok = headers.indexOf('token');
  var iNome = headers.indexOf('nome_exibicao');
  var iAtivo = headers.indexOf('ativo');
  var iCriar = headers.indexOf('permite_criar_novo');
  if (iTok < 0 || iNome < 0) {
    return { ok: false, error: 'Configuração incompleta. Contate o suporte.' };
  }
  var areas = [];
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][iTok] || '').trim() !== v.row.token) continue;
    if (iAtivo >= 0) {
      var at = String(data[r][iAtivo] || '')
        .toLowerCase()
        .trim();
      if (at === 'não' || at === 'nao' || at === 'n' || at === '0' || at === 'inativo') continue;
    }
    var podeCriar = false;
    if (iCriar >= 0) {
      var pc = String(data[r][iCriar] || '')
        .toLowerCase()
        .trim();
      podeCriar = pc === 'sim' || pc === 's' || pc === 'yes' || pc === '1';
    }
    areas.push({
      id: String(r + 1),
      nome: String(data[r][iNome] || '').trim() || 'Área ' + (r + 1),
      podeCriar: podeCriar
    });
  }
  if (!areas.length) {
    return { ok: false, error: 'Não há áreas ativas para o seu código. Contate o suporte.' };
  }
  return { ok: true, areas: areas, minutosPropagacao: getMinutosPropagacao_() };
}

/**
 * Resolve linha da aba Alvos (id = número da linha na planilha) e devolve caminho interno.
 */
function resolverAlvoPorLinha_(token, idLinhaAlvo) {
  var linha = parseInt(String(idLinhaAlvo || '').trim(), 10);
  if (isNaN(linha) || linha < 2) throw new Error('Selecione uma área válida.');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ALVOS);
  if (!sh) throw new Error('Áreas do projeto não configuradas.');
  if (linha > sh.getLastRow()) throw new Error('Área inválida.');
  var data = sh.getDataRange().getValues();
  var headers = data[0].map(function (h) {
    return String(h).toLowerCase().trim().replace(/\s+/g, '_');
  });
  var iTok = headers.indexOf('token');
  var iPath = headers.indexOf('caminho_git');
  var iAtivo = headers.indexOf('ativo');
  var iCriar = headers.indexOf('permite_criar_novo');
  if (iTok < 0 || iPath < 0) throw new Error('Configuração de áreas incompleta.');
  var row = data[linha - 1];
  if (String(row[iTok] || '').trim() !== token) throw new Error('Esta área não pertence ao seu projeto.');
  if (iAtivo >= 0) {
    var at = String(row[iAtivo] || '')
      .toLowerCase()
      .trim();
    if (at === 'não' || at === 'nao' || at === 'n' || at === '0' || at === 'inativo') {
      throw new Error('Esta área está desativada.');
    }
  }
  var path = normalizePath_(row[iPath]);
  if (!path) throw new Error('Área sem destino configurado.');
  var podeCriar = false;
  if (iCriar >= 0) {
    var pc = String(row[iCriar] || '')
      .toLowerCase()
      .trim();
    podeCriar = pc === 'sim' || pc === 's' || pc === 'yes' || pc === '1';
  }
  return { path: path, permiteCriarNovo: podeCriar };
}

function idxCliente_(headers, row) {
  var i = headers.indexOf('id_cliente');
  if (i >= 0) return String(row[i] || '').trim();
  i = headers.indexOf('id cliente');
  if (i >= 0) return String(row[i] || '').trim();
  return '';
}

function parseRepo_(repoFull) {
  var parts = String(repoFull || '').split('/').map(function (s) {
    return s.trim();
  }).filter(Boolean);
  if (parts.length !== 2) {
    throw new Error('Repositorio deve ser "usuario/nome-do-repo".');
  }
  return { owner: parts[0], repo: parts[1] };
}

function githubHeaders_() {
  var t = getScriptProps_().githubToken;
  if (!t) throw new Error('Configure GITHUB_TOKEN nas propriedades do script.');
  return {
    Authorization: 'token ' + t,
    Accept: 'application/vnd.github+json',
    'X-GitHub-Api-Version': '2022-11-28',
    'User-Agent': 'AutoEvolucao-GAS'
  };
}

/**
 * Obtém metadados e conteúdo decodificado do arquivo (branch default).
 */
function obterConteudoArquivo(repositorio, caminhoArquivo) {
  var pr = parseRepo_(repositorio);
  var path = normalizePath_(caminhoArquivo);
  var url =
    'https://api.github.com/repos/' +
    encodeURIComponent(pr.owner) +
    '/' +
    encodeURIComponent(pr.repo) +
    '/contents/' +
    encodeURI(path);
  var res = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: githubHeaders_(),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  var body = res.getContentText();
  if (code !== 200) {
    throw new Error('GitHub GET ' + code + ': ' + body);
  }
  var json = JSON.parse(body);
  if (json.type !== 'file' || !json.content) {
    throw new Error('Caminho não é um arquivo ou está vazio.');
  }
  var decoded = Utilities.newBlob(Utilities.base64Decode(json.content, Utilities.Charset.UTF_8)).getDataAsString();
  return {
    path: json.path,
    sha: json.sha,
    content: decoded,
    encoding: json.encoding
  };
}

/** GET conteúdo; devolve null se o arquivo não existir (404). */
function obterConteudoArquivoOpcional(repositorio, caminhoArquivo) {
  var pr = parseRepo_(repositorio);
  var path = normalizePath_(caminhoArquivo);
  var url =
    'https://api.github.com/repos/' +
    encodeURIComponent(pr.owner) +
    '/' +
    encodeURIComponent(pr.repo) +
    '/contents/' +
    encodeURI(path);
  var res = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: githubHeaders_(),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  if (code === 404) return null;
  var body = res.getContentText();
  if (code !== 200) {
    throw new Error('GitHub GET ' + code + ': ' + body);
  }
  var json = JSON.parse(body);
  if (json.type !== 'file' || !json.content) {
    throw new Error('Caminho não é um arquivo ou está vazio.');
  }
  var decoded = Utilities.newBlob(Utilities.base64Decode(json.content, Utilities.Charset.UTF_8)).getDataAsString();
  return {
    path: json.path,
    sha: json.sha,
    content: decoded,
    encoding: json.encoding
  };
}

function normalizePath_(p) {
  p = String(p || '').replace(/\\/g, '/').trim();
  if (p.indexOf('/') === 0) p = p.substring(1);
  return p;
}

/**
 * Envia código + instrução à IA e devolve texto sugerido (arquivo completo editado).
 * @param {string} [caminhoArquivo] — usado para reforçar o tipo de arquivo (.gs, .html, etc.)
 */
function gerarMudancaIA(promptUsuario, codigoAtual, caminhoArquivo) {
  var props = getScriptProps_();
  var extra = dicaSistemaPorExtensao_(caminhoArquivo, false);
  var system =
    'Você é um assistente de código. Responda APENAS com o código completo do arquivo resultante, sem markdown, sem explicações, sem cercas ```. ' +
    extra;
  var user = 'Instrução do cliente:\n' + promptUsuario + '\n\nCódigo atual:\n' + codigoAtual;

  if (props.iaProvider === 'gemini') {
    return callGemini_(props, system + '\n\n' + user);
  }
  return callOpenAI_(props, system, user);
}

function dicaSistemaPorExtensao_(caminhoArquivo, arquivoNovo) {
  var p = String(caminhoArquivo || '').toLowerCase();
  var ext = p.indexOf('.') >= 0 ? p.split('.').pop() : '';
  if (ext === 'gs') {
    return (
      'Este arquivo é Google Apps Script: JavaScript compatível com Rhino/V8 do GAS, sem require/import Node, ' +
      'sem fs; use UrlFetchApp, SpreadsheetApp, etc. quando fizer sentido. Preserve funções existentes salvo se o pedido exigir remoção.'
    );
  }
  if (ext === 'html' || ext === 'htm') {
    return 'Gere HTML válido; se for partial, mantenha coerente com o pedido.';
  }
  if (ext === 'css') return 'Gere CSS válido e completo para o trecho pedido.';
  if (ext === 'json') return 'Gere JSON válido.';
  if (arquivoNovo) return 'Produza um arquivo completo e utilizável.';
  return '';
}

/** IA para criar conteúdo de um arquivo que ainda não existe no repo. */
function gerarNovoArquivoIA(promptUsuario, caminhoArquivo) {
  var props = getScriptProps_();
  var extra = dicaSistemaPorExtensao_(caminhoArquivo, true);
  var system =
    'Você é um assistente de código. O arquivo ainda não existe: crie o conteúdo completo do zero conforme o pedido. ' +
    'Responda APENAS com o conteúdo do arquivo, sem markdown, sem ```. ' +
    extra;
  var user = 'Pedido do cliente:\n' + promptUsuario + '\n\nCaminho sugerido no repositório: ' + caminhoArquivo;

  if (props.iaProvider === 'gemini') {
    return callGemini_(props, system + '\n\n' + user);
  }
  return callOpenAI_(props, system, user);
}

function callOpenAI_(props, system, user) {
  if (!props.openaiKey) throw new Error('Configure OPENAI_API_KEY.');
  var payload = {
    model: props.openaiModel,
    messages: [
      { role: 'system', content: system },
      { role: 'user', content: user }
    ],
    temperature: 0.2
  };
  var res = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + props.openaiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  var text = res.getContentText();
  if (code !== 200) throw new Error('OpenAI ' + code + ': ' + text);
  var j = JSON.parse(text);
  var out = j.choices && j.choices[0] && j.choices[0].message && j.choices[0].message.content;
  if (!out) throw new Error('Resposta OpenAI inesperada.');
  return stripCodeFences_(String(out));
}

function callGemini_(props, fullPrompt) {
  if (!props.geminiKey) throw new Error('Configure GEMINI_API_KEY.');
  var model = encodeURIComponent(props.geminiModel);
  var url =
    'https://generativelanguage.googleapis.com/v1beta/models/' +
    model +
    ':generateContent?key=' +
    encodeURIComponent(props.geminiKey);
  var payload = {
    contents: [{ parts: [{ text: fullPrompt }] }],
    generationConfig: { temperature: 0.2 }
  };
  var res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  var text = res.getContentText();
  if (code !== 200) throw new Error('Gemini ' + code + ': ' + text);
  var j = JSON.parse(text);
  var parts = j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts;
  if (!parts || !parts[0] || !parts[0].text) throw new Error('Resposta Gemini inesperada.');
  return stripCodeFences_(String(parts[0].text));
}

function stripCodeFences_(s) {
  s = s.trim();
  if (s.indexOf('```') === 0) {
    s = s.replace(/^```[a-zA-Z0-9]*\n?/, '').replace(/\n?```$/, '');
  }
  return s.trim();
}

/**
 * Cria ou atualiza arquivo no GitHub (PUT; sem sha se for criação).
 */
function githubPutCreateOrUpdate(repositorio, caminhoArquivo, novoConteudo, messageCommit) {
  var pr = parseRepo_(repositorio);
  var path = normalizePath_(caminhoArquivo);
  var current = obterConteudoArquivoOpcional(repositorio, path);
  var b64 = Utilities.base64Encode(Utilities.newBlob(novoConteudo, 'text/plain', 'UTF-8').getBytes());
  var url =
    'https://api.github.com/repos/' +
    encodeURIComponent(pr.owner) +
    '/' +
    encodeURIComponent(pr.repo) +
    '/contents/' +
    encodeURI(path);
  var payload = {
    message: messageCommit || 'Auto-Evolução: alteração via painel',
    content: b64
  };
  if (current && current.sha) payload.sha = current.sha;
  var res = UrlFetchApp.fetch(url, {
    method: 'put',
    contentType: 'application/json',
    headers: githubHeaders_(),
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  var body = res.getContentText();
  if (code !== 200 && code !== 201) {
    throw new Error('GitHub PUT ' + code + ': ' + body);
  }
  return JSON.parse(body);
}

/** Atualiza arquivo existente (compatibilidade). */
function aplicarMudancaGitHub(repositorio, caminhoArquivo, novoConteudo, messageCommit) {
  return githubPutCreateOrUpdate(repositorio, caminhoArquivo, novoConteudo, messageCommit);
}

/**
 * Conteúdo bruto de um blob Git pelo SHA (para rollback).
 */
function obterBlobGitHub_(repositorio, blobSha) {
  var pr = parseRepo_(repositorio);
  var url =
    'https://api.github.com/repos/' +
    encodeURIComponent(pr.owner) +
    '/' +
    encodeURIComponent(pr.repo) +
    '/git/blobs/' +
    encodeURIComponent(blobSha);
  var res = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: githubHeaders_(),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('GitHub blob GET: ' + res.getContentText());
  }
  var j = JSON.parse(res.getContentText());
  if (j.encoding === 'base64' && j.content) {
    return Utilities.newBlob(Utilities.base64Decode(j.content, Utilities.Charset.UTF_8)).getDataAsString();
  }
  return j.content || '';
}

/**
 * Restaura arquivo usando SHA do blob salvo em Logs (coluna SHA_Anterior / Commit_ID_Anterior).
 */
function fazerRollback(token, emailCliente, idLinhaAlvo) {
  var v = validarProjetoCliente(token, emailCliente);
  if (!v.ok) return { ok: false, error: v.error };
  var repo = v.row.repositorio;
  var path;
  try {
    path = resolverAlvoPorLinha_(v.row.token, idLinhaAlvo).path;
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
  try {
    var blobSha = encontrarUltimoShaAnterior_(token, path);
    if (!blobSha) {
      return { ok: false, error: 'Nenhum registro de backup encontrado para este token e arquivo.' };
    }
    var conteudoAntigo = obterBlobGitHub_(repo, blobSha);
    githubPutCreateOrUpdate(repo, path, conteudoAntigo, 'Rollback: restaurar versão anterior');
    appendLog_(new Date(), token, path, blobSha, 'rollback_ok', '');
    return {
      ok: true,
      mensagem:
        'Última alteração desfeita nesta área. Aguarde cerca de ' +
        getMinutosPropagacao_() +
        ' minuto(s) e atualize o app para ver o resultado.'
    };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

function encontrarUltimoShaAnterior_(token, path) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOGS);
  if (!sh) return null;
  var data = sh.getDataRange().getValues();
  if (data.length < 2) return null;
  var headers = data[0].map(function (h) {
    return String(h).toLowerCase().trim();
  });
  var iTok = headers.indexOf('token');
  var iFile = headers.indexOf('arquivo');
  var iSha = headers.indexOf('sha_anterior');
  if (iSha < 0) iSha = headers.indexOf('commit_id_anterior');
  var iStatus = headers.indexOf('status');
  if (iTok < 0 || iFile < 0 || iSha < 0) return null;
  // Percorre de baixo para cima; usa apenas entradas de pré-alteração para evitar
  // que rollbacks consecutivos restaurem a mesma versão incorretamente.
  for (var r = data.length - 1; r >= 1; r--) {
    if (String(data[r][iTok] || '').trim() !== token || normalizePath_(data[r][iFile]) !== path) {
      continue;
    }
    if (iStatus >= 0) {
      var st = String(data[r][iStatus] || '').trim().toLowerCase();
      if (st && st !== 'pre_alteracao' && st !== 'pre_criacao') continue;
    }
    var sha = String(data[r][iSha] || '').trim();
    if (sha) return sha;
  }
  // iStatus < 0 means the column doesn't exist (old data); fall back to any SHA found
  if (iStatus < 0) {
    for (var r2 = data.length - 1; r2 >= 1; r2--) {
      if (String(data[r2][iTok] || '').trim() !== token || normalizePath_(data[r2][iFile]) !== path) continue;
      var sha2 = String(data[r2][iSha] || '').trim();
      if (sha2) return sha2;
    }
  }
  return null;
}

function appendLog_(timestamp, token, arquivo, shaAnterior, status, detalhes) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_LOGS);
  if (!sh) {
    criarOuRepararAba_(ss, SHEET_LOGS, SCHEMA_LOGS);
    sh = ss.getSheetByName(SHEET_LOGS);
  }
  sh.appendRow([
    timestamp,
    token,
    arquivo,
    shaAnterior,
    status,
    detalhes != null && detalhes !== undefined ? String(detalhes) : ''
  ]);
}

/**
 * Cliente envia idLinhaAlvo (linha da aba Alvos): o caminho real nunca aparece na interface.
 * @param {string} criarNovo — só permitido se a linha em Alvos tiver Permite_Criar_Novo = sim
 */
function aplicarMudancaCompleta(token, emailCliente, idLinhaAlvo, descricaoMudanca, criarNovo) {
  var v = validarProjetoCliente(token, emailCliente);
  if (!v.ok) return { ok: false, error: v.error };
  descricaoMudanca = String(descricaoMudanca || '').trim();
  if (!descricaoMudanca) return { ok: false, error: 'Descreva a alteração desejada.' };
  if (descricaoMudanca.length > MAX_DESC_LENGTH) {
    return { ok: false, error: 'Descrição muito longa. Use até ' + MAX_DESC_LENGTH + ' caracteres.' };
  }
  var repo = v.row.repositorio;
  var permiteScript = v.row.permiteScript === true;
  var alvo;
  try {
    alvo = resolverAlvoPorLinha_(v.row.token, idLinhaAlvo);
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
  var path = alvo.path;
  var criar = criarNovo === true || criarNovo === 'true' || criarNovo === 1;
  if (criar && !alvo.permiteCriarNovo) {
    return {
      ok: false,
      error: 'Não é permitido criar arquivo novo nesta área. Escolha outra área ou contate o suporte.'
    };
  }
  try {
    verificarPermissaoCaminho_(path, permiteScript);
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
  try {
    if (criar) {
      var cr = aplicarCriacaoArquivo_(token, repo, path, String(descricaoMudanca || ''), permiteScript);
      if (!cr.ok) return cr;
      return {
        ok: true,
        mensagem: mensagemSucessoCliente_(getMinutosPropagacao_(), path, permiteScript)
      };
    }
    var atual = obterConteudoArquivo(repo, path);
    appendLog_(new Date(), token, path, atual.sha, 'pre_alteracao', '');
    var novo = gerarMudancaIA(String(descricaoMudanca || ''), atual.content, path);
    githubPutCreateOrUpdate(repo, path, novo, 'Cliente: ' + String(descricaoMudanca).substring(0, 72));
    appendLog_(new Date(), token, path, atual.sha, 'aplicado', '');
    return {
      ok: true,
      mensagem: mensagemSucessoCliente_(getMinutosPropagacao_(), path, permiteScript)
    };
  } catch (e) {
    appendLog_(new Date(), token, path, '', 'erro', String(e.message || e));
    return { ok: false, error: String(e.message || e) };
  }
}

function verificarPermissaoCaminho_(path, permiteScript) {
  var p = normalizePath_(path);
  if (!p || p.indexOf('..') >= 0) throw new Error('Caminho de arquivo inválido.');
  if (/\.gs$/i.test(p) && !permiteScript) {
    throw new Error(
      'Esta parte do app só pode ser alterada pelo fornecedor. Peça suporte para mudanças no motor do aplicativo.'
    );
  }
}

function aplicarCriacaoArquivo_(token, repo, path, descricao, permiteScript) {
  verificarPermissaoCaminho_(path, permiteScript);
  var existente = obterConteudoArquivoOpcional(repo, path);
  if (existente) {
    return {
      ok: false,
      error: 'Já existe conteúdo nesta área. Desmarque a opção de arquivo novo para apenas editar.'
    };
  }
  appendLog_(new Date(), token, path, '', 'pre_criacao', '');
  var conteudo = gerarNovoArquivoIA(String(descricao || ''), path);
  githubPutCreateOrUpdate(repo, path, conteudo, 'Cliente: novo conteúdo');
  appendLog_(new Date(), token, path, '', 'criado', '');
  return { ok: true };
}

/**
 * Aplica mudança via IA em qualquer repositório/arquivo — exclusivo do modo Master Token.
 * O repositório e o caminho do arquivo são informados diretamente pelo operador no painel.
 */
function aplicarMudancaMestre(token, emailCliente, repositorio, caminhoArquivo, descricaoMudanca) {
  if (!isMaster_(token, emailCliente)) {
    return { ok: false, error: 'Acesso negado.' };
  }
  repositorio = String(repositorio || '').trim();
  caminhoArquivo = normalizePath_(caminhoArquivo);
  descricaoMudanca = String(descricaoMudanca || '').trim();
  if (!repositorio) return { ok: false, error: 'Informe o repositório (usuario/repo).' };
  try { parseRepo_(repositorio); } catch (e) { return { ok: false, error: String(e.message || e) }; }
  if (!caminhoArquivo) return { ok: false, error: 'Informe o caminho do arquivo no repositório.' };
  if (!descricaoMudanca) return { ok: false, error: 'Descreva a alteração desejada.' };
  if (descricaoMudanca.length > MAX_DESC_LENGTH) {
    return { ok: false, error: 'Descrição muito longa. Use até ' + MAX_DESC_LENGTH + ' caracteres.' };
  }
  try {
    var atual = obterConteudoArquivo(repositorio, caminhoArquivo);
    appendLog_(new Date(), 'MASTER', caminhoArquivo, atual.sha, 'pre_alteracao', repositorio);
    var novo = gerarMudancaIA(descricaoMudanca, atual.content, caminhoArquivo);
    githubPutCreateOrUpdate(repositorio, caminhoArquivo, novo, '[Teste] ' + descricaoMudanca.substring(0, 57).replace(/\s+\S*$/, '') + '…');
    appendLog_(new Date(), 'MASTER', caminhoArquivo, atual.sha, 'aplicado', repositorio);
    return {
      ok: true,
      mensagem: 'Alteração aplicada com sucesso. Aguarde cerca de ' + getMinutosPropagacao_() + ' minuto(s) e atualize o app para ver o resultado.'
    };
  } catch (e) {
    appendLog_(new Date(), 'MASTER', caminhoArquivo, '', 'erro', String(e.message || e));
    return { ok: false, error: String(e.message || e) };
  }
}

/**
 * Desfaz a última alteração aplicada em modo Master Token para um repositório/arquivo específico.
 */
function fazerRollbackMestre(token, emailCliente, repositorio, caminhoArquivo) {
  if (!isMaster_(token, emailCliente)) {
    return { ok: false, error: 'Acesso negado.' };
  }
  repositorio = String(repositorio || '').trim();
  caminhoArquivo = normalizePath_(caminhoArquivo);
  if (!repositorio) return { ok: false, error: 'Informe o repositório.' };
  if (!caminhoArquivo) return { ok: false, error: 'Informe o caminho do arquivo.' };
  try {
    var blobSha = encontrarUltimoShaAnterior_('MASTER', caminhoArquivo);
    if (!blobSha) {
      return { ok: false, error: 'Nenhum backup encontrado para este arquivo no modo master.' };
    }
    var conteudoAntigo = obterBlobGitHub_(repositorio, blobSha);
    githubPutCreateOrUpdate(repositorio, caminhoArquivo, conteudoAntigo, 'Rollback: restaurar versão anterior (teste)');
    appendLog_(new Date(), 'MASTER', caminhoArquivo, blobSha, 'rollback_ok', repositorio);
    return {
      ok: true,
      mensagem: 'Última alteração desfeita com sucesso. Aguarde cerca de ' + getMinutosPropagacao_() + ' minuto(s) e atualize o app.'
    };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}
