/*****************************************************************
 * Code.gs — Calendário Escolar Digital (versão consolidada)
 * Arquivos HTML esperados no projeto: "index" e "admin"
 *****************************************************************/
// ---- Dois calendários independentes: Zona Urbana (abas originais) e Zona Rural (as mesmas abas com " Rural" no nome) ----
// Cada chamada ao servidor informa a zona (ver ler() e executar()); nada de um calendário toca o outro.
var ZONA_ = 'urbana';
var ROTULO_ZONA = { urbana: 'Zona Urbana', rural: 'Zona Rural' };
function nomeAba_(base) { return ZONA_ === 'rural' ? base + ' Rural' : base; }
function sufixoZona_() { return ZONA_ === 'rural' ? '_RURAL' : ''; }
var PROP_CFG = 'CONFIG_TIPOS_V2';
var CACHE_CFG = 'cfg_tipos_v4';   // v4: marcação sem cor (só ícone) passa a se sobrepor; guarda a última cor escolhida
var HORAS_DIA = 4;

// Tipos (sempre comparados normalizados: minúsculo, sem acento, "_" no lugar de espaço)
var LETIVOS = ['dia_letivo', 'recuperacao_paralela', 'avaliacao_bimestral', 'termino_do_ano_letivo',
  'inicio_do_ano_letivo', 'inicio_bimestral', 'termino_bimestral'];
var NAO_LETIVOS = ['feriado', 'recesso', 'ferias', 'facultado', 'termino_do_ano_escolar',
  'inicio_do_ano_escolar', 'conselho_de_classe'];
// Tipos que "se sobrepõem" a outros na mesma data (não apagam o que já existe)
var DUP = ['evento', 'comemorativa', 'facultado', 'sabado', 'inicio_bimestral', 'termino_bimestral',
  'pro_saeb', 'jogos_interescolares'];

var DEFAULT_CFG = {
  'dia_Letivo': { cor: '#b6d7a8', emoji: '📘' },
  'feriado': { cor: '#ff8a8a', emoji: '🎉' },
  'recesso': { cor: '#ffd27f', emoji: '🏖️' },
  'Início_do_Ano_Escolar': { cor: '#00ff00', emoji: '🏫' },
  'jornada_pedagógica': { cor: '#0070c0', emoji: '🕒' },
  'planejamento_Anual': { cor: '#b4a7d6', emoji: '💡' },
  'Início_do_Ano_Letivo': { cor: '#eeff00', emoji: '🎒' },
  'avaliação_Bimestral': { cor: '#008000', emoji: '🖍️' },
  'recuperação_Paralela': { cor: '#87e0ff', emoji: '🔁' },
  'ferias': { cor: '#0affef', emoji: '🏝️' },
  'facultado': { cor: '#cccccc', emoji: '📄' },
  'Término_do_Ano_Letivo': { cor: '#00cc66', emoji: '🎓' },
  'conselho_de_classe': { cor: '#ff00ff', emoji: '🧑‍🏫' },
  'Término_do_Ano_Escolar': { cor: '#9900ff', emoji: '😉' },
  'Início_Bimestral': { cor: '', emoji: '🟢' },
  'Término_Bimestral': { cor: '', emoji: '🔴' },
  'pro_Saeb': { cor: '', emoji: '📝' },
  'jogos_Interescolares': { cor: '', emoji: '⚽' },
  'evento': { cor: '', emoji: '⭐' }
};

// Seções das listas do painel (feriados, eventos, comemorativas, sábados)
var SECOES = {
  feriado: { aba: 'cal', tipos: ['feriado', 'facultado'], padrao: 'feriado', fmt: 'dd/MM/yyyy', descPadrao: 'Feriado', icone: '' },
  evento: { aba: 'evt', tipos: ['evento'], padrao: 'evento', fmt: 'dd/MM', descPadrao: 'Evento', icone: '' },
  comemorativa: { aba: 'evt', tipos: ['comemorativa'], padrao: 'comemorativa', fmt: 'dd/MM', descPadrao: 'Data comemorativa', icone: '🔖' },
  sabado: { aba: 'cal', tipos: ['sabado'], padrao: 'sabado', fmt: 'dd/MM', descPadrao: 'Sábado letivo', icone: '' }
};

/* ============================ ACESSO: VISITANTE (só leitura) x MASTER ============================ */
// Visitantes só chamam funções de leitura. Qualquer função que altera dados começa com exigirMaster_(),
// que só passa quando a chamada vem de executar() com um token de Master válido.
var GLOBAL_ = this;
var MASTER_OK_ = false;
var ESCRITA = ['saveBatch', 'restaurarDatas', 'marcarFeriadosNacionais', 'inserirItem', 'editarItem', 'excluirItem',
  'calcularESalvarBimestre', 'editarBimestre', 'excluirBimestre', 'salvarDiasSemana', 'salvarAnoLetivo',
  'salvarMunicipio', 'salvarLogo', 'importarLogo', 'salvarPrefs', 'publicarPdf',
  'salvarConfigCoresIcons', 'resetarConfigCoresIcons', 'compartilharPorEmail', 'salvarUrlPublica', 'copiarDeOutraZona', 'pintarSabadosLetivos', 'definirManutencao'];
function exigirMaster_() {
  if (!MASTER_OK_) throw new Error('Ação permitida apenas ao usuário Master.');
}
// Funções do menu da planilha: só rodam de dentro da planilha (no link público, getUi() dá erro)
function exigirMenuPlanilha_() {
  try { SpreadsheetApp.getUi(); }
  catch (e) { throw new Error('Disponível apenas pelo menu da planilha.'); }
}
function hashSenha_(txt) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, txt, Utilities.Charset.UTF_8));
}
// ---- Masters (vários usuários, cada um com a sua senha) ----
var MASTER_OCIOSO_S = 1800;     // sai sozinho após 30 min sem usar
var USUARIO_ = '';
function mastersLer_() {
  var p = PropertiesService.getScriptProperties(), m = {};
  try { m = JSON.parse(p.getProperty('MASTERS') || '{}'); } catch (e) {}
  var h = p.getProperty('MASTER_HASH'), salt = p.getProperty('MASTER_SALT');   // senha única das versões anteriores
  if (h && !m['Master']) m['Master'] = { salt: salt, hash: h };
  return m;
}
function mastersGravar_(m) {
  PropertiesService.getScriptProperties().setProperty('MASTERS', JSON.stringify(m));
  atualizarAbaMasters_(m);
}
// Aba "Usuários Master": mostra quem está cadastrado (nunca mostra senhas; elas ficam criptografadas)
function atualizarAbaMasters_(m) {
  try {
    m = m || mastersLer_();
    var sh = getAba('Usuários Master', ['Usuário', 'Cadastrado em', 'Último acesso']), nomes = Object.keys(m), ult = sh.getLastRow();
    if (ult > 1) sh.getRange(2, 1, ult - 1, 3).clearContent();
    if (nomes.length) {
      sh.getRange(2, 1, nomes.length, 3).setValues(nomes.map(function (n) {
        return [n, m[n].criado ? new Date(m[n].criado) : '', m[n].ultimo ? new Date(m[n].ultimo) : ''];
      }));
      sh.getRange(2, 2, nomes.length, 2).setNumberFormat('dd/MM/yyyy HH:mm');
    }
    sh.getRange(1, 5).setValue('As senhas não aparecem aqui (ficam criptografadas). Para trocar: menu Calendário Escolar > Definir senha do Master.');
  } catch (e) { /* a lista é só informativa */ }
}
// Menu da planilha: só quem edita a planilha define/troca senhas
function definirSenhaMaster() {
  var ui = SpreadsheetApp.getUi();
  var rn = ui.prompt('Usuário Master', 'Nome do usuário (ex.: Maria). Se já existir, a senha dele será trocada:', ui.ButtonSet.OK_CANCEL);
  if (rn.getSelectedButton() !== ui.Button.OK) return;
  var nome = rn.getResponseText().trim() || 'Master';
  var r = ui.prompt('Senha de ' + nome, 'Digite a nova senha (mínimo 6 caracteres):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var senha = r.getResponseText();
  if (senha.length < 6) { ui.alert('A senha precisa ter pelo menos 6 caracteres.'); return; }
  var m = mastersLer_(), salt = Utilities.getUuid();
  m[nome] = { salt: salt, hash: hashSenha_(salt + senha), criado: (m[nome] && m[nome].criado) || Date.now(), ultimo: m[nome] && m[nome].ultimo };
  mastersGravar_(m);
  ui.alert('Usuário Master "' + nome + '" definido com sucesso.');
}
function removerMaster() {
  exigirMenuPlanilha_();
  var ui = SpreadsheetApp.getUi(), m = mastersLer_();
  var r = ui.prompt('Remover Master', 'Usuários: ' + Object.keys(m).join(', ') + '\n\nNome do usuário a remover:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var nome = r.getResponseText().trim();
  if (!m[nome]) { ui.alert('Usuário não encontrado.'); return; }
  delete m[nome];
  mastersGravar_(m);
  if (nome === 'Master') PropertiesService.getScriptProperties().deleteProperty('MASTER_HASH');
  ui.alert('Usuário "' + nome + '" removido.');
}
function listarMasters() {
  exigirMenuPlanilha_();
  var m = mastersLer_(), n = Object.keys(m);
  atualizarAbaMasters_(m);
  try { var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Usuários Master'); if (sh) SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sh); } catch (e) {}
  SpreadsheetApp.getUi().alert(n.length ? 'Usuários Master cadastrados: ' + n.join(', ') + '.\n\nA lista também está na aba "Usuários Master" da planilha.' : 'Nenhum usuário Master definido ainda.');
}
// Se o login ficou bloqueado por tentativas erradas (15 min), libera na hora
function desbloquearLoginMaster() {
  exigirMenuPlanilha_();
  var c = CacheService.getScriptCache();
  Object.keys(mastersLer_()).concat(['master', '']).forEach(function (n) { c.remove('tent_' + n.toLowerCase().replace(/\s+/g, '_').slice(0, 40)); });
  c.remove('tent_master');
  SpreadsheetApp.getUi().alert('Login do Master desbloqueado. Usuários cadastrados: ' + (Object.keys(mastersLer_()).join(', ') || '(nenhum — use "Definir senha do Master")') + '.');
}
/** loginMaster(usuario, senha). Aceita também loginMaster(senha) das versões anteriores. */
function loginMaster(a, b) {
  var cache = CacheService.getScriptCache(), masters = mastersLer_(), nomes = Object.keys(masters);
  var usuario = (b === undefined) ? '' : String(a || '').trim();
  var senha = (b === undefined) ? a : b;
  if (!nomes.length) throw new Error('Nenhum usuário Master definido. No menu da planilha: Calendário Escolar > Definir senha do Master.');
  if (!usuario) usuario = nomes.length === 1 ? nomes[0] : 'Master';
  var chave = 'tent_' + usuario.toLowerCase().replace(/\s+/g, '_').slice(0, 40);
  var tent = Number(cache.get(chave) || 0);
  if (tent >= 5) throw new Error('Muitas tentativas incorretas. Aguarde 15 minutos.');
  var u = masters[usuario];
  if (!u || hashSenha_(u.salt + String(senha || '')) !== u.hash) {
    cache.put(chave, String(tent + 1), 900);
    throw new Error('Usuário ou senha incorretos.');
  }
  cache.remove(chave);
  u.ultimo = Date.now();
  mastersGravar_(masters);                                  // registra o último acesso na aba "Usuários Master"
  var token = Utilities.getUuid();
  cache.put('tok_' + token, usuario, 21600);               // sessão de até 6 horas...
  cache.put('act_' + token, '1', MASTER_OCIOSO_S);         // ...que expira após 30 min sem atividade
  return { token: token, usuario: usuario };
}
function sairMaster(token) {
  if (token) { var c = CacheService.getScriptCache(); c.remove('tok_' + token); c.remove('act_' + token); }
  return true;
}
// ---- Histórico de alterações (aba "Histórico") ----
var ROTULO_ACAO = { definirManutencao: 'Modo manutenção', saveBatch: 'Marcações no calendário', restaurarDatas: 'Desfazer marcação', marcarFeriadosNacionais: 'Importar feriados',
  inserirItem: 'Inserir item', editarItem: 'Editar item', excluirItem: 'Excluir item', calcularESalvarBimestre: 'Inserir bimestre',
  editarBimestre: 'Editar bimestre', excluirBimestre: 'Excluir bimestre', salvarDiasSemana: 'Resumo dias da semana', salvarAnoLetivo: 'Ano letivo',
  salvarMunicipio: 'Município', salvarLogo: 'Logo (link)', importarLogo: 'Logo (importar imagem)', salvarPrefs: 'Preferências de exibição',
  publicarPdf: 'Publicar PDF', salvarConfigCoresIcons: 'Cores e emojis', resetarConfigCoresIcons: 'Resetar cores e emojis',
  compartilharPorEmail: 'Compartilhar por e-mail', salvarUrlPublica: 'Endereço público', copiarDeOutraZona: 'Copiar de outro calendário', pintarSabadosLetivos: 'Pintar sábados letivos que faltavam' };
function resumoAcao_(nome, args) {
  try {
    if (nome === 'saveBatch') {
      var e = args[0] || [], t = {};
      e.forEach(function (x) { t[x.type || '(limpar)'] = 1; });
      return e.length + ' dia(s): ' + Object.keys(t).join(', ').slice(0, 100);
    }
    if (nome === 'restaurarDatas') return Object.keys(args[0] || {}).length + ' data(s)';
    if (nome === 'importarLogo' || nome === 'publicarPdf') return String(args[0] || '');   // nunca grava o conteúdo do arquivo
    return JSON.stringify(args || []).slice(0, 150);
  } catch (err) { return ''; }
}
function registrarHistorico_(nome, args) {
  try {
    var sh = getAba('Histórico', ['Data/hora', 'Usuário', 'Calendário', 'Ação', 'Detalhe']);
    sh.appendRow([new Date(), USUARIO_, ROTULO_ZONA[ZONA_], ROTULO_ACAO[nome] || nome, resumoAcao_(nome, args)]);
  } catch (e) { /* o histórico nunca pode impedir o salvamento */ }
}
function definirZona_(z) { ZONA_ = z === 'rural' ? 'rural' : 'urbana'; }
// Funções de LEITURA que dependem da zona (o visitante usa este caminho)
var LEITURA = ['getPublicacao', 'getManutencao', 'getDadosIniciais', 'getContagens', 'calcularDiasSemanaPorMes', 'exportCalendarCsv', 'getPdfBase64', 'getBimestresResumo', 'auditoriaCalendario'];
function ler(nome, args, zona) {
  if (LEITURA.indexOf(nome) < 0) throw new Error('Operação inválida.');
  definirZona_(zona);
  return GLOBAL_[nome].apply(null, args || []);
}
/** Único caminho para qualquer alteração: valida o token (e a inatividade), define a zona, executa e registra no histórico */
function executar(nome, args, token, zona) {
  if (ESCRITA.indexOf(nome) < 0) throw new Error('Operação inválida.');
  var cache = CacheService.getScriptCache();
  var usuario = token ? cache.get('tok_' + token) : null;
  if (!usuario) throw new Error('Sessão do Master expirada. Entre novamente.');
  if (!cache.get('act_' + token)) throw new Error('Sessão do Master expirada por inatividade. Entre novamente.');
  cache.put('act_' + token, '1', MASTER_OCIOSO_S);        // renova a janela de inatividade
  definirZona_(zona);
  USUARIO_ = usuario;
  MASTER_OK_ = true;
  try {
    var r = GLOBAL_[nome].apply(null, args || []);
    novaVersaoZona_(ESCRITA_GLOBAL.indexOf(nome) > -1);    // dados mudaram: o cache da carga inicial deixa de valer
    registrarHistorico_(nome, args);
    return r;
  } finally { MASTER_OK_ = false; }
}

/* ============================ MENU / WEB APP ============================ */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Calendário Escolar')
    .addItem('Abrir Calendário Digital', 'abrirCalendario')
    .addItem('Painel Administrador', 'abrirPainelAdmin')
    .addItem('Definir senha do Master', 'definirSenhaMaster')
    .addItem('Remover usuário Master', 'removerMaster')
    .addItem('Listar usuários Master', 'listarMasters')
    .addItem('Desbloquear login do Master', 'desbloquearLoginMaster')
    .addSeparator()
    .addItem('Verificar se o link é livre (sem login)', 'verificarAcessoPublico')
    .addSeparator()
    .addItem('Ativar backup semanal', 'ativarBackupSemanal')
    .addItem('Fazer backup agora', 'fazerBackupSemanal')
    .addToUi();
}
// As páginas são "templates": o servidor informa se a abertura é de visitante (?page=visualizar) ou do Master.
// Isso funciona também quando o calendário está embutido em outro site (Google Sites ou página própria).
function htmlPagina_(arq, modo, zona) {
  var t = HtmlService.createTemplateFromFile(arq);
  t.modo = modo;
  t.zona = zona === 'rural' ? 'rural' : (zona === 'urbana' ? 'urbana' : (zona === 'ambas' ? 'ambas' : ''));
  return t.evaluate();
}
function abrirModal_(arq, titulo, w, h) {
  SpreadsheetApp.getUi().showModalDialog(htmlPagina_(arq, 'master').setWidth(w).setHeight(h), titulo);
}
function abrirCalendario() { abrirModal_('index', 'Calendário Escolar Digital', 1400, 850); }
function abrirPainelAdmin() { abrirModal_('admin', 'Painel Administrativo', 1100, 850); }

/* ============================ MODO MANUTENÇÃO ============================ */
// Quando ativo, quem abre o link de visualização (?page=visualizar) vê só um aviso de manutenção. O Master continua acessando normalmente.
var PROP_MANUT = 'MANUTENCAO';
var MSG_MANUT_PADRAO = 'Estamos atualizando o calendário. Volte em alguns minutos.';
function lerManutencao_() {
  try {
    var m = JSON.parse(PropertiesService.getScriptProperties().getProperty(PROP_MANUT) || 'null');
    return m ? { ativo: !!m.ativo, msg: String(m.msg || ''), desde: String(m.desde || '') } : { ativo: false, msg: '', desde: '' };
  } catch (e) { return { ativo: false, msg: '', desde: '' }; }
}
function getManutencao() { return lerManutencao_(); }
function definirManutencao(ativo, msg) {
  exigirMaster_();
  var antes = lerManutencao_();
  var m = { ativo: !!ativo, msg: String(msg == null ? antes.msg : msg).slice(0, 500), desde: ativo ? (antes.ativo && antes.desde ? antes.desde : new Date().toISOString()) : '' };
  PropertiesService.getScriptProperties().setProperty(PROP_MANUT, JSON.stringify(m));
  return m;
}
function escHtml_(t) { return String(t).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
/* ============================ PUBLICAÇÃO POR ZONA ============================ */
// O que o Master deixa VISÍVEL nos botões do topo (Gestão › Botões Urbana/Rural no topo) é o que os visitantes acessam, por link e QR Code.
function lerPublicacao_() {
  var p = getPrefs(), u = p.zUrb !== false, r = p.zRur !== false;
  if (!u && !r) { u = true; r = true; }   // proteção: nunca deixa os dois fora do ar
  return { urbana: u, rural: r };
}
function getPublicacao() { return lerPublicacao_(); }
function paginaIndisponivel_(zona) {
  var nome = zona === 'rural' ? 'Zona Rural' : 'Zona Urbana';
  return paginaManutencao_({ msg: 'O calendário da ' + nome + ' não está disponível no momento. Procure a secretaria ou a coordenação para receber o link atualizado.' }, zona, 'Calendário indisponível');
}
function paginaManutencao_(m, zona, titulo) {
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  var link = url ? url + '?page=visualizar' + (zona === 'rural' ? '&zona=rural' : '') : '';
  var msg = escHtml_(m.msg || MSG_MANUT_PADRAO).replace(/\n/g, '<br>');
  var html = '<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<style>' +
    ':root{color-scheme:light}*{box-sizing:border-box}body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;padding:20px;font-family:system-ui,-apple-system,"Segoe UI",Roboto,Arial,sans-serif;' +
    'background:radial-gradient(circle at 15% 20%,rgba(56,189,248,.35),transparent 45%),radial-gradient(circle at 85% 80%,rgba(99,102,241,.4),transparent 50%),linear-gradient(135deg,#0f172a 0%,#1e3a8a 55%,#0369a1 100%);color:#0f172a}' +
    '.card{background:#fff;border-radius:18px;max-width:460px;width:100%;padding:34px 28px;text-align:center;box-shadow:0 24px 60px rgba(0,0,0,.45);border-top:6px solid #f59e0b}' +
    '.ico{width:110px;height:110px;margin:0 auto 14px}.eng{transform-origin:52px 52px;animation:gira 8s linear infinite}' +
    '@keyframes gira{to{transform:rotate(360deg)}}' +
    'h1{margin:0 0 10px;font-size:24px}p{margin:0 0 20px;color:#475569;font-size:16px;line-height:1.5}' +
    'a{display:inline-block;background:#0369a1;color:#fff;text-decoration:none;padding:11px 22px;border-radius:10px;font-weight:600}small{display:block;margin-top:16px;color:#94a3b8;font-size:12px}' +
    '@media (prefers-reduced-motion:reduce){.eng{animation:none}}' +
    '</style><title>Calendário em manutenção</title></head><body><div class="card">' +
    '<svg class="ico" viewBox="0 0 120 120" role="img" aria-label="Manutenção">' +
    '<g class="eng"><circle cx="52" cy="52" r="34" fill="none" stroke="#f59e0b" stroke-width="14" stroke-dasharray="13.35 13.35"/><circle cx="52" cy="52" r="29" fill="#f59e0b"/><circle cx="52" cy="52" r="12" fill="#fff"/></g>' +
    '<g class="fer" transform="rotate(40 92 92)"><rect x="87" y="78" width="10" height="38" rx="5" fill="#475569"/><circle cx="92" cy="74" r="13" fill="#475569"/><rect x="87" y="58" width="10" height="16" fill="#fff"/></g>' +
    '</svg>' +
    '<h1>' + escHtml_(titulo || 'Calendário em manutenção') + '</h1><p>' + msg + '</p>' +
    (link ? '<a href="' + escHtml_(link) + '" target="_top">Tentar novamente</a>' : '') +
    '<small>Calendário Escolar Digital</small></div></body></html>';
  return comIcone_(HtmlService.createHtmlOutput(html).setTitle(titulo || 'Calendário em manutenção')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL));
}

// Ícone que aparece na aba do navegador. Cole aqui o link direto (https, terminando em .png) do ícone, ex.:
// 'https://SEU_USUARIO.github.io/SEU_REPOSITORIO/icons/icon-192.png'. Deixe '' para não definir ícone.
var ICONE_ABA = 'https://i.postimg.cc/fLJffSqW/icone.png';
function comIcone_(saida) {
  if (ICONE_ABA) saida.setFaviconUrl(ICONE_ABA);
  return saida;
}

function doGet(e) {
  var page = e && e.parameter && e.parameter.page;
  var admin = page === 'admin';
  if (page === 'visualizar') {
    var man = lerManutencao_();
    var zp = e && e.parameter && e.parameter.zona, pub = lerPublicacao_();
    if (zp === 'ambas') {   // link das duas zonas: se só uma estiver publicada, abre só ela; se nenhuma, avisa
      if (pub.urbana && pub.rural) { /* abre com os dois botões */ }
      else if (pub.urbana || pub.rural) e.parameter.zona = pub.rural ? 'rural' : 'urbana';
      else return paginaIndisponivel_('urbana');
    } else {
      var zv = zp === 'rural' ? 'rural' : 'urbana';
      if (!pub[zv]) return paginaIndisponivel_(zv);
    }
    if (man.ativo) return paginaManutencao_(man, e && e.parameter && e.parameter.zona);
  }
  return comIcone_(htmlPagina_(admin ? 'admin' : 'index', page === 'visualizar' ? 'visitante' : 'master', e && e.parameter && e.parameter.zona)
    .setTitle(admin ? 'Painel Administrativo' : 'Calendário Escolar')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL));
}
function include(file) { return HtmlService.createHtmlOutputFromFile(file).getContent(); }
// URL do web app (necessário para navegar entre index e admin dentro do iframe)
function getUrlApp() {
  try { return ScriptApp.getService().getUrl() || null; } catch (e) { return null; }
}

/* ============================ HELPERS ============================ */
function pad_(n) { return ('0' + n).slice(-2); }
function toISO(d) { return d.getFullYear() + '-' + pad_(d.getMonth() + 1) + '-' + pad_(d.getDate()); }
function isoToDate(iso) { var p = iso.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
function fmtDMY_(d) { return pad_(d.getDate()) + '/' + pad_(d.getMonth() + 1) + '/' + d.getFullYear(); }
function normTipo(t) {
  return String(t || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, '_');
}

/** Aceita Date, 'yyyy-mm-dd' ou 'dd/mm/yyyy'. Retorna Date local (sem fuso) ou null. */
function parseDateFlex(v) {
  if (v instanceof Date) {
    if (isNaN(v.getTime()) || v.getFullYear() <= 1900) return null;
    return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  }
  var s = String(v == null ? '' : v).trim();
  if (!s) return null;
  var m, y, mo, d;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) { y = +m[1]; mo = +m[2]; d = +m[3]; }
  else if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/))) { d = +m[1]; mo = +m[2]; y = +m[3]; }
  else return null;
  var dt = new Date(y, mo - 1, d);
  return (dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d && y > 1900) ? dt : null;
}
// Data única ou intervalo "dd/mm/aaaa a dd/mm/aaaa" -> lista de ISO
function expandirDatas(v) {
  var d = parseDateFlex(v);
  if (d) return [toISO(d)];
  var p = String(v == null ? '' : v).split(/\s+a\s+/);
  if (p.length === 2) {
    var a = parseDateFlex(p[0]), b = parseDateFlex(p[1]);
    if (a && b && a <= b && (b - a) / 864e5 < 400) {
      var out = [];
      for (var x = new Date(a); x <= b; x.setDate(x.getDate() + 1)) out.push(toISO(x));
      return out;
    }
  }
  return [];
}
function getAba(nome, header) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    if (header) sh.getRange(1, 1, 1, header.length).setValues([header]);
  }
  return sh;
}
function abaCalendario() { return getAba(nomeAba_('Calendário'), ['Date', 'Type', 'Color', 'Icon', 'Description']); }
function lerLinhas_(sh, n) {
  var last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, n).getValues() : [];
}
function comLock_(fn) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ============================ CONFIG (cores/emojis) ============================ */
// Regra de contagem de cada tipo:
//   conta = 'letivo'     -> o dia conta como dia letivo
//   conta = 'nao_letivo' -> o dia NÃO conta (e impede a contagem mesmo que haja uma marcação letiva junto)
//   conta = 'neutro'     -> não altera a contagem
//   sobrepoe = true      -> pode ficar junto de outra marcação no mesmo dia (não apaga o que já existe)
// Os tipos padrão têm regra fixa; os tipos criados no painel admin escolhem a regra ao serem criados.
Object.keys(DEFAULT_CFG).forEach(function (k) {
  var n = normTipo(k);
  DEFAULT_CFG[k].conta = LETIVOS.indexOf(n) > -1 ? 'letivo' : (NAO_LETIVOS.indexOf(n) > -1 ? 'nao_letivo' : 'neutro');
  DEFAULT_CFG[k].sobrepoe = DUP.indexOf(n) > -1;
});
var REGRAS_ = null;   // cache da execução atual
function regrasTipos_() {
  if (REGRAS_) return REGRAS_;
  var cfg = getConfigCoresIcons(), r = {};
  Object.keys(cfg).forEach(function (k) { r[normTipo(k)] = { conta: cfg[k].conta, sobrepoe: !!cfg[k].sobrepoe }; });
  // tipos internos das listas (não aparecem em Tipo de Marcação)
  if (!r['sabado']) r['sabado'] = { conta: 'neutro', sobrepoe: true };
  if (!r['comemorativa']) r['comemorativa'] = { conta: 'neutro', sobrepoe: true };
  return (REGRAS_ = r);
}
function contaDoTipo_(t) { var r = regrasTipos_()[normTipo(t)]; return r ? r.conta : 'neutro'; }
function sobrepoeTipo_(tNorm) { var r = regrasTipos_()[tNorm]; return !!(r && r.sobrepoe); }
function listaSobrepoe_() { var r = regrasTipos_(); return Object.keys(r).filter(function (k) { return r[k].sobrepoe; }); }
function getConfigCoresIcons() {
  var cache = CacheService.getScriptCache();
  var raw = cache.get(CACHE_CFG);
  if (raw) { try { return JSON.parse(raw); } catch (e) {} }
  var saved = {};
  try { saved = JSON.parse(PropertiesService.getScriptProperties().getProperty(PROP_CFG) || '{}'); } catch (e) {}
  var cfg = {};
  Object.keys(DEFAULT_CFG).forEach(function (k) {
    cfg[k] = { cor: DEFAULT_CFG[k].cor, emoji: DEFAULT_CFG[k].emoji, descricao: '', tag: '', conta: DEFAULT_CFG[k].conta, sobrepoe: DEFAULT_CFG[k].sobrepoe, corGuardada: '' };
  });
  Object.keys(saved).forEach(function (k) {
    var s = saved[k] || {}, def = cfg[k] || {}, padrao = !!DEFAULT_CFG[k];
    var conta = padrao ? def.conta : (['letivo', 'nao_letivo', 'neutro'].indexOf(s.conta) > -1 ? s.conta : 'neutro');
    var corFinal = s.cor != null ? String(s.cor) : (def.cor || '');
    cfg[k] = {
      cor: corFinal,
      corGuardada: /^#[0-9a-fA-F]{6}$/.test(s.corGuardada || '') ? s.corGuardada : '',
      emoji: s.emoji || def.emoji || '📌',
      descricao: s.descricao || '',
      tag: s.tag || '',
      conta: conta,
      // tipo novo: se for "neutro" ele se sobrepõe (não apaga o dia letivo); letivo/não letivo substituem a marcação do dia
      // tipo novo: "neutro" ou "sem cor (só ícone)" se sobrepõe: o ícone entra no dia sem apagar a cor/marcação que já estava lá
      sobrepoe: padrao ? def.sobrepoe : (conta === 'neutro' || !corFinal)
    };
  });
  cache.put(CACHE_CFG, JSON.stringify(cfg), 21600);
  return cfg;
}
function salvarConfigCoresIcons(cfg) {
  exigirMaster_();
  var limpo = {};
  Object.keys(cfg || {}).forEach(function (k) {
    if (!k || k.length > 60) return;
    var v = cfg[k] || {};
    limpo[k] = {
      cor: /^#[0-9a-fA-F]{6}$/.test(v.cor || '') ? v.cor : '',
      corGuardada: /^#[0-9a-fA-F]{6}$/.test(v.corGuardada || '') ? v.corGuardada : (/^#[0-9a-fA-F]{6}$/.test(v.cor || '') ? v.cor : ''),
      emoji: String(v.emoji || '📌').slice(0, 8),
      descricao: String(v.descricao || '').slice(0, 200),
      tag: String(v.tag || '').slice(0, 60),
      conta: ['letivo', 'nao_letivo', 'neutro'].indexOf(v.conta) > -1 ? v.conta : 'neutro'
    };
  });
  // nomes que viram a mesma chave (maiúscula/acento/espaço) seriam o mesmo tipo: mantém só o primeiro
  var vistos = {};
  Object.keys(limpo).forEach(function (k) { var n = normTipo(k); if (vistos[n]) delete limpo[k]; else vistos[n] = 1; });
  PropertiesService.getScriptProperties().setProperty(PROP_CFG, JSON.stringify(limpo));
  CacheService.getScriptCache().remove(CACHE_CFG);
  REGRAS_ = null;
  return getConfigCoresIcons();
}
function resetarConfigCoresIcons() {
  exigirMaster_();
  PropertiesService.getScriptProperties().deleteProperty(PROP_CFG);
  CacheService.getScriptCache().remove(CACHE_CFG);
  REGRAS_ = null;
  return getConfigCoresIcons();
}
function getConfigAdmin() {
  return { config: getConfigCoresIcons(), padrao: Object.keys(DEFAULT_CFG) };
}

/* ============================ LEITURA DO CALENDÁRIO ============================ */
// Lista plana de marcações (intervalos já expandidos em dias)
function lerEntradas() {
  var out = [];
  lerLinhas_(abaCalendario(), 5).forEach(function (r) {
    var tipo = String(r[1] || '').trim();
    if (!tipo) return;
    expandirDatas(r[0]).forEach(function (iso) {
      out.push({ dateISO: iso, type: tipo, color: String(r[2] || ''), icon: String(r[3] || ''), desc: String(r[4] || '') });
    });
  });
  return out;
}
// iso -> {l: é letivo, n: bloqueia letivo, dl: tem dia_letivo}
function resumoDias_(ent) {
  var m = {};
  ent.forEach(function (e) {
    var f = m[e.dateISO] || (m[e.dateISO] = { l: false, n: false, dl: false });
    var conta = contaDoTipo_(e.type);
    if (conta === 'letivo') f.l = true;
    else if (conta === 'nao_letivo') f.n = true;
    if (normTipo(e.type) === 'dia_letivo') f.dl = true;
  });
  return m;
}
function contagens_(ent, ano) {
  var r = resumoDias_(ent), cont = {}, sab = 0;
  Object.keys(r).forEach(function (iso) {
    if (+iso.slice(0, 4) !== ano) return;
    var f = r[iso];
    if (f.l && !f.n) {
      var m = +iso.slice(5, 7);
      cont[m] = (cont[m] || 0) + 1;
      if (isoToDate(iso).getDay() === 6) sab++;      // sábado que conta como dia letivo (qualquer tipo letivo), igual à tabela SEG–SÁB
    }
  });
  return { contagem: cont, totalSabados: sab };
}
function getContagens(ano) {
  ano = Number(ano) || obterAnoLetivo();
  var ent = lerEntradas(), c = contagens_(ent, ano);
  c.semana = semana_(ent, ano);
  return c;
}

/** UMA chamada que traz tudo que a tela inicial precisa */
// Cache (10 min) da carga inicial: o primeiro visitante monta os dados, os seguintes recebem pronto.
// Qualquer alteração do Master troca a "versão" da zona e invalida o cache; o botão Recarregar ignora o cache.
function versaoZona_() { return PropertiesService.getScriptProperties().getProperty('VER' + sufixoZona_()) || '0'; }
function novaVersaoZona_(todas) {
  var p = PropertiesService.getScriptProperties(), v = String(Date.now());
  if (todas) { p.setProperty('VER', v); p.setProperty('VER_RURAL', v); } else p.setProperty('VER' + sufixoZona_(), v);
}
// Alterações que aparecem nas duas zonas (cores/emojis e preferências de exibição) invalidam o cache das duas
var ESCRITA_GLOBAL = ['salvarConfigCoresIcons', 'resetarConfigCoresIcons', 'salvarPrefs'];
function cachePutBig_(key, str, ttl) {
  var c = CacheService.getScriptCache(), TAM = 20000, n = Math.ceil(str.length / TAM), obj = {};
  for (var i = 0; i < n; i++) obj[key + '_' + i] = str.substr(i * TAM, TAM);
  obj[key + '_n'] = String(n);
  c.putAll(obj, ttl);
}
function cacheGetBig_(key) {
  var c = CacheService.getScriptCache(), n = Number(c.get(key + '_n') || 0);
  if (!n) return null;
  var keys = [], i;
  for (i = 0; i < n; i++) keys.push(key + '_' + i);
  var got = c.getAll(keys), out = '';
  for (i = 0; i < n; i++) { if (got[key + '_' + i] == null) return null; out += got[key + '_' + i]; }
  return out;
}
function lerDadosDoCache_(key) {
  var hit = cacheGetBig_(key);
  if (!hit) return null;
  try { return JSON.parse(hit); } catch (e) { return null; }
}
function getDadosIniciais(ano, forcar) {
  ano = Number(ano) || obterAnoLetivo();
  var key = 'di2_' + ZONA_ + '_' + ano + '_' + versaoZona_();
  if (!forcar) { var hit = lerDadosDoCache_(key); if (hit) return hit; }
  // Cache vazio: só UM visitante monta os dados; os outros esperam e já encontram pronto (evita pico de execuções)
  var lock = LockService.getScriptLock(), travou = false;
  try { travou = lock.tryLock(8000); } catch (e) {}
  try {
    if (!forcar && travou) { var hit2 = lerDadosDoCache_(key); if (hit2) return hit2; }
    var dados = montarDadosIniciais_(ano);
    try { cachePutBig_(key, JSON.stringify(dados), 600); } catch (e) {}
    return dados;
  } finally { if (travou) { try { lock.releaseLock(); } catch (e) {} } }
}
function montarDadosIniciais_(ano) {
  var ent = lerEntradas(), pint = {};
  var lg = carregarLogo(), fer = listarItem('feriado'), bims = getBimestresResumo(), mun = carregarMunicipio();
  ent.forEach(function (e) {
    if (+e.dateISO.slice(0, 4) !== ano) return;
    (pint[e.dateISO] = pint[e.dateISO] || []).push(e);
  });
  var c = contagens_(ent, ano);
  return {
    ano: ano,
    zona: ZONA_,
    municipio: mun,
    logos: lg,
    setup: {
      ano: !!SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nomeAba_('AnoLetivo')),
      municipio: !!mun,
      logos: !!(lg.esquerdo || lg.centro || lg.direito),
      feriados: fer.length > 0,
      bimestres: bims.length > 0
    },
    config: getConfigCoresIcons(),
    prefs: getPrefs(),
    pdfUrl: getPdfUrl(ano),
    urlApp: (function () { try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; } })(),
    urlPublica: PropertiesService.getScriptProperties().getProperty(('URL_PUBLICA' + sufixoZona_())) || '',
    linkVisitante: linkVisitante_(),
    linkAmbas: linkAmbas_(),
    dup: listaSobrepoe_(),
    pinturas: pint,
    contagem: c.contagem,
    totalSabados: c.totalSabados,
    semana: semana_(ent, ano),
    feriados: fer,
    eventos: listarItem('evento'),
    comemorativas: listarItem('comemorativa'),
    sabados: listarItem('sabado'),
    bimestres: bims
  };
}

/* ============================ PINTURA (lote + desfazer) ============================ */
// Lê, aplica a mudança em memória e regrava tudo com um único setValues (rápido e sem linhas duplicadas)
function mudarCalendario_(fn) {
  return comLock_(function () {
    var sh = abaCalendario(), last = sh.getLastRow();
    var rows = (last > 1 ? sh.getRange(2, 1, last - 1, 5).getValues() : []).map(function (r) {
      var d = parseDateFlex(r[0]);
      return { iso: d ? toISO(d) : null, raw: r[0], v: [r[1], r[2], r[3], r[4]] };
    }).filter(function (r) {
      return r.iso || String(r.raw).trim() || String(r.v[0]).trim();
    });
    rows = fn(rows);
    if (last > 1) sh.getRange(2, 1, last - 1, 5).clearContent();
    if (rows.length) {
      var vals = rows.map(function (r) { return [r.iso ? isoToDate(r.iso) : r.raw].concat(r.v); });
      sh.getRange(2, 1, vals.length, 5).setValues(vals);
      sh.getRange(2, 1, vals.length, 1).setNumberFormat('dd/MM/yyyy');
    }
    SpreadsheetApp.flush();
  });
}
/** entries: [{dateISO,type,color,icon,desc}]; type vazio = limpar a data */
function saveBatch(entries) {
  exigirMaster_();
  if (!Array.isArray(entries)) throw new Error('entries deve ser array');
  var n = 0;
  mudarCalendario_(function (rows) {
    entries.forEach(function (e) {
      var d = parseDateFlex(e && e.dateISO);
      if (!d) return;
      var iso = toISO(d), t = normTipo(e.type);
      rows = rows.filter(function (r) {
        if (r.iso !== iso) return true;
        if (!t) return false;                       // limpar: remove tudo da data
        var rt = normTipo(r.v[0]);
        return sobrepoeTipo_(t) ? rt !== t : sobrepoeTipo_(rt);
      });
      if (t) { rows.push({ iso: iso, v: [e.type, e.color || '', e.icon || '', e.desc || ''] }); n++; }
    });
    return rows;
  });
  return { success: true, inserted: n };
}
/** Desfazer: mapa {iso: [entradas anteriores]} substitui tudo naquelas datas */
function restaurarDatas(mapa) {
  exigirMaster_();
  mudarCalendario_(function (rows) {
    rows = rows.filter(function (r) { return !(r.iso && mapa[r.iso]); });
    Object.keys(mapa).forEach(function (iso) {
      (mapa[iso] || []).forEach(function (e) {
        rows.push({ iso: iso, v: [e.type, e.color || '', e.icon || '', e.desc || ''] });
      });
    });
    return rows;
  });
  return true;
}

/* ============================ VERIFICAÇÃO DAS REGRAS DE CONTAGEM ============================ */
/** Relatório da lógica: regra de cada legenda (letivo / não letivo / neutro) e problemas que distorcem a contagem. */
function auditoriaCalendario(ano) {
  ano = Number(ano) || obterAnoLetivo();
  var ent = lerEntradas(), regras = regrasTipos_(), cfg = getConfigCoresIcons(), resumo = resumoDias_(ent), porData = {};
  ent.forEach(function (e) { if (+e.dateISO.slice(0, 4) === ano) (porData[e.dateISO] = porData[e.dateISO] || []).push(e); });
  var datas = Object.keys(porData).sort();
  var tipos = Object.keys(cfg).map(function (k) {
    var n = normTipo(k), c = cfg[k], dias = 0;
    datas.forEach(function (iso) { if (porData[iso].some(function (e) { return normTipo(e.type) === n; })) dias++; });
    return { key: k, emoji: c.emoji, cor: c.cor, tag: c.tag || '', conta: c.conta, sobrepoe: !!c.sobrepoe, padrao: !!DEFAULT_CFG[k], dias: dias };
  });
  var bims = getBimestresResumo(), conflitos = [], domingos = [], desconhecidos = {}, foraBim = [], sabNao = [];
  datas.forEach(function (iso) {
    var f = resumo[iso], d = isoToDate(iso), conta = f.l && !f.n;
    if (f.l && f.n) conflitos.push({ data: iso, tipos: porData[iso].map(function (e) { return e.type; }) });
    if (conta && d.getDay() === 0) domingos.push(iso);
    porData[iso].forEach(function (e) { if (!regras[normTipo(e.type)]) desconhecidos[e.type] = 1; });
    if (bims.length && conta && !bims.some(function (b) { return iso >= b.inicioYMD && iso <= b.fimYMD; })) foraBim.push(iso);
    // "Sábado letivo" cadastrado na lista, mas o dia não conta como letivo
    if (porData[iso].some(function (e) { return normTipo(e.type) === 'sabado'; }) && !conta) sabNao.push({ data: iso, motivo: f.n ? 'bloqueado' : 'sem_marcacao' });
  });
  var tot = contagens_(ent, ano), total = 0;
  Object.keys(tot.contagem).forEach(function (m) { total += tot.contagem[m]; });
  return {
    ano: ano, tipos: tipos, totais: { dias: total, sabados: tot.totalSabados },
    problemas: { conflitos: conflitos, domingosLetivos: domingos, sabadosNaoContados: sabNao, tiposDesconhecidos: Object.keys(desconhecidos), letivosForaBimestre: foraBim, temBimestres: bims.length > 0 }
  };
}
/** Pinta como Dia Letivo os sábados da lista "Sábados Letivos" que ainda não contavam (só os sem nenhuma marcação que bloqueie). */
function pintarSabadosLetivos(ano) {
  exigirMaster_();
  var a = auditoriaCalendario(ano), dl = getConfigCoresIcons().dia_Letivo || {};
  var entries = a.problemas.sabadosNaoContados.filter(function (x) { return x.motivo === 'sem_marcacao'; }).map(function (x) {
    return { dateISO: x.data, type: 'dia_Letivo', color: dl.cor || '', icon: dl.emoji || '', desc: '' };
  });
  if (entries.length) saveBatch(entries);
  return { pintados: entries.length };
}

/* ============================ FERIADOS NACIONAIS ============================ */
function calcularPascoa(year) {
  var a = year % 19, b = Math.floor(year / 100), c = year % 100;
  var d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25);
  var g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30;
  var i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7;
  var m = Math.floor((a + 11 * h + 22 * l) / 451);
  var month = Math.floor((h + l - 7 * m + 114) / 31);
  var day = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(year, month - 1, day);
}
function addDays_(date, n) { var d = new Date(date); d.setDate(d.getDate() + n); return d; }
function feriadosNacionais(ano) {
  var pascoa = calcularPascoa(ano);
  var fixos = [
    ['01-01', 'Confraternização Universal'], ['03-08', 'Dia Internacional da Mulher'],
    ['04-21', 'Tiradentes (Lei nº 4.897/1965)'], ['05-01', 'Dia do Trabalhador'],
    ['09-07', 'Independência do Brasil'], ['10-12', 'Nossa Senhora Aparecida – Padroeira do Brasil'],
    ['10-15', 'Dia do Professor'], ['10-28', 'Dia do Servidor Público'], ['11-02', 'Finados'],
    ['11-15', 'Proclamação da República'], ['11-20', 'Dia Nacional de Zumbi e da Consciência Negra (Lei nº 14.759/2023)'],
    ['12-24', 'Véspera de Natal'], ['12-25', 'Natal'], ['12-31', 'Véspera de Ano Novo']
  ].map(function (x) { return { dateISO: ano + '-' + x[0], name: x[1] }; });
  var moveis = [
    { dateISO: toISO(addDays_(pascoa, -47)), name: 'Carnaval' },
    { dateISO: toISO(addDays_(pascoa, -2)), name: 'Sexta-feira Santa' },
    { dateISO: toISO(pascoa), name: 'Páscoa' },
    { dateISO: toISO(addDays_(pascoa, 60)), name: 'Corpus Christi' }
  ];
  return fixos.concat(moveis);
}
function marcarFeriadosNacionais(ano) {
  exigirMaster_();
  ano = Number(ano) || obterAnoLetivo();
  var f = getConfigCoresIcons().feriado || { cor: '#ff8a8a', emoji: '🎉' };
  var entries = feriadosNacionais(ano).map(function (x) {
    return { dateISO: x.dateISO, type: 'feriado', color: f.cor, icon: f.emoji, desc: x.name };
  });
  saveBatch(entries);
  return { success: true, count: entries.length };
}

/* ============================ LISTAS DO PAINEL (CRUD genérico) ============================ */
function secao_(nome) {
  var s = SECOES[nome];
  if (!s) throw new Error('Seção inválida: ' + nome);
  return s;
}
function abaSecao_(s) {
  return s.aba === 'cal' ? abaCalendario() : getAba(nomeAba_('evento/comemorativa'), ['Date', 'Type', 'Color', 'Icon', 'Description']);
}
function checarLinha_(sh, s, linha) {
  linha = Number(linha);
  if (!(linha >= 2 && linha <= sh.getLastRow()) || s.tipos.indexOf(normTipo(sh.getRange(linha, 2).getValue())) < 0)
    throw new Error('Registro não encontrado. Recarregue a lista.');
  return linha;
}
function prepararData_(str) {
  var ano = obterAnoLetivo();
  function um(x) {
    var m = String(x).trim().match(/^(\d{1,2})\/(\d{1,2})(?:\/(\d{4}))?$/);
    if (!m) return null;
    var d = new Date(+(m[3] || ano), +m[2] - 1, +m[1]);
    return (d.getMonth() === +m[2] - 1 && d.getDate() === +m[1]) ? d : null;
  }
  str = String(str).trim();
  var p = str.split(/\s+a\s+/);
  if (p.length === 2) {
    var a = um(p[0]), b = um(p[1]);
    return (a && b) ? fmtDMY_(a) + ' a ' + fmtDMY_(b) : str;
  }
  return um(str) || str;
}
function escreverLinha_(sh, row, data, t, cor, icon, desc) {
  sh.getRange(row, 1).setNumberFormat(data instanceof Date ? 'dd/MM/yyyy' : '@');
  sh.getRange(row, 1, 1, 5).setValues([[data, t, cor, icon, desc]]);
}
function dadosTipo_(s, t) {
  var cf = getConfigCoresIcons()[t] || {};
  return { cor: cf.cor || '', icon: cf.emoji || s.icone || '' };
}
function listarItem(secao) {
  var s = secao_(secao), tz = Session.getScriptTimeZone(), out = [];
  lerLinhas_(abaSecao_(s), 5).forEach(function (r, i) {
    var t = normTipo(r[1]), raw = r[0], desc = String(r[4] || '').trim();
    if (s.tipos.indexOf(t) < 0 || raw === '' || raw == null || !desc) return;
    var txt;
    if (raw instanceof Date) {
      if (raw.getFullYear() <= 1900) return;
      txt = Utilities.formatDate(raw, tz, s.fmt);
    } else txt = String(raw).trim();
    out.push({ id: i + 2, date: txt, type: t, color: String(r[2] || ''), icon: String(r[3] || ''), desc: desc });
  });
  return out;
}
// Nos Eventos Escolares o emoji da data pode ser escolhido pelo Master (gravado na coluna Icon da própria linha)
function iconeEscolhido_(secao, emoji, padrao) {
  var e = String(emoji || '').trim();
  return (secao === 'evento' && e && e.length <= 12) ? e : padrao;
}
function inserirItem(secao, data, desc, tipo, emoji) {
  exigirMaster_();
  var s = secao_(secao);
  if (!data || !String(data).trim()) throw new Error('A data está vazia.');
  var t = s.tipos.indexOf(normTipo(tipo)) > -1 ? normTipo(tipo) : s.padrao;
  var c = dadosTipo_(s, t);
  return comLock_(function () {
    var sh = abaSecao_(s);
    escreverLinha_(sh, sh.getLastRow() + 1, prepararData_(data), t, c.cor, iconeEscolhido_(secao, emoji, c.icon), String(desc || '').trim() || s.descPadrao);
    return true;
  });
}
function editarItem(secao, linha, data, desc, tipo, emoji) {
  exigirMaster_();
  var s = secao_(secao);
  if (!data || !String(data).trim()) throw new Error('A data está vazia.');
  return comLock_(function () {
    var sh = abaSecao_(s);
    linha = checarLinha_(sh, s, linha);
    var t = s.tipos.indexOf(normTipo(tipo)) > -1 ? normTipo(tipo) : s.padrao;
    var c = dadosTipo_(s, t);
    escreverLinha_(sh, linha, prepararData_(data), t, c.cor, iconeEscolhido_(secao, emoji, c.icon), String(desc || '').trim() || s.descPadrao);
    return true;
  });
}
function excluirItem(secao, linha) {
  exigirMaster_();
  var s = secao_(secao);
  return comLock_(function () {
    var sh = abaSecao_(s);
    sh.deleteRow(checarLinha_(sh, s, linha));
    return true;
  });
}

/* ============================ BIMESTRES ============================ */
function abaBimestre_() {
  return getAba(nomeAba_('Bimestre'), ['Início', 'Término', 'Dias Mês 1', 'Dias Mês 2', 'Dias Mês 3', 'Dias Mês 4',
    'Horas Mês 1', 'Horas Mês 2', 'Horas Mês 3', 'Horas Mês 4', 'Total Dias', 'Total Horas', 'Bimestre']);
}
function detectarBimestreAutomatico(d) { return d ? Math.floor(d.getMonth() / 3) + 1 : null; }

function validarDatasBimestre(ini, fim, ignorarLinha) {
  var rows = lerLinhas_(abaBimestre_(), 13);
  for (var i = 0; i < rows.length; i++) {
    if (ignorarLinha && i + 2 === ignorarLinha) continue;
    var a = parseDateFlex(rows[i][0]), b = parseDateFlex(rows[i][1]);
    if (!a || !b) continue;
    if (!(fim < a || ini > b))
      return { ok: false, conflito: 'O intervalo informado invade o período de ' + fmtDMY_(a) + ' a ' + fmtDMY_(b) };
  }
  return { ok: true };
}
function linhaBimestre_(ini, fim) {
  var r = resumoDias_(lerEntradas()), hm = [0, 0, 0, 0], total = 0;
  Object.keys(r).forEach(function (iso) {
    var f = r[iso];
    if (!(f.l && !f.n)) return;
    var d = isoToDate(iso);
    if (d < ini || d > fim) return;
    var idx = Math.min(3, Math.max(0, d.getMonth() - ini.getMonth()));
    hm[idx] += HORAS_DIA; total++;
  });
  return { dias: total, horas: total * HORAS_DIA,
    vals: [ini, fim, hm[0] / HORAS_DIA, hm[1] / HORAS_DIA, hm[2] / HORAS_DIA, hm[3] / HORAS_DIA,
      hm[0], hm[1], hm[2], hm[3], total, total * HORAS_DIA] };
}
function calcularESalvarBimestre(inicioStr, fimStr) {
  exigirMaster_();
  try {
    var ini = parseDateFlex(inicioStr), fim = parseDateFlex(fimStr);
    if (!ini || !fim) return { success: false, error: 'Datas inválidas.' };
    if (ini > fim) return { success: false, error: 'Data inicial maior que data final.' };
    return comLock_(function () {
      var v = validarDatasBimestre(ini, fim);
      if (!v.ok) return { success: false, error: v.conflito };
      var bim = detectarBimestreAutomatico(ini), sh = abaBimestre_();
      var existe = lerLinhas_(sh, 13).some(function (r) { return Number(r[12]) === bim; });
      if (existe) return { success: false, error: 'O ' + bim + 'º Bimestre já existe. Edite ou exclua o existente.' };
      var l = linhaBimestre_(ini, fim), row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, 13).setValues([l.vals.concat([bim])]);
      sh.getRange(row, 1, 1, 2).setNumberFormat('dd/MM/yyyy');
      return { success: true, totalDias: l.dias, totalHoras: l.horas, bimestre: bim };
    });
  } catch (e) { return { success: false, error: e.message || String(e) }; }
}
function editarBimestre(inicioStr, fimStr, novoInicioStr, novoFimStr) {
  exigirMaster_();
  var ia = parseDateFlex(inicioStr), fa = parseDateFlex(fimStr);
  var ini = parseDateFlex(novoInicioStr), fim = parseDateFlex(novoFimStr);
  if (!ia || !fa) throw new Error('Datas antigas inválidas.');
  if (!ini || !fim) throw new Error('Novas datas inválidas.');
  if (ini > fim) throw new Error('Data inicial maior que data final.');
  return comLock_(function () {
    var sh = abaBimestre_(), rows = lerLinhas_(sh, 2), linha = -1;
    for (var i = 0; i < rows.length; i++) {
      var a = parseDateFlex(rows[i][0]), b = parseDateFlex(rows[i][1]);
      if (a && b && a.getTime() === ia.getTime() && b.getTime() === fa.getTime()) { linha = i + 2; break; }
    }
    if (linha < 0) throw new Error('Bimestre não encontrado para edição.');
    var v = validarDatasBimestre(ini, fim, linha);
    if (!v.ok) throw new Error(v.conflito);
    var l = linhaBimestre_(ini, fim);
    sh.getRange(linha, 1, 1, 13).setValues([l.vals.concat([detectarBimestreAutomatico(ini)])]);
    sh.getRange(linha, 1, 1, 2).setNumberFormat('dd/MM/yyyy');
    return true;
  });
}
function excluirBimestre(bimestre) {
  exigirMaster_();
  return comLock_(function () {
    var sh = abaBimestre_(), rows = lerLinhas_(sh, 13);
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][12]).trim() === String(bimestre)) {
        sh.deleteRow(i + 2);
        return bimestre + 'º Bimestre excluído com sucesso!';
      }
    }
    throw new Error('Bimestre não encontrado: ' + bimestre);
  });
}
function getBimestresResumo() {
  var out = [];
  lerLinhas_(abaBimestre_(), 13).forEach(function (r, i) {
    var a = parseDateFlex(r[0]), b = parseDateFlex(r[1]);
    if (!a || !b) return;
    out.push({ bimestre: Number(r[12]) || (i + 1), inicio: fmtDMY_(a), fim: fmtDMY_(b),
      inicioYMD: toISO(a), fimYMD: toISO(b), totalDias: r[10] || 0, totalHoras: r[11] || 0 });
  });
  return out;
}

/* ============================ DIAS LETIVOS POR SEMANA ============================ */
var MESES_ABR = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];
var DIAS_ABR = ['DOM', 'SEG', 'TER', 'QUA', 'QUI', 'SEX', 'SÁB'];
function calcularDiasSemanaPorMes(ano) {
  ano = Number(ano) || obterAnoLetivo();
  return semana_(lerEntradas(), ano);
}
function semana_(ent, ano) {
  var c = { meses: {}, totais: {} };
  MESES_ABR.forEach(function (m) { c.meses[m] = {}; });
  DIAS_ABR.slice(1).forEach(function (d) { c.totais[d] = 0; });
  var r = resumoDias_(ent);
  Object.keys(r).forEach(function (iso) {
    if (+iso.slice(0, 4) !== ano) return;
    var f = r[iso];
    if (!(f.l && !f.n)) return;
    var dt = isoToDate(iso), w = DIAS_ABR[dt.getDay()];
    if (w === 'DOM') return;
    var m = MESES_ABR[dt.getMonth()];
    c.meses[m][w] = (c.meses[m][w] || 0) + 1;
    c.totais[w]++;
  });
  return c;
}
function salvarDiasSemana(contagem, ano) {
  exigirMaster_();
  var sh = getAba(nomeAba_('DiasSemana'));
  sh.clear();
  var vals = [['Dias da semana'].concat(MESES_ABR, ['QT'])];
  DIAS_ABR.slice(1).forEach(function (d) {
    vals.push([d].concat(MESES_ABR.map(function (m) { return (contagem.meses[m] && contagem.meses[m][d]) || 0; }), [contagem.totais[d] || 0]));
  });
  sh.getRange(1, 1, vals.length, vals[0].length).setValues(vals);
  sh.getRange(vals.length + 2, 1).setValue('Ano: ' + ano);
  return true;
}

/* ============================ ANO / MUNICÍPIO / LOGOS ============================ */
function obterAnoLetivo() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nomeAba_('AnoLetivo'));
  return (sh && Number(sh.getRange('A2').getValue())) || new Date().getFullYear();
}
function carregarAnoLetivo() { return obterAnoLetivo(); }
function salvarAnoLetivo(ano) {
  exigirMaster_();
  ano = Number(ano);
  if (!(ano >= 2000 && ano <= 2100)) throw new Error('Ano inválido.');
  getAba(nomeAba_('AnoLetivo'), ['Ano Letivo']).getRange('A2').setValue(ano);
  return 'ok';
}
function carregarMunicipio() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nomeAba_('Municipio'));
  return sh ? String(sh.getRange('A2').getValue() || '') : '';
}
function salvarMunicipio(m) {
  exigirMaster_();
  getAba(nomeAba_('Municipio'), ['Municipio']).getRange('A2').setValue(String(m || '').trim());
  return String(m || '').trim();
}
var COL_LOGO = { esquerdo: 1, direito: 2, centro: 3 };
function salvarLogo(lado, url) {
  exigirMaster_();
  if (!COL_LOGO[lado]) throw new Error('Posição inválida.');
  getAba(nomeAba_('Logos')).getRange(1, COL_LOGO[lado]).setValue(String(url || '').trim());
  return 'ok';
}
function carregarLogo() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nomeAba_('Logos'));
  if (!sh) return { esquerdo: '', direito: '', centro: '' };
  var v = sh.getRange(1, 1, 1, 3).getValues()[0];
  return { esquerdo: String(v[0] || ''), direito: String(v[1] || ''), centro: String(v[2] || '') };
}

/* ============================ IMPORTAR IMAGEM DE LOGO PARA O DRIVE ============================ */
var PASTA_LOGOS = 'Calendário Escolar - Logos';
function pastaLogos_() {
  var it = DriveApp.getFoldersByName(PASTA_LOGOS);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_LOGOS);
}
/** Recebe a imagem em base64, guarda no Drive e já grava o link na aba Logos */
function importarLogo(lado, nome, mime, base64) {
  exigirMaster_();
  if (!COL_LOGO[lado]) throw new Error('Posição inválida.');
  if (!/^image\/(png|jpeg|gif|webp)$/.test(mime)) throw new Error('Envie uma imagem PNG, JPG, GIF ou WEBP.');
  if (!base64 || base64.length > 7000000) throw new Error('Imagem muito grande (máximo ~5 MB).');
  return comLock_(function () {
    var ext = mime === 'image/jpeg' ? 'jpg' : mime.split('/')[1];
    var prefixo = 'logo_' + (ZONA_ === 'rural' ? 'rural_' : '') + lado + '_';
    var blob = Utilities.newBlob(Utilities.base64Decode(base64), mime, prefixo + Date.now() + '.' + ext);
    var pasta = pastaLogos_();
    // remove (lixeira) a imagem importada anteriormente para esta posição
    var it = pasta.getFiles();
    while (it.hasNext()) { var f0 = it.next(); if (f0.getName().indexOf(prefixo) === 0) f0.setTrashed(true); }
    var f = pasta.createFile(blob), aviso = '';
    try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
    catch (e) {
      try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); aviso = 'Seu domínio bloqueia compartilhamento público: a imagem só aparece para quem está na organização.'; }
      catch (e2) { aviso = 'Não foi possível liberar o compartilhamento da imagem; ela pode não aparecer para outros usuários.'; }
    }
    var url = 'https://lh3.googleusercontent.com/d/' + f.getId();
    salvarLogo(lado, url);
    return { url: url, id: f.getId(), aviso: aviso };
  });
}

/* ============================ LINK LIVRE (sem login no Google) ============================ */
/** Teste automático: o servidor do Google busca o link como um visitante anônimo (sem seus cookies) e vê se pede login. */
function verificarAcessoPublico() {
  exigirMenuPlanilha_();
  var ui = SpreadsheetApp.getUi(), url = ScriptApp.getService().getUrl();
  if (!url) { ui.alert('O web app ainda não foi publicado.\n\nImplantar > Nova implantação > App da Web.'); return; }
  var teste = url + '?page=visualizar';
  try {
    var r = UrlFetchApp.fetch(teste, { muteHttpExceptions: true, followRedirects: true });
    var cod = r.getResponseCode(), txt = r.getContentText().slice(0, 30000);
    var pedeLogin = cod === 401 || cod === 403 || /accounts\.google\.com\/(ServiceLogin|v3\/signin|signin)/i.test(txt) || /ServiceLogin/.test(txt);
    if (pedeLogin) ui.alert('❌ O link EXIGE login no Google.\n\nCorreção: Implantar > Gerenciar implantações > editar (lápis):\n• Executar como: Eu\n• Quem pode acessar: Qualquer pessoa\nDepois: Implantar (nova versão).\n\nLink testado:\n' + teste);
    else if (cod === 200) ui.alert('✅ O teste anônimo não encontrou pedido de login: o link parece LIVRE.\n\nPara ter certeza, abra o link numa janela anônima do navegador.\n\nLink testado:\n' + teste);
    else ui.alert('⚠️ Resposta inesperada (código ' + cod + '). Abra o link numa janela anônima para conferir.\n\nLink testado:\n' + teste);
  } catch (e) {
    ui.alert('Não foi possível testar automaticamente (' + e.message + ').\n\nAbra o link numa janela anônima do navegador para conferir:\n' + teste);
  }
}

/* ============================ COMPARTILHAR (link só de visualização) ============================ */
// Endereço que os visitantes usam: o endereço público informado pelo Master (Google Sites ou domínio próprio),
// ou, se não houver, o link do web app em modo visualização.
// Endereço da página do app (GitHub Pages). Todos os links e QR Codes de compartilhamento passam a usar este endereço.
// Deixe '' para voltar a usar o endereço /exec do Apps Script.
var ENDERECO_APP = 'https://ferramentadegestaoeducacional.github.io/calendarioescolar/';
function linkVisitante_() {
  var pub = PropertiesService.getScriptProperties().getProperty(('URL_PUBLICA' + sufixoZona_()));
  if (pub) return pub;
  var zq = ZONA_ === 'rural' ? '&zona=rural' : '';
  if (ENDERECO_APP) return ENDERECO_APP + '?page=visualizar' + zq;
  var u = ScriptApp.getService().getUrl();
  return u ? u + '?page=visualizar' + zq : '';
}
// Link das duas zonas (o visitante escolhe)
function linkAmbas_() {
  if (ENDERECO_APP) return ENDERECO_APP + '?page=visualizar&zona=ambas';
  var u = ScriptApp.getService().getUrl();
  return u ? u + '?page=visualizar&zona=ambas' : '';
}
function salvarUrlPublica(url) {
  exigirMaster_();
  url = String(url || '').trim();
  if (url && !/^https:\/\/[^\s]+$/.test(url)) throw new Error('Informe um endereço completo começando com https://');
  var props = PropertiesService.getScriptProperties();
  if (url) props.setProperty(('URL_PUBLICA' + sufixoZona_()), url); else props.deleteProperty(('URL_PUBLICA' + sufixoZona_()));
  return { linkVisitante: linkVisitante_() };
}
/** Envia por e-mail o link de visualização. O link é montado aqui no servidor (o cliente não escolhe a URL). */
function compartilharPorEmail(emails, ambas) {
  exigirMaster_();
  var link = ambas ? linkAmbas_() : linkVisitante_();
  if (!link) throw new Error('Publique o web app (Implantar > App da Web) antes de compartilhar.');
  var lista = String(emails || '').split(/[,;\s]+/).filter(Boolean);
  if (!lista.length || lista.length > 20) throw new Error('Informe de 1 a 20 e-mails.');
  var ruim = lista.filter(function (e) { return !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e); });
  if (ruim.length) throw new Error('E-mail inválido: ' + ruim[0]);
  var ano = obterAnoLetivo(), mun = carregarMunicipio();
  lista.forEach(function (e) {
    MailApp.sendEmail({
      to: e,
      subject: 'Calendário Escolar ' + (ambas ? 'Zona Urbana e Zona Rural' : ROTULO_ZONA[ZONA_]) + ' ' + ano + (mun ? ' - ' + mun : ''),
      body: 'Olá!\n\nVocê recebeu acesso para visualizar o Calendário Escolar ' + ano + (mun ? ' (' + mun + ')' : '') +
        '.\n\nAcesse: ' + link + '\n\nO acesso é somente para visualização.'
    });
  });
  return lista.length;
}

/* ============================ PDF PUBLICADO NO DRIVE (QR Code) ============================ */
var PASTA_PDF = 'Calendário Escolar - PDFs';
function getPdfUrl(ano) {
  return PropertiesService.getScriptProperties().getProperty('PDF_URL' + sufixoZona_() + '_' + ano) || '';
}
/** Entrega o PDF publicado (em base64) para o botão "Baixar PDF": o visitante não vê o Drive nem recebe link dele. */
function getPdfBase64(ano) {
  ano = Number(ano) || obterAnoLetivo();
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('PDF_ID' + sufixoZona_() + '_' + ano);
  if (!id) { var m = String(props.getProperty('PDF_URL' + sufixoZona_() + '_' + ano) || '').match(/\/d\/([\w-]+)/); id = m ? m[1] : ''; }
  if (!id) return '';
  try { return Utilities.base64Encode(DriveApp.getFileById(id).getBlob().getBytes()); } catch (e) { return ''; }
}
/** Guarda o PDF gerado no navegador em uma pasta do Drive e devolve o link de visualização/download.
 *  Versões antigas não são apagadas, assim QR Codes já impressos continuam funcionando. */
function publicarPdf(ano, base64) {
  exigirMaster_();
  ano = Number(ano) || obterAnoLetivo();
  if (!base64 || base64.length > 40000000) throw new Error('PDF inválido ou grande demais.');
  return comLock_(function () {
    var it = DriveApp.getFoldersByName(PASTA_PDF);
    var pasta = it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_PDF);
    var nome = 'Calendario_Escolar_' + (ZONA_ === 'rural' ? 'Rural_' : '') + ano + '_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmm') + '.pdf';
    var f = pasta.createFile(Utilities.newBlob(Utilities.base64Decode(base64), 'application/pdf', nome));
    var url = 'https://drive.google.com/file/d/' + f.getId() + '/view';
    var props = PropertiesService.getScriptProperties();
    props.setProperty('PDF_URL' + sufixoZona_() + '_' + ano, url);
    props.setProperty('PDF_ID' + sufixoZona_() + '_' + ano, f.getId());
    var aviso = '';   // o arquivo fica privado no seu Drive; os visitantes baixam pelo próprio sistema
    return { url: url, aviso: aviso };
  });
}

/* ============================ BACKUP DA PLANILHA ============================ */
/** Copia a planilha inteira para a pasta "Calendário Escolar - Backups" do Drive e mantém só as 8 cópias mais recentes. */
function fazerBackupSemanal() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var it = DriveApp.getFoldersByName('Calendário Escolar - Backups');
  var pasta = it.hasNext() ? it.next() : DriveApp.createFolder('Calendário Escolar - Backups');
  var nome = 'Backup ' + ss.getName() + ' ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  DriveApp.getFileById(ss.getId()).makeCopy(nome, pasta);
  var arqs = [], f = pasta.getFiles();
  while (f.hasNext()) arqs.push(f.next());
  arqs.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  arqs.slice(8).forEach(function (a) { a.setTrashed(true); });
}
function ativarBackupSemanal() {
  exigirMenuPlanilha_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'fazerBackupSemanal') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('fazerBackupSemanal').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(3).create();
  fazerBackupSemanal();
  SpreadsheetApp.getUi().alert('Backup semanal ativado (toda segunda-feira, de madrugada) e a primeira cópia já foi feita na pasta "Calendário Escolar - Backups" do seu Drive.');
}

/* ============================ COPIAR DE UM CALENDÁRIO PARA O OUTRO ============================ */
/** Ponto de partida: copia marcações, eventos, datas comemorativas e bimestres do OUTRO calendário para o atual.
 *  Substitui o que já existe no calendário atual; o calendário de origem não é alterado. Logos, município e ano não são copiados. */
function copiarDeOutraZona() {
  exigirMaster_();
  var destino = ZONA_, origem = destino === 'rural' ? 'urbana' : 'rural';
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var bases = [['Calendário', 5], ['evento/comemorativa', 5], ['Bimestre', 13]], copiados = 0;
  return comLock_(function () {
    bases.forEach(function (b) {
      ZONA_ = origem;
      var so = ss.getSheetByName(nomeAba_(b[0]));
      var last = so ? so.getLastRow() : 0;
      var vals = last > 1 ? so.getRange(2, 1, last - 1, b[1]).getValues() : [];
      ZONA_ = destino;
      var sd = b[0] === 'Calendário' ? abaCalendario()
        : b[0] === 'Bimestre' ? abaBimestre_()
        : getAba(nomeAba_('evento/comemorativa'), ['Date', 'Type', 'Color', 'Icon', 'Description']);
      var ld = sd.getLastRow();
      if (ld > 1) sd.getRange(2, 1, ld - 1, b[1]).clearContent();
      if (vals.length) {
        sd.getRange(2, 1, vals.length, b[1]).setValues(vals);
        sd.getRange(2, 1, vals.length, b[0] === 'Bimestre' ? 2 : 1).setNumberFormat('dd/MM/yyyy');
        copiados += vals.length;
      }
    });
    ZONA_ = destino;
    SpreadsheetApp.flush();
    return { copiados: copiados };
  });
}

/* ============================ PREFERÊNCIAS DE EXIBIÇÃO ============================ */
var PROP_PREFS = 'PREFS_EXIBICAO';
function getPrefs() {
  var p = { legendaMes: false, marcador: 'emoji', zUrb: true, zRur: true };
  try {
    var s = JSON.parse(PropertiesService.getScriptProperties().getProperty(PROP_PREFS) || '{}');
    if (typeof s.legendaMes === 'boolean') p.legendaMes = s.legendaMes;
    if (s.marcador === 'cor') p.marcador = 'cor';
    if (s.zonas === false) { p.zUrb = false; p.zRur = false; }
    if (typeof s.zUrb === 'boolean') p.zUrb = s.zUrb;
    if (typeof s.zRur === 'boolean') p.zRur = s.zRur;
  } catch (e) {}
  return p;
}
function salvarPrefs(p) {
  exigirMaster_();
  var v = { legendaMes: !!(p && p.legendaMes), marcador: (p && p.marcador === 'cor') ? 'cor' : 'emoji', zUrb: !(p && p.zUrb === false), zRur: !(p && p.zRur === false) };
  PropertiesService.getScriptProperties().setProperty(PROP_PREFS, JSON.stringify(v));
  return v;
}

/* ============================ EXPORTAÇÃO ============================ */
function exportCalendarCsv() {
  var sh = abaCalendario(), last = sh.getLastRow(), tz = Session.getScriptTimeZone();
  var rows = last > 0 ? sh.getRange(1, 1, last, 5).getValues() : [];
  return rows.map(function (r) {
    return r.map(function (c) {
      if (c instanceof Date) c = Utilities.formatDate(c, tz, 'yyyy-MM-dd');
      c = String(c == null ? '' : c);
      return /[",;\n]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c;
    }).join(',');
  }).join('\n');
}
