/**
 * INSCRIÇÕES EM TORNEIOS ABERTOS E CAMPEONATOS NACIONAIS DA FPTM
 * Ala de Gondomar
 * ---------------------------------------------------------------
 * Cola este ficheiro (Code.gs) e o Index.html num projeto de Google Apps
 * Script associado a uma Google Sheet nova, criada na conta Google da
 * Ala de Gondomar. Ver LEIA-ME.md para o passo-a-passo completo.
 */

// ======================= CONFIGURAÇÃO =======================

// Chave de acesso à área de administração (abrir/fechar torneios e
// campeonatos, definir escalões e preços, importar do calendário FPTM).
// Podes alterar este valor à vontade.
var ADMIN_KEY = 'Ala2026';

// Feeds públicos (só de leitura) do calendário oficial da FPTM no Teamup:
// https://teamup.com/ksqhxoxoai9otyo2xe
// Se um dia o link do calendário mudar, atualiza aqui os dois endereços
// (Definições > Fluxo iCalendar, dentro do próprio calendário Teamup).
var FEEDS_TEAMUP = [
  { url: 'https://ics.teamup.com/feed/ksqhxoxoai9otyo2xe/15020497.ics', categoria: 'Torneio Aberto' },
  { url: 'https://ics.teamup.com/feed/ksqhxoxoai9otyo2xe/15037196.ics', categoria: 'Campeonato Nacional' }
];

var SHEET_TORNEIOS = 'Torneios';
var SHEET_ESCALOES = 'Escaloes';
var SHEET_INSCRICOES = 'Inscrições';
var SHEET_ATLETAS = 'Atletas';

var MAX_ESCALOES_POR_TORNEIO = 2;

// =========== SETUP — corre uma vez, manualmente, no editor Apps Script ===========
// Seleciona esta função (configurarFolhas) na barra de execução e clica em "Executar".

function configurarFolhas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var torneios = ss.getSheetByName(SHEET_TORNEIOS) || ss.insertSheet(SHEET_TORNEIOS);
  if (torneios.getLastRow() === 0) {
    torneios.appendRow(['ID', 'Nome', 'Data', 'Categoria', 'Local', 'Aberto', 'Escalão 1', 'Preço 1 (€)', 'Escalão 2', 'Preço 2 (€)', 'Fonte', 'Treinador', 'Fecho das Inscrições', 'Regulamento', 'Data Limite de Pagamento (Regulamento)', 'Valor Coletivas (por prova)']);
    torneios.setFrozenRows(1);
  } else {
    // Folha já existia de antes de estas colunas existirem — só
    // acrescenta o cabeçalho que ainda faltar, nunca mexe no resto.
    var cabecalhosTorneios = torneios.getRange(1, 1, 1, Math.max(torneios.getLastColumn(), 1)).getValues()[0];
    if (cabecalhosTorneios.indexOf('Treinador') === -1) {
      torneios.getRange(1, torneios.getLastColumn() + 1).setValue('Treinador');
      cabecalhosTorneios.push('Treinador');
    }
    if (cabecalhosTorneios.indexOf('Fecho das Inscrições') === -1) {
      torneios.getRange(1, torneios.getLastColumn() + 1).setValue('Fecho das Inscrições');
      cabecalhosTorneios.push('Fecho das Inscrições');
    }
    if (cabecalhosTorneios.indexOf('Regulamento') === -1) {
      torneios.getRange(1, torneios.getLastColumn() + 1).setValue('Regulamento');
      cabecalhosTorneios.push('Regulamento');
    }
    // Data limite de pagamento e valor das coletivas (só aqui, uma vez por
    // prova — escreve-se à mão, a partir do regulamento). A folha
    // "Inscrições" (ver mais abaixo) copia estes dois sozinha para cada
    // inscrição, não precisas de colar nada lá.
    if (cabecalhosTorneios.indexOf('Data Limite de Pagamento (Regulamento)') === -1) {
      torneios.getRange(1, torneios.getLastColumn() + 1).setValue('Data Limite de Pagamento (Regulamento)');
      cabecalhosTorneios.push('Data Limite de Pagamento (Regulamento)');
    }
    if (cabecalhosTorneios.indexOf('Valor Coletivas (por prova)') === -1) {
      torneios.getRange(1, torneios.getLastColumn() + 1).setValue('Valor Coletivas (por prova)');
      cabecalhosTorneios.push('Valor Coletivas (por prova)');
    }
    // NIB para as transferências desta prova (o que vem no regulamento) —
    // editável na área reservada, mostrado também na página de inscrição,
    // para facilitar o pagamento à prova.
    if (cabecalhosTorneios.indexOf('NIB') === -1) {
      torneios.getRange(1, torneios.getLastColumn() + 1).setValue('NIB');
    }
  }

  // Consulta rápida — escolhe uma prova num dropdown (célula S1) e vê logo,
  // ao lado (célula S2), os atletas inscritos nessa prova. Não é preciso
  // ir à folha "Inscrições" procurar à mão. Fica em colunas fixas (R/S),
  // fora das colunas que o site gere — nunca é apagada nem baralhada pela
  // ordenação por data (ver ordenarTorneiosPorData_). Só é criada uma vez;
  // se já lá estiver, não mexe em nada.
  if (!torneios.getRange('R1').getValue()) {
    torneios.getRange('R1').setValue('Consultar inscritos — escolhe a prova:');
    torneios.getRange('R2').setValue('Atletas inscritos:');
    torneios.getRange('R1:R2').setFontWeight('bold');
    var regraDropdownProvas = SpreadsheetApp.newDataValidation()
      .requireValueInRange(torneios.getRange('B2:B1000'), true)
      .setAllowInvalid(false)
      .build();
    torneios.getRange('S1').setDataValidation(regraDropdownProvas);
    torneios.getRange('S2').setWrap(true);
  }

  var escaloes = ss.getSheetByName(SHEET_ESCALOES) || ss.insertSheet(SHEET_ESCALOES);
  if (escaloes.getLastRow() === 0) {
    escaloes.appendRow(['Escalão']);
    ['Sub-9', 'Sub-11', 'Sub-13', 'Sub-15', 'Sub-17', 'Sub-19', 'Sub-21', 'Seniores', 'Veteranos'].forEach(function (nome) {
      escaloes.appendRow([nome]);
    });
    escaloes.setFrozenRows(1);
  }

  var inscricoes = ss.getSheetByName(SHEET_INSCRICOES) || ss.insertSheet(SHEET_INSCRICOES);
  if (inscricoes.getLastRow() === 0) {
    inscricoes.appendRow(['Data/Hora de Inscrição', 'Nome do Atleta', 'Torneio', 'Escalões', 'Preços', 'Total (€)']);
    inscricoes.setFrozenRows(1);
  }

  // "Prazo Interno de Pagamento (-2 dias)" e "Valor Coletivas" ficam aqui
  // (folha "Inscrições"), não na folha "Torneios" — para apareceres logo
  // ao processar cada inscrição, sem teres de ir ver à outra folha. As
  // duas são calculadas pelo servidor a partir da folha "Torneios" (pelo
  // nome da prova) — nunca precisas de escrever ou colar nada aqui.
  // Recalculam-se sempre que uma inscrição é gravada, e também aqui, para
  // todas de uma vez.
  var cabecalhosInscricoes = inscricoes.getRange(1, 1, 1, Math.max(inscricoes.getLastColumn(), 1)).getValues()[0];
  if (cabecalhosInscricoes.indexOf('Prazo Interno de Pagamento (-2 dias)') === -1) {
    inscricoes.getRange(1, inscricoes.getLastColumn() + 1).setValue('Prazo Interno de Pagamento (-2 dias)');
    cabecalhosInscricoes.push('Prazo Interno de Pagamento (-2 dias)');
  }
  if (cabecalhosInscricoes.indexOf('Valor Coletivas') === -1) {
    inscricoes.getRange(1, inscricoes.getLastColumn() + 1).setValue('Valor Coletivas');
  }
  recalcularCamposPagamento_();

  // Lista de atletas da Ala — escreve aqui, coluna A, o nome de cada
  // atleta (um por linha). Serve de sugestão automática no campo "Nome
  // completo do atleta", tanto ao inscrever como em "As minhas
  // inscrições" — não é obrigatório usar um nome desta lista, é só para
  // ajudar a escrever sempre o nome da mesma forma.
  var atletas = ss.getSheetByName(SHEET_ATLETAS) || ss.insertSheet(SHEET_ATLETAS);
  if (atletas.getLastRow() === 0) {
    atletas.appendRow(['Nome do Atleta']);
    atletas.setFrozenRows(1);
  }

  // Remove a folha em branco que o Google cria por omissão ("Folha1"/"Sheet1")
  var folhaOmissao = ss.getSheetByName('Folha1') || ss.getSheetByName('Sheet1');
  if (folhaOmissao && folhaOmissao.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(folhaOmissao);
  }

  SpreadsheetApp.flush();
  return 'Folhas configuradas com sucesso.';
}

// Função de reparação/atualização — corre esta função manualmente no
// editor Apps Script (barra de execução > repararFormulasPagamento >
// Executar) se as colunas "Prazo Interno de Pagamento (-2 dias)" ou
// "Valor Coletivas" da folha "Inscrições" mostrarem #ERROR!, estiverem
// vazias ou desatualizadas (por exemplo, depois de corrigires a data ou
// o valor das coletivas na folha "Torneios"). Nenhuma das duas é fórmula
// da folha — o servidor calcula os valores e grava-os outra vez, em
// todas as linhas.
function repararFormulasPagamento() {
  var quantas = recalcularCamposPagamento_();
  if (quantas === -1) return 'Ainda não existem as colunas de pagamento na folha "Inscrições" — corre primeiro configurarFolhas().';
  return 'Prazos e valores de coletivas recalculados em ' + quantas + ' linha(s).';
}

// ======================= ALERTA DE FECHO DE INSCRIÇÕES (email) =======================

// Emails que recebem o alerta, além da conta Google dona deste script.
// Vários separados por vírgula, ex: 'treinador@email.pt, outro@email.pt'.
var EMAIL_ALERTAS_EXTRA = '';

function emailsAlertas_() {
  var lista = [Session.getEffectiveUser().getEmail()];
  String(EMAIL_ALERTAS_EXTRA || '').split(',').forEach(function (e) {
    e = e.trim();
    if (e && lista.indexOf(e) === -1) lista.push(e);
  });
  return lista.filter(String).join(',');
}

function escaparHtml_(t) {
  return String(t || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// Corre UMA vez, à mão, no editor Apps Script (escolhe configurarAlertasFecho
// e clica Executar — vai pedir autorização para enviar emails). Cria o
// alerta automático: todos os dias por volta das 20h (hora de Lisboa).
function configurarAlertasFecho() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'enviarAlertasFecho') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('enviarAlertasFecho')
    .timeBased().everyDays(1).atHour(20).inTimezone('Europe/Lisbon').create();
  return 'Alerta criado: todos os dias por volta das 20h (hora de Lisboa), para ' + emailsAlertas_() + '.';
}

// Corre à mão para veres já o email (envia sempre, mesmo que nenhuma prova
// feche amanhã) — serve para confirmar que chega ao sítio certo.
function testarAlertaFecho() {
  return enviarAlertasFecho_(true);
}

// Chamada automática, todos os dias às ~20h. Só envia email se amanhã for
// o último dia de inscrições de alguma prova aberta.
function enviarAlertasFecho() {
  return enviarAlertasFecho_(false);
}

function enviarAlertasFecho_(modoTeste) {
  var tz = 'Europe/Lisbon';
  var amanha = Utilities.formatDate(new Date(Date.now() + 24 * 3600 * 1000), tz, 'yyyy-MM-dd');

  // Provas abertas cujo fecho das inscrições é amanhã
  var dadosT = getSheet_(SHEET_TORNEIOS).getDataRange().getValues();
  var provas = [];
  for (var i = 1; i < dadosT.length; i++) {
    var row = dadosT[i];
    if (!row[1] || !estaAberto_(row[5])) continue;
    if (!(row[12] instanceof Date)) continue;
    if (Utilities.formatDate(row[12], tz, 'yyyy-MM-dd') !== amanha) continue;
    provas.push({ nome: String(row[1]), data: formatarData_(row[2]), fecho: formatarData_(row[12]) });
  }
  if (!provas.length && !modoTeste) return 'Nenhuma prova fecha amanhã — sem alerta.';

  // Inscrições por prova (uma só leitura da folha)
  var porProva = {};
  var sheetI = getSheet_(SHEET_INSCRICOES);
  var ultimaLinha = sheetI.getLastRow();
  if (ultimaLinha >= 2) {
    var cols = colunasInscricoes_(sheetI);
    sheetI.getRange(2, 1, ultimaLinha - 1, sheetI.getLastColumn()).getValues().forEach(function (r) {
      var chave = normalizar_(r[cols.torneio - 1]);
      var nome = String(r[cols.nome - 1] || '').trim();
      if (!chave || !nome) return;
      (porProva[chave] = porProva[chave] || []).push({
        nome: nome,
        escaloes: String(r[cols.escaloes - 1] || '').trim(),
        total: Number(String(r[cols.total - 1] || '0').replace(',', '.')) || 0
      });
    });
  }
  var atletas = getAtletas();

  var texto = [];
  var html = [];
  provas.forEach(function (p) {
    var inscritos = (porProva[normalizar_(p.nome)] || []).sort(function (a, b) { return a.nome.localeCompare(b.nome, 'pt'); });
    var nomesInscritos = {};
    inscritos.forEach(function (x) { nomesInscritos[normalizar_(x.nome)] = true; });
    var semInscricao = atletas.filter(function (a) { return !nomesInscritos[normalizar_(a)]; });
    var totalEuros = inscritos.reduce(function (s, x) { return s + x.total; }, 0);

    texto.push(p.nome + ' (prova a ' + p.data + ' — inscrições terminam amanhã, ' + p.fecho + ')');
    texto.push('Inscritos: ' + inscritos.length + ' — total ' + totalEuros.toFixed(2) + '€');
    inscritos.forEach(function (x) { texto.push('  • ' + x.nome + ' — ' + (x.escaloes || '—')); });
    texto.push('Atletas da Ala SEM inscrição nesta prova (' + semInscricao.length + '): ' + (semInscricao.join(', ') || 'nenhum'));
    texto.push('');

    html.push('<h3 style="margin:18px 0 4px;">' + escaparHtml_(p.nome) + '</h3>' +
      '<p style="margin:0 0 6px;">Prova a ' + escaparHtml_(p.data) + ' — <strong>inscrições terminam amanhã (' + escaparHtml_(p.fecho) + ')</strong></p>' +
      '<p style="margin:0 0 4px;"><strong>' + inscritos.length + ' inscrito(s)</strong> — total ' + totalEuros.toFixed(2) + '€</p>' +
      (inscritos.length ? '<ul style="margin:0 0 8px;">' + inscritos.map(function (x) { return '<li>' + escaparHtml_(x.nome) + ' — ' + escaparHtml_(x.escaloes || '—') + '</li>'; }).join('') + '</ul>' : '') +
      '<p style="margin:0;"><strong>Atletas da Ala sem inscrição nesta prova (' + semInscricao.length + '):</strong> ' + escaparHtml_(semInscricao.join(', ') || 'nenhum') + '</p>');
  });

  var assunto;
  if (provas.length) {
    assunto = 'Alerta: inscrições terminam amanhã — ' + provas.length + ' prova(s)';
  } else {
    assunto = 'Teste do alerta de fecho de inscrições';
    texto.push('Nenhuma prova aberta tem o fecho das inscrições amanhã (' + amanha + '). O alerta está a funcionar e este email chegou ao destino certo.');
    html.push('<p>Nenhuma prova aberta tem o fecho das inscrições amanhã (' + amanha + '). O alerta está a funcionar e este email chegou ao destino certo.</p>');
  }

  MailApp.sendEmail({
    to: emailsAlertas_(),
    subject: assunto,
    body: texto.join('\n'),
    htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;">' + html.join('') +
      '<p style="color:#888;font-size:12px;margin-top:20px;">Alerta automático das inscrições — Ala de Nun\'Álvares de Gondomar.</p></div>'
  });
  return 'Email enviado para ' + emailsAlertas_() + ' (' + provas.length + ' prova(s)).';
}

// ======================= BACKUP DIÁRIO (cópia da Google Sheet) =======================

// Pasta do Google Drive (da conta dona deste script) onde ficam as cópias.
var PASTA_BACKUPS = 'Backups Inscrições FPTM — Ala de Gondomar';
// Prefixo do nome de cada cópia — só ficheiros com este prefixo, dentro
// da pasta acima, são alguma vez apagados pela limpeza automática.
var PREFIXO_BACKUP = 'Backup Inscrições ';
// Quantos dias de cópias guardar. As mais antigas vão para o Lixo do
// Drive (onde ainda ficam 30 dias antes de desaparecerem de vez).
var DIAS_BACKUP_A_GUARDAR = 30;

// Corre UMA vez, à mão, no editor Apps Script (escolhe
// configurarBackupDiario e clica Executar). Cria o backup automático:
// todos os dias por volta das 3h (hora de Lisboa). Faz logo também a
// primeira cópia, para confirmares que funciona.
function configurarBackupDiario() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'fazerBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('fazerBackup')
    .timeBased().everyDays(1).atHour(3).inTimezone('Europe/Lisbon').create();
  return 'Backup diário criado (todos os dias por volta das 3h). ' + fazerBackup();
}

function getPastaBackups_() {
  var pastas = DriveApp.getFoldersByName(PASTA_BACKUPS);
  if (pastas.hasNext()) return pastas.next();
  return DriveApp.createFolder(PASTA_BACKUPS);
}

// Chamada automática, todos os dias. Também podes corrê-la à mão a
// qualquer altura (por exemplo, antes de mexeres na folha) para ficares
// com uma cópia desse momento. Copia a Google Sheet inteira — todas as
// folhas, incluindo as colunas que a Ala acrescentou à mão.
function fazerBackup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pasta = getPastaBackups_();
  var nome = PREFIXO_BACKUP + Utilities.formatDate(new Date(), 'Europe/Lisbon', 'yyyy-MM-dd HH\'h\'mm');
  DriveApp.getFileById(ss.getId()).makeCopy(nome, pasta);

  // Limpeza: cópias com mais de DIAS_BACKUP_A_GUARDAR dias vão para o Lixo.
  var limite = Date.now() - DIAS_BACKUP_A_GUARDAR * 24 * 3600 * 1000;
  var apagadas = 0;
  var ficheiros = pasta.getFiles();
  while (ficheiros.hasNext()) {
    var f = ficheiros.next();
    if (f.getName().indexOf(PREFIXO_BACKUP) !== 0) continue;
    if (f.getDateCreated().getTime() < limite) {
      f.setTrashed(true);
      apagadas++;
    }
  }
  return 'Cópia criada: "' + nome + '" na pasta "' + PASTA_BACKUPS + '"' + (apagadas ? ' (' + apagadas + ' cópia(s) antiga(s) enviada(s) para o Lixo).' : '.');
}

// ======================= CONSULTA RÁPIDA (folha "Torneios") =======================

// Dispara automaticamente sempre que alguém edita a folha (é um "simple
// trigger" do Apps Script — não precisas de configurar nada nem fazer
// deploy para isto funcionar, basta o código estar guardado no projeto).
// Só reage a mudanças na célula S1 da folha "Torneios" (o dropdown da
// prova) — tudo o resto é ignorado.
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sheet = e.range.getSheet();
    if (sheet.getName() !== SHEET_TORNEIOS) return;
    if (e.range.getA1Notation() !== 'S1') return;

    var provaEscolhida = String(e.range.getValue() || '').trim();
    var celulaResultado = sheet.getRange('S2');
    celulaResultado.setValue(provaEscolhida ? listaAtletasInscritosTexto_(provaEscolhida) : '');
  } catch (err) {
    // Um erro aqui nunca deve impedir a pessoa de continuar a editar a
    // folha à mão — só fica registado no "Registo de execução".
    Logger.log('Erro no onEdit (consulta de inscritos): ' + err.message);
  }
}

// Texto com os atletas inscritos numa prova (pelo NOME da prova, tal como
// escolhido no dropdown da folha "Torneios") — cada atleta com os seus
// escalões entre parênteses, para dar mais contexto.
function listaAtletasInscritosTexto_(nomeTorneio) {
  var sheet = getSheet_(SHEET_INSCRICOES);
  var cols;
  try {
    cols = colunasInscricoes_(sheet);
  } catch (e) {
    return '(a folha "Inscrições" ainda não tem as colunas essenciais — corre configurarFolhas())';
  }
  var alvo = normalizar_(nomeTorneio);
  var ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 2) return 'Sem inscrições.';
  var dados = sheet.getRange(2, 1, ultimaLinha - 1, sheet.getLastColumn()).getValues();
  var nomes = [];
  dados.forEach(function (row) {
    if (normalizar_(row[cols.torneio - 1]) !== alvo) return;
    var nome = String(row[cols.nome - 1] || '').trim();
    if (!nome) return;
    var escaloes = String(row[cols.escaloes - 1] || '').trim();
    var pares = [];
    if (cols.par && String(row[cols.par - 1] || '').trim()) pares.push('par: ' + String(row[cols.par - 1]).trim());
    if (cols.parMistos && String(row[cols.parMistos - 1] || '').trim()) pares.push('mistos: ' + String(row[cols.parMistos - 1]).trim());
    var extra = [escaloes].concat(pares).filter(String).join('; ');
    nomes.push(extra ? nome + ' (' + extra + ')' : nome);
  });
  return nomes.length ? (nomes.length + ' atleta(s): ' + nomes.join(', ')) : 'Sem inscrições nesta prova.';
}

// ======================= WEB APP =======================

function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    return responderJson_(tratarPedido_(e.parameter.action, e.parameter));
  }
  var template = HtmlService.createTemplateFromFile('Index');
  // O URL público desta app (o /exec) — a página não consegue adivinhá-lo
  // sozinha (window.location.href aponta para um URL interno diferente),
  // por isso é o servidor a fornecê-lo diretamente.
  template.urlApp = ScriptApp.getService().getUrl();
  return template.evaluate()
    .setTitle('Inscrições FPTM — Ala de Gondomar')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// A página comunica com o servidor por pedidos HTTP normais (fetch), em vez
// do mecanismo interno do Apps Script (google.script.run) — este último
// depende de cookies de terceiros, que muitos browsers bloqueiam por
// omissão, e isso causava a página a ficar presa em "A carregar..." sem
// erro nenhum. Pedidos HTTP normais não têm esse problema.
function doPost(e) {
  var params = {};
  try {
    params = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return responderJson_({ ok: false, error: 'Pedido inválido (JSON mal formado).' });
  }
  return responderJson_(tratarPedido_(params.action, params));
}

function responderJson_(objeto) {
  return ContentService.createTextOutput(JSON.stringify(objeto)).setMimeType(ContentService.MimeType.JSON);
}

function tratarPedido_(action, p) {
  p = p || {};
  try {
    var resultado;
    switch (action) {
      case 'torneios':
        resultado = getTorneiosAbertos();
        break;
      case 'minhaInscricao':
        resultado = getMinhaInscricao(p.nome, p.torneio);
        break;
      case 'inscritosPorTorneio':
        resultado = getInscritosPorTorneio(p.torneio);
        break;
      case 'guardar':
        resultado = guardarInscricao(JSON.parse(p.dados || '{}'));
        break;
      case 'adminLogin':
        resultado = adminLogin(p.chave);
        break;
      case 'escaloes':
        resultado = getEscaloesDisponiveis(p.chave);
        break;
      case 'adminTorneios':
        resultado = adminGetTorneios(p.chave);
        break;
      case 'adminGuardarTorneio':
        resultado = adminGuardarTorneio(p.chave, JSON.parse(p.dados || '{}'));
        break;
      case 'adminApagarTorneio':
        resultado = adminApagarTorneio(p.chave, p.linha);
        break;
      case 'adminInscricoes':
        resultado = adminGetInscricoes(p.chave);
        break;
      case 'adminImportar':
        resultado = adminImportarTeamup(p.chave);
        break;
      default:
        throw new Error('Ação desconhecida: ' + action);
    }
    return { ok: true, data: resultado };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

// ======================= UTILITÁRIOS =======================

function getSheet_(nome) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(nome);
  if (!sheet) {
    throw new Error('Falta a folha "' + nome + '". Corre a função configurarFolhas() uma vez no editor Apps Script.');
  }
  return sheet;
}

function normalizar_(texto) {
  return String(texto || '')
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/\s+/g, ' ');
}

function chaveValida_(key) {
  return String(key || '').trim() === ADMIN_KEY;
}

function checarAdmin_(key) {
  if (!chaveValida_(key)) {
    throw new Error('Chave de acesso inválida.');
  }
}

function formatarData_(valor) {
  if (valor instanceof Date) {
    return Utilities.formatDate(valor, 'Europe/Lisbon', 'dd/MM/yyyy');
  }
  return String(valor || '');
}

function estaAberto_(valor) {
  return valor === true || String(valor).toUpperCase() === 'TRUE' || String(valor).toUpperCase() === 'SIM';
}

// O "Prazo Interno de Pagamento" deixou de ser uma fórmula da própria
// folha (=VLOOKUP(...)) — numa folha com a localização em português isso
// dava #ERROR! (o separador dos argumentos tem de ser ";" em vez de ",",
// e mesmo corrigido continuou a dar erro). Em vez disso, o PRÓPRIO
// SERVIDOR calcula o valor (não é fórmula, é só uma data) sempre que uma
// prova é gravada/importada ou uma inscrição é gravada/reparada — mais
// simples e não depende de nenhuma localização.

// Mapa nome do torneio (normalizado) → "Data Limite de Pagamento
// (Regulamento)" (folha "Torneios"), para calcular o prazo interno de
// cada inscrição. Procura a coluna pelo NOME do cabeçalho (não pela
// posição) — podes mudar a ordem das colunas na folha à vontade, que
// isto continua a encontrar o valor certo.
function dataLimitePagamentoPorTorneio_() {
  var sheet = getSheet_(SHEET_TORNEIOS);
  var colunaNome = colunaPorCabecalho_(sheet, 'Nome');
  var colunaData = colunaPorCabecalho_(sheet, 'Data Limite de Pagamento (Regulamento)');
  var mapa = {};
  if (!colunaNome || !colunaData) return mapa;
  var dados = sheet.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    var nome = normalizar_(dados[i][colunaNome - 1]);
    if (!nome) continue;
    if (dados[i][colunaData - 1] instanceof Date) mapa[nome] = dados[i][colunaData - 1];
  }
  return mapa;
}

// Mapa nome do torneio (normalizado) → "Valor Coletivas (por prova)"
// (folha "Torneios") — escrito uma vez por prova, copiado sozinho para
// cada inscrição dessa prova na folha "Inscrições". Também por nome do
// cabeçalho, pelo mesmo motivo.
function valorColetivasPorTorneio_() {
  var sheet = getSheet_(SHEET_TORNEIOS);
  var colunaNome = colunaPorCabecalho_(sheet, 'Nome');
  var colunaValor = colunaPorCabecalho_(sheet, 'Valor Coletivas (por prova)');
  var mapa = {};
  if (!colunaNome || !colunaValor) return mapa;
  // Só o valor que se APLICA a cada prova (a linha da tabela de preços
  // que corresponde ao número de equipas possíveis), não a tabela toda.
  var equipas = equipasPorTorneio_();
  var dados = sheet.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    var nome = normalizar_(dados[i][colunaNome - 1]);
    if (!nome) continue;
    var aplicavel = textoColetivasAplicavel_(dados[i][colunaValor - 1], equipas[nome]);
    if (aplicavel) mapa[nome] = aplicavel;
  }
  return mapa;
}

// ---------- Coletivas: tabela de preços e equipas possíveis ----------

// Quantos atletas inscritos no MESMO escalão formam uma equipa.
var ATLETAS_POR_EQUIPA = 3;

// As 5 linhas da tabela de preços das coletivas — a coluna "Valor
// Coletivas (por prova)" da folha "Torneios" guarda os preços todos, em
// texto (ex: "1 equipa-12€, 2 equipas-13€, 3 equipas ou mais-15€").
var ESCALAS_COLETIVAS_ = [
  { sufixo: 1, label: '1 equipa', regex: /1\s*equipa[^\d]{0,15}(\d+(?:[.,]\d+)?)/i },
  { sufixo: 2, label: '2 equipas', regex: /2\s*equipas[^\d]{0,15}(\d+(?:[.,]\d+)?)/i },
  { sufixo: 3, label: '3 equipas ou mais', regex: /3\s*equipas\s*ou\s*mais[^\d]{0,15}(\d+(?:[.,]\d+)?)/i },
  { sufixo: 4, label: '4 equipas ou mais', regex: /4\s*equipas\s*ou\s*mais[^\d]{0,15}(\d+(?:[.,]\d+)?)/i },
  { sufixo: 5, label: '5 equipas ou mais', regex: /5\s*equipas\s*ou\s*mais[^\d]{0,15}(\d+(?:[.,]\d+)?)/i }
];

// Preço de cada linha (1 a 5), lido do texto guardado — '' onde não há.
function precosColetivas_(texto) {
  texto = String(texto || '');
  var precos = {};
  ESCALAS_COLETIVAS_.forEach(function (item) {
    var m = texto.match(item.regex);
    precos[item.sufixo] = m ? m[1].replace(',', '.') : '';
  });
  return precos;
}

// Que linha (1 a 5) se aplica a um dado número de equipas — 0 se nenhuma.
// 5 ou mais equipas contam como 5. Se a linha exata não tiver preço e for
// das "ou mais" (3, 4, 5), usa a linha "ou mais" anterior que tenha preço.
function escalaColetivasAplicavel_(precos, numEquipas) {
  var n = Math.floor(Number(numEquipas) || 0);
  if (n < 1) return 0;
  var alvo = Math.min(n, 5);
  if (precos[alvo] !== '') return alvo;
  for (var s = alvo - 1; s >= 3; s--) {
    if (precos[s] !== '') return s;
  }
  return 0;
}

// Texto da linha que se aplica (ex: "3 equipas ou mais-15€") — '' se
// ainda não houver equipas possíveis ou preço para essa linha.
function textoColetivasAplicavel_(textoPrecos, numEquipas) {
  var precos = precosColetivas_(textoPrecos);
  var escala = escalaColetivasAplicavel_(precos, numEquipas);
  if (!escala) return '';
  return ESCALAS_COLETIVAS_[escala - 1].label + '-' + precos[escala] + '€';
}

// Mapa nome do torneio (normalizado) → número de equipas possíveis, a
// partir das inscrições atuais: em cada escalão, cada 3 atletas inscritos
// formam 1 equipa; soma-se o total de todos os escalões da prova. Um
// atleta inscrito em 2 escalões conta nos dois.
function equipasPorTorneio_() {
  var mapa = {};
  var sheet = getSheet_(SHEET_INSCRICOES);
  var cols;
  try {
    cols = colunasInscricoes_(sheet);
  } catch (e) {
    return mapa;
  }
  var ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 2) return mapa;
  var contagens = {};
  sheet.getRange(2, 1, ultimaLinha - 1, sheet.getLastColumn()).getValues().forEach(function (row) {
    var torneio = normalizar_(row[cols.torneio - 1]);
    if (!torneio || !String(row[cols.nome - 1] || '').trim()) return;
    String(row[cols.escaloes - 1] || '').split(',').forEach(function (esc) {
      esc = normalizar_(esc);
      if (!esc) return;
      contagens[torneio] = contagens[torneio] || {};
      contagens[torneio][esc] = (contagens[torneio][esc] || 0) + 1;
    });
  });
  Object.keys(contagens).forEach(function (torneio) {
    var total = 0;
    Object.keys(contagens[torneio]).forEach(function (esc) {
      total += Math.floor(contagens[torneio][esc] / ATLETAS_POR_EQUIPA);
    });
    mapa[torneio] = total;
  });
  return mapa;
}

// Mapa nome do torneio (normalizado) → "NIB" (folha "Torneios") — o NIB
// para as transferências desta prova, tal como vem no regulamento.
// Editável na área reservada (ou diretamente na folha).
function nibPorTorneio_() {
  var sheet = getSheet_(SHEET_TORNEIOS);
  var colunaNome = colunaPorCabecalho_(sheet, 'Nome');
  var colunaNib = colunaPorCabecalho_(sheet, 'NIB');
  var mapa = {};
  if (!colunaNome || !colunaNib) return mapa;
  var dados = sheet.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    var nome = normalizar_(dados[i][colunaNome - 1]);
    if (!nome) continue;
    if (dados[i][colunaNib - 1]) mapa[nome] = String(dados[i][colunaNib - 1]);
  }
  return mapa;
}

// Mapa nome do torneio (normalizado) → soma do "Total (€)" de todas as
// inscrições dessa prova (folha "Inscrições") — o valor total que a Ala
// tem de receber/pagar nessa prova. Calculado na hora (não é guardado em
// lado nenhum), a partir das inscrições atuais.
function valorTotalInscricoesPorTorneio_() {
  var sheet = getSheet_(SHEET_INSCRICOES);
  var mapa = {};
  var cols;
  try {
    cols = colunasInscricoes_(sheet);
  } catch (e) {
    return mapa; // folha ainda sem as colunas essenciais — devolve vazio
  }
  var ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 2) return mapa;
  var dados = sheet.getRange(2, 1, ultimaLinha - 1, sheet.getLastColumn()).getValues();
  dados.forEach(function (row) {
    var nomeTorneio = normalizar_(row[cols.torneio - 1]);
    if (!nomeTorneio) return;
    var total = Number(String(row[cols.total - 1] || '0').replace(',', '.')) || 0;
    mapa[nomeTorneio] = (mapa[nomeTorneio] || 0) + total;
  });
  return mapa;
}

// A data limite de pagamento menos 2 dias — '' se ainda não houver data
// definida no regulamento dessa prova.
function prazoInternoPagamento_(dataLimite) {
  if (!(dataLimite instanceof Date)) return '';
  var d = new Date(dataLimite.getTime());
  d.setDate(d.getDate() - 2);
  return d;
}

// Encontra o número da coluna (1-based) de um cabeçalho pelo nome, numa
// folha qualquer — devolve 0 se não existir.
// Primeiro procura o texto exato; se não encontrar, aceita o mesmo
// cabeçalho com diferenças pequenas (espaços a mais, maiúsculas ou
// acentos) — antes, um espaço a mais no cabeçalho fazia o valor não ser
// gravado.
function colunaPorCabecalho_(sheet, nomeCabecalho) {
  var cabecalhos = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0];
  var idx = cabecalhos.indexOf(nomeCabecalho);
  if (idx !== -1) return idx + 1;
  var alvo = normalizar_(nomeCabecalho);
  for (var i = 0; i < cabecalhos.length; i++) {
    if (normalizar_(cabecalhos[i]) === alvo) return i + 1;
  }
  return 0;
}

// Números de coluna (1-based) das colunas da folha "Inscrições" que o
// site usa, encontrados pelo NOME do cabeçalho — nunca pela posição.
// Podes reorganizar as colunas da folha (arrastar para outro sítio,
// acrescentar colunas tuas no meio) que o site continua a funcionar,
// desde que o TEXTO dos cabeçalhos da linha 1 se mantenha igual. As duas
// últimas (prazo/coletivas) são opcionais — devolvem 0 se ainda não
// existirem (folha antiga, antes de correres configurarFolhas).
function colunasInscricoes_(sheet) {
  function obrigatoria(nome) {
    var c = colunaPorCabecalho_(sheet, nome);
    if (!c) {
      throw new Error('Falta a coluna "' + nome + '" na folha "Inscrições" (linha 1). Podes mudar a ORDEM das colunas à vontade, mas não o texto do cabeçalho. Corre configurarFolhas() se apagaste a coluna sem querer.');
    }
    return c;
  }
  return {
    dataHora: obrigatoria('Data/Hora de Inscrição'),
    torneio: obrigatoria('Torneio'),
    nome: obrigatoria('Nome do Atleta'),
    escaloes: obrigatoria('Escalões'),
    precos: obrigatoria('Preços'),
    total: obrigatoria('Total (€)'),
    prazo: colunaPorCabecalho_(sheet, 'Prazo Interno de Pagamento (-2 dias)'),
    coletivas: colunaPorCabecalho_(sheet, 'Valor Coletivas'),
    par: colunaPorCabecalho_(sheet, COLUNA_PAR),
    parMistos: colunaPorCabecalho_(sheet, COLUNA_PAR_MISTOS)
  };
}

// ---------- Provas de pares (distritais e nacionais) ----------
// Numa prova de pares o atleta escreve à mão o nome do seu par: um para
// pares masculinos/femininos e outro para pares mistos. Ficam em duas
// colunas da folha "Inscrições", criadas sozinhas na primeira vez.
var COLUNA_PAR = 'Par';
var COLUNA_PAR_MISTOS = 'Par Mistos';

// Uma prova é de pares se o nome tiver a palavra "pares" (ex.: "ATMP —
// Pares e Pares mistos", "Campeonato Nacional Pares Jovens").
function eProvaPares_(nomeProva) {
  return /\bpares\b/i.test(String(nomeProva || ''));
}

function garantirColunaInscricoes_(sheet, cabecalho) {
  var c = colunaPorCabecalho_(sheet, cabecalho);
  if (c) return c;
  c = sheet.getLastColumn() + 1;
  sheet.getRange(1, c).setValue(cabecalho);
  return c;
}

function limparNomePar_(texto) {
  return String(texto || '').replace(/\s+/g, ' ').trim().slice(0, 100);
}

// Recalcula e grava (como valores, não fórmulas) o prazo interno de
// pagamento e o valor das coletivas de TODAS as inscrições — usada no
// arranque (configurarFolhas), na função de reparação, e sempre que uma
// prova muda estes dados na folha "Torneios".
function recalcularCamposPagamento_() {
  var sheet = getSheet_(SHEET_INSCRICOES);
  var colunaTorneio = colunaPorCabecalho_(sheet, 'Torneio');
  var colunaPrazo = colunaPorCabecalho_(sheet, 'Prazo Interno de Pagamento (-2 dias)');
  var colunaColetivas = colunaPorCabecalho_(sheet, 'Valor Coletivas');
  if (!colunaTorneio || (!colunaPrazo && !colunaColetivas)) return -1; // colunas ainda não existem
  var ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 2) return 0; // colunas existem, mas ainda não há inscrições

  var nomesTorneios = sheet.getRange(2, colunaTorneio, ultimaLinha - 1, 1).getValues();

  if (colunaPrazo) {
    var mapaPagamento = dataLimitePagamentoPorTorneio_();
    var valoresPrazo = nomesTorneios.map(function (linha) {
      return [prazoInternoPagamento_(mapaPagamento[normalizar_(linha[0])])];
    });
    sheet.getRange(2, colunaPrazo, valoresPrazo.length, 1).setValues(valoresPrazo);
  }

  if (colunaColetivas) {
    var mapaColetivas = valorColetivasPorTorneio_();
    var valoresColetivas = nomesTorneios.map(function (linha) {
      return [mapaColetivas[normalizar_(linha[0])] || ''];
    });
    sheet.getRange(2, colunaColetivas, valoresColetivas.length, 1).setValues(valoresColetivas);
  }

  return nomesTorneios.length;
}

// Verifica se a data de "Fecho das Inscrições" de uma prova já passou —
// as inscrições ficam permitidas até ao FIM desse dia (23:59:59), não só
// até à meia-noite. Sem data de fecho definida, nunca expira.
function prazoInscricaoExpirado_(valorFecho) {
  if (!(valorFecho instanceof Date)) return false;
  var limite = new Date(valorFecho.getFullYear(), valorFecho.getMonth(), valorFecho.getDate(), 23, 59, 59, 999);
  return new Date().getTime() > limite.getTime();
}

// Lista de atletas da Ala (folha "Atletas") — sugestões para o campo do
// nome, no site público. Não precisa de chave de admin: é pública, tal
// como a lista de provas.
function getAtletas() {
  var sheet = getSheet_(SHEET_ATLETAS);
  var ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 2) return [];
  return sheet.getRange(2, 1, ultimaLinha - 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); })
    .filter(String);
}

// Lista fixa de escalões (folha "Escaloes") — usada como resposta de
// recurso quando uma prova ainda não tem escalões próprios definidos
// (por exemplo, uma prova adicionada manualmente que o admin ainda não
// editou). Não precisa de chave de admin.
var ESCALOES_FIXOS_CACHE_ = null;
function getEscaloesFixos_() {
  // Lida uma só vez por pedido — antes era relida da folha para cada prova
  // sem escalões próprios, o que tornava a lista de provas lenta.
  if (ESCALOES_FIXOS_CACHE_) return ESCALOES_FIXOS_CACHE_.slice();
  var sheet = getSheet_(SHEET_ESCALOES);
  var ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 2) return [];
  ESCALOES_FIXOS_CACHE_ = sheet.getRange(2, 1, ultimaLinha - 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); })
    .filter(String);
  return ESCALOES_FIXOS_CACHE_.slice();
}

// Os escalões de CADA prova ficam guardados na coluna "Escalão 1" da folha
// Torneios, como texto separado por vírgulas (ex: "Sub-9, Sub-15, Sub-19,
// Seniores") — vêm detetados automaticamente do calendário oficial da
// FPTM ao importar (ver extrairEscaloes_ e adminImportarTeamup). Se essa
// coluna estiver vazia (prova adicionada à mão, ainda não editada), usa-se
// a lista fixa completa como recurso.
function escaloesDoTorneio_(valorColunaEscaloes) {
  var texto = String(valorColunaEscaloes || '').trim();
  if (!texto) return getEscaloesFixos_();
  return texto.split(',').map(function (s) { return s.trim(); }).filter(String);
}

// Deteta os escalões de uma prova a partir do nome e/ou da descrição do
// calendário oficial da FPTM (Teamup) — ex: descrição "Categoria 1250,
// Sub 9, Sub 15, Sub 19 e Seniores" ou nome "Campeonato Nacional
// Individual Sub 9, Sub 13, Sub 17 e Sub 21" dão ambos os escalões certos
// sem precisares de os escrever à mão.
function extrairEscaloes_(texto) {
  texto = String(texto || '');
  // O calendário oficial da FPTM tem, por vezes, gralhas — vistas em
  // torneios reais: letras repetidas ("suub9" em vez de "sub9") e um
  // espaço a meio do número ("sub1 7" em vez de "sub17"). Para a deteção
  // não falhar por causa disso, procura-se numa cópia do texto já
  // corrigida. Esta cópia serve só para procurar padrões, nunca é
  // mostrada a ninguém.
  var textoParaDetetar = texto
    .replace(/([a-zA-Z])\1+/g, '$1') // letras repetidas: "suub9" → "sub9"
    .replace(/(sub[\s-]?\d)\s+(\d\b)/gi, '$1$2'); // número partido: "sub1 7" → "sub17"
  var encontrados = [];
  var regexSub = /sub[\s-]?(\d{1,2})/gi;
  var m;
  while ((m = regexSub.exec(textoParaDetetar)) !== null) {
    encontrados.push('Sub-' + m[1]);
  }
  if (/senior/i.test(textoParaDetetar)) encontrados.push('Seniores');
  if (/veteran/i.test(textoParaDetetar)) encontrados.push('Veteranos');
  var vistos = {};
  return encontrados.filter(function (e) {
    if (vistos[e]) return false;
    vistos[e] = true;
    return true;
  });
}

// Deteta a categoria em pontos da prova (300/500/800/1250/...) a partir da
// descrição do calendário oficial da FPTM (ex: "Categoria 1250"). Devolve
// '' se não encontrar.
function extrairCategoriaPontos_(texto) {
  var m = String(texto || '').match(/categoria\s*(\d{3,4})\b/i);
  return m ? m[1] : '';
}

// Preços por escalão de uma prova, alinhados por POSIÇÃO com os nomes
// devolvidos por escaloesDoTorneio_ (coluna "Preço 1" guarda uma lista
// separada por vírgulas, na mesma ordem dos escalões da coluna "Escalão
// 1", ex: "10,10,15,15,20,20"). Se só houver um valor guardado (provas
// antigas, de antes de existir preço por escalão), esse valor único
// aplica-se a todos os escalões — mantém compatibilidade sem precisar de
// migrar nada.
function precosDoTorneio_(valorColunaPrecos, quantidade) {
  var texto = String(valorColunaPrecos || '').trim();
  var partes = texto
    ? texto.split(',').map(function (s) {
        return Number(String(s).trim().replace('€', '').replace(',', '.')) || 0;
      })
    : [];
  if (partes.length === quantidade) return partes;
  var unico = partes.length ? partes[0] : 0;
  var out = [];
  for (var i = 0; i < quantidade; i++) out.push(unico);
  return out;
}

// ======================= ÁREA PÚBLICA (atletas / pais) =======================

// Lista de torneios/campeonatos atualmente abertos para inscrição,
// ordenados por data. Cada prova mostra só os SEUS escalões (detetados do
// calendário oficial, ou definidos à mão); o preço é o que o admin definiu
// para essa prova em concreto.
function getTorneiosAbertos() {
  var sheet = getSheet_(SHEET_TORNEIOS);
  var data = sheet.getDataRange().getValues();
  var cabecalhosT = data[0] || [];
  var idxColetivas = cabecalhosT.indexOf('Valor Coletivas (por prova)');
  var idxNib = cabecalhosT.indexOf('NIB');
  var mapaTotais = valorTotalInscricoesPorTorneio_();
  var mapaEquipas = equipasPorTorneio_();
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[1]) continue;
    if (!estaAberto_(row[5])) continue;
    var nomesEscaloes = escaloesDoTorneio_(row[6]);
    var precosEscaloes = precosDoTorneio_(row[7], nomesEscaloes.length);
    var escaloes = nomesEscaloes.map(function (nome, idx) { return { nome: nome, preco: precosEscaloes[idx] }; });
    var nomeNormalizado = normalizar_(row[1]);
    out.push({
      id: String(row[0]),
      nome: String(row[1]),
      data: formatarData_(row[2]),
      dataFim: formatarData_(row[9]),
      dataOrdenacao: row[2] instanceof Date ? row[2].getTime() : 0,
      categoria: String(row[3] || ''),
      categoriaPontos: String(row[8] || ''),
      local: String(row[4] || ''),
      escaloes: escaloes,
      treinador: estaAberto_(row[11]),
      fecho: formatarData_(row[12]),
      encerrado: prazoInscricaoExpirado_(row[12]),
      regulamento: String(row[13] || ''),
      valorColetivas: idxColetivas === -1 ? '' : textoColetivasAplicavel_(row[idxColetivas], mapaEquipas[nomeNormalizado]),
      nib: idxNib === -1 ? '' : String(row[idxNib] || ''),
      pares: eProvaPares_(row[1]),
      valorTotalInscricoes: (mapaTotais[nomeNormalizado] || 0).toFixed(2)
    });
  }
  out.sort(function (a, b) { return a.dataOrdenacao - b.dataOrdenacao; });
  return out;
}

// Verifica se já existe uma inscrição deste atleta neste torneio.
// Devolve null se ainda não existir (nova inscrição), ou os dados
// guardados (para o atleta/pai poder corrigir).
function getMinhaInscricao(nomeAtleta, torneioNome) {
  var sheet = getSheet_(SHEET_INSCRICOES);
  var cols = colunasInscricoes_(sheet);
  var data = sheet.getDataRange().getValues();
  var alvoNome = normalizar_(nomeAtleta);
  var alvoTorneio = normalizar_(torneioNome);
  if (!alvoNome || !alvoTorneio) return null;
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (normalizar_(row[cols.nome - 1]) === alvoNome && normalizar_(row[cols.torneio - 1]) === alvoTorneio) {
      return {
        linha: i + 1,
        nome: row[cols.nome - 1],
        torneio: row[cols.torneio - 1],
        escaloes: String(row[cols.escaloes - 1] || '').split(',').map(function (s) { return s.trim(); }).filter(String),
        precos: String(row[cols.precos - 1] || '').split(',').map(function (s) { return s.trim(); }).filter(String),
        total: row[cols.total - 1],
        par: cols.par ? String(row[cols.par - 1] || '') : '',
        parMistos: cols.parMistos ? String(row[cols.parMistos - 1] || '') : ''
      };
    }
  }
  return null;
}

// Grava (nova inscrição) ou atualiza (correção) uma inscrição. Se a
// correção ficar sem nenhum escalão selecionado, em vez de dar erro,
// RETIRA a inscrição existente (apaga a linha da folha "Inscrições") — é
// a forma de o atleta desistir de uma prova em que já estava inscrito.
// Os preços são sempre recalculados no servidor a partir da folha
// "Torneios" — nunca a partir do que o browser envia — para não
// poderem ser alterados a partir do ecrã.
function guardarInscricao(payload) {
  var nomeAtleta = String((payload && payload.nomeAtleta) || '').trim();
  if (!nomeAtleta || nomeAtleta.indexOf(' ') === -1) {
    throw new Error('Indica o nome completo do atleta (nome e apelido).');
  }

  // O nome tem de ser um dos nomes da folha "Atletas" — não se pode
  // inscrever ninguém que não esteja nessa lista (evita nomes escritos de
  // forma diferente de cada vez, ou atletas que não são da Ala).
  var alvoNome = normalizar_(nomeAtleta);
  var estaNaLista = getAtletas().some(function (nome) { return normalizar_(nome) === alvoNome; });
  if (!estaNaLista) {
    throw new Error('Esse nome não está na lista de atletas da Ala. Escreve o nome tal como aparece nas sugestões, ou pede à Ala para o acrescentar à lista.');
  }

  var torneiosSheet = getSheet_(SHEET_TORNEIOS);
  var torneiosData = torneiosSheet.getDataRange().getValues();
  var torneio = null;
  for (var i = 1; i < torneiosData.length; i++) {
    if (String(torneiosData[i][0]) === String(payload.torneioId)) { torneio = torneiosData[i]; break; }
  }
  if (!torneio) throw new Error('Torneio ou campeonato não encontrado.');
  if (!estaAberto_(torneio[5])) throw new Error('As inscrições para esta prova não estão abertas.');
  if (prazoInscricaoExpirado_(torneio[12])) throw new Error('O prazo de inscrição para esta prova já terminou.');

  var nomeTorneio = String(torneio[1]);
  var inscricoesSheet = getSheet_(SHEET_INSCRICOES);
  var existente = getMinhaInscricao(nomeAtleta, nomeTorneio);

  var selecionados = (payload.escaloesSelecionados || []).slice(0, MAX_ESCALOES_POR_TORNEIO);

  // Provas de pares: é obrigatório escrever o nome de pelo menos um par.
  var provaPares = eProvaPares_(nomeTorneio);
  var par = provaPares ? limparNomePar_(payload.par) : '';
  var parMistos = provaPares ? limparNomePar_(payload.parMistos) : '';
  if (provaPares && selecionados.length > 0 && !par && !parMistos) {
    throw new Error('Nesta prova de pares, escreve o nome do teu par (pares masculinos/femininos, pares mistos, ou os dois).');
  }

  // Sem escalões selecionados: só faz sentido se já havia uma inscrição
  // (o atleta está a desistir) — nesse caso a linha sai mesmo da folha.
  // Sem inscrição prévia, continua a ser obrigatório escolher um escalão.
  if (selecionados.length === 0) {
    if (!existente) throw new Error('Escolhe pelo menos um escalão.');
    var lockRetirar = LockService.getScriptLock();
    lockRetirar.waitLock(10000);
    try {
      inscricoesSheet.deleteRow(existente.linha);
      recalcularCamposPagamento_(); // menos um atleta pode mudar as equipas possíveis
    } finally {
      lockRetirar.releaseLock();
    }
    return {
      atualizado: true,
      removido: true,
      nome: nomeAtleta,
      torneio: nomeTorneio,
      escaloes: [],
      precos: [],
      total: '0.00'
    };
  }

  var nomesEscaloesTorneio = escaloesDoTorneio_(torneio[6]);
  var precosEscaloesTorneio = precosDoTorneio_(torneio[7], nomesEscaloesTorneio.length);
  var escaloesDisponiveis = nomesEscaloesTorneio.map(function (nome, idx) { return { nome: nome, preco: precosEscaloesTorneio[idx] }; });

  var escaloesFinais = [];
  var precosFinais = [];
  var total = 0;
  selecionados.forEach(function (nomeEsc) {
    var encontrado = escaloesDisponiveis.filter(function (e) { return e.nome === nomeEsc; })[0];
    if (!encontrado) throw new Error('Escalão inválido para esta prova: ' + nomeEsc);
    escaloesFinais.push(encontrado.nome);
    precosFinais.push(encontrado.preco.toFixed(2) + '€');
    total += encontrado.preco;
  });

  // Cada campo é escrito na SUA coluna (pelo nome do cabeçalho), nunca
  // num bloco fixo de colunas — assim, colunas que a Ala tenha acrescentado
  // ou movido à mão na folha (ex: "Pago", "Inscrição") nunca são apagadas
  // nem confundidas com as do site.
  var cols = colunasInscricoes_(inscricoesSheet);

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var linhaEscrita;
    if (existente) {
      linhaEscrita = existente.linha;
    } else {
      linhaEscrita = inscricoesSheet.getLastRow() + 1;
      if (linhaEscrita > inscricoesSheet.getMaxRows()) {
        inscricoesSheet.insertRowsAfter(inscricoesSheet.getMaxRows(), linhaEscrita - inscricoesSheet.getMaxRows());
      }
    }

    inscricoesSheet.getRange(linhaEscrita, cols.dataHora).setValue(new Date());
    inscricoesSheet.getRange(linhaEscrita, cols.torneio).setValue(nomeTorneio);
    inscricoesSheet.getRange(linhaEscrita, cols.nome).setValue(nomeAtleta);
    inscricoesSheet.getRange(linhaEscrita, cols.escaloes).setValue(escaloesFinais.join(', '));
    inscricoesSheet.getRange(linhaEscrita, cols.precos).setValue(precosFinais.join(', '));
    inscricoesSheet.getRange(linhaEscrita, cols.total).setValue(total.toFixed(2));
    if (provaPares) {
      inscricoesSheet.getRange(linhaEscrita, garantirColunaInscricoes_(inscricoesSheet, COLUNA_PAR)).setValue(par);
      inscricoesSheet.getRange(linhaEscrita, garantirColunaInscricoes_(inscricoesSheet, COLUNA_PAR_MISTOS)).setValue(parMistos);
    }

    if (!existente) {
      estenderFormulasInscricao_(linhaEscrita);
      ordenarInscricoesPorTorneio_(); // mantém a folha sempre pela data do torneio
      linhaEscrita = getMinhaInscricao(nomeAtleta, nomeTorneio).linha; // a ordenação pode ter movido a linha
    }

    // "Prazo Interno de Pagamento (-2 dias)" e "Valor Coletivas" não são
    // fórmulas — o servidor calcula-os e grava-os sempre que a inscrição é
    // gravada, a partir dos dados dessa prova na folha "Torneios".
    // Recalcula TODAS as linhas, não só esta: uma inscrição nova ou
    // corrigida pode mudar o número de equipas possíveis da prova, e com
    // isso o valor das coletivas dos outros atletas da mesma prova.
    recalcularCamposPagamento_();
  } finally {
    lock.releaseLock();
  }

  return {
    atualizado: !!existente,
    nome: nomeAtleta,
    torneio: nomeTorneio,
    escaloes: escaloesFinais,
    precos: precosFinais,
    total: total.toFixed(2)
  };
}

// A folha "Inscrições" tem colunas extra à mão, em qualquer posição
// ("Pago", escalões separados, "Inscrição feita", etc.) — em fórmulas,
// dragged para baixo nas linhas já existentes. Quando o site acrescenta
// uma linha nova, precisa de copiar essas fórmulas. Esta função copia, da
// linha anterior para a linha nova, só as CÉLULAS QUE SÃO FÓRMULA (o
// resto — como um "Pago" marcado à mão — fica em branco de propósito,
// porque uma inscrição nova ainda não está paga/confirmada). Percorre
// TODAS as colunas (não só a partir de uma posição fixa), porque as
// colunas da Ala podem estar em qualquer sítio da folha.
function estenderFormulasInscricao_(linha) {
  var sheet = getSheet_(SHEET_INSCRICOES);
  if (linha < 3) return; // não há linha anterior para copiar
  var ultimaColuna = sheet.getLastColumn();
  for (var coluna = 1; coluna <= ultimaColuna; coluna++) {
    var celulaOrigem = sheet.getRange(linha - 1, coluna);
    if (!celulaOrigem.getFormula()) continue;
    celulaOrigem.copyTo(sheet.getRange(linha, coluna));
  }
}

// Ordena as inscrições pela DATA DO TORNEIO (não pelo nome) — a data de
// cada prova vem da folha "Torneios" — e, dentro do mesmo torneio, por
// nome do atleta. Assim a Ala vê as inscrições na mesma ordem em que as
// provas vão acontecer, para saber o que tratar primeiro no site da
// FPTM. Corre automaticamente sempre que entra uma inscrição nova (ver
// guardarInscricao) e também pode ser pedida à mão (botão "Ordenar por
// torneio", para o caso de teres corrigido nomes ou datas depois).
function ordenarInscricoesPorTorneio_() {
  // Mapa nome do torneio → data de início, a partir da folha "Torneios".
  var torneiosData = getSheet_(SHEET_TORNEIOS).getDataRange().getValues();
  var dataPorTorneio = {};
  for (var i = 1; i < torneiosData.length; i++) {
    var nome = normalizar_(torneiosData[i][1]);
    if (!nome) continue;
    if (torneiosData[i][2] instanceof Date) dataPorTorneio[nome] = torneiosData[i][2];
  }
  // Torneios já apagados da folha "Torneios" (sem data conhecida) vão
  // para o fim, em vez de baralhar a ordem dos que têm data.
  var dataDesconhecida = new Date(9999, 0, 1);

  var sheet = getSheet_(SHEET_INSCRICOES);
  var cols = colunasInscricoes_(sheet);
  var ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 3) return true; // 0 ou 1 inscrição — nada para ordenar
  var ultimaColuna = sheet.getLastColumn();
  var colunaAuxiliar = ultimaColuna + 1;

  // Coluna auxiliar temporária, só para ordenar — escreve-se e apaga-se
  // a seguir, nunca fica visível na folha.
  var nomesTorneios = sheet.getRange(2, cols.torneio, ultimaLinha - 1, 1).getValues();
  var datasAuxiliares = nomesTorneios.map(function (linha) {
    var data = dataPorTorneio[normalizar_(linha[0])];
    return [data instanceof Date ? data : dataDesconhecida];
  });
  sheet.getRange(2, colunaAuxiliar, ultimaLinha - 1, 1).setValues(datasAuxiliares);

  sheet.getRange(2, 1, ultimaLinha - 1, colunaAuxiliar).sort([
    { column: colunaAuxiliar, ascending: true }, // data do torneio
    { column: cols.nome, ascending: true } // nome do atleta, dentro do mesmo torneio
  ]);

  sheet.getRange(2, colunaAuxiliar, ultimaLinha - 1, 1).clearContent();
  return true;
}

// Botão "Ordenar por torneio" na área reservada — chama a mesma
// ordenação automática, para o caso de teres corrigido nomes/datas
// depois e quereres forçar a reordenação na hora.
function adminOrdenarInscricoes(key) {
  checarAdmin_(key);
  return ordenarInscricoesPorTorneio_();
}

// Lista de atletas inscritos numa prova (pelo NOME da prova) — pública,
// sem chave de admin, usada pelo dropdown "Consultar inscritos por
// prova" na aba "Inscrição". Cada atleta vem com os seus escalões.
function getInscritosPorTorneio(nomeTorneio) {
  var alvo = normalizar_(nomeTorneio);
  if (!alvo) return [];
  var sheet = getSheet_(SHEET_INSCRICOES);
  var cols;
  try {
    cols = colunasInscricoes_(sheet);
  } catch (e) {
    return [];
  }
  var ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 2) return [];
  var dados = sheet.getRange(2, 1, ultimaLinha - 1, sheet.getLastColumn()).getValues();
  var out = [];
  dados.forEach(function (row) {
    if (normalizar_(row[cols.torneio - 1]) !== alvo) return;
    var nome = String(row[cols.nome - 1] || '').trim();
    if (!nome) return;
    out.push({
      nome: nome,
      escaloes: String(row[cols.escaloes - 1] || '').trim(),
      par: cols.par ? String(row[cols.par - 1] || '').trim() : '',
      parMistos: cols.parMistos ? String(row[cols.parMistos - 1] || '').trim() : ''
    });
  });
  out.sort(function (a, b) { return a.nome.localeCompare(b.nome, 'pt'); });
  return out;
}

// Devolve TODAS as inscrições de um atleta, em todos os torneios/campeonatos
// (ao contrário de getMinhaInscricao, que procura só numa prova específica).
// Usado pela área pública "As minhas inscrições", para o atleta ou
// encarregado de educação poder consultar, sem chave de admin, em que
// provas já está inscrito.
function getInscricoesPorNome(nomeAtleta) {
  var alvo = normalizar_(nomeAtleta);
  if (!alvo) return [];

  // Mapa nome do torneio → data de início/fim, a partir da folha "Torneios",
  // para mostrar quando é a prova (não só quando o atleta se inscreveu).
  var torneiosData = getSheet_(SHEET_TORNEIOS).getDataRange().getValues();
  var datasPorTorneio = {};
  for (var t = 1; t < torneiosData.length; t++) {
    var nomeT = normalizar_(torneiosData[t][1]);
    if (!nomeT) continue;
    datasPorTorneio[nomeT] = {
      data: torneiosData[t][2] instanceof Date ? torneiosData[t][2] : null,
      dataFim: torneiosData[t][9] instanceof Date ? torneiosData[t][9] : null,
      treinador: estaAberto_(torneiosData[t][11]),
      fecho: torneiosData[t][12] instanceof Date ? torneiosData[t][12] : null,
      encerrado: prazoInscricaoExpirado_(torneiosData[t][12]),
      regulamento: String(torneiosData[t][13] || '')
    };
  }

  var sheet = getSheet_(SHEET_INSCRICOES);
  var cols = colunasInscricoes_(sheet);
  var data = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[cols.nome - 1]) continue;
    if (normalizar_(row[cols.nome - 1]) !== alvo) continue;
    var datasTorneio = datasPorTorneio[normalizar_(row[cols.torneio - 1])] || {};
    out.push({
      nome: String(row[cols.nome - 1]),
      torneio: String(row[cols.torneio - 1]),
      dataTorneio: formatarData_(datasTorneio.data),
      dataFimTorneio: formatarData_(datasTorneio.dataFim),
      dataOrdenacao: datasTorneio.data instanceof Date ? datasTorneio.data.getTime() : Infinity,
      treinador: !!datasTorneio.treinador,
      fecho: formatarData_(datasTorneio.fecho),
      encerrado: !!datasTorneio.encerrado,
      regulamento: String(datasTorneio.regulamento || ''),
      escaloes: String(row[cols.escaloes - 1] || '').split(',').map(function (s) { return s.trim(); }).filter(String),
      precos: String(row[cols.precos - 1] || '').split(',').map(function (s) { return s.trim(); }).filter(String),
      total: row[cols.total - 1],
      par: cols.par ? String(row[cols.par - 1] || '') : '',
      parMistos: cols.parMistos ? String(row[cols.parMistos - 1] || '') : '',
      timestamp: row[cols.dataHora - 1] instanceof Date ? Utilities.formatDate(row[cols.dataHora - 1], 'Europe/Lisbon', 'dd/MM/yyyy HH:mm') : String(row[cols.dataHora - 1])
    });
  }
  // A prova mais próxima primeiro
  out.sort(function (a, b) { return a.dataOrdenacao - b.dataOrdenacao; });
  return out;
}

// ======================= VOTAÇÃO DOS TREINADORES =======================
// Separador "Votação" do site: nos torneios abertos SEM treinador
// atribuído, cada treinador vota Sim ou Não à ida da Ala. É público (sem
// chave) e todos veem quem votou o quê. Os votos ficam na folha
// "Votação", criada sozinha na primeira vez. Quando marcares "Treinador
// atribuído" numa prova, na área reservada, ela sai da votação.

// Treinadores que votam. Para acrescentar ou tirar alguém, altera aqui.
var TREINADORES_VOTACAO = ['Mário Pedro', 'Renato Pinto', 'Camila Gomes', 'Domingos Pinto', 'Nelson Madeira'];
var SHEET_VOTACAO = 'Votação';
var CABECALHOS_VOTACAO = ['Data/Hora', 'Treinador', 'ID da Prova', 'Prova', 'Voto'];

function getFolhaVotacao_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_VOTACAO);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_VOTACAO);
    sheet.appendRow(CABECALHOS_VOTACAO);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function treinadorVotacao_(nome) {
  var alvo = normalizar_(nome);
  for (var i = 0; i < TREINADORES_VOTACAO.length; i++) {
    if (normalizar_(TREINADORES_VOTACAO[i]) === alvo) return TREINADORES_VOTACAO[i];
  }
  return '';
}

// Torneios em votação: sem treinador, que ainda não passaram, e só
// torneios (ficam de fora as provas distritais e os campeonatos nacionais).
function provasEmVotacao_() {
  var dados = getSheet_(SHEET_TORNEIOS).getDataRange().getValues();
  var hoje = new Date();
  hoje.setHours(0, 0, 0, 0);
  var provas = [];
  for (var i = 1; i < dados.length; i++) {
    var row = dados[i];
    if (!row[0] || !row[1]) continue;
    if (estaAberto_(row[11])) continue; // já tem treinador
    if (/distrital|nacional/i.test(String(row[3] || ''))) continue;
    var ultimoDia = row[9] instanceof Date ? row[9] : (row[2] instanceof Date ? row[2] : null);
    if (ultimoDia && ultimoDia.getTime() < hoje.getTime()) continue;
    provas.push({
      id: String(row[0]),
      nome: String(row[1]),
      data: formatarData_(row[2]),
      dataFim: formatarData_(row[9]),
      ordem: row[2] instanceof Date ? row[2].getTime() : 8640000000000000,
      categoria: String(row[3] || ''),
      categoriaPontos: String(row[8] || ''),
      local: String(row[4] || ''),
      fecho: formatarData_(row[12])
    });
  }
  provas.sort(function (a, b) { return a.ordem - b.ordem; });
  return provas;
}

// Dados para o separador "Votação": treinadores e torneios, cada torneio
// com os nomes de quem votou Sim e de quem votou Não.
function getVotacao() {
  var provas = provasEmVotacao_();
  var porProva = {};
  var sheet = getFolhaVotacao_();
  if (sheet.getLastRow() >= 2) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, CABECALHOS_VOTACAO.length).getValues().forEach(function (r) {
      var treinador = treinadorVotacao_(r[1]);
      var id = String(r[2]);
      var voto = normalizar_(r[4]);
      if (!treinador || !id) return;
      porProva[id] = porProva[id] || { sim: [], nao: [] };
      if (voto === 'sim') porProva[id].sim.push(treinador);
      else if (voto === 'nao') porProva[id].nao.push(treinador);
    });
  }
  provas.forEach(function (p) {
    p.sim = (porProva[p.id] && porProva[p.id].sim) || [];
    p.nao = (porProva[p.id] && porProva[p.id].nao) || [];
    delete p.ordem;
  });
  return { treinadores: TREINADORES_VOTACAO, provas: provas };
}

// Grava o voto de um treinador num torneio: 'Sim', 'Não' ou '' (retira o
// voto). Votar outra vez substitui o voto anterior — nunca duplica.
function guardarVoto(nomeTreinador, torneioId, voto) {
  var treinador = treinadorVotacao_(nomeTreinador);
  if (!treinador) throw new Error('Escolhe o teu nome na lista de treinadores.');
  var prova = provasEmVotacao_().filter(function (p) { return p.id === String(torneioId); })[0];
  if (!prova) throw new Error('Este torneio já não está em votação (já tem treinador, já passou ou foi apagado).');
  var v = normalizar_(voto);
  var textoVoto = v === 'sim' ? 'Sim' : (v === 'nao' ? 'Não' : '');

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = getFolhaVotacao_();
    var n = CABECALHOS_VOTACAO.length;
    var existentes = sheet.getLastRow() >= 2 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, n).getValues() : [];
    var finais = existentes.filter(function (r) {
      return !(normalizar_(r[1]) === normalizar_(treinador) && String(r[2]) === prova.id);
    });
    if (textoVoto) finais.push([new Date(), treinador, prova.id, prova.nome, textoVoto]);
    if (existentes.length) sheet.getRange(2, 1, existentes.length, n).clearContent();
    if (finais.length) sheet.getRange(2, 1, finais.length, n).setValues(finais);
  } finally {
    lock.releaseLock();
  }
  return getVotacao();
}

// ======================= ÁREA DE ADMINISTRAÇÃO (chave Ala2026) =======================

function adminLogin(key) {
  return chaveValida_(key);
}

// Função de diagnóstico: corre esta função manualmente no editor Apps
// Script (menu de funções no topo > diagnosticoAdmin > Executar) e vê o
// resultado em "Registo de execução" para confirmar qual é a chave
// realmente ativa neste momento no script.
function diagnosticoAdmin() {
  Logger.log('A chave de administração configurada é: "' + ADMIN_KEY + '"');
  return ADMIN_KEY;
}

function getEscaloesDisponiveis(key) {
  checarAdmin_(key);
  var sheet = getSheet_(SHEET_ESCALOES);
  var ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 2) return [];
  return sheet.getRange(2, 1, ultimaLinha - 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); })
    .filter(String);
}

function adminGetTorneios(key) {
  checarAdmin_(key);
  var sheet = getSheet_(SHEET_TORNEIOS);
  var data = sheet.getDataRange().getValues();
  var colunaColetivasT = colunaPorCabecalho_(sheet, 'Valor Coletivas (por prova)');
  var colunaNib = colunaPorCabecalho_(sheet, 'NIB');
  var mapaTotais = valorTotalInscricoesPorTorneio_();
  var mapaEquipas = equipasPorTorneio_();
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[0] && !row[1]) continue;
    var textoColetivas = colunaColetivasT ? String(row[colunaColetivasT - 1] || '') : '';
    var numEquipas = mapaEquipas[normalizar_(row[1])] || 0;
    out.push({
      linha: i + 1,
      id: String(row[0]),
      nome: String(row[1]),
      dataISO: row[2] instanceof Date ? Utilities.formatDate(row[2], 'Europe/Lisbon', 'yyyy-MM-dd') : '',
      dataFimISO: row[9] instanceof Date ? Utilities.formatDate(row[9], 'Europe/Lisbon', 'yyyy-MM-dd') : '',
      categoria: String(row[3] || ''),
      categoriaPontos: String(row[8] || ''),
      local: String(row[4] || ''),
      aberto: estaAberto_(row[5]),
      escaloes: String(row[6] || ''),
      precos: String(row[7] || ''),
      fonte: String(row[10] || ''),
      treinador: estaAberto_(row[11]),
      fechoISO: row[12] instanceof Date ? Utilities.formatDate(row[12], 'Europe/Lisbon', 'yyyy-MM-dd') : '',
      regulamento: String(row[13] || ''),
      valorColetivas: textoColetivas, // tabela de preços completa
      numEquipas: numEquipas, // equipas possíveis, pelas inscrições atuais
      escalaColetivas: escalaColetivasAplicavel_(precosColetivas_(textoColetivas), numEquipas), // linha que se aplica (0 = nenhuma)
      nib: colunaNib ? String(row[colunaNib - 1] || '') : '',
      valorTotalInscricoes: (mapaTotais[normalizar_(row[1])] || 0).toFixed(2)
    });
  }
  out.sort(function (a, b) { return (a.dataISO || '9999').localeCompare(b.dataISO || '9999'); });
  return out;
}

function adminGuardarTorneio(key, torneio) {
  checarAdmin_(key);
  if (!torneio.nome) throw new Error('O nome do torneio/campeonato é obrigatório.');

  var sheet = getSheet_(SHEET_TORNEIOS);

  // "Valor Coletivas (por prova)" e "NIB" são escritos pelo nome do
  // cabeçalho. Se a coluna das coletivas não existir, avisa ANTES de
  // gravar qualquer coisa — antes o valor era ignorado sem aviso nenhum.
  var colunaColetivasT = colunaPorCabecalho_(sheet, 'Valor Coletivas (por prova)');
  if (!colunaColetivasT && torneio.valorColetivas) {
    throw new Error('Falta a coluna "Valor Coletivas (por prova)" na folha "Torneios" (linha 1). Corre a função configurarFolhas() no editor Apps Script e grava outra vez.');
  }
  var colunaNib = colunaPorCabecalho_(sheet, 'NIB');

  var idTorneio = String(torneio.id || ('T' + new Date().getTime()));
  var linhaValores = [
    idTorneio,
    torneio.nome,
    torneio.dataISO ? new Date(torneio.dataISO + 'T00:00:00') : '',
    torneio.categoria || '',
    torneio.local || '',
    !!torneio.aberto,
    torneio.escaloes || '', // escalões desta prova, separados por vírgula
    torneio.precos || '', // preço de cada escalão, separados por vírgula, na mesma ordem
    torneio.categoriaPontos || '', // categoria em pontos FPTM (300/500/800/1250/...)
    torneio.dataFimISO ? new Date(torneio.dataFimISO + 'T00:00:00') : '', // data de fim
    torneio.fonte || 'Manual',
    !!torneio.treinador, // treinador atribuído a esta prova (sim/não)
    torneio.fechoISO ? new Date(torneio.fechoISO + 'T00:00:00') : '' // fecho das inscrições
  ];

  var numeroLinha = Number(torneio.linha);
  var linhaFinal;
  if (numeroLinha) {
    sheet.getRange(numeroLinha, 1, 1, linhaValores.length).setValues([linhaValores]);
    linhaFinal = numeroLinha;
  } else {
    sheet.appendRow(linhaValores);
    linhaFinal = sheet.getLastRow();
  }

  if (colunaColetivasT) sheet.getRange(linhaFinal, colunaColetivasT).setValue(torneio.valorColetivas || '');
  if (colunaNib) sheet.getRange(linhaFinal, colunaNib).setValue(torneio.nib || '');

  ordenarTorneiosPorData_();

  // Atualiza o prazo interno e o valor das coletivas nas inscrições que
  // já existem (folha "Inscrições") — antes só mudavam quando alguém
  // voltava a gravar a inscrição.
  recalcularCamposPagamento_();

  // Confirmação: volta a ler da folha o que ficou gravado nesta prova
  // (pelo ID, porque a ordenação pode tê-la mudado de linha) e devolve-o,
  // para a página mostrar "Gravado" só com base no que está mesmo na folha.
  SpreadsheetApp.flush();
  var dados = sheet.getDataRange().getValues();
  var linhaGravada = 0;
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][0]) === idTorneio) { linhaGravada = i + 1; break; }
  }
  if (!linhaGravada) throw new Error('A prova não foi encontrada na folha depois de gravar. Atualiza a página e confirma na folha "Torneios".');
  var coletivasGravadas = colunaColetivasT ? String(dados[linhaGravada - 1][colunaColetivasT - 1] || '') : '';
  var numEquipas = equipasPorTorneio_()[normalizar_(torneio.nome)] || 0;

  return {
    id: idTorneio,
    nome: String(torneio.nome),
    linha: linhaGravada,
    valorColetivas: coletivasGravadas,
    numEquipas: numEquipas,
    coletivasAplicavel: textoColetivasAplicavel_(coletivasGravadas, numEquipas),
    hora: Utilities.formatDate(new Date(), 'Europe/Lisbon', 'HH:mm')
  };
}

function adminApagarTorneio(key, linha) {
  checarAdmin_(key);
  getSheet_(SHEET_TORNEIOS).deleteRow(Number(linha));
  return true;
}

// Pasta do Google Drive (da conta que é dona desta Sheet) onde ficam
// guardados os PDFs dos regulamentos — criada automaticamente na primeira
// vez que um regulamento é anexado.
function getPastaRegulamentos_() {
  var nomePasta = 'Regulamentos FPTM — Ala de Gondomar';
  var pastas = DriveApp.getFoldersByName(nomePasta);
  if (pastas.hasNext()) return pastas.next();
  return DriveApp.createFolder(nomePasta);
}

// Anexa (ou substitui) o regulamento em PDF de uma prova. O ficheiro é
// enviado pelo browser em base64 (ver enviarRegulamento no Index.html),
// gravado numa pasta do Google Drive da Ala, partilhado como "qualquer
// pessoa com o link pode ver" e o link fica guardado na folha "Torneios",
// coluna N ("Regulamento"). A prova tem de já estar gravada (ter uma
// linha) antes de se poder anexar o regulamento.
function adminGuardarRegulamento(key, linha, dadosBase64, nomeFicheiro) {
  checarAdmin_(key);
  var numeroLinha = Number(linha);
  if (!numeroLinha) throw new Error('Grava a prova primeiro, depois anexa o regulamento.');
  if (!dadosBase64) throw new Error('Escolhe um ficheiro PDF.');

  nomeFicheiro = String(nomeFicheiro || 'regulamento.pdf').trim() || 'regulamento.pdf';
  if (!/\.pdf$/i.test(nomeFicheiro)) nomeFicheiro += '.pdf';

  var bytes;
  try {
    bytes = Utilities.base64Decode(dadosBase64);
  } catch (e) {
    throw new Error('Não foi possível ler o ficheiro enviado.');
  }

  var blob = Utilities.newBlob(bytes, 'application/pdf', nomeFicheiro);
  var pasta = getPastaRegulamentos_();
  var ficheiro = pasta.createFile(blob);
  ficheiro.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  var url = 'https://drive.google.com/file/d/' + ficheiro.getId() + '/view';

  var sheet = getSheet_(SHEET_TORNEIOS);
  sheet.getRange(numeroLinha, 14).setValue(url); // coluna N = Regulamento

  // Tenta ler o NIB automaticamente do próprio PDF (ver detetarNibRegulamento_).
  // Só escreve se conseguir detetar algo E a coluna NIB ainda estiver vazia —
  // nunca substitui um NIB que já tenhas corrigido/escrito à mão.
  var nibDetetado = '';
  try {
    nibDetetado = detetarNibRegulamento_(blob);
  } catch (e) {
    nibDetetado = '';
  }
  if (nibDetetado) {
    var colunaNib = colunaPorCabecalho_(sheet, 'NIB');
    if (colunaNib) {
      var nibAtual = String(sheet.getRange(numeroLinha, colunaNib).getValue() || '').trim();
      if (!nibAtual) sheet.getRange(numeroLinha, colunaNib).setValue(nibDetetado);
    }
  }

  return { url: url, nomeFicheiro: nomeFicheiro, nibDetetado: nibDetetado };
}

// Lê o texto do PDF do regulamento por OCR (precisa do serviço avançado
// "Drive API" ativado no projeto — Editor Apps Script > Serviços (+) >
// "Drive API"; sem isto devolve sempre '', sem dar erro) e procura, nesse
// texto, um NIB/IBAN português perto da palavra "NIB". É deteção por
// padrão de texto — funciona bem com o formato de tabela "Pagamento /
// Entidade / Banco / NIB" comum nos regulamentos da FPTM, mas pode não
// encontrar nada se o regulamento tiver outro formato; nesse caso o
// campo NIB continua editável à mão na área reservada, sem problema.
function detetarNibRegulamento_(blob) {
  if (typeof Drive === 'undefined') return ''; // serviço avançado não ativado
  var ficheiroTemp;
  try {
    ficheiroTemp = Drive.Files.insert(
      { title: 'OCR temporário (apagar) — ' + new Date().getTime(), mimeType: 'application/vnd.google-apps.document' },
      blob,
      { ocr: true, ocrLanguage: 'pt' }
    );
  } catch (e) {
    return '';
  }
  var nib = '';
  try {
    var texto = DocumentApp.openById(ficheiroTemp.id).getBody().getText();
    nib = extrairNibDeTexto_(texto);
  } catch (e) {
    nib = '';
  } finally {
    try { DriveApp.getFileById(ficheiroTemp.id).setTrashed(true); } catch (e2) { /* ignora */ }
  }
  return nib;
}

function extrairNibDeTexto_(texto) {
  var m = String(texto || '').match(/NIB[^A-Za-z0-9]{0,10}((?:PT)?\d[\d\s]{15,30}\d)/i);
  if (!m) return '';
  var nib = m[1].replace(/\s+/g, ' ').trim();
  if (!/^PT/i.test(nib)) nib = 'PT' + nib;
  return nib;
}

// Remove só o link do regulamento da folha (o PDF fica na pasta do Drive,
// não é apagado — podes apagá-lo à mão lá se quiseres).
function adminApagarRegulamento(key, linha) {
  checarAdmin_(key);
  getSheet_(SHEET_TORNEIOS).getRange(Number(linha), 14).setValue('');
  return true;
}

// Localiza uma linha de torneio pelo nome (aproximado): primeiro tenta
// igualdade exata (sem acentos/maiúsculas), depois tenta correspondência
// parcial. Devolve o índice em `data` (0-based, tal como veio de
// getDataRange().getValues()), ou -1 se não encontrar.
function acharTorneioPorNome_(data, nomeAlvo) {
  var alvo = normalizar_(nomeAlvo);
  if (!alvo) return -1;
  for (var i = 1; i < data.length; i++) {
    if (normalizar_(data[i][1]) === alvo) return i;
  }
  for (var i = 1; i < data.length; i++) {
    var nomeLinha = normalizar_(data[i][1]);
    if (nomeLinha && (nomeLinha.indexOf(alvo) !== -1 || alvo.indexOf(nomeLinha) !== -1)) return i;
  }
  return -1;
}

// Atualiza o preço de várias provas de uma vez, a partir de texto colado
// pelo admin — uma linha por prova, formato "Nome do torneio: preço"
// (ex: "Open D'Ouro: 10€"). Este preço único aplica-se a TODOS os
// escalões dessa prova; para preços diferentes por escalão, usa os
// campos individuais no cartão da prova, na área reservada.
function adminAtualizarPrecos(key, texto) {
  checarAdmin_(key);
  var sheet = getSheet_(SHEET_TORNEIOS);
  var data = sheet.getDataRange().getValues();
  var linhas = String(texto || '').split('\n');
  var atualizados = [];
  var naoEncontrados = [];

  linhas.forEach(function (linhaTexto) {
    linhaTexto = linhaTexto.trim();
    if (!linhaTexto) return;

    var posDoisPontos = linhaTexto.lastIndexOf(':');
    if (posDoisPontos === -1) { naoEncontrados.push(linhaTexto + ' (falta o ":")'); return; }

    var nome = linhaTexto.slice(0, posDoisPontos).trim();
    var precoTexto = linhaTexto.slice(posDoisPontos + 1).trim().replace('€', '').replace(',', '.').trim();
    var preco = Number(precoTexto);

    if (!nome || precoTexto === '' || isNaN(preco)) { naoEncontrados.push(linhaTexto + ' (formato inválido — usa "Nome: preço")'); return; }

    var indice = acharTorneioPorNome_(data, nome);
    if (indice === -1) { naoEncontrados.push(nome + ' (prova não encontrada)'); return; }

    sheet.getRange(indice + 1, 8).setValue(preco); // coluna H = Preço 1
    atualizados.push(data[indice][1] + ' → ' + preco.toFixed(2) + '€');
  });

  return { atualizados: atualizados, naoEncontrados: naoEncontrados };
}

function adminGetInscricoes(key) {
  checarAdmin_(key);
  var sheet = getSheet_(SHEET_INSCRICOES);
  var cols = colunasInscricoes_(sheet);
  var data = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[cols.nome - 1]) continue;
    out.push({
      linha: i + 1,
      timestamp: row[cols.dataHora - 1] instanceof Date ? Utilities.formatDate(row[cols.dataHora - 1], 'Europe/Lisbon', 'dd/MM/yyyy HH:mm') : String(row[cols.dataHora - 1]),
      nome: row[cols.nome - 1],
      torneio: row[cols.torneio - 1],
      escaloes: row[cols.escaloes - 1],
      precos: row[cols.precos - 1],
      total: row[cols.total - 1],
      par: cols.par ? String(row[cols.par - 1] || '') : '',
      parMistos: cols.parMistos ? String(row[cols.parMistos - 1] || '') : ''
    });
  }
  return out;
}

// Corre UMA vez, à mão, no editor Apps Script (escolhe
// acrescentarTorneioMachico e clica Executar). Acrescenta à folha
// "Torneios" o 8.º Torneio "Município de Machico/Duarte Spínola" se ainda
// lá não estiver. Entra FECHADO: define os escalões e os preços na área
// reservada e marca "Aberta para inscrições" para aparecer no site.
// Sem treinador, entra também na votação dos treinadores.
function acrescentarTorneioMachico() {
  var nome = '8.º Torneio "Município de Machico/Duarte Spínola"';
  var sheet = getSheet_(SHEET_TORNEIOS);
  var dados = sheet.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    if (/machico/i.test(String(dados[i][1]))) {
      return 'Já existe na linha ' + (i + 1) + ': "' + dados[i][1] + '" (aberta: ' + (estaAberto_(dados[i][5]) ? 'sim' : 'não') +
        ', treinador: ' + (estaAberto_(dados[i][11]) ? 'sim' : 'não') + '). Não acrescentei outra.';
    }
  }
  sheet.appendRow([
    'T' + Utilities.getUuid().slice(0, 8),
    nome,
    new Date(2027, 0, 23),
    'Torneio Aberto',
    'Pavilhão Gimnodesportivo do Caniço',
    false,
    '', '',
    '800',
    new Date(2027, 0, 24),
    'Manual',
    false,
    ''
  ]);
  ordenarTorneiosPorData_();
  return 'Acrescentado: ' + nome + ' (23–24/01/2027). Está fechado: define escalões e preços na área reservada e abre-o.';
}

// Retira (apaga) uma inscrição — para quando um atleta desiste de uma
// prova em que já se tinha inscrito. Apaga a linha toda, incluindo as
// colunas extra que a Ala acrescentou à mão (Pago, Inscrição feita,
// etc.) — não há como recuperar depois de apagar.
function adminApagarInscricao(key, linha) {
  checarAdmin_(key);
  getSheet_(SHEET_INSCRICOES).deleteRow(Number(linha));
  recalcularCamposPagamento_(); // menos um atleta pode mudar as equipas possíveis
  return true;
}

// Vai buscar as provas novas ("Torneios Abertos" e "Provas FPTM Nacionais")
// ao calendário oficial da FPTM e acrescenta-as à folha "Torneios" como
// fechadas (por definir preço/abertura manualmente a seguir). Os escalões
// de cada prova são detetados automaticamente a partir do nome e da
// descrição do próprio calendário oficial — não é preciso escrevê-los à
// mão (o admin pode sempre corrigir depois, se algum vier errado ou em
// falta).
// Provas Individuais do Calendário Provisório de Provas Distritais da
// Associação de Ténis de Mesa do Porto (ATMP), época 2026/2027 (versão
// de 15-09-2026). As datas "A indicar" ficam em branco na folha — o admin
// preenche-as na área reservada quando a ATMP as divulgar.
var PROVAS_ATMP_INDIVIDUAIS = [
  { id: 'ATMP-2026-27-IND-1', nome: 'ATMP — Individuais S11, S15 e Sub-19', inicio: '2026-11-07', fim: '2026-11-08', local: 'Novelas', fecho: '2026-10-25', escaloes: 'Sub-11, Sub-15, Sub-19' },
  { id: 'ATMP-2026-27-IND-2', nome: 'ATMP — Individuais S13 e S17', inicio: '2026-11-22', fim: '', local: 'CAR - VN Gaia', fecho: '2026-11-08', escaloes: 'Sub-13, Sub-17' },
  { id: 'ATMP-2026-27-IND-3', nome: 'ATMP — Individuais S9', inicio: '2027-01-16', fim: '', local: 'Casa da Juventude - Guilhabreu', fecho: '2027-01-03', escaloes: 'Sub-9' },
  { id: 'ATMP-2026-27-IND-4', nome: 'ATMP — Individuais Seniores', inicio: '2027-02-06', fim: '', local: 'Paredes', fecho: '2027-01-24', escaloes: 'Seniores' },
  { id: 'ATMP-2026-27-IND-5', nome: 'ATMP — Individuais Veteranos', inicio: '2027-02-07', fim: '', local: 'Paredes', fecho: '2027-01-24', escaloes: 'Veteranos' },
  { id: 'ATMP-2026-27-IND-6', nome: 'ATMP — Torneio Cidade do Porto S9, S13, S15, S17', inicio: '2027-02-20', fim: '2027-02-21', local: 'Porto', fecho: '', escaloes: 'Sub-9, Sub-13, Sub-15, Sub-17' },
  { id: 'ATMP-2026-27-IND-7', nome: 'ATMP — Pares e Pares mistos (todas as classes)', inicio: '', fim: '', local: 'Póvoa do Varzim', fecho: '', escaloes: '' }
];

// Acrescenta à folha "Torneios" as Provas Individuais da ATMP que ainda lá
// não estejam (pelo identificador na coluna "Fonte" — nunca duplica, nem
// mexe nas que já importaste). Ficam como fechadas, por definir preço /
// abertura, tal como as provas importadas da FPTM.
function adminImportarATMP(key) {
  checarAdmin_(key);
  var sheet = getSheet_(SHEET_TORNEIOS);
  var dadosAtuais = sheet.getDataRange().getValues();
  var fontesExistentes = dadosAtuais.slice(1).map(function (r) { return String(r[10]); });

  function data_(iso) { return iso ? new Date(iso + 'T00:00:00') : ''; }

  var novos = [];
  PROVAS_ATMP_INDIVIDUAIS.forEach(function (p) {
    if (fontesExistentes.indexOf(p.id) !== -1) return;
    novos.push([
      'T' + Utilities.getUuid().slice(0, 8),
      p.nome,
      data_(p.inicio),
      'Prova Distrital',
      p.local,
      false,
      p.escaloes, '',
      '',
      data_(p.fim),
      p.id,
      false,
      data_(p.fecho)
    ]);
  });

  novos.forEach(function (linha) { sheet.appendRow(linha); });
  ordenarTorneiosPorData_();
  return { importados: novos.length, jaExistiam: PROVAS_ATMP_INDIVIDUAIS.length - novos.length };
}

function adminImportarTeamup(key) {
  checarAdmin_(key);
  var sheet = getSheet_(SHEET_TORNEIOS);
  var dadosAtuais = sheet.getDataRange().getValues();
  var fontesExistentes = dadosAtuais.slice(1).map(function (r) { return String(r[10]); });

  var novos = [];
  var hoje = new Date();
  hoje.setHours(0, 0, 0, 0);

  FEEDS_TEAMUP.forEach(function (feed) {
    var texto;
    try {
      var resp = UrlFetchApp.fetch(feed.url, { muteHttpExceptions: true });
      if (resp.getResponseCode() !== 200) return;
      texto = resp.getContentText();
    } catch (e) {
      return; // se um feed falhar, continua com o outro
    }

    parseICS_(texto).forEach(function (ev) {
      if (!ev.titulo) return;
      if (ev.uid && fontesExistentes.indexOf(ev.uid) !== -1) return; // já importado antes
      if (ev.inicio && ev.inicio < hoje) return; // já passou

      var textoEvento = ev.titulo + ' ' + (ev.descricao || '');
      var escaloesDetetados = extrairEscaloes_(textoEvento).join(', ');
      var categoriaPontosDetetada = extrairCategoriaPontos_(textoEvento);

      novos.push([
        'T' + Utilities.getUuid().slice(0, 8),
        ev.titulo,
        ev.inicio || '',
        feed.categoria,
        ev.local || '',
        false,
        escaloesDetetados, '',
        categoriaPontosDetetada,
        ev.fim || '',
        ev.uid || ''
      ]);
    });
  });

  novos.forEach(function (linha) { sheet.appendRow(linha); });
  ordenarTorneiosPorData_();

  return { importados: novos.length };
}

// Ordena as linhas da folha "Torneios" pela data de início (coluna C), da
// mais próxima para a mais distante — corre sempre a seguir a importar
// ou a guardar uma prova, para a folha (a que se vê diretamente no
// Google Sheets) ficar sempre organizada por data, sem ser preciso
// ordenar à mão.
function ordenarTorneiosPorData_() {
  var sheet = getSheet_(SHEET_TORNEIOS);
  var ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 3) return; // 0 ou 1 prova — nada para ordenar
  var ultimaColuna = sheet.getLastColumn();

  // O painel de consulta rápida ("Consultar inscritos", normalmente em
  // R/S) nunca pode ser baralhado. Antes, a ordenação ia só até à coluna
  // NIB: se "Valor Coletivas (por prova)" ou outra coluna do site estivesse
  // à direita do painel, ficava de fora e o valor passava para outra prova
  // ao ordenar. Agora todas as colunas da folha acompanham a sua prova,
  // exceto as duas colunas do painel.
  var cabecalhos = sheet.getRange(1, 1, 1, ultimaColuna).getValues()[0];
  var colunaPainel = 0;
  for (var c = 0; c < cabecalhos.length; c++) {
    if (/^consultar inscritos/i.test(String(cabecalhos[c]).trim())) { colunaPainel = c + 1; break; }
  }
  if (!colunaPainel) {
    sheet.getRange(2, 1, ultimaLinha - 1, ultimaColuna).sort({ column: 3, ascending: true });
    return;
  }

  // Ordena em memória e regrava todas as colunas exceto as do painel.
  var bloco = sheet.getRange(2, 1, ultimaLinha - 1, ultimaColuna);
  var valores = bloco.getValues();
  var formulas = bloco.getFormulas();
  var ordem = valores.map(function (_, i) { return i; });
  function chave(i) {
    var d = valores[i][2];
    if (!(d instanceof Date)) return Number.MAX_VALUE; // sem data: vai para o fim
    return d.getTime();
  }
  ordem.sort(function (a, b) { return (chave(a) - chave(b)) || (a - b); });
  if (ordem.every(function (v, i) { return v === i; })) return; // já está por ordem

  for (var col = 1; col <= ultimaColuna; col++) {
    if (col === colunaPainel || col === colunaPainel + 1) continue;
    var coluna = ordem.map(function (i) {
      return [formulas[i][col - 1] ? formulas[i][col - 1] : valores[i][col - 1]];
    });
    sheet.getRange(2, col, coluna.length, 1).setValues(coluna);
  }
}

// Ordena manualmente (botão "Ordenar por data" na área reservada) — útil
// depois de correções em lote, embora normalmente não seja preciso, já
// que importar ou guardar uma prova já ordena sozinho.
function adminOrdenarTorneios(key) {
  checarAdmin_(key);
  ordenarTorneiosPorData_();
  return true;
}

// Volta a ler o calendário oficial da FPTM e preenche escalões, categoria
// em pontos e data de fim nas provas QUE JÁ ESTÃO na folha (importadas
// antes desta deteção automática existir, ou de antes de cada um destes
// dados ter passado a ser detetado), sem tocar em nada que o admin já
// tenha corrigido à mão (só preenche onde a célula estiver vazia).
function adminRedetetarEscaloes(key) {
  checarAdmin_(key);
  var sheet = getSheet_(SHEET_TORNEIOS);
  var data = sheet.getDataRange().getValues();

  // Mapa UID/nome → dados detetados, a partir dos dois feeds.
  var dadosPorUid = {};
  var dadosPorNome = {};
  FEEDS_TEAMUP.forEach(function (feed) {
    var texto;
    try {
      var resp = UrlFetchApp.fetch(feed.url, { muteHttpExceptions: true });
      if (resp.getResponseCode() !== 200) return;
      texto = resp.getContentText();
    } catch (e) {
      return;
    }
    parseICS_(texto).forEach(function (ev) {
      if (!ev.titulo) return;
      var textoEvento = ev.titulo + ' ' + (ev.descricao || '');
      var info = {
        escaloes: extrairEscaloes_(textoEvento).join(', '),
        categoriaPontos: extrairCategoriaPontos_(textoEvento),
        fim: ev.fim || ''
      };
      if (ev.uid) dadosPorUid[ev.uid] = info;
      dadosPorNome[normalizar_(ev.titulo)] = info;
    });
  });

  var atualizadas = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[1]) continue;

    var fonte = String(row[10] || '');
    var info = dadosPorUid[fonte] || dadosPorNome[normalizar_(row[1])];
    if (!info) continue;

    var mudou = [];
    if (!String(row[6] || '').trim() && info.escaloes) {
      sheet.getRange(i + 1, 7).setValue(info.escaloes); // coluna G
      mudou.push('escalões');
    }
    if (!String(row[8] || '').trim() && info.categoriaPontos) {
      sheet.getRange(i + 1, 9).setValue(info.categoriaPontos); // coluna I
      mudou.push('categoria');
    }
    if (!row[9] && info.fim) {
      sheet.getRange(i + 1, 10).setValue(info.fim); // coluna J
      mudou.push('data de fim');
    }
    if (mudou.length) atualizadas.push(row[1] + ' → ' + mudou.join(', '));
  }

  return { atualizadas: atualizadas };
}

// Parser simples de ficheiros iCalendar (RFC 5545): desdobra linhas
// contínuas e extrai os campos relevantes de cada VEVENT.
function parseICS_(texto) {
  var linhasCru = texto.replace(/\r\n/g, '\n').split('\n');
  var linhas = [];
  linhasCru.forEach(function (linha) {
    if ((linha.charAt(0) === ' ' || linha.charAt(0) === '\t') && linhas.length) {
      linhas[linhas.length - 1] += linha.slice(1);
    } else {
      linhas.push(linha);
    }
  });

  var desescapar = function (v) {
    return v.replace(/\\n/gi, ' ').replace(/\\,/g, ',').replace(/\\;/g, ';').replace(/\\\\/g, '\\');
  };

  var eventos = [];
  var atual = null;
  linhas.forEach(function (linha) {
    if (linha === 'BEGIN:VEVENT') { atual = {}; return; }
    if (linha === 'END:VEVENT') { if (atual) eventos.push(atual); atual = null; return; }
    if (!atual) return;

    var idx = linha.indexOf(':');
    if (idx === -1) return;
    var chave = linha.slice(0, idx);
    var valor = linha.slice(idx + 1);
    var chaveBase = chave.split(';')[0];

    if (chaveBase === 'SUMMARY') atual.titulo = desescapar(valor);
    else if (chaveBase === 'LOCATION') atual.local = desescapar(valor);
    else if (chaveBase === 'DESCRIPTION') atual.descricao = desescapar(valor);
    else if (chaveBase === 'UID') atual.uid = valor;
    else if (chaveBase === 'DTSTART') atual.inicio = parseDataICS_(valor);
    else if (chaveBase === 'DTEND') {
      // No calendário da FPTM (eventos de dia inteiro) o DTEND é exclusivo
      // — representa o dia SEGUINTE ao último dia da prova — por isso
      // subtraímos um dia para obter a data de fim real a mostrar.
      var fim = parseDataICS_(valor);
      if (fim) fim.setDate(fim.getDate() - 1);
      atual.fim = fim;
    }
  });
  return eventos;
}

function parseDataICS_(valor) {
  var m = valor.match(/^(\d{4})(\d{2})(\d{2})/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}
