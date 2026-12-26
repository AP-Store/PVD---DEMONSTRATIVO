var NOME_ABA_MESAS = 'Mesas';
var NOME_ABA_PRODUTOS = 'Produtos';
var NOME_ABA_VENDAS = 'Vendas';
var NOME_ABA_FIADO = 'Fiado';
var NOME_ABA_USUARIOS = 'Usuarios';
var NOME_ABA_ESTOQUE_MOV = 'EstoqueMov';
var NOME_ABA_CLIENTES = 'Clientes';
var NOME_ABA_ACESSOS_DEMO = 'AcessosDemo';
var NOME_ABA_CAIXA_SESSOES = 'CaixaSessoes';
var NOME_ABA_CAIXA_MOV = 'CaixaMov';

var TOTAL_MESAS_SISTEMA = 20;
var LOGO_FILE_ID = 'false';

// Desativado temporariamente para liberar acesso sem ?cliente=CODIGO
var CONTROLE_LINK_DEMO_ATIVO = false;

// Desativado temporariamente para liberar login/operacoes sem bloqueio de teste
var CONTROLE_TESTE_ATIVO = false;

// Controle de abertura/fechamento de caixa para operacoes financeiras (CAIXA / ADM)
var CONTROLE_CAIXA_ATIVO = true;
var PERFIS_EXIGEM_CAIXA = { 'CAIXA': true, 'ADM': true };

// Isencao permanente de bloqueio de teste para a AP Store (link demo e/ou logins)
var CODIGOS_DEMO_ISENTOS_TESTE = { 'apstore': true };
var LOGINS_ISENTOS_TESTE = { 'apstore': true };

var EMPRESA_TESTE_NOME = 'AP Store - Desenvolvimento de Sistema';
var EMPRESA_TESTE_WHATS_EXIBICAO = '83 986394999';
var EMPRESA_TESTE_WHATS_URL = 'https://wa.me/5583986394999';
var DIAS_TESTE_PADRAO = 7;

function normalizarPrecoMoeda_(valor) {
  if (typeof valor === 'number') {
    return isNaN(valor) ? 0 : Number(valor.toFixed(2));
  }
  var texto = String(valor === null || valor === undefined ? '' : valor).trim();
  if (!texto) return 0;

  texto = texto.replace(/R\$/gi, '').replace(/\s+/g, '');

  if (texto.indexOf('.') !== -1 && texto.indexOf(',') !== -1) {
    texto = texto.replace(/\./g, '').replace(',', '.');
  } else if (texto.indexOf(',') !== -1) {
    texto = texto.replace(',', '.');
  }

  texto = texto.replace(/[^0-9.-]/g, '');
  var num = parseFloat(texto);
  return isNaN(num) ? 0 : Number(num.toFixed(2));
}

function normalizarDiasCiclo_(valor) {
  if (valor === null || valor === undefined || String(valor).trim() === '') {
    return DIAS_TESTE_PADRAO;
  }
  var num = parseInt(String(valor).replace(/\D/g, ''), 10);
  if (isNaN(num) || num <= 0) {
    return DIAS_TESTE_PADRAO;
  }
  return num;
}

function doGet(e) {
  garantirEstruturaPlanilha_();
  var params = (e && e.parameter) ? e.parameter : {};
  var codigoCliente = String(params.cliente || params.codigo || params.token || '').trim();
  var tpl = HtmlService.createTemplateFromFile('Index');
  tpl.codigoClienteUrl = codigoCliente;
  return tpl.evaluate()
    .setTitle('PDV - DEMONSTRACAO')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no');
}

function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet();
    if (!sh || sh.getName() !== NOME_ABA_CLIENTES) return;

    var rowStart = e.range.getRow();
    var rowEnd = e.range.getLastRow();
    var colStart = e.range.getColumn();
    var colEnd = e.range.getLastColumn();

    if (rowEnd < 2) return;
    // Coluna C = Data Inicio Teste (3) | Coluna G = Dias Ciclo (7)
    var editouInicio = (colStart <= 3 && colEnd >= 3);
    var editouCiclo = (colStart <= 7 && colEnd >= 7);
    if (!editouInicio && !editouCiclo) return;

    var inicioLinha = Math.max(2, rowStart);
    for (var r = inicioLinha; r <= rowEnd; r++) {
      var valInicio = sh.getRange(r, 3).getValue();
      var dtIni = obterDataZeroHora_(valInicio);
      if (!dtIni) continue;

      var rawCiclo = sh.getRange(r, 7).getValue();
      var diasCiclo = normalizarDiasCiclo_(rawCiclo);
      var dtFim = adicionarDiasData_(dtIni, diasCiclo - 1);

      sh.getRange(r, 3).setValue(formatarDataBr_(dtIni));
      sh.getRange(r, 4).setValue(formatarDataBr_(dtFim));
      sh.getRange(r, 7).setValue(diasCiclo);

      var statusAtual = String(sh.getRange(r, 5).getValue() || '').trim();
      if (!statusAtual) {
        sh.getRange(r, 5).setValue('TESTE');
      }
    }
  } catch (err) {
    Logger.log('ERRO onEdit Clientes: ' + err.message);
  }
}

function obterLogoBase64() {
  try {
    var cache = CacheService.getScriptCache();
    var cacheKey = 'logo_pdv_vs_b64_' + LOGO_FILE_ID;
    var cached = cache.get(cacheKey);
    if (cached) {
      Logger.log('Retorno: CACHE (tamanho ' + cached.length + ')');
      return { ok: true, dataUrl: cached };
    }
    var file = DriveApp.getFileById(LOGO_FILE_ID);
    var blob = file.getBlob();
    var mimeType = blob.getContentType() || 'image/jpeg';
    var b64 = Utilities.base64Encode(blob.getBytes());
    var dataUrl = 'data:' + mimeType + ';base64,' + b64;
    Logger.log('Retorno: DRIVE (mime ' + mimeType + ', tamanho ' + dataUrl.length + ')');
    if (dataUrl.length < 95000) {
      cache.put(cacheKey, dataUrl, 21600);
    }
    return { ok: true, dataUrl: dataUrl };
  } catch (err) {
    Logger.log('ERRO obterLogoBase64: ' + err.message);
    return { ok: false, erro: err.message };
  }
}

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function formatarNumeroMesa_(n) {
  var num = parseInt(String(n || '').replace(/\D/g, ''), 10);
  if (isNaN(num) || num < 1) num = 1;
  if (num > TOTAL_MESAS_SISTEMA) num = TOTAL_MESAS_SISTEMA;
  return num < 10 ? '0' + num : String(num);
}

function limparNomeCliente_(valor) {
  if (valor === null || valor === undefined) return '';
  if (valor instanceof Date) return '';
  var s = String(valor).trim();
  if (!s) return '';
  if (s === '[]' || s === '{}' || s === 'null' || s === 'undefined') return '';
  if (s.charAt(0) === '[' || s.charAt(0) === '{') return '';
  if (/gmt[+-]\d{4}|horário padrão|horario padrao|dec\s+\d{1,2}\s+\d{4}|\d{1,2}\/\d{1,2}\/\d{2,4}/i.test(s)) return '';
  if (/^-?\d+([.,]\d+)?$/.test(s)) return '';
  return s;
}

function normalizarHeader_(h) {
  return String(h || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]/g, '');
}

function normalizarTextoChave_(valor) {
  return String(valor || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();
}

function ehAcessoIsentoTeste_(usuarioOperador, codigoLink) {
  var codNorm = normalizarTextoChave_(codigoLink);
  if (codNorm && CODIGOS_DEMO_ISENTOS_TESTE[codNorm]) return true;
  var usrNorm = normalizarTextoChave_(usuarioOperador);
  if (usrNorm && LOGINS_ISENTOS_TESTE[usrNorm]) return true;
  return false;
}

function obterDataZeroHora_(valor) {
  if (!valor) return null;

  if (Object.prototype.toString.call(valor) === '[object Date]' && !isNaN(valor.getTime())) {
    return new Date(valor.getFullYear(), valor.getMonth(), valor.getDate(), 0, 0, 0, 0);
  }

  var str = String(valor).trim();
  if (!str) return null;

  var isoMatch = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (isoMatch) {
    return new Date(
      parseInt(isoMatch[1], 10),
      parseInt(isoMatch[2], 10) - 1,
      parseInt(isoMatch[3], 10),
      0, 0, 0, 0
    );
  }

  var brMatch = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (brMatch) {
    var ano = parseInt(brMatch[3], 10);
    if (ano < 100) ano += 2000;
    return new Date(
      ano,
      parseInt(brMatch[2], 10) - 1,
      parseInt(brMatch[1], 10),
      0, 0, 0, 0
    );
  }

  var parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate(), 0, 0, 0, 0);
  }

  return null;
}

function formatarDataBr_(dataObj) {
  var d = obterDataZeroHora_(dataObj);
  if (!d) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone() || 'America/Fortaleza', 'dd/MM/yyyy');
}

function formatarDataHoraBr_(dataObj) {
  var d = dataObj instanceof Date ? dataObj : new Date();
  return Utilities.formatDate(d, Session.getScriptTimeZone() || 'America/Fortaleza', 'dd/MM/yyyy HH:mm:ss');
}

function adicionarDiasData_(dataObj, dias) {
  var base = obterDataZeroHora_(dataObj) || obterHojeZeroHora_();
  return new Date(base.getFullYear(), base.getMonth(), base.getDate() + Number(dias || 0), 0, 0, 0, 0);
}

function obterHojeZeroHora_() {
  var agora = new Date();
  return new Date(agora.getFullYear(), agora.getMonth(), agora.getDate(), 0, 0, 0, 0);
}

function extrairHoraMinSeg_(valorHora, tz) {
  if (valorHora instanceof Date && !isNaN(valorHora.getTime())) {
    var fmt = Utilities.formatDate(valorHora, tz || 'America/Fortaleza', 'HH:mm:ss').split(':');
    return {
      hh: parseInt(fmt[0], 10) || 0,
      mm: parseInt(fmt[1], 10) || 0,
      ss: parseInt(fmt[2], 10) || 0
    };
  }
  var hStr = String(valorHora || '00:00:00').trim();
  var parts = hStr.split(':');
  return {
    hh: parseInt(parts[0] || 0, 10) || 0,
    mm: parseInt(parts[1] || 0, 10) || 0,
    ss: parseInt(parts[2] || 0, 10) || 0
  };
}

function parseDataHoraBr_(dataVal, horaVal) {
  var tz = Session.getScriptTimeZone() || 'America/Fortaleza';
  var d = obterDataZeroHora_(dataVal);
  if (!d) return null;
  var h = extrairHoraMinSeg_(horaVal, tz);
  return new Date(d.getFullYear(), d.getMonth(), d.getDate(), h.hh, h.mm, h.ss, 0);
}

function obterOuCriarAbaAcessosDemo_() {
  var ss = getSpreadsheet_();
  var aba = ss.getSheetByName(NOME_ABA_ACESSOS_DEMO);
  var cabecalhos = ['CODIGO', 'CLIENTE', 'STATUS', 'DATA_CRIACAO', 'VALIDADE', 'ULTIMO_ACESSO'];

  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_ACESSOS_DEMO);
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.setFrozenRows(1);
    return aba;
  }

  if (aba.getLastRow() === 0) {
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.setFrozenRows(1);
  }

  return aba;
}

function obterOuCriarAbaCaixaSessoes_() {
  var ss = getSpreadsheet_();
  var aba = ss.getSheetByName(NOME_ABA_CAIXA_SESSOES);
  var cabecalhos = [
    'ID_SESSAO',
    'DATA',
    'HORA_ABERTURA',
    'OPERADOR_ABERTURA',
    'PERFIL_ABERTURA',
    'FUNDO_INICIAL',
    'STATUS',
    'HORA_FECHAMENTO',
    'OPERADOR_FECHAMENTO',
    'TOTAL_VENDAS_TURNO',
    'SALDO_ESPERADO_DINHEIRO',
    'VALOR_CONTADO_FECHAMENTO',
    'DIFERENCA',
    'OBSERVACAO'
  ];

  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_CAIXA_SESSOES);
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.setFrozenRows(1);
    return aba;
  }

  if (aba.getLastRow() === 0) {
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.setFrozenRows(1);
  }

  return aba;
}

function obterOuCriarAbaCaixaMov_() {
  var ss = getSpreadsheet_();
  var aba = ss.getSheetByName(NOME_ABA_CAIXA_MOV);
  var cabecalhos = [
    'ID_MOV',
    'ID_SESSAO',
    'DATA',
    'HORA',
    'TIPO',
    'VALOR',
    'OPERADOR',
    'PERFIL',
    'MOTIVO'
  ];

  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_CAIXA_MOV);
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.setFrozenRows(1);
    return aba;
  }

  if (aba.getLastRow() === 0) {
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.setFrozenRows(1);
  }

  return aba;
}

function calcularMovimentosCaixaSessao_(idSessao) {
  var res = {
    sangrias: 0,
    suprimentos: 0,
    saldoLiquido: 0,
    movimentos: []
  };
  var sessaoAlvo = String(idSessao || '').trim();
  if (!sessaoAlvo) return res;

  var aba = obterOuCriarAbaCaixaMov_();
  if (aba.getLastRow() < 2) return res;

  var tz = Session.getScriptTimeZone() || 'America/Fortaleza';
  var rows = aba.getRange(2, 1, aba.getLastRow() - 1, 9).getValues();
  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i];
    if (String(r[1] || '').trim() !== sessaoAlvo) continue;
    var tipo = String(r[4] || '').trim().toUpperCase();
    var valor = normalizarPrecoMoeda_(r[5] || 0);
    if (valor <= 0) continue;

    if (tipo === 'SANGRIA') res.sangrias += valor;
    else if (tipo === 'SUPRIMENTO') res.suprimentos += valor;

    res.movimentos.push({
      id: String(r[0] || ''),
      idSessao: sessaoAlvo,
      data: r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'dd/MM/yyyy') : String(r[2] || ''),
      hora: r[3] instanceof Date ? Utilities.formatDate(r[3], tz, 'HH:mm:ss') : String(r[3] || ''),
      tipo: tipo,
      valor: valor,
      operador: String(r[6] || ''),
      motivo: String(r[8] || '')
    });
  }

  res.sangrias = Number(res.sangrias.toFixed(2));
  res.suprimentos = Number(res.suprimentos.toFixed(2));
  res.saldoLiquido = Number((res.suprimentos - res.sangrias).toFixed(2));
  return res;
}

function registrarMovimentoCaixa(tipoMovimento, valor, motivo, usuarioOperador, perfilOperador, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    garantirEstruturaPlanilha_();
    var perfilEfetivo = String(perfilOperador || obterPerfilUsuarioPorLogin_(usuarioOperador) || '').trim().toUpperCase();
    if (CONTROLE_CAIXA_ATIVO && !perfilExigeCaixa_(perfilEfetivo)) {
      throw new Error('Apenas usuarios com perfil CAIXA ou ADM podem registrar sangria ou suprimento.');
    }

    var sessao = obterSessaoCaixaAberta_();
    if (!sessao) {
      throw new Error('E necessario ter um caixa aberto para registrar sangria ou suprimento.');
    }

    var tipo = String(tipoMovimento || '').trim().toUpperCase();
    if (tipo !== 'SANGRIA' && tipo !== 'SUPRIMENTO') {
      throw new Error('Tipo de movimentacao invalido. Use SANGRIA ou SUPRIMENTO.');
    }

    var valorNum = normalizarPrecoMoeda_(valor || 0);
    if (valorNum <= 0) {
      throw new Error('Informe um valor maior que zero.');
    }

    var motivoLimpo = String(motivo || '').trim();
    if (!motivoLimpo) {
      throw new Error('Informe o motivo da movimentacao de caixa.');
    }

    var dtIni = parseDataHoraBr_(sessao.data, sessao.horaAbertura);
    var vendasTurno = calcularVendasNoPeriodo_(dtIni, new Date(), sessao.idSessao);
    var movsSessao = calcularMovimentosCaixaSessao_(sessao.idSessao);
    var saldoAtualDinheiro = Number((sessao.fundoInicial + vendasTurno.dinheiro + movsSessao.saldoLiquido).toFixed(2));

    if (tipo === 'SANGRIA' && valorNum > saldoAtualDinheiro + 0.009) {
      throw new Error('Valor da sangria (R$ ' + valorNum.toFixed(2) + ') excede o saldo disponivel em dinheiro (R$ ' + saldoAtualDinheiro.toFixed(2) + ').');
    }

    var agora = new Date();
    var tz = Session.getScriptTimeZone() || 'America/Fortaleza';
    var dataStr = Utilities.formatDate(agora, tz, 'dd/MM/yyyy');
    var horaStr = Utilities.formatDate(agora, tz, 'HH:mm:ss');
    var idMov = (tipo === 'SANGRIA' ? 'SNG-' : 'SUP-') + agora.getTime();
    var operadorLimpo = String(usuarioOperador || 'CAIXA').trim();

    var abaMov = obterOuCriarAbaCaixaMov_();
    abaMov.appendRow([
      idMov,
      sessao.idSessao,
      dataStr,
      horaStr,
      tipo,
      valorNum,
      operadorLimpo,
      perfilEfetivo,
      motivoLimpo
    ]);
    SpreadsheetApp.flush();

    var statusAtualizado = obterStatusCaixa(operadorLimpo, perfilEfetivo, codigoLink);
    statusAtualizado.ultimoMovimento = {
      id: idMov,
      tipo: tipo,
      valor: valorNum,
      motivo: motivoLimpo,
      hora: horaStr
    };
    return statusAtualizado;
  } finally {
    lock.releaseLock();
  }
}

function obterPerfilUsuarioPorLogin_(loginUsuario) {
  var loginNorm = normalizarTextoChave_(loginUsuario);
  if (!loginNorm) return '';
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_USUARIOS);
  if (!sh || sh.getLastRow() < 2) return '';
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (normalizarTextoChave_(rows[i][1]) === loginNorm) {
      return String(rows[i][3] || '').trim().toUpperCase();
    }
  }
  return '';
}

function perfilExigeCaixa_(perfil) {
  var p = String(perfil || '').trim().toUpperCase();
  return Boolean(PERFIS_EXIGEM_CAIXA[p]);
}

function calcularVendasNoPeriodo_(inicioDt, fimDt, idSessaoFiltro) {
  var shVendas = getSpreadsheet_().getSheetByName(NOME_ABA_VENDAS);
  var tz = Session.getScriptTimeZone() || 'America/Fortaleza';
  var resumo = {
    dinheiro: 0,
    pix: 0,
    cartao: 0,
    totalVendas: 0,
    qtdLancamentos: 0
  };
  if (!shVendas || shVendas.getLastRow() < 2) return resumo;

  var inicioDiaStr = inicioDt ? Utilities.formatDate(inicioDt, tz, 'dd/MM/yyyy') : '';
  var inicioMs = inicioDt ? (inicioDt.getTime() - 5000) : null;
  var fimMs = fimDt ? (fimDt.getTime() + 5000) : null;
  var filtroSessao = String(idSessaoFiltro || '').trim();

  var rows = shVendas.getRange(2, 1, shVendas.getLastRow() - 1, 8).getValues();
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0] && !r[5]) continue;

    var dataLinhaStr = r[1] instanceof Date
      ? Utilities.formatDate(r[1], tz, 'dd/MM/yyyy')
      : String(r[1] || '').trim();

    var detalhesStr = String(r[7] || '');
    var matchSessao = detalhesStr.match(/\[SESSAO:(CX-[^\]]+)\]/i);
    var tagSessaoLinha = matchSessao ? matchSessao[1].trim() : '';

    if (filtroSessao) {
      if (tagSessaoLinha) {
        if (tagSessaoLinha !== filtroSessao) continue;
      } else {
        if (inicioDiaStr && dataLinhaStr !== inicioDiaStr) continue;
        var dtMovFallback = parseDataHoraBr_(r[1], r[2]);
        if (dtMovFallback && inicioMs !== null && dtMovFallback.getTime() < inicioMs) continue;
        if (dtMovFallback && fimMs !== null && dtMovFallback.getTime() > fimMs) continue;
      }
    } else {
      var dtMov = parseDataHoraBr_(r[1], r[2]);
      if (!dtMov) continue;
      var movMs = dtMov.getTime();
      if (inicioMs !== null && movMs < inicioMs) continue;
      if (fimMs !== null && movMs > fimMs) continue;
    }

    var formaNorm = normalizarTextoChave_(r[4]);
    var val = normalizarPrecoMoeda_(r[5] || 0);
    if (val <= 0) continue;

    if (formaNorm === 'dinheiro') resumo.dinheiro += val;
    else if (formaNorm === 'pix') resumo.pix += val;
    else if (formaNorm === 'cartao') resumo.cartao += val;
    resumo.qtdLancamentos++;
  }

  resumo.dinheiro = Number(resumo.dinheiro.toFixed(2));
  resumo.pix = Number(resumo.pix.toFixed(2));
  resumo.cartao = Number(resumo.cartao.toFixed(2));
  resumo.totalVendas = Number((resumo.dinheiro + resumo.pix + resumo.cartao).toFixed(2));
  return resumo;
}

function obterSessaoCaixaAberta_() {
  var aba = obterOuCriarAbaCaixaSessoes_();
  var lastRow = aba.getLastRow();
  if (lastRow < 2) return null;

  var tz = Session.getScriptTimeZone() || 'America/Fortaleza';
  var rows = aba.getRange(2, 1, lastRow - 1, 14).getValues();
  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i];
    var status = String(r[6] || '').trim().toUpperCase();
    if (status === 'ABERTO') {
      var dataStr = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'dd/MM/yyyy') : String(r[1] || '').trim();
      var horaStr = r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'HH:mm:ss') : String(r[2] || '').trim();
      return {
        linha: i + 2,
        idSessao: String(r[0] || ''),
        data: dataStr,
        horaAbertura: horaStr,
        operadorAbertura: String(r[3] || ''),
        perfilAbertura: String(r[4] || ''),
        fundoInicial: normalizarPrecoMoeda_(r[5] || 0),
        status: 'ABERTO',
        observacao: String(r[13] || '')
      };
    }
  }
  return null;
}

function obterStatusCaixa(usuarioOperador, perfilOperador, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  var perfilEfetivo = String(perfilOperador || obterPerfilUsuarioPorLogin_(usuarioOperador) || '').trim().toUpperCase();
  var exigeAbertura = CONTROLE_CAIXA_ATIVO ? perfilExigeCaixa_(perfilEfetivo) : false;

  var sessaoAberta = obterSessaoCaixaAberta_();
  var resumoTurno = null;

  if (sessaoAberta) {
    var dtIni = parseDataHoraBr_(sessaoAberta.data, sessaoAberta.horaAbertura);
    var vendasTurno = calcularVendasNoPeriodo_(dtIni, new Date(), sessaoAberta.idSessao);
    var movsSessao = calcularMovimentosCaixaSessao_(sessaoAberta.idSessao);
    var saldoEsperadoDinheiro = Number((sessaoAberta.fundoInicial + vendasTurno.dinheiro + movsSessao.saldoLiquido).toFixed(2));
    resumoTurno = {
      idSessao: sessaoAberta.idSessao,
      fundoInicial: sessaoAberta.fundoInicial,
      dinheiro: vendasTurno.dinheiro,
      pix: vendasTurno.pix,
      cartao: vendasTurno.cartao,
      sangrias: movsSessao.sangrias,
      suprimentos: movsSessao.suprimentos,
      totalVendas: vendasTurno.totalVendas,
      saldoEsperadoDinheiro: saldoEsperadoDinheiro,
      qtdLancamentos: vendasTurno.qtdLancamentos,
      movimentos: movsSessao.movimentos
    };
  }

  var aba = obterOuCriarAbaCaixaSessoes_();
  var historico = [];
  if (aba.getLastRow() >= 2) {
    var tz = Session.getScriptTimeZone() || 'America/Fortaleza';
    var rows = aba.getRange(2, 1, aba.getLastRow() - 1, 14).getValues();
    for (var i = rows.length - 1; i >= 0 && historico.length < 10; i--) {
      var r = rows[i];
      if (!r[0]) continue;
      historico.push({
        idSessao: String(r[0] || ''),
        data: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'dd/MM/yyyy') : String(r[1] || ''),
        horaAbertura: r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'HH:mm:ss') : String(r[2] || ''),
        operadorAbertura: String(r[3] || ''),
        fundoInicial: normalizarPrecoMoeda_(r[5] || 0),
        status: String(r[6] || ''),
        horaFechamento: r[7] instanceof Date ? Utilities.formatDate(r[7], tz, 'HH:mm:ss') : String(r[7] || ''),
        operadorFechamento: String(r[8] || ''),
        totalVendasTurno: normalizarPrecoMoeda_(r[9] || 0),
        saldoEsperadoDinheiro: normalizarPrecoMoeda_(r[10] || 0),
        valorContadoFechamento: normalizarPrecoMoeda_(r[11] || 0),
        diferenca: normalizarPrecoMoeda_(r[12] || 0),
        observacao: String(r[13] || '')
      });
    }
  }

  return {
    controleAtivo: CONTROLE_CAIXA_ATIVO,
    exigeAbertura: exigeAbertura,
    perfil: perfilEfetivo,
    aberto: Boolean(sessaoAberta),
    sessao: sessaoAberta,
    resumoTurno: resumoTurno,
    historico: historico
  };
}

function abrirCaixa(fundoInicial, observacao, usuarioOperador, perfilOperador, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    garantirEstruturaPlanilha_();
    var perfilEfetivo = String(perfilOperador || obterPerfilUsuarioPorLogin_(usuarioOperador) || 'CAIXA').trim().toUpperCase();
    if (!perfilExigeCaixa_(perfilEfetivo)) {
      throw new Error('Apenas usuarios com perfil CAIXA ou ADM podem abrir o caixa.');
    }

    var sessaoExistente = obterSessaoCaixaAberta_();
    if (sessaoExistente) {
      throw new Error('Ja existe um caixa aberto (' + sessaoExistente.idSessao + ') por ' + sessaoExistente.operadorAbertura + ' desde ' + sessaoExistente.horaAbertura + '.');
    }

    var fundoNum = normalizarPrecoMoeda_(fundoInicial || 0);
    if (fundoNum < 0) {
      throw new Error('O fundo inicial do caixa nao pode ser negativo.');
    }

    var agora = new Date();
    var tz = Session.getScriptTimeZone() || 'America/Fortaleza';
    var dataStr = Utilities.formatDate(agora, tz, 'dd/MM/yyyy');
    var horaStr = Utilities.formatDate(agora, tz, 'HH:mm:ss');
    var idSessao = 'CX-' + agora.getTime();
    var operadorLimpo = String(usuarioOperador || 'CAIXA').trim();
    var obsLimpa = String(observacao || '').trim();

    var aba = obterOuCriarAbaCaixaSessoes_();
    aba.appendRow([
      idSessao,
      dataStr,
      horaStr,
      operadorLimpo,
      perfilEfetivo,
      fundoNum,
      'ABERTO',
      '',
      '',
      0,
      fundoNum,
      '',
      0,
      obsLimpa
    ]);
    SpreadsheetApp.flush();

    return obterStatusCaixa(operadorLimpo, perfilEfetivo, codigoLink);
  } finally {
    lock.releaseLock();
  }
}

function fecharCaixa(valorContadoDinheiro, observacao, usuarioOperador, perfilOperador, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    garantirEstruturaPlanilha_();
    var perfilEfetivo = String(perfilOperador || obterPerfilUsuarioPorLogin_(usuarioOperador) || 'CAIXA').trim().toUpperCase();
    if (!perfilExigeCaixa_(perfilEfetivo)) {
      throw new Error('Apenas usuarios com perfil CAIXA ou ADM podem fechar o caixa.');
    }

    var sessao = obterSessaoCaixaAberta_();
    if (!sessao) {
      throw new Error('Nao ha nenhuma sessao de caixa aberta para encerrar.');
    }

    var agora = new Date();
    var tz = Session.getScriptTimeZone() || 'America/Fortaleza';
    var horaFechamento = Utilities.formatDate(agora, tz, 'HH:mm:ss');
    var operadorLimpo = String(usuarioOperador || 'CAIXA').trim();

    var dtIni = parseDataHoraBr_(sessao.data, sessao.horaAbertura);
    var vendasTurno = calcularVendasNoPeriodo_(dtIni, agora, sessao.idSessao);
    var movsSessao = calcularMovimentosCaixaSessao_(sessao.idSessao);
    var saldoEsperadoDinheiro = Number((sessao.fundoInicial + vendasTurno.dinheiro + movsSessao.saldoLiquido).toFixed(2));
    var valorContado = normalizarPrecoMoeda_(valorContadoDinheiro || 0);
    var diferenca = Number((valorContado - saldoEsperadoDinheiro).toFixed(2));

    var obsFinal = [sessao.observacao, String(observacao || '').trim()].filter(Boolean).join(' | ');

    var aba = obterOuCriarAbaCaixaSessoes_();
    aba.getRange(sessao.linha, 7, 1, 8).setValues([[
      'FECHADO',
      horaFechamento,
      operadorLimpo,
      vendasTurno.totalVendas,
      saldoEsperadoDinheiro,
      valorContado,
      diferenca,
      obsFinal
    ]]);
    SpreadsheetApp.flush();

    var statusAtualizado = obterStatusCaixa(operadorLimpo, perfilEfetivo, codigoLink);
    statusAtualizado.fechamentoResumo = {
      idSessao: sessao.idSessao,
      fundoInicial: sessao.fundoInicial,
      dinheiro: vendasTurno.dinheiro,
      pix: vendasTurno.pix,
      cartao: vendasTurno.cartao,
      sangrias: movsSessao.sangrias,
      suprimentos: movsSessao.suprimentos,
      totalVendasTurno: vendasTurno.totalVendas,
      saldoEsperadoDinheiro: saldoEsperadoDinheiro,
      valorContadoFechamento: valorContado,
      diferenca: diferenca,
      horaFechamento: horaFechamento,
      operadorFechamento: operadorLimpo
    };
    return statusAtualizado;
  } finally {
    lock.releaseLock();
  }
}

function exigirCaixaAberto_(usuarioOperador, perfilOperador) {
  if (!CONTROLE_CAIXA_ATIVO) return null;
  var perfilEfetivo = String(perfilOperador || obterPerfilUsuarioPorLogin_(usuarioOperador) || '').trim().toUpperCase();
  if (!perfilExigeCaixa_(perfilEfetivo)) return null;

  var sessao = obterSessaoCaixaAberta_();
  if (!sessao) {
    throw new Error('CAIXA_FECHADO: E necessario abrir o caixa antes de receber pagamentos, fechar mesas ou abater fiados.');
  }
  return sessao;
}

function validarLinkDemonstracao(codigoLink, atualizarAcesso) {
  var codigoLimpo = String(codigoLink || '').trim();
  return {
    permitido: true,
    codigo: codigoLimpo,
    cliente: codigoLimpo || 'Demonstracao',
    status: 'ATIVO',
    origemBloqueio: 'NENHUM',
    motivo: '',
    whatsappNumero: EMPRESA_TESTE_WHATS_EXIBICAO,
    whatsappUrl: EMPRESA_TESTE_WHATS_URL
  };
}

function exigirLinkDemoValido_(codigoLink, atualizarAcesso) {
  if (!CONTROLE_LINK_DEMO_ATIVO) return;
  var validacao = validarLinkDemonstracao(codigoLink, Boolean(atualizarAcesso));
  if (!validacao || !validacao.permitido) {
    throw new Error((validacao && validacao.motivo) ? validacao.motivo : 'Acesso de demonstracao indisponivel.');
  }
}

function obterOuCriarAbaClientes_() {
  var ss = getSpreadsheet_();
  var aba = ss.getSheetByName(NOME_ABA_CLIENTES);
  var cabecalhos = ['Cliente', 'Login', 'Data Inicio Teste', 'Data Fim Teste', 'Status', 'Ultimo Acesso', 'Dias Ciclo'];

  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_CLIENTES);
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.setFrozenRows(1);
    return aba;
  }

  if (aba.getLastRow() === 0) {
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.setFrozenRows(1);
  } else {
    var colAtual = aba.getLastColumn();
    if (colAtual < 6) {
      aba.getRange(1, 6).setValue('Ultimo Acesso');
    }
    if (colAtual < 7) {
      aba.getRange(1, 7).setValue('Dias Ciclo');
    }
  }

  return aba;
}

function avaliarStatusTesteCliente_(registro, hojeZero) {
  var hoje = hojeZero || obterHojeZeroHora_();
  var statusBruto = String((registro && registro.status) || '').trim();
  var diasCiclo = normalizarDiasCiclo_(registro && registro.diasCiclo);
  var dataInicio = obterDataZeroHora_(registro && registro.dataInicioTeste) || hoje;
  var dataFim = obterDataZeroHora_(registro && registro.dataFimTeste) || adicionarDiasData_(dataInicio, diasCiclo - 1);
  var diffDias = Math.round((dataFim.getTime() - hoje.getTime()) / 86400000);

  return {
    bloqueado: false,
    tipoModal: 'NENHUM',
    origemBloqueio: 'NENHUM',
    diasRestantes: diffDias,
    diasCiclo: diasCiclo,
    status: statusBruto || 'ATIVO',
    dataInicioTeste: formatarDataBr_(dataInicio),
    dataFimTeste: formatarDataBr_(dataFim),
    empresaNome: EMPRESA_TESTE_NOME,
    whatsappNumero: EMPRESA_TESTE_WHATS_EXIBICAO,
    whatsappUrl: EMPRESA_TESTE_WHATS_URL
  };
}

function consultarOuRegistrarTesteCliente_(loginUsuario, nomeClienteSugerido, registrarAcesso, codigoLink) {
  var loginLimpo = String(loginUsuario || '').trim();
  var nomeSugeridoLimpo = String(nomeClienteSugerido || '').trim();
  var hojeDemo = obterHojeZeroHora_();
  return {
    bloqueado: false,
    tipoModal: 'NENHUM',
    origemBloqueio: 'NENHUM',
    diasRestantes: 999,
    diasCiclo: DIAS_TESTE_PADRAO,
    status: 'ATIVO',
    cliente: nomeSugeridoLimpo || loginLimpo || 'AP Store',
    login: loginLimpo,
    dataInicioTeste: formatarDataBr_(hojeDemo),
    dataFimTeste: formatarDataBr_(hojeDemo),
    ultimoAcesso: formatarDataHoraBr_(new Date()),
    empresaNome: EMPRESA_TESTE_NOME,
    whatsappNumero: EMPRESA_TESTE_WHATS_EXIBICAO,
    whatsappUrl: EMPRESA_TESTE_WHATS_URL
  };
}

function verificarStatusTesteCliente(loginUsuario, nomeCliente, codigoLink) {
  return consultarOuRegistrarTesteCliente_(loginUsuario, nomeCliente, false, codigoLink);
}

function exigirTesteLiberado_(loginUsuario, codigoLink) {
  if (!CONTROLE_TESTE_ATIVO) return;
  if (ehAcessoIsentoTeste_(loginUsuario, codigoLink)) return;
  var st = consultarOuRegistrarTesteCliente_(loginUsuario, '', false, codigoLink);
  if (st && st.bloqueado) {
    throw new Error('Periodo de teste encerrado. Entre em contato pelo WhatsApp ' + EMPRESA_TESTE_WHATS_EXIBICAO + ' para ativar sua assinatura.');
  }
}

function garantirEstruturaPlanilha_() {
  var ss = getSpreadsheet_();

  if (CONTROLE_LINK_DEMO_ATIVO) {
    obterOuCriarAbaAcessosDemo_();
  }

  if (CONTROLE_TESTE_ATIVO) {
    obterOuCriarAbaClientes_();
  }

  if (CONTROLE_CAIXA_ATIVO) {
    obterOuCriarAbaCaixaSessoes_();
    obterOuCriarAbaCaixaMov_();
  }

  var shMesas = ss.getSheetByName(NOME_ABA_MESAS);
  if (!shMesas) {
    shMesas = ss.insertSheet(NOME_ABA_MESAS);
    shMesas.appendRow(['Mesa', 'Status', 'Cliente', 'Itens', 'Total', 'AtualizadoEm']);
    for (var i = 1; i <= TOTAL_MESAS_SISTEMA; i++) {
      var num = i < 10 ? '0' + i : String(i);
      shMesas.appendRow([num, 'LIVRE', '', '[]', 0, '']);
    }
  } else {
    alinharCabecalhoMesas_(shMesas);
  }

  var shProd = ss.getSheetByName(NOME_ABA_PRODUTOS);
  if (!shProd) {
    shProd = ss.insertSheet(NOME_ABA_PRODUTOS);
    shProd.appendRow(['ID', 'Nome', 'Categoria', 'Preco', 'Estoque', 'EstoqueMinimo']);
  } else {
    alinharCabecalhoProdutos_(shProd);
  }

  var shVendas = ss.getSheetByName(NOME_ABA_VENDAS);
  if (!shVendas) {
    shVendas = ss.insertSheet(NOME_ABA_VENDAS);
    shVendas.appendRow(['ID', 'Data', 'Hora', 'Mesa', 'FormaPagamento', 'Valor', 'Origem', 'Detalhes']);
  }

  var shFiado = ss.getSheetByName(NOME_ABA_FIADO);
  if (!shFiado) {
    shFiado = ss.insertSheet(NOME_ABA_FIADO);
    shFiado.appendRow(['ID', 'Data', 'Hora', 'Mesa', 'Cliente', 'Observacao', 'ValorTotal', 'Status', 'ItensJson', 'FormaQuitacao', 'DataQuitacao']);
  }

  var shUsr = ss.getSheetByName(NOME_ABA_USUARIOS);
  if (!shUsr) {
    shUsr = ss.insertSheet(NOME_ABA_USUARIOS);
    shUsr.appendRow(['ID', 'Usuario', 'Senha', 'Perfil', 'Ativo']);
    shUsr.appendRow(['USR-1', 'admin', '1234', 'ADM', 'SIM']);
    shUsr.appendRow(['USR-2', 'caixa', '1234', 'CAIXA', 'SIM']);
    shUsr.appendRow(['USR-3', 'atendente', '1234', 'ATENDENTE', 'SIM']);
  }

  var shEstMov = ss.getSheetByName(NOME_ABA_ESTOQUE_MOV);
  if (!shEstMov) {
    shEstMov = ss.insertSheet(NOME_ABA_ESTOQUE_MOV);
    shEstMov.appendRow(['ID', 'Data', 'Hora', 'ProdutoID', 'ProdutoNome', 'Tipo', 'Quantidade', 'SaldoAnterior', 'SaldoNovo', 'Operador', 'Observacao']);
  }
}

function alinharCabecalhoMesas_(shMesas) {
  var lastCol = Math.max(shMesas.getLastColumn(), 1);
  var lastRow = shMesas.getLastRow();
  var headers = lastRow >= 1 ? shMesas.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  var hasHeader = headers.some(function(h) { return String(h || '').trim() !== ''; });

  if (!hasHeader) {
    shMesas.getRange(1, 1, 1, 6).setValues([['Mesa', 'Status', 'Cliente', 'Itens', 'Total', 'AtualizadoEm']]);
    for (var i = 1; i <= TOTAL_MESAS_SISTEMA; i++) {
      var num = i < 10 ? '0' + i : String(i);
      shMesas.getRange(i + 1, 1, 1, 6).setValues([[num, 'LIVRE', '', '[]', 0, '']]);
    }
    return;
  }

  var mapa = {};
  for (var c = 0; c < headers.length; c++) {
    var k = normalizarHeader_(headers[c]);
    if (k && mapa[k] === undefined) mapa[k] = c;
  }

  if (mapa['cliente'] === undefined && mapa['nomecliente'] === undefined) {
    var colIdxItens = mapa['itens'] !== undefined ? mapa['itens'] : 2;
    shMesas.insertColumnBefore(colIdxItens + 1);
    shMesas.getRange(1, colIdxItens + 1).setValue('Cliente');
    headers = shMesas.getRange(1, 1, 1, shMesas.getLastColumn()).getValues()[0];
    mapa = {};
    for (var c2 = 0; c2 < headers.length; c2++) {
      var k2 = normalizarHeader_(headers[c2]);
      if (k2 && mapa[k2] === undefined) mapa[k2] = c2;
    }
  }

  var dados = lastRow >= 2 ? shMesas.getRange(2, 1, lastRow - 1, headers.length).getValues() : [];
  var colMesa = mapa['mesa'] !== undefined ? mapa['mesa'] : 0;
  var colStatus = mapa['status'] !== undefined ? mapa['status'] : 1;
  var colCliente = mapa['cliente'] !== undefined ? mapa['cliente'] : mapa['nomecliente'];
  var colItens = mapa['itens'] !== undefined ? mapa['itens'] : 3;
  var colTotal = mapa['total'] !== undefined ? mapa['total'] : 4;
  var colAtualizado = mapa['atualizadoem'] !== undefined ? mapa['atualizadoem'] : mapa['atualizado'];

  var mesasExistentes = {};
  for (var r = 0; r < dados.length; r++) {
    var row = dados[r];
    if (row[colMesa]) {
      mesasExistentes[formatarNumeroMesa_(row[colMesa])] = true;
    }
    var estadoMesa = parseEstadoMesaRaw_(row[colItens], row[colTotal]);
    var clienteLimpo = limparNomeCliente_(row[colCliente]);

    if (estadoMesa.itens.length === 0 && estadoMesa.pagosParciais.length === 0) {
      row[colStatus] = clienteLimpo ? 'OCUPADA' : 'LIVRE';
      row[colCliente] = clienteLimpo;
      row[colItens] = '[]';
      row[colTotal] = 0;
      if (colAtualizado !== undefined && !clienteLimpo) row[colAtualizado] = '';
    } else {
      row[colStatus] = 'OCUPADA';
      row[colCliente] = clienteLimpo;
      var calculos = calcularTotaisMesa_(estadoMesa.itens, estadoMesa.pagosParciais);
      row[colItens] = serializarEstadoMesa_(estadoMesa.itens, estadoMesa.pagosParciais);
      row[colTotal] = calculos.saldoRestante;
    }
  }

  if (dados.length > 0) {
    shMesas.getRange(2, 1, dados.length, headers.length).setValues(dados);
  }

  for (var mIdx = 1; mIdx <= TOTAL_MESAS_SISTEMA; mIdx++) {
    var numMesa = mIdx < 10 ? '0' + mIdx : String(mIdx);
    if (!mesasExistentes[numMesa]) {
      var novaLinha = headers.map(function(_, idx) {
        if (idx === colMesa) return numMesa;
        if (idx === colStatus) return 'LIVRE';
        if (idx === colCliente) return '';
        if (idx === colItens) return '[]';
        if (idx === colTotal) return 0;
        return '';
      });
      shMesas.appendRow(novaLinha);
    }
  }
}

function alinharCabecalhoProdutos_(shProd) {
  var lastCol = Math.max(shProd.getLastColumn(), 1);
  var headers = shProd.getRange(1, 1, 1, lastCol).getValues()[0];
  var mapa = {};
  for (var c = 0; c < headers.length; c++) {
    var k = normalizarHeader_(headers[c]);
    if (k && mapa[k] === undefined) mapa[k] = c;
  }
  if (mapa['estoque'] === undefined) {
    shProd.getRange(1, lastCol + 1).setValue('Estoque');
    lastCol++;
  }
  if (mapa['estoqueminimo'] === undefined) {
    shProd.getRange(1, lastCol + 1).setValue('EstoqueMinimo');
  }
}

function parseEstadoMesaRaw_(raw, rawTotal) {
  var itens = [];
  var pagosParciais = [];

  if (!raw) {
    return { itens: itens, pagosParciais: pagosParciais };
  }

  if (Array.isArray(raw)) {
    itens = raw;
  } else if (typeof raw === 'object') {
    if (Array.isArray(raw.itens)) itens = raw.itens;
    if (Array.isArray(raw.pagosParciais)) pagosParciais = raw.pagosParciais;
  } else {
    var s = String(raw).trim();
    if (s && s !== '[]') {
      try {
        var parsed = JSON.parse(s);
        if (Array.isArray(parsed)) {
          itens = parsed;
        } else if (parsed && typeof parsed === 'object') {
          if (Array.isArray(parsed.itens)) itens = parsed.itens;
          if (Array.isArray(parsed.pagosParciais)) pagosParciais = parsed.pagosParciais;
        }
      } catch (e) {
        itens = [];
      }
    }
  }

  var itensNormalizados = [];
  for (var i = 0; i < itens.length; i++) {
    var it = itens[i];
    if (!it) continue;
    var qtd = Number(it.qtd || 0);
    var preco = normalizarPrecoMoeda_(it.preco || 0);
    var sub = it.subtotal !== undefined ? normalizarPrecoMoeda_(it.subtotal) : Number((qtd * preco).toFixed(2));
    itensNormalizados.push({
      id: String(it.id || ''),
      nome: String(it.nome || ''),
      preco: preco,
      qtd: qtd,
      subtotal: Number(sub.toFixed(2))
    });
  }

  var pagosNormalizados = [];
  for (var j = 0; j < pagosParciais.length; j++) {
    var pg = pagosParciais[j];
    if (!pg) continue;
    var valPg = normalizarPrecoMoeda_(pg.valor || 0);
    if (valPg <= 0) continue;
    pagosNormalizados.push({
      id: String(pg.id || ('PARC-' + (j + 1))),
      cliente: limparNomeCliente_(pg.cliente) || ('Cliente ' + (j + 1)),
      forma: String(pg.forma || 'Dinheiro'),
      valor: valPg,
      hora: String(pg.hora || '')
    });
  }

  return {
    itens: itensNormalizados,
    pagosParciais: pagosNormalizados,
    rawTotal: normalizarPrecoMoeda_(rawTotal || 0)
  };
}

function calcularTotaisMesa_(itens, pagosParciais) {
  var totalBruto = 0;
  for (var i = 0; i < (itens || []).length; i++) {
    totalBruto += normalizarPrecoMoeda_(itens[i].subtotal || 0);
  }
  totalBruto = Number(totalBruto.toFixed(2));

  var totalPagoParcial = 0;
  for (var j = 0; j < (pagosParciais || []).length; j++) {
    totalPagoParcial += normalizarPrecoMoeda_(pagosParciais[j].valor || 0);
  }
  totalPagoParcial = Number(totalPagoParcial.toFixed(2));

  var saldoRestante = Math.max(0, Number((totalBruto - totalPagoParcial).toFixed(2)));

  return {
    totalBruto: totalBruto,
    totalPagoParcial: totalPagoParcial,
    saldoRestante: saldoRestante
  };
}

function serializarEstadoMesa_(itens, pagosParciais) {
  var listaItens = Array.isArray(itens) ? itens : [];
  var listaPagos = Array.isArray(pagosParciais) ? pagosParciais : [];
  if (listaPagos.length === 0) {
    return listaItens.length > 0 ? JSON.stringify(listaItens) : '[]';
  }
  return JSON.stringify({
    itens: listaItens,
    pagosParciais: listaPagos
  });
}

function parseItensJson_(raw) {
  return parseEstadoMesaRaw_(raw).itens;
}

function lerMesasMap_() {
  garantirEstruturaPlanilha_();
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_MESAS);
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var mapaCol = {};
  for (var c = 0; c < headers.length; c++) {
    var k = normalizarHeader_(headers[c]);
    if (k && mapaCol[k] === undefined) mapaCol[k] = c;
  }

  var colMesa = mapaCol['mesa'] !== undefined ? mapaCol['mesa'] : 0;
  var colCliente = mapaCol['cliente'] !== undefined ? mapaCol['cliente'] : mapaCol['nomecliente'];
  var colItens = mapaCol['itens'] !== undefined ? mapaCol['itens'] : 3;
  var colTotal = mapaCol['total'] !== undefined ? mapaCol['total'] : 4;

  var map = {};
  for (var i = 1; i <= TOTAL_MESAS_SISTEMA; i++) {
    var num = i < 10 ? '0' + i : String(i);
    map[num] = {
      numero: num,
      itens: [],
      pagosParciais: [],
      totalBruto: 0,
      totalPagoParcial: 0,
      total: 0,
      cliente: ''
    };
  }

  if (lastRow >= 2) {
    var values = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
    for (var r = 0; r < values.length; r++) {
      var row = values[r];
      if (!row[colMesa]) continue;
      var numMesa = formatarNumeroMesa_(row[colMesa]);
      var estado = parseEstadoMesaRaw_(row[colItens], row[colTotal]);
      var calc = calcularTotaisMesa_(estado.itens, estado.pagosParciais);
      var cliente = limparNomeCliente_(row[colCliente]);

      map[numMesa] = {
        numero: numMesa,
        itens: estado.itens,
        pagosParciais: estado.pagosParciais,
        totalBruto: calc.totalBruto,
        totalPagoParcial: calc.totalPagoParcial,
        total: calc.saldoRestante,
        cliente: cliente
      };
    }
  }

  return map;
}

function gravarMesaNoSheet_(mesaObj) {
  garantirEstruturaPlanilha_();
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_MESAS);
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var mapaCol = {};
  for (var c = 0; c < headers.length; c++) {
    var k = normalizarHeader_(headers[c]);
    if (k && mapaCol[k] === undefined) mapaCol[k] = c;
  }

  var colMesa = mapaCol['mesa'] !== undefined ? mapaCol['mesa'] : 0;
  var colStatus = mapaCol['status'] !== undefined ? mapaCol['status'] : 1;
  var colCliente = mapaCol['cliente'] !== undefined ? mapaCol['cliente'] : mapaCol['nomecliente'];
  var colItens = mapaCol['itens'] !== undefined ? mapaCol['itens'] : 3;
  var colTotal = mapaCol['total'] !== undefined ? mapaCol['total'] : 4;
  var colAtualizado = mapaCol['atualizadoem'] !== undefined ? mapaCol['atualizadoem'] : mapaCol['atualizado'];

  var numAlvo = formatarNumeroMesa_(mesaObj.numero);
  var itensArr = Array.isArray(mesaObj.itens) ? mesaObj.itens : [];
  var pagosArr = Array.isArray(mesaObj.pagosParciais) ? mesaObj.pagosParciais : [];
  var calc = calcularTotaisMesa_(itensArr, pagosArr);

  var temMovimento = itensArr.length > 0 || pagosArr.length > 0;
  var clienteTexto = limparNomeCliente_(mesaObj.cliente);
  var statusTexto = (temMovimento || clienteTexto) ? 'OCUPADA' : 'LIVRE';
  var itensJson = temMovimento ? serializarEstadoMesa_(itensArr, pagosArr) : '[]';
  var totalVal = temMovimento ? calc.saldoRestante : 0;
  var agoraTexto = (temMovimento || clienteTexto)
    ? Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss')
    : '';

  var linhaEncontrada = -1;
  if (lastRow >= 2) {
    var colVals = sh.getRange(2, colMesa + 1, lastRow - 1, 1).getValues();
    for (var r = 0; r < colVals.length; r++) {
      if (formatarNumeroMesa_(colVals[r][0]) === numAlvo) {
        linhaEncontrada = r + 2;
        break;
      }
    }
  }

  var novaLinha = headers.map(function(_, idx) {
    if (idx === colMesa) return numAlvo;
    if (idx === colStatus) return statusTexto;
    if (idx === colCliente) return clienteTexto;
    if (idx === colItens) return itensJson;
    if (idx === colTotal) return totalVal;
    if (colAtualizado !== undefined && idx === colAtualizado) return agoraTexto;
    return '';
  });

  if (linhaEncontrada >= 2) {
    sh.getRange(linhaEncontrada, 1, 1, headers.length).setValues([novaLinha]);
  } else {
    sh.appendRow(novaLinha);
  }
  SpreadsheetApp.flush();
}

function listarProdutosComEstoque_(mesasMap) {
  garantirEstruturaPlanilha_();
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_PRODUTOS);
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2) return [];

  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var mapaCol = {};
  for (var c = 0; c < headers.length; c++) {
    var k = normalizarHeader_(headers[c]);
    if (k && mapaCol[k] === undefined) mapaCol[k] = c;
  }

  var colId = mapaCol['id'] !== undefined ? mapaCol['id'] : 0;
  var colNome = mapaCol['nome'] !== undefined ? mapaCol['nome'] : 1;
  var colCat = mapaCol['categoria'] !== undefined ? mapaCol['categoria'] : 2;
  var colPreco = mapaCol['preco'] !== undefined ? mapaCol['preco'] : 3;
  var colEst = mapaCol['estoque'] !== undefined ? mapaCol['estoque'] : 4;
  var colMin = mapaCol['estoqueminimo'] !== undefined ? mapaCol['estoqueminimo'] : 5;

  var reservadoPorId = {};
  var mapaMesas = mesasMap || lerMesasMap_();
  Object.keys(mapaMesas).forEach(function(num) {
    var m = mapaMesas[num];
    if (m && Array.isArray(m.itens)) {
      for (var i = 0; i < m.itens.length; i++) {
        var it = m.itens[i];
        var pid = String(it.id || '');
        reservadoPorId[pid] = (reservadoPorId[pid] || 0) + Number(it.qtd || 0);
      }
    }
  });

  var rows = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var lista = [];
  for (var r = 0; r < rows.length; r++) {
    var row = rows[r];
    var nome = String(row[colNome] || '').trim();
    if (!nome) continue;
    var id = String(row[colId] || ('PROD-' + (r + 1)));
    var categoria = String(row[colCat] || 'Cardapio').trim();
    var preco = normalizarPrecoMoeda_(row[colPreco] || 0);
    var estoque = Math.max(0, parseInt(row[colEst] || 0, 10) || 0);
    var estoqueMinimo = Math.max(0, parseInt(row[colMin] !== undefined && row[colMin] !== '' ? row[colMin] : 5, 10) || 0);
    var reservado = reservadoPorId[id] || 0;
    var disponivel = Math.max(0, estoque - reservado);

    lista.push({
      id: id,
      nome: nome,
      categoria: categoria,
      preco: preco,
      estoque: estoque,
      estoqueMinimo: estoqueMinimo,
      reservadoMesas: reservado,
      estoqueDisponivel: disponivel
    });
  }

  return lista;
}

function carregarDadosIniciais(codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  var mesasMap = lerMesasMap_();
  var listaProdutos = listarProdutosComEstoque_(mesasMap);
  return {
    produtos: listaProdutos,
    mesas: mesasMap
  };
}

function autenticarUsuario(usuario, senha, perfilEscolhido, codigoLink) {
  garantirEstruturaPlanilha_();

  if (CONTROLE_LINK_DEMO_ATIVO) {
    var linkVal = validarLinkDemonstracao(codigoLink, true);
    if (!linkVal.permitido) {
      return {
        autorizado: false,
        linkBloqueado: true,
        origemBloqueio: linkVal.origemBloqueio || 'LINK_DEMO',
        mensagem: linkVal.motivo,
        whatsappNumero: linkVal.whatsappNumero,
        whatsappUrl: linkVal.whatsappUrl
      };
    }
  }

  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_USUARIOS);
  var lastRow = sh.getLastRow();
  var usrInput = String(usuario || '').trim().toLowerCase();
  var pwdInput = String(senha || '');
  var perfilFiltro = String(perfilEscolhido || '').trim().toUpperCase();

  if (lastRow >= 2) {
    var rows = sh.getRange(2, 1, lastRow - 1, 5).getValues();
    for (var i = 0; i < rows.length; i++) {
      var uLogin = String(rows[i][1] || '').trim().toLowerCase();
      var uSenha = String(rows[i][2] || '');
      var uPerfil = String(rows[i][3] || 'ATENDENTE').trim().toUpperCase();
      var uAtivo = String(rows[i][4] || 'SIM').trim().toUpperCase();

      if (uLogin === usrInput && uSenha === pwdInput) {
        if (uAtivo === 'NAO' || uAtivo === 'INATIVO' || uAtivo === 'FALSE') {
          return { autorizado: false, mensagem: 'Este usuario esta inativo.' };
        }
        if (perfilFiltro && perfilFiltro !== 'TODOS' && uPerfil !== perfilFiltro) {
          return {
            autorizado: false,
            mensagem: 'O usuario "' + String(rows[i][1] || '').trim() + '" tem perfil ' + uPerfil + ', nao ' + perfilFiltro + '.'
          };
        }
        var usuarioReal = String(rows[i][1] || '').trim();
        var rotulo = uPerfil === 'ADM' ? 'Administrador' : (uPerfil === 'CAIXA' ? 'Caixa' : 'Atendente');
        var testeInfo = consultarOuRegistrarTesteCliente_(usuarioReal, '', true, codigoLink);
        var caixaStatus = obterStatusCaixa(usuarioReal, uPerfil, codigoLink);
        return {
          autorizado: true,
          usuario: usuarioReal,
          perfil: uPerfil,
          rotuloPerfil: rotulo,
          origemBloqueio: testeInfo.bloqueado ? 'TESTE_CLIENTE' : 'NENHUM',
          testeInfo: testeInfo,
          caixaStatus: caixaStatus
        };
      }
    }
  }

  return { autorizado: false, mensagem: 'Usuario ou senha incorretos.' };
}

function atualizarClienteMesa(numeroMesa, nomeCliente, usuarioOperador, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var num = formatarNumeroMesa_(numeroMesa);
    var mesasMap = lerMesasMap_();
    var mesa = mesasMap[num] || { numero: num, itens: [], pagosParciais: [], total: 0, cliente: '' };
    mesa.cliente = limparNomeCliente_(nomeCliente);
    gravarMesaNoSheet_(mesa);
    return lerMesasMap_();
  } finally {
    lock.releaseLock();
  }
}

function adicionarItemMesa(numeroMesa, produto, quantidade, nomeClienteOpcional, usuarioOperador, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var num = formatarNumeroMesa_(numeroMesa);
    var qtdAdd = Math.max(1, parseInt(quantidade || 1, 10) || 1);
    var mesasMap = lerMesasMap_();
    var mesa = mesasMap[num] || { numero: num, itens: [], pagosParciais: [], total: 0, cliente: '' };

    if (nomeClienteOpcional !== undefined && nomeClienteOpcional !== null) {
      mesa.cliente = limparNomeCliente_(nomeClienteOpcional);
    }

    var listaProd = listarProdutosComEstoque_(mesasMap);
    var prodSheet = null;
    for (var p = 0; p < listaProd.length; p++) {
      if (String(listaProd[p].id) === String(produto.id) || String(listaProd[p].nome).toLowerCase() === String(produto.nome).toLowerCase()) {
        prodSheet = listaProd[p];
        break;
      }
    }

    var idProd = prodSheet ? prodSheet.id : String(produto.id);
    var nomeProd = prodSheet ? prodSheet.nome : String(produto.nome);
    var precoProd = prodSheet ? normalizarPrecoMoeda_(prodSheet.preco) : normalizarPrecoMoeda_(produto.preco || 0);

    if (prodSheet && qtdAdd > prodSheet.estoqueDisponivel) {
      throw new Error('Estoque insuficiente para "' + nomeProd + '". Disponivel: ' + prodSheet.estoqueDisponivel + ' un.');
    }

    var encontrado = false;
    for (var i = 0; i < mesa.itens.length; i++) {
      if (String(mesa.itens[i].id) === String(idProd)) {
        mesa.itens[i].qtd = Number(mesa.itens[i].qtd || 0) + qtdAdd;
        mesa.itens[i].preco = precoProd;
        mesa.itens[i].subtotal = Number((mesa.itens[i].qtd * precoProd).toFixed(2));
        encontrado = true;
        break;
      }
    }

    if (!encontrado) {
      mesa.itens.push({
        id: idProd,
        nome: nomeProd,
        preco: precoProd,
        qtd: qtdAdd,
        subtotal: Number((qtdAdd * precoProd).toFixed(2))
      });
    }

    var calc = calcularTotaisMesa_(mesa.itens, mesa.pagosParciais);
    mesa.total = calc.saldoRestante;

    gravarMesaNoSheet_(mesa);
    var novasMesas = lerMesasMap_();
    return {
      mesas: novasMesas,
      produtos: listarProdutosComEstoque_(novasMesas)
    };
  } finally {
    lock.releaseLock();
  }
}

function removerItemMesa(numeroMesa, produtoId, nomeClienteOpcional, usuarioOperador, justificativa, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  var justificativaLimpa = String(justificativa || '').trim();
  if (!justificativaLimpa) {
    throw new Error('Informe a justificativa para remover o item da comanda.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var num = formatarNumeroMesa_(numeroMesa);
    var mesasMap = lerMesasMap_();
    var mesa = mesasMap[num] || { numero: num, itens: [], pagosParciais: [], total: 0, cliente: '' };

    if (nomeClienteOpcional !== undefined && nomeClienteOpcional !== null) {
      mesa.cliente = limparNomeCliente_(nomeClienteOpcional);
    }

    var itemRemovido = null;
    var novosItens = [];
    for (var i = 0; i < mesa.itens.length; i++) {
      if (String(mesa.itens[i].id) !== String(produtoId)) {
        novosItens.push(mesa.itens[i]);
      } else {
        itemRemovido = mesa.itens[i];
      }
    }

    mesa.itens = novosItens;
    var calc = calcularTotaisMesa_(mesa.itens, mesa.pagosParciais);
    mesa.total = calc.saldoRestante;

    gravarMesaNoSheet_(mesa);

    if (itemRemovido) {
      var shProd = getSpreadsheet_().getSheetByName(NOME_ABA_PRODUTOS);
      var saldoFisico = '';
      if (shProd && shProd.getLastRow() >= 2) {
        var headers = shProd.getRange(1, 1, 1, shProd.getLastColumn()).getValues()[0];
        var mapaCol = {};
        for (var c = 0; c < headers.length; c++) {
          var k = normalizarHeader_(headers[c]);
          if (k && mapaCol[k] === undefined) mapaCol[k] = c;
        }
        var colId = mapaCol['id'] !== undefined ? mapaCol['id'] : 0;
        var colEst = mapaCol['estoque'] !== undefined ? mapaCol['estoque'] : 4;
        var rowsProd = shProd.getRange(2, 1, shProd.getLastRow() - 1, shProd.getLastColumn()).getValues();
        for (var r = 0; r < rowsProd.length; r++) {
          if (String(rowsProd[r][colId]) === String(itemRemovido.id)) {
            saldoFisico = Math.max(0, parseInt(rowsProd[r][colEst] || 0, 10) || 0);
            break;
          }
        }
      }

      var agora = new Date();
      var tz = Session.getScriptTimeZone();
      getSpreadsheet_().getSheetByName(NOME_ABA_ESTOQUE_MOV).appendRow([
        'MOV-' + agora.getTime(),
        Utilities.formatDate(agora, tz, 'dd/MM/yyyy'),
        Utilities.formatDate(agora, tz, 'HH:mm:ss'),
        String(itemRemovido.id || ''),
        String(itemRemovido.nome || ''),
        'ESTORNO_COMANDA',
        Number(itemRemovido.qtd || 0),
        saldoFisico,
        saldoFisico,
        String(usuarioOperador || 'PDV'),
        'Mesa ' + num + ' - Justificativa: ' + justificativaLimpa
      ]);
    }

    var novasMesas = lerMesasMap_();
    return {
      mesas: novasMesas,
      produtos: listarProdutosComEstoque_(novasMesas)
    };
  } finally {
    lock.releaseLock();
  }
}

function registrarPagamentoParcialMesa(numeroMesa, dadosParcial, usuarioOperador, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  var cfg = dadosParcial || {};
  var operadorEfetivo = usuarioOperador || cfg.usuarioOperador;
  exigirTesteLiberado_(operadorEfetivo, codigoLink || cfg.codigoLink);
  var sessaoAberta = exigirCaixaAberto_(operadorEfetivo, cfg.perfilOperador);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    garantirEstruturaPlanilha_();
    var num = formatarNumeroMesa_(numeroMesa);
    var mesasMap = lerMesasMap_();
    var mesa = mesasMap[num];

    if (!mesa || !Array.isArray(mesa.itens) || mesa.itens.length === 0) {
      throw new Error('A mesa ' + num + ' nao possui itens para pagamento parcial.');
    }

    var calcAtual = calcularTotaisMesa_(mesa.itens, mesa.pagosParciais);
    var saldoAtual = calcAtual.saldoRestante;
    if (saldoAtual <= 0.009) {
      throw new Error('O saldo restante da mesa ' + num + ' ja esta quitado. Use "Fechar Mesa / Receber".');
    }

    var valorInformado = normalizarPrecoMoeda_(cfg.valorPago || 0);
    if (valorInformado <= 0) {
      throw new Error('Informe um valor maior que zero para o pagamento parcial.');
    }
    if (valorInformado > saldoAtual + 0.009) {
      throw new Error('O valor (' + valorInformado.toFixed(2) + ') e maior que o saldo restante da mesa (' + saldoAtual.toFixed(2) + ').');
    }

    var formaRaw = String(cfg.forma || 'Dinheiro').trim();
    var formaLower = formaRaw.toLowerCase();
    var formaPadrao = formaLower === 'pix'
      ? 'Pix'
      : ((formaLower === 'cartão' || formaLower === 'cartao') ? 'Cartão' : 'Dinheiro');

    var troco = 0;
    var valorNoCaixa = valorInformado;
    if (formaPadrao === 'Dinheiro' && cfg.valorRecebidoEmMao !== undefined && cfg.valorRecebidoEmMao !== null && String(cfg.valorRecebidoEmMao) !== '') {
      var recebidoMao = normalizarPrecoMoeda_(cfg.valorRecebidoEmMao || 0);
      if (recebidoMao > valorInformado + 0.009) {
        troco = Number((recebidoMao - valorInformado).toFixed(2));
      }
    }

    var nomePagador = limparNomeCliente_(cfg.clientePagador) || 'Cliente Parcial';
    var agora = new Date();
    var tz = Session.getScriptTimeZone();
    var dataStr = Utilities.formatDate(agora, tz, 'dd/MM/yyyy');
    var horaStr = Utilities.formatDate(agora, tz, 'HH:mm:ss');
    var idParc = 'PARC-' + agora.getTime();
    var tagSessao = sessaoAberta ? ' [SESSAO:' + sessaoAberta.idSessao + ']' : '';

    var shVendas = getSpreadsheet_().getSheetByName(NOME_ABA_VENDAS);
    shVendas.appendRow([
      idParc,
      dataStr,
      horaStr,
      num,
      formaPadrao,
      valorNoCaixa,
      'Mesa ' + num + ' (Parcial)',
      'Cliente: ' + nomePagador + tagSessao
    ]);

    var pagosAtualizados = (mesa.pagosParciais || []).concat([{
      id: idParc,
      cliente: nomePagador,
      forma: formaPadrao,
      valor: valorNoCaixa,
      hora: horaStr
    }]);

    mesa.pagosParciais = pagosAtualizados;
    var calcNovo = calcularTotaisMesa_(mesa.itens, mesa.pagosParciais);
    mesa.total = calcNovo.saldoRestante;
    gravarMesaNoSheet_(mesa);

    var novasMesas = lerMesasMap_();
    return {
      mesas: novasMesas,
      produtos: listarProdutosComEstoque_(novasMesas),
      parcial: {
        id: idParc,
        mesa: num,
        clientePagador: nomePagador,
        forma: formaPadrao,
        valorPago: valorNoCaixa,
        troco: troco,
        totalBruto: calcNovo.totalBruto,
        totalPagoParcial: calcNovo.totalPagoParcial,
        saldoRestante: calcNovo.saldoRestante
      }
    };
  } finally {
    lock.releaseLock();
  }
}

function cadastrarProduto(nome, categoria, preco, estoqueInicial, estoqueMinimo, usuarioOperador, codigoLink, extraDados) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  garantirEstruturaPlanilha_();

  var dadosObj = (extraDados && typeof extraDados === 'object') ? extraDados : {};
  var nomeLimpo = String(nome !== undefined ? nome : (dadosObj.nome || '')).trim();
  var categoriaLimpa = String(categoria !== undefined ? categoria : (dadosObj.categoria || 'Cardapio')).trim() || 'Cardapio';

  var precoBruto = (preco !== undefined && preco !== null && String(preco).trim() !== '')
    ? preco
    : (dadosObj.preco !== undefined ? dadosObj.preco : (dadosObj.valor || 0));

  var estIniBruto = (estoqueInicial !== undefined && estoqueInicial !== null && String(estoqueInicial).trim() !== '')
    ? estoqueInicial
    : (dadosObj.estoqueInicial !== undefined ? dadosObj.estoqueInicial : (dadosObj.estoque !== undefined ? dadosObj.estoque : 0));

  var estMinBruto = (estoqueMinimo !== undefined && estoqueMinimo !== null && String(estoqueMinimo).trim() !== '')
    ? estoqueMinimo
    : (dadosObj.estoqueMinimo !== undefined ? dadosObj.estoqueMinimo : (dadosObj.estoque_minimo !== undefined ? dadosObj.estoque_minimo : (dadosObj.minimo !== undefined ? dadosObj.minimo : 5)));

  if (!nomeLimpo) {
    throw new Error('Informe o nome do produto.');
  }

  var precoNum = normalizarPrecoMoeda_(precoBruto);
  var estIni = Math.max(0, parseInt(String(estIniBruto).replace(/\D/g, ''), 10) || 0);
  var estMin = Math.max(0, parseInt(String(estMinBruto).replace(/\D/g, ''), 10) || 0);

  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_PRODUTOS);
  var lastCol = Math.max(sh.getLastColumn(), 6);
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var mapaCol = {};
  for (var c = 0; c < headers.length; c++) {
    var k = normalizarHeader_(headers[c]);
    if (k && mapaCol[k] === undefined) mapaCol[k] = c;
  }

  var id = 'PROD-' + new Date().getTime();
  var linha = [];
  for (var col = 0; col < lastCol; col++) {
    linha.push('');
  }

  var colId = mapaCol['id'] !== undefined ? mapaCol['id'] : 0;
  var colNome = mapaCol['nome'] !== undefined ? mapaCol['nome'] : 1;
  var colCat = mapaCol['categoria'] !== undefined ? mapaCol['categoria'] : 2;
  var colPreco = mapaCol['preco'] !== undefined ? mapaCol['preco'] : 3;
  var colEst = mapaCol['estoque'] !== undefined ? mapaCol['estoque'] : 4;
  var colMin = mapaCol['estoqueminimo'] !== undefined ? mapaCol['estoqueminimo'] : 5;

  linha[colId] = id;
  linha[colNome] = nomeLimpo;
  linha[colCat] = categoriaLimpa;
  linha[colPreco] = precoNum;
  linha[colEst] = estIni;
  linha[colMin] = estMin;

  sh.appendRow(linha);

  if (estIni > 0) {
    var agora = new Date();
    var tz = Session.getScriptTimeZone() || 'America/Fortaleza';
    getSpreadsheet_().getSheetByName(NOME_ABA_ESTOQUE_MOV).appendRow([
      'MOV-' + agora.getTime(),
      Utilities.formatDate(agora, tz, 'dd/MM/yyyy'),
      Utilities.formatDate(agora, tz, 'HH:mm:ss'),
      id,
      nomeLimpo,
      'ENTRADA',
      estIni,
      0,
      estIni,
      String(usuarioOperador || 'CADASTRO'),
      'Estoque inicial'
    ]);
  }

  SpreadsheetApp.flush();
  return listarProdutosComEstoque_();
}

function editarProdutoSistema(dados, usuarioOperador, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  garantirEstruturaPlanilha_();
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_PRODUTOS);
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2) throw new Error('Nenhum produto cadastrado.');

  var id = String((dados && dados.id) || '').trim();
  var nome = String((dados && dados.nome) || '').trim();
  var categoria = String((dados && dados.categoria) || 'Cardapio').trim();
  var precoNum = normalizarPrecoMoeda_((dados && dados.preco) || 0);
  var estMin = Math.max(0, parseInt((dados && dados.estoqueMinimo !== undefined && dados.estoqueMinimo !== '') ? dados.estoqueMinimo : 5, 10) || 0);

  if (!id) throw new Error('ID do produto nao informado.');
  if (!nome) throw new Error('Nome do produto e obrigatorio.');
  if (!categoria) throw new Error('Categoria do produto e obrigatoria.');
  if (isNaN(precoNum) || precoNum <= 0) throw new Error('Preco de venda deve ser maior que zero.');

  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var mapaCol = {};
  for (var c = 0; c < headers.length; c++) {
    var k = normalizarHeader_(headers[c]);
    if (k && mapaCol[k] === undefined) mapaCol[k] = c;
  }

  var colId = mapaCol['id'] !== undefined ? mapaCol['id'] : 0;
  var colNome = mapaCol['nome'] !== undefined ? mapaCol['nome'] : 1;
  var colCat = mapaCol['categoria'] !== undefined ? mapaCol['categoria'] : 2;
  var colPreco = mapaCol['preco'] !== undefined ? mapaCol['preco'] : 3;
  var colMin = mapaCol['estoqueminimo'] !== undefined ? mapaCol['estoqueminimo'] : 5;

  var rows = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  for (var r = 0; r < rows.length; r++) {
    if (String(rows[r][colId]) === id) {
      var linhaSheet = r + 2;
      sh.getRange(linhaSheet, colNome + 1).setValue(nome);
      sh.getRange(linhaSheet, colCat + 1).setValue(categoria);
      sh.getRange(linhaSheet, colPreco + 1).setValue(precoNum);
      if (colMin !== undefined) {
        sh.getRange(linhaSheet, colMin + 1).setValue(estMin);
      }
      SpreadsheetApp.flush();
      return listarProdutosComEstoque_();
    }
  }

  throw new Error('Produto nao encontrado.');
}

function excluirProdutoSistema(produtoId, usuarioOperador, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  garantirEstruturaPlanilha_();
  var id = String(produtoId || '').trim();
  if (!id) throw new Error('ID do produto nao informado.');

  var mesasMap = lerMesasMap_();
  var mesasComItem = [];
  Object.keys(mesasMap).forEach(function(num) {
    var m = mesasMap[num];
    if (m && Array.isArray(m.itens)) {
      var tem = m.itens.some(function(it) { return String(it.id) === id; });
      if (tem) mesasComItem.push(num);
    }
  });
  if (mesasComItem.length > 0) {
    throw new Error('Este produto esta lancado na(s) mesa(s): ' + mesasComItem.join(', ') + '. Remova das mesas antes de excluir.');
  }

  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_PRODUTOS);
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2) return listarProdutosComEstoque_();

  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var mapaCol = {};
  for (var c = 0; c < headers.length; c++) {
    var k = normalizarHeader_(headers[c]);
    if (k && mapaCol[k] === undefined) mapaCol[k] = c;
  }
  var colId = mapaCol['id'] !== undefined ? mapaCol['id'] : 0;

  var rows = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  for (var r = 0; r < rows.length; r++) {
    if (String(rows[r][colId]) === id) {
      sh.deleteRow(r + 2);
      SpreadsheetApp.flush();
      break;
    }
  }

  return listarProdutosComEstoque_();
}

function movimentarEstoque(produtoId, tipoMov, quantidade, operador, observacao, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(operador, codigoLink);
  garantirEstruturaPlanilha_();
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_PRODUTOS);
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2) throw new Error('Nenhum produto cadastrado.');

  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var mapaCol = {};
  for (var c = 0; c < headers.length; c++) {
    var k = normalizarHeader_(headers[c]);
    if (k && mapaCol[k] === undefined) mapaCol[k] = c;
  }

  var colId = mapaCol['id'] !== undefined ? mapaCol['id'] : 0;
  var colNome = mapaCol['nome'] !== undefined ? mapaCol['nome'] : 1;
  var colEst = mapaCol['estoque'] !== undefined ? mapaCol['estoque'] : 4;

  var rows = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  for (var r = 0; r < rows.length; r++) {
    if (String(rows[r][colId]) === String(produtoId)) {
      var saldoAnt = Math.max(0, parseInt(rows[r][colEst] || 0, 10) || 0);
      var qtd = Math.max(0, parseInt(quantidade || 0, 10) || 0);
      var tipo = String(tipoMov || 'ENTRADA').toUpperCase();
      var saldoNovo = saldoAnt;

      if (tipo === 'ENTRADA') {
        saldoNovo = saldoAnt + qtd;
      } else if (tipo === 'AJUSTE') {
        saldoNovo = qtd;
      } else if (tipo === 'PERDA' || tipo === 'SAIDA') {
        saldoNovo = Math.max(0, saldoAnt - qtd);
      }

      sh.getRange(r + 2, colEst + 1).setValue(saldoNovo);

      var agora = new Date();
      var tz = Session.getScriptTimeZone();
      getSpreadsheet_().getSheetByName(NOME_ABA_ESTOQUE_MOV).appendRow([
        'MOV-' + agora.getTime(),
        Utilities.formatDate(agora, tz, 'dd/MM/yyyy'),
        Utilities.formatDate(agora, tz, 'HH:mm:ss'),
        String(rows[r][colId]),
        String(rows[r][colNome]),
        tipo,
        qtd,
        saldoAnt,
        saldoNovo,
        String(operador || 'ADM'),
        String(observacao || '')
      ]);

      return listarProdutosComEstoque_();
    }
  }

  throw new Error('Produto nao encontrado.');
}

function baixarEstoqueItensVendidos_(itensVendidos, idVenda, mesaNum, operador) {
  if (!Array.isArray(itensVendidos) || itensVendidos.length === 0) return;
  garantirEstruturaPlanilha_();
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_PRODUTOS);
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2) return;

  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var mapaCol = {};
  for (var c = 0; c < headers.length; c++) {
    var k = normalizarHeader_(headers[c]);
    if (k && mapaCol[k] === undefined) mapaCol[k] = c;
  }

  var colId = mapaCol['id'] !== undefined ? mapaCol['id'] : 0;
  var colNome = mapaCol['nome'] !== undefined ? mapaCol['nome'] : 1;
  var colEst = mapaCol['estoque'] !== undefined ? mapaCol['estoque'] : 4;
  var rows = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();

  var agora = new Date();
  var tz = Session.getScriptTimeZone();
  var shMov = getSpreadsheet_().getSheetByName(NOME_ABA_ESTOQUE_MOV);

  for (var i = 0; i < itensVendidos.length; i++) {
    var it = itensVendidos[i];
    var qtdVendida = Math.max(0, parseInt(it.qtd || 0, 10) || 0);
    if (qtdVendida <= 0) continue;

    for (var r = 0; r < rows.length; r++) {
      var bateId = String(rows[r][colId]) === String(it.id);
      var bateNome = String(rows[r][colNome]).trim().toLowerCase() === String(it.nome || '').trim().toLowerCase();
      if (bateId || bateNome) {
        var saldoAnt = Math.max(0, parseInt(rows[r][colEst] || 0, 10) || 0);
        var saldoNovo = Math.max(0, saldoAnt - qtdVendida);
        sh.getRange(r + 2, colEst + 1).setValue(saldoNovo);
        rows[r][colEst] = saldoNovo;

        shMov.appendRow([
          'MOV-' + agora.getTime() + '-' + i,
          Utilities.formatDate(agora, tz, 'dd/MM/yyyy'),
          Utilities.formatDate(agora, tz, 'HH:mm:ss'),
          String(rows[r][colId]),
          String(rows[r][colNome]),
          'VENDA',
          qtdVendida,
          saldoAnt,
          saldoNovo,
          String(operador || 'PDV'),
          'Venda #' + idVenda + ' (Mesa ' + mesaNum + ')'
        ]);
        break;
      }
    }
  }
}

function fecharMesaDividida(numeroMesa, dadosFechamento, codigoLink) {
  var cfg = dadosFechamento || {};
  var codigoEfetivo = codigoLink || cfg.codigoLink;
  exigirLinkDemoValido_(codigoEfetivo, false);
  exigirTesteLiberado_(cfg.usuarioOperador, codigoEfetivo);
  var sessaoAberta = exigirCaixaAberto_(cfg.usuarioOperador, cfg.perfilOperador);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    garantirEstruturaPlanilha_();
    var num = formatarNumeroMesa_(numeroMesa);
    var mesasMap = lerMesasMap_();
    var mesa = mesasMap[num];

    if (!mesa || !Array.isArray(mesa.itens) || mesa.itens.length === 0) {
      throw new Error('A mesa ' + num + ' nao possui itens em aberto.');
    }

    var calcMesa = calcularTotaisMesa_(mesa.itens, mesa.pagosParciais);
    var saldoRestanteMesa = calcMesa.saldoRestante;
    var pagosParciaisAnteriores = Array.isArray(mesa.pagosParciais) ? mesa.pagosParciais : [];

    var pix = normalizarPrecoMoeda_(cfg.pix || 0);
    var dinheiroEntregue = normalizarPrecoMoeda_(cfg.dinheiro || 0);
    var cartao = normalizarPrecoMoeda_(cfg.cartao || 0);
    var fiadosEntrada = Array.isArray(cfg.fiados) ? cfg.fiados : [];
    var clienteMesa = limparNomeCliente_(cfg.clienteMesa || mesa.cliente || '');

    var totalFiado = 0;
    for (var f = 0; f < fiadosEntrada.length; f++) {
      totalFiado += normalizarPrecoMoeda_(fiadosEntrada[f].valor || 0);
    }
    totalFiado = Number(totalFiado.toFixed(2));

    var pagosSemDinheiro = Number((pix + cartao + totalFiado).toFixed(2));
    var dinheiroNecessario = Math.max(0, Number((saldoRestanteMesa - pagosSemDinheiro).toFixed(2)));
    var troco = dinheiroEntregue > dinheiroNecessario + 0.009
      ? Number((dinheiroEntregue - dinheiroNecessario).toFixed(2))
      : 0;
    var dinheiroNoCaixa = Number(Math.min(dinheiroEntregue, dinheiroNecessario).toFixed(2));

    var agora = new Date();
    var tz = Session.getScriptTimeZone();
    var dataStr = Utilities.formatDate(agora, tz, 'dd/MM/yyyy');
    var horaStr = Utilities.formatDate(agora, tz, 'HH:mm:ss');
    var idVenda = 'VND-' + agora.getTime();
    var tagSessao = sessaoAberta ? ' [SESSAO:' + sessaoAberta.idSessao + ']' : '';

    var itensCopia = mesa.itens.map(function(x) {
      var qtd = Number(x.qtd || 1);
      var preco = normalizarPrecoMoeda_(x.preco || 0);
      var sub = x.subtotal !== undefined ? normalizarPrecoMoeda_(x.subtotal) : Number((qtd * preco).toFixed(2));
      return {
        id: String(x.id || ''),
        nome: String(x.nome || ''),
        preco: preco,
        qtd: qtd,
        subtotal: Number(sub.toFixed(2))
      };
    });

    var itensJsonString = JSON.stringify(itensCopia);
    var detalhesItens = itensCopia.map(function(x) { return x.qtd + 'x ' + x.nome; }).join(', ') + tagSessao;

    var shVendas = getSpreadsheet_().getSheetByName(NOME_ABA_VENDAS);
    if (pix > 0) {
      shVendas.appendRow([idVenda, dataStr, horaStr, num, 'Pix', pix, 'Mesa ' + num, detalhesItens]);
    }
    if (dinheiroNoCaixa > 0) {
      shVendas.appendRow([idVenda, dataStr, horaStr, num, 'Dinheiro', dinheiroNoCaixa, 'Mesa ' + num, detalhesItens]);
    }
    if (cartao > 0) {
      shVendas.appendRow([idVenda, dataStr, horaStr, num, 'Cartão', cartao, 'Mesa ' + num, detalhesItens]);
    }

    var shFiado = getSpreadsheet_().getSheetByName(NOME_ABA_FIADO);
    var fiadosCriados = [];
    for (var i = 0; i < fiadosEntrada.length; i++) {
      var itemF = fiadosEntrada[i];
      var valF = normalizarPrecoMoeda_(itemF.valor || 0);
      if (valF <= 0) continue;
      var nomeCli = limparNomeCliente_(itemF.cliente) || clienteMesa || 'Cliente';
      var obsF = String(itemF.observacao || '').trim();
      var idFiado = 'FDO-' + agora.getTime() + '-' + (i + 1);
      shFiado.appendRow([
        idFiado,
        dataStr,
        horaStr,
        num,
        nomeCli,
        obsF,
        valF,
        'ABERTO',
        itensJsonString,
        '',
        ''
      ]);
      fiadosCriados.push({
        id: idFiado,
        cliente: nomeCli,
        valor: valF,
        observacao: obsF,
        itens: itensCopia
      });
    }

    baixarEstoqueItensVendidos_(itensCopia, idVenda, num, cfg.usuarioOperador || 'PDV');

    gravarMesaNoSheet_({ numero: num, itens: [], pagosParciais: [], total: 0, cliente: '' });
    var novasMesas = lerMesasMap_();

    return {
      mesas: novasMesas,
      produtos: listarProdutosComEstoque_(novasMesas),
      resumo: {
        idVenda: idVenda,
        mesa: num,
        clienteMesa: clienteMesa,
        data: dataStr,
        hora: horaStr,
        itens: itensCopia,
        totalBruto: calcMesa.totalBruto,
        totalPagoParcial: calcMesa.totalPagoParcial,
        pagosParciais: pagosParciaisAnteriores,
        total: saldoRestanteMesa,
        pix: pix,
        dinheiro: dinheiroNoCaixa,
        troco: troco,
        cartao: cartao,
        fiados: fiadosCriados,
        totalFiado: totalFiado
      }
    };
  } finally {
    lock.releaseLock();
  }
}

function obterFiadosAbertos() {
  garantirEstruturaPlanilha_();
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_FIADO);
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2) return [];

  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var mapaCol = {};
  for (var c = 0; c < headers.length; c++) {
    var k = normalizarHeader_(headers[c]);
    if (k && mapaCol[k] === undefined) mapaCol[k] = c;
  }

  var colId = mapaCol['id'] !== undefined ? mapaCol['id'] : 0;
  var colData = mapaCol['data'] !== undefined ? mapaCol['data'] : 1;
  var colHora = mapaCol['hora'] !== undefined ? mapaCol['hora'] : 2;
  var colMesa = mapaCol['mesa'] !== undefined ? mapaCol['mesa'] : 3;
  var colCliente = mapaCol['cliente'] !== undefined ? mapaCol['cliente'] : 4;
  var colObs = mapaCol['observacao'] !== undefined ? mapaCol['observacao'] : 5;
  var colValor = mapaCol['valortotal'] !== undefined ? mapaCol['valortotal'] : (mapaCol['valor'] !== undefined ? mapaCol['valor'] : 6);
  var colStatus = mapaCol['status'] !== undefined ? mapaCol['status'] : 7;
  var colItens = mapaCol['itensjson'] !== undefined ? mapaCol['itensjson'] : (mapaCol['itens'] !== undefined ? mapaCol['itens'] : 8);

  var rows = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var lista = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r[colId] && !r[colCliente]) continue;
    var status = String(r[colStatus] || 'ABERTO').trim().toUpperCase();
    var valor = normalizarPrecoMoeda_(r[colValor] || 0);
    if (status === 'PAGO' || status === 'QUITADO' || valor <= 0) continue;

    var rawData = r[colData];
    var rawHora = r[colHora];
    var dataFmt = rawData instanceof Date ? Utilities.formatDate(rawData, Session.getScriptTimeZone(), 'dd/MM/yyyy') : String(rawData || '');
    var horaFmt = rawHora instanceof Date ? Utilities.formatDate(rawHora, Session.getScriptTimeZone(), 'HH:mm:ss') : String(rawHora || '');

    var rawItens = r[colItens];
    var itensParsed = parseItensJson_(rawItens);

    lista.push({
      id: String(r[colId] || ('FDO-' + (i + 1))),
      data: dataFmt,
      hora: horaFmt,
      mesa: formatarNumeroMesa_(r[colMesa] || '01'),
      cliente: limparNomeCliente_(r[colCliente]) || String(r[colCliente] || ''),
      observacao: String(r[colObs] || ''),
      total: valor,
      status: status,
      itens: itensParsed,
      itensJson: typeof rawItens === 'string' ? rawItens : JSON.stringify(itensParsed)
    });
  }
  return lista;
}

function abaterFiado(idFiado, valorPago, formaPagamento, usuarioOperador, codigoLink, perfilOperador) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  var sessaoAberta = exigirCaixaAberto_(usuarioOperador, perfilOperador);
  garantirEstruturaPlanilha_();
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_FIADO);
  var lastRow = sh.getLastRow();
  if (lastRow < 2) throw new Error('Registro de fiado nao encontrado.');

  var rows = sh.getRange(2, 1, lastRow - 1, 11).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(idFiado)) {
      var saldoAtual = normalizarPrecoMoeda_(rows[i][6] || 0);
      var pago = normalizarPrecoMoeda_(valorPago || 0);
      if (pago <= 0) throw new Error('Valor de pagamento invalido.');
      if (pago > saldoAtual + 0.009) throw new Error('Valor maior que o saldo devedor.');

      var novoSaldo = Math.max(0, Number((saldoAtual - pago).toFixed(2)));
      var quitouTotal = novoSaldo <= 0.009;
      var agora = new Date();
      var tz = Session.getScriptTimeZone();
      var dataStr = Utilities.formatDate(agora, tz, 'dd/MM/yyyy');
      var horaStr = Utilities.formatDate(agora, tz, 'HH:mm:ss');
      var tagSessao = sessaoAberta ? ' [SESSAO:' + sessaoAberta.idSessao + ']' : '';

      sh.getRange(i + 2, 7).setValue(novoSaldo);
      sh.getRange(i + 2, 8).setValue(quitouTotal ? 'PAGO' : 'ABERTO');
      sh.getRange(i + 2, 10).setValue(String(formaPagamento || 'Dinheiro'));
      sh.getRange(i + 2, 11).setValue(dataStr + ' ' + horaStr);

      var shVendas = getSpreadsheet_().getSheetByName(NOME_ABA_VENDAS);
      shVendas.appendRow([
        'FDO-PG-' + agora.getTime(),
        dataStr,
        horaStr,
        String(rows[i][3] || ''),
        String(formaPagamento || 'Dinheiro'),
        pago,
        'Fiado: ' + String(rows[i][4] || ''),
        (quitouTotal ? 'Quitacao total' : 'Abatimento parcial') + tagSessao
      ]);

      return {
        fiados: obterFiadosAbertos(),
        quitouTotal: quitouTotal,
        valorPago: pago,
        novoSaldo: novoSaldo
      };
    }
  }

  throw new Error('Fiado nao encontrado.');
}

function obterResumoCaixaHoje() {
  garantirEstruturaPlanilha_();
  var agora = new Date();
  var tz = Session.getScriptTimeZone();
  var hojeStr = Utilities.formatDate(agora, tz, 'dd/MM/yyyy');

  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_VENDAS);
  var lastRow = sh.getLastRow();
  var dinheiro = 0;
  var pix = 0;
  var cartao = 0;
  var qtd = 0;

  if (lastRow >= 2) {
    var rows = sh.getRange(2, 1, lastRow - 1, 8).getValues();
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      var dStr = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'dd/MM/yyyy') : String(r[1] || '').trim();
      if (dStr !== hojeStr) continue;
      var forma = normalizarTextoChave_(r[4]);
      var val = normalizarPrecoMoeda_(r[5] || 0);
      if (val <= 0) continue;
      if (forma === 'dinheiro') dinheiro += val;
      else if (forma === 'pix') pix += val;
      else if (forma === 'cartao') cartao += val;
      qtd++;
    }
  }

  var totalDia = Number((dinheiro + pix + cartao).toFixed(2));
  return {
    data: hojeStr,
    dinheiro: Number(dinheiro.toFixed(2)),
    pix: Number(pix.toFixed(2)),
    cartao: Number(cartao.toFixed(2)),
    qtdVendas: qtd,
    totalDia: totalDia
  };
}

function obterRelatorioGeral(filtroData) {
  garantirEstruturaPlanilha_();
  var agora = new Date();
  var tz = Session.getScriptTimeZone();
  var hojeStr = Utilities.formatDate(agora, tz, 'dd/MM/yyyy');
  var filtroLimpo = String(filtroData || '').trim();

  var shVendas = getSpreadsheet_().getSheetByName(NOME_ABA_VENDAS);
  var vendasLista = [];
  var pixTotal = 0;
  var dinheiroTotal = 0;
  var cartaoTotal = 0;

  if (shVendas.getLastRow() >= 2) {
    var vRows = shVendas.getRange(2, 1, shVendas.getLastRow() - 1, 8).getValues();
    for (var i = 0; i < vRows.length; i++) {
      var r = vRows[i];
      if (!r[0] && !r[5]) continue;
      var dStr = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'dd/MM/yyyy') : String(r[1] || '').trim();
      var hStr = r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'HH:mm:ss') : String(r[2] || '').trim();
      if (filtroLimpo && dStr !== filtroLimpo) continue;

      var forma = String(r[4] || '').trim();
      var val = normalizarPrecoMoeda_(r[5] || 0);
      var fLower = normalizarTextoChave_(forma);

      if (fLower === 'pix') pixTotal += val;
      else if (fLower === 'dinheiro') dinheiroTotal += val;
      else if (fLower === 'cartao') cartaoTotal += val;

      vendasLista.push({
        id: String(r[0] || ''),
        data: dStr,
        hora: hStr,
        mesa: String(r[3] || ''),
        forma: forma,
        valor: val,
        origem: String(r[6] || '')
      });
    }
  }

  var shFiado = getSpreadsheet_().getSheetByName(NOME_ABA_FIADO);
  var fiadosLista = [];
  var fiadoAbertoTotal = 0;

  if (shFiado.getLastRow() >= 2) {
    var fRows = shFiado.getRange(2, 1, shFiado.getLastRow() - 1, 11).getValues();
    for (var j = 0; j < fRows.length; j++) {
      var fr = fRows[j];
      if (!fr[0]) continue;
      var fdStr = fr[1] instanceof Date ? Utilities.formatDate(fr[1], tz, 'dd/MM/yyyy') : String(fr[1] || '').trim();
      var fhStr = fr[2] instanceof Date ? Utilities.formatDate(fr[2], tz, 'HH:mm:ss') : String(fr[2] || '').trim();
      if (filtroLimpo && fdStr !== filtroLimpo) continue;

      var st = String(fr[7] || 'ABERTO').trim().toUpperCase();
      var fVal = normalizarPrecoMoeda_(fr[6] || 0);
      var pago = st === 'PAGO' || st === 'QUITADO';
      if (!pago && fVal > 0) {
        fiadoAbertoTotal += fVal;
      }

      fiadosLista.push({
        id: String(fr[0]),
        data: fdStr,
        hora: fhStr,
        mesa: String(fr[3] || ''),
        cliente: limparNomeCliente_(fr[4]) || String(fr[4] || ''),
        valor: fVal,
        status: st,
        formaPagamentoQuitacao: String(fr[9] || '')
      });
    }
  }

  return {
    hoje: hojeStr,
    filtroAplicado: filtroLimpo || 'TODOS',
    tiposVenda: {
      dinheiro: Number(dinheiroTotal.toFixed(2)),
      pix: Number(pixTotal.toFixed(2)),
      cartao: Number(cartaoTotal.toFixed(2)),
      fiadoAberto: Number(fiadoAbertoTotal.toFixed(2))
    },
    fiados: fiadosLista,
    vendas: vendasLista
  };
}

function listarUsuariosSistema() {
  garantirEstruturaPlanilha_();
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_USUARIOS);
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  var rows = sh.getRange(2, 1, lastRow - 1, 5).getValues();
  var lista = [];
  for (var i = 0; i < rows.length; i++) {
    if (!rows[i][1]) continue;
    var atStr = String(rows[i][4] || 'SIM').trim().toUpperCase();
    lista.push({
      id: String(rows[i][0] || ('USR-' + (i + 1))),
      usuario: String(rows[i][1] || '').trim(),
      senha: String(rows[i][2] || ''),
      perfil: String(rows[i][3] || 'ATENDENTE').trim().toUpperCase(),
      ativo: !(atStr === 'NAO' || atStr === 'INATIVO' || atStr === 'FALSE')
    });
  }
  return lista;
}

function salvarUsuarioSistema(dados, usuarioOperador, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  garantirEstruturaPlanilha_();
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_USUARIOS);
  var id = String((dados && dados.id) || '').trim();
  var usuario = String((dados && dados.usuario) || '').trim();
  var senha = String((dados && dados.senha) || '').trim();
  var perfil = String((dados && dados.perfil) || 'ATENDENTE').trim().toUpperCase();
  var ativoStr = (dados && dados.ativo === false) ? 'NAO' : 'SIM';

  if (!usuario || !senha) throw new Error('Usuario e senha sao obrigatorios.');

  var lastRow = sh.getLastRow();
  if (id && lastRow >= 2) {
    var rows = sh.getRange(2, 1, lastRow - 1, 5).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === id) {
        sh.getRange(i + 2, 1, 1, 5).setValues([[id, usuario, senha, perfil, ativoStr]]);
        return listarUsuariosSistema();
      }
    }
  }

  sh.appendRow(['USR-' + new Date().getTime(), usuario, senha, perfil, ativoStr]);
  return listarUsuariosSistema();
}

function excluirUsuarioSistema(id, usuarioOperador, codigoLink) {
  exigirLinkDemoValido_(codigoLink, false);
  exigirTesteLiberado_(usuarioOperador, codigoLink);
  garantirEstruturaPlanilha_();
  var sh = getSpreadsheet_().getSheetByName(NOME_ABA_USUARIOS);
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return listarUsuariosSistema();
  var rows = sh.getRange(2, 1, lastRow - 1, 5).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      sh.deleteRow(i + 2);
      break;
    }
  }
  return listarUsuariosSistema();
}
function registrarVendaExpress(payload, codigoLink) {
  var cfg = payload || {};
  var codigoEfetivo = codigoLink || cfg.codigoLink;
  exigirLinkDemoValido_(codigoEfetivo, false);

  var operador = String(cfg.usuarioOperador || 'PDV').trim();
  var perfil = String(cfg.perfilOperador || '').trim().toUpperCase();
  exigirTesteLiberado_(operador, codigoEfetivo);
  var sessaoAberta = exigirCaixaAberto_(operador, perfil);

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    garantirEstruturaPlanilha_();

    var itensEntrada = Array.isArray(cfg.itens) ? cfg.itens : [];
    if (itensEntrada.length === 0) {
      throw new Error('Adicione ao menos um item para concluir a Venda Express.');
    }

    var mesasMap = lerMesasMap_();
    var produtosDisp = listarProdutosComEstoque_(mesasMap);
    var mapaProd = {};
    for (var p = 0; p < produtosDisp.length; p++) {
      mapaProd[String(produtosDisp[p].id)] = produtosDisp[p];
    }

    // Agrupa itens duplicados e valida estoque disponivel
    var agregados = {};
    var ordemIds = [];
    for (var i = 0; i < itensEntrada.length; i++) {
      var rawIt = itensEntrada[i] || {};
      var pid = String(rawIt.id || '').trim();
      var qtd = Math.max(0, parseInt(rawIt.qtd || 0, 10) || 0);
      if (!pid || qtd <= 0) continue;

      var prodSheet = mapaProd[pid];
      if (!prodSheet) {
        throw new Error('Produto nao encontrado no catalogo: ' + (rawIt.nome || pid));
      }

      if (!agregados[pid]) {
        agregados[pid] = {
          id: prodSheet.id,
          nome: prodSheet.nome,
          preco: normalizarPrecoMoeda_(prodSheet.preco),
          qtd: 0,
          subtotal: 0,
          disponivel: prodSheet.estoqueDisponivel
        };
        ordemIds.push(pid);
      }
      agregados[pid].qtd += qtd;
    }

    var itensCopia = [];
    var totalVenda = 0;
    for (var k = 0; k < ordemIds.length; k++) {
      var itemAgg = agregados[ordemIds[k]];
      if (itemAgg.qtd > itemAgg.disponivel) {
        throw new Error(
          'Estoque insuficiente para "' + itemAgg.nome + '". Disponivel: ' + itemAgg.disponivel + ' un.'
        );
      }
      itemAgg.subtotal = Number((itemAgg.qtd * itemAgg.preco).toFixed(2));
      totalVenda = Number((totalVenda + itemAgg.subtotal).toFixed(2));
      itensCopia.push({
        id: itemAgg.id,
        nome: itemAgg.nome,
        preco: itemAgg.preco,
        qtd: itemAgg.qtd,
        subtotal: itemAgg.subtotal
      });
    }

    if (itensCopia.length === 0 || totalVenda <= 0) {
      throw new Error('A Venda Express precisa ter valor total maior que zero.');
    }

    var pix = normalizarPrecoMoeda_(cfg.pix || 0);
    var dinheiroEntregue = normalizarPrecoMoeda_(cfg.dinheiro || 0);
    var cartao = normalizarPrecoMoeda_(cfg.cartao || 0);
    var clienteExpress = limparNomeCliente_(cfg.cliente || '') || 'Balcao / Viagem';
    var observacao = String(cfg.observacao || '').trim();

    var pagosSemDinheiro = Number((pix + cartao).toFixed(2));
    if (pagosSemDinheiro > totalVenda + 0.009) {
      throw new Error('A soma de Pix e Cartao excede o total da Venda Express.');
    }

    var dinheiroNecessario = Math.max(0, Number((totalVenda - pagosSemDinheiro).toFixed(2)));
    if (dinheiroEntregue + 0.009 < dinheiroNecessario) {
      throw new Error(
        'Valor pago insuficiente. Faltam R$ ' + (dinheiroNecessario - dinheiroEntregue).toFixed(2) + '.'
      );
    }

    var troco = dinheiroEntregue > dinheiroNecessario + 0.009
      ? Number((dinheiroEntregue - dinheiroNecessario).toFixed(2))
      : 0;
    var dinheiroNoCaixa = Number(Math.min(dinheiroEntregue, dinheiroNecessario).toFixed(2));

    var agora = new Date();
    var tz = Session.getScriptTimeZone() || 'America/Fortaleza';
    var dataStr = Utilities.formatDate(agora, tz, 'dd/MM/yyyy');
    var horaStr = Utilities.formatDate(agora, tz, 'HH:mm:ss');
    var idVenda = 'EXP-' + agora.getTime();
    var tagSessao = sessaoAberta ? ' [SESSAO:' + sessaoAberta.idSessao + ']' : '';

    var resumoItensStr = itensCopia.map(function(x) { return x.qtd + 'x ' + x.nome; }).join(', ');
    var detalhes = 'Cliente: ' + clienteExpress +
      (observacao ? ' | Obs: ' + observacao : '') +
      ' | ' + resumoItensStr + tagSessao;

    var shVendas = getSpreadsheet_().getSheetByName(NOME_ABA_VENDAS);
    if (pix > 0) {
      shVendas.appendRow([idVenda, dataStr, horaStr, 'EXPRESS', 'Pix', pix, 'Venda Express', detalhes]);
    }
    if (dinheiroNoCaixa > 0) {
      shVendas.appendRow([idVenda, dataStr, horaStr, 'EXPRESS', 'Dinheiro', dinheiroNoCaixa, 'Venda Express', detalhes]);
    }
    if (cartao > 0) {
      shVendas.appendRow([idVenda, dataStr, horaStr, 'EXPRESS', 'Cartão', cartao, 'Venda Express', detalhes]);
    }

    baixarEstoqueItensVendidos_(itensCopia, idVenda, 'EXPRESS', operador);
    SpreadsheetApp.flush();

    var novasMesas = lerMesasMap_();
    var novosProdutos = listarProdutosComEstoque_(novasMesas);
    var caixaAtualizado = obterStatusCaixa(operador, perfil, codigoEfetivo);

    return {
      ok: true,
      produtos: novosProdutos,
      caixaStatus: caixaAtualizado,
      resumo: {
        idVenda: idVenda,
        tipo: 'VENDA_EXPRESS',
        mesa: 'EXPRESS',
        cliente: clienteExpress,
        observacao: observacao,
        data: dataStr,
        hora: horaStr,
        itens: itensCopia,
        total: totalVenda,
        pix: pix,
        dinheiro: dinheiroNoCaixa,
        troco: troco,
        cartao: cartao
      }
    };
  } finally {
    lock.releaseLock();
  }
}
