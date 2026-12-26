/**
 * Google Apps Script — Integração do Site com Google Sheets (Planilha)
 * Versão enxuta: SEM dependência de Google Calendário e SEM envio de e-mail.
 *
 * COMO USAR (na conta Google da empresa):
 * 1. Crie uma Planilha no Google Sheets (ex.: "Agendamentos - Clinica Direção Certa").
 * 2. No menu da planilha, clique em: Extensões > Apps Script.
 * 3. Apague o código que vier lá e cole TODO este arquivo.
 * 4. Salve e rode a função testarPermissoes() uma vez para autorizar a Planilha.
 * 5. Clique em Implantar > Nova implantação > App da Web:
 *    - Executar como: Eu
 *    - Quem pode acessar: Qualquer pessoa
 * 6. Copie a URL gerada (termina com /exec) e cole em js/config.js no site.
 */

const CONFIG = {
  // Nome da aba criada automaticamente na planilha para os agendamentos
  SHEET_NAME: 'Agendamentos',

  // Nome da aba criada automaticamente para gerenciar os dias disponíveis e a fila
  SHEET_CONFIG_DIA: 'ConfigDia',

  // Nome da aba criada automaticamente para o painel de visualizações
  SHEET_PAINEL: 'Painel',

  // Nome da aba criada automaticamente para mensagens diferentes por dia da semana
  SHEET_MENSAGENS_SEMANA: 'MensagensSemana',

  // Fuso horário usado para datas e horários de registro
  TIMEZONE: 'America/Sao_Paulo',

  // Formato do link na coluna "Confirmar no WhatsApp (1 clique)" da planilha:
  //   'app'  -> https://api.whatsapp.com/send?... (recomendado: clicável no Sheets e abre o WhatsApp Desktop / app)
  //   'wame' -> https://wa.me/... (link curto, também abre o app)
  //   'web'  -> https://web.whatsapp.com/send?... (força abrir no navegador)
  MODO_LINK_WHATSAPP_PLANILHA: 'app',

  // Se true, impede que o mesmo CPF agende duas vezes na mesma data.
  BLOQUEAR_CPF_DUPLICADO_NO_MESMO_DIA: false,

  // Nome da empresa usado na mensagem pronta do WhatsApp Web
  NOME_EMPRESA: 'Clinica Direção Certa',

  // Limites diários padrão (usados se as colunas F e G da aba ConfigDia estiverem vazias)
  LIMITES_PADRAO: {
    // Regra inicial:
    //   primeira + profissional < limitePrimeiraEProfissional
    //   primeira + profissional + pessoal < limiteTotal
    limitePrimeiraEProfissional: 10,
    limiteTotal: 20
  }
};

const CABECALHO_PLANILHA = [
  'Data/Hora do Registro',
  'Processo',
  'Categoria',
  'Nome',
  'CPF',
  'E-mail',
  'WhatsApp',
  'Município de Nascimento',
  'Endereço para Entrega da CNH',
  'Data Agendada',
  'Horário Agendado',
  'Confirmar no WhatsApp (1 clique)'
];

const CABECALHO_CONFIG_DIA = [
  'Data disponível (DD/MM/AAAA)',
  'Mensagem principal',
  'Mensagem extra',
  'WhatsApp da empresa (55DDDNUMERO)',
  'Ativo (Sim / Parcial / Não)',
  'Limite Primeira + Profissional',
  'Limite Total (Todas)'
];

const CABECALHO_ATUALIZACAO_AUTO = 'Atualização Automática (Sim ou Não)';
const CABECALHO_PROXIMOS_DIAS = 'Próximos Dias (DD/MM/AAAA)';

// Cabeçalho completo A:J da aba ConfigDia (H fica em branco como separador visual)
const CABECALHO_CONFIG_DIA_COMPLETO = CABECALHO_CONFIG_DIA.concat([
  '',
  CABECALHO_ATUALIZACAO_AUTO,
  CABECALHO_PROXIMOS_DIAS
]);

const NOMES_DIAS_SEMANA = [
  'Domingo',
  'Segunda-feira',
  'Terça-feira',
  'Quarta-feira',
  'Quinta-feira',
  'Sexta-feira',
  'Sábado'
];

/**
 * Endpoint GET:
 * - ?action=dia&categoria=... -> devolve o próximo dia disponível para a categoria.
 * Nunca expõe nomes de clientes, CPFs ou linhas da aba Agendamentos.
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || '';

    if (action === 'dia') {
      const categoriaParam = normalizarCategoria(params.categoria || '', '');
      sincronizarDiasExpirados();
      return responderJSON(resolverDiaParaCategoria(categoriaParam));
    }

    return responderJSON({ ok: true, mensagem: 'API de agendamento ativa.' });
  } catch (err) {
    return responderJSON({ ok: false, mensagem: 'Erro ao consultar data disponível.' });
  }
}

/**
 * Endpoint POST: valida os dados, promove o dia da fila J para A:G se necessário,
 * checa os limites com LockService e grava na aba Agendamentos.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  let lockAdquirido = false;

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return responderJSON({ ok: false, mensagem: 'Requisição vazia.' });
    }

    let payload;
    try {
      payload = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      return responderJSON({ ok: false, mensagem: 'Dados enviados em formato inválido.' });
    }

    const respostaInicial = limparTexto(payload.respostaInicial || '', 300);
    const processoStatus = resolverStatusProcesso(payload.processo || '', respostaInicial);
    const categoria = normalizarCategoria(payload.categoria || '', respostaInicial);
    const categoriaRotulo = obterRotuloCategoria(categoria);
    const toxicologico = limparTexto(payload.toxicologico || '', 10).toLowerCase();
    const nome = limparTexto(payload.nome || '', 120);
    const cpf = limparTexto(payload.cpf || '', 14);
    const email = limparTexto(payload.email || '', 160).toLowerCase();
    const whatsapp = limparTexto(payload.whatsapp || '', 20);
    const whatsappDigitos = whatsapp.replace(/\D/g, '');
    const municipioNascimento = limparTexto(payload.municipioNascimento || '', 120);
    const enderecoCnh = limparTexto(payload.enderecoCnh || '', 240);
    const dataStr = String(payload.data || '').trim();

    if (
      categoria === 'profissional' &&
      (toxicologico === 'não' || toxicologico === 'nao')
    ) {
      return responderJSON({
        ok: false,
        codigo: 'TOXICOLOGICO_PENDENTE',
        mensagem:
          'Impossível realizar o agendamento antes de ter feito o exame toxicológico nos últimos 90 dias.'
      });
    }

    if (nome.length < 2) {
      return responderJSON({ ok: false, mensagem: 'Nome inválido.' });
    }

    if (cpf && cpf.replace(/\D/g, '').length !== 11) {
      return responderJSON({ ok: false, mensagem: 'CPF inválido.' });
    }

    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) {
      return responderJSON({ ok: false, mensagem: 'E-mail inválido.' });
    }

    if (whatsapp && whatsappDigitos.length !== 10 && whatsappDigitos.length !== 11) {
      return responderJSON({ ok: false, mensagem: 'WhatsApp inválido.' });
    }

    lock.waitLock(10000);
    lockAdquirido = true;

    sincronizarDiasExpirados();
    let configCompleta = lerConfigDiaCompleta();
    let candidato = null;

    if (validarDataStr(dataStr)) {
      candidato = encontrarDiaConfigurado(configCompleta, dataStr);
      if (!candidato) {
        return responderJSON({
          ok: false,
          codigo: 'SEM_VAGAS',
          mensagem: 'Esta data não está mais disponível para agendamento. Volte e confira a próxima data.'
        });
      }
    } else {
      const resolvido = resolverDiaParaCategoria(categoria, configCompleta);
      if (!resolvido.ativo || !resolvido.dataISO) {
        return responderJSON({
          ok: false,
          codigo: 'SEM_VAGAS',
          mensagem: resolvido.motivoIndisponivel || 'Não há data disponível configurada no momento.'
        });
      }
      candidato = encontrarDiaConfigurado(configCompleta, resolvido.dataISO);
    }

    const dataFinalISO = candidato.dataISO;
    const dataBR = candidato.dataFormatada;

    // Recheca as regras de vagas DENTRO do lock para evitar ultrapassar o limite
    const contagemAtual = contarAgendamentosDoDia(dataBR);
    const avaliacaoVagas = avaliarRegrasDeVagas(contagemAtual, candidato.limites, categoria);
    if (!avaliacaoVagas.podeAgendar) {
      return responderJSON({
        ok: false,
        codigo: 'SEM_VAGAS',
        mensagem: avaliacaoVagas.motivoIndisponivel || 'Não há mais vagas disponíveis para esta data.'
      });
    }

    if (CONFIG.BLOQUEAR_CPF_DUPLICADO_NO_MESMO_DIA && cpf && existeCpfNoDia(cpf, dataBR)) {
      return responderJSON({
        ok: false,
        codigo: 'CPF_DUPLICADO',
        mensagem: 'Já existe um agendamento registrado para este CPF nesta data.'
      });
    }

    // Se o dia veio da fila (coluna J), move para a tabela principal (A:G) com status 'Parcial'
    // (ou 'Sim' caso não exista nenhum dia 'Sim' aberto acima) e sobe o resto da fila.
    if (candidato.origem === 'fila') {
      promoverDiaDaFilaParaTabelaPrincipal(dataFinalISO);
      configCompleta = lerConfigDiaCompleta();
      const promovido = encontrarDiaConfigurado(configCompleta, dataFinalISO);
      if (promovido) {
        candidato = promovido;
      }
    }

    const aba = obterOuCriarAba();
    const agoraFmt = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss');
    const msgsSemanaPost = lerMensagensPorDiaSemana();
    const idxDiaPost = obterDiaSemana(dataFinalISO);
    const msgSiteCategoria = msgsSemanaPost[idxDiaPost]
      ? escolherMensagemPorCategoria(msgsSemanaPost[idxDiaPost].site, categoria)
      : '';
    const infoHorario = msgSiteCategoria || candidato.mensagemPrincipal || 'Dia único';
    const linkConfirmacaoWA = gerarLinkWhatsAppCliente(
      whatsappDigitos,
      nome,
      dataBR,
      infoHorario,
      dataFinalISO,
      categoria
    );

    const novaLinha = [
      agoraFmt,
      sanitizarCelula(processoStatus),
      sanitizarCelula(categoriaRotulo || categoria),
      sanitizarCelula(nome),
      sanitizarCelula(cpf),
      sanitizarCelula(email),
      sanitizarCelula(whatsapp),
      sanitizarCelula(municipioNascimento),
      sanitizarCelula(enderecoCnh),
      dataBR,
      sanitizarCelula(infoHorario),
      linkConfirmacaoWA
    ];

    const idxLinha = aba.getLastRow() + 1;
    const rangeNovaLinha = aba.getRange(idxLinha, 1, 1, CABECALHO_PLANILHA.length);
    rangeNovaLinha.setNumberFormat('@');
    rangeNovaLinha.setValues([novaLinha]);

    // Se o dia de cima ("Sim") acabou de lotar todas as vagas, marca como "Não"
    // e promove o próximo dia "Parcial" da tabela A:G para "Sim".
    atualizarStatusDiasAposAgendamento();

    return responderJSON({
      ok: true,
      mensagem: 'Agendamento confirmado com sucesso!',
      data: dataFinalISO,
      dataFormatada: dataBR
    });
  } catch (err) {
    return responderJSON({
      ok: false,
      mensagem: 'Não foi possível concluir o agendamento agora. Tente novamente.'
    });
  } finally {
    if (lockAdquirido) {
      lock.releaseLock();
    }
  }
}

/**
 * Rode esta função uma vez pelo editor do Apps Script para autorizar a Planilha
 * e criar automaticamente as abas e cores.
 */
function testarPermissoes() {
  const aba = obterOuCriarAba();
  aplicarFormatacaoCondicionalDataAgendada(aba);
  const abaConfig = obterOuCriarAbaConfigDia();
  const abaMsgs = obterOuCriarAbaMensagensSemana();
  const abaPainel = criarOuAtualizarAbaPainel();
  Logger.log('Planilha OK: ' + aba.getName());
  Logger.log('ConfigDia OK: ' + abaConfig.getName());
  Logger.log('MensagensSemana OK: ' + abaMsgs.getName());
  Logger.log('Painel OK: ' + abaPainel.getName());
}

/**
 * Converte a resposta da trilha de processo em "Ativo" ou "Pendente".
 */
function resolverStatusProcesso(processoPayload, respostaInicial) {
  const direto = String(processoPayload || '').trim().toLowerCase();
  if (direto === 'ativo') return 'Ativo';
  if (direto === 'pendente') return 'Pendente';

  const texto = String(respostaInicial || '').trim().toLowerCase();
  if (!texto) return '';

  if (
    texto.indexOf('sem processo') !== -1 ||
    texto.indexOf('processo: não') !== -1 ||
    texto.indexOf('processo: nao') !== -1 ||
    texto.indexOf('não abriu') !== -1 ||
    texto.indexOf('nao abriu') !== -1
  ) {
    return 'Pendente';
  }

  if (
    texto.indexOf('com processo') !== -1 ||
    texto.indexOf('processo: sim') !== -1 ||
    texto.indexOf('abriu') !== -1 ||
    texto.indexOf('ativo') !== -1
  ) {
    return 'Ativo';
  }

  return '';
}

const CABECALHO_MENSAGENS_SEMANA = [
  'Dia da Semana',
  'Site (Padrão)',
  'Site (Primeira Habilitação)',
  'Site (Profissional)',
  'Site (Pessoal)',
  'WhatsApp (Padrão)',
  'WhatsApp (Primeira)',
  'WhatsApp (Profissional)',
  'WhatsApp (Pessoal)'
];

function obterOuCriarAbaMensagensSemana() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  let aba = planilha.getSheetByName(CONFIG.SHEET_MENSAGENS_SEMANA);
  const padraoWA =
    'Olá, {NOME}! Seu agendamento ({CATEGORIA}) na {EMPRESA} foi confirmado para {DIA_SEMANA}, dia {DATA}. {HORARIO}. Qualquer dúvida, estamos à disposição!';

  if (!aba) {
    aba = planilha.insertSheet(CONFIG.SHEET_MENSAGENS_SEMANA);
    const linhas = NOMES_DIAS_SEMANA.map(function (nomeDia) {
      return [nomeDia, '', '', '', '', padraoWA, '', '', ''];
    });
    aba.getRange(2, 1, linhas.length, 9).setValues(linhas);
  } else {
    // Migração automática do formato antigo de 3 colunas (A: Dia, B: Site, C: WhatsApp)
    const cabC = String(aba.getRange(1, 3).getValue() || '').toLowerCase();
    const cabF = String(aba.getRange(1, 6).getValue() || '').trim();
    if (cabC.indexOf('whatsapp') !== -1 && cabF === '') {
      const qtdLinhas = Math.min(7, Math.max(1, aba.getLastRow() - 1));
      const antigasWA = aba.getRange(2, 3, qtdLinhas, 1).getValues();
      aba.getRange(2, 6, qtdLinhas, 1).setValues(antigasWA);
      aba.getRange(2, 3, qtdLinhas, 1).clearContent();
    }
  }

  aba.getRange(1, 1, 1, CABECALHO_MENSAGENS_SEMANA.length).setValues([CABECALHO_MENSAGENS_SEMANA]);
  aba.getRange(1, 1).setFontWeight('bold').setBackground('#e5e7eb');
  aba.getRange(1, 2, 1, 4).setFontWeight('bold').setBackground('#dbeafe');
  aba.getRange(1, 6, 1, 4).setFontWeight('bold').setBackground('#d1fae5');
  aba.setFrozenRows(1);

  aba.setColumnWidth(1, 135);
  for (let c = 2; c <= 5; c++) aba.setColumnWidth(c, 220);
  for (let c = 6; c <= 9; c++) aba.setColumnWidth(c, 320);

  return aba;
}

function escolherMensagemPorCategoria(grupoMsgs, categoria) {
  if (!grupoMsgs) return '';
  const cat = normalizarCategoria(categoria, '');
  if (cat && grupoMsgs[cat]) {
    return grupoMsgs[cat];
  }
  return grupoMsgs.padrao || '';
}

function lerMensagensPorDiaSemana() {
  const mapa = {};
  try {
    const planilha = SpreadsheetApp.getActiveSpreadsheet();
    const aba = planilha.getSheetByName(CONFIG.SHEET_MENSAGENS_SEMANA);
    if (!aba || aba.getLastRow() < 2) {
      return mapa;
    }

    const numCols = Math.max(3, Math.min(9, aba.getLastColumn()));
    const dados = aba.getRange(2, 1, Math.min(7, aba.getLastRow() - 1), numCols).getValues();

    for (let i = 0; i < dados.length; i++) {
      const r = dados[i];
      const nomeDia = String(r[0] || '').trim().toLowerCase();
      const idx = NOMES_DIAS_SEMANA.findIndex(function (n) {
        return n.toLowerCase() === nomeDia;
      });
      if (idx === -1) continue;

      if (numCols <= 3) {
        // Compatibilidade caso a aba ainda esteja no formato antigo de 3 colunas
        mapa[idx] = {
          site: {
            padrao: limparTexto(r[1], 160),
            primeira: '',
            profissional: '',
            pessoal: ''
          },
          whatsapp: {
            padrao: String(r[2] || '').trim(),
            primeira: '',
            profissional: '',
            pessoal: ''
          }
        };
      } else {
        mapa[idx] = {
          site: {
            padrao: limparTexto(r[1], 160),
            primeira: limparTexto(r[2], 160),
            profissional: limparTexto(r[3], 160),
            pessoal: limparTexto(r[4], 160)
          },
          whatsapp: {
            padrao: String(r[5] || '').trim(),
            primeira: String(r[6] || '').trim(),
            profissional: String(r[7] || '').trim(),
            pessoal: String(r[8] || '').trim()
          }
        };
      }
    }
  } catch (err) {
    // Se a aba não existir ou falhar, usa as mensagens padrão
  }
  return mapa;
}

function formatarModeloWhatsApp(modelo, dados) {
  return String(modelo || '')
    .replace(/\{NOME\}/g, dados.nome || '')
    .replace(/\{DATA\}/g, dados.dataBR || '')
    .replace(/\{DIA_SEMANA\}/g, dados.diaSemana || '')
    .replace(/\{EMPRESA\}/g, dados.empresa || '')
    .replace(/\{HORARIO\}/g, dados.infoHorario || '')
    .replace(/\{CATEGORIA\}/g, dados.categoriaRotulo || '')
    .replace(/\s+/g, ' ')
    .trim();
}

function gerarLinkWhatsAppCliente(digitos, nome, dataBR, infoHorario, dataISO, categoria) {
  if (!digitos || (digitos.length !== 10 && digitos.length !== 11)) {
    return '';
  }
  const numeroCompleto = digitos.indexOf('55') === 0 ? digitos : '55' + digitos;
  const empresa = CONFIG.NOME_EMPRESA || 'nossa clínica';
  const diaSemana = dataISO ? NOMES_DIAS_SEMANA[obterDiaSemana(dataISO)] || '' : '';
  const categoriaRotulo = obterRotuloCategoria(normalizarCategoria(categoria, ''));

  let modeloPersonalizado = '';
  if (dataISO) {
    const msgs = lerMensagensPorDiaSemana();
    const idxDia = obterDiaSemana(dataISO);
    if (msgs[idxDia] && msgs[idxDia].whatsapp) {
      modeloPersonalizado = escolherMensagemPorCategoria(msgs[idxDia].whatsapp, categoria);
    }
  }

  let mensagem = '';
  if (modeloPersonalizado) {
    mensagem = formatarModeloWhatsApp(modeloPersonalizado, {
      nome: nome,
      dataBR: dataBR,
      diaSemana: diaSemana,
      empresa: empresa,
      infoHorario: infoHorario,
      categoriaRotulo: categoriaRotulo
    });
  } else {
    const partes = [
      'Olá, ' + nome + '!',
      'Seu agendamento' +
        (categoriaRotulo ? ' (' + categoriaRotulo + ')' : '') +
        ' na ' +
        empresa +
        ' foi confirmado para o dia ' +
        dataBR +
        '.'
    ];
    if (infoHorario) {
      partes.push(infoHorario + '.');
    }
    partes.push('Qualquer dúvida, estamos à disposição por aqui!');
    mensagem = partes.join(' ');
  }

  const msgCodificada = encodeURIComponent(mensagem);
  const modo = String(CONFIG.MODO_LINK_WHATSAPP_PLANILHA || 'app').toLowerCase();

  if (modo === 'web') {
    return 'https://web.whatsapp.com/send?phone=' + numeroCompleto + '&text=' + msgCodificada;
  }
  if (modo === 'wame') {
    return 'https://wa.me/' + numeroCompleto + '?text=' + msgCodificada;
  }
  return 'https://api.whatsapp.com/send?phone=' + numeroCompleto + '&text=' + msgCodificada;
}

/* ==========================================================================
 * GERENCIAMENTO DA ABA ConfigDia (A:G + I Atualização Auto + J Próximos Dias)
 * ========================================================================== */

function obterOuCriarAbaConfigDia() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  let aba = planilha.getSheetByName(CONFIG.SHEET_CONFIG_DIA);
  const criadaAgora = !aba;
  if (!aba) {
    aba = planilha.insertSheet(CONFIG.SHEET_CONFIG_DIA);
  }
  garantirEstruturaConfigDia(aba, criadaAgora);
  return aba;
}

/**
 * Garante a estrutura simplificada da aba ConfigDia:
 *   - A:G -> Tabela tradicional de dias em uso / históricos (Sim / Parcial / Não)
 *   - H   -> separador em branco
 *   - I   -> Atualização Automática (Sim ou Não)
 *   - J   -> Próximos Dias (fila vertical de datas DD/MM/AAAA)
 * Limpa eventuais colunas antigas K:P sem apagar A:G, I ou J.
 */
function garantirEstruturaConfigDia(aba, criadaAgora) {
  const precisaCabecalhoPrincipal = criadaAgora || aba.getLastRow() === 0;

  if (precisaCabecalhoPrincipal) {
    aba.getRange(1, 1, 1, 7).setValues([CABECALHO_CONFIG_DIA]);
  } else {
    aba.getRange(1, 1, 1, 7).setValues([CABECALHO_CONFIG_DIA]);
  }

  aba.getRange(1, 9).setValue(CABECALHO_ATUALIZACAO_AUTO);
  aba.getRange(1, 10).setValue(CABECALHO_PROXIMOS_DIAS);

  // Limpa cabeçalhos/dados antigos das colunas K:P (caso exista layout anterior)
  if (aba.getMaxColumns() >= 11) {
    const qtdLimpar = Math.min(6, aba.getMaxColumns() - 10);
    if (qtdLimpar > 0) {
      const numLinhasLimpar = Math.max(1, aba.getLastRow());
      aba.getRange(1, 11, numLinhasLimpar, qtdLimpar).clearContent().setBackground(null);
    }
  }

  aba.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#dbeafe');
  aba.getRange(1, 9).setFontWeight('bold').setBackground('#fef3c7');
  aba.getRange(1, 10).setFontWeight('bold').setBackground('#d1fae5');
  aba.setFrozenRows(1);

  const amanha = new Date();
  amanha.setDate(amanha.getDate() + 1);
  const depoisDeAmanha = new Date();
  depoisDeAmanha.setDate(depoisDeAmanha.getDate() + 2);

  if (precisaCabecalhoPrincipal) {
    const dataExemplo1 = Utilities.formatDate(amanha, CONFIG.TIMEZONE, 'dd/MM/yyyy');
    aba.getRange(2, 1, 1, 7).setNumberFormat('@').setValues([[
      dataExemplo1,
      'Atendimento das 09h às 12h',
      '',
      '',
      'Sim',
      CONFIG.LIMITES_PADRAO.limitePrimeiraEProfissional,
      CONFIG.LIMITES_PADRAO.limiteTotal
    ]]);

    aba.getRange(2, 9).setValue('Sim');

    const dataExemplo2 = Utilities.formatDate(depoisDeAmanha, CONFIG.TIMEZONE, 'dd/MM/yyyy');
    aba.getRange(2, 10).setNumberFormat('@').setValue(dataExemplo2);
  } else {
    if (String(aba.getRange(2, 9).getValue() || '').trim() === '') {
      aba.getRange(2, 9).setValue('Sim');
    }
  }
}

function lerNumeroPositivoOuPadrao(valor, padrao) {
  if (valor === '' || valor === null || valor === undefined) return padrao;
  const num = Number(valor);
  if (!isFinite(num) || num < 0) return padrao;
  return Math.floor(num);
}

function interpretarDataPlanilha(rawData) {
  let dataISO = '';
  let dataFormatada = '';

  if (rawData instanceof Date && !isNaN(rawData.getTime())) {
    dataISO = Utilities.formatDate(rawData, CONFIG.TIMEZONE, 'yyyy-MM-dd');
    dataFormatada = Utilities.formatDate(rawData, CONFIG.TIMEZONE, 'dd/MM/yyyy');
  } else {
    const str = String(rawData || '').trim();
    const matchBR = str.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
    if (matchBR) {
      dataISO = matchBR[3] + '-' + matchBR[2] + '-' + matchBR[1];
      dataFormatada = str;
    } else if (validarDataStr(str)) {
      dataISO = str;
      dataFormatada = formatarDataBR(str);
    }
  }

  return { dataISO: dataISO, dataFormatada: dataFormatada };
}

function interpretarStatusDia(valor) {
  const texto = String(valor || '').trim().toLowerCase();
  if (
    texto === 'parcial' ||
    texto === 'parcialmente' ||
    texto === 'parcialmente ativo' ||
    texto === 'p'
  ) {
    return 'parcial';
  }
  if (
    texto === 'sim' ||
    texto === 's' ||
    texto === 'ativo' ||
    texto === 'ativa' ||
    texto === 'true' ||
    texto === '1'
  ) {
    return 'ativo';
  }
  return 'inativo';
}

function interpretarSimNao(valor) {
  const texto = String(valor || '').trim().toLowerCase();
  return texto === 'sim' || texto === 's' || texto === 'true' || texto === '1' || texto === 'ativo';
}

/**
 * Helper puro: remove a data alvo da fila e sobe os itens abaixo sem deixar buracos.
 */
function retirarDaFilaESubir(listaDatas, dataISOAlvo) {
  return listaDatas.filter(function (item) {
    return item && item.dataISO && item.dataISO !== dataISOAlvo;
  });
}

function lerConfigDiaCompleta() {
  const aba = obterOuCriarAbaConfigDia();
  const ultimaLinha = Math.max(2, aba.getLastRow());
  const valores = aba.getRange(2, 1, ultimaLinha - 1, 10).getValues();

  const diasTabela = [];
  const filaProximos = [];
  const atualizacaoAutomatica = interpretarSimNao(valores[0][8]);
  const msgsSemana = lerMensagensPorDiaSemana();

  // Defaults herdados da linha 2 (ou da última linha preenchida em A:G)
  let defaults = {
    mensagemPrincipal: 'Atendimento das 09h às 12h',
    mensagemExtra: '',
    whatsappNumero: '',
    limites: {
      limitePrimeiraEProfissional: CONFIG.LIMITES_PADRAO.limitePrimeiraEProfissional,
      limiteTotal: CONFIG.LIMITES_PADRAO.limiteTotal
    }
  };

  for (let i = 0; i < valores.length; i++) {
    const r = valores[i];
    const dataInfo = interpretarDataPlanilha(r[0]);
    const msgP = limparTexto(r[1], 160);
    const msgE = limparTexto(r[2], 160);
    const wa = String(r[3] || '').replace(/\D/g, '');
    const status = interpretarStatusDia(r[4]);
    const limPP = lerNumeroPositivoOuPadrao(r[5], defaults.limites.limitePrimeiraEProfissional);
    const limTot = lerNumeroPositivoOuPadrao(r[6], defaults.limites.limiteTotal);

    if (msgP) defaults.mensagemPrincipal = msgP;
    if (msgE) defaults.mensagemExtra = msgE;
    if (wa) defaults.whatsappNumero = wa;
    if (r[5] !== '' && r[5] !== null && r[5] !== undefined) {
      defaults.limites.limitePrimeiraEProfissional = limPP;
    }
    if (r[6] !== '' && r[6] !== null && r[6] !== undefined) {
      defaults.limites.limiteTotal = limTot;
    }

    if (dataInfo.dataISO) {
      const idxDiaTabela = obterDiaSemana(dataInfo.dataISO);
      const msgSemanaTabela =
        msgsSemana[idxDiaTabela] && msgsSemana[idxDiaTabela].site
          ? msgsSemana[idxDiaTabela].site.padrao
          : '';

      diasTabela.push({
        origem: 'tabela',
        linhaPlanilha: i + 2,
        ativo: status !== 'inativo',
        status: status,
        dataISO: dataInfo.dataISO,
        dataFormatada: dataInfo.dataFormatada,
        diaSemana: NOMES_DIAS_SEMANA[idxDiaTabela] || '',
        mensagemPrincipal: msgSemanaTabela || msgP || defaults.mensagemPrincipal,
        mensagemExtra: msgE || defaults.mensagemExtra,
        whatsappNumero: wa || defaults.whatsappNumero,
        limites: {
          limitePrimeiraEProfissional: limPP,
          limiteTotal: limTot
        }
      });
    }

    // Coluna J (índice 9): fila simples de próximos dias
    const dataFila = interpretarDataPlanilha(r[9]);
    if (dataFila.dataISO) {
      const idxDiaFila = obterDiaSemana(dataFila.dataISO);
      const msgSemanaFila =
        msgsSemana[idxDiaFila] && msgsSemana[idxDiaFila].site
          ? msgsSemana[idxDiaFila].site.padrao
          : '';

      filaProximos.push({
        origem: 'fila',
        ativo: true,
        status: 'parcial',
        dataISO: dataFila.dataISO,
        dataFormatada: dataFila.dataFormatada,
        diaSemana: NOMES_DIAS_SEMANA[idxDiaFila] || '',
        mensagemPrincipal: msgSemanaFila || defaults.mensagemPrincipal,
        mensagemExtra: defaults.mensagemExtra,
        whatsappNumero: defaults.whatsappNumero,
        limites: {
          limitePrimeiraEProfissional: defaults.limites.limitePrimeiraEProfissional,
          limiteTotal: defaults.limites.limiteTotal
        }
      });
    }
  }

  return {
    diasTabela: diasTabela,
    atualizacaoAutomatica: atualizacaoAutomatica,
    filaProximos: filaProximos,
    defaults: defaults
  };
}

function listarCandidatosAtivos(configCompleta, hojeISO) {
  const candidatos = [];
  const vistos = {};

  // 1) Dias já na tabela A:G com status "Sim" (ativo) primeiro, depois "Parcial"
  const ativosTabela = configCompleta.diasTabela.filter(function (d) {
    return d.dataISO >= hojeISO && d.status === 'ativo';
  });
  const parciaisTabela = configCompleta.diasTabela.filter(function (d) {
    return d.dataISO >= hojeISO && d.status === 'parcial';
  });

  ativosTabela.concat(parciaisTabela).forEach(function (d) {
    if (!vistos[d.dataISO]) {
      candidatos.push(d);
      vistos[d.dataISO] = true;
    }
  });

  // 2) Se Atualização Automática = Sim, inclui os dias da fila J (na ordem da coluna)
  if (configCompleta.atualizacaoAutomatica) {
    for (let i = 0; i < configCompleta.filaProximos.length; i++) {
      const f = configCompleta.filaProximos[i];
      if (f.dataISO >= hojeISO && !vistos[f.dataISO]) {
        candidatos.push(f);
        vistos[f.dataISO] = true;
      }
    }
  }

  return candidatos;
}

function encontrarDiaConfigurado(configCompleta, dataISO) {
  const hojeISO = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  const candidatos = listarCandidatosAtivos(configCompleta, hojeISO);
  for (let i = 0; i < candidatos.length; i++) {
    if (candidatos[i].dataISO === dataISO) {
      return candidatos[i];
    }
  }
  return null;
}

function resolverDiaParaCategoria(categoria, configExistente) {
  const configCompleta = configExistente || lerConfigDiaCompleta();
  const hojeISO = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  const cat = normalizarCategoria(categoria, '');
  const candidatos = listarCandidatosAtivos(configCompleta, hojeISO);

  if (candidatos.length === 0) {
    return {
      ok: true,
      ativo: false,
      podeAgendar: false,
      whatsappNumero: configCompleta.defaults.whatsappNumero,
      motivoIndisponivel:
        'Sem data aberta no momento. Toque no botão abaixo para chamar no WhatsApp e saber quando abrirá o próximo dia.'
    };
  }

  let primeiraRecusa = null;
  const msgsSemanaRes = lerMensagensPorDiaSemana();

  for (let i = 0; i < candidatos.length; i++) {
    const cand = candidatos[i];
    const contagem = contarAgendamentosDoDia(cand.dataFormatada);
    const avaliacao = avaliarRegrasDeVagas(contagem, cand.limites, cat);
    const idxDiaCand = obterDiaSemana(cand.dataISO);
    const msgSiteCat = msgsSemanaRes[idxDiaCand]
      ? escolherMensagemPorCategoria(msgsSemanaRes[idxDiaCand].site, cat)
      : '';
    const msgPrincipalFinal = msgSiteCat || cand.mensagemPrincipal;

    if (avaliacao.podeAgendar) {
      return {
        ok: true,
        ativo: true,
        podeAgendar: true,
        origemConfig: cand.origem,
        dataISO: cand.dataISO,
        dataFormatada: cand.dataFormatada,
        diaSemana: cand.diaSemana,
        mensagemPrincipal: msgPrincipalFinal,
        mensagemExtra: cand.mensagemExtra,
        whatsappNumero: cand.whatsappNumero,
        limites: cand.limites,
        classesPermitidas: avaliacao.classesPermitidas,
        vagasRestantes: avaliacao.vagasRestantes,
        motivoIndisponivel: ''
      };
    }

    if (!primeiraRecusa) {
      primeiraRecusa = {
        ok: true,
        ativo: true,
        podeAgendar: false,
        origemConfig: cand.origem,
        dataISO: cand.dataISO,
        dataFormatada: cand.dataFormatada,
        diaSemana: cand.diaSemana,
        mensagemPrincipal: cand.mensagemPrincipal,
        mensagemExtra: cand.mensagemExtra,
        whatsappNumero: cand.whatsappNumero,
        limites: cand.limites,
        classesPermitidas: avaliacao.classesPermitidas,
        vagasRestantes: avaliacao.vagasRestantes,
        motivoIndisponivel:
          avaliacao.motivoIndisponivel ||
          'As vagas para esta modalidade já esgotaram. Chame no WhatsApp abaixo para saber a próxima data.'
      };
    }
  }

  return primeiraRecusa;
}

/**
 * Retira a data da coluna J (Próximos Dias), sobe o resto da fila,
 * e adiciona a data na próxima linha livre da tabela A:G com status "Parcial"
 * (ou "Sim" se não existir nenhum dia "Sim" em aberto acima).
 */
function promoverDiaDaFilaParaTabelaPrincipal(dataISOAlvo) {
  const aba = obterOuCriarAbaConfigDia();
  const configCompleta = lerConfigDiaCompleta();
  const hojeISO = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');

  const itemFila = configCompleta.filaProximos.find(function (f) {
    return f.dataISO === dataISOAlvo;
  });
  if (!itemFila) return;

  // 1) Atualiza a coluna J removendo a data e subindo os itens abaixo
  const novaFila = retirarDaFilaESubir(configCompleta.filaProximos, dataISOAlvo);
  const maxLinhasFila = Math.max(configCompleta.filaProximos.length, 1);
  if (maxLinhasFila > 0) {
    aba.getRange(2, 10, maxLinhasFila, 1).clearContent();
  }
  if (novaFila.length > 0) {
    const valoresFila = novaFila.map(function (f) {
      return [f.dataFormatada];
    });
    const rangeFila = aba.getRange(2, 10, valoresFila.length, 1);
    rangeFila.setNumberFormat('@');
    rangeFila.setValues(valoresFila);
  }

  // 2) Se já existe na tabela A:G, não duplica
  const jaExiste = configCompleta.diasTabela.some(function (d) {
    return d.dataISO === dataISOAlvo;
  });
  if (jaExiste) return;

  const existeSimAberto = configCompleta.diasTabela.some(function (d) {
    return d.status === 'ativo' && d.dataISO >= hojeISO;
  });
  const statusInicial = existeSimAberto ? 'Parcial' : 'Sim';

  // Próxima linha livre olhando somente a coluna A (para não ser afetada pelo tamanho da coluna J)
  const ultimaLinhaGeral = Math.max(1, aba.getLastRow());
  const valoresColA = aba.getRange(1, 1, ultimaLinhaGeral, 1).getValues();
  let proxLinhaLivre = 2;
  for (let i = valoresColA.length - 1; i >= 1; i--) {
    if (String(valoresColA[i][0] || '').trim() !== '') {
      proxLinhaLivre = i + 2;
      break;
    }
  }

  const def = configCompleta.defaults;
  const rangeNovo = aba.getRange(proxLinhaLivre, 1, 1, 7);
  rangeNovo.setNumberFormat('@');
  rangeNovo.setValues([[
    itemFila.dataFormatada,
    def.mensagemPrincipal,
    def.mensagemExtra,
    def.whatsappNumero,
    statusInicial,
    def.limites.limitePrimeiraEProfissional,
    def.limites.limiteTotal
  ]]);
}

/**
 * Fecha dias "Sim" que já passaram da data de hoje e promove o próximo "Parcial" para "Sim".
 */
function sincronizarDiasExpirados() {
  atualizarStatusDiasAposAgendamento();
}

/**
 * Sempre que um dia "Sim" em A:G esgota o limite total OU já expirou (< hoje),
 * muda o status dele para "Não" e promove o próximo dia "Parcial" para "Sim".
 */
function atualizarStatusDiasAposAgendamento() {
  const aba = obterOuCriarAbaConfigDia();
  const configCompleta = lerConfigDiaCompleta();
  const hojeISO = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');

  let temSimAberto = false;
  let alterou = false;

  for (let i = 0; i < configCompleta.diasTabela.length; i++) {
    const d = configCompleta.diasTabela[i];
    if (d.status !== 'ativo') continue;

    const expirou = d.dataISO < hojeISO;
    const contagem = expirou ? null : contarAgendamentosDoDia(d.dataFormatada);
    const lotouTotal = !expirou && contagem.total >= d.limites.limiteTotal;

    if (expirou || lotouTotal) {
      aba.getRange(d.linhaPlanilha, 5).setValue('Não');
      d.status = 'inativo';
      alterou = true;
    } else {
      temSimAberto = true;
    }
  }

  if (!temSimAberto) {
    for (let i = 0; i < configCompleta.diasTabela.length; i++) {
      const d = configCompleta.diasTabela[i];
      if (d.status === 'parcial' && d.dataISO >= hojeISO) {
        const contagem = contarAgendamentosDoDia(d.dataFormatada);
        if (contagem.total < d.limites.limiteTotal) {
          aba.getRange(d.linhaPlanilha, 5).setValue('Sim');
          d.status = 'ativo';
          alterou = true;
          break;
        }
      }
    }
  }

  return alterou;
}

function existeCpfNoDia(cpf, dataBR) {
  const cpfDigitos = String(cpf || '').replace(/\D/g, '');
  if (!cpfDigitos) return false;

  const aba = obterOuCriarAba();
  const ultimaLinha = aba.getLastRow();
  if (ultimaLinha < 2) return false;

  const dados = aba.getRange(1, 1, ultimaLinha, aba.getLastColumn()).getValues();
  const cabecalho = dados[0].map(function (h) {
    return String(h || '').trim().toLowerCase();
  });
  const idxData = cabecalho.indexOf('data agendada');
  const idxCpf = cabecalho.indexOf('cpf');
  if (idxData === -1 || idxCpf === -1) return false;

  for (let i = 1; i < dados.length; i++) {
    const valData = dados[i][idxData];
    const linhaDataBR =
      valData instanceof Date && !isNaN(valData.getTime())
        ? Utilities.formatDate(valData, CONFIG.TIMEZONE, 'dd/MM/yyyy')
        : String(valData || '').trim();
    if (linhaDataBR !== dataBR) continue;

    const linhaCpfDigitos = String(dados[i][idxCpf] || '').replace(/\D/g, '');
    if (linhaCpfDigitos === cpfDigitos) return true;
  }

  return false;
}

/* ==========================================================================
 * CATEGORIAS E MOTOR DE REGRAS DE VAGAS
 * ========================================================================== */

function normalizarCategoria(categoria, respostaInicial) {
  const cat = String(categoria || '').trim().toLowerCase();
  if (cat === 'primeira' || cat === 'primeira habilitação' || cat === 'primeira habilitacao') {
    return 'primeira';
  }
  if (cat === 'profissional' || cat === 'renovação - profissional' || cat === 'renovacao - profissional') {
    return 'profissional';
  }
  if (cat === 'pessoal' || cat === 'renovação - pessoal' || cat === 'renovacao - pessoal') {
    return 'pessoal';
  }

  const trilha = String(respostaInicial || '').toLowerCase();
  if (trilha.indexOf('primeira habilitação') !== -1 || trilha.indexOf('primeira habilitacao') !== -1) {
    return 'primeira';
  }
  if (trilha.indexOf('profissional') !== -1 || trilha.indexOf('atividade remunerada') !== -1) {
    return 'profissional';
  }
  if (trilha.indexOf('pessoal') !== -1) {
    return 'pessoal';
  }
  return '';
}

function obterRotuloCategoria(categoria) {
  if (categoria === 'primeira') return 'Primeira Habilitação';
  if (categoria === 'profissional') return 'Renovação - Profissional';
  if (categoria === 'pessoal') return 'Renovação - Pessoal';
  return '';
}

function contarAgendamentosDoDia(dataBR) {
  const contagem = {
    primeira: 0,
    profissional: 0,
    pessoal: 0,
    outros: 0,
    total: 0
  };

  const aba = obterOuCriarAba();
  const ultimaLinha = aba.getLastRow();
  if (ultimaLinha < 2) {
    return contagem;
  }

  const ultimaColuna = aba.getLastColumn();
  const dados = aba.getRange(1, 1, ultimaLinha, ultimaColuna).getValues();
  const cabecalho = dados[0].map(function (h) {
    return String(h || '').trim().toLowerCase();
  });

  const idxData = cabecalho.indexOf('data agendada');
  const idxCategoria = cabecalho.indexOf('categoria');
  const idxProcesso = cabecalho.indexOf('processo');
  const idxResposta = cabecalho.indexOf('resposta inicial');

  if (idxData === -1) {
    return contagem;
  }

  for (let i = 1; i < dados.length; i++) {
    const linha = dados[i];
    const valorData = linha[idxData];
    let linhaDataBR = '';

    if (valorData instanceof Date && !isNaN(valorData.getTime())) {
      linhaDataBR = Utilities.formatDate(valorData, CONFIG.TIMEZONE, 'dd/MM/yyyy');
    } else {
      linhaDataBR = String(valorData || '').trim();
    }

    if (linhaDataBR !== dataBR) {
      continue;
    }

    const rawCat = idxCategoria !== -1 ? linha[idxCategoria] : '';
    const rawResp =
      idxResposta !== -1 ? linha[idxResposta] : idxProcesso !== -1 ? linha[idxProcesso] : '';
    const cat = normalizarCategoria(rawCat, rawResp);

    if (cat === 'primeira') contagem.primeira++;
    else if (cat === 'profissional') contagem.profissional++;
    else if (cat === 'pessoal') contagem.pessoal++;
    else contagem.outros++;

    contagem.total++;
  }

  return contagem;
}

/**
 * =========================================================================
 * MOTOR DE REGRAS DE VAGAS — EDITE AQUI PARA NOVOS ALGORITMOS
 * =========================================================================
 * Regra padrão atual:
 *   - primeira + profissional < limitePrimeiraEProfissional (padrão: 10)
 *   - primeira + profissional + pessoal (+ outros) < limiteTotal (padrão: 20)
 */
function avaliarRegrasDeVagas(contagem, limites, categoriaSolicitada) {
  const lim = limites || CONFIG.LIMITES_PADRAO;
  const limGrupoEspecial = lerNumeroPositivoOuPadrao(
    lim.limitePrimeiraEProfissional,
    CONFIG.LIMITES_PADRAO.limitePrimeiraEProfissional
  );
  const limTotal = lerNumeroPositivoOuPadrao(lim.limiteTotal, CONFIG.LIMITES_PADRAO.limiteTotal);

  const grupoEspecial = (contagem.primeira || 0) + (contagem.profissional || 0);
  const total = contagem.total || 0;

  const temVagaTotal = total < limTotal;
  const temVagaGrupoEspecial = grupoEspecial < limGrupoEspecial;

  const classesPermitidas = {
    primeira: temVagaTotal && temVagaGrupoEspecial,
    profissional: temVagaTotal && temVagaGrupoEspecial,
    pessoal: temVagaTotal
  };

  const restantesTotal = Math.max(0, limTotal - total);
  const restantesGrupoEspecial = Math.max(0, limGrupoEspecial - grupoEspecial);
  const restantesEspecialLimitado = Math.min(restantesTotal, restantesGrupoEspecial);

  const vagasRestantes = {
    primeira: restantesEspecialLimitado,
    profissional: restantesEspecialLimitado,
    pessoal: restantesTotal,
    grupoEspecial: restantesEspecialLimitado,
    total: restantesTotal
  };

  const cat = String(categoriaSolicitada || '').trim().toLowerCase();
  let podeAgendar = temVagaTotal;
  if (cat === 'primeira' || cat === 'profissional' || cat === 'pessoal') {
    podeAgendar = classesPermitidas[cat];
  }

  let motivoIndisponivel = '';
  if (!podeAgendar) {
    if (!temVagaTotal) {
      motivoIndisponivel =
        'Todas as vagas deste dia já foram preenchidas. Chame no WhatsApp abaixo para saber a próxima data.';
    } else if (cat === 'primeira' || cat === 'profissional') {
      motivoIndisponivel =
        'As vagas para Primeira Habilitação e Profissional já esgotaram neste dia. Chame no WhatsApp abaixo para saber a próxima data.';
    } else {
      motivoIndisponivel =
        'Não há mais vagas disponíveis para esta modalidade neste dia. Chame no WhatsApp abaixo para saber a próxima data.';
    }
  }

  return {
    podeAgendar: podeAgendar,
    classesPermitidas: classesPermitidas,
    vagasRestantes: vagasRestantes,
    motivoIndisponivel: motivoIndisponivel
  };
}

/* ==========================================================================
 * ABA Agendamentos, MIGRAÇÃO AUTOMÁTICA E 3 CORES EM "Data Agendada"
 * ========================================================================== */

function obterOuCriarAba() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  let aba = planilha.getSheetByName(CONFIG.SHEET_NAME);
  if (!aba) {
    aba = planilha.insertSheet(CONFIG.SHEET_NAME);
    aba.appendRow(CABECALHO_PLANILHA);
    aba.getRange(1, 1, 1, CABECALHO_PLANILHA.length).setFontWeight('bold');
    aba.setFrozenRows(1);
    aplicarFormatacaoCondicionalDataAgendada(aba);
  } else if (aba.getLastRow() === 0) {
    aba.appendRow(CABECALHO_PLANILHA);
    aba.getRange(1, 1, 1, CABECALHO_PLANILHA.length).setFontWeight('bold');
    aba.setFrozenRows(1);
    aplicarFormatacaoCondicionalDataAgendada(aba);
  }
  return aba;
}

/**
 * Migra uma aba Agendamentos antiga sem apagar clientes:
 *   - Remove colunas não utilizadas: "Primeira Vez", "Idade", "ID do Evento"
 *   - Renomeia "Resposta Inicial" -> "Processo" e converte valores para "Ativo" / "Pendente"
 */
function migrarColunasAgendamentos(aba) {
  const ultimaColuna = aba.getLastColumn();
  if (ultimaColuna === 0) {
    aba.appendRow(CABECALHO_PLANILHA);
    aba.getRange(1, 1, 1, CABECALHO_PLANILHA.length).setFontWeight('bold');
    aba.setFrozenRows(1);
    return;
  }

  const cabecalhoAtual = aba.getRange(1, 1, 1, ultimaColuna).getValues()[0].map(function (h) {
    return String(h || '').trim().toLowerCase();
  });

  // 1) Renomeia "Resposta Inicial" -> "Processo" e converte valores antigos
  const idxResp = cabecalhoAtual.indexOf('resposta inicial');
  if (idxResp !== -1) {
    const colResp = idxResp + 1;
    aba.getRange(1, colResp).setValue('Processo');
    const ultimaLinha = aba.getLastRow();
    if (ultimaLinha >= 2) {
      const vals = aba.getRange(2, colResp, ultimaLinha - 1, 1).getValues();
      const convertidos = vals.map(function (row) {
        const atual = String(row[0] || '');
        const status = resolverStatusProcesso(atual, atual);
        return [status || atual];
      });
      aba.getRange(2, colResp, ultimaLinha - 1, 1).setValues(convertidos);
    }
  }

  // 2) Exclui colunas antigas (da direita para a esquerda para não deslocar índices)
  const removerNomes = ['id do evento', 'idade', 'primeira vez'];
  const indicesParaRemover = [];
  removerNomes.forEach(function (nomeCol) {
    const idx = cabecalhoAtual.indexOf(nomeCol);
    if (idx !== -1) {
      indicesParaRemover.push(idx + 1);
    }
  });
  indicesParaRemover.sort(function (a, b) {
    return b - a;
  });
  indicesParaRemover.forEach(function (col1Based) {
    aba.deleteColumn(col1Based);
  });

  // 3) Garante negrito e linha congelada no cabeçalho
  aba.getRange(1, 1, 1, Math.max(1, aba.getLastColumn())).setFontWeight('bold');
  aba.setFrozenRows(1);
}

function colunaParaLetra(indice1Based) {
  let num = indice1Based;
  let letra = '';
  while (num > 0) {
    const resto = (num - 1) % 26;
    letra = String.fromCharCode(65 + resto) + letra;
    num = Math.floor((num - 1) / 26);
  }
  return letra;
}

/**
 * Detecta o separador de argumentos exigido por setFormula() / whenFormulaSatisfied()
 * de acordo com a localidade da planilha:
 *   - Brasil / pt_BR e maioria dos países: ';'
 *   - EUA / en_US e localidades com ponto decimal: ','
 * Os nomes das funções continuam sempre em inglês (obrigatório no Apps Script).
 */
function obterSeparadorFormula(planilha) {
  const loc = String(
    (planilha && typeof planilha.getSpreadsheetLocale === 'function' && planilha.getSpreadsheetLocale()) ||
      'pt_BR'
  ).toLowerCase();
  if (/^(en|zh|ja|ko|th|he|hi|bn|es_mx)/.test(loc)) {
    return ',';
  }
  return ';';
}

/**
 * Aplica 3 cores automáticas na coluna "Data Agendada" da aba Agendamentos:
 *   - Verde   (#b7e1cd / texto #065f46): dia já passou ou é HOJE
 *   - Amarelo (#fce8b2 / texto #92400e): dia agendado é AMANHÃ
 *   - Cinza   (#e0e0e0 / texto #374151): dia futuro (depois de amanhã)
 */
function aplicarFormatacaoCondicionalDataAgendada(aba) {
  const ultimaColuna = Math.max(1, aba.getLastColumn());
  const cabecalho = aba.getRange(1, 1, 1, ultimaColuna).getValues()[0].map(function (h) {
    return String(h || '').trim().toLowerCase();
  });

  const idxData0 = cabecalho.indexOf('data agendada');
  if (idxData0 === -1) return;

  const colIdx = idxData0 + 1;
  const colLetra = colunaParaLetra(colIdx);
  const cel = colLetra + '2';
  const numLinhas = Math.max(1, aba.getMaxRows() - 1);
  const intervalo = aba.getRange(2, colIdx, numLinhas, 1);
  const S = obterSeparadorFormula(typeof aba.getParent === 'function' ? aba.getParent() : null);

  // Funciona tanto para Date real do Sheets quanto para texto DD/MM/AAAA
  const exprData =
    'IF(ISNUMBER(' + cel + ')' + S +
    'INT(' + cel + ')' + S +
    'DATE(VALUE(RIGHT(' + cel + S + '4))' + S +
    'VALUE(MID(' + cel + S + '4' + S + '2))' + S +
    'VALUE(LEFT(' + cel + S + '2))))';

  const regraVerde = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(' + cel + '<>""' + S + exprData + '<=TODAY())')
    .setBackground('#b7e1cd')
    .setFontColor('#065f46')
    .setRanges([intervalo])
    .build();

  const regraAmarela = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(' + cel + '<>""' + S + exprData + '=TODAY()+1)')
    .setBackground('#fce8b2')
    .setFontColor('#92400e')
    .setRanges([intervalo])
    .build();

  const regraCinza = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(' + cel + '<>""' + S + exprData + '>TODAY()+1)')
    .setBackground('#e0e0e0')
    .setFontColor('#374151')
    .setRanges([intervalo])
    .build();

  // Mantém regras de outras colunas e substitui apenas as da coluna Data Agendada
  const regrasAtuais = aba.getConditionalFormatRules().filter(function (regra) {
    const ranges = regra.getRanges();
    if (!ranges || ranges.length === 0) return true;
    return !ranges.every(function (r) {
      return r.getColumn() === colIdx && r.getNumColumns() === 1;
    });
  });

  aba.setConditionalFormatRules(regrasAtuais.concat([regraVerde, regraAmarela, regraCinza]));
}

/* ==========================================================================
 * MENU INTERNO DA PLANILHA — LAYOUT, CORES, EXPORTAR E IMPORTAR CSV
 * ========================================================================== */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Direção Certa')
    .addItem('Criar / Atualizar Painel de Visualizações', 'atualizarAbaPainelMenu')
    .addItem('Criar aba MensagensSemana', 'criarAbaMensagensSemanaMenu')
    .addItem('Atualizar layout e cores da planilha', 'atualizarLayoutECoresPlanilha')
    .addSeparator()
    .addItem('Exportar Agendamentos (CSV)', 'exportarAgendamentosCSV')
    .addItem('Exportar ConfigDia (CSV)', 'exportarConfigDiaCSV')
    .addSeparator()
    .addItem('Importar Agendamentos (CSV)', 'abrirModalImportarAgendamentos')
    .addItem('Importar ConfigDia (CSV)', 'abrirModalImportarConfigDia')
    .addToUi();
}

function criarAbaMensagensSemanaMenu() {
  obterOuCriarAbaMensagensSemana();
  SpreadsheetApp.getUi().alert(
    'Aba "' +
      CONFIG.SHEET_MENSAGENS_SEMANA +
      '" atualizada!\n\n' +
      '• Colunas B:E (azul): mensagens no botão do site (Padrão, Primeira, Profissional, Pessoal).\n' +
      '• Colunas F:I (verde): mensagens no WhatsApp (Padrão, Primeira, Profissional, Pessoal).\n' +
      '• Etiquetas aceitas: {NOME}, {DATA}, {DIA_SEMANA}, {EMPRESA}, {HORARIO}, {CATEGORIA}.'
  );
}

function atualizarAbaPainelMenu() {
  obterOuCriarAba();
  obterOuCriarAbaConfigDia();
  criarOuAtualizarAbaPainel();
  SpreadsheetApp.getUi().alert(
    'Painel de Visualizações criado/atualizado com sucesso na aba "' + CONFIG.SHEET_PAINEL + '"!'
  );
}

function atualizarLayoutECoresPlanilha() {
  const abaAgendamentos = obterOuCriarAba();
  migrarColunasAgendamentos(abaAgendamentos);
  aplicarFormatacaoCondicionalDataAgendada(abaAgendamentos);
  obterOuCriarAbaConfigDia();
  obterOuCriarAbaMensagensSemana();
  criarOuAtualizarAbaPainel();
  SpreadsheetApp.getUi().alert(
    'Pronto!\n\n' +
      '• Colunas antigas (Idade, Primeira Vez, ID do Evento) removidas.\n' +
      '• Resposta Inicial renomeada para Processo (Ativo / Pendente).\n' +
      '• Layout simplificado de ConfigDia aplicado (A:G + I + J).\n' +
      '• 3 cores automáticas aplicadas na coluna Data Agendada (Verde / Amarelo / Cinza).\n' +
      '• Aba "' + CONFIG.SHEET_PAINEL + '" criada/atualizada com todas as visualizações.'
  );
}

/**
 * Cria ou reconstrói a aba "Painel" usando apenas fórmulas nativas do Google Sheets
 * (em inglês com vírgula, traduzidas automaticamente para português pelo Sheets).
 * Nunca modifica nem apaga dados das abas Agendamentos ou ConfigDia.
 */
function criarOuAtualizarAbaPainel() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  let aba = planilha.getSheetByName(CONFIG.SHEET_PAINEL);
  if (!aba) {
    aba = planilha.insertSheet(CONFIG.SHEET_PAINEL);
  } else {
    aba.getCharts().forEach(function (grafico) {
      aba.removeChart(grafico);
    });
    aba.clear();
  }

  try {
    aba.setHiddenGridlines(true);
  } catch (err) {
    // Opcional dependendo da versão do Sheets
  }

  // Garante espaço suficiente para o painel + gráfico em M3
  const minLinhas = 60;
  const minColunas = 20;
  if (aba.getMaxRows() < minLinhas) {
    aba.insertRowsAfter(aba.getMaxRows(), minLinhas - aba.getMaxRows());
  }
  if (aba.getMaxColumns() < minColunas) {
    aba.insertColumnsAfter(aba.getMaxColumns(), minColunas - aba.getMaxColumns());
  }

  const nomeA = CONFIG.SHEET_NAME;
  const nomeC = CONFIG.SHEET_CONFIG_DIA;
  const padraoTotal = CONFIG.LIMITES_PADRAO.limiteTotal;
  const S = obterSeparadorFormula(planilha);

  // ==================== BLOCO 1: CABEÇALHO + KPIs ====================
  aba.getRange('A1:K1')
    .merge()
    .setValue('PAINEL DE CONTROLE — ' + String(CONFIG.NOME_EMPRESA || 'DIREÇÃO CERTA').toUpperCase())
    .setBackground('#1e3a8a')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(14)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  aba.setRowHeight(1, 42);

  const kpiTitulos = [
    'Total de Agendamentos',
    'Processo Ativo',
    'Processo Pendente',
    'Sem WhatsApp',
    'Atualização Automática',
    'Dias na Fila'
  ];
  const kpiFormulas = [
    '=COUNTA(' + nomeA + '!D2:D)',
    '=COUNTIF(' + nomeA + '!B2:B' + S + '"Ativo")',
    '=COUNTIF(' + nomeA + '!B2:B' + S + '"Pendente")',
    '=COUNTIFS(' + nomeA + '!D2:D' + S + '"<>"' + S + nomeA + '!G2:G' + S + '"")',
    '=IF(' + nomeC + '!I2=""' + S + '"Não"' + S + nomeC + '!I2)',
    '=COUNTA(' + nomeC + '!J2:J)'
  ];
  const kpiCores = ['#dbeafe', '#d1fae5', '#fef3c7', '#fee2e2', '#e0e7ff', '#f3f4f6'];

  aba.getRange('A3:F3')
    .setValues([kpiTitulos])
    .setFontWeight('bold')
    .setFontSize(9)
    .setFontColor('#374151')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);
  aba.setRowHeight(3, 30);

  for (let i = 0; i < kpiFormulas.length; i++) {
    aba.getRange(3, i + 1).setBackground(kpiCores[i]);
    aba.getRange(4, i + 1)
      .setFormula(kpiFormulas[i])
      .setBackground(kpiCores[i])
      .setFontSize(16)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
  }
  aba.setRowHeight(4, 38);
  aba.getRange('A3:F4').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // ==================== BLOCO 2: CLIENTES POR CLASSE (A7:C12) ====================
  aba.getRange('A7:C7')
    .merge()
    .setValue('CLIENTES MARCADOS POR CLASSE')
    .setBackground('#1d4ed8')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('left');
  aba.getRange('A8:C8')
    .setValues([['Classe', 'Quantidade', '% do Total']])
    .setBackground('#dbeafe')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  aba.getRange('A9:A12').setValues([
    ['Primeira Habilitação'],
    ['Renovação - Profissional'],
    ['Renovação - Pessoal'],
    ['Outras / Não informada']
  ]);
  aba.getRange('B9').setFormula('=COUNTIF(' + nomeA + '!C2:C' + S + '"Primeira Habilitação")');
  aba.getRange('B10').setFormula('=COUNTIF(' + nomeA + '!C2:C' + S + '"Renovação - Profissional")');
  aba.getRange('B11').setFormula('=COUNTIF(' + nomeA + '!C2:C' + S + '"Renovação - Pessoal")');
  aba.getRange('B12').setFormula('=MAX(0' + S + '$A$4-SUM(B9:B11))');

  for (let r = 9; r <= 12; r++) {
    aba.getRange(r, 3).setFormula('=IF($A$4=0' + S + '0' + S + 'B' + r + '/$A$4)');
  }
  aba.getRange('C9:C12').setNumberFormat('0.0%');
  aba.getRange('B9:C12').setHorizontalAlignment('center');
  aba.getRange('A8:C12').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // ==================== BLOCO 3: DIAS ATIVOS E PARCIAIS (E7:K16) ====================
  aba.getRange('E7:K7')
    .merge()
    .setValue('DIAS ATIVOS E PARCIAIS')
    .setBackground('#047857')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  aba.getRange('E8:K8')
    .setValues([['Data', 'Status', 'Primeira', 'Profissional', 'Pessoal', 'Total / Limite', 'Vagas Restantes']])
    .setBackground('#d1fae5')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setWrap(true);

  aba.getRange('E9').setFormula(
    '=IFERROR(ARRAY_CONSTRAIN(FILTER(HSTACK(' +
      nomeC + '!A2:A' + S + nomeC + '!E2:E)' + S + '(' +
      nomeC + '!A2:A<>"")*((LOWER(' + nomeC + '!E2:E)="sim")+(LOWER(' +
      nomeC + '!E2:E)="ativo")+(LOWER(' + nomeC + '!E2:E)="parcial")+(LOWER(' +
      nomeC + '!E2:E)="parcialmente ativo")))' + S + '8' + S + '2)' + S + '"Nenhum dia ativo")'
  );

  for (let r = 9; r <= 16; r++) {
    const condVazio = 'OR(E' + r + '=""' + S + 'E' + r + '="Nenhum dia ativo")';
    const matchData =
      '(' + nomeA + '!$J$2:$J<>"")*(TEXT(' + nomeA + '!$J$2:$J' + S + '"dd/mm/yyyy")=TEXT(E' + r + S + '"dd/mm/yyyy"))';
    const limiteExpr = 'IFERROR(INDEX(' + nomeC + '!$G$2:$G' + S + 'MATCH(E' + r + S + nomeC + '!$A$2:$A' + S + '0))' + S + padraoTotal + ')';

    aba.getRange(r, 7).setFormula(
      '=IF(' + condVazio + S + '""' + S + 'SUMPRODUCT(' + matchData + '*(' + nomeA + '!$C$2:$C="Primeira Habilitação")))'
    );
    aba.getRange(r, 8).setFormula(
      '=IF(' + condVazio + S + '""' + S + 'SUMPRODUCT(' + matchData + '*(' + nomeA + '!$C$2:$C="Renovação - Profissional")))'
    );
    aba.getRange(r, 9).setFormula(
      '=IF(' + condVazio + S + '""' + S + 'SUMPRODUCT(' + matchData + '*(' + nomeA + '!$C$2:$C="Renovação - Pessoal")))'
    );
    aba.getRange(r, 10).setFormula(
      '=IF(' + condVazio + S + '""' + S + 'SUMPRODUCT(' + matchData + ')&" / "&' + limiteExpr + ')'
    );
    aba.getRange(r, 11).setFormula(
      '=IF(' + condVazio + S + '""' + S + 'MAX(0' + S + limiteExpr + '-SUMPRODUCT(' + matchData + ')))'
    );
  }
  aba.getRange('E9:K16').setHorizontalAlignment('center');
  aba.getRange('E8:K16').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // ==================== BLOCO 4: PESSOAS POR CIDADE (A14:C28) ====================
  aba.getRange('A14:C14')
    .merge()
    .setValue('PESSOAS POR CIDADE (NASCIMENTO)')
    .setBackground('#4338ca')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  aba.getRange('A15:C15')
    .setValues([['Município de Nascimento', 'Quantidade', '% do Total']])
    .setBackground('#e0e7ff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  aba.getRange('A16').setFormula(
    '=IFERROR(ARRAY_CONSTRAIN(SORT(QUERY(' +
      nomeA + '!H2:H' + S + '"select H, count(H) where H is not null and H <> \'\' group by H label count(H) \'\'"' + S + '0)' + S + '2' + S + 'FALSE)' + S + '13' + S + '2)' + S + '"Nenhum registro")'
  );
  for (let r = 16; r <= 28; r++) {
    aba.getRange(r, 3).setFormula(
      '=IF(OR(A' + r + '=""' + S + 'A' + r + '="Nenhum registro")' + S + '""' + S + 'IF($A$4=0' + S + '0' + S + 'B' + r + '/$A$4))'
    );
  }
  aba.getRange('C16:C28').setNumberFormat('0.0%');
  aba.getRange('B16:C28').setHorizontalAlignment('center');
  aba.getRange('A15:C28').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // ==================== BLOCO 5: DIAS ANTERIORES / ENCERRADOS (E18:K28) ====================
  aba.getRange('E18:K18')
    .merge()
    .setValue('DIAS ANTERIORES / ENCERRADOS')
    .setBackground('#4b5563')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  aba.getRange('E19:K19')
    .setValues([['Data', 'Status', 'Primeira', 'Profissional', 'Pessoal', 'Total', 'Pendentes']])
    .setBackground('#e5e7eb')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setWrap(true);

  const exprDataCfg =
    'IF(ISNUMBER(' + nomeC + '!A2:A)' + S + 'INT(' + nomeC + '!A2:A)' + S +
    'DATE(VALUE(RIGHT(' + nomeC + '!A2:A' + S + '4))' + S +
    'VALUE(MID(' + nomeC + '!A2:A' + S + '4' + S + '2))' + S +
    'VALUE(LEFT(' + nomeC + '!A2:A' + S + '2))))';

  aba.getRange('E20').setFormula(
    '=IFERROR(ARRAY_CONSTRAIN(FILTER(HSTACK(' +
      nomeC + '!A2:A' + S + nomeC + '!E2:E)' + S + '(' +
      nomeC + '!A2:A<>"")*((LOWER(' + nomeC + '!E2:E)="não")+(LOWER(' +
      nomeC + '!E2:E)="nao")+(LOWER(' + nomeC + '!E2:E)="inativo")+(IFERROR(' +
      exprDataCfg + S + 'TODAY()+9999)<TODAY())))' + S + '9' + S + '2)' + S + '"Nenhum dia encerrado")'
  );

  for (let r = 20; r <= 28; r++) {
    const condVazio = 'OR(E' + r + '=""' + S + 'E' + r + '="Nenhum dia encerrado")';
    const matchData =
      '(' + nomeA + '!$J$2:$J<>"")*(TEXT(' + nomeA + '!$J$2:$J' + S + '"dd/mm/yyyy")=TEXT(E' + r + S + '"dd/mm/yyyy"))';

    aba.getRange(r, 7).setFormula(
      '=IF(' + condVazio + S + '""' + S + 'SUMPRODUCT(' + matchData + '*(' + nomeA + '!$C$2:$C="Primeira Habilitação")))'
    );
    aba.getRange(r, 8).setFormula(
      '=IF(' + condVazio + S + '""' + S + 'SUMPRODUCT(' + matchData + '*(' + nomeA + '!$C$2:$C="Renovação - Profissional")))'
    );
    aba.getRange(r, 9).setFormula(
      '=IF(' + condVazio + S + '""' + S + 'SUMPRODUCT(' + matchData + '*(' + nomeA + '!$C$2:$C="Renovação - Pessoal")))'
    );
    aba.getRange(r, 10).setFormula(
      '=IF(' + condVazio + S + '""' + S + 'SUMPRODUCT(' + matchData + '))'
    );
    aba.getRange(r, 11).setFormula(
      '=IF(' + condVazio + S + '""' + S + 'SUMPRODUCT(' + matchData + '*(' + nomeA + '!$B$2:$B="Pendente")))'
    );
  }
  aba.getRange('E20:K28').setHorizontalAlignment('center');
  aba.getRange('E19:K28').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // ==================== BLOCO 6: LISTA SEM WHATSAPP (A30:F...) ====================
  aba.getRange('A30:F30')
    .merge()
    .setValue('PESSOAS QUE NÃO COLOCARAM WHATSAPP')
    .setBackground('#b91c1c')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  aba.getRange('A31:F31')
    .setValues([['Nome', 'E-mail', 'CPF', 'Categoria', 'Processo', 'Data Agendada']])
    .setBackground('#fee2e2')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  aba.getRange('A32').setFormula(
    '=IFERROR(FILTER(HSTACK(' +
      nomeA + '!D2:D' + S +
      nomeA + '!F2:F' + S +
      nomeA + '!E2:E' + S +
      nomeA + '!C2:C' + S +
      nomeA + '!B2:B' + S +
      nomeA + '!J2:J)' + S + '(' +
      nomeA + '!D2:D<>"")*(' +
      nomeA + '!G2:G=""))' + S + '"Todos cadastraram WhatsApp!")'
  );
  aba.getRange('A31:F46').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // ==================== BLOCO 7: PROCESSOS PENDENTES (H30:K...) ====================
  aba.getRange('H30:K30')
    .merge()
    .setValue('PESSOAS COM PROCESSO PENDENTE')
    .setBackground('#b45309')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  aba.getRange('H31:K31')
    .setValues([['Nome', 'WhatsApp', 'E-mail', 'Data Agendada']])
    .setBackground('#fef3c7')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  aba.getRange('H32').setFormula(
    '=IFERROR(FILTER(HSTACK(' +
      nomeA + '!D2:D' + S +
      nomeA + '!G2:G' + S +
      nomeA + '!F2:F' + S +
      nomeA + '!J2:J)' + S + '(' +
      nomeA + '!D2:D<>"")*(LOWER(' +
      nomeA + '!B2:B)="pendente"))' + S + '"Nenhum processo pendente!")'
  );
  aba.getRange('H31:K46').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // ==================== LARGURAS DE COLUNA ====================
  const larguras = {
    1: 210, // A
    2: 120, // B
    3: 110, // C
    4: 135, // D
    5: 125, // E
    6: 115, // F
    7: 95,  // G
    8: 125, // H
    9: 115, // I
    10: 125, // J
    11: 115  // K
  };
  Object.keys(larguras).forEach(function (col) {
    aba.setColumnWidth(Number(col), larguras[col]);
  });

  // ==================== GRÁFICO AUTOMÁTICO (M3) ====================
  try {
    const grafico = aba
      .newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(aba.getRange('A8:B11'))
      .setPosition(3, 13, 0, 0)
      .setOption('title', 'Clientes Marcados por Classe')
      .setOption('legend', { position: 'none' })
      .setOption('colors', ['#1d4ed8'])
      .setOption('width', 440)
      .setOption('height', 280)
      .build();
    aba.insertChart(grafico);
  } catch (err) {
    // Não impede a criação do painel caso o gráfico falhe
  }

  return aba;
}

function exportarAgendamentosCSV() {
  const aba = obterOuCriarAba();
  const dataHoje = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  abrirModalExportacaoCSV(aba, 'agendamentos-' + dataHoje + '.csv', 'Exportar Agendamentos');
}

function exportarConfigDiaCSV() {
  const aba = obterOuCriarAbaConfigDia();
  const dataHoje = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  abrirModalExportacaoCSV(aba, 'config-dia-' + dataHoje + '.csv', 'Exportar ConfigDia');
}

function abrirModalImportarAgendamentos() {
  const html = HtmlService.createHtmlOutput(criarHtmlModalImportacao('agendamentos'))
    .setWidth(460)
    .setHeight(320);
  SpreadsheetApp.getUi().showModalDialog(html, 'Importar Agendamentos (CSV)');
}

function abrirModalImportarConfigDia() {
  const html = HtmlService.createHtmlOutput(criarHtmlModalImportacao('configdia'))
    .setWidth(460)
    .setHeight(260);
  SpreadsheetApp.getUi().showModalDialog(html, 'Importar ConfigDia (CSV)');
}

function abrirModalExportacaoCSV(aba, nomeArquivo, titulo) {
  const ultimaLinha = aba.getLastRow();
  const ultimaColuna = aba.getLastColumn();
  const linhas =
    ultimaLinha > 0 && ultimaColuna > 0
      ? aba.getRange(1, 1, ultimaLinha, ultimaColuna).getDisplayValues()
      : [];

  const csvConteudo = '\uFEFF' + converterLinhasParaCSV(linhas);
  const csvBase64 = Utilities.base64Encode(csvConteudo, Utilities.Charset.UTF_8);
  const nomeSeguro = nomeArquivo.replace(/[^a-zA-Z0-9._-]/g, '_');

  const htmlString =
    '<!DOCTYPE html><html><head><meta charset="UTF-8">' +
    '<style>' +
    'body{font-family:Arial,sans-serif;padding:12px;color:#1f2937;font-size:14px;}' +
    'p{margin:0 0 12px;}' +
    '.btn{display:inline-block;padding:10px 16px;background:#1d4ed8;color:#fff;border:0;border-radius:6px;cursor:pointer;text-decoration:none;font-weight:bold;}' +
    '.btn:hover{background:#1e40af;}' +
    '.info{color:#4b5563;font-size:12px;margin-top:10px;}' +
    '</style></head><body>' +
    '<p>Arquivo pronto com <strong>' + Math.max(0, linhas.length - 1) + '</strong> registro(s).</p>' +
    '<a id="dl" class="btn" href="data:text/csv;charset=utf-8;base64,' + csvBase64 + '" download="' + nomeSeguro + '">Baixar ' + nomeSeguro + '</a>' +
    '<p class="info">Compatível com Excel, LibreOffice e com a importação deste próprio sistema.</p>' +
    '<script>setTimeout(function(){document.getElementById("dl").click();},200);</script>' +
    '</body></html>';

  const html = HtmlService.createHtmlOutput(htmlString).setWidth(420).setHeight(180);
  SpreadsheetApp.getUi().showModalDialog(html, titulo);
}

function criarHtmlModalImportacao(tipo) {
  const isAgendamentos = tipo === 'agendamentos';
  const funcaoServidor = isAgendamentos ? 'importarAgendamentosCSV' : 'importarConfigDiaCSV';

  const blocoModo = isAgendamentos
    ? '<div style="margin:12px 0;">' +
      '<label style="display:block;margin-bottom:6px;"><input type="radio" name="modo" value="mesclar" checked> <strong>Adicionar sem duplicar</strong> (recomendado)</label>' +
      '<label style="display:block;"><input type="radio" name="modo" value="substituir"> Substituir todos os agendamentos atuais</label>' +
      '</div>'
    : '<p style="font-size:13px;color:#4b5563;">As linhas da aba <strong>ConfigDia</strong> serão atualizadas com os valores do CSV.</p>';

  return (
    '<!DOCTYPE html><html><head><meta charset="UTF-8">' +
    '<style>' +
    'body{font-family:Arial,sans-serif;padding:12px;color:#1f2937;font-size:14px;}' +
    'input[type=file]{width:100%;margin:8px 0 12px;}' +
    '.btn{padding:10px 16px;background:#1d4ed8;color:#fff;border:0;border-radius:6px;cursor:pointer;font-weight:bold;}' +
    '.btn:disabled{opacity:0.6;cursor:not-allowed;}' +
    '#status{margin-top:12px;font-size:13px;line-height:1.4;}' +
    '.ok{color:#065f46;font-weight:bold;}.erro{color:#991b1b;font-weight:bold;}' +
    '</style></head><body>' +
    '<label><strong>Escolha o arquivo CSV:</strong></label>' +
    '<input type="file" id="arquivo" accept=".csv,text/csv">' +
    blocoModo +
    '<button id="btn" class="btn">Importar agora</button>' +
    '<div id="status"></div>' +
    '<script>' +
    'document.getElementById("btn").addEventListener("click", function(){' +
    '  var inp = document.getElementById("arquivo");' +
    '  var st = document.getElementById("status");' +
    '  var btn = document.getElementById("btn");' +
    '  if(!inp.files || !inp.files[0]){ st.innerHTML = "<span class=erro>Selecione um arquivo .csv primeiro.</span>"; return; }' +
    '  var modoEl = document.querySelector("input[name=modo]:checked");' +
    '  var modo = modoEl ? modoEl.value : "mesclar";' +
    '  var reader = new FileReader();' +
    '  btn.disabled = true; st.textContent = "Importando...";' +
    '  reader.onload = function(e){' +
    '    var texto = e.target.result || "";' +
    '    google.script.run' +
    '      .withSuccessHandler(function(res){' +
    '        btn.disabled = false;' +
    '        if(res && res.ok){ st.innerHTML = "<span class=ok>" + res.mensagem + "</span>"; }' +
    '        else { st.innerHTML = "<span class=erro>" + ((res && res.mensagem) || "Erro ao importar.") + "</span>"; }' +
    '      })' +
    '      .withFailureHandler(function(err){' +
    '        btn.disabled = false;' +
    '        st.innerHTML = "<span class=erro>Falha: " + (err && err.message ? err.message : err) + "</span>";' +
    '      })' +
    '      .' + funcaoServidor + '(texto, modo);' +
    '  };' +
    '  reader.readAsText(inp.files[0], "UTF-8");' +
    '});' +
    '</script></body></html>'
  );
}

function importarAgendamentosCSV(conteudoCSV, modo) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const tabela = parsearCSV(conteudoCSV);
    if (tabela.length < 2) {
      return { ok: false, mensagem: 'O CSV não possui linhas de dados para importar.' };
    }

    const cabecalhoCSV = tabela[0].map(normalizarChaveCabecalho);
    const cabecalhoDestino = CABECALHO_PLANILHA.map(normalizarChaveCabecalho);
    const mapaIndices = cabecalhoDestino.map(function (nomeCol) {
      const idx = cabecalhoCSV.indexOf(nomeCol);
      // Compatibilidade com CSVs antigos onde "Processo" se chamava "Resposta Inicial"
      if (idx === -1 && nomeCol === 'processo') {
        return cabecalhoCSV.indexOf('resposta inicial');
      }
      return idx;
    });

    if (mapaIndices.every(function (idx) { return idx === -1; })) {
      return {
        ok: false,
        mensagem: 'Nenhuma coluna conhecida foi encontrada no CSV. Use um arquivo exportado deste sistema.'
      };
    }

    const aba = obterOuCriarAba();
    migrarColunasAgendamentos(aba);
    const modoFinal = modo === 'substituir' ? 'substituir' : 'mesclar';

    const chavesExistentes = {};
    if (modoFinal === 'mesclar' && aba.getLastRow() >= 2) {
      const atuais = aba.getRange(2, 1, aba.getLastRow() - 1, CABECALHO_PLANILHA.length).getDisplayValues();
      atuais.forEach(function (linha) {
        chavesExistentes[gerarChaveDuplicidade(linha)] = true;
      });
    }

    const novasLinhas = [];
    let ignorados = 0;

    for (let i = 1; i < tabela.length; i++) {
      const rowCSV = tabela[i];
      const temConteudo = rowCSV.some(function (v) { return String(v || '').trim() !== ''; });
      if (!temConteudo) continue;

      const linhaConvertida = mapaIndices.map(function (idxOrigem, idxDestino) {
        const valor = idxOrigem !== -1 && idxOrigem < rowCSV.length ? rowCSV[idxOrigem] : '';
        // Coluna 1 = Processo: converte valores antigos para Ativo / Pendente
        if (idxDestino === 1) {
          return sanitizarCelula(resolverStatusProcesso(valor, valor) || valor);
        }
        return sanitizarCelula(valor);
      });

      const chave = gerarChaveDuplicidade(linhaConvertida);
      if (modoFinal === 'mesclar' && chavesExistentes[chave]) {
        ignorados++;
        continue;
      }
      chavesExistentes[chave] = true;
      novasLinhas.push(linhaConvertida);
    }

    if (modoFinal === 'substituir') {
      if (aba.getLastRow() >= 2) {
        aba.deleteRows(2, aba.getLastRow() - 1);
      }
      aba.getRange(1, 1, 1, CABECALHO_PLANILHA.length).setValues([CABECALHO_PLANILHA]).setFontWeight('bold');
    }

    if (novasLinhas.length > 0) {
      const linhaInicio = aba.getLastRow() + 1;
      const intervalo = aba.getRange(linhaInicio, 1, novasLinhas.length, CABECALHO_PLANILHA.length);
      intervalo.setNumberFormat('@');
      intervalo.setValues(novasLinhas);
    }

    aplicarFormatacaoCondicionalDataAgendada(aba);

    return {
      ok: true,
      importados: novasLinhas.length,
      ignorados: ignorados,
      mensagem:
        'Concluído! ' +
        novasLinhas.length +
        ' registro(s) importado(s)' +
        (ignorados > 0 ? ', ' + ignorados + ' duplicado(s) ignorado(s).' : '.')
    };
  } catch (err) {
    return { ok: false, mensagem: 'Erro ao processar CSV: ' + (err && err.message ? err.message : err) };
  } finally {
    lock.releaseLock();
  }
}

function importarConfigDiaCSV(conteudoCSV) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const tabela = parsearCSV(conteudoCSV);
    if (tabela.length < 2) {
      return { ok: false, mensagem: 'O CSV de ConfigDia precisa ter cabeçalho e pelo menos 1 linha de dados.' };
    }

    const cabecalhoCSV = tabela[0].map(normalizarChaveCabecalho);
    const cabecalhoDestino = CABECALHO_CONFIG_DIA_COMPLETO.map(normalizarChaveCabecalho);

    const linhasConvertidas = [];
    for (let r = 1; r < tabela.length; r++) {
      const rowCSV = tabela[r];
      const temConteudo = rowCSV.some(function (v) { return String(v || '').trim() !== ''; });
      if (!temConteudo) continue;

      const linha = cabecalhoDestino.map(function (nomeCol, idxCol) {
        if (idxCol === 7) return ''; // coluna H é separador visual
        const idx = cabecalhoCSV.indexOf(nomeCol);
        return idx !== -1 && idx < rowCSV.length ? sanitizarCelula(rowCSV[idx]) : '';
      });
      linhasConvertidas.push(linha);
    }

    if (linhasConvertidas.length === 0) {
      return { ok: false, mensagem: 'Nenhuma linha válida encontrada no CSV de ConfigDia.' };
    }

    const aba = obterOuCriarAbaConfigDia();
    if (aba.getLastRow() >= 2) {
      aba.getRange(2, 1, aba.getLastRow() - 1, 10).clearContent();
    }

    const intervalo = aba.getRange(2, 1, linhasConvertidas.length, 10);
    intervalo.setNumberFormat('@');
    intervalo.setValues(linhasConvertidas);
    garantirEstruturaConfigDia(aba, false);

    return {
      ok: true,
      mensagem: 'ConfigDia atualizada com ' + linhasConvertidas.length + ' linha(s)!'
    };
  } catch (err) {
    return { ok: false, mensagem: 'Erro ao importar ConfigDia: ' + (err && err.message ? err.message : err) };
  } finally {
    lock.releaseLock();
  }
}

/* ==========================================================================
 * UTILITÁRIOS GERAIS
 * ========================================================================== */

function normalizarChaveCabecalho(texto) {
  return String(texto || '').replace(/^\uFEFF/, '').trim().toLowerCase();
}

function gerarChaveDuplicidade(linha) {
  // Novo layout (12 colunas): 0=Data/Hora, 3=Nome, 4=CPF, 9=Data Agendada
  return [
    String(linha[0] || '').trim(),
    String(linha[4] || '').replace(/\D/g, ''),
    String(linha[9] || '').trim(),
    String(linha[3] || '').trim().toLowerCase()
  ].join('|');
}

function converterLinhasParaCSV(linhas) {
  return linhas
    .map(function (linha) {
      return linha
        .map(function (celula) {
          const texto = String(celula === null || celula === undefined ? '' : celula);
          if (/[",\r\n;]/.test(texto)) {
            return '"' + texto.replace(/"/g, '""') + '"';
          }
          return texto;
        })
        .join(',');
    })
    .join('\r\n');
}

function parsearCSV(texto) {
  const limpo = String(texto || '').replace(/^\uFEFF/, '');
  if (!limpo.trim()) return [];

  const primeiraLinha = limpo.split(/\r?\n/, 1)[0] || '';
  const qtdPontoVirgula = (primeiraLinha.match(/;/g) || []).length;
  const qtdVirgula = (primeiraLinha.match(/,/g) || []).length;
  const delimitador = qtdPontoVirgula > qtdVirgula ? ';' : ',';

  const linhas = [];
  let linhaAtual = [];
  let campoAtual = '';
  let dentroDeAspas = false;

  for (let i = 0; i < limpo.length; i++) {
    const ch = limpo.charAt(i);
    const prox = i + 1 < limpo.length ? limpo.charAt(i + 1) : '';

    if (dentroDeAspas) {
      if (ch === '"' && prox === '"') {
        campoAtual += '"';
        i++;
      } else if (ch === '"') {
        dentroDeAspas = false;
      } else {
        campoAtual += ch;
      }
    } else if (ch === '"') {
      dentroDeAspas = true;
    } else if (ch === delimitador) {
      linhaAtual.push(campoAtual);
      campoAtual = '';
    } else if (ch === '\r' && prox === '\n') {
      linhaAtual.push(campoAtual);
      linhas.push(linhaAtual);
      linhaAtual = [];
      campoAtual = '';
      i++;
    } else if (ch === '\n' || ch === '\r') {
      linhaAtual.push(campoAtual);
      linhas.push(linhaAtual);
      linhaAtual = [];
      campoAtual = '';
    } else {
      campoAtual += ch;
    }
  }

  if (campoAtual !== '' || linhaAtual.length > 0) {
    linhaAtual.push(campoAtual);
    linhas.push(linhaAtual);
  }

  return linhas.filter(function (row) {
    return row.some(function (v) { return String(v || '').trim() !== ''; });
  });
}

function criarDataHoraNoFuso(dataStr, horarioStr) {
  return Utilities.parseDate(dataStr + ' ' + horarioStr, CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm');
}

function obterDiaSemana(dataStr) {
  const d = criarDataHoraNoFuso(dataStr, '12:00');
  const isoDay = Number(Utilities.formatDate(d, CONFIG.TIMEZONE, 'u'));
  return isoDay === 7 ? 0 : isoDay;
}

function validarDataStr(dataStr) {
  return /^\d{4}-\d{2}-\d{2}$/.test(dataStr);
}

function formatarDataBR(dataStr) {
  const partes = dataStr.split('-');
  return partes[2] + '/' + partes[1] + '/' + partes[0];
}

function limparTexto(valor, maxLen) {
  return String(valor || '').replace(/\s+/g, ' ').trim().slice(0, maxLen);
}

function sanitizarCelula(valor) {
  const texto = String(valor || '');
  if (/^[=+\-@\t\r]/.test(texto)) {
    return "'" + texto;
  }
  return texto;
}

function responderJSON(objeto) {
  return ContentService.createTextOutput(JSON.stringify(objeto)).setMimeType(
    ContentService.MimeType.JSON
  );
}
