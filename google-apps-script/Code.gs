/**
 * Google Apps Script — Integração do Site com Google Sheets e Google Calendário
 *
 * COMO USAR (na conta Google da empresa):
 * 1. Crie uma Planilha no Google Sheets (ex.: "Agendamentos - Clinica Direção Certa").
 * 2. No menu da planilha, clique em: Extensões > Apps Script.
 * 3. Apague o código que vier lá e cole TODO este arquivo.
 * 4. Ajuste o objeto CONFIG abaixo (se quiser mudar dias, horários ou duração).
 * 5. Salve e rode a função testarPermissoes() uma vez para autorizar Planilha e Calendário.
 * 6. Clique em Implantar > Nova implantação > App da Web:
 *    - Executar como: Eu
 *    - Quem pode acessar: Qualquer pessoa
 * 7. Copie a URL gerada (termina com /exec) e cole em js/config.js no site.
 */

const CONFIG = {
  // Nome da aba criada automaticamente na planilha para os agendamentos
  SHEET_NAME: 'Agendamentos',

  // Nome da aba criada automaticamente para definir o ÚNICO dia disponível por vez
  SHEET_CONFIG_DIA: 'ConfigDia',

  // Use 'primary' para o Google Calendário principal da conta da empresa,
  // ou cole o ID de uma agenda secundária específica.
  CALENDAR_ID: 'primary',

  // Fuso horário usado para gerar os horários e criar os eventos
  TIMEZONE: 'America/Sao_Paulo',

  // Dias da semana atendidos: 0 = domingo, 1 = segunda ... 6 = sábado
  DIAS_ATENDIMENTO: [1, 2, 3, 4, 5],

  // Horários de atendimento (formato 24h)
  HORA_INICIO: 9,
  HORA_FIM: 18,

  // Pausa de almoço (use null se não houver pausa)
  INTERVALO_ALMOCO: { inicio: 12, fim: 13 },

  // Duração de cada agendamento, em minutos
  DURACAO_MINUTOS: 30,

  // Prefixo do título do evento criado no Google Calendário
  TITULO_EVENTO_PREFIXO: 'Agendamento - ',

  // Nome da empresa usado no e-mail automático de confirmação
  NOME_EMPRESA: 'Clinica Direção Certa',

  // Se true, envia automaticamente um e-mail de confirmação para o cliente (grátis pelo Gmail)
  ENVIAR_EMAIL_CONFIRMACAO: true,

  // Se true, o link na planilha abre direto o WhatsApp Web no computador da empresa.
  // Se false, usa o link curto wa.me (melhor para celular).
  USAR_WHATSAPP_WEB_NA_PLANILHA: true,

  // Se true, impede que o mesmo CPF agende duas vezes na mesma data.
  BLOQUEAR_CPF_DUPLICADO_NO_MESMO_DIA: false,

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
  'Resposta Inicial',
  'Categoria',
  'Primeira Vez',
  'Nome',
  'Idade',
  'CPF',
  'E-mail',
  'WhatsApp',
  'Município de Nascimento',
  'Endereço para Entrega da CNH',
  'Data Agendada',
  'Horário Agendado',
  'Confirmar no WhatsApp (1 clique)',
  'ID do Evento'
];

const CABECALHO_CONFIG_DIA = [
  'Data disponível (DD/MM/AAAA)',
  'Mensagem principal',
  'Mensagem extra',
  'WhatsApp da empresa (55DDDNUMERO)',
  'Ativo (Sim/Não/Parcial)',
  'Limite Primeira + Profissional',
  'Limite Total (Todas)'
];

const CABECALHO_ATUALIZACAO_AUTO = 'Atualização Automática (Sim ou Não)';

const CABECALHO_PROXIMOS_DIAS = [
  'Próxima Data (DD/MM/AAAA)',
  'Status (Ativo/Parcial/Inativo)',
  'Próx. Mensagem principal',
  'Próx. Mensagem extra',
  'Próx. Limite Prim.+Prof.',
  'Próx. Limite Total',
  'Classes liberadas (Todas ou lista)'
];

// Cabeçalho completo A:P da aba ConfigDia (H fica em branco como separador visual)
const CABECALHO_CONFIG_DIA_COMPLETO = CABECALHO_CONFIG_DIA.concat(
  ['', CABECALHO_ATUALIZACAO_AUTO],
  CABECALHO_PROXIMOS_DIAS
);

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
 * - ?action=dia      -> devolve o ÚNICO dia disponível configurado na aba ConfigDia.
 * - ?action=horarios -> devolve APENAS a lista de horários livres de uma data.
 * Nunca expõe nomes de clientes, títulos de eventos ou linhas da aba Agendamentos.
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || '';

    if (action === 'dia') {
      const categoriaParam = normalizarCategoria(params.categoria || '', '');
      return responderJSON(resolverDiaParaCategoria(categoriaParam));
    }

    if (action !== 'horarios') {
      return responderJSON({ ok: true, mensagem: 'API de agendamento ativa.' });
    }

    const dataStr = String(params.data || '').trim();
    if (!validarDataStr(dataStr)) {
      return responderJSON({ ok: false, mensagem: 'Data inválida. Use o formato AAAA-MM-DD.' });
    }

    const hojeStr = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
    if (dataStr < hojeStr) {
      return responderJSON({ ok: true, data: dataStr, horariosDisponiveis: [] });
    }

    const diaSemana = obterDiaSemana(dataStr);
    if (CONFIG.DIAS_ATENDIMENTO.indexOf(diaSemana) === -1) {
      return responderJSON({ ok: true, data: dataStr, horariosDisponiveis: [] });
    }

    const horariosDisponiveis = buscarHorariosLivres(dataStr);
    return responderJSON({
      ok: true,
      data: dataStr,
      horariosDisponiveis: horariosDisponiveis
    });
  } catch (err) {
    return responderJSON({ ok: false, mensagem: 'Erro ao consultar horários.' });
  }
}

/**
 * Endpoint POST: valida os dados, evita agendamento duplo com LockService,
 * cria o evento no Google Calendário e registra o cliente na Planilha.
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
    const categoria = normalizarCategoria(payload.categoria || '', respostaInicial);
    const categoriaRotulo = obterRotuloCategoria(categoria);
    const primeiraVez = limparTexto(payload.primeiraVez || '', 10);
    const nome = limparTexto(payload.nome || '', 120);
    const temIdade = payload.idade !== '' && payload.idade !== null && payload.idade !== undefined;
    const idade = temIdade ? Number(payload.idade) : '';
    const cpf = limparTexto(payload.cpf || '', 14);
    const email = limparTexto(payload.email || '', 160).toLowerCase();
    const whatsapp = limparTexto(payload.whatsapp || '', 20);
    const whatsappDigitos = whatsapp.replace(/\D/g, '');
    const municipioNascimento = limparTexto(payload.municipioNascimento || '', 120);
    const enderecoCnh = limparTexto(payload.enderecoCnh || '', 240);
    const dataStr = String(payload.data || '').trim();
    const horarioStr = String(payload.horario || '').trim();

    if (primeiraVez && primeiraVez !== 'Sim' && primeiraVez !== 'Não') {
      return responderJSON({ ok: false, mensagem: 'Valor inválido para primeira vez (Sim ou Não).' });
    }

    if (nome.length < 2) {
      return responderJSON({ ok: false, mensagem: 'Nome inválido.' });
    }

    if (temIdade && (!Number.isInteger(idade) || idade < 1 || idade > 120)) {
      return responderJSON({ ok: false, mensagem: 'Idade inválida.' });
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

    const modoDiaUnico = Boolean(payload.modoDiaUnico) || !horarioStr;

    if (modoDiaUnico) {
      lock.waitLock(10000);
      lockAdquirido = true;

      const configCompleta = lerConfigDiaCompleta();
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

      if (!classePermitidaNoDia(candidato.classesLiberadas, categoria)) {
        return responderJSON({
          ok: false,
          codigo: 'SEM_VAGAS',
          mensagem: 'Esta modalidade não está liberada para o dia ' + dataBR + '. Chame no WhatsApp para saber a próxima data.'
        });
      }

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

      const dataDiaObj = criarDataHoraNoFuso(dataFinalISO, '12:00');
      const tituloDiaUnico =
        'Agendamento' + (categoriaRotulo ? ' [' + categoriaRotulo + ']' : '') + ' - ' + nome;
      const descricaoDiaUnico = [
        'Agendamento feito pelo site (Dia único).',
        categoriaRotulo ? 'Categoria: ' + categoriaRotulo : '',
        'Nome: ' + nome,
        'CPF: ' + (cpf || '-'),
        'E-mail: ' + (email || '-'),
        'WhatsApp: ' + (whatsapp || '-'),
        'Município de nascimento: ' + (municipioNascimento || '-'),
        'Endereço para entrega da CNH: ' + (enderecoCnh || '-'),
        'Trilha / Respostas: ' + (respostaInicial || '-')
      ]
        .filter(function (linha) {
          return linha !== '';
        })
        .join('\n');

      const calendarioDia = obterCalendario();
      const eventoDia = calendarioDia.createAllDayEvent(tituloDiaUnico, dataDiaObj, {
        description: descricaoDiaUnico
      });

      const abaDia = obterOuCriarAba();
      const agoraFmt = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss');
      const infoHorario = candidato.mensagemPrincipal || 'Dia único';
      const linkConfirmacaoWA = gerarLinkWhatsAppCliente(
        whatsappDigitos,
        nome,
        dataBR,
        infoHorario
      );

      abaDia.appendRow([
        agoraFmt,
        sanitizarCelula(respostaInicial),
        sanitizarCelula(categoriaRotulo || categoria),
        sanitizarCelula(primeiraVez),
        sanitizarCelula(nome),
        idade,
        sanitizarCelula(cpf),
        sanitizarCelula(email),
        sanitizarCelula(whatsapp),
        sanitizarCelula(municipioNascimento),
        sanitizarCelula(enderecoCnh),
        dataBR,
        sanitizarCelula(infoHorario),
        linkConfirmacaoWA,
        eventoDia.getId()
      ]);

      enviarEmailConfirmacaoSeAtivo(email, nome, dataBR, infoHorario);

      return responderJSON({
        ok: true,
        mensagem: 'Agendamento confirmado com sucesso!',
        data: dataFinalISO,
        dataFormatada: dataBR
      });
    }

    if (!validarDataStr(dataStr) || !validarHorarioStr(horarioStr)) {
      return responderJSON({ ok: false, mensagem: 'Data ou horário em formato inválido.' });
    }

    const slotsDoDia = gerarTodosOsHorariosDoDia(dataStr);
    if (slotsDoDia.indexOf(horarioStr) === -1) {
      return responderJSON({ ok: false, mensagem: 'Horário fora do período de atendimento.' });
    }

    const slotInicio = criarDataHoraNoFuso(dataStr, horarioStr);
    const slotFim = new Date(slotInicio.getTime() + CONFIG.DURACAO_MINUTOS * 60 * 1000);

    if (slotInicio.getTime() <= Date.now()) {
      return responderJSON({
        ok: false,
        codigo: 'HORARIO_OCUPADO',
        mensagem: 'Esse horário já passou. Por favor, escolha outro.'
      });
    }

    // Trava para evitar que duas pessoas reservem o mesmo horário ao mesmo tempo
    lock.waitLock(10000);
    lockAdquirido = true;

    const calendario = obterCalendario();
    const conflitos = calendario.getEvents(slotInicio, slotFim);
    if (conflitos.length > 0) {
      return responderJSON({
        ok: false,
        codigo: 'HORARIO_OCUPADO',
        mensagem: 'Esse horário acabou de ser ocupado. Por favor, escolha outro.'
      });
    }

    const tituloEvento = CONFIG.TITULO_EVENTO_PREFIXO + nome;
    const descricaoEvento = [
      'Agendamento feito pelo site.',
      'Nome: ' + nome,
      'Idade: ' + idade,
      'CPF: ' + (cpf || '-'),
      'E-mail: ' + (email || '-'),
      'WhatsApp: ' + (whatsapp || '-'),
      'Município de nascimento: ' + (municipioNascimento || '-'),
      'Endereço para entrega da CNH: ' + (enderecoCnh || '-'),
      'Primeira vez: ' + primeiraVez,
      'Trilha / Respostas: ' + (respostaInicial || '-')
    ].join('\n');

    const evento = calendario.createEvent(tituloEvento, slotInicio, slotFim, {
      description: descricaoEvento
    });

    const aba = obterOuCriarAba();
    const agoraFormatado = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss');
    const linkConfirmacaoWA = gerarLinkWhatsAppCliente(
      whatsappDigitos,
      nome,
      formatarDataBR(dataStr),
      horarioStr
    );

    aba.appendRow([
      agoraFormatado,
      sanitizarCelula(respostaInicial),
      sanitizarCelula(categoriaRotulo || categoria),
      sanitizarCelula(primeiraVez),
      sanitizarCelula(nome),
      idade,
      sanitizarCelula(cpf),
      sanitizarCelula(email),
      sanitizarCelula(whatsapp),
      sanitizarCelula(municipioNascimento),
      sanitizarCelula(enderecoCnh),
      formatarDataBR(dataStr),
      horarioStr,
      linkConfirmacaoWA,
      evento.getId()
    ]);

    return responderJSON({
      ok: true,
      mensagem: 'Agendamento confirmado com sucesso!',
      data: dataStr,
      horario: horarioStr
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
 * Rode esta função uma vez pelo editor do Apps Script para conceder
 * as permissões de acesso à Planilha e ao Google Calendário.
 */
function testarPermissoes() {
  const aba = obterOuCriarAba();
  aplicarFormatacaoCondicionalDataAgendada(aba);
  const abaConfig = obterOuCriarAbaConfigDia();
  const calendario = obterCalendario();
  Logger.log('Planilha OK: ' + aba.getName());
  Logger.log('ConfigDia OK: ' + abaConfig.getName());
  Logger.log('Calendário OK: ' + calendario.getName());
}

function gerarLinkWhatsAppCliente(digitos, nome, dataBR, infoHorario) {
  if (!digitos || (digitos.length !== 10 && digitos.length !== 11)) {
    return '';
  }
  const numeroCompleto = digitos.indexOf('55') === 0 ? digitos : '55' + digitos;
  const empresa = CONFIG.NOME_EMPRESA || 'nossa clínica';
  const partes = [
    'Olá, ' + nome + '!',
    'Seu agendamento na ' + empresa + ' foi confirmado para o dia ' + dataBR + '.'
  ];
  if (infoHorario) {
    partes.push(infoHorario + '.');
  }
  partes.push('Qualquer dúvida, estamos à disposição por aqui!');
  const mensagem = partes.join(' ');
  const msgCodificada = encodeURIComponent(mensagem);

  if (CONFIG.USAR_WHATSAPP_WEB_NA_PLANILHA) {
    return 'https://web.whatsapp.com/send?phone=' + numeroCompleto + '&text=' + msgCodificada;
  }
  return 'https://wa.me/' + numeroCompleto + '?text=' + msgCodificada;
}

function enviarEmailConfirmacaoSeAtivo(email, nome, dataBR, infoHorario) {
  if (!CONFIG.ENVIAR_EMAIL_CONFIRMACAO || !email) return;
  try {
    const assunto = 'Agendamento confirmado — ' + (CONFIG.NOME_EMPRESA || 'Empresa');
    const corpo = [
      'Olá, ' + nome + '!',
      '',
      'Seu agendamento foi concluído com sucesso.',
      'Data: ' + dataBR,
      infoHorario ? 'Informações: ' + infoHorario : '',
      '',
      'Qualquer dúvida, entre em contato conosco pelo WhatsApp.',
      '',
      'Atenciosamente,',
      CONFIG.NOME_EMPRESA || 'Equipe'
    ]
      .filter(function (linha) {
        return linha !== null;
      })
      .join('\n');

    MailApp.sendEmail(email, assunto, corpo);
  } catch (err) {
    // Não interrompe o agendamento se o envio de e-mail falhar
  }
}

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
 * Garante que a aba ConfigDia tenha:
 *   - A:G -> Dia Principal (compatível com versões antigas)
 *   - H   -> separador em branco
 *   - I   -> Atualização Automática (Sim ou Não)
 *   - J:P -> Fila de Próximos Dias (com status Ativo / Parcial / Inativo e classes)
 * NUNCA apaga os valores já preenchidos em A2:G2.
 */
function garantirEstruturaConfigDia(aba, criadaAgora) {
  const precisaCabecalhoPrincipal = criadaAgora || aba.getLastRow() === 0;
  const precisaCabecalhoAuto =
    precisaCabecalhoPrincipal || String(aba.getRange(1, 9).getValue() || '').trim() === '';
  const precisaCabecalhoProximos =
    precisaCabecalhoPrincipal || String(aba.getRange(1, 10).getValue() || '').trim() === '';

  if (precisaCabecalhoPrincipal) {
    aba.getRange(1, 1, 1, 7).setValues([CABECALHO_CONFIG_DIA]);
  } else {
    // Completa F1 e G1 caso seja planilha muito antiga
    if (String(aba.getRange(1, 6).getValue() || '').trim() === '') {
      aba.getRange(1, 6).setValue(CABECALHO_CONFIG_DIA[5]);
    }
    if (String(aba.getRange(1, 7).getValue() || '').trim() === '') {
      aba.getRange(1, 7).setValue(CABECALHO_CONFIG_DIA[6]);
    }
    // Atualiza rótulo de E1 para indicar suporte a Parcial
    aba.getRange(1, 5).setValue(CABECALHO_CONFIG_DIA[4]);
  }

  if (precisaCabecalhoAuto) {
    aba.getRange(1, 9).setValue(CABECALHO_ATUALIZACAO_AUTO);
  }
  if (precisaCabecalhoProximos) {
    aba.getRange(1, 10, 1, CABECALHO_PROXIMOS_DIAS.length).setValues([CABECALHO_PROXIMOS_DIAS]);
  }

  aba.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#dbeafe');
  aba.getRange(1, 9).setFontWeight('bold').setBackground('#fef3c7');
  aba.getRange(1, 10, 1, 7).setFontWeight('bold').setBackground('#d1fae5');
  aba.setFrozenRows(1);

  const amanha = new Date();
  amanha.setDate(amanha.getDate() + 1);
  const depoisDeAmanha = new Date();
  depoisDeAmanha.setDate(depoisDeAmanha.getDate() + 2);

  if (precisaCabecalhoPrincipal) {
    const dataExemplo1 = Utilities.formatDate(amanha, CONFIG.TIMEZONE, 'dd/MM/yyyy');
    aba.getRange(2, 1, 1, 7).setValues([[
      dataExemplo1,
      'Atendimento das 09h às 12h',
      'Vagas limitadas — chegue 10 min antes',
      '',
      'Sim',
      CONFIG.LIMITES_PADRAO.limitePrimeiraEProfissional,
      CONFIG.LIMITES_PADRAO.limiteTotal
    ]]);
  }

  if (precisaCabecalhoAuto && String(aba.getRange(2, 9).getValue() || '').trim() === '') {
    aba.getRange(2, 9).setValue('Sim');
  }

  if (precisaCabecalhoProximos && String(aba.getRange(2, 10).getValue() || '').trim() === '') {
    const dataExemplo2 = Utilities.formatDate(depoisDeAmanha, CONFIG.TIMEZONE, 'dd/MM/yyyy');
    aba.getRange(2, 10, 1, 7).setValues([[
      dataExemplo2,
      'Parcial',
      'Atendimento das 09h às 12h',
      'Próxima data disponível',
      CONFIG.LIMITES_PADRAO.limitePrimeiraEProfissional,
      CONFIG.LIMITES_PADRAO.limiteTotal,
      'Todas'
    ]]);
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

function classePermitidaNoDia(classesStr, categoria) {
  const bruto = String(classesStr || '').trim().toLowerCase();
  if (!bruto || bruto === 'todas' || bruto === 'todos' || bruto === '*') {
    return true;
  }

  const partes = bruto.split(/[,;/]+/);
  const permitidas = {};
  let encontrouAlguma = false;

  for (let i = 0; i < partes.length; i++) {
    const normalizada = normalizarCategoria(partes[i], partes[i]);
    if (normalizada) {
      permitidas[normalizada] = true;
      encontrouAlguma = true;
    }
  }

  if (!encontrouAlguma) {
    return true;
  }

  const cat = normalizarCategoria(categoria, '');
  if (!cat) {
    return true;
  }

  return Boolean(permitidas[cat]);
}

function lerConfigDiaCompleta() {
  const aba = obterOuCriarAbaConfigDia();
  const ultimaLinha = Math.max(2, aba.getLastRow());
  const valores = aba.getRange(2, 1, ultimaLinha - 1, 16).getValues();

  const rowPrincipal = valores[0];
  const dataPrincipal = interpretarDataPlanilha(rowPrincipal[0]);
  const msgPrincipal = limparTexto(rowPrincipal[1], 160);
  const msgExtra = limparTexto(rowPrincipal[2], 160);
  const whatsappNumero = String(rowPrincipal[3] || '').replace(/\D/g, '');
  const statusPrincipal = interpretarStatusDia(rowPrincipal[4]);
  const limitesPrincipais = {
    limitePrimeiraEProfissional: lerNumeroPositivoOuPadrao(
      rowPrincipal[5],
      CONFIG.LIMITES_PADRAO.limitePrimeiraEProfissional
    ),
    limiteTotal: lerNumeroPositivoOuPadrao(rowPrincipal[6], CONFIG.LIMITES_PADRAO.limiteTotal)
  };

  const diaPrincipal = {
    origem: 'principal',
    ativo: statusPrincipal !== 'inativo' && Boolean(dataPrincipal.dataISO),
    status: statusPrincipal,
    dataISO: dataPrincipal.dataISO,
    dataFormatada: dataPrincipal.dataFormatada,
    diaSemana: dataPrincipal.dataISO ? NOMES_DIAS_SEMANA[obterDiaSemana(dataPrincipal.dataISO)] || '' : '',
    mensagemPrincipal: msgPrincipal,
    mensagemExtra: msgExtra,
    whatsappNumero: whatsappNumero,
    limites: limitesPrincipais,
    classesLiberadas: 'Todas'
  };

  const atualizacaoAutomatica = interpretarSimNao(rowPrincipal[8]);
  const proximosDias = [];

  for (let i = 0; i < valores.length; i++) {
    const r = valores[i];
    const dataProx = interpretarDataPlanilha(r[9]);
    const statusProx = interpretarStatusDia(r[10]);

    if (!dataProx.dataISO || statusProx === 'inativo') {
      continue;
    }

    const msgProxPrincipal = limparTexto(r[11], 160) || msgPrincipal;
    const msgProxExtra = limparTexto(r[12], 160) || msgExtra;
    const limitesProx = {
      limitePrimeiraEProfissional: lerNumeroPositivoOuPadrao(
        r[13],
        limitesPrincipais.limitePrimeiraEProfissional
      ),
      limiteTotal: lerNumeroPositivoOuPadrao(r[14], limitesPrincipais.limiteTotal)
    };
    const classesProx = limparTexto(r[15], 120) || 'Todas';

    proximosDias.push({
      origem: 'proximo',
      ativo: true,
      status: statusProx,
      dataISO: dataProx.dataISO,
      dataFormatada: dataProx.dataFormatada,
      diaSemana: NOMES_DIAS_SEMANA[obterDiaSemana(dataProx.dataISO)] || '',
      mensagemPrincipal: msgProxPrincipal,
      mensagemExtra: msgProxExtra,
      whatsappNumero: whatsappNumero,
      limites: limitesProx,
      classesLiberadas: classesProx
    });
  }

  proximosDias.sort(function (a, b) {
    return a.dataISO.localeCompare(b.dataISO);
  });

  return {
    diaPrincipal: diaPrincipal,
    atualizacaoAutomatica: atualizacaoAutomatica,
    proximosDias: proximosDias
  };
}

function listarCandidatosAtivos(configCompleta, hojeISO) {
  const candidatos = [];
  const vistos = {};

  if (
    configCompleta.diaPrincipal.ativo &&
    configCompleta.diaPrincipal.dataISO &&
    configCompleta.diaPrincipal.dataISO >= hojeISO
  ) {
    candidatos.push(configCompleta.diaPrincipal);
    vistos[configCompleta.diaPrincipal.dataISO] = true;
  }

  if (configCompleta.atualizacaoAutomatica) {
    for (let i = 0; i < configCompleta.proximosDias.length; i++) {
      const p = configCompleta.proximosDias[i];
      if (p.dataISO >= hojeISO && !vistos[p.dataISO]) {
        candidatos.push(p);
        vistos[p.dataISO] = true;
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
      whatsappNumero: configCompleta.diaPrincipal.whatsappNumero,
      motivoIndisponivel:
        'Sem data aberta no momento. Toque no botão abaixo para chamar no WhatsApp e saber quando abrirá o próximo dia.'
    };
  }

  let primeiraRecusa = null;

  for (let i = 0; i < candidatos.length; i++) {
    const cand = candidatos[i];
    const permiteClasse = classePermitidaNoDia(cand.classesLiberadas, cat);
    const contagem = contarAgendamentosDoDia(cand.dataFormatada);
    const avaliacao = avaliarRegrasDeVagas(contagem, cand.limites, cat);

    if (permiteClasse && avaliacao.podeAgendar) {
      return {
        ok: true,
        ativo: true,
        podeAgendar: true,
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

function lerConfigDia() {
  const dp = lerConfigDiaCompleta().diaPrincipal;
  if (!dp.ativo || !dp.dataISO) {
    return {
      ok: true,
      ativo: false,
      whatsappNumero: dp.whatsappNumero,
      limites: dp.limites
    };
  }
  return {
    ok: true,
    ativo: true,
    dataISO: dp.dataISO,
    dataFormatada: dp.dataFormatada,
    diaSemana: dp.diaSemana,
    mensagemPrincipal: dp.mensagemPrincipal,
    mensagemExtra: dp.mensagemExtra,
    whatsappNumero: dp.whatsappNumero,
    limites: dp.limites
  };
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
    const rawResp = idxResposta !== -1 ? linha[idxResposta] : '';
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
 * Esta função é o ÚNICO lugar onde ficam as regras que decidem quais
 * classes (primeira, profissional, pessoal) podem se inscrever no dia.
 *
 * Parâmetros:
 *   - contagem: { primeira, profissional, pessoal, outros, total }
 *   - limites:  { limitePrimeiraEProfissional, limiteTotal }
 *   - categoriaSolicitada: 'primeira' | 'profissional' | 'pessoal' | ''
 *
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

function obterCalendario() {
  if (!CONFIG.CALENDAR_ID || CONFIG.CALENDAR_ID === 'primary') {
    return CalendarApp.getDefaultCalendar();
  }
  const cal = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID);
  if (!cal) {
    throw new Error('Calendário não encontrado para o ID configurado.');
  }
  return cal;
}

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
 * Aplica 3 cores automáticas na coluna "Data Agendada" da aba Agendamentos:
 *   - Verde   (#d1fae5): dia já passou ou é HOJE
 *   - Amarelo (#fef3c7): dia agendado é AMANHÃ
 *   - Cinza   (#e5e7eb): dia futuro (depois de amanhã)
 * Preserva quaisquer regras de formatação condicional de outras colunas.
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
  const numLinhas = Math.max(999, aba.getMaxRows() - 1);
  const intervalo = aba.getRange(2, colIdx, numLinhas, 1);

  // Funciona tanto se a célula for Date real do Sheets quanto texto DD/MM/AAAA
  const exprData =
    'IF(ISNUMBER(' +
    cel +
    '),INT(' +
    cel +
    '),DATE(VALUE(RIGHT(' +
    cel +
    ',4)),VALUE(MID(' +
    cel +
    ',4,2)),VALUE(LEFT(' +
    cel +
    ',2))))';

  const regraVerde = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(' + cel + '<>"",' + exprData + '<=TODAY())')
    .setBackground('#d1fae5')
    .setFontColor('#065f46')
    .setRanges([intervalo])
    .build();

  const regraAmarela = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(' + cel + '<>"",' + exprData + '=TODAY()+1)')
    .setBackground('#fef3c7')
    .setFontColor('#92400e')
    .setRanges([intervalo])
    .build();

  const regraCinza = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(' + cel + '<>"",' + exprData + '>TODAY()+1)')
    .setBackground('#e5e7eb')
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

function buscarHorariosLivres(dataStr) {
  const todosHorarios = gerarTodosOsHorariosDoDia(dataStr);
  if (todosHorarios.length === 0) return [];

  const inicioDia = criarDataHoraNoFuso(dataStr, '00:00');
  const fimDia = criarDataHoraNoFuso(dataStr, '23:59');
  const calendario = obterCalendario();
  const eventos = calendario.getEvents(inicioDia, fimDia);

  const agoraMs = Date.now();
  const duracaoMs = CONFIG.DURACAO_MINUTOS * 60 * 1000;

  return todosHorarios.filter(function (horarioStr) {
    const slotInicio = criarDataHoraNoFuso(dataStr, horarioStr);
    const slotFim = new Date(slotInicio.getTime() + duracaoMs);

    if (slotInicio.getTime() <= agoraMs) {
      return false;
    }

    for (let i = 0; i < eventos.length; i++) {
      const evInicio = eventos[i].getStartTime().getTime();
      const evFim = eventos[i].getEndTime().getTime();
      if (slotInicio.getTime() < evFim && slotFim.getTime() > evInicio) {
        return false;
      }
    }

    return true;
  });
}

function gerarTodosOsHorariosDoDia(dataStr) {
  if (CONFIG.DIAS_ATENDIMENTO.indexOf(obterDiaSemana(dataStr)) === -1) {
    return [];
  }

  const horarios = [];
  const inicioMin = CONFIG.HORA_INICIO * 60;
  const fimMin = CONFIG.HORA_FIM * 60;
  const duracao = CONFIG.DURACAO_MINUTOS;
  const pausa = CONFIG.INTERVALO_ALMOCO;

  for (let min = inicioMin; min + duracao <= fimMin; min += duracao) {
    const fimSlot = min + duracao;

    if (pausa) {
      const pausaInicio = pausa.inicio * 60;
      const pausaFim = pausa.fim * 60;
      if (min < pausaFim && fimSlot > pausaInicio) {
        continue;
      }
    }

    const h = Math.floor(min / 60);
    const m = min % 60;
    horarios.push(pad2(h) + ':' + pad2(m));
  }

  return horarios;
}

function criarDataHoraNoFuso(dataStr, horarioStr) {
  return Utilities.parseDate(dataStr + ' ' + horarioStr, CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm');
}

function obterDiaSemana(dataStr) {
  const d = criarDataHoraNoFuso(dataStr, '12:00');
  const isoDay = Number(Utilities.formatDate(d, CONFIG.TIMEZONE, 'u')); // 1=seg ... 7=dom
  return isoDay === 7 ? 0 : isoDay;
}

function validarDataStr(dataStr) {
  return /^\d{4}-\d{2}-\d{2}$/.test(dataStr);
}

function validarHorarioStr(horarioStr) {
  return /^\d{2}:\d{2}$/.test(horarioStr);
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

function pad2(n) {
  return String(n).padStart(2, '0');
}

function responderJSON(objeto) {
  return ContentService.createTextOutput(JSON.stringify(objeto)).setMimeType(
    ContentService.MimeType.JSON
  );
}

/* ==========================================================================
 * MENU INTERNO DA PLANILHA — EXPORTAR E IMPORTAR CSV (BACKUP / ATUALIZAÇÃO)
 * Fica disponível direto dentro do Google Sheets (menu "Direção Certa"),
 * sem expor nenhum dado pessoal na internet.
 * ========================================================================== */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Direção Certa')
    .addItem('Atualizar layout e cores da planilha', 'atualizarLayoutECoresPlanilha')
    .addSeparator()
    .addItem('Exportar Agendamentos (CSV)', 'exportarAgendamentosCSV')
    .addItem('Exportar ConfigDia (CSV)', 'exportarConfigDiaCSV')
    .addSeparator()
    .addItem('Importar Agendamentos (CSV)', 'abrirModalImportarAgendamentos')
    .addItem('Importar ConfigDia (CSV)', 'abrirModalImportarConfigDia')
    .addToUi();
}

function atualizarLayoutECoresPlanilha() {
  const abaAgendamentos = obterOuCriarAba();
  aplicarFormatacaoCondicionalDataAgendada(abaAgendamentos);
  obterOuCriarAbaConfigDia();
  SpreadsheetApp.getUi().alert(
    'Pronto! Layout de ConfigDia (com Atualização Automática e Próximos Dias) e as 3 cores da coluna Data Agendada foram aplicados sem apagar seus dados.'
  );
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
    : '<p style="font-size:13px;color:#4b5563;">A linha 2 da aba <strong>ConfigDia</strong> será atualizada com os valores do CSV.</p>';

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

    const cabecalhoCSV = tabela[0].map(function (c) {
      return normalizarChaveCabecalho(c);
    });
    const cabecalhoDestino = CABECALHO_PLANILHA.map(normalizarChaveCabecalho);
    const mapaIndices = cabecalhoDestino.map(function (nomeCol) {
      return cabecalhoCSV.indexOf(nomeCol);
    });

    if (mapaIndices.every(function (idx) { return idx === -1; })) {
      return {
        ok: false,
        mensagem: 'Nenhuma coluna conhecida foi encontrada no CSV. Use um arquivo exportado deste sistema.'
      };
    }

    const aba = obterOuCriarAba();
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

      const linhaConvertida = mapaIndices.map(function (idxOrigem) {
        const valor = idxOrigem !== -1 && idxOrigem < rowCSV.length ? rowCSV[idxOrigem] : '';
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
      // Mantém CPF, WhatsApp e datas exatamente como no CSV (evita perda de zeros à esquerda)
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
      aba.getRange(2, 1, aba.getLastRow() - 1, 16).clearContent();
    }

    const intervalo = aba.getRange(2, 1, linhasConvertidas.length, 16);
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

function normalizarChaveCabecalho(texto) {
  return String(texto || '').replace(/^\uFEFF/, '').trim().toLowerCase();
}

function gerarChaveDuplicidade(linha) {
  // Índice 14 = ID do Evento; 0 = Data/Hora; 4 = Nome; 6 = CPF; 11 = Data Agendada
  const idEvento = String(linha[14] || '').trim();
  if (idEvento) {
    return 'EVT|' + idEvento;
  }
  return [
    String(linha[0] || '').trim(),
    String(linha[6] || '').replace(/\D/g, ''),
    String(linha[11] || '').trim(),
    String(linha[4] || '').trim().toLowerCase()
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

  // Detecta automaticamente vírgula ou ponto-e-vírgula (comum no Excel em português)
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
