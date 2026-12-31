/* ============================================================================
 * [BLOCO 01] CONSTANTES GLOBAIS E MAPA DE ABAS
 * ============================================================================ */

const SPREADSHEET_ID = '19fXFF2cd_apeogHWu2ZB3N2o_yWDlf8EIhj74gCjnKM';
const PASTA_DRIVE_NOME = 'Banda_App_Arquivos';
const PASTA_COMPROVANTES_NOME = 'Comprovantes_Pagamento';
const PASTA_CENAS_SOM_NOME = 'Cenas_Mesa_Som';
const PASTA_CENAS_LUZ_NOME = 'Cenas_Mesa_Luz';
const COR_CABECALHO = '#1F3864';
const TIMEZONE_PADRAO = 'America/Sao_Paulo';

const MASTER_PADRAO = {
  NOME: 'Administrador Master',
  CPF: '37167257818',
  SENHA: 'reprise123',
  SENHA_PROVISORIA: false
};

const ABAS = {
  USUARIOS: 'USUARIOS',
  PERFIS: 'PERFIS',
  AGENDA: 'AGENDA',
  EQUIPES: 'EQUIPES',
  CACHE_ADICIONAIS: 'CACHE_ADICIONAIS',
  SUBS: 'SUBS',
  CONTATOS: 'CONTATOS',
  DESPESAS: 'DESPESAS',
  REUNIOES: 'REUNIOES',
  ARQUIVOS: 'ARQUIVOS',
  COMUNICADOS: 'COMUNICADOS',
  PAGAMENTOS: 'PAGAMENTOS',
  EVENTOS_SUGERIDOS: 'EVENTOS_SUGERIDOS',
  VISTOS: 'VISTOS',
  MESA_SOM_CANAL: 'MESA_SOM_CANAL',
  MESA_SOM_RETORNO: 'MESA_SOM_RETORNO',
  MESAS_SOM: 'MESAS_SOM',
  MAPA_PALCO_LUZ: 'MAPA_PALCO_LUZ',
  CENAS_LUZ: 'CENAS_LUZ',
  LOG_ACESSO: 'LOG_ACESSO',
  CONFIG: 'CONFIG',
  SESSOES: 'SESSOES'
};

const PERFIS_PRODUTORES = ['master', 'produtor_evento', 'produtor_musical'];
const PERFIS_EQUIPES = ['master', 'produtor_evento', 'produtor_organizacional'];
const PERFIS_REUNIOES = ['master', 'produtor_evento', 'produtor_organizacional'];
const PERFIS_COMUNICADOS = ['master', 'produtor_evento', 'produtor_musical', 'produtor_organizacional'];

/* ============================================================================
- [BLOCO 02] SETUP DO MASTER, AUTORIZAÇÃO E ESTRUTURA DA PLANILHA
- ============================================================================ */

function autorizarServicosGoogle() {
  const ss = getSS();
  const pasta = obterPastaBanda_();
  obterPastaComprovantes_();
  obterPastaCenasSom_();
  obterPastaCenasLuz_();
  garantirAbasExtras_();
  Logger.log('Planilha OK: ' + ss.getName());
  Logger.log('Google Drive OK: ' + pasta.getName());
  return 'Todos os serviços Google (Sheets e Drive) foram autorizados com sucesso!';
}

function configurarUsuarioMaster() {
  return comLock_(function () {
    garantirColunaInstrumento_();
    const sh = getAba(ABAS.USUARIOS);
    sh.getRange('C:C').setNumberFormat('@');

    const cpfLimpo = limparCPF(MASTER_PADRAO.CPF);
    const salt = gerarSalt();
    const senhaHash = salt + ':' + hashSenha(MASTER_PADRAO.SENHA, salt);
    const existente = lerRegistros(ABAS.USUARIOS).find(function (u) {
      return limparCPF(u.CPF) === cpfLimpo;
    });

    if (existente) {
      sh.getRange(existente._row, 2, 1, 5).setValues([[
        existente.Nome || MASTER_PADRAO.NOME,
        cpfLimpo,
        senhaHash,
        MASTER_PADRAO.SENHA_PROVISORIA,
        'master'
      ]]);
      sh.getRange(existente._row, 10).setValue(true);
    } else {
      sh.appendRow([
        Utilities.getUuid(),
        MASTER_PADRAO.NOME,
        cpfLimpo,
        senhaHash,
        MASTER_PADRAO.SENHA_PROVISORIA,
        'master',
        '',
        '',
        0,
        true,
        ''
      ]);
    }
    invalidarCacheAbas_([ABAS.USUARIOS]);
    logAcesso(cpfLimpo, 'CONFIG_MASTER_OK');
    return { ok: true, mensagem: 'Master configurado (CPF ' + cpfLimpo + ' / senha reprise123).' };
  });
}

function garantirColunaInstrumento_() {
  const sh = getAba(ABAS.USUARIOS);
  const ultimaCol = sh.getLastColumn();
  const headers = sh.getRange(1, 1, 1, Math.max(ultimaCol, 1)).getValues()[0].map(function (h) {
    return String(h).trim();
  });
  if (headers.indexOf('Instrumento') === -1) {
    const colIdx = Math.max(11, ultimaCol + 1);
    sh.getRange(1, colIdx)
      .setValue('Instrumento')
      .setBackground(COR_CABECALHO)
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
  }
}

function garantirColunaParticipantes_() {
  const sh = getAba(ABAS.AGENDA);
  const ultimaCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, ultimaCol).getValues()[0].map(function (h) {
    return String(h).trim();
  });
  if (headers.indexOf('Participantes_IDs') === -1) {
    const colIdx = Math.max(14, ultimaCol + 1);
    sh.getRange(1, colIdx)
      .setValue('Participantes_IDs')
      .setBackground(COR_CABECALHO)
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sh.getRange(2, colIdx, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
  }
}

function garantirColunaEstruturaBateriaAgenda_() {
  const sh = getAba(ABAS.AGENDA);
  const ultimaCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, ultimaCol).getValues()[0].map(function (h) {
    return String(h).trim();
  });
  let idx = headers.indexOf('Estrutura_Bateria');
  if (idx === -1) {
    const colIdx = Math.max(15, ultimaCol + 1);
    sh.getRange(1, colIdx)
      .setValue('Estrutura_Bateria')
      .setBackground(COR_CABECALHO)
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sh.getRange(2, colIdx, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    idx = colIdx - 1;
  }
  return idx + 1; // número da coluna (1-based)
}

function garantirAbaPorDefinicao_(nomeAba, colunas) {
  const ss = getSS();
  let sh = ss.getSheetByName(nomeAba);
  if (!sh) {
    sh = ss.insertSheet(nomeAba);
    sh.getRange(1, 1, 1, colunas.length)
      .setValues([colunas])
      .setBackground(COR_CABECALHO)
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sh.setRowHeight(1, 30);
    sh.setFrozenRows(1);
  }
  return sh;
}

function garantirPerfilProdutorOrganizacional_() {
  const sh = getSS().getSheetByName(ABAS.PERFIS);
  if (!sh) return false;
  const registros = lerRegistros(ABAS.PERFIS, true) || [];
  const existe = registros.some(function (p) {
    return String(p['Código'] || p.Codigo || '').trim() === 'produtor_organizacional';
  });
  if (existe) return false;

  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
    return String(h || '').trim().toLowerCase();
  });
  const linha = headers.map(function (col) {
    if (col === 'código' || col === 'codigo') return 'produtor_organizacional';
    if (col === 'descrição' || col === 'descricao') return 'Produtor(a) Organizacional';
    return '';
  });

  if (headers.indexOf('código') === -1 && headers.indexOf('codigo') === -1) {
    sh.appendRow(['produtor_organizacional', 'Produtor(a) Organizacional']);
  } else {
    sh.appendRow(linha);
  }
  invalidarCacheAbas_([ABAS.PERFIS]);
  return true;
}

function garantirPerfilProdutorOrganizacional() {
  return comLock_(function () {
    const adicionou = garantirPerfilProdutorOrganizacional_();
    return adicionou
      ? 'Perfil "produtor_organizacional" adicionado na aba PERFIS!'
      : 'Perfil "produtor_organizacional" já existe na aba PERFIS (ou aba PERFIS ausente).';
  });
}

function garantirAbasExtras_() {
  garantirAbaPorDefinicao_(ABAS.MESAS_SOM, [
    'Nome_Mesa', 'Canais_JSON', 'Retornos_JSON', 'Atualizado_Em',
    'Cena_Nome', 'Cena_URL', 'Cena_ID_Drive', 'Cena_Data'
  ]);
  garantirAbaPorDefinicao_(ABAS.COMUNICADOS, ['ID_Comunicado', 'ID_Evento', 'Título', 'Mensagem', 'Autor', 'Data_Envio']);
  garantirAbaReunioes_();
  garantirAbaPagamentos_();
  garantirAbaSugeridos_();
  garantirAbaVistos_();
  garantirColunaInstrumento_();
  garantirColunaParticipantes_();
  garantirColunaEstruturaBateriaAgenda_();
  garantirAbaMesasSom_();
  garantirAbaCenasLuz_();
  garantirPerfilProdutorOrganizacional_();
}

function criarEstruturaPlanilha() {
  const ss = getSS();
  const definicoes = [
    { nome: ABAS.USUARIOS, colunas: ['ID', 'Nome', 'CPF', 'SenhaHash', 'SenhaProvisoria', 'Perfil', 'Email', 'Telefone', 'Cachê', 'Ativo', 'Instrumento'] },
    { nome: ABAS.PERFIS, colunas: ['Código', 'Descrição'] },
    { nome: ABAS.AGENDA, colunas: ['ID_Evento', 'Data', 'Cidade', 'Local', 'Endereço', 'CEP', 'Horário_Show_Acústico', 'Horário_Show_Banda', 'Horário_Início_Evento', 'Cachê_Total', 'Status', 'Observações', 'ID_Google_Calendar', 'Participantes_IDs', 'Estrutura_Bateria'] },
    { nome: ABAS.EQUIPES, colunas: ['ID_Evento', 'Equipe', 'Músico_ID', 'Horário_Saída', 'Horário_Montagem_Início', 'Horário_Montagem_Fim'] },
    { nome: ABAS.CACHE_ADICIONAIS, colunas: ['ID_Evento', 'Músico_ID', 'Nome_Adicional', 'Instrumento', 'Valor'] },
    { nome: ABAS.SUBS, colunas: ['Nome', 'Instrumento', 'Telefone', 'Email', 'Valor_Sugerido'] },
    { nome: ABAS.CONTATOS, colunas: ['Músico_ID', 'Nome', 'Telefone', 'Email', 'Emergência'] },
    { nome: ABAS.DESPESAS, colunas: ['ID_Evento', 'Gasolina', 'Pedágio', 'Hotel', 'Total', 'Observações'] },
    { nome: ABAS.REUNIOES, colunas: ['ID_Evento', 'Data', 'Título', 'Conteúdo_HTML', 'Autor', 'Data_Criação'] },
    { nome: ABAS.ARQUIVOS, colunas: ['ID_Evento', 'Nome_Arquivo', 'URL_Drive', 'ID_Drive', 'Autor', 'Data_Upload', 'Permissão'] },
    { nome: ABAS.COMUNICADOS, colunas: ['ID_Comunicado', 'ID_Evento', 'Título', 'Mensagem', 'Autor', 'Data_Envio'] },
    { nome: ABAS.PAGAMENTOS, colunas: ['ID_Pagamento', 'Musico_ID', 'Musico_Nome', 'Eventos_IDs', 'Eventos_JSON', 'Valor_Total', 'Status', 'Nome_Comprovante', 'URL_Drive', 'ID_Drive', 'Observacoes', 'Data_Envio', 'Autor', 'Visto_Em'] },
    { nome: ABAS.EVENTOS_SUGERIDOS, colunas: ['ID_Sugestao', 'Autor_ID', 'Autor_Nome', 'Data', 'Cidade', 'Local', 'Endereco', 'CEP', 'Horario_Inicio', 'Observacoes', 'Status', 'Criado_Em'] },
    { nome: ABAS.VISTOS, colunas: ['Chave_Item', 'Tipo', 'ID_Item', 'Usuario_ID', 'Usuario_Nome', 'Visto_Em'] },
    { nome: ABAS.MESA_SOM_CANAL, colunas: ['Canal#', 'Instrumento', 'Tipo_Cabo', 'Observação'] },
    { nome: ABAS.MESA_SOM_RETORNO, colunas: ['Saída#', 'Destinatário', 'Instrumento', 'Cabo'] },
    { nome: ABAS.MESAS_SOM, colunas: ['Nome_Mesa', 'Canais_JSON', 'Retornos_JSON', 'Atualizado_Em', 'Cena_Nome', 'Cena_URL', 'Cena_ID_Drive', 'Cena_Data'] },
    { nome: ABAS.MAPA_PALCO_LUZ, colunas: ['ID_Item', 'Tipo', 'X', 'Y', 'Rotações', 'Cor', 'ID_Evento'] },
    { nome: ABAS.CENAS_LUZ, colunas: ['ID_Cena', 'ID_Evento', 'Nome_Mesa', 'Cena_Nome', 'Cena_URL', 'Cena_ID_Drive', 'Cena_Data', 'Autor'] },
    { nome: ABAS.LOG_ACESSO, colunas: ['CPF', 'Data_Hora', 'Ação'] },
    { nome: ABAS.CONFIG, colunas: ['Chave', 'Valor'] },
    { nome: ABAS.SESSOES, colunas: ['Token', 'CPF', 'Criado', 'UltimaAcao'] }
  ];

  definicoes.forEach(function (def) {
    let sheet = ss.getSheetByName(def.nome);
    if (!sheet) sheet = ss.insertSheet(def.nome);

    sheet.getRange(1, 1, 1, def.colunas.length)
      .setValues([def.colunas])
      .setBackground(COR_CABECALHO)
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setVerticalAlignment('middle')
      .setHorizontalAlignment('center');

    sheet.setRowHeight(1, 30);
    sheet.setFrozenRows(1);
  });

  getAba(ABAS.USUARIOS).getRange('C:C').setNumberFormat('@');
  getAba(ABAS.AGENDA).getRange('B:B').setNumberFormat('@');
  getAba(ABAS.AGENDA).getRange('F:I').setNumberFormat('@');
  getAba(ABAS.AGENDA).getRange('N:O').setNumberFormat('@');
  getAba(ABAS.EQUIPES).getRange('D:F').setNumberFormat('@');
  getAba(ABAS.EVENTOS_SUGERIDOS).getRange('D:D').setNumberFormat('@');
  getAba(ABAS.EVENTOS_SUGERIDOS).getRange('H:I').setNumberFormat('@');
  getAba(ABAS.LOG_ACESSO).getRange('A:A').setNumberFormat('@');
  getAba(ABAS.SESSOES).getRange('B:B').setNumberFormat('@');

  configurarUsuarioMaster();
  garantirAbasExtras_();

  definicoes.forEach(function (def) {
    const sheet = ss.getSheetByName(def.nome);
    if (sheet.getFilter()) sheet.getFilter().remove();
    sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 2), def.colunas.length).createFilter();
    sheet.autoResizeColumns(1, def.colunas.length);
  });

  invalidarCacheAbas_();
}

/* ============================================================================
- [BLOCO 03] UTILITÁRIOS DE PLANILHA, CACHE, SYNC TEMPO REAL E ROTEAMENTO
- ============================================================================ */

let _SS_INST = null;
let _MEM_CACHE = {};
let _EM_ESCRITA = false;
const PROP_DATA_VERSIONS = 'DATA_VERSIONS_JSON';

const ABAS_CACHEAVEIS = [
  ABAS.USUARIOS, ABAS.PERFIS, ABAS.AGENDA, ABAS.EQUIPES, ABAS.CACHE_ADICIONAIS,
  ABAS.SUBS, ABAS.CONTATOS, ABAS.DESPESAS, ABAS.REUNIOES, ABAS.ARQUIVOS,
  ABAS.COMUNICADOS, ABAS.PAGAMENTOS, ABAS.EVENTOS_SUGERIDOS, ABAS.VISTOS,
  ABAS.MESA_SOM_CANAL, ABAS.MESA_SOM_RETORNO, ABAS.MESAS_SOM,
  ABAS.MAPA_PALCO_LUZ, ABAS.CENAS_LUZ, ABAS.CONFIG
];

const INVALIDACAO_ABAS_POR_ACAO = {
  trocarSenha: [ABAS.USUARIOS],
  criarEvento: [ABAS.AGENDA],
  atualizarEvento: [ABAS.AGENDA],
  deletarEvento: [ABAS.AGENDA],
  sincronizarGoogleCalendar: [ABAS.AGENDA],
  sincronizarEventosFuturosMasterGcal: [ABAS.AGENDA],
  sincronizarUmEventoMasterGcal: [ABAS.AGENDA],
  salvarEquipe: [ABAS.EQUIPES],
  salvarTodasEquipes: [ABAS.EQUIPES],
  cadastrarUsuario: [ABAS.USUARIOS, ABAS.CONTATOS],
  alternarStatusUsuario: [ABAS.USUARIOS],
  resetarSenhaUsuario: [ABAS.USUARIOS],
  calcularDespesas: [ABAS.DESPESAS],
  salvarReuniao: [ABAS.REUNIOES],
  salvarSub: [ABAS.SUBS],
  salvarCache: [ABAS.USUARIOS, ABAS.CACHE_ADICIONAIS],
  uploadArquivo: [ABAS.ARQUIVOS],
  enviarComunicado: [ABAS.COMUNICADOS],
  deletarComunicado: [ABAS.COMUNICADOS],
  registrarPagamento: [ABAS.PAGAMENTOS],
  anexarComprovantePagamento: [ABAS.PAGAMENTOS, ABAS.VISTOS],
  deletarPagamento: [ABAS.PAGAMENTOS, ABAS.VISTOS],
  sugerirEvento: [ABAS.EVENTOS_SUGERIDOS],
  atualizarStatusSugestao: [ABAS.EVENTOS_SUGERIDOS],
  deletarSugestaoEvento: [ABAS.EVENTOS_SUGERIDOS],
  registrarVisto: [ABAS.VISTOS, ABAS.PAGAMENTOS],
  salvarMesaSomCompleta: [ABAS.MESAS_SOM, ABAS.MESA_SOM_CANAL, ABAS.MESA_SOM_RETORNO],
  uploadCenaMesaSom: [ABAS.MESAS_SOM],
  salvarCanalSom: [ABAS.MESAS_SOM, ABAS.MESA_SOM_CANAL],
  salvarRetornoSom: [ABAS.MESAS_SOM, ABAS.MESA_SOM_RETORNO],
  salvarMapaLuz: [ABAS.MAPA_PALCO_LUZ],
  salvarCenaMesaLuz: [ABAS.CENAS_LUZ],
  uploadCenaMesaLuz: [ABAS.CENAS_LUZ],
  deletarCenaMesaLuz: [ABAS.CENAS_LUZ],
  salvarConfig: [ABAS.CONFIG]
};

function getSS() {
  if (!_SS_INST) _SS_INST = SpreadsheetApp.openById(SPREADSHEET_ID);
  return _SS_INST;
}

function getAba(nomeAba) {
  const sheet = getSS().getSheetByName(nomeAba);
  if (!sheet) {
    throw new Error('Aba "' + nomeAba + '" não encontrada. Execute criarEstruturaPlanilha().');
  }
  return sheet;
}

function cacheSerializar_(dados) {
  return JSON.stringify(dados, function (k, v) {
    if (this[k] instanceof Date && !isNaN(this[k].getTime())) {
      return { __d: this[k].getTime() };
    }
    return v;
  });
}

function cacheDesserializar_(str) {
  return JSON.parse(str, function (k, v) {
    if (v && typeof v === 'object' && typeof v.__d === 'number' && Object.keys(v).length === 1) {
      return new Date(v.__d);
    }
    return v;
  });
}

function obterVersoesSync_() {
  const cache = CacheService.getScriptCache();
  try {
    const raw = cache.get('DATA_VERSIONS');
    if (raw) return JSON.parse(raw);
  } catch (e) {}

  let dados = { v: 0, abas: {} };
  try {
    const propRaw = PropertiesService.getScriptProperties().getProperty(PROP_DATA_VERSIONS);
    if (propRaw) dados = JSON.parse(propRaw);
  } catch (e) {}

  try {
    cache.put('DATA_VERSIONS', JSON.stringify(dados), 21600);
  } catch (e) {}
  return dados;
}

function marcarVersoesSync_(listaAbas) {
  const agora = Date.now();
  const dados = obterVersoesSync_();
  dados.v = agora;
  if (!dados.abas || typeof dados.abas !== 'object') dados.abas = {};
  (listaAbas || []).forEach(function (nome) {
    dados.abas[nome] = agora;
  });
  const serial = JSON.stringify(dados);
  try { CacheService.getScriptCache().put('DATA_VERSIONS', serial, 21600); } catch (e) {}
  try { PropertiesService.getScriptProperties().setProperty(PROP_DATA_VERSIONS, serial); } catch (e) {}
  return dados;
}

function invalidarCacheAbas_(listaAbas) {
  const alvos = (listaAbas && listaAbas.length) ? listaAbas : ABAS_CACHEAVEIS;
  const cache = CacheService.getScriptCache();
  const chaves = alvos.map(function (n) {
    delete _MEM_CACHE[n];
    return 'ABA_' + n;
  });
  try { cache.removeAll(chaves); } catch (e) {}
  try { marcarVersoesSync_(alvos); } catch (e) {}
}

function aquecerCacheAbas_(listaAbas) {
  if (_EM_ESCRITA || !listaAbas || !listaAbas.length) return;
  const faltantes = listaAbas.filter(function (nome) {
    return ABAS_CACHEAVEIS.indexOf(nome) !== -1 && _MEM_CACHE[nome] === undefined;
  });
  if (!faltantes.length) return;

  try {
    const chaves = faltantes.map(function (n) { return 'ABA_' + n; });
    const mapa = CacheService.getScriptCache().getAll(chaves);
    faltantes.forEach(function (nome) {
      const raw = mapa['ABA_' + nome];
      if (raw) _MEM_CACHE[nome] = cacheDesserializar_(raw);
    });
  } catch (e) {}
}

function lerRegistros(nomeAba, opcional) {
  const podeUsarCache = !_EM_ESCRITA && ABAS_CACHEAVEIS.indexOf(nomeAba) !== -1;

  if (podeUsarCache) {
    if (_MEM_CACHE[nomeAba] !== undefined) return _MEM_CACHE[nomeAba];
    try {
      const cached = CacheService.getScriptCache().get('ABA_' + nomeAba);
      if (cached) {
        const parsed = cacheDesserializar_(cached);
        _MEM_CACHE[nomeAba] = parsed;
        return parsed;
      }
    } catch (e) {}
  }

  const sheet = opcional ? getSS().getSheetByName(nomeAba) : getAba(nomeAba);
  if (!sheet) return null;

  const ultimaLinha = sheet.getLastRow();
  const ultimaColuna = sheet.getLastColumn();
  const resultado = [];

  if (ultimaLinha > 1 && ultimaColuna >= 1) {
    const dados = sheet.getRange(1, 1, ultimaLinha, ultimaColuna).getValues();
    const headers = dados[0].map(function (h) { return String(h).trim(); });

    for (let idx = 1; idx < dados.length; idx++) {
      const row = dados[idx];
      let temDado = false;
      for (let c = 0; c < row.length; c++) {
        if (row[c] !== '' && row[c] !== null && row[c] !== undefined) {
          temDado = true;
          break;
        }
      }
      if (!temDado) continue;
      const obj = { _row: idx + 1 };
      for (let i = 0; i < headers.length; i++) obj[headers[i]] = row[i];
      resultado.push(obj);
    }
  }

  if (podeUsarCache) {
    _MEM_CACHE[nomeAba] = resultado;
    try {
      const serial = cacheSerializar_(resultado);
      if (serial.length < 95000) {
        CacheService.getScriptCache().put('ABA_' + nomeAba, serial, 300);
      }
    } catch (e) {}
  }
  return resultado;
}

function substituirLinhasAba_(sheet, linhasNovas, numColunas) {
  const ultimaLinha = sheet.getLastRow();
  if (linhasNovas.length > 0) {
    sheet.getRange(2, 1, linhasNovas.length, numColunas).setValues(linhasNovas);
  }
  const inicioLimpeza = linhasNovas.length + 2;
  if (ultimaLinha >= inicioLimpeza) {
    sheet.getRange(inicioLimpeza, 1, ultimaLinha - inicioLimpeza + 1, numColunas).clearContent();
  }
}

function parseNumeroBR_(val, padrao) {
  if (typeof val === 'number' && !isNaN(val)) return val;
  const limpo = String(val === null || val === undefined ? '' : val).trim().replace(',', '.');
  const num = Number(limpo);
  return (isNaN(num) || limpo === '') ? padrao : num;
}

function lerConfig() {
  const cfg = {
    SENHA_PADRAO: 'reprise123',
    IDLE_TIMEOUT: '3600000',
    SYNC_INTERVAL_MS: '20000',
    PRECO_GASOLINA: '6.10',
    CONSUMO_KM_L: '9.5',
    TARIFA_GASOLINA: '0.6',
    TARIFA_PEDAGIO_KM: '0.14',
    VALOR_MEDIO_PRACA_PEDAGIO: '11.80',
    COR_PRIMARIA: '#1F3864',
    COR_SECUNDARIA: '#2E75B6',
    BANNER_URL: '',
    NOME_BANDA: 'Banda Reprise',
    GCAL_DESTINO_ID: 'primary',
    GCAL_LEITURA_IDS: '',
    GOOGLE_CLIENT_ID: '',
    ALIMENTACAO_PADRAO: ''
  };
  try {
    (lerRegistros(ABAS.CONFIG) || []).forEach(function (r) {
      if (r.Chave) cfg[String(r.Chave).trim()] = String(r.Valor !== undefined ? r.Valor : '');
    });
  } catch (e) {}
  return cfg;
}

function gerarId(prefixo) {
  return prefixo + '_' + Utilities.getUuid().split('-')[0].toUpperCase();
}

function formatarDataISO_(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE_PADRAO, 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.substring(0, 10);
  if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) {
    const p = s.split('/');
    return p[2] + '-' + p[1] + '-' + p[0];
  }
  return s.substring(0, 10);
}

function formatarDataHoraBR_(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE_PADRAO, 'dd/MM/yyyy HH:mm');
  }
  return String(val).trim();
}

function formatarHora_(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE_PADRAO, 'HH:mm');
  }
  const m = String(val).trim().match(/(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : String(val).trim();
}

function sanitizarHtml(html) {
  if (!html) return '';
  return String(html)
    .replace(/<script[\s\S]*?>[\s\S]*?<\/script>/gi, '')
    .replace(/<iframe[\s\S]*?>[\s\S]*?<\/iframe>/gi, '')
    .replace(/<object[\s\S]*?>[\s\S]*?<\/object>/gi, '')
    .replace(/<embed[\s\S]*?>/gi, '')
    .replace(/\son\w+\s*=\s*(['"]).*?\1/gi, '')
    .replace(/\son\w+\s*=\s*[^\s>]+/gi, '')
    .replace(/javascript:/gi, '');
}

function comLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  const antes = _EM_ESCRITA;
  _EM_ESCRITA = true;
  try {
    return fn();
  } finally {
    _EM_ESCRITA = antes;
    lock.releaseLock();
  }
}

function responderJson(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function responderICSGet_(params) {
  const p = params || {};
  const start = String(p.start || '').trim();
  const end = String(p.end || '').trim();
  if (!/^\d{8}T\d{6}Z$/.test(start) || !/^\d{8}T\d{6}Z$/.test(end)) {
    return ContentService.createTextOutput('Parâmetros de data inválidos para o evento.')
      .setMimeType(ContentService.MimeType.TEXT);
  }

  const escIcs = function (txt) {
    return String(txt || '')
      .replace(/\\/g, '\\\\')
      .replace(/;/g, '\\;')
      .replace(/,/g, '\\,')
      .replace(/\r?\n/g, '\\n');
  };

  const title = String(p.title || 'Evento Banda Reprise').substring(0, 200);
  const loc = String(p.loc || '').substring(0, 300);
  const desc = String(p.desc || '').substring(0, 1500);
  const uid = String(p.uid || Date.now()).replace(/[^a-zA-Z0-9_.-]/g, '') || String(Date.now());
  const status = String(p.status || '').toUpperCase() === 'CANCELLED' ? 'CANCELLED' : 'CONFIRMED';
  const dtStamp = Utilities.formatDate(new Date(), 'GMT', "yyyyMMdd'T'HHmmss'Z'");

  const baseNome = String(p.file || 'evento_banda_reprise')
    .replace(/\.ics$/i, '')
    .replace(/[^a-zA-Z0-9_-]/g, '_')
    .substring(0, 80) || 'evento_banda_reprise';
  const nomeArquivo = baseNome + '.ics';

  const ics = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//WebAppReprise//Agenda//PT',
    'CALSCALE:GREGORIAN',
    'BEGIN:VEVENT',
    'UID:' + uid + '@webappreprise',
    'DTSTAMP:' + dtStamp,
    'DTSTART:' + start,
    'DTEND:' + end,
    'STATUS:' + status,
    'SUMMARY:' + escIcs(title),
    'LOCATION:' + escIcs(loc),
    'DESCRIPTION:' + escIcs(desc),
    'BEGIN:VALARM',
    'TRIGGER:-P7D',
    'ACTION:DISPLAY',
    'DESCRIPTION:' + escIcs('Falta 1 semana: ' + title),
    'END:VALARM',
    'BEGIN:VALARM',
    'TRIGGER:-P3D',
    'ACTION:DISPLAY',
    'DESCRIPTION:' + escIcs('Faltam 3 dias: ' + title),
    'END:VALARM',
    'BEGIN:VALARM',
    'TRIGGER:-PT3H',
    'ACTION:DISPLAY',
    'DESCRIPTION:' + escIcs('Faltam 3 horas: ' + title),
    'END:VALARM',
    'END:VEVENT',
    'END:VCALENDAR'
  ].join('\r\n') + '\r\n';

  return ContentService.createTextOutput(ics)
    .setMimeType(ContentService.MimeType.ICAL)
    .downloadAsFile(nomeArquivo);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'ping') {
    return responderJson({ ok: true, mensagem: 'API WebApp Reprise operacional.', data: new Date().toISOString() });
  }
  if (e && e.parameter && e.parameter.api === 'ics') {
    return responderICSGet_(e.parameter);
  }
  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Banda Reprise')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no, viewport-fit=cover');
  } catch (err) {
    return responderJson({ ok: true, mensagem: 'Backend GAS pronto para requisições POST (GitHub Pages).' });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    return responderJson(rotearAcao(body.action, body.token || '', body.data || {}));
  } catch (err) {
    return responderJson({ ok: false, erro: err.message || 'Erro interno no servidor.' });
  }
}

function exigirPerfil(usuario, permitidos) {
  if (permitidos.indexOf(usuario.Perfil) === -1) {
    throw new Error('Acesso negado para o perfil "' + usuario.Perfil + '".');
  }
}

function obterBootstrap_(usuario) {
  const podeEquipes = PERFIS_EQUIPES.indexOf(usuario.Perfil) !== -1;
  const ehMaster = usuario.Perfil === 'master';
  const ehOrg = usuario.Perfil === 'produtor_organizacional';
  const abasNecessarias = [
    ABAS.CONFIG, ABAS.AGENDA, ABAS.COMUNICADOS, ABAS.VISTOS
  ];
  if (!ehOrg) {
    abasNecessarias.push(ABAS.EQUIPES, ABAS.ARQUIVOS, ABAS.PAGAMENTOS, ABAS.EVENTOS_SUGERIDOS);
  }
  if (podeEquipes) abasNecessarias.push(ABAS.USUARIOS);
  aquecerCacheAbas_(abasNecessarias);

  const escalas = ehOrg ? {} : mapearEscalasUsuario_(usuario.ID);
  const evs = listarEventos({}, usuario, escalas);
  const listaEventos = evs.ok ? evs.eventos : [];
  const hoje = Utilities.formatDate(new Date(), TIMEZONE_PADRAO, 'yyyy-MM-dd');

  const proximosShows = ehOrg ? [] : listaEventos
    .filter(function (e) {
      return !e.Eh_Evento_Usuario && e.Data && e.Data >= hoje && ehEventoConfirmado_(e.Status) && e.Participo;
    })
    .slice(0, 4)
    .map(function (ev) {
      return {
        ID_Evento: ev.ID_Evento,
        Data: ev.Data,
        Cidade: ev.Cidade,
        Local: ev.Local,
        Status: ev.Status,
        Horario_Inicio_Evento: ev.Horario_Inicio_Evento,
        Horario_Show_Acustico: ev.Horario_Show_Acustico,
        Horario_Show_Banda: ev.Horario_Show_Banda,
        Minha_Equipe: ev.Minha_Equipe || 'Escalado no evento',
        Minha_Saida: ev.Minha_Saida || '-',
        Minha_Montagem_Inicio: ev.Minha_Montagem_Inicio || '-',
        Minha_Montagem_Fim: ev.Minha_Montagem_Fim || '-'
      };
    });

  const arqs = ehOrg ? { ok: true, arquivos: [] } : listarArquivos('');
  const coms = listarComunicados('');
  const pags = ehOrg ? { ok: true, pagamentos: [] } : listarPagamentos_(usuario);
  const vsts = listarVistos_(usuario);

  const payload = {
    config: lerConfig(),
    sync: obterVersoesSync_(),
    proximosShows: proximosShows,
    eventos: listaEventos,
    arquivos: arqs.ok ? arqs.arquivos : [],
    comunicados: coms.ok ? coms.comunicados : [],
    pagamentos: pags.ok ? pags.pagamentos : [],
    vistos: vsts.ok ? vsts.vistos : []
  };
  if (podeEquipes) payload.usuarios = listarUsuariosSemSenha(false, usuario);
  if (ehMaster) {
    const sugs = listarEventosSugeridos_();
    payload.eventosSugeridos = sugs.ok ? sugs.sugestoes : [];
  }
  return payload;
}

function rotearAcao(action, token, data) {
  try {
    const payload = data || {};
    if (action === 'autenticar') return autenticar(payload.cpf, payload.senha);
    if (action === 'logout') return logout(token);

    const sessao = validarToken(token);
    if (!sessao.ok) {
      return { ok: false, sessaoExpirada: true, erro: sessao.erro || 'Sessão inválida ou expirada.' };
    }
    renovarSessao(token, sessao);
    const u = sessao.usuario;

    let res;
    switch (action) {
      case 'checkSync':
        res = { ok: true, sync: obterVersoesSync_() };
        break;
      case 'validarToken': {
        const boot = obterBootstrap_(u);
        res = { ok: true, usuario: u, bootstrap: boot, config: boot.config };
        break;
      }
      case 'bootstrap':
        res = { ok: true, usuario: u, bootstrap: obterBootstrap_(u) };
        break;
      case 'trocarSenha':
        res = trocarSenha(u.CPF, payload.novaSenha, token, sessao);
        break;
      case 'dashboard':
        aquecerCacheAbas_([ABAS.AGENDA, ABAS.EQUIPES]);
        res = dashboard(u.ID);
        break;
      case 'listarEventos':
        aquecerCacheAbas_(
          u.Perfil === 'produtor_organizacional'
            ? [ABAS.AGENDA]
            : [ABAS.AGENDA, ABAS.EQUIPES, ABAS.EVENTOS_SUGERIDOS]
        );
        res = listarEventos(payload.filtros || {}, u);
        break;
      case 'criarEvento':
        exigirPerfil(u, ['master', 'produtor_evento']);
        res = criarEvento(payload, u);
        break;
      case 'atualizarEvento':
        exigirPerfil(u, ['master', 'produtor_evento']);
        res = atualizarEvento(payload, u);
        break;
      case 'deletarEvento':
        exigirPerfil(u, ['master', 'produtor_evento']);
        res = deletarEvento(payload.idEvento, u);
        break;
      case 'sugerirEvento':
        res = sugerirEvento_(payload, u);
        break;
      case 'listarEventosSugeridos':
        exigirPerfil(u, ['master']);
        res = listarEventosSugeridos_();
        break;
      case 'atualizarStatusSugestao':
        exigirPerfil(u, ['master']);
        res = atualizarStatusSugestao_(payload.idSugestao, payload.status);
        break;
      case 'deletarSugestaoEvento':
        res = deletarSugestaoEvento_(payload.idSugestao, u);
        break;
      case 'sincronizarGoogleCalendar':
        res = sincronizarGoogleCalendar(payload.idEvento);
        break;
      case 'listarAgendasMasterGcal':
        exigirPerfil(u, ['master']);
        res = listarAgendasMasterGcal_();
        break;
      case 'lerEventosMasterGcal':
        exigirPerfil(u, ['master']);
        res = lerEventosMasterGcal_(payload.calendarIds);
        break;
      case 'sincronizarEventosFuturosMasterGcal':
        exigirPerfil(u, ['master']);
        res = sincronizarEventosFuturosMasterGcal_(
          payload.calendarIdDestino,
          payload.calendarIdsLeitura,
          payload.ler !== false,
          payload.enviar !== false,
          u
        );
        break;
      case 'sincronizarUmEventoMasterGcal':
        exigirPerfil(u, ['master']);
        res = sincronizarUmEventoMasterGcal_(payload.evento, payload.calendarIdDestino);
        break;
      case 'gerarICS':
        res = gerarICS(payload.idEvento);
        break;
      case 'listarEquipes':
        exigirPerfil(u, PERFIS_EQUIPES);
        res = listarEquipes(payload.idEvento);
        break;
      case 'salvarEquipe':
        exigirPerfil(u, PERFIS_EQUIPES);
        res = salvarEquipe(payload.idEvento, payload.equipe, payload.usuarios, payload.horarios);
        break;
      case 'salvarTodasEquipes':
        exigirPerfil(u, PERFIS_EQUIPES);
        res = salvarTodasEquipes(payload.idEvento, payload.equipesPayload);
        break;
      case 'listarUsuariosAtivos':
        exigirPerfil(u, PERFIS_EQUIPES);
        res = { ok: true, usuarios: listarUsuariosSemSenha(false, u) };
        break;
      case 'listarTodosUsuarios':
        exigirPerfil(u, ['master']);
        aquecerCacheAbas_([ABAS.USUARIOS, ABAS.PERFIS]);
        res = { ok: true, usuarios: listarUsuariosSemSenha(true), perfis: lerRegistros(ABAS.PERFIS) };
        break;
      case 'cadastrarUsuario':
        exigirPerfil(u, ['master']);
        res = cadastrarUsuario(payload, u);
        break;
      case 'alternarStatusUsuario':
        exigirPerfil(u, ['master']);
        res = alternarStatusUsuario(payload.musicoID, payload.ativo, u);
        break;
      case 'resetarSenhaUsuario':
        exigirPerfil(u, ['master']);
        res = resetarSenhaUsuario(payload.musicoID, u);
        break;
      case 'consultarDespesasPreview':
        exigirPerfil(u, ['master', 'produtor_evento']);
        res = calcularDespesasMultiCarros_(payload, false);
        break;
      case 'calcularDespesas':
        exigirPerfil(u, ['master', 'produtor_evento']);
        res = calcularDespesasMultiCarros_(payload, true);
        break;
      case 'listarDespesas':
        exigirPerfil(u, ['master', 'produtor_evento']);
        res = listarDespesas(payload.idEvento);
        break;
      case 'consultarRotaReuniao':
        exigirPerfil(u, PERFIS_REUNIOES);
        res = consultarRotaReuniao_(payload);
        break;
      case 'salvarReuniao':
        exigirPerfil(u, PERFIS_REUNIOES);
        res = salvarReuniao(payload.idEvento, payload.html, payload.titulo, u.Nome);
        break;
      case 'listarReunioes':
        exigirPerfil(u, PERFIS_REUNIOES);
        res = listarReunioes(payload.idEvento);
        break;
      case 'listarContatos':
        exigirPerfil(u, ['master', 'produtor_evento']);
        aquecerCacheAbas_(u.Perfil === 'master' ? [ABAS.CONTATOS, ABAS.SUBS] : [ABAS.CONTATOS]);
        res = listarContatos(u.Perfil);
        break;
      case 'listarSubs':
        exigirPerfil(u, ['master']);
        res = listarSubs();
        break;
      case 'salvarSub':
        exigirPerfil(u, ['master']);
        res = salvarSub(payload);
        break;
      case 'salvarCache':
        exigirPerfil(u, ['master']);
        res = salvarCache(payload.idEvento, payload.musicoID, payload.valor, payload.adicional);
        break;
      case 'calcularGanhos':
        exigirPerfil(u, ['master']);
        res = calcularGanhos(payload.idEvento);
        break;
      case 'listarEventosUsuarioPagamento':
        exigirPerfil(u, ['master']);
        res = listarEventosUsuarioPagamento_(payload.musicoID);
        break;
      case 'registrarPagamento':
        exigirPerfil(u, ['master']);
        res = registrarPagamento_(payload, u);
        break;
      case 'anexarComprovantePagamento':
        exigirPerfil(u, ['master']);
        res = anexarComprovantePagamento_(payload, u);
        break;
      case 'listarPagamentos':
        res = listarPagamentos_(u);
        break;
      case 'deletarPagamento':
        exigirPerfil(u, ['master']);
        res = deletarPagamento_(payload.idPagamento);
        break;
      case 'registrarVisto':
        res = registrarVisto_(payload.tipo, payload.idItem, u);
        break;
      case 'listarVistos':
        res = listarVistos_(u);
        break;
      case 'uploadArquivo':
        exigirPerfil(u, PERFIS_PRODUTORES);
        res = uploadArquivo(payload.base64, payload.nome, payload.idEvento, payload.mimeType, u.Nome);
        break;
      case 'listarArquivos':
        if (u.Perfil === 'produtor_organizacional') {
          res = { ok: false, erro: 'Acesso negado aos arquivos do Drive.' };
        } else {
          res = listarArquivos(payload.idEvento);
        }
        break;
      case 'enviarComunicado':
        exigirPerfil(u, PERFIS_COMUNICADOS);
        res = enviarComunicado(payload.idEvento, payload.titulo, payload.mensagem, u.Nome);
        break;
      case 'listarComunicados':
        res = listarComunicados(payload.idEvento);
        break;
      case 'deletarComunicado':
        exigirPerfil(u, PERFIS_COMUNICADOS);
        res = deletarComunicado(payload.idComunicado);
        break;
      case 'listarMesasSom':
      case 'listarCanaisSom':
        res = listarMesasSom(payload.nomeMesa);
        break;
      case 'salvarMesaSomCompleta':
        exigirPerfil(u, ['master', 'tecnico_som']);
        res = salvarMesaSomCompleta(payload.nomeMesa, payload.canais, payload.retornos, payload);
        break;
      case 'uploadCenaMesaSom':
        exigirPerfil(u, ['master', 'tecnico_som']);
        res = uploadCenaMesaSom_(payload, u);
        break;
      case 'salvarCanalSom':
        exigirPerfil(u, ['master', 'tecnico_som']);
        res = salvarCanalSom(payload.canal, payload.instrumento, payload.cabo, payload.obs, payload.nomeMesa);
        break;
      case 'salvarRetornoSom':
        exigirPerfil(u, ['master', 'tecnico_som']);
        res = salvarRetornoSom(payload.saida, payload.destinatario, payload.instrumento, payload.cabo, payload.nomeMesa);
        break;
      case 'carregarMapaLuz':
        res = carregarMapaLuz(payload.idEvento);
        break;
      case 'salvarMapaLuz':
        exigirPerfil(u, ['master', 'tecnico_luz']);
        res = salvarMapaLuz(payload.idEvento, payload.itensJson);
        break;
      case 'listarCenasLuz':
        res = listarCenasLuz_(payload.idEvento);
        break;
      case 'salvarCenaMesaLuz':
        exigirPerfil(u, ['master', 'tecnico_luz']);
        res = salvarCenaMesaLuz_(payload, u);
        break;
      case 'uploadCenaMesaLuz':
        exigirPerfil(u, ['master', 'tecnico_luz']);
        res = uploadCenaMesaLuz_(payload, u);
        break;
      case 'deletarCenaMesaLuz':
        exigirPerfil(u, ['master', 'tecnico_luz']);
        res = deletarCenaMesaLuz_(payload.idCena);
        break;
      case 'salvarConfig':
        exigirPerfil(u, ['master']);
        res = salvarConfig(payload);
        break;
      default:
        res = { ok: false, erro: 'Ação desconhecida: ' + action };
    }

    if (res && res.ok && INVALIDACAO_ABAS_POR_ACAO[action]) {
      invalidarCacheAbas_(INVALIDACAO_ABAS_POR_ACAO[action]);
      res.sync = obterVersoesSync_();
    }
    return res;
  } catch (err) {
    return { ok: false, erro: err.message || 'Erro ao processar requisição.' };
  }
}

/* ============================================================================
 * [BLOCO 04] AUTENTICAÇÃO, SESSÃO PERSISTENTE (SEM LOGOUT POR TEMPO) E USUÁRIOS
 * ============================================================================ */

function limparCPF(cpf) {
  const d = String(cpf || '').replace(/\D/g, '');
  return (d.length > 0 && d.length < 11) ? ('00000000000' + d).slice(-11) : d;
}

function validarCPF(cpf) {
  const c = String(cpf || '').replace(/\D/g, '');
  if (c.length !== 11 || /^(\d)\1{10}$/.test(c)) return false;

  let soma = 0;
  for (let i = 0; i < 9; i++) soma += parseInt(c.charAt(i), 10) * (10 - i);
  let resto = (soma * 10) % 11;
  if (resto === 10) resto = 0;
  if (resto !== parseInt(c.charAt(9), 10)) return false;

  soma = 0;
  for (let i = 0; i < 10; i++) soma += parseInt(c.charAt(i), 10) * (11 - i);
  resto = (soma * 10) % 11;
  if (resto === 10) resto = 0;
  return resto === parseInt(c.charAt(10), 10);
}

function gerarSalt() {
  return Utilities.getUuid().replace(/-/g, '').substring(0, 16);
}

function hashSenha(senha, salt) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(salt || '') + String(senha),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function (b) {
    const v = b < 0 ? b + 256 : b;
    return ('0' + v.toString(16)).slice(-2);
  }).join('');
}

function logAcesso(cpf, acao) {
  try {
    getAba(ABAS.LOG_ACESSO).appendRow([limparCPF(cpf), new Date(), acao]);
  } catch (e) {}
}

function sanitizarUsuario_(user) {
  return {
    ID: user.ID,
    Nome: user.Nome,
    CPF: limparCPF(user.CPF),
    SenhaProvisoria: user.SenhaProvisoria === true || String(user.SenhaProvisoria).toUpperCase() === 'TRUE',
    Perfil: String(user.Perfil || '').trim(),
    Email: user.Email || '',
    Telefone: user.Telefone || '',
    Cache: parseNumeroBR_(user['Cachê'], 0),
    Ativo: user.Ativo !== false && String(user.Ativo).toUpperCase() !== 'FALSE',
    Instrumento: String(user.Instrumento || '')
  };
}

function listarUsuariosSemSenha(incluirInativos, solicitante) {
  const ehOrg = Boolean(solicitante && String(solicitante.Perfil || '').trim() === 'produtor_organizacional');
  return lerRegistros(ABAS.USUARIOS)
    .map(function (user) {
      const limpo = sanitizarUsuario_(user);
      if (ehOrg) {
        return {
          ID: limpo.ID,
          Nome: limpo.Nome,
          CPF: '',
          SenhaProvisoria: false,
          Perfil: limpo.Perfil,
          Email: limpo.Email,
          Telefone: limpo.Telefone,
          Cache: 0,
          Ativo: limpo.Ativo,
          Instrumento: limpo.Instrumento
        };
      }
      return limpo;
    })
    .filter(function (u) { return incluirInativos ? true : u.Ativo; });
}

function verificarSenha_(user, senhaDigitada) {
  const armazenado = String(user.SenhaHash || '').trim();
  if (!armazenado) return false;

  if (armazenado.indexOf(':') !== -1) {
    const partes = armazenado.split(':');
    return hashSenha(senhaDigitada, partes[0]) === partes[1];
  }

  const hashSimples = hashSenha(senhaDigitada, '');
  const hashComCpf = hashSenha(senhaDigitada, limparCPF(user.CPF));
  if (armazenado === hashSimples || armazenado === hashComCpf) {
    const novoSalt = gerarSalt();
    getAba(ABAS.USUARIOS).getRange(user._row, 4).setValue(novoSalt + ':' + hashSenha(senhaDigitada, novoSalt));
    invalidarCacheAbas_([ABAS.USUARIOS]);
    return true;
  }
  return false;
}

function limparNomeUsuario_(nome, instrumento) {
  let nomeLimpo = String(nome || '').trim();
  const instLimpo = String(instrumento || '').trim();
  if (instLimpo) {
    const escRegex = instLimpo.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    nomeLimpo = nomeLimpo.replace(new RegExp('\\s*\\(\\s*' + escRegex + '\\s*\\)\\s*$', 'i'), '').trim();
  }
  return nomeLimpo;
}

function autenticar(cpf, senha) {
  const cpfLimpo = String(cpf || '').replace(/\D/g, '');
  if (!validarCPF(cpfLimpo)) return { ok: false, erro: 'CPF inválido. Verifique os 11 dígitos.' };
  if (!senha) return { ok: false, erro: 'Informe sua senha.' };

  aquecerCacheAbas_([ABAS.USUARIOS, ABAS.CONFIG]);

  const user = lerRegistros(ABAS.USUARIOS).find(function (u) { return limparCPF(u.CPF) === cpfLimpo; });
  if (!user) {
    logAcesso(cpfLimpo, 'LOGIN_FALHA_NAO_ENCONTRADO');
    return { ok: false, erro: 'CPF ou senha incorretos.' };
  }
  if (user.Ativo === false || String(user.Ativo).toUpperCase() === 'FALSE') {
    logAcesso(cpfLimpo, 'LOGIN_BLOQUEADO_INATIVO');
    return { ok: false, erro: 'Usuário inativo. Contate o produtor master.' };
  }
  if (!verificarSenha_(user, senha)) {
    logAcesso(cpfLimpo, 'LOGIN_FALHA_SENHA');
    return { ok: false, erro: 'CPF ou senha incorretos.' };
  }

  const token = Utilities.getUuid() + '_' + Date.now();
  const agora = Date.now();
  const usuarioLimpo = sanitizarUsuario_(user);

  comLock_(function () {
    getAba(ABAS.SESSOES).appendRow([token, cpfLimpo, new Date(agora), agora]);
  });

  try {
    CacheService.getScriptCache().put('SESS_' + token, JSON.stringify({
      usuario: usuarioLimpo,
      ultimaAcao: agora,
      ultimoSyncPlanilha: agora
    }), 21600);
  } catch (e) {}

  logAcesso(cpfLimpo, 'LOGIN_OK');
  const boot = obterBootstrap_(usuarioLimpo);

  return {
    ok: true,
    token: token,
    trocaObrigatoria: usuarioLimpo.SenhaProvisoria,
    usuario: usuarioLimpo,
    config: boot.config,
    bootstrap: boot
  };
}

function limparSessoesExpiradas_() {
  // Desativado: sessões permanecem ativas até o usuário clicar em "Sair"
  return;
}

function validarToken(token) {
  if (!token) return { ok: false, erro: 'Sessão não informada.' };
  const cache = CacheService.getScriptCache();

  // 1) Busca sessão + CONFIG em 1 única chamada ao CacheService (sem expiração por inatividade)
  let sessaoRaw = null;
  try {
    const mapa = cache.getAll(['SESS_' + token, 'ABA_' + ABAS.CONFIG]);
    sessaoRaw = mapa['SESS_' + token] || null;
    if (mapa['ABA_' + ABAS.CONFIG]) {
      _MEM_CACHE[ABAS.CONFIG] = cacheDesserializar_(mapa['ABA_' + ABAS.CONFIG]);
    }
  } catch (e) {}

  if (sessaoRaw) {
    try {
      const s = JSON.parse(sessaoRaw);
      return { ok: true, usuario: s.usuario, _sessaoCache: s };
    } catch (e) {}
  }

  // 2) Fallback: aba SESSOES (quando o cache de 6h do GAS expira, recarrega sem deslogar)
  const sessao = lerRegistros(ABAS.SESSOES).find(function (s) { return String(s.Token) === String(token); });
  if (!sessao) return { ok: false, erro: 'Sessão inválida ou encerrada.' };

  const cpfSessao = limparCPF(sessao.CPF);
  const user = lerRegistros(ABAS.USUARIOS).find(function (u) { return limparCPF(u.CPF) === cpfSessao; });
  if (!user || user.Ativo === false || String(user.Ativo).toUpperCase() === 'FALSE') {
    return { ok: false, erro: 'Usuário indisponível.' };
  }

  const usuarioLimpo = sanitizarUsuario_(user);
  const objCache = { usuario: usuarioLimpo, ultimaAcao: Date.now(), ultimoSyncPlanilha: Date.now() };
  try { cache.put('SESS_' + token, JSON.stringify(objCache), 21600); } catch (e) {}

  return { ok: true, usuario: usuarioLimpo, _sessaoCache: objCache };
}

function renovarSessao(token, sessaoValida) {
  if (!token || !sessaoValida) return;
  const s = sessaoValida._sessaoCache || { usuario: sessaoValida.usuario, ultimoSyncPlanilha: 0 };
  s.ultimaAcao = Date.now();
  try {
    CacheService.getScriptCache().put('SESS_' + token, JSON.stringify(s), 21600);
  } catch (e) {}
}

function encerrarSessoesPorCPF_(cpfLimpo) {
  const sh = getAba(ABAS.SESSOES);
  const sessoes = lerRegistros(ABAS.SESSOES);
  const mantidas = [];
  const chavesCache = [];

  sessoes.forEach(function (s) {
    if (limparCPF(s.CPF) === cpfLimpo) {
      chavesCache.push('SESS_' + s.Token);
    } else {
      mantidas.push([s.Token, limparCPF(s.CPF), s.Criado, s.UltimaAcao]);
    }
  });

  if (chavesCache.length) {
    try { CacheService.getScriptCache().removeAll(chavesCache); } catch (e) {}
    substituirLinhasAba_(sh, mantidas, 4);
  }
}

function logout(token) {
  if (!token) return { ok: true };
  try { CacheService.getScriptCache().remove('SESS_' + token); } catch (e) {}
  return comLock_(function () {
    const sh = getAba(ABAS.SESSOES);
    const sessoes = lerRegistros(ABAS.SESSOES);
    const mantidas = [];
    let removeu = false;

    sessoes.forEach(function (s) {
      if (String(s.Token) === String(token)) {
        logAcesso(s.CPF, 'LOGOUT_MANUAL');
        removeu = true;
      } else {
        mantidas.push([s.Token, limparCPF(s.CPF), s.Criado, s.UltimaAcao]);
      }
    });
    if (removeu) substituirLinhasAba_(sh, mantidas, 4);
    return { ok: true };
  });
}

function trocarSenha(cpf, novaSenha, tokenAtual, sessaoAtual) {
  const padrao = String(lerConfig().SENHA_PADRAO || 'reprise123').toLowerCase();
  if (!novaSenha || String(novaSenha).length < 6) return { ok: false, erro: 'A nova senha deve ter no mínimo 6 caracteres.' };
  if (String(novaSenha).toLowerCase() === padrao) return { ok: false, erro: 'Escolha uma senha diferente da senha inicial padrão.' };

  return comLock_(function () {
    const cpfLimpo = limparCPF(cpf);
    const sh = getAba(ABAS.USUARIOS);
    const alvo = lerRegistros(ABAS.USUARIOS).find(function (u) { return limparCPF(u.CPF) === cpfLimpo; });
    if (!alvo) return { ok: false, erro: 'Usuário não encontrado.' };

    const salt = gerarSalt();
    sh.getRange(alvo._row, 4, 1, 2).setValues([[salt + ':' + hashSenha(novaSenha, salt), false]]);

    if (tokenAtual && sessaoAtual && sessaoAtual._sessaoCache) {
      sessaoAtual._sessaoCache.usuario.SenhaProvisoria = false;
      try {
        CacheService.getScriptCache().put('SESS_' + tokenAtual, JSON.stringify(sessaoAtual._sessaoCache), 21600);
      } catch (e) {}
    }

    logAcesso(cpfLimpo, 'TROCA_SENHA');
    return { ok: true, mensagem: 'Senha alterada com sucesso.' };
  });
}

function cadastrarUsuario(dados, masterUser) {
  const instrumento = String(dados.Instrumento || '').trim();
  const nome = limparNomeUsuario_(dados.Nome, instrumento);
  const cpfLimpo = String(dados.CPF || '').replace(/\D/g, '');
  const perfil = String(dados.Perfil || 'musico').trim();

  if (!nome) return { ok: false, erro: 'Informe o nome completo do usuário.' };
  if (!validarCPF(cpfLimpo)) return { ok: false, erro: 'CPF inválido. Verifique os 11 dígitos.' };

  return comLock_(function () {
    const existentes = lerRegistros(ABAS.USUARIOS);
    if (existentes.some(function (u) { return limparCPF(u.CPF) === cpfLimpo; })) {
      return { ok: false, erro: 'Já existe um usuário cadastrado com este CPF.' };
    }

    const senhaPadrao = String(lerConfig().SENHA_PADRAO || 'reprise123');
    const salt = gerarSalt();
    const novoId = gerarId('USR');

    const shUsers = getAba(ABAS.USUARIOS);
    shUsers.getRange('C:C').setNumberFormat('@');
    shUsers.appendRow([
      novoId, nome, cpfLimpo, salt + ':' + hashSenha(senhaPadrao, salt), true, perfil,
      String(dados.Email || '').trim(), String(dados.Telefone || '').trim(),
      parseNumeroBR_(dados.Cache, 0), true, instrumento
    ]);

    getAba(ABAS.CONTATOS).appendRow([
      novoId, nome, String(dados.Telefone || '').trim(), String(dados.Email || '').trim(),
      String(dados.Emergencia || 'Não informado').trim()
    ]);

    logAcesso(masterUser.CPF, 'CADASTRAR_USUARIO_' + cpfLimpo);
    return { ok: true, idUsuario: novoId, mensagem: 'Usuário "' + nome + '" cadastrado! Senha inicial: ' + senhaPadrao };
  });
}

function alternarStatusUsuario(musicoID, ativo, masterUser) {
  return comLock_(function () {
    const sh = getAba(ABAS.USUARIOS);
    const alvo = lerRegistros(ABAS.USUARIOS).find(function (u) { return u.ID === musicoID; });
    if (!alvo) return { ok: false, erro: 'Usuário não encontrado.' };
    if (limparCPF(alvo.CPF) === limparCPF(masterUser.CPF) && !ativo) {
      return { ok: false, erro: 'Você não pode inativar o seu próprio usuário Master.' };
    }
    sh.getRange(alvo._row, 10).setValue(Boolean(ativo));
    if (!ativo) encerrarSessoesPorCPF_(limparCPF(alvo.CPF));
    logAcesso(masterUser.CPF, (ativo ? 'ATIVAR_' : 'INATIVAR_') + musicoID);
    return { ok: true, mensagem: 'Usuário ' + (ativo ? 'ativado' : 'inativado') + ' com sucesso.' };
  });
}

function resetarSenhaUsuario(musicoID, masterUser) {
  return comLock_(function () {
    const sh = getAba(ABAS.USUARIOS);
    const alvo = lerRegistros(ABAS.USUARIOS).find(function (u) { return u.ID === musicoID; });
    if (!alvo) return { ok: false, erro: 'Usuário não encontrado.' };

    const senhaPadrao = String(lerConfig().SENHA_PADRAO || 'reprise123');
    const salt = gerarSalt();
    sh.getRange(alvo._row, 4, 1, 2).setValues([[salt + ':' + hashSenha(senhaPadrao, salt), true]]);
    encerrarSessoesPorCPF_(limparCPF(alvo.CPF));
    logAcesso(masterUser.CPF, 'RESET_SENHA_' + musicoID);
    return { ok: true, mensagem: 'Senha de ' + alvo.Nome + ' redefinida para "' + senhaPadrao + '".' };
  });
}

/* ============================================================================
- [BLOCO 05] DASHBOARD, AGENDA E .ICS (COM ESTRUTURA_BATERIA)
- ============================================================================ */

function ehEventoConfirmado_(status) {
  return String(status || '').trim().toLowerCase() === 'confirmado';
}

function parseParticipantesIDs_(val) {
  if (Array.isArray(val)) {
    return val.map(function (id) { return String(id || '').trim(); }).filter(Boolean);
  }
  const s = String(val || '').trim();
  if (!s) return [];
  return s.split(',').map(function (id) { return String(id || '').trim(); }).filter(Boolean);
}

function normalizarEstruturaBateria_(val) {
  const bruto = String(val === null || val === undefined ? '' : val).trim();
  if (!bruto) return '';
  const mapa = {
    'acustica': 'Acústica',
    'acústica': 'Acústica',
    'eletronica': 'Eletrônica',
    'eletrônica': 'Eletrônica',
    'possui corpo': 'Possui corpo',
    'corpo': 'Possui corpo'
  };
  return mapa[bruto.toLowerCase()] || bruto;
}

function extrairEstruturaBateriaDeObs_(obsRaw) {
  const m = String(obsRaw || '').match(/bateria\s*[:\-–]\s*(ac[úu]stica|eletr[ôo]nica|possui\s+corpo)/i);
  return m ? normalizarEstruturaBateria_(m[1]) : '';
}

function sanitizarObservacoesParaUsuario_(obsRaw, podeVerDetalhesInternos) {
  const texto = String(obsRaw || '').trim();
  if (!texto) return '';
  if (podeVerDetalhesInternos) return texto;

  const partesFiltradas = texto
    .split(/\s*\|\s*/)
    .map(function (parte) { return parte.trim(); })
    .filter(function (parte) {
      if (!parte) return false;
      return !/^(alimenta[cç][aã]o|forma[cç][aã]o|pagamento|contrato|dura[cç][aã]o)\s*:/i.test(parte);
    });

  return partesFiltradas.join(' | ').trim();
}

function mapearEscalasUsuario_(usuarioID) {
  const mapa = {};
  if (!usuarioID) return mapa;
  (lerRegistros(ABAS.EQUIPES) || []).forEach(function (eq) {
    if (String(eq['Músico_ID']) === String(usuarioID)) {
      mapa[eq.ID_Evento] = {
        equipe: 'Equipe ' + eq.Equipe,
        saida: formatarHora_(eq['Horário_Saída']) || '-',
        montagemInicio: formatarHora_(eq['Horário_Montagem_Início']) || '-',
        montagemFim: formatarHora_(eq['Horário_Montagem_Fim']) || '-'
      };
    }
  });
  return mapa;
}

function dashboard(usuarioID) {
  const hoje = Utilities.formatDate(new Date(), TIMEZONE_PADRAO, 'yyyy-MM-dd');
  const escalas = mapearEscalasUsuario_(usuarioID);
  const uid = String(usuarioID || '').trim();

  const eventos = (lerRegistros(ABAS.AGENDA) || [])
    .map(function (ev) {
      const partIds = parseParticipantesIDs_(ev.Participantes_IDs);
      const escala = escalas[ev.ID_Evento] || null;
      const participo = partIds.length > 0 ? partIds.indexOf(uid) !== -1 : Boolean(escala);
      return {
        raw: ev,
        DataISO: formatarDataISO_(ev.Data),
        participo: participo,
        escala: escala
      };
    })
    .filter(function (item) {
      return (
        item.DataISO &&
        item.DataISO >= hoje &&
        ehEventoConfirmado_(item.raw.Status) &&
        item.participo
      );
    })
    .sort(function (a, b) { return a.DataISO.localeCompare(b.DataISO); })
    .slice(0, 4);

  const proximosShows = eventos.map(function (item) {
    const ev = item.raw;
    const escala = item.escala;
    const estruturaBateria = normalizarEstruturaBateria_(
      ev.Estrutura_Bateria || extrairEstruturaBateriaDeObs_(ev['Observações'])
    );
    return {
      ID_Evento: ev.ID_Evento,
      Data: item.DataISO,
      Cidade: ev.Cidade || '',
      Local: ev.Local || '',
      Status: ev.Status || 'Confirmado',
      Estrutura_Bateria: estruturaBateria,
      Horario_Inicio_Evento: formatarHora_(ev['Horário_Início_Evento']),
      Horario_Show_Acustico: formatarHora_(ev['Horário_Show_Acústico']),
      Horario_Show_Banda: formatarHora_(ev['Horário_Show_Banda']),
      Minha_Equipe: escala ? escala.equipe : 'Escalado no evento',
      Minha_Saida: escala ? escala.saida : '-',
      Minha_Montagem_Inicio: escala ? escala.montagemInicio : '-',
      Minha_Montagem_Fim: escala ? escala.montagemFim : '-'
    };
  });

  return { ok: true, proximosShows: proximosShows };
}

function listarEventos(filtros, usuario, escalasPrecalculadas) {
  const f = filtros || {};
  const ehOrg = Boolean(usuario && usuario.Perfil === 'produtor_organizacional');
  const ehGestor = Boolean(usuario && ['master', 'produtor_evento'].indexOf(usuario.Perfil) !== -1);
  const podeVerTodosShows = ehGestor || ehOrg;
  const podeVerDetalhesInternos = ehGestor || ehOrg;
  const ehMaster = Boolean(usuario && usuario.Perfil === 'master');
  const uid = usuario ? String(usuario.ID || '').trim() : '';
  const escalas = escalasPrecalculadas || mapearEscalasUsuario_(uid);

  let eventos = (lerRegistros(ABAS.AGENDA) || []).map(function (ev) {
    const escala = escalas[ev.ID_Evento] || null;
    const partIds = parseParticipantesIDs_(ev.Participantes_IDs);
    const participo = partIds.length > 0 ? partIds.indexOf(uid) !== -1 : Boolean(escala);
    const estruturaBateria = normalizarEstruturaBateria_(
      ev.Estrutura_Bateria || extrairEstruturaBateriaDeObs_(ev['Observações'])
    );

    return {
      ID_Evento: ev.ID_Evento,
      Data: formatarDataISO_(ev.Data),
      Cidade: String(ev.Cidade || ''),
      Local: String(ev.Local || ''),
      Endereco: String(ev['Endereço'] || ''),
      CEP: String(ev.CEP || ''),
      Estrutura_Bateria: estruturaBateria,
      Horario_Show_Acustico: formatarHora_(ev['Horário_Show_Acústico']),
      Horario_Show_Banda: formatarHora_(ev['Horário_Show_Banda']),
      Horario_Inicio_Evento: formatarHora_(ev['Horário_Início_Evento']),
      Cache_Total: ehGestor ? parseNumeroBR_(ev['Cachê_Total'], 0) : 0,
      Status: String(ev.Status || 'Confirmado'),
      Observacoes: sanitizarObservacoesParaUsuario_(ev['Observações'], podeVerDetalhesInternos),
      ID_Google_Calendar: String(ev.ID_Google_Calendar || ''),
      Participantes_IDs: partIds,
      Participo: participo,
      Eh_Evento_Usuario: false,
      Autor_ID: '',
      Autor_Nome: '',
      Minha_Equipe: escala ? escala.equipe : '',
      Minha_Saida: escala ? escala.saida : '',
      Minha_Montagem_Inicio: escala ? escala.montagemInicio : '',
      Minha_Montagem_Fim: escala ? escala.montagemFim : ''
    };
  });

  if (ehOrg) {
    eventos = eventos.filter(function (e) { return ehEventoConfirmado_(e.Status); });
  } else if (!ehGestor || f.apenasMeusConfirmados === true) {
    eventos = eventos.filter(function (e) {
      return ehEventoConfirmado_(e.Status) && e.Participo;
    });
  }

  const eventosUsuariosRaw = ehOrg ? [] : (lerRegistros(ABAS.EVENTOS_SUGERIDOS, true) || []);
  const eventosUsuarios = eventosUsuariosRaw
    .filter(function (s) {
      const st = String(s.Status || '').trim().toLowerCase();
      if (st === 'arquivado' || st === 'cancelado') return false;
      return ehMaster || String(s.Autor_ID || '').trim() === uid;
    })
    .map(function (s) {
      return {
        ID_Evento: String(s.ID_Sugestao || ''),
        ID_Sugestao: String(s.ID_Sugestao || ''),
        Data: formatarDataISO_(s.Data),
        Cidade: String(s.Cidade || ''),
        Local: String(s.Local || ''),
        Endereco: String(s.Endereco || ''),
        CEP: String(s.CEP || ''),
        Estrutura_Bateria: '',
        Horario_Show_Acustico: '',
        Horario_Show_Banda: '',
        Horario_Inicio_Evento: formatarHora_(s.Horario_Inicio),
        Cache_Total: 0,
        Status: 'Confirmado',
        Status_Origem: String(s.Status || 'Adicionado'),
        Observacoes: String(s.Observacoes || ''),
        ID_Google_Calendar: '',
        Participantes_IDs: [],
        Participo: true,
        Eh_Evento_Usuario: true,
        Autor_ID: String(s.Autor_ID || ''),
        Autor_Nome: String(s.Autor_Nome || 'Usuário'),
        Criado_Em: formatarDataHoraBR_(s.Criado_Em),
        Minha_Equipe: '',
        Minha_Saida: '',
        Minha_Montagem_Inicio: '',
        Minha_Montagem_Fim: ''
      };
    });

  eventos = eventos.concat(eventosUsuarios);

  if (f.mes) {
    eventos = eventos.filter(function (e) { return e.Data.indexOf(f.mes) === 0; });
  }
  if (f.status && podeVerTodosShows && !ehOrg) {
    eventos = eventos.filter(function (e) { return e.Status.toLowerCase() === String(f.status).toLowerCase(); });
  }
  if (f.cidade) {
    const q = String(f.cidade).toLowerCase();
    eventos = eventos.filter(function (e) { return e.Cidade.toLowerCase().indexOf(q) !== -1; });
  }

  eventos.sort(function (a, b) { return a.Data.localeCompare(b.Data); });
  return { ok: true, eventos: eventos };
}

function criarEvento(dados, usuario) {
  if (!dados.Data || !dados.Cidade || !dados.Local) {
    return { ok: false, erro: 'Preencha Data, Cidade e Local.' };
  }
  const participantes = parseParticipantesIDs_(dados.Participantes_IDs);
  if (participantes.length === 0) {
    return { ok: false, erro: 'Selecione pelo menos 1 usuário participante do evento.' };
  }

  const id = gerarId('EVT');
  const dataISO = formatarDataISO_(dados.Data);
  const status = String(dados.Status || 'Confirmado');
  const estruturaBateria = normalizarEstruturaBateria_(
    dados.Estrutura_Bateria || extrairEstruturaBateriaDeObs_(dados.Observacoes)
  );
  const suprimirPush = Boolean(dados.Suprimir_Push) || status.toLowerCase() === 'orçamento' || status.toLowerCase() === 'orcamento';

  comLock_(function () {
    garantirColunaParticipantes_();
    const colBateria = garantirColunaEstruturaBateriaAgenda_();
    const sh = getAba(ABAS.AGENDA);
    sh.appendRow([
      id,
      String(dados.Data),
      String(dados.Cidade),
      String(dados.Local),
      String(dados.Endereco || ''),
      String(dados.CEP || ''),
      String(dados.Horario_Show_Acustico || ''),
      String(dados.Horario_Show_Banda || ''),
      String(dados.Horario_Inicio_Evento || ''),
      parseNumeroBR_(dados.Cache_Total, 0),
      status,
      String(dados.Observacoes || ''),
      '',
      participantes.join(',')
    ]);
    const novaLinha = sh.getLastRow();
    sh.getRange(novaLinha, colBateria).setValue(estruturaBateria);
    if (usuario) logAcesso(usuario.CPF, 'CRIAR_EVENTO_' + id + '_' + status);
  });

  if (!suprimirPush) {
    notificarUsuariosPush_(
      'Novo show: ' + String(dados.Cidade),
      String(dados.Local) + ' em ' + dataISO + ' (' + status + ').',
      participantes,
      null,
      false
    );
  }

  return { ok: true, idEvento: id, status: status, estruturaBateria: estruturaBateria, mensagem: 'Evento salvo na agenda como ' + status + '.' };
}

function atualizarEvento(dados, usuario) {
  if (!dados.ID_Evento) return { ok: false, erro: 'ID do evento não informado.' };
  const participantes = parseParticipantesIDs_(dados.Participantes_IDs);
  if (participantes.length === 0) {
    return { ok: false, erro: 'Selecione pelo menos 1 usuário participante do evento.' };
  }

  const status = String(dados.Status || 'Confirmado');

  return comLock_(function () {
    garantirColunaParticipantes_();
    const colBateria = garantirColunaEstruturaBateriaAgenda_();
    const sh = getAba(ABAS.AGENDA);
    const alvo = lerRegistros(ABAS.AGENDA).find(function (e) { return e.ID_Evento === dados.ID_Evento; });
    if (!alvo) return { ok: false, erro: 'Evento não encontrado.' };

    const temChaveBateria = Object.prototype.hasOwnProperty.call(dados || {}, 'Estrutura_Bateria');
    const estruturaBateria = temChaveBateria
      ? normalizarEstruturaBateria_(dados.Estrutura_Bateria)
      : normalizarEstruturaBateria_(alvo.Estrutura_Bateria || extrairEstruturaBateriaDeObs_(dados.Observacoes));

    sh.getRange(alvo._row, 2, 1, 11).setValues([[
      String(dados.Data),
      String(dados.Cidade),
      String(dados.Local),
      String(dados.Endereco || ''),
      String(dados.CEP || ''),
      String(dados.Horario_Show_Acustico || ''),
      String(dados.Horario_Show_Banda || ''),
      String(dados.Horario_Inicio_Evento || ''),
      parseNumeroBR_(dados.Cache_Total, 0),
      status,
      String(dados.Observacoes || '')
    ]]);
    sh.getRange(alvo._row, 14).setValue(participantes.join(','));
    sh.getRange(alvo._row, colBateria).setValue(estruturaBateria);

    if (usuario) logAcesso(usuario.CPF, 'ATUALIZAR_EVENTO_' + dados.ID_Evento + '_' + status);
    return { ok: true, status: status, estruturaBateria: estruturaBateria, mensagem: 'Evento atualizado (' + status + ') sem envio individual aos músicos.' };
  });
}

function deletarEvento(idEvento, usuario) {
  return comLock_(function () {
    const sh = getAba(ABAS.AGENDA);
    const alvo = lerRegistros(ABAS.AGENDA).find(function (e) { return e.ID_Evento === idEvento; });
    if (!alvo) return { ok: false, erro: 'Evento não encontrado.' };
    sh.deleteRow(alvo._row);
    if (usuario) logAcesso(usuario.CPF, 'DELETAR_EVENTO_' + idEvento);
    return { ok: true, mensagem: 'Evento excluído.' };
  });
}

/* ============================================================================
 * [BLOCO 06] EQUIPES, DESPESAS (ATÉ 3 CARROS) E ROTA DE REUNIÃO (14701-420)
 * ============================================================================ */

function listarEquipes(idEvento) {
  const registros = lerRegistros(ABAS.EQUIPES)
    .filter(function (r) { return r.ID_Evento === idEvento; })
    .map(function (r) {
      return {
        ID_Evento: r.ID_Evento,
        Equipe: String(r.Equipe),
        'Músico_ID': r['Músico_ID'],
        'Horário_Saída': formatarHora_(r['Horário_Saída']),
        'Horário_Montagem_Início': formatarHora_(r['Horário_Montagem_Início']),
        'Horário_Montagem_Fim': formatarHora_(r['Horário_Montagem_Fim'])
      };
    });
  return { ok: true, equipes: registros };
}

function salvarEquipe(idEvento, equipe, usuarios, horarios) {
  const numEquipe = String(equipe);
  if (['1', '2', '3'].indexOf(numEquipe) === -1) return { ok: false, erro: 'Equipe inválida.' };
  const lista = Array.isArray(usuarios) ? usuarios : [];
  if (numEquipe === '1' && lista.length === 0) {
    return { ok: false, erro: 'A Equipe 1 (Saída) é obrigatória e deve ter ao menos 1 integrante.' };
  }

  return comLock_(function () {
    const sh = getAba(ABAS.EQUIPES);
    const todos = lerRegistros(ABAS.EQUIPES);
    const conflitos = [];
    const mantidas = [];

    todos.forEach(function (r) {
      if (r.ID_Evento === idEvento && String(r.Equipe) !== numEquipe && lista.indexOf(r['Músico_ID']) !== -1) {
        conflitos.push(r['Músico_ID'] + ' (já na Equipe ' + r.Equipe + ')');
      }
      if (!(r.ID_Evento === idEvento && String(r.Equipe) === numEquipe)) {
        mantidas.push([
          r.ID_Evento,
          String(r.Equipe),
          r['Músico_ID'],
          formatarHora_(r['Horário_Saída']),
          formatarHora_(r['Horário_Montagem_Início']),
          formatarHora_(r['Horário_Montagem_Fim'])
        ]);
      }
    });
    if (conflitos.length > 0) return { ok: false, erro: 'Conflito de equipe: ' + conflitos.join(', ') };

    const h = horarios || {};
    lista.forEach(function (uid) {
      mantidas.push([idEvento, numEquipe, uid, String(h.saida || ''), String(h.montagemInicio || ''), String(h.montagemFim || '')]);
    });

    substituirLinhasAba_(sh, mantidas, 6);
    return { ok: true, mensagem: 'Equipe ' + numEquipe + ' salva com sucesso.' };
  });
}

function salvarTodasEquipes(idEvento, equipesPayload) {
  if (!idEvento) return { ok: false, erro: 'Selecione um evento.' };
  const ep = equipesPayload || {};
  const eq1 = (ep['1'] && ep['1'].usuarios) ? ep['1'].usuarios : [];
  if (eq1.length === 0) return { ok: false, erro: 'A Equipe 1 (Saída) é obrigatória e deve ter ao menos 1 integrante.' };

  const usados = {};
  for (let n = 1; n <= 3; n++) {
    const lista = (ep[String(n)] && ep[String(n)].usuarios) ? ep[String(n)].usuarios : [];
    for (let i = 0; i < lista.length; i++) {
      if (usados[lista[i]]) {
        return { ok: false, erro: 'Usuário duplicado entre Equipe ' + usados[lista[i]] + ' e Equipe ' + n + '.' };
      }
      usados[lista[i]] = n;
    }
  }

  return comLock_(function () {
    const sh = getAba(ABAS.EQUIPES);
    const mantidas = lerRegistros(ABAS.EQUIPES)
      .filter(function (r) { return r.ID_Evento !== idEvento; })
      .map(function (r) {
        return [
          r.ID_Evento,
          String(r.Equipe),
          r['Músico_ID'],
          formatarHora_(r['Horário_Saída']),
          formatarHora_(r['Horário_Montagem_Início']),
          formatarHora_(r['Horário_Montagem_Fim'])
        ];
      });

    ['1', '2', '3'].forEach(function (num) {
      const bloco = ep[num] || { usuarios: [], horarios: {} };
      const h = bloco.horarios || {};
      (bloco.usuarios || []).forEach(function (uid) {
        mantidas.push([idEvento, num, uid, String(h.saida || ''), String(h.montagemInicio || ''), String(h.montagemFim || '')]);
      });
    });

    substituirLinhasAba_(sh, mantidas, 6);
    return { ok: true, mensagem: 'Todas as equipes do evento foram salvas com sucesso.' };
  });
}

function resolverEnderecoViaCEP_(cepOuEndereco) {
  const digitos = String(cepOuEndereco || '').replace(/\D/g, '');
  if (digitos.length === 8) {
    try {
      const resp = UrlFetchApp.fetch('https://viacep.com.br/ws/' + digitos + '/json/', { muteHttpExceptions: true });
      if (resp.getResponseCode() === 200) {
        const json = JSON.parse(resp.getContentText());
        if (!json.erro) return [json.logradouro, json.bairro, json.localidade, json.uf, 'Brasil'].filter(Boolean).join(', ');
      }
    } catch (e) {}
  }
  return String(cepOuEndereco || '').trim();
}

function decodificarPolyline_(encoded) {
  const pontos = [];
  let index = 0, lat = 0, lng = 0;
  while (index < encoded.length) {
    let b, shift = 0, result = 0;
    do {
      b = encoded.charCodeAt(index++) - 63;
      result |= (b & 0x1f) << shift;
      shift += 5;
    } while (b >= 0x20);
    lat += ((result & 1) ? ~(result >> 1) : (result >> 1));

    shift = 0; result = 0;
    do {
      b = encoded.charCodeAt(index++) - 63;
      result |= (b & 0x1f) << shift;
      shift += 5;
    } while (b >= 0x20);
    lng += ((result & 1) ? ~(result >> 1) : (result >> 1));

    pontos.push([lat / 1e5, lng / 1e5]);
  }
  return pontos;
}

function distanciaMetros_(lat1, lon1, lat2, lon2) {
  const R = 6371000;
  const dLat = (lat2 - lat1) * Math.PI / 180;
  const dLon = (lon2 - lon1) * Math.PI / 180;
  const a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) *
    Math.sin(dLon / 2) * Math.sin(dLon / 2);
  return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

function consultarPedagiosAutomatico_(origemEnd, destinoEnd, dirNormal, distanciaKmIda, cfg) {
  const valorMedioPraca = parseNumeroBR_(cfg.VALOR_MEDIO_PRACA_PEDAGIO, 11.80);
  const tarifaKmFallback = Math.max(parseNumeroBR_(cfg.TARIFA_PEDAGIO_KM, 0.14), 0.12);

  let temPedagio = false;
  const route = (dirNormal && dirNormal.routes && dirNormal.routes.length > 0) ? dirNormal.routes[0] : null;

  if (route) {
    const warnings = (route.warnings || []).join(' ').toLowerCase();
    if (/ped[áa]gio|toll/.test(warnings)) temPedagio = true;

    if (!temPedagio) {
      try {
        const dirSem = Maps.newDirectionFinder()
          .setOrigin(origemEnd)
          .setDestination(destinoEnd)
          .setMode(Maps.DirectionFinder.Mode.DRIVING)
          .setAvoid(Maps.DirectionFinder.Avoid.TOLLS)
          .getDirections();
        if (dirSem && dirSem.routes && dirSem.routes.length > 0) {
          const legNormal = route.legs[0];
          const legSem = dirSem.routes[0].legs[0];
          const diffDist = Math.abs(legNormal.distance.value - legSem.distance.value);
          const diffTempo = Math.abs(legNormal.duration.value - legSem.duration.value);
          if (diffDist > 800 || diffTempo > 90 || route.summary !== dirSem.routes[0].summary) {
            temPedagio = true;
          }
        }
      } catch (e) {}
    }
  }

  if (!temPedagio) {
    return { temPedagio: false, pracasIda: 0, valorIdaVolta: 0, detalhe: 'Sem pedágio na rota' };
  }

  let pracasIda = 0;
  if (route && route.overview_polyline && route.overview_polyline.points) {
    try {
      const pontos = decodificarPolyline_(route.overview_polyline.points);
      let minLat = 90, maxLat = -90, minLng = 180, maxLng = -180;
      pontos.forEach(function (p) {
        if (p[0] < minLat) minLat = p[0];
        if (p[0] > maxLat) maxLat = p[0];
        if (p[1] < minLng) minLng = p[1];
        if (p[1] > maxLng) maxLng = p[1];
      });

      if ((maxLat - minLat) <= 5 && (maxLng - minLng) <= 5) {
        const bbox = (minLat - 0.02) + ',' + (minLng - 0.02) + ',' + (maxLat + 0.02) + ',' + (maxLng + 0.02);
        const query = '[out:json][timeout:8];node["barrier"="toll_booth"](' + bbox + ');out;';
        const resp = UrlFetchApp.fetch('https://overpass-api.de/api/interpreter', {
          method: 'post',
          payload: { data: query },
          muteHttpExceptions: true
        });

        if (resp.getResponseCode() === 200) {
          const elementos = (JSON.parse(resp.getContentText()).elements || []);
          const amostra = [];
          const passo = Math.max(1, Math.floor(pontos.length / 80));
          for (let i = 0; i < pontos.length; i += passo) amostra.push(pontos[i]);

          const pracasEncontradas = [];
          elementos.forEach(function (el) {
            const pertoDaRota = amostra.some(function (pt) {
              return distanciaMetros_(el.lat, el.lon, pt[0], pt[1]) <= 220;
            });
            if (pertoDaRota) {
              const jaContada = pracasEncontradas.some(function (pr) {
                return distanciaMetros_(el.lat, el.lon, pr.lat, pr.lon) <= 700;
              });
              if (!jaContada) pracasEncontradas.push({ lat: el.lat, lon: el.lon });
            }
          });
          pracasIda = pracasEncontradas.length;
        }
      }
    } catch (e) {}
  }

  if (pracasIda > 0) {
    const val = Number((pracasIda * 2 * valorMedioPraca).toFixed(2));
    return {
      temPedagio: true,
      pracasIda: pracasIda,
      valorIdaVolta: val,
      detalhe: pracasIda + ' praça(s)/trecho via OSM (R$ ' + valorMedioPraca.toFixed(2) + '/praça)'
    };
  }

  const valFallback = Number((distanciaKmIda * 2 * tarifaKmFallback).toFixed(2));
  return {
    temPedagio: true,
    pracasIda: 0,
    valorIdaVolta: valFallback,
    detalhe: 'Pedágio detectado (estimativa R$ ' + tarifaKmFallback.toFixed(2) + '/km)'
  };
}

function calcularDespesasMultiCarros_(payload, salvarNaPlanilha) {
  const p = payload || {};
  const idEvento = String(p.idEvento || '').trim();
  const destinoCEP = String(p.destinoCEP || '').trim();

  if (!destinoCEP) return { ok: false, erro: 'Informe o CEP ou endereço de destino.' };
  if (salvarNaPlanilha && !idEvento) return { ok: false, erro: 'Selecione um evento para salvar.' };

  let veiculos = Array.isArray(p.veiculos) ? p.veiculos : [];
  if (veiculos.length === 0) {
    veiculos = [{
      numero: 1,
      nome: 'Carro 1',
      origemCEP: p.origemCEP,
      precoCombustivel: p.precoCombustivel,
      consumoKmL: p.consumoKmL,
      pedagioManual: p.pedagioManual
    }];
  }

  const carro1 = veiculos.find(function (v) { return Number(v.numero) === 1; }) || veiculos[0];
  if (!carro1 || !String(carro1.origemCEP || '').trim()) {
    return { ok: false, erro: 'Preencha o CEP ou endereço de origem do Carro 1 (obrigatório).' };
  }

  const cfg = lerConfig();
  const destinoEnd = resolverEnderecoViaCEP_(destinoCEP);
  const cacheRotasExec = {};

  let totalGasolina = 0;
  let totalPedagio = 0;
  const detalhesCarros = [];
  const linhasObs = [];

  veiculos.slice(0, 3).forEach(function (v, idx) {
    const num = Number(v.numero || (idx + 1));
    const nomeCarro = String(v.nome || ('Carro ' + num)).trim();
    const origemBruta = String(v.origemCEP || carro1.origemCEP || '').trim();
    const precoLitro = parseNumeroBR_(v.precoCombustivel, parseNumeroBR_(cfg.PRECO_GASOLINA, 6.10));
    const consumo = Math.max(1, parseNumeroBR_(v.consumoKmL, parseNumeroBR_(cfg.CONSUMO_KM_L, 9.5)));

    const chaveRota = origemBruta.toLowerCase() + '||' + destinoCEP.toLowerCase();
    let dadosRota = cacheRotasExec[chaveRota];

    if (!dadosRota) {
      const origemEnd = resolverEnderecoViaCEP_(origemBruta);
      let distanciaKmIda = 0;
      let dirNormal = null;
      let fonte = 'Google Maps';

      try {
        dirNormal = Maps.newDirectionFinder()
          .setOrigin(origemEnd)
          .setDestination(destinoEnd)
          .setMode(Maps.DirectionFinder.Mode.DRIVING)
          .getDirections();
        if (dirNormal && dirNormal.routes && dirNormal.routes.length > 0 && dirNormal.routes[0].legs && dirNormal.routes[0].legs.length > 0) {
          distanciaKmIda = dirNormal.routes[0].legs[0].distance.value / 1000;
        }
      } catch (e) {}

      if (!distanciaKmIda || distanciaKmIda <= 0) {
        const n1 = parseInt(origemBruta.replace(/\D/g, '').substring(0, 5) || '14700', 10);
        const n2 = parseInt(destinoCEP.replace(/\D/g, '').substring(0, 5) || '14750', 10);
        distanciaKmIda = Math.max(20, Math.min(900, Math.round(Math.abs(n1 - n2) * 0.08) || 50));
        fonte = 'Estimativa por CEP';
      }

      const infoPedagio = consultarPedagiosAutomatico_(origemEnd, destinoEnd, dirNormal, distanciaKmIda, cfg);
      dadosRota = {
        origemEnd: origemEnd,
        distanciaIdaVolta: Number((distanciaKmIda * 2).toFixed(1)),
        fonte: fonte,
        infoPedagio: infoPedagio
      };
      cacheRotasExec[chaveRota] = dadosRota;
    }

    const litros = Number((dadosRota.distanciaIdaVolta / consumo).toFixed(2));
    const gasolinaCarro = Number((litros * precoLitro).toFixed(2));
    const temPedagioManual = v.pedagioManual !== undefined && v.pedagioManual !== null && String(v.pedagioManual).trim() !== '';
    const pedagioCarro = temPedagioManual
      ? Number(parseNumeroBR_(v.pedagioManual, 0).toFixed(2))
      : dadosRota.infoPedagio.valorIdaVolta;

    totalGasolina += gasolinaCarro;
    totalPedagio += pedagioCarro;

    detalhesCarros.push({
      numero: num,
      nome: nomeCarro,
      origemEnd: dadosRota.origemEnd,
      distanciaIdaVolta: dadosRota.distanciaIdaVolta,
      litros: litros,
      precoCombustivel: precoLitro,
      consumoKmL: consumo,
      gasolina: gasolinaCarro,
      pedagio: pedagioCarro,
      detalhePedagio: temPedagioManual ? 'Valor ajustado manualmente' : dadosRota.infoPedagio.detalhe,
      subtotal: Number((gasolinaCarro + pedagioCarro).toFixed(2))
    });

    linhasObs.push(
      nomeCarro + ': ' + dadosRota.origemEnd + ' -> ' + destinoEnd +
      ' (' + dadosRota.distanciaIdaVolta + ' km | ' + litros + ' L x R$ ' + precoLitro.toFixed(2) +
      ' = R$ ' + gasolinaCarro.toFixed(2) + ' | Pedágio: R$ ' + pedagioCarro.toFixed(2) + ')'
    );
  });

  totalGasolina = Number(totalGasolina.toFixed(2));
  totalPedagio = Number(totalPedagio.toFixed(2));
  const valorHotel = Number(parseNumeroBR_(p.hotel, 0).toFixed(2));
  const totalGeral = Number((totalGasolina + totalPedagio + valorHotel).toFixed(2));

  const obsFinal = (p.observacoes ? String(p.observacoes).trim() + ' | ' : '') +
    detalhesCarros.length + ' carro(s) | ' + linhasObs.join(' || ');

  if (salvarNaPlanilha) {
    comLock_(function () {
      const sh = getAba(ABAS.DESPESAS);
      const alvo = lerRegistros(ABAS.DESPESAS).find(function (d) { return d.ID_Evento === idEvento; });
      if (alvo) sh.getRange(alvo._row, 2, 1, 5).setValues([[totalGasolina, totalPedagio, valorHotel, totalGeral, obsFinal]]);
      else sh.appendRow([idEvento, totalGasolina, totalPedagio, valorHotel, totalGeral, obsFinal]);
    });
  }

  return {
    ok: true,
    despesa: {
      ID_Evento: idEvento,
      Quantidade_Carros: detalhesCarros.length,
      Gasolina: totalGasolina,
      Pedagio: totalPedagio,
      Hotel: valorHotel,
      Total: totalGeral,
      Observacoes: obsFinal,
      Carros: detalhesCarros
    }
  };
}

function calcularDespesas(origemCEP, destinoCEP, idEvento, hotel, observacoes, precoCombustivel, consumoKmL, pedagioManual, salvarNaPlanilha) {
  return calcularDespesasMultiCarros_({
    origemCEP: origemCEP,
    destinoCEP: destinoCEP,
    idEvento: idEvento,
    hotel: hotel,
    observacoes: observacoes,
    precoCombustivel: precoCombustivel,
    consumoKmL: consumoKmL,
    pedagioManual: pedagioManual
  }, salvarNaPlanilha !== false);
}

function listarDespesas(idEvento) {
  let lista = lerRegistros(ABAS.DESPESAS);
  if (idEvento) lista = lista.filter(function (d) { return d.ID_Evento === idEvento; });
  return { ok: true, despesas: lista };
}

function formatarDuracaoSegundos_(segundos) {
  const totalMin = Math.max(1, Math.round(Number(segundos || 0) / 60));
  const horas = Math.floor(totalMin / 60);
  const mins = totalMin % 60;
  if (horas > 0 && mins > 0) return horas + 'h ' + mins + 'min';
  if (horas > 0) return horas + 'h';
  return mins + 'min';
}

function consultarRotaReuniao_(payload) {
  const p = payload || {};
  const ORIGEM_FIXA_CEP = '14701-420';

  const rua = String(p.rua || '').trim();
  const numero = String(p.numero || '').trim();
  const bairro = String(p.bairro || '').trim();
  const cidade = String(p.cidade || '').trim();
  const estado = String(p.estado || '').trim();
  const pais = String(p.pais || 'Brasil').trim();
  const cep = String(p.cep || '').trim();

  const partesCompleto = [rua, numero, bairro, cidade, estado, pais].filter(Boolean);
  const partesCidade = [cidade, estado, pais].filter(Boolean);

  let destinoEnd = partesCompleto.length > 0
    ? partesCompleto.join(', ')
    : resolverEnderecoViaCEP_(cep);
  const destinoFallback = partesCidade.length > 0
    ? partesCidade.join(', ')
    : (cep ? cep + ', Brasil' : '');

  if (!destinoEnd) {
    return { ok: false, erro: 'Informe o CEP ou a cidade de destino para calcular a rota.' };
  }

  const cfg = lerConfig();
  let origemEnd = resolverEnderecoViaCEP_(ORIGEM_FIXA_CEP);
  if (!origemEnd || origemEnd === ORIGEM_FIXA_CEP) {
    origemEnd = ORIGEM_FIXA_CEP + ', Brasil';
  }

  let distanciaKmIda = 0;
  let duracaoSegIda = 0;
  let duracaoTextoIda = '';
  let dirNormal = null;

  const tentativas = [destinoEnd];
  if (destinoFallback && destinoFallback !== destinoEnd) {
    tentativas.push(destinoFallback);
  }

  for (let i = 0; i < tentativas.length; i++) {
    try {
      const resp = Maps.newDirectionFinder()
        .setOrigin(origemEnd)
        .setDestination(tentativas[i])
        .setMode(Maps.DirectionFinder.Mode.DRIVING)
        .getDirections();

      if (resp && resp.routes && resp.routes.length > 0 && resp.routes[0].legs && resp.routes[0].legs.length > 0) {
        const leg = resp.routes[0].legs[0];
        dirNormal = resp;
        destinoEnd = leg.end_address || tentativas[i];
        distanciaKmIda = leg.distance.value / 1000;
        duracaoSegIda = leg.duration.value || 0;
        duracaoTextoIda = formatarDuracaoSegundos_(duracaoSegIda);
        break;
      }
    } catch (e) {}
  }

  if (!distanciaKmIda || distanciaKmIda <= 0) {
    return { ok: false, erro: 'Não foi possível calcular a rota no Google Maps para o destino informado.' };
  }

  const infoPedagio = consultarPedagiosAutomatico_(origemEnd, destinoEnd, dirNormal, distanciaKmIda, cfg);
  const pracasIda = Number(infoPedagio.pracasIda || 0);
  const valorPedagioIdaVolta = Number(infoPedagio.valorIdaVolta || 0);

  return {
    ok: true,
    rota: {
      origemCEP: ORIGEM_FIXA_CEP,
      origemEndereco: origemEnd,
      destinoEndereco: destinoEnd,
      distanciaKmIda: Number(distanciaKmIda.toFixed(1)),
      distanciaKmIdaVolta: Number((distanciaKmIda * 2).toFixed(1)),
      tempoViagemIda: duracaoTextoIda,
      tempoViagemIdaVolta: formatarDuracaoSegundos_(duracaoSegIda * 2),
      temPedagio: Boolean(infoPedagio.temPedagio),
      qtdPedagiosIda: pracasIda,
      qtdPedagiosIdaVolta: pracasIda * 2,
      valorPedagioIda: Number((valorPedagioIdaVolta / 2).toFixed(2)),
      valorPedagioIdaVolta: valorPedagioIdaVolta,
      detalhePedagio: infoPedagio.detalhe || ''
    }
  };
}

/* ============================================================================
 * [BLOCO 07] REUNIÕES, CONTATOS, SUBS, CACHÊS, DRIVE E COMUNICADOS EM TEXTO
 * ============================================================================ */

function salvarReuniao(idEvento, html, titulo, autor) {
  if (!html) return { ok: false, erro: 'O conteúdo do documento não pode estar vazio.' };
  return comLock_(function () {
    const hoje = Utilities.formatDate(new Date(), TIMEZONE_PADRAO, 'yyyy-MM-dd');
    getAba(ABAS.REUNIOES).appendRow([
      idEvento || 'GERAL', hoje, titulo || ('Documento ' + hoje), sanitizarHtml(html), autor || 'Produtor', new Date()
    ]);
    return { ok: true, mensagem: 'Documento salvo com sucesso.' };
  });
}

function listarReunioes(idEvento) {
  let lista = lerRegistros(ABAS.REUNIOES).map(function (r) {
    return {
      ID_Evento: r.ID_Evento,
      Data: formatarDataISO_(r.Data),
      Titulo: r['Título'] || 'Sem título',
      Conteudo_HTML: r['Conteúdo_HTML'] || '',
      Autor: r.Autor || ''
    };
  });
  if (idEvento) lista = lista.filter(function (r) { return r.ID_Evento === idEvento || r.ID_Evento === 'GERAL'; });
  return { ok: true, reunioes: lista.reverse() };
}

function listarContatos(perfil) {
  return {
    ok: true,
    contatos: lerRegistros(ABAS.CONTATOS),
    subs: perfil === 'master' ? lerRegistros(ABAS.SUBS) : []
  };
}

function listarSubs() {
  return { ok: true, subs: lerRegistros(ABAS.SUBS) };
}

function salvarSub(dados) {
  if (!dados.Nome || !dados.Instrumento) return { ok: false, erro: 'Informe Nome e Instrumento.' };
  return comLock_(function () {
    getAba(ABAS.SUBS).appendRow([
      String(dados.Nome), String(dados.Instrumento), String(dados.Telefone || ''), String(dados.Email || ''), parseNumeroBR_(dados.Valor_Sugerido, 0)
    ]);
    return { ok: true, mensagem: 'Substituto cadastrado.' };
  });
}

function salvarCache(idEvento, musicoID, valor, adicional) {
  const v = parseNumeroBR_(valor, 0);
  return comLock_(function () {
    if (adicional && adicional.instrumento) {
      if (!idEvento) return { ok: false, erro: 'Selecione um evento para o cachê adicional.' };
      getAba(ABAS.CACHE_ADICIONAIS).appendRow([
        idEvento, musicoID || gerarId('ADD'), String(adicional.nomeAdicional || adicional.instrumento), String(adicional.instrumento), v
      ]);
      return { ok: true, mensagem: 'Cachê adicional lançado.' };
    }
    const shUsers = getAba(ABAS.USUARIOS);
    const alvo = lerRegistros(ABAS.USUARIOS).find(function (u) { return u.ID === musicoID; });
    if (!alvo) return { ok: false, erro: 'Integrante não encontrado.' };
    shUsers.getRange(alvo._row, 9).setValue(v);
    return { ok: true, mensagem: 'Cachê base de ' + alvo.Nome + ' atualizado para R$ ' + v.toFixed(2) };
  });
}

function calcularGanhos(idEvento) {
  aquecerCacheAbas_([ABAS.USUARIOS, ABAS.AGENDA, ABAS.EQUIPES, ABAS.CACHE_ADICIONAIS, ABAS.DESPESAS]);

  const usuarios = lerRegistros(ABAS.USUARIOS);
  const eventos = lerRegistros(ABAS.AGENDA);
  const equipes = lerRegistros(ABAS.EQUIPES);
  const adicionais = lerRegistros(ABAS.CACHE_ADICIONAIS);
  const despesas = lerRegistros(ABAS.DESPESAS);

  const mapaUsers = {};
  usuarios.forEach(function (u) { mapaUsers[u.ID] = u; });

  const equipesPorEv = {};
  equipes.forEach(function (eq) {
    if (!equipesPorEv[eq.ID_Evento]) equipesPorEv[eq.ID_Evento] = [];
    equipesPorEv[eq.ID_Evento].push(eq);
  });

  const addsPorEv = {};
  adicionais.forEach(function (a) {
    if (!addsPorEv[a.ID_Evento]) addsPorEv[a.ID_Evento] = [];
    addsPorEv[a.ID_Evento].push(a);
  });

  const despPorEv = {};
  despesas.forEach(function (d) { despPorEv[d.ID_Evento] = d; });

  const alvoEventos = idEvento
    ? eventos.filter(function (e) { return e.ID_Evento === idEvento; })
    : eventos.filter(function (e) { return String(e.Status || '').toLowerCase() !== 'cancelado'; });

  const ganhosPorMusico = {};
  const resumoEventos = [];

  alvoEventos.forEach(function (ev) {
    const membros = equipesPorEv[ev.ID_Evento] || [];
    const vistos = {};
    let totalFixos = 0;

    membros.forEach(function (m) {
      const uid = m['Músico_ID'];
      if (vistos[uid] || !mapaUsers[uid]) return;
      vistos[uid] = true;
      const u = mapaUsers[uid];
      const val = parseNumeroBR_(u['Cachê'], 0);
      totalFixos += val;
      if (!ganhosPorMusico[uid]) {
        ganhosPorMusico[uid] = { ID: uid, Nome: u.Nome, Perfil: u.Perfil, Shows: 0, CacheBase: val, Total: 0 };
      }
      ganhosPorMusico[uid].Shows += 1;
      ganhosPorMusico[uid].Total += val;
    });

    const addsEv = addsPorEv[ev.ID_Evento] || [];
    const totalAdds = addsEv.reduce(function (s, a) { return s + parseNumeroBR_(a.Valor, 0); }, 0);
    const despEv = despPorEv[ev.ID_Evento];
    const totalDesp = despEv ? parseNumeroBR_(despEv.Total, 0) : 0;
    const bruto = parseNumeroBR_(ev['Cachê_Total'], 0);

    resumoEventos.push({
      ID_Evento: ev.ID_Evento,
      Data: formatarDataISO_(ev.Data),
      Local: ev.Local + ' (' + ev.Cidade + ')',
      Cache_Bruto: bruto,
      Total_Fixos: totalFixos,
      Total_Adicionais: totalAdds,
      Total_Despesas: totalDesp,
      Saldo_Liquido: Number((bruto - totalFixos - totalAdds - totalDesp).toFixed(2)),
      Adicionais: addsEv
    });
  });

  return {
    ok: true,
    porMusico: Object.keys(ganhosPorMusico).map(function (k) { return ganhosPorMusico[k]; }),
    porEvento: resumoEventos
  };
}

function obterPastaBanda_() {
  const pastas = DriveApp.getFoldersByName(PASTA_DRIVE_NOME);
  return pastas.hasNext() ? pastas.next() : DriveApp.createFolder(PASTA_DRIVE_NOME);
}

function uploadArquivo(base64, nome, idEvento, mimeType, autor) {
  if (!base64 || !nome) return { ok: false, erro: 'Selecione um arquivo válido.' };
  const limpo = base64.indexOf(',') !== -1 ? base64.split(',')[1] : base64;
  const blob = Utilities.newBlob(Utilities.base64Decode(limpo), mimeType || 'application/octet-stream', nome);
  const arquivo = obterPastaBanda_().createFile(blob);

  const emails = lerRegistros(ABAS.USUARIOS)
    .filter(function (u) { return u.Ativo !== false && u.Email && String(u.Email).indexOf('@') !== -1; })
    .map(function (u) { return String(u.Email).trim(); });

  if (emails.length) {
    try {
      arquivo.addViewers(emails);
    } catch (e) {
      emails.forEach(function (em) { try { arquivo.addViewer(em); } catch (err) {} });
    }
  }

  comLock_(function () {
    getAba(ABAS.ARQUIVOS).appendRow([
      idEvento || 'GERAL', nome, arquivo.getUrl(), arquivo.getId(), autor || 'Usuário', new Date(), 'Leitura (Toda a Banda)'
    ]);
  });

  notificarUsuariosPush_(
    'Novo arquivo na banda',
    String(nome) + ' enviado por ' + String(autor || 'Usuário') + '.',
    null,
    arquivo.getUrl(),
    true
  );

  return {
    ok: true,
    arquivo: { Nome_Arquivo: nome, URL_Drive: arquivo.getUrl(), ID_Drive: arquivo.getId() },
    mensagem: 'Arquivo enviado ao Drive e compartilhado com a banda.'
  };
}

function listarArquivos(idEvento) {
  let lista = lerRegistros(ABAS.ARQUIVOS).map(function (a) {
    return {
      ID_Evento: a.ID_Evento,
      Nome_Arquivo: a.Nome_Arquivo,
      URL_Drive: a.URL_Drive,
      ID_Drive: a.ID_Drive,
      Autor: a.Autor,
      Data_Upload: formatarDataISO_(a.Data_Upload),
      Permissao: a['Permissão']
    };
  });
  if (idEvento) lista = lista.filter(function (a) { return a.ID_Evento === idEvento || a.ID_Evento === 'GERAL'; });
  return { ok: true, arquivos: lista.reverse() };
}

function garantirAbaComunicados_() {
  const ss = getSS();
  let sh = ss.getSheetByName(ABAS.COMUNICADOS);
  if (!sh) {
    sh = ss.insertSheet(ABAS.COMUNICADOS);
    sh.getRange(1, 1, 1, 6)
      .setValues([['ID_Comunicado', 'ID_Evento', 'Título', 'Mensagem', 'Autor', 'Data_Envio']])
      .setBackground(COR_CABECALHO)
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sh.setRowHeight(1, 30);
    sh.setFrozenRows(1);
  }
  return sh;
}

function enviarComunicado(idEvento, titulo, mensagem, autor) {
  const tit = String(titulo || '').trim();
  const msg = String(mensagem || '').trim();
  if (!tit || !msg) return { ok: false, erro: 'Preencha o título e a mensagem do comunicado.' };

  const id = gerarId('COM');
  comLock_(function () {
    const sh = garantirAbaComunicados_();
    sh.appendRow([id, idEvento || 'GERAL', tit, msg, autor || 'Produção', new Date()]);
  });

  notificarUsuariosPush_(
    tit,
    msg + (autor ? ' — ' + autor : ''),
    null,
    null,
    true
  );

  return { ok: true, idComunicado: id, mensagem: 'Comunicado publicado na página para toda a banda!' };
}

function listarComunicados(idEvento) {
  let brutos = lerRegistros(ABAS.COMUNICADOS, true);
  if (brutos === null) {
    garantirAbaComunicados_();
    brutos = [];
    _MEM_CACHE[ABAS.COMUNICADOS] = [];
    try { CacheService.getScriptCache().put('ABA_' + ABAS.COMUNICADOS, '[]', 300); } catch (e) {}
  }

  let lista = brutos.map(function (c) {
    return {
      ID_Comunicado: String(c.ID_Comunicado || ''),
      ID_Evento: String(c.ID_Evento || 'GERAL'),
      Titulo: String(c['Título'] !== undefined ? c['Título'] : (c.Titulo || '')),
      Mensagem: String(c.Mensagem !== undefined ? c.Mensagem : (c.Texto || '')),
      Autor: String(c.Autor || 'Produção'),
      Data_Envio: formatarDataHoraBR_(c.Data_Envio)
    };
  });
  if (idEvento) lista = lista.filter(function (c) { return c.ID_Evento === idEvento || c.ID_Evento === 'GERAL'; });
  return { ok: true, comunicados: lista.reverse() };
}

function deletarComunicado(idComunicado) {
  return comLock_(function () {
    const sh = garantirAbaComunicados_();
    const alvo = lerRegistros(ABAS.COMUNICADOS).find(function (c) { return String(c.ID_Comunicado) === String(idComunicado); });
    if (!alvo) return { ok: false, erro: 'Comunicado não encontrado.' };
    sh.deleteRow(alvo._row);
    return { ok: true, mensagem: 'Comunicado excluído.' };
  });
}

/* ============================================================================
 * [BLOCO 08] MAPA DE SOM + CENAS, MAPA DE LUZ + CENAS E CONFIGURAÇÕES
 * ============================================================================ */

function obterPastaCenasSom_() {
  const pai = obterPastaBanda_();
  const sub = pai.getFoldersByName(PASTA_CENAS_SOM_NOME);
  return sub.hasNext() ? sub.next() : pai.createFolder(PASTA_CENAS_SOM_NOME);
}

function obterPastaCenasLuz_() {
  const pai = obterPastaBanda_();
  const sub = pai.getFoldersByName(PASTA_CENAS_LUZ_NOME);
  return sub.hasNext() ? sub.next() : pai.createFolder(PASTA_CENAS_LUZ_NOME);
}

function uploadCenaDrive_(pasta, base64, nomeArquivo, mimeType, perfisAcesso) {
  const strBase64 = String(base64 || '');
  const limpo = strBase64.indexOf(',') !== -1 ? strBase64.split(',')[1] : strBase64;
  const nomeLimpo = String(nomeArquivo || '').trim();
  const blob = Utilities.newBlob(
    Utilities.base64Decode(limpo),
    mimeType || 'application/octet-stream',
    nomeLimpo
  );
  const arquivo = pasta.createFile(blob);

  const vistos = {};
  const emails = [];
  (lerRegistros(ABAS.USUARIOS) || []).forEach(function (u) {
    const ativo = u.Ativo !== false && String(u.Ativo).toUpperCase() !== 'FALSE';
    const perfil = String(u.Perfil || '').trim();
    const email = String(u.Email || '').trim();
    if (ativo && email && email.indexOf('@') !== -1 && perfisAcesso.indexOf(perfil) !== -1 && !vistos[email.toLowerCase()]) {
      vistos[email.toLowerCase()] = true;
      emails.push(email);
    }
  });

  if (emails.length) {
    try {
      arquivo.addViewers(emails);
    } catch (e) {
      emails.forEach(function (em) { try { arquivo.addViewer(em); } catch (err) {} });
    }
  }

  return {
    nome: nomeLimpo,
    url: arquivo.getUrl(),
    id: arquivo.getId(),
    data: new Date()
  };
}

function garantirColunasCenaMesasSom_() {
  const sh = getAba(ABAS.MESAS_SOM);
  const ultimaCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, ultimaCol).getValues()[0].map(function (h) {
    return String(h).trim();
  });
  const necessarias = ['Cena_Nome', 'Cena_URL', 'Cena_ID_Drive', 'Cena_Data'];
  let proximaCol = Math.max(ultimaCol + 1, 5);
  let alterou = false;

  necessarias.forEach(function (colNome) {
    if (headers.indexOf(colNome) === -1) {
      sh.getRange(1, proximaCol)
        .setValue(colNome)
        .setBackground(COR_CABECALHO)
        .setFontColor('#FFFFFF')
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');
      proximaCol += 1;
      alterou = true;
    }
  });

  if (alterou) invalidarCacheAbas_([ABAS.MESAS_SOM]);
  return sh;
}

function garantirAbaMesasSom_() {
  const ss = getSS();
  let sh = ss.getSheetByName(ABAS.MESAS_SOM);
  if (!sh) {
    sh = ss.insertSheet(ABAS.MESAS_SOM);
    sh.getRange(1, 1, 1, 8)
      .setValues([['Nome_Mesa', 'Canais_JSON', 'Retornos_JSON', 'Atualizado_Em', 'Cena_Nome', 'Cena_URL', 'Cena_ID_Drive', 'Cena_Data']])
      .setBackground(COR_CABECALHO).setFontColor('#FFFFFF').setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.setRowHeight(1, 30);
    sh.setFrozenRows(1);
  } else {
    garantirColunasCenaMesasSom_();
  }

  if (sh.getLastRow() <= 1) {
    const canaisPadrao = lerRegistros(ABAS.MESA_SOM_CANAL).map(function (c) {
      return { 'Canal#': c['Canal#'], Instrumento: c.Instrumento || '', Tipo_Cabo: c.Tipo_Cabo || 'XLR', 'Observação': c['Observação'] || '' };
    });
    const retornosPadrao = lerRegistros(ABAS.MESA_SOM_RETORNO).map(function (r) {
      return { 'Saída#': r['Saída#'], 'Destinatário': r['Destinatário'] || '', Instrumento: r.Instrumento || '', Cabo: r.Cabo || 'XLR' };
    });
    sh.appendRow(['PreSonus StudioLive 32R', JSON.stringify(canaisPadrao), JSON.stringify(retornosPadrao), new Date(), '', '', '', '']);
    invalidarCacheAbas_([ABAS.MESAS_SOM]);
  }
  return sh;
}

function formatarInfoMesaSom_(r) {
  return {
    Nome_Mesa: String(r.Nome_Mesa || ''),
    Atualizado_Em: formatarDataHoraBR_(r.Atualizado_Em),
    Cena_Nome: String(r.Cena_Nome || ''),
    Cena_URL: String(r.Cena_URL || ''),
    Cena_ID_Drive: String(r.Cena_ID_Drive || ''),
    Cena_Data: formatarDataHoraBR_(r.Cena_Data)
  };
}

function listarMesasSom(nomeMesa) {
  let registros = lerRegistros(ABAS.MESAS_SOM, true);
  if (registros === null || registros.length === 0) {
    garantirAbaMesasSom_();
    registros = lerRegistros(ABAS.MESAS_SOM) || [];
  } else {
    garantirColunasCenaMesasSom_();
  }

  const mesasInfo = registros.map(formatarInfoMesaSom_);
  const nomes = mesasInfo.map(function (m) { return m.Nome_Mesa; });
  const alvo = nomeMesa
    ? registros.find(function (r) { return String(r.Nome_Mesa) === String(nomeMesa); })
    : registros[0];

  if (!alvo) {
    aquecerCacheAbas_([ABAS.MESA_SOM_CANAL, ABAS.MESA_SOM_RETORNO]);
    return {
      ok: true,
      mesas: nomes,
      mesasInfo: mesasInfo,
      mesaAtual: 'PreSonus StudioLive 32R',
      cenaAtual: { Nome_Mesa: 'PreSonus StudioLive 32R', Atualizado_Em: '', Cena_Nome: '', Cena_URL: '', Cena_ID_Drive: '', Cena_Data: '' },
      canais: lerRegistros(ABAS.MESA_SOM_CANAL),
      retornos: lerRegistros(ABAS.MESA_SOM_RETORNO)
    };
  }

  return {
    ok: true,
    mesas: nomes,
    mesasInfo: mesasInfo,
    mesaAtual: String(alvo.Nome_Mesa),
    cenaAtual: formatarInfoMesaSom_(alvo),
    canais: JSON.parse(alvo.Canais_JSON || '[]'),
    retornos: JSON.parse(alvo.Retornos_JSON || '[]')
  };
}

function salvarMesaSomCompleta(nomeMesa, canais, retornos, payload) {
  const nome = String(nomeMesa || '').trim();
  if (!nome) return { ok: false, erro: 'Informe o nome da mesa de som.' };

  const p = payload || {};
  let cenaInfo = null;
  if (p.cenaBase64 && p.cenaNome) {
    try {
      cenaInfo = uploadCenaDrive_(
        obterPastaCenasSom_(),
        p.cenaBase64,
        p.cenaNome,
        p.cenaMimeType,
        ['master', 'tecnico_som', 'roadie']
      );
    } catch (err) {
      return { ok: false, erro: 'Falha ao enviar o arquivo da cena de som para o Drive: ' + err.message };
    }
  }

  return comLock_(function () {
    const sh = garantirAbaMesasSom_();
    const registros = lerRegistros(ABAS.MESAS_SOM) || [];
    const alvo = registros.find(function (r) { return String(r.Nome_Mesa).toLowerCase() === nome.toLowerCase(); });

    const canaisLimpos = (canais || []).map(function (c, idx) {
      return {
        'Canal#': c['Canal#'] || ('Canal #' + (idx + 1)),
        Instrumento: String(c.Instrumento || ''),
        Tipo_Cabo: String(c.Tipo_Cabo || 'XLR'),
        'Observação': String(c['Observação'] || '')
      };
    });
    const retornosLimpos = (retornos || []).map(function (r, idx) {
      return {
        'Saída#': r['Saída#'] || ('Saída #' + (idx + 1)),
        'Destinatário': String(r['Destinatário'] || ''),
        Instrumento: String(r.Instrumento || ''),
        Cabo: String(r.Cabo || 'XLR')
      };
    });

    if (alvo) {
      sh.getRange(alvo._row, 1, 1, 4).setValues([[nome, JSON.stringify(canaisLimpos), JSON.stringify(retornosLimpos), new Date()]]);
      if (cenaInfo) {
        sh.getRange(alvo._row, 5, 1, 4).setValues([[cenaInfo.nome, cenaInfo.url, cenaInfo.id, cenaInfo.data]]);
      }
    } else {
      sh.appendRow([
        nome,
        JSON.stringify(canaisLimpos),
        JSON.stringify(retornosLimpos),
        new Date(),
        cenaInfo ? cenaInfo.nome : '',
        cenaInfo ? cenaInfo.url : '',
        cenaInfo ? cenaInfo.id : '',
        cenaInfo ? cenaInfo.data : ''
      ]);
    }

    if (canaisLimpos.length > 0) {
      getAba(ABAS.MESA_SOM_CANAL).getRange(2, 1, canaisLimpos.length, 4)
        .setValues(canaisLimpos.map(function (c) { return [c['Canal#'], c.Instrumento, c.Tipo_Cabo, c['Observação']]; }));
    }
    if (retornosLimpos.length > 0) {
      getAba(ABAS.MESA_SOM_RETORNO).getRange(2, 1, retornosLimpos.length, 4)
        .setValues(retornosLimpos.map(function (r) { return [r['Saída#'], r['Destinatário'], r.Instrumento, r.Cabo]; }));
    }

    return {
      ok: true,
      mesaAtual: nome,
      cena: cenaInfo ? { Cena_Nome: cenaInfo.nome, Cena_URL: cenaInfo.url, Cena_ID_Drive: cenaInfo.id, Cena_Data: formatarDataHoraBR_(cenaInfo.data) } : null,
      mensagem: 'Mesa "' + nome + '" salva com sucesso' + (cenaInfo ? ' com a cena "' + cenaInfo.nome + '"!' : '!')
    };
  });
}

function uploadCenaMesaSom_(payload, usuario) {
  const p = payload || {};
  const nome = String(p.nomeMesa || '').trim();
  if (!nome) return { ok: false, erro: 'Informe a mesa de som.' };
  if (!p.cenaBase64 || !p.cenaNome) return { ok: false, erro: 'Selecione um arquivo de cena válido.' };

  garantirAbaMesasSom_();
  const registrosAntes = lerRegistros(ABAS.MESAS_SOM) || [];
  const existe = registrosAntes.find(function (r) { return String(r.Nome_Mesa).toLowerCase() === nome.toLowerCase(); });
  if (!existe) {
    return { ok: false, erro: 'Mesa "' + nome + '" não encontrada. Cadastre/salve a mesa primeiro.' };
  }

  let cenaInfo;
  try {
    cenaInfo = uploadCenaDrive_(
      obterPastaCenasSom_(),
      p.cenaBase64,
      p.cenaNome,
      p.cenaMimeType,
      ['master', 'tecnico_som', 'roadie']
    );
  } catch (err) {
    return { ok: false, erro: 'Falha ao enviar a cena para o Drive: ' + err.message };
  }

  return comLock_(function () {
    const sh = garantirAbaMesasSom_();
    const registros = lerRegistros(ABAS.MESAS_SOM) || [];
    const alvo = registros.find(function (r) { return String(r.Nome_Mesa).toLowerCase() === nome.toLowerCase(); });
    if (!alvo) return { ok: false, erro: 'Mesa não encontrada ao atualizar.' };

    sh.getRange(alvo._row, 4).setValue(new Date());
    sh.getRange(alvo._row, 5, 1, 4).setValues([[cenaInfo.nome, cenaInfo.url, cenaInfo.id, cenaInfo.data]]);

    if (usuario) logAcesso(usuario.CPF, 'UPLOAD_CENA_SOM_' + nome);
    return {
      ok: true,
      mesaAtual: String(alvo.Nome_Mesa),
      cena: { Cena_Nome: cenaInfo.nome, Cena_URL: cenaInfo.url, Cena_ID_Drive: cenaInfo.id, Cena_Data: formatarDataHoraBR_(cenaInfo.data) },
      mensagem: 'Cena "' + cenaInfo.nome + '" enviada para a mesa "' + alvo.Nome_Mesa + '"!'
    };
  });
}

function salvarCanalSom(canal, instrumento, cabo, obs, nomeMesa) {
  return comLock_(function () {
    const sh = getAba(ABAS.MESA_SOM_CANAL);
    const alvo = lerRegistros(ABAS.MESA_SOM_CANAL).find(function (c) { return String(c['Canal#']) === String(canal); });
    if (alvo) sh.getRange(alvo._row, 2, 1, 3).setValues([[String(instrumento || ''), String(cabo || 'XLR'), String(obs || '')]]);

    if (nomeMesa) {
      const shM = garantirAbaMesasSom_();
      const mesa = lerRegistros(ABAS.MESAS_SOM).find(function (m) { return String(m.Nome_Mesa) === String(nomeMesa); });
      if (mesa) {
        const canais = JSON.parse(mesa.Canais_JSON || '[]');
        const ch = canais.find(function (c) { return String(c['Canal#']) === String(canal); });
        if (ch) {
          ch.Instrumento = String(instrumento || '');
          ch.Tipo_Cabo = String(cabo || 'XLR');
          ch['Observação'] = String(obs || '');
          shM.getRange(mesa._row, 2).setValue(JSON.stringify(canais));
          shM.getRange(mesa._row, 4).setValue(new Date());
        }
      }
    }
    return { ok: true, mensagem: canal + ' salvo.' };
  });
}

function salvarRetornoSom(saida, destinatario, instrumento, cabo, nomeMesa) {
  return comLock_(function () {
    const sh = getAba(ABAS.MESA_SOM_RETORNO);
    const alvo = lerRegistros(ABAS.MESA_SOM_RETORNO).find(function (r) { return String(r['Saída#']) === String(saida); });
    if (alvo) sh.getRange(alvo._row, 2, 1, 3).setValues([[String(destinatario || ''), String(instrumento || ''), String(cabo || 'XLR')]]);

    if (nomeMesa) {
      const shM = garantirAbaMesasSom_();
      const mesa = lerRegistros(ABAS.MESAS_SOM).find(function (m) { return String(m.Nome_Mesa) === String(nomeMesa); });
      if (mesa) {
        const rets = JSON.parse(mesa.Retornos_JSON || '[]');
        const rt = rets.find(function (r) { return String(r['Saída#']) === String(saida); });
        if (rt) {
          rt['Destinatário'] = String(destinatario || '');
          rt.Instrumento = String(instrumento || '');
          rt.Cabo = String(cabo || 'XLR');
          shM.getRange(mesa._row, 3).setValue(JSON.stringify(rets));
          shM.getRange(mesa._row, 4).setValue(new Date());
        }
      }
    }
    return { ok: true, mensagem: saida + ' salva.' };
  });
}

function garantirAbaCenasLuz_() {
  return garantirAbaPorDefinicao_(ABAS.CENAS_LUZ, [
    'ID_Cena', 'ID_Evento', 'Nome_Mesa', 'Cena_Nome', 'Cena_URL', 'Cena_ID_Drive', 'Cena_Data', 'Autor'
  ]);
}

function formatarCenaLuz_(r) {
  return {
    ID_Cena: String(r.ID_Cena || ''),
    ID_Evento: String(r.ID_Evento || 'GERAL'),
    Nome_Mesa: String(r.Nome_Mesa || ''),
    Cena_Nome: String(r.Cena_Nome || ''),
    Cena_URL: String(r.Cena_URL || ''),
    Cena_ID_Drive: String(r.Cena_ID_Drive || ''),
    Cena_Data: formatarDataHoraBR_(r.Cena_Data),
    Autor: String(r.Autor || '')
  };
}

function listarCenasLuz_(idEvento) {
  let brutos = lerRegistros(ABAS.CENAS_LUZ, true);
  if (brutos === null) {
    garantirAbaCenasLuz_();
    brutos = [];
    _MEM_CACHE[ABAS.CENAS_LUZ] = [];
    try { CacheService.getScriptCache().put('ABA_' + ABAS.CENAS_LUZ, '[]', 300); } catch (e) {}
  }

  let lista = brutos.map(formatarCenaLuz_).reverse();
  if (idEvento) {
    lista = lista.filter(function (c) { return c.ID_Evento === String(idEvento) || c.ID_Evento === 'GERAL'; });
  }
  return { ok: true, cenas: lista };
}

function salvarCenaMesaLuz_(payload, usuario) {
  const p = payload || {};
  const nomeMesa = String(p.nomeMesa || '').trim();
  const idEvento = String(p.idEvento || 'GERAL').trim() || 'GERAL';
  const idCena = String(p.idCena || '').trim();
  if (!nomeMesa) return { ok: false, erro: 'Informe o nome da mesa de luz.' };

  let cenaInfo = null;
  if (p.cenaBase64 && p.cenaNome) {
    try {
      cenaInfo = uploadCenaDrive_(
        obterPastaCenasLuz_(),
        p.cenaBase64,
        p.cenaNome,
        p.cenaMimeType,
        ['master', 'tecnico_luz', 'roadie']
      );
    } catch (err) {
      return { ok: false, erro: 'Falha ao enviar o arquivo da cena de luz para o Drive: ' + err.message };
    }
  }

  return comLock_(function () {
    const sh = garantirAbaCenasLuz_();
    const registros = lerRegistros(ABAS.CENAS_LUZ, true) || [];
    const alvo = idCena
      ? registros.find(function (r) { return String(r.ID_Cena) === idCena; })
      : registros.find(function (r) {
          return String(r.Nome_Mesa).toLowerCase() === nomeMesa.toLowerCase() &&
                 String(r.ID_Evento || 'GERAL') === idEvento;
        });

    const autor = usuario ? String(usuario.Nome || '') : 'Técnico de Luz';

    if (alvo) {
      sh.getRange(alvo._row, 2, 1, 2).setValues([[idEvento, nomeMesa]]);
      if (cenaInfo) {
        sh.getRange(alvo._row, 4, 1, 5).setValues([[cenaInfo.nome, cenaInfo.url, cenaInfo.id, cenaInfo.data, autor]]);
      } else {
        sh.getRange(alvo._row, 8).setValue(autor);
      }
      return {
        ok: true,
        idCena: String(alvo.ID_Cena),
        mensagem: 'Mesa de luz "' + nomeMesa + '" atualizada' + (cenaInfo ? ' com a cena "' + cenaInfo.nome + '"!' : '!')
      };
    }

    const novoId = gerarId('LUZMESA');
    sh.appendRow([
      novoId,
      idEvento,
      nomeMesa,
      cenaInfo ? cenaInfo.nome : '',
      cenaInfo ? cenaInfo.url : '',
      cenaInfo ? cenaInfo.id : '',
      cenaInfo ? cenaInfo.data : '',
      autor
    ]);
    return {
      ok: true,
      idCena: novoId,
      mensagem: 'Mesa de luz "' + nomeMesa + '" cadastrada' + (cenaInfo ? ' com a cena "' + cenaInfo.nome + '"!' : '!')
    };
  });
}

function uploadCenaMesaLuz_(payload, usuario) {
  const p = payload || {};
  const idCena = String(p.idCena || '').trim();
  if (!idCena) return { ok: false, erro: 'Selecione a mesa de luz para anexar a cena.' };
  if (!p.cenaBase64 || !p.cenaNome) return { ok: false, erro: 'Selecione um arquivo de cena válido.' };

  garantirAbaCenasLuz_();
  const registrosAntes = lerRegistros(ABAS.CENAS_LUZ, true) || [];
  const existe = registrosAntes.find(function (r) { return String(r.ID_Cena) === idCena; });
  if (!existe) return { ok: false, erro: 'Mesa de luz não encontrada. Cadastre a mesa primeiro.' };

  let cenaInfo;
  try {
    cenaInfo = uploadCenaDrive_(
      obterPastaCenasLuz_(),
      p.cenaBase64,
      p.cenaNome,
      p.cenaMimeType,
      ['master', 'tecnico_luz', 'roadie']
    );
  } catch (err) {
    return { ok: false, erro: 'Falha ao enviar a cena de luz para o Drive: ' + err.message };
  }

  return comLock_(function () {
    const sh = garantirAbaCenasLuz_();
    const registros = lerRegistros(ABAS.CENAS_LUZ, true) || [];
    const alvo = registros.find(function (r) { return String(r.ID_Cena) === idCena; });
    if (!alvo) return { ok: false, erro: 'Mesa de luz não encontrada ao atualizar.' };

    const autor = usuario ? String(usuario.Nome || '') : 'Técnico de Luz';
    sh.getRange(alvo._row, 4, 1, 5).setValues([[cenaInfo.nome, cenaInfo.url, cenaInfo.id, cenaInfo.data, autor]]);

    if (usuario) logAcesso(usuario.CPF, 'UPLOAD_CENA_LUZ_' + idCena);
    return {
      ok: true,
      idCena: idCena,
      mensagem: 'Cena "' + cenaInfo.nome + '" enviada para a mesa de luz "' + alvo.Nome_Mesa + '"!'
    };
  });
}

function deletarCenaMesaLuz_(idCena) {
  return comLock_(function () {
    const sh = garantirAbaCenasLuz_();
    const alvo = (lerRegistros(ABAS.CENAS_LUZ, true) || []).find(function (r) { return String(r.ID_Cena) === String(idCena); });
    if (!alvo) return { ok: false, erro: 'Mesa de luz não encontrada.' };
    sh.deleteRow(alvo._row);
    return { ok: true, mensagem: 'Mesa de luz removida.' };
  });
}

function salvarMapaLuz(idEvento, itensJson) {
  if (!idEvento) return { ok: false, erro: 'Selecione um evento.' };
  const itens = typeof itensJson === 'string' ? JSON.parse(itensJson) : (itensJson || []);
  return comLock_(function () {
    const sh = getAba(ABAS.MAPA_PALCO_LUZ);
    const mantidas = lerRegistros(ABAS.MAPA_PALCO_LUZ)
      .filter(function (r) { return r.ID_Evento !== idEvento; })
      .map(function (r) {
        return [r.ID_Item, r.Tipo, r.X, r.Y, r['Rotações'], r.Cor, r.ID_Evento];
      });

    itens.forEach(function (it) {
      mantidas.push([
        it.id || gerarId('LUZ'), it.tipo || 'Moving', Number(it.x || 50), Number(it.y || 50),
        Number(it.rotacao || 0) + '|' + Number(it.z !== undefined ? it.z : 25), it.cor || '#FFD700', idEvento
      ]);
    });

    substituirLinhasAba_(sh, mantidas, 7);
    return { ok: true, mensagem: 'Mapa de iluminação salvo.' };
  });
}

function carregarMapaLuz(idEvento) {
  const itens = lerRegistros(ABAS.MAPA_PALCO_LUZ)
    .filter(function (r) { return r.ID_Evento === idEvento; })
    .map(function (r) {
      const p = String(r['Rotações'] || '0|25').split('|');
      return {
        id: r.ID_Item, tipo: r.Tipo, x: Number(r.X || 50), y: Number(r.Y || 50),
        rotacao: Number(p[0] || 0), z: Number(p[1] !== undefined ? p[1] : 25), cor: r.Cor || '#FFD700'
      };
    });
  return { ok: true, itens: itens };
}

function salvarConfig(dados) {
  return comLock_(function () {
    const sh = getAba(ABAS.CONFIG);
    const rows = lerRegistros(ABAS.CONFIG);
    const mapa = {};
    const ordem = [];

    rows.forEach(function (r) {
      const k = String(r.Chave || '').trim();
      if (!k) return;
      mapa[k] = String(r.Valor !== undefined ? r.Valor : '');
      ordem.push(k);
    });

    Object.keys(dados || {}).forEach(function (chave) {
      if (!Object.prototype.hasOwnProperty.call(mapa, chave)) ordem.push(chave);
      mapa[chave] = dados[chave] === undefined || dados[chave] === null ? '' : String(dados[chave]);
    });

    const linhas = ordem.map(function (k) { return [k, mapa[k]]; });
    substituirLinhasAba_(sh, linhas, 2);

    invalidarCacheAbas_([ABAS.CONFIG]);

    return {
      ok: true,
      config: lerConfig(),
      mensagem: 'Configurações atualizadas.'
    };
  });
}

/* ============================================================================
 * [BLOCO 09] GATILHOS AUTOMÁTICOS (PUSH SEMANAL, 5H/3H, E-MAILS E BACKUP)
 * ============================================================================ */

const PROP_LEMBRETES_PUSH = 'PUSH_LEMBRETES_ENVIADOS_JSON';

function lerRegistrosFrescos_(nomeAba) {
  const antes = _EM_ESCRITA;
  _EM_ESCRITA = true;
  try {
    return lerRegistros(nomeAba) || [];
  } finally {
    _EM_ESCRITA = antes;
  }
}

function obterDiaSemanaISO_(dataISO) {
  const p = String(dataISO || '').split('-').map(Number);
  if (p.length !== 3) return -1;
  return new Date(Date.UTC(p[0], p[1] - 1, p[2], 15, 0, 0)).getUTCDay(); // 0=Dom..6=Sáb
}

function somarDiasISO_(dataISO, dias) {
  const p = String(dataISO || '').split('-').map(Number);
  if (p.length !== 3) return '';
  const dt = new Date(Date.UTC(p[0], p[1] - 1, p[2] + Number(dias || 0), 15, 0, 0));
  const y = dt.getUTCFullYear();
  const m = ('0' + (dt.getUTCMonth() + 1)).slice(-2);
  const d = ('0' + dt.getUTCDate()).slice(-2);
  return y + '-' + m + '-' + d;
}

function formatarDataCurtaBR_(dataISO) {
  const p = String(dataISO || '').split('-');
  return p.length === 3 ? (p[2] + '/' + p[1]) : String(dataISO || '');
}

function nomeDiaSemanaCurto_(dataISO) {
  const nomes = ['Dom', 'Seg', 'Ter', 'Qua', 'Qui', 'Sex', 'Sáb'];
  const idx = obterDiaSemanaISO_(dataISO);
  return idx >= 0 ? nomes[idx] : '';
}

function parseDataHoraSP_(dataISO, horaStr) {
  const h = formatarHora_(horaStr);
  if (!dataISO || !/^\d{2}:\d{2}$/.test(h)) return null;
  try {
    return Utilities.parseDate(dataISO + ' ' + h, TIMEZONE_PADRAO, 'yyyy-MM-dd HH:mm');
  } catch (e) {
    return null;
  }
}

// Usado apenas para exibir o horário nas notificações (prioriza Show da banda, nunca Início do evento)
function obterHorarioShowNotificacao_(ev) {
  const hBanda = formatarHora_(ev['Horário_Show_Banda']);
  if (hBanda) return { hora: hBanda, rotulo: 'Show da banda' };

  const hAcustico = formatarHora_(ev['Horário_Show_Acústico']);
  if (hAcustico) return { hora: hAcustico, rotulo: 'Show acústico' };

  return { hora: '', rotulo: '' };
}

// Usado para o cálculo de disparo do gatilho (5h antes do evento e virada de noite da Equipe 1)
function obterHorarioReferenciaEvento_(ev) {
  const hInicio = formatarHora_(ev['Horário_Início_Evento']);
  if (hInicio) return { hora: hInicio, rotulo: 'Início' };

  const hBanda = formatarHora_(ev['Horário_Show_Banda']);
  if (hBanda) return { hora: hBanda, rotulo: 'Show da banda' };

  const hAcustico = formatarHora_(ev['Horário_Show_Acústico']);
  if (hAcustico) return { hora: hAcustico, rotulo: 'Show acústico' };

  return { hora: '', rotulo: '' };
}

function lerMapaLembretesEnviados_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(PROP_LEMBRETES_PUSH);
    return raw ? JSON.parse(raw) : {};
  } catch (e) {
    return {};
  }
}

function salvarMapaLembretesEnviados_(mapa) {
  const agora = Date.now();
  const limite14d = 14 * 24 * 60 * 60 * 1000;
  const chaves = Object.keys(mapa || {})
    .filter(function (k) { return (agora - Number(mapa[k] || 0)) <= limite14d; })
    .sort(function (a, b) { return Number(mapa[b] || 0) - Number(mapa[a] || 0); })
    .slice(0, 120);

  const limpo = {};
  chaves.forEach(function (k) { limpo[k] = mapa[k]; });
  PropertiesService.getScriptProperties().setProperty(PROP_LEMBRETES_PUSH, JSON.stringify(limpo));
}

/* ---------- 1) PUSH SEMANAL (QUARTA-FEIRA ÀS 14H PARA TODOS OS USUÁRIOS) ---------- */

function enviarResumoSemanalPush(ignorarTravaDiaria) {
  const agora = new Date();
  const hojeISO = Utilities.formatDate(agora, TIMEZONE_PADRAO, 'yyyy-MM-dd');
  const diaSemana = obterDiaSemanaISO_(hojeISO);
  if (diaSemana < 0) return { ok: false, erro: 'Data inválida.' };

  const chaveSemanal = 'SEMANA_QUA::' + hojeISO;
  const mapaEnviados = lerMapaLembretesEnviados_();
  if (!ignorarTravaDiaria && mapaEnviados[chaveSemanal]) {
    Logger.log('Resumo semanal já enviado hoje (' + hojeISO + ').');
    return { ok: true, enviado: false, motivo: 'Já enviado nesta data.' };
  }

  // De hoje (quarta) até domingo da semana atual
  const diasAteDomingo = diaSemana === 0 ? 0 : (7 - diaSemana);
  const fimSemanaISO = somarDiasISO_(hojeISO, diasAteDomingo);

  const eventosSemana = lerRegistrosFrescos_(ABAS.AGENDA)
    .map(function (ev) {
      const refShow = obterHorarioShowNotificacao_(ev);
      const refGatilho = obterHorarioReferenciaEvento_(ev);
      return {
        ID_Evento: String(ev.ID_Evento || ''),
        Data: formatarDataISO_(ev.Data),
        Cidade: String(ev.Cidade || ''),
        Local: String(ev.Local || ''),
        Status: String(ev.Status || ''),
        HoraShow: refShow.hora,
        RotuloShow: refShow.rotulo,
        HoraOrdem: refShow.hora || refGatilho.hora || '99:99'
      };
    })
    .filter(function (ev) {
      return (
        ehEventoConfirmado_(ev.Status) &&
        ev.Data &&
        ev.Data >= hojeISO &&
        ev.Data <= fimSemanaISO
      );
    })
    .sort(function (a, b) {
      if (a.Data !== b.Data) return a.Data.localeCompare(b.Data);
      return a.HoraOrdem.localeCompare(b.HoraOrdem);
    });

  if (eventosSemana.length === 0) {
    Logger.log('Sem shows confirmados entre ' + hojeISO + ' e ' + fimSemanaISO + '. Push não enviado.');
    return { ok: true, enviado: false, periodo: hojeISO + ' a ' + fimSemanaISO, total: 0 };
  }

  const linhas = eventosSemana.map(function (ev) {
    const horaTxt = ev.HoraShow ? ' • ' + ev.RotuloShow + ': ' + ev.HoraShow : '';
    return '• ' + nomeDiaSemanaCurto_(ev.Data) + ' ' + formatarDataCurtaBR_(ev.Data) +
      ' — ' + ev.Local + ' (' + ev.Cidade + ')' + horaTxt;
  });

  const titulo = 'Agenda da semana (' + eventosSemana.length +
    (eventosSemana.length === 1 ? ' show' : ' shows') + ') — Banda Reprise';
  const mensagem = linhas.join('\n');

  const res = notificarUsuariosPush_(titulo, mensagem, null, null, true);

  if (res && res.ok) {
    mapaEnviados[chaveSemanal] = agora.getTime();
    salvarMapaLembretesEnviados_(mapaEnviados);
  }

  Logger.log('Resumo semanal (' + hojeISO + ' a ' + fimSemanaISO + '): ' + JSON.stringify(res));
  return { ok: Boolean(res && res.ok), enviado: Boolean(res && res.ok), total: eventosSemana.length, resposta: res };
}

function testarResumoSemanalPush() {
  return enviarResumoSemanalPush(true);
}

/* ---------- 2) PUSH 5H ANTES DO EVENTO (TODOS) + 3H ANTES DA SAÍDA (EQUIPE 1) ---------- */

function verificarLembretesPushEventos() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log('Verificação de lembretes já em execução.');
    return { ok: true, ignorado: true };
  }

  try {
    const agora = new Date();
    const agoraMs = agora.getTime();
    const hojeISO = Utilities.formatDate(agora, TIMEZONE_PADRAO, 'yyyy-MM-dd');
    const limiteFuturoISO = somarDiasISO_(hojeISO, 2);
    const limitePassadoISO = somarDiasISO_(hojeISO, -1);

    const usuariosAtivos = {};
    lerRegistrosFrescos_(ABAS.USUARIOS).forEach(function (u) {
      const ativo = u.Ativo !== false && String(u.Ativo).toUpperCase() !== 'FALSE';
      const id = String(u.ID || '').trim();
      if (ativo && id) usuariosAtivos[id] = true;
    });

    const eq1PorEvento = {};
    lerRegistrosFrescos_(ABAS.EQUIPES).forEach(function (eq) {
      if (String(eq.Equipe).trim() !== '1') return;
      const idEv = String(eq.ID_Evento || '').trim();
      const uid = String(eq['Músico_ID'] || '').trim();
      const horaSaida = formatarHora_(eq['Horário_Saída']);
      if (!idEv || !uid || !usuariosAtivos[uid] || !horaSaida) return;

      if (!eq1PorEvento[idEv]) eq1PorEvento[idEv] = {};
      if (!eq1PorEvento[idEv][horaSaida]) eq1PorEvento[idEv][horaSaida] = [];
      if (eq1PorEvento[idEv][horaSaida].indexOf(uid) === -1) {
        eq1PorEvento[idEv][horaSaida].push(uid);
      }
    });

    const mapaEnviados = lerMapaLembretesEnviados_();
    let alterouMapa = false;
    const enviados = [];

    lerRegistrosFrescos_(ABAS.AGENDA).forEach(function (ev) {
      if (!ehEventoConfirmado_(ev.Status)) return;
      const idEv = String(ev.ID_Evento || '').trim();
      const dataISO = formatarDataISO_(ev.Data);
      if (!idEv || !dataISO || dataISO < limitePassadoISO || dataISO > limiteFuturoISO) return;

      const cidade = String(ev.Cidade || '').trim();
      const local = String(ev.Local || '').trim();
      const refGatilho = obterHorarioReferenciaEvento_(ev);
      const refShow = obterHorarioShowNotificacao_(ev);
      const dtEvento = refGatilho.hora ? parseDataHoraSP_(dataISO, refGatilho.hora) : null;

      // A) 5h antes do evento — todos os usuários ativos (janela: 4h30 a 5h05)
      if (dtEvento) {
        const diffMinEv = (dtEvento.getTime() - agoraMs) / 60000;
        if (diffMinEv >= 270 && diffMinEv <= 305) {
          const chave5h = 'EVT5H::' + idEv + '::' + dataISO + '::' + refGatilho.hora;
          if (!mapaEnviados[chave5h]) {
            const showTxt = refShow.hora ? ' • ' + refShow.rotulo + ': ' + refShow.hora : '';
            const titulo5h = 'Show em 5h — ' + (cidade || local);
            const msg5h = local + (cidade ? ' (' + cidade + ')' : '') +
              ' em ' + formatarDataCurtaBR_(dataISO) + showTxt + '.';

            const res5h = notificarUsuariosPush_(titulo5h, msg5h, null, null, true);
            if (res5h && res5h.ok) {
              mapaEnviados[chave5h] = agoraMs;
              alterouMapa = true;
              enviados.push({ tipo: '5H_TODOS', evento: idEv, horaGatilho: refGatilho.hora, horaShow: refShow.hora });
            }
          }
        }
      }

      // B) 3h antes da saída — exclusivamente Equipe 1 (janela: 2h30 a 3h05)
      const gruposEq1 = eq1PorEvento[idEv];
      if (gruposEq1) {
        Object.keys(gruposEq1).forEach(function (horaSaida) {
          const idsEq1 = gruposEq1[horaSaida];
          if (!idsEq1 || idsEq1.length === 0) return;

          let dtSaida = parseDataHoraSP_(dataISO, horaSaida);
          if (!dtSaida) return;

          // Se a saída (ex.: 21:00) for numericamente após o horário de referência (ex.: 00:30), pertence ao dia anterior
          if (dtEvento && dtSaida.getTime() > dtEvento.getTime()) {
            dtSaida = new Date(dtSaida.getTime() - 24 * 60 * 60 * 1000);
          }

          const diffMinSaida = (dtSaida.getTime() - agoraMs) / 60000;
          if (diffMinSaida >= 150 && diffMinSaida <= 185) {
            const dataSaidaISO = Utilities.formatDate(dtSaida, TIMEZONE_PADRAO, 'yyyy-MM-dd');
            const chave3h = 'EQ1_3H::' + idEv + '::' + dataSaidaISO + '::' + horaSaida;
            if (!mapaEnviados[chave3h]) {
              const showTxt3h = refShow.hora ? ' • ' + refShow.rotulo + ': ' + refShow.hora : '';
              const titulo3h = 'Saída em 3h (Equipe 1) — ' + (cidade || local);
              const msg3h = 'Horário de saída: ' + horaSaida + ' | ' + local +
                (cidade ? ' (' + cidade + ')' : '') + showTxt3h + '.';

              const res3h = notificarUsuariosPush_(titulo3h, msg3h, idsEq1, null, false);
              if (res3h && res3h.ok) {
                mapaEnviados[chave3h] = agoraMs;
                alterouMapa = true;
                enviados.push({ tipo: '3H_EQ1', evento: idEv, horaSaida: horaSaida, qtd: idsEq1.length });
              }
            }
          }
        });
      }
    });

    if (alterouMapa) {
      salvarMapaLembretesEnviados_(mapaEnviados);
    }

    if (enviados.length > 0) {
      Logger.log('Lembretes push disparados: ' + JSON.stringify(enviados));
    }
    return { ok: true, enviados: enviados };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 3) INSTALADOR DOS GATILHOS (SEM DUPLICAR) ---------- */

function configurarGatilhosAutomaticos() {
  const alvos = ['enviarResumoSemanalPush', 'verificarLembretesPushEventos'];
  let removidos = 0;

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (alvos.indexOf(t.getHandlerFunction()) !== -1) {
      ScriptApp.deleteTrigger(t);
      removidos += 1;
    }
  });

  // Quarta-feira por volta das 14:00 (horário de São Paulo)
  ScriptApp.newTrigger('enviarResumoSemanalPush')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.WEDNESDAY)
    .atHour(14)
    .nearMinute(0)
    .inTimezone(TIMEZONE_PADRAO)
    .create();

  // Verifica lembretes de 5h (todos) e 3h antes da saída (Equipe 1) a cada 15 min
  ScriptApp.newTrigger('verificarLembretesPushEventos')
    .timeBased()
    .everyMinutes(15)
    .create();

  const msg = 'Gatilhos configurados! Removidos anteriores: ' + removidos +
    ' | Ativos: enviarResumoSemanalPush (Qua ~14h) e verificarLembretesPushEventos (a cada 15 min).';
  Logger.log(msg);
  return msg;
}

function limparHistoricoLembretesPush() {
  PropertiesService.getScriptProperties().deleteProperty(PROP_LEMBRETES_PUSH);
  return 'Histórico de deduplicação de lembretes push limpo.';
}

/* ---------- 4) GATILHOS ORIGINAIS (E-MAILS 7D/2D/1D E BACKUP SEMANAL) ---------- */

function enviarLembretesEmailDiarios() {
  const hoje = new Date();
  hoje.setHours(0, 0, 0, 0);

  const eventos = lerRegistros(ABAS.AGENDA).filter(function (e) {
    return String(e.Status || '').toLowerCase() !== 'cancelado';
  });
  const usuarios = lerRegistros(ABAS.USUARIOS).filter(function (u) {
    return u.Ativo !== false && u.Email && String(u.Email).indexOf('@') !== -1;
  });

  eventos.forEach(function (ev) {
    const iso = formatarDataISO_(ev.Data);
    if (!iso) return;
    const p = iso.split('-').map(Number);
    const diffDias = Math.round((new Date(p[0], p[1] - 1, p[2]).getTime() - hoje.getTime()) / 86400000);
    if ([7, 2, 1].indexOf(diffDias) !== -1) {
      const prazo = diffDias === 7 ? '1 semana' : (diffDias === 2 ? '2 dias' : 'amanhã');
      const refShow = obterHorarioShowNotificacao_(ev);
      const linhaHorario = refShow.hora ? '\n' + refShow.rotulo + ': ' + refShow.hora : '';
      const assunto = '[Agenda Banda] Lembrete (' + prazo + '): ' + ev.Local + ' - ' + ev.Cidade;
      const corpo = 'Show em ' + prazo + ' (' + iso + ')\nLocal: ' + ev.Local + ' - ' + ev.Cidade + linhaHorario;
      usuarios.forEach(function (u) { try { MailApp.sendEmail(u.Email, assunto, corpo); } catch (e) {} });
    }
  });
}

function fazerBackupSemanal() {
  const dataStr = Utilities.formatDate(new Date(), TIMEZONE_PADRAO, 'yyyy-MM-dd');
  DriveApp.getFileById(SPREADSHEET_ID).makeCopy('BACKUP_WebAppReprise_' + dataStr, obterPastaBanda_());
}

/* ============================================================================
 * [BLOCO 10] OneSignal (Configuração, Disparo REST API, Broadcast por Alias e Diagnóstico)
 * ============================================================================ */

function configurarOneSignal() {
  PropertiesService.getScriptProperties().setProperties({
    ONESIGNAL_APP_ID: '0c156d72-2080-4445-916a-97e069b23eb2',
    ONESIGNAL_REST_API_KEY: 'os_v2_app_bqkw24raqbcelelks7qgtmr6wk5oulvb3a5eb3fvp7baorctbhrej7if5kro7ci34yxtsvp5fs7vk3jpxmmza3tntj47qmtamexnplq',
    WEBAPP_URL: 'https://josuesantosss.github.io/reprise/'
  });
  Logger.log('Credenciais do OneSignal salvas com sucesso!');
  return 'OneSignal configurado!';
}

function obterConfigOneSignal_() {
  const props = PropertiesService.getScriptProperties();
  const appId = String(props.getProperty('ONESIGNAL_APP_ID') || '').trim();
  const restKey = String(props.getProperty('ONESIGNAL_REST_API_KEY') || '').trim();
  const url = String(props.getProperty('WEBAPP_URL') || 'https://josuesantosss.github.io/reprise/').trim();

  if (!appId || !restKey) {
    throw new Error('Credenciais do OneSignal ausentes. Execute configurarOneSignal().');
  }
  return { appId: appId, restKey: restKey, url: url };
}

function obterIdsUsuariosAtivosPush_() {
  try {
    const vistos = {};
    const ids = [];
    (lerRegistros(ABAS.USUARIOS) || []).forEach(function (u) {
      const ativo = u.Ativo !== false && String(u.Ativo).toUpperCase() !== 'FALSE';
      const id = String(u.ID || '').trim();
      if (ativo && id && !vistos[id]) {
        vistos[id] = true;
        ids.push(id);
      }
    });
    return ids;
  } catch (e) {
    return [];
  }
}

function obterIdsMasterPush_() {
  try {
    const vistos = {};
    const ids = [];
    (lerRegistros(ABAS.USUARIOS) || []).forEach(function (u) {
      const ativo = u.Ativo !== false && String(u.Ativo).toUpperCase() !== 'FALSE';
      const ehMaster = String(u.Perfil || '').trim() === 'master';
      const id = String(u.ID || '').trim();
      if (ativo && ehMaster && id && !vistos[id]) {
        vistos[id] = true;
        ids.push(id);
      }
    });
    return ids;
  } catch (e) {
    return [];
  }
}

function obterIdsEquipeEventoPush_(idEvento) {
  if (!idEvento) return [];
  const vistos = {};
  const ids = [];
  (lerRegistros(ABAS.EQUIPES) || []).forEach(function (eq) {
    if (String(eq.ID_Evento) === String(idEvento)) {
      const uid = String(eq['Músico_ID'] || '').trim();
      if (uid && !vistos[uid]) {
        vistos[uid] = true;
        ids.push(uid);
      }
    }
  });
  return ids;
}

function enviarPushOneSignal_(opts) {
  const cfg = obterConfigOneSignal_();
  const titulo = String((opts && opts.titulo) || 'Banda Reprise').trim();
  const mensagem = String((opts && opts.mensagem) || '').trim();
  if (!mensagem) return { ok: false, erro: 'Mensagem de push vazia.' };

  let ids = Array.isArray(opts && opts.idsExternos)
    ? opts.idsExternos.map(function (id) { return String(id || '').trim(); }).filter(Boolean)
    : [];

  const body = {
    app_id: cfg.appId,
    target_channel: 'push',
    headings: { pt: titulo, en: titulo },
    contents: { pt: mensagem, en: mensagem },
    url: (opts && opts.url) || cfg.url
  };

  let modo = 'alias';
  if (ids.length === 0 && opts && opts.enviarParaTodos) {
    ids = obterIdsUsuariosAtivosPush_();
  }

  if (ids.length > 0) {
    body.include_aliases = { external_id: ids };
  } else if (opts && opts.enviarParaTodos) {
    modo = 'segmento';
    body.included_segments = ['Subscribed Users'];
  } else {
    return { ok: false, erro: 'Nenhum destinatário (idsExternos ou enviarParaTodos) informado.' };
  }

  const resp = UrlFetchApp.fetch('https://api.onesignal.com/notifications', {
    method: 'post',
    contentType: 'application/json; charset=utf-8',
    headers: { Authorization: 'Key ' + cfg.restKey },
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });

  const code = resp.getResponseCode();
  const rawText = resp.getContentText();

  let json = {};
  try { json = JSON.parse(rawText); } catch (e) { json = { parseError: e.message }; }

  Logger.log(
    'OneSignal [' + modo + '] HTTP ' + code +
    ' | payload=' + JSON.stringify(body) +
    ' | resposta=' + rawText
  );

  const temErro = code < 200 || code >= 300 || (Array.isArray(json.errors) && json.errors.length > 0);
  return {
    ok: !temErro && Boolean(json.id),
    modo: modo,
    status: code,
    id: json.id || '',
    errors: json.errors || null,
    erro: temErro ? rawText : '',
    resposta: json
  };
}

function testarPushOneSignal() {
  return enviarPushOneSignal_({
    titulo: 'Teste — Banda Reprise',
    mensagem: 'Banner de teste enviado via Google Apps Script.',
    enviarParaTodos: true
  });
}

function testarDiagnosticoOneSignal(externalIdTeste) {
  const alvoId = String(externalIdTeste || 'USR_C0A97325').trim();
  const cfg = obterConfigOneSignal_();

  Logger.log('=== DIAGNÓSTICO ONESIGNAL ===');
  Logger.log('App ID: ' + cfg.appId + ' | URL: ' + cfg.url + ' | Alias alvo: ' + alvoId);

  const resSegmento = enviarPushOneSignal_({
    titulo: 'Diagnóstico Segmento — Banda Reprise',
    mensagem: 'Teste por Subscribed Users em ' + new Date().toLocaleTimeString('pt-BR'),
    enviarParaTodos: true
  });

  const resAlias = enviarPushOneSignal_({
    titulo: 'Diagnóstico Alias — Banda Reprise',
    mensagem: 'Teste por external_id (' + alvoId + ') em ' + new Date().toLocaleTimeString('pt-BR'),
    idsExternos: [alvoId]
  });

  const resumo = {
    appId: cfg.appId,
    aliasAlvo: alvoId,
    segmento: {
      ok: resSegmento.ok,
      status: resSegmento.status,
      id: resSegmento.id,
      errors: resSegmento.errors,
      raw: resSegmento.resposta
    },
    alias: {
      ok: resAlias.ok,
      status: resAlias.status,
      id: resAlias.id,
      errors: resAlias.errors,
      raw: resAlias.resposta
    }
  };

  Logger.log('RESUMO DIAGNÓSTICO: ' + JSON.stringify(resumo, null, 2));
  return resumo;
}

function enviarPushOneSignal_(opts) {
  const props = PropertiesService.getScriptProperties();
  const appId = String(
    props.getProperty('ONESIGNAL_APP_ID') ||
    (typeof ONESIGNAL_APP_ID !== 'undefined' ? ONESIGNAL_APP_ID : '')
  ).trim();
  const apiKeyBruta = String(
    props.getProperty('ONESIGNAL_API_KEY') ||
    props.getProperty('ONESIGNAL_REST_API_KEY') ||
    (typeof ONESIGNAL_API_KEY !== 'undefined' ? ONESIGNAL_API_KEY : '')
  ).trim();

  if (!appId || !apiKeyBruta) {
    return {
      ok: false,
      status: 0,
      modo: 'SEM_CREDENCIAIS',
      errors: ['Configure ONESIGNAL_APP_ID e ONESIGNAL_API_KEY nas Propriedades do Script.']
    };
  }

  const chaveLimpa = apiKeyBruta.replace(/^(Basic|Key)\s+/i, '').trim();
  const ids = Array.isArray(opts.idsExternos) ? opts.idsExternos.filter(Boolean) : [];
  const enviarTodos = Boolean(opts.enviarParaTodos) || ids.length === 0;

  const payload = {
    app_id: appId,
    target_channel: 'push',
    headings: { pt: String(opts.titulo || 'Banda Reprise'), en: String(opts.titulo || 'Banda Reprise') },
    contents: { pt: String(opts.mensagem || ''), en: String(opts.mensagem || '') },
    priority: 10
  };

  if (opts.url) payload.url = String(opts.url);

  if (enviarTodos) {
    payload.included_segments = ['Total Subscriptions'];
  } else {
    payload.include_aliases = { external_id: ids.map(String) };
  }

  // Tentativa 1: API v2 (header Key)
  const respV2 = UrlFetchApp.fetch('https://api.onesignal.com/notifications?c=push', {
    method: 'post',
    contentType: 'application/json; charset=utf-8',
    muteHttpExceptions: true,
    headers: { Authorization: 'Key ' + chaveLimpa },
    payload: JSON.stringify(payload)
  });

  const statusV2 = respV2.getResponseCode();
  const textoV2 = respV2.getContentText();
  let jsonV2 = {};
  try { jsonV2 = JSON.parse(textoV2 || '{}'); } catch (e) {}

  if (statusV2 >= 200 && statusV2 < 300 && !jsonV2.errors) {
    return { ok: true, status: statusV2, modo: 'V2_KEY', id: jsonV2.id || '', recipients: jsonV2.recipients || 0, raw: jsonV2 };
  }

  // Tentativa 2: fallback API v1 (header Basic) se der 401/403
  if (statusV2 === 401 || statusV2 === 403) {
    const payloadV1 = {
      app_id: appId,
      headings: payload.headings,
      contents: payload.contents,
      priority: 10
    };
    if (opts.url) payloadV1.url = String(opts.url);
    if (enviarTodos) {
      payloadV1.included_segments = ['Subscribed Users'];
    } else {
      payloadV1.include_external_user_ids = ids.map(String);
    }

    const respV1 = UrlFetchApp.fetch('https://onesignal.com/api/v1/notifications', {
      method: 'post',
      contentType: 'application/json; charset=utf-8',
      muteHttpExceptions: true,
      headers: { Authorization: 'Basic ' + chaveLimpa },
      payload: JSON.stringify(payloadV1)
    });

    const statusV1 = respV1.getResponseCode();
    const textoV1 = respV1.getContentText();
    let jsonV1 = {};
    try { jsonV1 = JSON.parse(textoV1 || '{}'); } catch (e) {}

    if (statusV1 >= 200 && statusV1 < 300 && !jsonV1.errors) {
      return { ok: true, status: statusV1, modo: 'V1_BASIC', id: jsonV1.id || '', recipients: jsonV1.recipients || 0, raw: jsonV1 };
    }

    return { ok: false, status: statusV1, modo: 'V1_BASIC', errors: jsonV1.errors || [textoV1] };
  }

  return { ok: false, status: statusV2, modo: 'V2_KEY', errors: jsonV2.errors || [textoV2] };
}

/* ============================================================================
 * [BLOCO 11] PAGAMENTOS / COMPROVANTES, EVENTOS DE USUÁRIOS E LEITURAS ("VISTO")
 * ============================================================================ */

function garantirAbaPagamentos_() {
  return garantirAbaPorDefinicao_(ABAS.PAGAMENTOS, [
    'ID_Pagamento', 'Musico_ID', 'Musico_Nome', 'Eventos_IDs', 'Eventos_JSON',
    'Valor_Total', 'Status', 'Nome_Comprovante', 'URL_Drive', 'ID_Drive',
    'Observacoes', 'Data_Envio', 'Autor', 'Visto_Em'
  ]);
}

function garantirAbaSugeridos_() {
  const sh = garantirAbaPorDefinicao_(ABAS.EVENTOS_SUGERIDOS, [
    'ID_Sugestao', 'Autor_ID', 'Autor_Nome', 'Data', 'Cidade', 'Local',
    'Endereco', 'CEP', 'Horario_Inicio', 'Observacoes', 'Status', 'Criado_Em'
  ]);
  sh.getRange('D:D').setNumberFormat('@');
  sh.getRange('H:I').setNumberFormat('@');
  return sh;
}

function garantirAbaVistos_() {
  return garantirAbaPorDefinicao_(ABAS.VISTOS, [
    'Chave_Item', 'Tipo', 'ID_Item', 'Usuario_ID', 'Usuario_Nome', 'Visto_Em'
  ]);
}

function obterPastaComprovantes_() {
  const pai = obterPastaBanda_();
  const sub = pai.getFoldersByName(PASTA_COMPROVANTES_NOME);
  return sub.hasNext() ? sub.next() : pai.createFolder(PASTA_COMPROVANTES_NOME);
}

function uploadComprovanteDrive_(base64, nomeArquivo, mimeType, emailMusico) {
  const limpo = base64.indexOf(',') !== -1 ? base64.split(',')[1] : base64;
  const blob = Utilities.newBlob(
    Utilities.base64Decode(limpo),
    mimeType || 'application/octet-stream',
    nomeArquivo
  );
  const arquivo = obterPastaComprovantes_().createFile(blob);
  const email = String(emailMusico || '').trim();
  if (email && email.indexOf('@') !== -1) {
    try { arquivo.addViewer(email); } catch (e) {}
  }
  return {
    nome: nomeArquivo,
    url: arquivo.getUrl(),
    id: arquivo.getId()
  };
}

function limparVistosItem_(chaveAlvo) {
  const sh = garantirAbaVistos_();
  const registros = lerRegistros(ABAS.VISTOS, true) || [];
  const mantidas = [];
  let removeu = false;

  registros.forEach(function (v) {
    if (String(v.Chave_Item) === String(chaveAlvo)) {
      removeu = true;
    } else {
      mantidas.push([v.Chave_Item, v.Tipo, v.ID_Item, v.Usuario_ID, v.Usuario_Nome, v.Visto_Em]);
    }
  });
  if (removeu) substituirLinhasAba_(sh, mantidas, 6);
}

/* ---------- 1) CONFIRMAÇÃO DE LEITURA ("VISTO") ---------- */

function normalizarTipoVisto_(tipo) {
  const t = String(tipo || '').trim().toUpperCase();
  return ['EVENTO', 'ARQUIVO', 'COMUNICADO', 'PAGAMENTO'].indexOf(t) !== -1 ? t : '';
}

function chaveVisto_(tipo, idItem) {
  return normalizarTipoVisto_(tipo) + '::' + String(idItem || '').trim();
}

function listarVistos_(usuario) {
  let brutos = lerRegistros(ABAS.VISTOS, true);
  if (brutos === null) {
    garantirAbaVistos_();
    brutos = [];
    _MEM_CACHE[ABAS.VISTOS] = [];
    try { CacheService.getScriptCache().put('ABA_' + ABAS.VISTOS, '[]', 300); } catch (e) {}
  }

  const ehMaster = usuario && usuario.Perfil === 'master';
  const uid = usuario ? String(usuario.ID || '').trim() : '';

  const lista = brutos
    .filter(function (v) {
      return ehMaster || String(v.Usuario_ID || '').trim() === uid;
    })
    .map(function (v) {
      return {
        Chave_Item: String(v.Chave_Item || ''),
        Tipo: String(v.Tipo || ''),
        ID_Item: String(v.ID_Item || ''),
        Usuario_ID: String(v.Usuario_ID || ''),
        Usuario_Nome: String(v.Usuario_Nome || ''),
        Visto_Em: formatarDataHoraBR_(v.Visto_Em)
      };
    });

  return { ok: true, vistos: lista };
}

function registrarVisto_(tipo, idItem, usuario) {
  const tipoNorm = normalizarTipoVisto_(tipo);
  const idItemStr = String(idItem || '').trim();
  if (!tipoNorm || !idItemStr) {
    return { ok: false, erro: 'Item inválido para confirmar visto.' };
  }

  const chave = chaveVisto_(tipoNorm, idItemStr);
  const uid = String(usuario.ID || '').trim();
  const nome = String(usuario.Nome || '').trim();
  const agora = new Date();

  const resultado = comLock_(function () {
    const sh = garantirAbaVistos_();
    const existentes = lerRegistros(ABAS.VISTOS, true) || [];
    const ja = existentes.find(function (v) {
      return String(v.Chave_Item) === chave && String(v.Usuario_ID) === uid;
    });

    if (ja) {
      return {
        ok: true,
        jaVisto: true,
        visto: {
          Chave_Item: chave,
          Tipo: tipoNorm,
          ID_Item: idItemStr,
          Usuario_ID: uid,
          Usuario_Nome: nome,
          Visto_Em: formatarDataHoraBR_(ja.Visto_Em)
        },
        mensagem: 'Você já havia confirmado visto neste item.'
      };
    }

    sh.appendRow([chave, tipoNorm, idItemStr, uid, nome, agora]);

    if (tipoNorm === 'PAGAMENTO') {
      const shPag = garantirAbaPagamentos_();
      const pags = lerRegistros(ABAS.PAGAMENTOS, true) || [];
      const alvoPag = pags.find(function (p) {
        return String(p.ID_Pagamento) === idItemStr && String(p.Musico_ID) === uid;
      });
      if (alvoPag) {
        shPag.getRange(alvoPag._row, 14).setValue(agora);
      }
    }

    return {
      ok: true,
      jaVisto: false,
      visto: {
        Chave_Item: chave,
        Tipo: tipoNorm,
        ID_Item: idItemStr,
        Usuario_ID: uid,
        Usuario_Nome: nome,
        Visto_Em: formatarDataHoraBR_(agora)
      },
      mensagem: 'Visto registrado com sucesso!'
    };
  });

  return resultado;
}

/* ---------- 2) PAGAMENTOS E COMPROVANTES INDIVIDUAIS ---------- */

function listarEventosUsuarioPagamento_(musicoID) {
  const uid = String(musicoID || '').trim();
  if (!uid) return { ok: false, erro: 'Selecione um músico.' };

  aquecerCacheAbas_([ABAS.USUARIOS, ABAS.AGENDA, ABAS.EQUIPES, ABAS.PAGAMENTOS]);

  const user = (lerRegistros(ABAS.USUARIOS) || []).find(function (u) {
    return String(u.ID) === uid;
  });
  if (!user) return { ok: false, erro: 'Usuário não encontrado.' };

  const cacheBase = parseNumeroBR_(user['Cachê'], 0);
  const escalaSet = {};
  (lerRegistros(ABAS.EQUIPES) || []).forEach(function (eq) {
    if (String(eq['Músico_ID']) === uid) escalaSet[String(eq.ID_Evento)] = true;
  });

  const pagosMap = {};
  (lerRegistros(ABAS.PAGAMENTOS, true) || []).forEach(function (p) {
    if (String(p.Musico_ID) !== uid) return;
    String(p.Eventos_IDs || '').split(',').forEach(function (eid) {
      const limpo = eid.trim();
      if (limpo) {
        pagosMap[limpo] = {
          idPagamento: String(p.ID_Pagamento || ''),
          dataEnvio: formatarDataHoraBR_(p.Data_Envio),
          temComprovante: Boolean(p.URL_Drive)
        };
      }
    });
  });

  const eventos = (lerRegistros(ABAS.AGENDA) || [])
    .filter(function (ev) {
      if (String(ev.Status || '').toLowerCase() === 'cancelado') return false;
      const partIds = parseParticipantesIDs_(ev.Participantes_IDs);
      return partIds.length > 0 ? partIds.indexOf(uid) !== -1 : Boolean(escalaSet[String(ev.ID_Evento)]);
    })
    .map(function (ev) {
      const idEv = String(ev.ID_Evento);
      const infoPago = pagosMap[idEv] || null;
      return {
        ID_Evento: idEv,
        Data: formatarDataISO_(ev.Data),
        Cidade: String(ev.Cidade || ''),
        Local: String(ev.Local || ''),
        Status: String(ev.Status || ''),
        Valor_Sugerido: cacheBase,
        Ja_Pago: Boolean(infoPago),
        Info_Pagamento: infoPago
      };
    })
    .sort(function (a, b) { return a.Data.localeCompare(b.Data); });

  return {
    ok: true,
    musico: {
      ID: uid,
      Nome: String(user.Nome || ''),
      Email: String(user.Email || ''),
      Cache_Base: cacheBase
    },
    eventos: eventos
  };
}

function registrarPagamento_(payload, masterUser) {
  const p = payload || {};
  const musicoID = String(p.musicoID || '').trim();
  if (!musicoID) return { ok: false, erro: 'Selecione o músico.' };

  const user = (lerRegistros(ABAS.USUARIOS) || []).find(function (u) {
    return String(u.ID) === musicoID;
  });
  if (!user) return { ok: false, erro: 'Músico não encontrado.' };

  const eventosSel = Array.isArray(p.eventos) ? p.eventos : [];
  const eventosIds = eventosSel.map(function (e) { return String(e.ID_Evento || '').trim(); }).filter(Boolean);
  const valorTotal = Number(parseNumeroBR_(p.valorTotal, 0).toFixed(2));
  const observacoes = String(p.observacoes || '').trim();

  if (eventosIds.length === 0 && valorTotal <= 0) {
    return { ok: false, erro: 'Marque ao menos um evento ou informe um valor maior que zero.' };
  }

  let compInfo = { nome: '', url: '', id: '' };
  if (p.base64 && p.nomeArquivo) {
    try {
      compInfo = uploadComprovanteDrive_(p.base64, String(p.nomeArquivo).trim(), p.mimeType, user.Email);
    } catch (err) {
      return { ok: false, erro: 'Falha ao enviar comprovante para o Google Drive: ' + err.message };
    }
  }

  const idPag = gerarId('PAG');
  const agora = new Date();
  const eventosLimpos = eventosSel.map(function (e) {
    return {
      ID_Evento: String(e.ID_Evento || ''),
      Data: String(e.Data || ''),
      Local: String(e.Local || ''),
      Cidade: String(e.Cidade || ''),
      Valor: Number(parseNumeroBR_(e.Valor, 0).toFixed(2))
    };
  });

  comLock_(function () {
    garantirAbaPagamentos_().appendRow([
      idPag,
      musicoID,
      String(user.Nome || ''),
      eventosIds.join(','),
      JSON.stringify(eventosLimpos),
      valorTotal,
      'Pago',
      compInfo.nome,
      compInfo.url,
      compInfo.id,
      observacoes,
      agora,
      String(masterUser.Nome || 'Produtor Master'),
      ''
    ]);
    logAcesso(masterUser.CPF, 'REGISTRAR_PAGAMENTO_' + idPag + '_' + musicoID);
  });

  const msgValor = 'R$ ' + valorTotal.toFixed(2).replace('.', ',');
  const msgPush = 'Valor: ' + msgValor +
    (eventosIds.length ? ' (' + eventosIds.length + ' evento(s))' : '') +
    (compInfo.nome ? '. Comprovante anexado: ' + compInfo.nome : '. Acesse "Meus Pagamentos" no app.');

  notificarUsuariosPush_(
    compInfo.nome ? 'Comprovante de pagamento recebido' : 'Pagamento confirmado',
    msgPush,
    [musicoID],
    compInfo.url || null,
    false
  );

  return {
    ok: true,
    idPagamento: idPag,
    urlComprovante: compInfo.url,
    mensagem: 'Pagamento registrado para ' + user.Nome + (compInfo.nome ? ' com comprovante enviado!' : '!') + ' Notificação individual disparada.'
  };
}

function anexarComprovantePagamento_(payload, masterUser) {
  const p = payload || {};
  const idPagamento = String(p.idPagamento || '').trim();
  if (!idPagamento || !p.base64 || !p.nomeArquivo) {
    return { ok: false, erro: 'Informe o pagamento e selecione o arquivo de comprovante.' };
  }

  const pagamentos = lerRegistros(ABAS.PAGAMENTOS, true) || [];
  const alvo = pagamentos.find(function (r) { return String(r.ID_Pagamento) === idPagamento; });
  if (!alvo) return { ok: false, erro: 'Registro de pagamento não encontrado.' };

  const musicoID = String(alvo.Musico_ID || '').trim();
  const user = (lerRegistros(ABAS.USUARIOS) || []).find(function (u) {
    return String(u.ID) === musicoID;
  });

  let compInfo;
  try {
    compInfo = uploadComprovanteDrive_(
      p.base64,
      String(p.nomeArquivo).trim(),
      p.mimeType,
      user ? user.Email : ''
    );
  } catch (err) {
    return { ok: false, erro: 'Falha ao subir comprovante no Drive: ' + err.message };
  }

  comLock_(function () {
    const sh = garantirAbaPagamentos_();
    sh.getRange(alvo._row, 8, 1, 3).setValues([[compInfo.nome, compInfo.url, compInfo.id]]);
    sh.getRange(alvo._row, 12).setValue(new Date());
    sh.getRange(alvo._row, 14).setValue('');
    limparVistosItem_(chaveVisto_('PAGAMENTO', idPagamento));
  });

  notificarUsuariosPush_(
    'Novo comprovante de pagamento',
    'Comprovante "' + compInfo.nome + '" disponível em Meus Pagamentos.',
    [musicoID],
    compInfo.url,
    false
  );

  return {
    ok: true,
    urlComprovante: compInfo.url,
    mensagem: 'Comprovante anexado e músico notificado individualmente!'
  };
}

function listarPagamentos_(usuario) {
  let brutos = lerRegistros(ABAS.PAGAMENTOS, true);
  if (brutos === null) {
    garantirAbaPagamentos_();
    brutos = [];
    _MEM_CACHE[ABAS.PAGAMENTOS] = [];
    try { CacheService.getScriptCache().put('ABA_' + ABAS.PAGAMENTOS, '[]', 300); } catch (e) {}
  }

  const ehMaster = usuario && usuario.Perfil === 'master';
  const uid = usuario ? String(usuario.ID || '').trim() : '';

  const lista = brutos
    .filter(function (p) {
      return ehMaster || String(p.Musico_ID || '').trim() === uid;
    })
    .map(function (p) {
      let evs = [];
      try { evs = JSON.parse(p.Eventos_JSON || '[]'); } catch (e) { evs = []; }
      return {
        ID_Pagamento: String(p.ID_Pagamento || ''),
        Musico_ID: String(p.Musico_ID || ''),
        Musico_Nome: String(p.Musico_Nome || ''),
        Eventos_IDs: String(p.Eventos_IDs || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean),
        Eventos: evs,
        Valor_Total: parseNumeroBR_(p.Valor_Total, 0),
        Status: String(p.Status || 'Pago'),
        Nome_Comprovante: String(p.Nome_Comprovante || ''),
        URL_Drive: String(p.URL_Drive || ''),
        ID_Drive: String(p.ID_Drive || ''),
        Observacoes: String(p.Observacoes || ''),
        Data_Envio: formatarDataHoraBR_(p.Data_Envio),
        Autor: String(p.Autor || 'Produtor Master'),
        Visto_Em: formatarDataHoraBR_(p.Visto_Em)
      };
    })
    .reverse();

  return { ok: true, pagamentos: lista };
}

function deletarPagamento_(idPagamento) {
  return comLock_(function () {
    const sh = garantirAbaPagamentos_();
    const alvo = (lerRegistros(ABAS.PAGAMENTOS, true) || []).find(function (p) {
      return String(p.ID_Pagamento) === String(idPagamento);
    });
    if (!alvo) return { ok: false, erro: 'Registro de pagamento não encontrado.' };
    sh.deleteRow(alvo._row);
    limparVistosItem_(chaveVisto_('PAGAMENTO', idPagamento));
    return { ok: true, mensagem: 'Registro de pagamento excluído.' };
  });
}

/* ---------- 3) EVENTOS ADICIONADOS POR USUÁRIOS (VISÍVEIS APENAS AO AUTOR E AO MASTER) ---------- */

function sugerirEvento_(dados, usuario) {
  const d = dados || {};
  if (!d.Data || !d.Cidade || !d.Local) {
    return { ok: false, erro: 'Preencha Data, Cidade e Local.' };
  }

  const id = gerarId('SUG');
  const dataISO = formatarDataISO_(d.Data);

  comLock_(function () {
    garantirAbaSugeridos_().appendRow([
      id,
      String(usuario.ID || ''),
      String(usuario.Nome || ''),
      dataISO,
      String(d.Cidade || '').trim(),
      String(d.Local || '').trim(),
      String(d.Endereco || '').trim(),
      String(d.CEP || '').trim(),
      String(d.Horario_Inicio || '').trim(),
      String(d.Observacoes || '').trim(),
      'Adicionado',
      new Date()
    ]);
    logAcesso(usuario.CPF, 'ADICIONAR_EVENTO_USUARIO_' + id);
  });

  // Notifica exclusivamente o Produtor Master (evento já aparece automaticamente na agenda dele)
  const idsMasters = obterIdsMasterPush_();
  if (idsMasters.length > 0) {
    notificarUsuariosPush_(
      'Novo evento na agenda — ' + String(usuario.Nome || 'Músico'),
      String(d.Local) + ' — ' + String(d.Cidade) + ' (' + dataISO + '). Já está na sua agenda.',
      idsMasters,
      null,
      false
    );
  }

  return {
    ok: true,
    idSugestao: id,
    mensagem: 'Evento adicionado! Já aparece automaticamente na sua agenda e na do Produtor Master.'
  };
}

function listarEventosSugeridos_() {
  let brutos = lerRegistros(ABAS.EVENTOS_SUGERIDOS, true);
  if (brutos === null) {
    garantirAbaSugeridos_();
    brutos = [];
    _MEM_CACHE[ABAS.EVENTOS_SUGERIDOS] = [];
    try { CacheService.getScriptCache().put('ABA_' + ABAS.EVENTOS_SUGERIDOS, '[]', 300); } catch (e) {}
  }

  const lista = brutos.map(function (s) {
    return {
      ID_Sugestao: String(s.ID_Sugestao || ''),
      Autor_ID: String(s.Autor_ID || ''),
      Autor_Nome: String(s.Autor_Nome || ''),
      Data: formatarDataISO_(s.Data),
      Cidade: String(s.Cidade || ''),
      Local: String(s.Local || ''),
      Endereco: String(s.Endereco || ''),
      CEP: String(s.CEP || ''),
      Horario_Inicio: formatarHora_(s.Horario_Inicio),
      Observacoes: String(s.Observacoes || ''),
      Status: String(s.Status || 'Adicionado'),
      Criado_Em: formatarDataHoraBR_(s.Criado_Em)
    };
  }).reverse();

  return { ok: true, sugestoes: lista };
}

function atualizarStatusSugestao_(idSugestao, status) {
  const st = String(status || '').trim();
  if (['Adicionado', 'Pendente', 'Aprovado', 'Arquivado'].indexOf(st) === -1) {
    return { ok: false, erro: 'Status inválido.' };
  }
  return comLock_(function () {
    const sh = garantirAbaSugeridos_();
    const alvo = (lerRegistros(ABAS.EVENTOS_SUGERIDOS, true) || []).find(function (s) {
      return String(s.ID_Sugestao) === String(idSugestao);
    });
    if (!alvo) return { ok: false, erro: 'Evento não encontrado.' };
    sh.getRange(alvo._row, 11).setValue(st);
    return { ok: true, mensagem: 'Status atualizado para "' + st + '".' };
  });
}

// Apenas o próprio usuário autor pode excluir o evento criado no seu perfil (nem o Master pode excluir).
function deletarSugestaoEvento_(idSugestao, usuario) {
  return comLock_(function () {
    const sh = garantirAbaSugeridos_();
    const alvo = (lerRegistros(ABAS.EVENTOS_SUGERIDOS, true) || []).find(function (s) {
      return String(s.ID_Sugestao) === String(idSugestao);
    });
    if (!alvo) return { ok: false, erro: 'Evento não encontrado.' };

    const ehAutor = usuario && String(alvo.Autor_ID || '').trim() === String(usuario.ID || '').trim();
    if (!ehAutor) {
      return { ok: false, erro: 'Apenas o próprio usuário que criou este evento pode excluí-lo.' };
    }

    sh.deleteRow(alvo._row);
    return { ok: true, mensagem: 'Evento excluído da agenda.' };
  });
}
