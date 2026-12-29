/**
 * EduPonto - Backend Google Apps Script (Web App + Sincronização com Planilha)
 * Certifique-se de ter um arquivo HTML no projeto (ex.: "Index.html" ou "EduPonto.html")
 * e ajuste HTML_FILE_NAME abaixo caso use outro nome (sem a extensão .html).
 */

const HTML_FILE_NAME = 'Index';

const DAY_INDEX_BY_NAME = {
  'domingo': 0,
  'segunda': 1, 'segunda-feira': 1,
  'terça': 2, 'terca': 2, 'terça-feira': 2, 'terca-feira': 2,
  'quarta': 3, 'quarta-feira': 3,
  'quinta': 4, 'quinta-feira': 4,
  'sexta': 5, 'sexta-feira': 5,
  'sábado': 6, 'sabado': 6, 'sábado-feira': 6, 'sabado-feira': 6
};

const DAY_LABEL_BY_INDEX = [
  'Domingo', 'Segunda-feira', 'Terça-feira', 'Quarta-feira', 'Quinta-feira', 'Sexta-feira', 'Sábado'
];

const MARK_TO_SHEET = {
  'letivo': 'Letivo',
  'sabado_letivo': 'Sábado Letivo',
  'feriado': 'Feriado',
  'recesso': 'Recesso',
  'planejamento': 'Jornada Pedagógica'
};

const SHEET_TO_MARK = {
  'letivo': 'letivo',
  'sábado letivo': 'sabado_letivo',
  'sabado letivo': 'sabado_letivo',
  'feriado': 'feriado',
  'recesso': 'recesso',
  'jornada pedagógica': 'planejamento',
  'jornada pedagogica': 'planejamento',
  'planejamento': 'planejamento'
};

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile(HTML_FILE_NAME)
    .setTitle('EduPonto - Gestão Acadêmica e Livro de Ponto')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


// Ajuste 1 do passo 7: o Sheets pode converter um texto de configuração
// como "2026.1" em data. Valor de configuração que chega como Date nunca
// pode virar String(Date) — era isso que fazia o nome do calendário virar
// "Thu Jan 01 2026 00:00:00 GMT-0300 (...)" na tela e no livro de ponto.
function ehData_(valor) {
  return Object.prototype.toString.call(valor) === '[object Date]';
}

function textoConfig_(valor) {
  if (valor === null || valor === undefined) return '';
  if (ehData_(valor)) {
    if (isNaN(valor.getTime())) return '';
    const ano = valor.getFullYear();
    const mes = String(valor.getMonth() + 1).padStart(2, '0');
    const dia = String(valor.getDate()).padStart(2, '0');
    return ano + '-' + mes + '-' + dia;
  }
  return String(valor).trim();
}

function ehTextoLongoData_(texto) {
  return /^(Mon|Tue|Wed|Thu|Fri|Sat|Sun) (Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) \d{1,2} \d{4} \d{2}:\d{2}:\d{2} GMT[+-]\d{4}( \(.+\))?$/
    .test(String(texto || '').trim());
}

function anoConfig_(valor) {
  if (ehData_(valor) && !isNaN(valor.getTime())) return valor.getFullYear();
  const achado = String(valor || '').match(/\b(19|20)\d{2}\b/);
  return achado ? parseInt(achado[0], 10) : (parseInt(valor, 10) || new Date().getFullYear());
}

function nomeCalendarioSeguro_(valor, ano) {
  const anoBase = anoConfig_(ano);
  if (ehData_(valor)) {
    const anoData = isNaN(valor.getTime()) ? anoBase : valor.getFullYear();
    return 'Calendário Letivo ' + anoData;
  }
  const texto = textoConfig_(valor);
  if (!texto) return 'Calendário ' + anoBase;
  if (ehTextoLongoData_(texto)) return 'Calendário Letivo ' + anoConfig_(texto);
  return texto;
}

function carregarEstadoPlanilha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'America/Sao_Paulo';

  const cfgMap = readConfigMap_(ss);
  const year = anoConfig_(cfgMap['Ano Letivo']);
  const calName = nomeCalendarioSeguro_(cfgMap['Nome do Calendário'], year);
  const calId = textoConfig_(cfgMap['ID do Calendário']) || `cal_${year}`;

  const settings = {
    escolaNome: textoConfig_(cfgMap['Nome da Escola']),
    escolaSubtitulo: textoConfig_(cfgMap['Subtítulo da Escola']),
    escolaEndereco: textoConfig_(cfgMap['Endereço']),
    escolaMunicipioEstado: textoConfig_(cfgMap['Município/Estado']),
    escolaLogo: textoConfig_(cfgMap['URL Logo Escola']),
    signGestorNome: textoConfig_(cfgMap['Gestor Nome']),
    signGestorCargo: textoConfig_(cfgMap['Gestor Cargo']),
    signGestorMatricula: textoConfig_(cfgMap['Gestor Matrícula']),
    signViceNome: textoConfig_(cfgMap['Vice-Gestor Nome']),
    signViceCargo: textoConfig_(cfgMap['Vice-Gestor Cargo']),
    signViceMatricula: textoConfig_(cfgMap['Vice-Gestor Matrícula']),
    signCoordNome: textoConfig_(cfgMap['Coordenação Nome']),
    signCoordCargo: textoConfig_(cfgMap['Coordenação Cargo']),
    signCoordMatricula: textoConfig_(cfgMap['Coordenação Matrícula']),
    signSecNome: textoConfig_(cfgMap['Secretaria Nome']),
    signSecCargo: textoConfig_(cfgMap['Secretaria Cargo']),
    signSecMatricula: textoConfig_(cfgMap['Secretaria Matrícula']),
    instalacaoConcluida: textoConfig_(cfgMap['Instalação Concluída']).toLowerCase() === 'sim',
    linkAplicativo: textoConfig_(cfgMap['Link do Aplicativo']),
    modoInstalacao: normalizarModoInstalacao_(cfgMap['Modo de Instalação']),
    idBaseComum: textoConfig_(cfgMap['ID Base Comum'])
  };

  // Professores
  const profRows = readSheetRows_(ss, 'Professores');
  const professors = [];
  const profIdByName = {};
  profRows.forEach((r, idx) => {
    const name = String(r['Nome do Professor'] || '').trim();
    if (!name) return;
    const id = String(r['ID'] || `prof_${idx + 1}`).trim();
    const color = String(r['Cor Hexadecimal'] || '#3b82f6').trim() || '#3b82f6';
    professors.push({ id, name, color });
    profIdByName[name.toLowerCase()] = id;
  });

  // Disciplinas
  const discRows = readSheetRows_(ss, 'Disciplinas');
  const disciplinas = [];
  const discIdByName = {};
  discRows.forEach((r, idx) => {
    const name = String(r['Nome da Disciplina'] || '').trim();
    if (!name) return;
    const id = String(r['ID'] || (name.toLowerCase() === 'componente geral' ? 'comp_geral' : `disc_${idx + 1}`)).trim();
    const type = String(r['Tipo'] || 'Anual').trim() || 'Anual';
    disciplinas.push({ id, name, type });
    discIdByName[name.toLowerCase()] = id;
  });

  // Turmas
  const turmaRows = readSheetRows_(ss, 'Turmas');
  const turmas = [];
  const turmaByName = {};
  turmaRows.forEach((r, idx) => {
    const name = String(r['Nome da Turma'] || '').trim();
    if (!name) return;
    const id = String(r['ID'] || `turma_${idx + 1}`).trim();
    const shift = String(r['Turno'] || 'Manhã').trim() || 'Manhã';
    const periodsCount = Math.max(1, parseInt(r['Horários por Dia'], 10) || 5);
    const isFixed = String(r['Fixa (Sistema)'] || '').trim().toLowerCase() === 'sim';
    const turmaObj = { id, name, shift, periodsCount, isFixed };
    turmas.push(turmaObj);
    turmaByName[name.toLowerCase()] = turmaObj;
  });

  // Períodos
  const periodRows = readSheetRows_(ss, 'Períodos');
  const periods = [];
  periodRows.forEach((r, idx) => {
    const name = String(r['Nome do Período'] || '').trim();
    if (!name || name.toLowerCase().startsWith('total')) return;
    const start = normalizeDateToIso_(r['Data Início'], tz);
    const end = normalizeDateToIso_(r['Data Fim'], tz);
    if (!start || !end) return;
    periods.push({ id: `per_${idx + 1}`, name, start, end });
  });

  // Calendário
  const calRows = readSheetRows_(ss, 'Calendário');
  const dayMarks = {};
  const workingSaturdays = {};
  const extraMarks = {};
  calRows.forEach(r => {
    const iso = normalizeDateToIso_(r['Data'], tz);
    if (!iso) return;
    const markKey = String(r['Marcação'] || '').trim().toLowerCase();
    const mark = SHEET_TO_MARK[markKey];
    if (mark) {
      dayMarks[iso] = mark;
      if (mark === 'sabado_letivo') {
        const eqKey = String(r['Equivalência Sábado'] || '').trim().toLowerCase();
        const eqDow = DAY_INDEX_BY_NAME[eqKey];
        workingSaturdays[iso] = (eqDow >= 1 && eqDow <= 6) ? eqDow : 1;
      }
    }
    const extraVal = String(r['Extra Regência'] || '').trim().toLowerCase();
    if (extraVal === 'sim' || extraVal === 'true' || extraVal === 'e') {
      extraMarks[iso] = true;
    }
  });

  // Matriz de Alocação
  const allocRows = readSheetRows_(ss, 'Matriz_Alocação');
  const allocations = {};
  allocRows.forEach(r => {
    const turmaNome = String(r['Turma'] || '').trim().toLowerCase();
    const turmaObj = turmaByName[turmaNome];
    if (!turmaObj) return;

    const dayKey = String(r['Dia da Semana'] || '').trim().toLowerCase();
    const day = DAY_INDEX_BY_NAME[dayKey];
    const period = parseInt(r['Horário'], 10);
    if (!(day >= 1 && day <= 6) || !(period >= 1)) return;

    const profNome = String(r['Professor'] || '').trim().toLowerCase();
    const profId = profIdByName[profNome];
    if (!profId) return;

    const discNome = String(r['Disciplina'] || '').trim().toLowerCase();
    const discId = turmaObj.isFixed
      ? turmaObj.id
      : (discIdByName[discNome] || 'comp_geral');

    const key = `${turmaObj.id}-${day}-${period}`;
    if (!allocations[key]) allocations[key] = [];
    if (!allocations[key].some(item => item.profId === profId && item.discId === discId)) {
      allocations[key].push({ profId, discId });
    }
  });

  const calendar = {
    id: calId,
    name: calName,
    year: year,
    turmas: turmas,
    allocations: allocations,
    dayMarks: dayMarks,
    workingSaturdays: workingSaturdays,
    periods: periods,
    extraMarks: extraMarks
  };

  return {
    data: {
      professors: professors,
      disciplinas: disciplinas,
      calendars: [calendar],
      activeCalendarId: calendar.id
    },
    settings: settings
  };
}

function salvarEstadoPlanilha(payload) {
  if (!payload || !payload.data) {
    throw new Error('Payload inválido para salvar na planilha.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'America/Sao_Paulo';
  const db = payload.data;
  const settings = payload.settings || {};

  const calendars = Array.isArray(db.calendars) ? db.calendars : [];
  const activeCal = calendars.find(c => c.id === db.activeCalendarId) || calendars[0];
  if (!activeCal) {
    return { ok: true, message: 'Nenhum calendário ativo para gravar.' };
  }

  // Passo 5 (velocidade): o frontend envia um hash determinístico por seção
  // (configuracoes, professores, disciplinas, turmas, periodos, calendario,
  // matriz). Comparando com os hashes da última gravação — guardados no
  // parâmetro interno "Hashes de Salvamento" de Configurações — só as abas
  // que mudaram são reescritas. Sem hashes no payload, sem hash guardado ou
  // com qualquer dúvida, grava tudo (comportamento anterior). O parâmetro é
  // interno: a sanitização do modelo o zera, então cópia nova nunca pula
  // gravação por hash herdado.
  const hashesEnviados = (payload.hashes && typeof payload.hashes === 'object' && !Array.isArray(payload.hashes))
    ? payload.hashes : null;
  const hashesGuardados = lerHashesSalvamento_(ss);
  const secaoMudou = secao => {
    if (!hashesEnviados) return true;
    const enviado = hashesEnviados[secao];
    if (typeof enviado !== 'string' || !enviado) return true;
    return hashesGuardados[secao] !== enviado;
  };
  const secoesGravadas = [];

  // 1. Configurações (só se a seção mudou)
  const cfgSheet = ss.getSheetByName('Configurações');
  if (secaoMudou('configuracoes') && cfgSheet && cfgSheet.getLastRow() >= 2) {
    secoesGravadas.push('configuracoes');
    const updates = {
      'Ano Letivo': activeCal.year,
      'Nome do Calendário': nomeCalendarioSeguro_(activeCal.name, activeCal.year),
      'ID do Calendário': activeCal.id,
      'Nome da Escola': settings.escolaNome || '',
      'Subtítulo da Escola': settings.escolaSubtitulo || '',
      'Endereço': settings.escolaEndereco || '',
      'Município/Estado': settings.escolaMunicipioEstado || '',
      'URL Logo Escola': settings.escolaLogo || '',
      'Gestor Nome': settings.signGestorNome || '',
      'Gestor Cargo': settings.signGestorCargo || '',
      'Gestor Matrícula': settings.signGestorMatricula || '',
      'Vice-Gestor Nome': settings.signViceNome || '',
      'Vice-Gestor Cargo': settings.signViceCargo || '',
      'Vice-Gestor Matrícula': settings.signViceMatricula || '',
      'Coordenação Nome': settings.signCoordNome || '',
      'Coordenação Cargo': settings.signCoordCargo || '',
      'Coordenação Matrícula': settings.signCoordMatricula || '',
      'Secretaria Nome': settings.signSecNome || '',
      'Secretaria Cargo': settings.signSecCargo || '',
      'Secretaria Matrícula': settings.signSecMatricula || ''
    };
    // Ajuste do passo 2 (mantido no passo 3): Link do Aplicativo, Instalação
    // Concluída e Modo de Instalação NÃO são gravados aqui. Esses três
    // parâmetros só mudam pelas funções próprias (salvarLinkAplicativo,
    // marcarInstalacaoConcluida, apagarDadosAmostra,
    // prepararModeloDistribuicao e aplicarEscolhaInstalacao). Assim, um
    // aplicativo aberto com settings
    // antigos no navegador nunca desfaz um reset do modelo nem ressuscita
    // instalação/modo/link de outra cópia.
    const numRows = cfgSheet.getLastRow() - 1;
    const keys = cfgSheet.getRange(2, 1, numRows, 1).getValues();
    keys.forEach((row, i) => {
      const k = String(row[0] || '').trim();
      if (Object.prototype.hasOwnProperty.call(updates, k)) {
        const celula = cfgSheet.getRange(i + 2, 2);
        // Ajuste 1: texto de configuração gravado como texto ('@'), para
        // "2026.1", matrícula e afins nunca virarem data/número no Sheets.
        // Ano Letivo continua numérico.
        if (k === 'Ano Letivo') {
          celula.setNumberFormat('0');
          celula.setValue(anoConfig_(updates[k]));
        } else {
          celula.setNumberFormat('@');
          celula.setValue(textoConfig_(updates[k]));
        }
      }
    });
  }

  // 2. Professores (colunas A:C, preservando fórmulas em D se existirem)
  const profSheet = ss.getSheetByName('Professores');
  const profs = Array.isArray(db.professors) ? db.professors : [];
  const profById = {};
  profs.forEach(p => { profById[p.id] = p; });

  if (profSheet && secaoMudou('professores')) {
    secoesGravadas.push('professores');
    clearDataRows_(profSheet, 3);
    if (profs.length > 0) {
      profSheet.getRange(2, 1, profs.length, 3).setValues(
        profs.map(p => [p.id, p.name, p.color || '#3b82f6'])
      );
    }
  }

  // 3. Disciplinas (colunas A:C)
  const discSheet = ss.getSheetByName('Disciplinas');
  const discs = Array.isArray(db.disciplinas) ? db.disciplinas : [];
  const discById = {};
  discs.forEach(d => { discById[d.id] = d; });

  if (discSheet && secaoMudou('disciplinas')) {
    secoesGravadas.push('disciplinas');
    clearDataRows_(discSheet, 3);
    if (discs.length > 0) {
      discSheet.getRange(2, 1, discs.length, 3).setValues(
        discs.map(d => [d.id, d.name, d.type || 'Anual'])
      );
    }
  }

  // 4. Turmas (colunas A:E)
  const turmaSheet = ss.getSheetByName('Turmas');
  const turmas = Array.isArray(activeCal.turmas) ? activeCal.turmas : [];
  const turmaById = {};
  turmas.forEach(t => { turmaById[t.id] = t; });

  if (turmaSheet && secaoMudou('turmas')) {
    secoesGravadas.push('turmas');
    clearDataRows_(turmaSheet, 5);
    if (turmas.length > 0) {
      turmaSheet.getRange(2, 1, turmas.length, 5).setValues(
        turmas.map(t => [
          t.id,
          t.name,
          t.shift || 'Manhã',
          t.periodsCount || 5,
          t.isFixed ? 'Sim' : 'Não'
        ])
      );
    }
  }

  // 5. Períodos (colunas A:C)
  const perSheet = ss.getSheetByName('Períodos');
  const periods = Array.isArray(activeCal.periods) ? activeCal.periods : [];
  if (perSheet && secaoMudou('periodos')) {
    secoesGravadas.push('periodos');
    clearDataRows_(perSheet, 3);
    if (periods.length > 0) {
      perSheet.getRange(2, 1, periods.length, 3).setValues(
        periods.map(p => [
          p.name,
          isoToDate_(p.start, tz),
          isoToDate_(p.end, tz)
        ])
      );
      perSheet.getRange(2, 2, periods.length, 2).setNumberFormat('yyyy-mm-dd');
    }
  }

  // 6. Calendário (colunas A:F)
  const calSheet = ss.getSheetByName('Calendário');
  const dayMarks = activeCal.dayMarks || {};
  const workingSaturdays = activeCal.workingSaturdays || {};
  const extraMarks = activeCal.extraMarks || {};
  const allIsos = Array.from(new Set([
    ...Object.keys(dayMarks),
    ...Object.keys(extraMarks)
  ])).sort();

  if (calSheet && secaoMudou('calendario')) {
    secoesGravadas.push('calendario');
    clearDataRows_(calSheet, 6);
    if (allIsos.length > 0) {
      const calRowsOut = allIsos.map(iso => {
        const dt = isoToDate_(iso, tz);
        const dow = dt ? dt.getDay() : 0;
        const mark = dayMarks[iso];
        const markLabel = MARK_TO_SHEET[mark] || '';
        const satEq = mark === 'sabado_letivo'
          ? (DAY_LABEL_BY_INDEX[workingSaturdays[iso] || 1] || 'Segunda-feira')
          : '';
        const extraLabel = extraMarks[iso] ? 'Sim' : 'Não';
        const perName = findPeriodNameForIso_(iso, periods);
        return [
          dt,
          DAY_LABEL_BY_INDEX[dow].toLowerCase(),
          markLabel,
          satEq,
          extraLabel,
          perName
        ];
      });
      calSheet.getRange(2, 1, calRowsOut.length, 6).setValues(calRowsOut);
      calSheet.getRange(2, 1, calRowsOut.length, 1).setNumberFormat('yyyy-mm-dd');
    }
  }

  // 7. Matriz_Alocação (colunas A:E)
  const matSheet = ss.getSheetByName('Matriz_Alocação');
  const allocations = activeCal.allocations || {};
  if (matSheet && secaoMudou('matriz')) {
    secoesGravadas.push('matriz');
    clearDataRows_(matSheet, 5);
    const matRowsOut = [];
    Object.entries(allocations).forEach(([key, list]) => {
      const parts = String(key).split('-');
      if (parts.length < 3) return;
      const period = parseInt(parts[parts.length - 1], 10);
      const day = parseInt(parts[parts.length - 2], 10);
      const turmaId = parts.slice(0, -2).join('-');
      const turmaObj = turmaById[turmaId];
      if (!turmaObj || !(day >= 1 && day <= 6) || !(period >= 1)) return;

      (Array.isArray(list) ? list : []).forEach(item => {
        const prof = profById[item.profId];
        if (!prof) return;
        const discName = turmaObj.isFixed
          ? turmaObj.name
          : ((discById[item.discId] && discById[item.discId].name) || 'Componente Geral');
        matRowsOut.push([
          turmaObj.name,
          DAY_LABEL_BY_INDEX[day],
          period,
          prof.name,
          discName
        ]);
      });
    });

    if (matRowsOut.length > 0) {
      matSheet.getRange(2, 1, matRowsOut.length, 5).setValues(matRowsOut);
    }
  }

  // Atualiza os hashes guardados: seções gravadas ou já iguais adotam o hash
  // enviado; payload antigo sem hashes limpa o parâmetro, para um salvamento
  // futuro nunca pular aba com base em hash velho.
  if (hashesEnviados) {
    const novosHashes = {};
    HASH_SECOES_SALVAMENTO_.forEach(secao => {
      const enviado = hashesEnviados[secao];
      if (typeof enviado === 'string' && enviado) novosHashes[secao] = enviado;
    });
    const serializado = JSON.stringify(novosHashes);
    if (serializado !== JSON.stringify(hashesGuardados)) {
      setConfigParam_(ss, 'Hashes de Salvamento', serializado);
    }
  } else if (Object.keys(hashesGuardados).length > 0) {
    setConfigParam_(ss, 'Hashes de Salvamento', '');
  }

  return { ok: true, savedAt: new Date().toISOString(), secoesGravadas: secoesGravadas };
}

// Passo 5: seções com hash de salvamento, na ordem das abas gravadas.
const HASH_SECOES_SALVAMENTO_ = [
  'configuracoes', 'professores', 'disciplinas', 'turmas',
  'periodos', 'calendario', 'matriz'
];

// Lê os hashes da última gravação. Qualquer problema (parâmetro ausente,
// vazio ou JSON inválido) devolve {} — e aí tudo é gravado, sem pular nada.
function lerHashesSalvamento_(ss) {
  try {
    const bruto = readConfigMap_(ss)['Hashes de Salvamento'];
    if (!bruto || typeof bruto !== 'string') return {};
    const parsed = JSON.parse(bruto);
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return {};
    const hashes = {};
    HASH_SECOES_SALVAMENTO_.forEach(secao => {
      if (typeof parsed[secao] === 'string' && parsed[secao]) hashes[secao] = parsed[secao];
    });
    return hashes;
  } catch (e) {
    return {};
  }
}

// Invalida hashes de seções alteradas por fora do salvarEstadoPlanilha
// (importação da base, apagar exemplos, escolha zero), para o próximo
// salvamento regravar essas abas em vez de confiar em hash velho. Sem
// lista, limpa todos.
function invalidarHashesSalvamento_(ss, secoes) {
  const atuais = lerHashesSalvamento_(ss);
  if (!secoes) {
    if (Object.keys(atuais).length > 0) setConfigParam_(ss, 'Hashes de Salvamento', '');
    return;
  }
  let mudou = false;
  secoes.forEach(secao => {
    if (Object.prototype.hasOwnProperty.call(atuais, secao)) {
      delete atuais[secao];
      mudou = true;
    }
  });
  if (mudou) {
    setConfigParam_(ss, 'Hashes de Salvamento',
      Object.keys(atuais).length > 0 ? JSON.stringify(atuais) : '');
  }
}

function readConfigMap_(ss) {
  const sheet = ss.getSheetByName('Configurações');
  const map = {};
  if (!sheet || sheet.getLastRow() < 2) return map;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  rows.forEach(r => {
    const k = String(r[0] || '').trim();
    if (k) map[k] = r[1];
  });
  return map;
}

function readSheetRows_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  return values.map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      if (h) obj[h] = row[i];
    });
    return obj;
  });
}

function clearDataRows_(sheet, numCols) {
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2 && numCols >= 1) {
    sheet.getRange(2, 1, lastRow - 1, numCols).clearContent();
  }
}

function normalizeDateToIso_(val, tz) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const brMatch = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (brMatch) return `${brMatch[3]}-${brMatch[2]}-${brMatch[1]}`;
  return '';
}

function isoToDate_(iso, tz) {
  if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(String(iso))) return null;
  const [y, m, d] = String(iso).split('-').map(Number);
  return new Date(y, m - 1, d, 12, 0, 0);
}

function findPeriodNameForIso_(iso, periods) {
  for (let i = 0; i < periods.length; i++) {
    const p = periods[i];
    if (p.start && p.end && iso >= p.start && iso <= p.end) {
      return p.name;
    }
  }
  return '';
}


// ================== PASSOS 1-3: INSTALAÇÃO ==================
// Passo 1: menu na planilha + sidebar de instalação.
// Passo 2: tela de aviso, escolha do ponto de partida e apagarDadosAmostra().
// Ajuste do passo 2: prepararModeloDistribuicao() reseta os parâmetros de
// instalação e o aplicativo ganhou tela de carregamento.
// Passo 3: prepararModeloDistribuicao() SANITIZA o modelo (substitui dados
// reais por amostra fictícia consistente) e a escolha zero/amostra sai da
// sidebar para a tela de instalação em HTML do aplicativo
// (aplicarEscolhaInstalacao). A sidebar fica só com os bastidores:
// verificar/preparar estrutura, instruções de implantação, salvar o link e
// preparar o modelo sanitizado.

const INSTALL_SHEETS_ = {
  'Configurações': ['Parâmetro', 'Valor', 'Descrição'],
  'Calendário': ['Data', 'Dia da Semana', 'Marcação', 'Equivalência Sábado', 'Extra Regência', 'Período Letivo'],
  'Períodos': ['Nome do Período', 'Data Início', 'Data Fim', 'Dias Letivos no Período'],
  'Professores': ['ID', 'Nome do Professor', 'Cor Hexadecimal', 'Aulas Semanais'],
  'Disciplinas': ['ID', 'Nome da Disciplina', 'Tipo', 'Aulas Semanais Alocadas'],
  'Turmas': ['ID', 'Nome da Turma', 'Turno', 'Horários por Dia', 'Fixa (Sistema)', 'Aulas Semanais', 'Total Aulas Ano'],
  'Matriz_Alocação': ['Turma', 'Dia da Semana', 'Horário', 'Professor', 'Disciplina', 'Verificação de Conflito', 'Aulas Anuais Previstas']
};

const INSTALL_CONFIG_PARAMS_ = [
  'Ano Letivo', 'Nome do Calendário', 'ID do Calendário',
  'Nome da Escola', 'Subtítulo da Escola', 'Endereço', 'Município/Estado', 'URL Logo Escola',
  'Gestor Nome', 'Gestor Cargo', 'Gestor Matrícula',
  'Vice-Gestor Nome', 'Vice-Gestor Cargo', 'Vice-Gestor Matrícula',
  'Coordenação Nome', 'Coordenação Cargo', 'Coordenação Matrícula',
  'Secretaria Nome', 'Secretaria Cargo', 'Secretaria Matrícula',
  'Link do Aplicativo', 'Instalação Concluída', 'Modo de Instalação',
  'ID Base Comum', 'Hashes de Salvamento'
];

const INSTALL_CLEAR_SHEETS_ = ['Professores', 'Disciplinas', 'Turmas', 'Matriz_Alocação', 'Calendário', 'Períodos'];

// Turmas fixas de sistema, recriadas após a limpeza (mesmos nomes do frontend).
const INSTALL_FIXED_TURMAS_ = [
  ['fixa_ape', 'APE - Atividade Pedagógica Especial', 'Integral', 5, 'Sim', '', ''],
  ['fixa_pca', 'PCA - Professor Coordenador de Área', 'Integral', 5, 'Sim', '', ''],
  ['fixa_planejamento', 'Planejamento - Hora Atividade', 'Integral', 5, 'Sim', '', '']
];

function normalizarModoInstalacao_(valor) {
  const modo = textoConfig_(valor).toLowerCase();
  return (modo === 'zero' || modo === 'amostra') ? modo : '';
}

// Limpa as linhas de dados das abas de cadastro (preserva cabeçalhos) e
// recupera as turmas fixas de sistema na aba Turmas.
function limparDadosInstalacao_(ss) {
  INSTALL_CLEAR_SHEETS_.forEach(nome => {
    const sheet = ss.getSheetByName(nome);
    if (!sheet) return;
    const lastRow = sheet.getLastRow();
    const lastCol = Math.max(sheet.getLastColumn(), INSTALL_SHEETS_[nome].length);
    if (lastRow >= 2) sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  });
  const turmasSheet = ss.getSheetByName('Turmas');
  if (turmasSheet) {
    turmasSheet.getRange(2, 1, INSTALL_FIXED_TURMAS_.length, INSTALL_FIXED_TURMAS_[0].length)
      .setValues(INSTALL_FIXED_TURMAS_);
  }
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('EduPonto')
    .addItem('Instalar / Verificar instalação', 'abrirAssistenteInstalacao')
    .addToUi();
}

function abrirAssistenteInstalacao() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const html = HtmlService.createHtmlOutput(installSidebarHtml_(ss))
    .setTitle('EduPonto — Assistente de instalação');
  SpreadsheetApp.getUi().showSidebar(html);
}

function verificarInstalacao() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const itens = [];

  Object.keys(INSTALL_SHEETS_).forEach(nome => {
    const esperado = INSTALL_SHEETS_[nome];
    const sheet = ss.getSheetByName(nome);
    if (!sheet) {
      itens.push({ rotulo: 'Aba ' + nome, ok: false, detalhe: 'aba não encontrada' });
      return;
    }
    const atual = sheet.getRange(1, 1, 1, esperado.length).getValues()[0]
      .map(v => String(v || '').trim());
    const confere = esperado.every((h, i) => atual[i] === h);
    itens.push({
      rotulo: 'Aba ' + nome,
      ok: confere,
      detalhe: confere ? 'cabeçalhos corretos' : 'cabeçalhos divergem do esperado: ' + esperado.join(' | ')
    });
  });

  const cfgMap = readConfigMap_(ss);
  const parametros = INSTALL_CONFIG_PARAMS_.map(chave => ({
    rotulo: 'Parâmetro ' + chave,
    ok: Object.prototype.hasOwnProperty.call(cfgMap, chave),
    detalhe: Object.prototype.hasOwnProperty.call(cfgMap, chave) ? 'presente' : 'faltando em Configurações'
  }));

  const todos = itens.concat(parametros);
  return {
    ok: todos.every(i => i.ok),
    itens: itens,
    parametros: parametros,
    linkAplicativo: textoConfig_(cfgMap['Link do Aplicativo']),
    instalacaoConcluida: textoConfig_(cfgMap['Instalação Concluída']).toLowerCase() === 'sim',
    modoInstalacao: normalizarModoInstalacao_(cfgMap['Modo de Instalação']),
    idBaseComum: textoConfig_(cfgMap['ID Base Comum'])
  };
}

function prepararInstalacao(opcoes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // Passo 3: prepararInstalacao cuida só da ESTRUTURA (abas, cabeçalhos e
  // parâmetros). A escolha do ponto de partida (zero x amostra) não mora
  // mais aqui nem na sidebar: ela acontece na tela de instalação em HTML do
  // aplicativo, via aplicarEscolhaInstalacao(). Qualquer modo enviado por
  // versões antigas da sidebar é ignorado de propósito, para nada ser
  // limpo nem gravado fora da tela HTML (fonte única da escolha).

  // 1. Abas e cabeçalhos (corrige a linha 1 sem apagar dados)
  Object.keys(INSTALL_SHEETS_).forEach(nome => {
    const esperado = INSTALL_SHEETS_[nome];
    let sheet = ss.getSheetByName(nome);
    if (!sheet) sheet = ss.insertSheet(nome);
    sheet.getRange(1, 1, 1, esperado.length).setValues([esperado]);
  });

  // 2. Parâmetros de Configurações que faltarem
  const cfgSheet = ss.getSheetByName('Configurações');
  const cfgMap = readConfigMap_(ss);
  const ano = anoConfig_(cfgMap['Ano Letivo']);
  const padroes = {
    'Ano Letivo': ano,
    'Nome do Calendário': 'Calendário ' + ano,
    'ID do Calendário': 'cal_' + ano,
    'Link do Aplicativo': '',
    'Instalação Concluída': 'Não',
    'Modo de Instalação': '',
    'ID Base Comum': '',
    'Hashes de Salvamento': ''
  };
  INSTALL_CONFIG_PARAMS_.forEach(chave => {
    if (!Object.prototype.hasOwnProperty.call(cfgMap, chave)) {
      setConfigParam_(ss, chave, Object.prototype.hasOwnProperty.call(padroes, chave) ? padroes[chave] : '');
    }
  });
  // Preenche ID/Instalação se existirem mas estiverem vazios
  if (!textoConfig_(cfgMap['ID do Calendário'])) setConfigParam_(ss, 'ID do Calendário', 'cal_' + ano);
  if (!textoConfig_(cfgMap['Instalação Concluída'])) setConfigParam_(ss, 'Instalação Concluída', 'Não');

  return verificarInstalacao();
}

// Passo 2: chamado pelo botão "Apagar exemplos e começar do zero" do
// aplicativo (modo de amostra). Limpa os dados de exemplo, grava o modo
// 'zero' e volta Instalação Concluída para 'Não', para a tela de
// instalação em HTML reaparecer e a escola ser configurada de verdade.
function apagarDadosAmostra() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  limparDadosInstalacao_(ss);
  invalidarHashesSalvamento_(ss, ['professores', 'disciplinas', 'turmas', 'periodos', 'calendario', 'matriz']);
  setConfigParam_(ss, 'Modo de Instalação', 'zero');
  setConfigParam_(ss, 'Instalação Concluída', 'Não');
  return { ok: true, modoInstalacao: 'zero', instalacaoConcluida: false };
}

// Passo 3: chamado pelo botão "Preparar modelo para distribuição" do
// assistente. SANITIZA a planilha para ela poder ser compartilhada como
// modelo sem vazar dados reais da escola de quem distribui:
// - Configurações voltam a valores genéricos fictícios (escola modelo,
//   calendário genérico, responsáveis e matrículas de exemplo, logo vazia);
// - Professores, Disciplinas, Turmas, Matriz_Alocação, Calendário e
//   Períodos são substituídos por amostra fictícia consistente, gerada
//   aqui no backend (nenhum nome, matrícula ou título real sobrevive);
// - Instalação Concluída = Não, Modo de Instalação e Link do Aplicativo
//   vazios, para cada cópia abrir na tela de instalação em HTML.
// Não toca nas abas Dashboard (fórmulas) nem App_HTML_Script. É
// irreversível: a sidebar exige confirmação forte e orienta fazer antes
// uma cópia de segurança da planilha com dados reais.
function prepararModeloDistribuicao() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  prepararInstalacao({}); // garante abas, cabeçalhos e parâmetros

  const amostra = gerarAmostraFicticia_();

  // 1. Configurações: apaga todas as linhas e colunas de dados (inclusive
  // parâmetros extras que possam conter dados reais) e regrava só os
  // parâmetros conhecidos, com valores fictícios.
  const cfgSheet = ss.getSheetByName('Configurações');
  limparAbaDados_(cfgSheet, 3);
  const cfgRows = INSTALL_CONFIG_PARAMS_.map(chave => [
    chave,
    Object.prototype.hasOwnProperty.call(amostra.config, chave) ? amostra.config[chave] : '',
    amostra.descricoes[chave] || ''
  ]);
  // Ajuste 1: coluna de valores como texto antes de gravar (Ano Letivo
  // continua numérico), para nenhum valor do modelo ser convertido.
  cfgSheet.getRange(2, 2, cfgRows.length, 1).setNumberFormat('@');
  const linhaAno = cfgRows.findIndex(r => r[0] === 'Ano Letivo');
  if (linhaAno >= 0) cfgSheet.getRange(linhaAno + 2, 2).setNumberFormat('0');
  cfgSheet.getRange(2, 1, cfgRows.length, 3).setValues(cfgRows);

  // 2. Abas de dados: substituição completa pela amostra fictícia.
  substituirAbaAmostra_(ss, 'Professores', amostra.professores);
  substituirAbaAmostra_(ss, 'Disciplinas', amostra.disciplinas);
  substituirAbaAmostra_(ss, 'Turmas', amostra.turmas);
  substituirAbaAmostra_(ss, 'Matriz_Alocação', amostra.matriz);
  substituirAbaAmostra_(ss, 'Períodos', amostra.periodos);
  substituirAbaAmostra_(ss, 'Calendário', amostra.calendario);

  // 3. Formatos de data (mesmos do salvarEstadoPlanilha).
  const perSheet = ss.getSheetByName('Períodos');
  if (amostra.periodos.length > 0) {
    perSheet.getRange(2, 2, amostra.periodos.length, 2).setNumberFormat('yyyy-mm-dd');
  }
  const calSheet = ss.getSheetByName('Calendário');
  if (amostra.calendario.length > 0) {
    calSheet.getRange(2, 1, amostra.calendario.length, 1).setNumberFormat('yyyy-mm-dd');
  }

  return {
    ok: true,
    sanitizado: true,
    instalacaoConcluida: false,
    modoInstalacao: '',
    linkAplicativo: '',
    resumo: {
      professores: amostra.professores.length,
      disciplinas: amostra.disciplinas.length,
      turmas: amostra.turmas.length,
      alocacoes: amostra.matriz.length,
      diasCalendario: amostra.calendario.length,
      periodos: amostra.periodos.length
    },
    verificacao: verificarInstalacao()
  };
}

// Passo 3: chamado pela tela de instalação em HTML do aplicativo ao
// concluir o assistente. Aplica a escolha do ponto de partida nesta cópia:
// 'zero' limpa a amostra (preservando cabeçalhos e turmas fixas) e grava
// Modo = zero; 'amostra' mantém os dados de exemplo e grava Modo = amostra.
// Não marca a instalação como concluída: isso continua sendo papel de
// marcarInstalacaoConcluida(), chamado pelo frontend depois de salvar os
// dados da escola. Repetir a chamada com o mesmo modo é seguro.
function aplicarEscolhaInstalacao(modo) {
  const escolha = normalizarModoInstalacao_(modo);
  if (!escolha) {
    throw new Error('Escolha inválida. Selecione começar do zero ou explorar com dados de amostra.');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (escolha === 'zero') {
    limparDadosInstalacao_(ss);
    invalidarHashesSalvamento_(ss, ['professores', 'disciplinas', 'turmas', 'periodos', 'calendario', 'matriz']);
  }
  setConfigParam_(ss, 'Modo de Instalação', escolha);
  return { ok: true, modoInstalacao: escolha };
}

// Apaga todas as linhas de dados de uma aba, em TODAS as colunas existentes
// (não só nas do cabeçalho conhecido), para nenhum dado real sobreviver em
// coluna extra. Preserva a linha 1 (cabeçalhos).
function limparAbaDados_(sheet, minCols) {
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), minCols || 1);
  if (lastRow >= 2) sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
}

function substituirAbaAmostra_(ss, nome, rows) {
  const sheet = ss.getSheetByName(nome);
  if (!sheet) return;
  const headers = INSTALL_SHEETS_[nome];
  limparAbaDados_(sheet, headers.length);
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }
}

// Amostra fictícia e consistente do modelo distribuível. Tudo aqui é
// inventado e genérico de propósito: nenhum nome de pessoa, escola,
// município, matrícula ou título de calendário real. A matriz só referencia
// professores, disciplinas e turmas desta própria amostra e não tem
// conflito de professor (mesmo dia/horário em turmas diferentes); os
// períodos estão dentro do calendário gerado.
function gerarAmostraFicticia_() {
  const ano = 2026;
  const tz = 'America/Sao_Paulo';

  const config = {
    'Ano Letivo': ano,
    'Nome do Calendário': 'Calendário Letivo ' + ano,
    'ID do Calendário': 'cal_' + ano,
    'Nome da Escola': 'Colégio Estadual Modelo',
    'Subtítulo da Escola': 'Ensino Fundamental e Médio (exemplo)',
    'Endereço': 'Rua Exemplo, 100 - Centro',
    'Município/Estado': 'Sua Cidade/UF',
    'URL Logo Escola': '',
    'Gestor Nome': 'Nome do Gestor (exemplo)',
    'Gestor Cargo': 'Diretor(a) Escolar',
    'Gestor Matrícula': '000.000-0',
    'Vice-Gestor Nome': 'Nome do Vice-Gestor (exemplo)',
    'Vice-Gestor Cargo': 'Vice-Diretor(a)',
    'Vice-Gestor Matrícula': '000.000-0',
    'Coordenação Nome': 'Nome da Coordenação (exemplo)',
    'Coordenação Cargo': 'Coordenador(a) Pedagógico(a)',
    'Coordenação Matrícula': '000.000-0',
    'Secretaria Nome': 'Nome da Secretaria (exemplo)',
    'Secretaria Cargo': 'Secretário(a) Escolar',
    'Secretaria Matrícula': '000.000-0',
    'Link do Aplicativo': '',
    'Instalação Concluída': 'Não',
    'Modo de Instalação': '',
    'ID Base Comum': '',
    'Hashes de Salvamento': ''
  };
  const descricoes = {
    'Ano Letivo': 'Ano do calendário ativo',
    'Nome do Calendário': 'Título exibido no aplicativo e nos relatórios',
    'ID do Calendário': 'Identificador interno do calendário ativo',
    'Link do Aplicativo': 'Endereço /exec do aplicativo implantado nesta cópia',
    'Instalação Concluída': 'Sim depois que a tela de instalação é concluída',
    'Modo de Instalação': 'zero ou amostra, escolhido na tela de instalação',
    'ID Base Comum': 'ID da planilha da Base Comum Escolar (piloto de leitura); vazio no modelo',
    'Hashes de Salvamento': 'Parâmetro interno de velocidade; não editar manualmente'
  };

  const disciplinasNomes = [
    'Língua Portuguesa', 'Matemática', 'Ciências', 'História', 'Geografia',
    'Língua Inglesa', 'Arte', 'Educação Física', 'Ensino Religioso', 'Projeto de Vida'
  ];
  const cores = ['#379f7a', '#78ae62', '#3b82f6', '#8b5cf6', '#ec4899',
                 '#f59e0b', '#06b6d4', '#ef4444', '#84cc16', '#6366f1'];
  const professoresNomes = [
    'Marina Alves (exemplo)', 'Rafael Costa (exemplo)', 'Juliana Prado (exemplo)',
    'Felipe Ramos (exemplo)', 'Camila Duarte (exemplo)', 'Thiago Melo (exemplo)',
    'Beatriz Lins (exemplo)', 'Lucas Ferreira (exemplo)', 'Patrícia Nunes (exemplo)',
    'Bruno Carvalho (exemplo)'
  ];
  const professores = disciplinasNomes.map((disc, i) => [
    'prof_exemplo_' + (i + 1),
    professoresNomes[i],
    cores[i],
    ''
  ]);
  const disciplinas = disciplinasNomes.map((nome, i) => [
    'disc_exemplo_' + (i + 1), nome, 'Anual', ''
  ]);

  const turmasRegulares = [
    ['turma_exemplo_6a', '6º ano A (exemplo)', 'Manhã', 5, 'Não', '', ''],
    ['turma_exemplo_7a', '7º ano A (exemplo)', 'Manhã', 5, 'Não', '', ''],
    ['turma_exemplo_8a', '8º ano A (exemplo)', 'Manhã', 5, 'Não', '', ''],
    ['turma_exemplo_9a', '9º ano A (exemplo)', 'Manhã', 5, 'Não', '', '']
  ];
  const turmas = turmasRegulares.concat(INSTALL_FIXED_TURMAS_);

  // Matriz: cada turma regular tem 5 horários x 5 dias. No mesmo dia/horário,
  // turmas diferentes recebem professores diferentes (deslocamento por
  // turma), então não há conflito. Cada professor leciona a sua disciplina.
  const matriz = [];
  const aulasPorProfessor = {};
  const aulasPorDisciplina = {};
  turmasRegulares.forEach((turma, tIdx) => {
    for (let dia = 1; dia <= 5; dia++) {
      for (let horario = 1; horario <= 5; horario++) {
        const slot = (dia - 1) * 5 + (horario - 1);
        const pIdx = (slot + tIdx) % professores.length;
        matriz.push([
          turma[1],
          DAY_LABEL_BY_INDEX[dia],
          horario,
          professores[pIdx][1],
          disciplinas[pIdx][1],
          '',
          ''
        ]);
        aulasPorProfessor[pIdx] = (aulasPorProfessor[pIdx] || 0) + 1;
        aulasPorDisciplina[pIdx] = (aulasPorDisciplina[pIdx] || 0) + 1;
      }
    }
  });
  professores.forEach((p, i) => { p[3] = aulasPorProfessor[i] || 0; });
  disciplinas.forEach((d, i) => { d[3] = aulasPorDisciplina[i] || 0; });
  turmasRegulares.forEach(t => { t[5] = 25; });

  // Períodos bimestrais de exemplo e calendário 2026 gerado a partir deles:
  // dias úteis dentro dos períodos são letivos, com alguns feriados e
  // sábados letivos equivalentes de exemplo.
  const periodosDef = [
    ['1º Bimestre', '2026-02-09', '2026-04-30'],
    ['2º Bimestre', '2026-05-04', '2026-07-10'],
    ['3º Bimestre', '2026-08-03', '2026-10-02'],
    ['4º Bimestre', '2026-10-05', '2026-12-11']
  ];
  const feriados = {
    '2026-04-03': true, '2026-04-21': true, '2026-05-01': true,
    '2026-06-04': true, '2026-09-07': true, '2026-11-02': true,
    '2026-11-20': true
  };
  const sabadosLetivos = {
    '2026-03-14': 'Segunda-feira',
    '2026-05-16': 'Sexta-feira',
    '2026-08-15': 'Quarta-feira',
    '2026-10-17': 'Terça-feira',
    '2026-11-14': 'Quinta-feira'
  };
  const extras = { '2026-03-20': true, '2026-08-21': true };

  const calendario = [];
  const diasPorPeriodo = periodosDef.map(() => 0);
  const inicio = new Date(ano, 1, 9, 12, 0, 0); // 09/02/2026
  const fim = new Date(ano, 11, 23, 12, 0, 0);   // 23/12/2026
  for (let dt = new Date(inicio); dt <= fim; dt.setDate(dt.getDate() + 1)) {
    const iso = Utilities.formatDate(dt, tz, 'yyyy-MM-dd');
    const dow = dt.getDay();
    let perIdx = -1;
    periodosDef.forEach((per, i) => {
      if (iso >= per[1] && iso <= per[2]) perIdx = i;
    });
    let marcacao = '';
    let equivalencia = '';
    if (sabadosLetivos[iso]) {
      marcacao = 'Sábado Letivo';
      equivalencia = sabadosLetivos[iso];
    } else if (perIdx >= 0 && dow >= 1 && dow <= 5) {
      marcacao = feriados[iso] ? 'Feriado' : 'Letivo';
    } else if (dow >= 1 && dow <= 5) {
      marcacao = 'Recesso';
    }
    if (!marcacao) continue; // domingos e sábados comuns ficam fora
    if ((marcacao === 'Letivo' || marcacao === 'Sábado Letivo') && perIdx >= 0) {
      diasPorPeriodo[perIdx]++;
    }
    calendario.push([
      new Date(dt.getFullYear(), dt.getMonth(), dt.getDate(), 12, 0, 0),
      DAY_LABEL_BY_INDEX[dow].toLowerCase(),
      marcacao,
      equivalencia,
      extras[iso] ? 'Sim' : 'Não',
      perIdx >= 0 ? periodosDef[perIdx][0] : ''
    ]);
  }

  const periodos = periodosDef.map((per, i) => [
    per[0],
    isoToDate_(per[1], tz),
    isoToDate_(per[2], tz),
    diasPorPeriodo[i]
  ]);

  return {
    config: config,
    descricoes: descricoes,
    professores: professores,
    disciplinas: disciplinas,
    turmas: turmas,
    matriz: matriz,
    periodos: periodos,
    calendario: calendario
  };
}

// ================== PASSO 4: PILOTO — EDUPONTO LENDO A BASE COMUM ==================
// Leitura sob clique, com prévia e checkboxes. O EduPonto lê professores,
// disciplinas, turmas e a carga semanal da Base Comum Escolar e importa só o
// que for marcado, gravando SOMENTE nas próprias abas. Nada escreve na base.
// Estudantes e Apoio/NEE não são lidos: o EduPonto não precisa deles.
// A carga semanal da base é conferência, não grade: nenhum horário é
// inventado a partir dela (grade continua sendo montada no EduPonto).

// Aceita o ID puro ou o endereço completo da planilha da base e devolve o ID.
function extrairIdBaseComum_(valor) {
  const texto = textoConfig_(valor);
  if (!texto) {
    throw new Error('Informe o ID da planilha da Base Comum nas Configurações. ' +
      'Abra a planilha da base e copie o endereço da barra do navegador, ou só o trecho entre /d/ e /edit.');
  }
  const m = texto.match(/\/d\/([a-zA-Z0-9_-]+)/);
  const id = m ? m[1] : texto;
  if (!/^[a-zA-Z0-9_-]{10,}$/.test(id)) {
    throw new Error('O ID da Base Comum não parece válido. Confira se colou o endereço ' +
      'completo da planilha da base (docs.google.com/spreadsheets/d/.../edit) ou só o trecho entre /d/ e /edit.');
  }
  return id;
}

// Grava o ID da base (extraído do que foi colado) no parâmetro próprio.
// salvarEstadoPlanilha NÃO grava este parâmetro, pelo mesmo motivo dos três
// parâmetros de instalação: um aplicativo aberto com settings antigos nunca
// desfaz o reset do modelo sanitizado nem ressuscita o ID de outra cópia.
function salvarIdBaseComum(valor) {
  const texto = textoConfig_(valor);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!texto) {
    setConfigParam_(ss, 'ID Base Comum', '');
    return { ok: true, idBaseComum: '' };
  }
  const id = extrairIdBaseComum_(texto);
  setConfigParam_(ss, 'ID Base Comum', id);
  return { ok: true, idBaseComum: id };
}

function normalizarNomeBase_(valor) {
  return String(valor || '')
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .trim().toLowerCase().replace(/\s+/g, ' ');
}

function ativoBase_(status) {
  const s = String(status || '').trim().toUpperCase();
  return s === '' || s === 'ATIVO' || s === 'ATIVA';
}

// Lê uma aba da base como objetos, exigindo os cabeçalhos esperados com o
// nome exato (com underscores). Erro claro se aba ou cabeçalho faltar.
function lerAbaBase_(base, nomeAba, cabecalhosEsperados) {
  const sheet = base.getSheetByName(nomeAba);
  if (!sheet) {
    throw new Error('A planilha indicada não tem a aba "' + nomeAba + '". ' +
      'Confira se o ID é mesmo o da Base Comum Escolar.');
  }
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0]
    .map(h => String(h || '').trim());
  const faltando = cabecalhosEsperados.filter(h => headers.indexOf(h) === -1);
  if (faltando.length > 0) {
    throw new Error('A aba "' + nomeAba + '" da base está sem o(s) cabeçalho(s): ' +
      faltando.join(', ') + '. Confira se a base está atualizada e se o ID aponta para a planilha certa.');
  }
  if (sheet.getLastRow() < 2) return [];
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, lastCol).getValues();
  const linhas = [];
  values.forEach(row => {
    const obj = {};
    let vazia = true;
    headers.forEach((h, i) => {
      if (!h) return;
      obj[h] = row[i] === null || row[i] === undefined ? '' : String(row[i]).trim();
      if (obj[h]) vazia = false;
    });
    if (!vazia) linhas.push(obj);
  });
  return linhas;
}

// Abre a base e lê, só leitura, o que o piloto usa. Devolve também os mapas
// por ID para resolver nomes na carga semanal.
function lerDadosBaseComum_(idBase) {
  let base;
  try {
    base = SpreadsheetApp.openById(idBase);
  } catch (e) {
    throw new Error('Não consegui abrir a planilha da Base Comum com esse ID. ' +
      'Confira o ID nas Configurações e se a conta que implantou o EduPonto tem acesso à base ' +
      '(sendo as duas planilhas suas, o acesso é automático).');
  }

  const configRows = lerAbaBase_(base, 'Configuracao', ['chave', 'valor']);
  const cfg = {};
  configRows.forEach(r => { if (r.chave) cfg[r.chave] = r.valor || ''; });

  const pessoas = lerAbaBase_(base, 'Pessoas',
    ['id_pessoa', 'nome_completo', 'status']);
  const papeis = lerAbaBase_(base, 'Papeis',
    ['id_pessoa', 'papel', 'matricula_funcional', 'status']);
  const disciplinasRows = lerAbaBase_(base, 'Disciplinas',
    ['id_disciplina', 'nome_disciplina', 'status']);
  const turmasRows = lerAbaBase_(base, 'Turmas',
    ['id_turma', 'nome_turma', 'ano_letivo', 'turno', 'status']);
  const matrizRows = lerAbaBase_(base, 'Matriz_Alocacao',
    ['id_turma', 'id_disciplina', 'id_professor', 'aulas_semanais', 'status']);

  const pessoaPorId = {};
  pessoas.forEach(p => { pessoaPorId[p.id_pessoa] = p; });

  // Professores: papéis ativos de professor, pessoa ativa, sem duplicar a
  // mesma pessoa (quem é professor e especialista entra uma vez só).
  const profPorId = {};
  papeis.forEach(p => {
    if (p.papel !== 'PROFESSOR' && p.papel !== 'PROFESSOR_ESPECIALISTA_AEE') return;
    if (!ativoBase_(p.status)) return;
    const pessoa = pessoaPorId[p.id_pessoa];
    if (!pessoa || !ativoBase_(pessoa.status)) return;
    const nome = String(pessoa.nome_completo || '').trim();
    if (!nome) return;
    const atual = profPorId[p.id_pessoa];
    if (!atual) {
      profPorId[p.id_pessoa] = {
        idBase: p.id_pessoa,
        nome: nome,
        matricula: String(p.matricula_funcional || '').trim(),
        detalhe: p.papel === 'PROFESSOR_ESPECIALISTA_AEE'
          ? 'Professor especialista (AEE)' : 'Professor'
      };
    } else if (!atual.matricula && p.matricula_funcional) {
      atual.matricula = String(p.matricula_funcional).trim();
    }
  });
  const professores = Object.keys(profPorId).map(k => profPorId[k])
    .sort((a, b) => a.nome.localeCompare(b.nome, 'pt-BR'));

  const disciplinas = disciplinasRows
    .filter(d => ativoBase_(d.status) && String(d.nome_disciplina || '').trim())
    .map(d => ({
      idBase: d.id_disciplina,
      nome: String(d.nome_disciplina).trim(),
      detalhe: [d.sigla, d.area_conhecimento, d.tipo_disciplina]
        .filter(Boolean).join(' · '),
      tipo: /semestr/i.test(d.tipo_disciplina || '') ? 'Semestral' : 'Anual'
    }))
    .sort((a, b) => a.nome.localeCompare(b.nome, 'pt-BR'));

  const turmas = turmasRows
    .filter(t => ativoBase_(t.status) && String(t.nome_turma || '').trim())
    .map(t => ({
      idBase: t.id_turma,
      nome: String(t.nome_turma).trim(),
      detalhe: [t.ano_letivo, t.turno, t.etapa].filter(Boolean).join(' · '),
      turno: String(t.turno || '').trim(),
      horariosPorDia: parseInt(t.horarios_por_dia, 10) || 5
    }))
    .sort((a, b) => a.nome.localeCompare(b.nome, 'pt-BR'));

  const discPorId = {};
  disciplinas.forEach(d => { discPorId[d.idBase] = d; });
  const turmaPorId = {};
  turmas.forEach(t => { turmaPorId[t.idBase] = t; });

  const carga = matrizRows
    .filter(a => ativoBase_(a.status))
    .map(a => ({
      turma: turmaPorId[a.id_turma] ? turmaPorId[a.id_turma].nome : a.id_turma,
      disciplina: discPorId[a.id_disciplina] ? discPorId[a.id_disciplina].nome : a.id_disciplina,
      professor: profPorId[a.id_professor] ? profPorId[a.id_professor].nome : a.id_professor,
      aulasSemanais: parseFloat(String(a.aulas_semanais).replace(',', '.')) || 0
    }))
    .sort((a, b) => a.turma.localeCompare(b.turma, 'pt-BR') ||
      a.disciplina.localeCompare(b.disciplina, 'pt-BR'));

  // Passo 6: configuração da escola e responsáveis. Os responsáveis são
  // pessoas da base (id_* na Configuracao); a matrícula funcional vem de
  // qualquer papel ativo da pessoa, preferindo o papel correspondente.
  const matriculaDaPessoa = (idPessoa, papeisPreferidos) => {
    let reserva = '';
    for (let i = 0; i < papeis.length; i++) {
      const p = papeis[i];
      if (p.id_pessoa !== idPessoa || !ativoBase_(p.status)) continue;
      const mat = textoConfig_(p.matricula_funcional);
      if (!mat) continue;
      if (papeisPreferidos.indexOf(p.papel) !== -1) return mat;
      if (!reserva) reserva = mat;
    }
    return reserva;
  };
  const responsavel = (idPessoa, papeisPreferidos) => {
    const id = textoConfig_(idPessoa);
    if (!id) return { nome: '', matricula: '' };
    const pessoa = pessoaPorId[id];
    if (!pessoa) return { nome: '', matricula: '', idNaoEncontrado: id };
    return {
      nome: textoConfig_(pessoa.nome_completo),
      matricula: matriculaDaPessoa(id, papeisPreferidos)
    };
  };

  return {
    config: {
      escola: textoConfig_(cfg.nome_escola),
      subtitulo: textoConfig_(cfg.subtitulo_escola),
      endereco: textoConfig_(cfg.endereco),
      municipioEstado: [textoConfig_(cfg.municipio), textoConfig_(cfg.uf)].filter(Boolean).join('/'),
      anoLetivo: textoConfig_(cfg.ano_letivo_ativo),
      logoBruto: textoConfig_(cfg.logo_timbre),
      gestor: responsavel(cfg.id_gestor, ['GESTAO']),
      vice: responsavel(cfg.id_vice_gestor, ['GESTAO']),
      coordenacao: responsavel(cfg.id_coordenacao, ['COORDENACAO']),
      secretaria: responsavel(cfg.id_secretaria, ['SECRETARIA'])
    },
    professores: professores,
    disciplinas: disciplinas,
    turmas: turmas,
    carga: carga
  };
}

// Classifica itens da base contra o que já existe no EduPonto: casamento por
// ID gravado (id da base ou matrícula, no caso de professor) ou por nome
// normalizado (sem acento, sem caixa). Nada é apagado: o que só existe no
// EduPonto volta listado à parte.
function classificarPreviaBase_(itensBase, existentes, chavesExistente) {
  const porChave = {};
  existentes.forEach(e => {
    chavesExistente(e).forEach(k => { if (k) porChave[k] = e; });
  });
  const casados = {};
  const itens = itensBase.map(item => {
    const chaves = ['id:' + item.idBase, 'nome:' + normalizarNomeBase_(item.nome)];
    if (item.matricula) chaves.push('id:' + item.matricula);
    let existente = null;
    for (let i = 0; i < chaves.length; i++) {
      if (porChave[chaves[i]]) { existente = porChave[chaves[i]]; break; }
    }
    if (existente) casados[existente.nome] = true;
    return {
      idBase: item.idBase,
      nome: item.nome,
      detalhe: item.detalhe || '',
      matricula: item.matricula || '',
      situacao: existente ? 'existente' : 'novo',
      existenteNome: existente ? existente.nome : ''
    };
  });
  const soNoEduPonto = existentes
    .filter(e => !casados[e.nome])
    .map(e => e.nome);
  return { itens: itens, soNoEduPonto: soNoEduPonto };
}


// Passo 6: o EduPonto usa o logo como endereço de imagem (URL http/https ou
// imagem incorporada data:image, que é o que o envio de arquivo nas
// Configurações gera). A base guarda logo_timbre em formato definido pelo
// portal, ainda não fechado: aceitamos URL, data:image e link/ID de arquivo
// do Drive (convertido para a miniatura pública do Drive). Qualquer outro
// formato é marcado incompatível e NÃO é importado, para não quebrar o
// timbre dos relatórios.
function normalizarLogoBase_(valor) {
  const texto = textoConfig_(valor);
  if (!texto) return { logo: '', compativel: true, aviso: '' };
  if (/^data:image\//i.test(texto)) return { logo: texto, compativel: true, aviso: '' };
  const drive = texto.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:export=\w+&)?id=)([a-zA-Z0-9_-]+)/);
  if (drive) {
    return {
      logo: 'https://drive.google.com/thumbnail?id=' + drive[1] + '&sz=w400',
      compativel: true,
      aviso: 'Logo convertido do link do Drive para endereço de imagem. Confira se ele aparece no timbre; o arquivo precisa estar compartilhado para leitura.'
    };
  }
  if (/^https?:\/\/\S+$/i.test(texto)) return { logo: texto, compativel: true, aviso: '' };
  return {
    logo: '',
    compativel: false,
    aviso: 'O logo guardado na base não é um endereço de imagem (URL, data:image ou link do Drive), então ele não será importado. Cole uma URL de imagem no logo_timbre da base ou envie o arquivo nas Configurações do EduPonto.'
  };
}

// Itens da seção "Configuração da escola" da prévia: valor da base × valor
// atual no EduPonto. Item vazio na base nunca apaga o do EduPonto; item
// igual vem desmarcado; item diferente vem marcado, visível para desmarcar.
function itensConfiguracaoEscola_(base, cfgMap) {
  const atual = chave => textoConfig_(cfgMap[chave]);
  const logo = normalizarLogoBase_(base.config.logoBruto);
  const item = (chave, rotulo, valorBase, valorAtual, extra) => {
    const vb = textoConfig_(valorBase);
    const va = textoConfig_(valorAtual);
    let situacao = 'diferente';
    if (!vb) situacao = 'vazio_base';
    else if (normalizarNomeBase_(vb) === normalizarNomeBase_(va)) situacao = 'igual';
    return Object.assign({
      chave: chave, rotulo: rotulo, valorBase: vb, valorAtual: va,
      situacao: situacao, importavel: situacao === 'diferente', aviso: ''
    }, extra || {});
  };
  const responsavelItem = (chave, rotulo, resp, paramNome, paramCargo, paramMatricula, cargoPadrao) => {
    const nomeBase = textoConfig_(resp && resp.nome);
    const matBase = textoConfig_(resp && resp.matricula);
    const valorBase = nomeBase ? nomeBase + (matBase ? ' · matrícula ' + matBase : '') : '';
    const nomeAtual = atual(paramNome);
    const matAtual = atual(paramMatricula);
    const valorAtual = nomeAtual ? nomeAtual + (matAtual ? ' · matrícula ' + matAtual : '') : '';
    const it = item(chave, rotulo, valorBase, valorAtual);
    // Igual quando o nome bate e a matrícula da base está vazia (preserva a
    // atual) ou também bate — senão o item nunca sairia da prévia.
    if (nomeBase && normalizarNomeBase_(nomeBase) === normalizarNomeBase_(nomeAtual) &&
        (!matBase || matBase === matAtual)) {
      it.situacao = 'igual';
      it.importavel = false;
    }
    it.nomeBase = nomeBase;
    it.matriculaBase = matBase;
    it.cargoPadrao = cargoPadrao;
    if (resp && resp.idNaoEncontrado) {
      it.situacao = 'vazio_base';
      it.importavel = false;
      it.aviso = 'A base aponta um responsável que não está em Pessoas; confira o cadastro no portal.';
    }
    return it;
  };

  const itens = [
    item('escolaNome', 'Nome da escola', base.config.escola, atual('Nome da Escola')),
    item('escolaSubtitulo', 'Subtítulo', base.config.subtitulo, atual('Subtítulo da Escola')),
    item('escolaEndereco', 'Endereço', base.config.endereco, atual('Endereço')),
    item('escolaMunicipioEstado', 'Município/UF', base.config.municipioEstado, atual('Município/Estado')),
    item('escolaLogo', 'Logo do timbre', logo.logo, atual('URL Logo Escola')),
    responsavelItem('gestor', 'Gestor(a)', base.config.gestor,
      'Gestor Nome', 'Gestor Cargo', 'Gestor Matrícula', 'Gestor'),
    responsavelItem('vice', 'Vice-gestor(a)', base.config.vice,
      'Vice-Gestor Nome', 'Vice-Gestor Cargo', 'Vice-Gestor Matrícula', 'Vice-Gestor'),
    responsavelItem('coordenacao', 'Coordenação', base.config.coordenacao,
      'Coordenação Nome', 'Coordenação Cargo', 'Coordenação Matrícula', 'Coordenação'),
    responsavelItem('secretaria', 'Secretaria', base.config.secretaria,
      'Secretaria Nome', 'Secretaria Cargo', 'Secretaria Matrícula', 'Secretaria')
  ];

  const itemLogo = itens[4];
  if (!logo.compativel) {
    itemLogo.situacao = 'incompativel';
    itemLogo.importavel = false;
    itemLogo.valorBase = '';
    itemLogo.aviso = logo.aviso;
  } else if (logo.aviso) {
    itemLogo.aviso = logo.aviso;
  }
  // Logo muito longo (data:image) não cabe na leitura da prévia: mostra resumo.
  ['valorBase', 'valorAtual'].forEach(campo => {
    if (itemLogo[campo].length > 90) {
      itemLogo[campo] = itemLogo[campo].slice(0, 60) + '… (imagem incorporada)';
    }
  });

  // Ano letivo é informativo nesta etapa: ele anda junto com o calendário
  // ativo do EduPonto, então não é trocado pela importação de configuração.
  const ano = item('anoLetivo', 'Ano letivo', base.config.anoLetivo, atual('Ano Letivo'));
  ano.importavel = false;
  ano.aviso = 'Informativo: o ano anda junto com o calendário ativo do EduPonto e não é trocado aqui.';
  itens.push(ano);

  return itens;
}

function lerBaseComum() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgMap = readConfigMap_(ss);
  const idBase = extrairIdBaseComum_(cfgMap['ID Base Comum']);
  const base = lerDadosBaseComum_(idBase);

  const profExistentes = readSheetRows_(ss, 'Professores')
    .filter(r => String(r['Nome do Professor'] || '').trim())
    .map(r => ({ id: String(r['ID'] || '').trim(), nome: String(r['Nome do Professor']).trim() }));
  const discExistentes = readSheetRows_(ss, 'Disciplinas')
    .filter(r => String(r['Nome da Disciplina'] || '').trim())
    .map(r => ({ id: String(r['ID'] || '').trim(), nome: String(r['Nome da Disciplina']).trim() }));
  const turmaExistentes = readSheetRows_(ss, 'Turmas')
    .filter(r => String(r['Nome da Turma'] || '').trim() &&
      String(r['Fixa (Sistema)'] || '').trim().toLowerCase() !== 'sim')
    .map(r => ({ id: String(r['ID'] || '').trim(), nome: String(r['Nome da Turma']).trim() }));

  const chaves = e => ['id:' + e.id, 'nome:' + normalizarNomeBase_(e.nome)];

  // Conferência: totais da carga da base e contagem de aulas já lançadas na
  // grade atual do EduPonto, lado a lado por turma e por professor.
  const gradePorTurma = {};
  const gradePorProfessor = {};
  readSheetRows_(ss, 'Matriz_Alocação').forEach(r => {
    const turma = normalizarNomeBase_(r['Turma']);
    const prof = normalizarNomeBase_(r['Professor']);
    if (turma) gradePorTurma[turma] = (gradePorTurma[turma] || 0) + 1;
    if (prof) gradePorProfessor[prof] = (gradePorProfessor[prof] || 0) + 1;
  });
  const somarCarga = (campo, grade) => {
    const totais = {};
    base.carga.forEach(a => {
      const nome = a[campo];
      totais[nome] = (totais[nome] || 0) + a.aulasSemanais;
    });
    return Object.keys(totais).sort((a, b) => a.localeCompare(b, 'pt-BR')).map(nome => {
      const naGrade = grade[normalizarNomeBase_(nome)] || 0;
      return {
        nome: nome,
        aulasBase: totais[nome],
        aulasGrade: naGrade,
        diferenca: naGrade - totais[nome]
      };
    });
  };

  return {
    ok: true,
    idBaseComum: idBase,
    config: base.config,
    configuracaoEscola: itensConfiguracaoEscola_(base, cfgMap),
    professores: classificarPreviaBase_(base.professores, profExistentes, chaves),
    disciplinas: classificarPreviaBase_(base.disciplinas, discExistentes, chaves),
    turmas: classificarPreviaBase_(base.turmas, turmaExistentes, chaves),
    carga: {
      alocacoes: base.carga,
      totalAulas: base.carga.reduce((s, a) => s + a.aulasSemanais, 0),
      porTurma: somarCarga('turma', gradePorTurma),
      porProfessor: somarCarga('professor', gradePorProfessor)
    }
  };
}

// Acrescenta linhas depois da última linha com nome preenchido na coluna B,
// sem tocar nas linhas existentes nem nas colunas de fórmula à direita.
function acrescentarLinhasEduPonto_(sheet, rows) {
  if (!sheet || rows.length === 0) return;
  const lastRow = sheet.getLastRow();
  let destino = 2;
  if (lastRow >= 2) {
    const nomes = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
    for (let i = nomes.length - 1; i >= 0; i--) {
      if (String(nomes[i][0] || '').trim()) { destino = i + 3; break; }
    }
  }
  sheet.getRange(destino, 1, rows.length, rows[0].length).setValues(rows);
}

const CORES_PROFESSOR_BASE_ = ['#379f7a', '#78ae62', '#2c7a5e', '#5b8e7d', '#8a9a5b', '#4f772d'];

// Importa somente os itens marcados na prévia, relendo a base e revalidando
// o casamento na hora de gravar: o que já existe (por ID, matrícula ou nome)
// é pulado, então reler e reimportar não duplica. Grava só nas abas do
// EduPonto; a base comum não recebe escrita nenhuma.
function importarBaseComum(selecao) {
  const sel = selecao || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgMap = readConfigMap_(ss);
  const idBase = extrairIdBaseComum_(cfgMap['ID Base Comum']);
  const base = lerDadosBaseComum_(idBase);

  const marcados = campo => {
    const s = {};
    (Array.isArray(sel[campo]) ? sel[campo] : []).forEach(id => { s[String(id)] = true; });
    return s;
  };

  const resultado = {
    professores: { importados: 0, pulados: 0 },
    disciplinas: { importados: 0, pulados: 0 },
    turmas: { importados: 0, pulados: 0 },
    configuracao: { importados: 0, pulados: 0 }
  };

  // Passo 6: configuração da escola — só os itens marcados, relendo a base e
  // revalidando: item vazio na base, igual ao atual ou incompatível não
  // grava nada. Responsável preserva o cargo já preenchido no EduPonto e só
  // sobrescreve matrícula se a base tiver uma.
  {
    const quer = marcados('configuracao');
    const itens = itensConfiguracaoEscola_(base, cfgMap);
    const PARAMS = {
      escolaNome: 'Nome da Escola',
      escolaSubtitulo: 'Subtítulo da Escola',
      escolaEndereco: 'Endereço',
      escolaMunicipioEstado: 'Município/Estado',
      escolaLogo: 'URL Logo Escola'
    };
    const RESP = {
      gestor: ['Gestor Nome', 'Gestor Cargo', 'Gestor Matrícula'],
      vice: ['Vice-Gestor Nome', 'Vice-Gestor Cargo', 'Vice-Gestor Matrícula'],
      coordenacao: ['Coordenação Nome', 'Coordenação Cargo', 'Coordenação Matrícula'],
      secretaria: ['Secretaria Nome', 'Secretaria Cargo', 'Secretaria Matrícula']
    };
    itens.forEach(it => {
      if (!quer[it.chave]) return;
      if (!it.importavel) { resultado.configuracao.pulados++; return; }
      if (PARAMS[it.chave]) {
        const valor = it.chave === 'escolaLogo'
          ? normalizarLogoBase_(base.config.logoBruto).logo
          : it.valorBase;
        if (!valor) { resultado.configuracao.pulados++; return; }
        setConfigParam_(ss, PARAMS[it.chave], valor);
        resultado.configuracao.importados++;
      } else if (RESP[it.chave]) {
        const params = RESP[it.chave];
        setConfigParam_(ss, params[0], it.nomeBase);
        if (!textoConfig_(cfgMap[params[1]])) {
          setConfigParam_(ss, params[1], it.cargoPadrao);
        }
        if (it.matriculaBase) setConfigParam_(ss, params[2], it.matriculaBase);
        resultado.configuracao.importados++;
      }
    });
    if (resultado.configuracao.importados > 0) {
      invalidarHashesSalvamento_(ss, ['configuracoes']);
    }
  }

  // Professores
  {
    const quer = marcados('professores');
    const existentes = readSheetRows_(ss, 'Professores')
      .filter(r => String(r['Nome do Professor'] || '').trim());
    const chaves = {};
    existentes.forEach(r => {
      chaves['id:' + String(r['ID'] || '').trim()] = true;
      chaves['nome:' + normalizarNomeBase_(r['Nome do Professor'])] = true;
    });
    const novos = [];
    base.professores.forEach((p, i) => {
      if (!quer[p.idBase]) return;
      if (chaves['id:' + p.idBase] || (p.matricula && chaves['id:' + p.matricula]) ||
          chaves['nome:' + normalizarNomeBase_(p.nome)]) {
        resultado.professores.pulados++;
        return;
      }
      novos.push([p.idBase, p.nome,
        CORES_PROFESSOR_BASE_[(existentes.length + novos.length) % CORES_PROFESSOR_BASE_.length], '']);
      chaves['id:' + p.idBase] = true;
      chaves['nome:' + normalizarNomeBase_(p.nome)] = true;
    });
    acrescentarLinhasEduPonto_(ss.getSheetByName('Professores'), novos);
    resultado.professores.importados = novos.length;
  }

  // Disciplinas
  {
    const quer = marcados('disciplinas');
    const existentes = readSheetRows_(ss, 'Disciplinas')
      .filter(r => String(r['Nome da Disciplina'] || '').trim());
    const chaves = {};
    existentes.forEach(r => {
      chaves['id:' + String(r['ID'] || '').trim()] = true;
      chaves['nome:' + normalizarNomeBase_(r['Nome da Disciplina'])] = true;
    });
    const novos = [];
    base.disciplinas.forEach(d => {
      if (!quer[d.idBase]) return;
      if (chaves['id:' + d.idBase] || chaves['nome:' + normalizarNomeBase_(d.nome)]) {
        resultado.disciplinas.pulados++;
        return;
      }
      novos.push([d.idBase, d.nome, d.tipo || 'Anual', '']);
      chaves['id:' + d.idBase] = true;
      chaves['nome:' + normalizarNomeBase_(d.nome)] = true;
    });
    acrescentarLinhasEduPonto_(ss.getSheetByName('Disciplinas'), novos);
    resultado.disciplinas.importados = novos.length;
  }

  // Turmas (as fixas de sistema não entram nem são tocadas)
  {
    const quer = marcados('turmas');
    const existentes = readSheetRows_(ss, 'Turmas')
      .filter(r => String(r['Nome da Turma'] || '').trim());
    const chaves = {};
    existentes.forEach(r => {
      chaves['id:' + String(r['ID'] || '').trim()] = true;
      chaves['nome:' + normalizarNomeBase_(r['Nome da Turma'])] = true;
    });
    const novos = [];
    base.turmas.forEach(t => {
      if (!quer[t.idBase]) return;
      if (chaves['id:' + t.idBase] || chaves['nome:' + normalizarNomeBase_(t.nome)]) {
        resultado.turmas.pulados++;
        return;
      }
      const turno = t.turno
        ? t.turno.charAt(0).toUpperCase() + t.turno.slice(1).toLowerCase()
        : 'Manhã';
      novos.push([t.idBase, t.nome, turno, t.horariosPorDia || 5, 'Não', '', '']);
      chaves['id:' + t.idBase] = true;
      chaves['nome:' + normalizarNomeBase_(t.nome)] = true;
    });
    acrescentarLinhasEduPonto_(ss.getSheetByName('Turmas'), novos);
    resultado.turmas.importados = novos.length;
  }

  // As abas importadas mudaram por fora do salvamento normal: invalida os
  // hashes delas para o próximo salvamento regravá-las (as demais seções,
  // como calendário e matriz, continuam podendo ser puladas).
  invalidarHashesSalvamento_(ss, ['professores', 'disciplinas', 'turmas']);

  return { ok: true, resultado: resultado };
}

function salvarLinkAplicativo(url) {
  const link = String(url || '').trim();
  const valido = /^https:\/\/script\.google\.com\/(a\/macros\/[^\/]+\/)?s\/[^\/]+\/exec(\?.*)?$/.test(link);
  if (!valido) {
    throw new Error('Link inválido. Cole o endereço do aplicativo implantado, que começa com https://script.google.com/ e termina em /exec.');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  setConfigParam_(ss, 'Link do Aplicativo', link);
  return { ok: true, linkAplicativo: link };
}

function marcarInstalacaoConcluida() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  setConfigParam_(ss, 'Instalação Concluída', 'Sim');
  return { ok: true, instalacaoConcluida: true };
}

function setConfigParam_(ss, chave, valor) {
  let sheet = ss.getSheetByName('Configurações');
  if (!sheet) {
    sheet = ss.insertSheet('Configurações');
    sheet.getRange(1, 1, 1, 3).setValues([INSTALL_SHEETS_['Configurações']]);
  }
  // Ajuste 1 do passo 7: parâmetro de texto é gravado com formato de texto
  // ('@') ANTES do valor, para "2026.1", matrícula, ID e afins nunca serem
  // convertidos em data/número pelo Sheets. Ano Letivo segue numérico.
  const gravarValor = (linha) => {
    const celula = sheet.getRange(linha, 2);
    if (chave === 'Ano Letivo') {
      celula.setNumberFormat('0');
      celula.setValue(anoConfig_(valor));
    } else {
      celula.setNumberFormat('@');
      celula.setValue(textoConfig_(valor));
    }
  };
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim() === chave) {
        gravarValor(i + 2);
        return;
      }
    }
  }
  const novaLinha = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(novaLinha, 1).setValue(chave);
  gravarValor(novaLinha);
  sheet.getRange(novaLinha, 3).setValue('');
}

function installSidebarHtml_(ss) {
  // Estado inicial lido dos parâmetros (só leitura, nada é alterado) para
  // decidir a primeira tela: cópia ainda não instalada abre no aviso curto,
  // antes de qualquer verificação ou preparação. Passo 3: a escolha do
  // ponto de partida e os dados da escola acontecem na tela de instalação
  // em HTML do aplicativo — a sidebar é só bastidor.
  const cfgMap = readConfigMap_(ss);
  const estadoInicial = {
    instalacaoConcluida: textoConfig_(cfgMap['Instalação Concluída']).toLowerCase() === 'sim',
    modoInstalacao: normalizarModoInstalacao_(cfgMap['Modo de Instalação']),
    linkAplicativo: textoConfig_(cfgMap['Link do Aplicativo'])
  };
  const estadoJson = JSON.stringify(estadoInicial).replace(/</g, '\\u003c');
  return `<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<base target="_top">
<style>
  body { font-family: Arial, sans-serif; margin: 16px; color: #1e293b; font-size: 14px; line-height: 1.45; }
  h2 { color: #4338ca; font-size: 18px; margin: 0 0 4px; }
  h3 { color: #4338ca; font-size: 15px; margin: 20px 0 6px; }
  p { margin: 6px 0; }
  button { border: 0; border-radius: 8px; padding: 9px 14px; font-weight: bold; cursor: pointer; margin: 6px 6px 6px 0; }
  button:disabled { opacity: .55; cursor: wait; }
  .principal { background: #379f7a; color: #fff; }
  .secundario { background: #e0e7ff; color: #3730a3; }
  .item { padding: 3px 0; }
  .ok { color: #15803d; }
  .falta { color: #b91c1c; }
  .aviso { background: #fef3c7; border: 1px solid #f59e0b; border-radius: 8px; padding: 8px 10px; }
  .status { min-height: 20px; font-weight: bold; }
  input[type=text] { width: 100%; box-sizing: border-box; padding: 8px; border: 1px solid #cbd5e1; border-radius: 8px; }
  ol { padding-left: 20px; }
  .rever { font-size: 12px; color: #4338ca; text-decoration: underline; cursor: pointer; }
</style>
</head>
<body>
  <div id="telaAviso" style="display:none">
    <h2>Antes de instalar o EduPonto</h2>
    <p>Leia com calma: são poucos minutos e você só faz isso uma vez, nesta
    cópia. Aqui na planilha ficam só os bastidores; a instalação de verdade
    acontece numa <b>tela própria do EduPonto</b>, no navegador. O caminho
    completo é este, nesta ordem:</p>
    <ol>
      <li><b>Verificar e preparar a estrutura</b> — aqui neste assistente,
      conferir abas, cabeçalhos e parâmetros e criar o que faltar.</li>
      <li><b>Implantar como Aplicativo da Web</b> — é o que gera o endereço do
      seu EduPonto.</li>
      <li><b>Autorizar no Google</b> — o Google pede autorização uma única vez;
      isso é normal e é a garantia de que a cópia é sua. Esse clique é do
      dono da conta, por exigência do Google.</li>
      <li><b>Abrir o aplicativo e concluir na tela de instalação</b> — lá você
      lê o aviso, escolhe começar do zero ou explorar com dados de amostra e
      informa os dados da sua escola.</li>
    </ol>
    <p class="aviso"><b>Importante:</b> esta cópia é sua, fica no seu Google
    Drive, e os dados dela são só da sua escola. O link do aplicativo deve ser
    compartilhado <b>só com quem vai usar o sistema</b>, porque o EduPonto não
    tem login próprio — quem tem o link, acessa.</p>
    <button class="principal" id="btnComecar" onclick="comecarInstalacao()">Li e entendi, começar</button>
  </div>

  <div id="telaAssistente" style="display:none">
    <h2>Assistente de instalação</h2>
    <p>Este assistente prepara a sua cópia do EduPonto nesta planilha. Siga os passos na ordem.
    <span class="rever" onclick="mostrarAviso()">Rever passo a passo</span></p>
    <p class="status" id="status"></p>

    <h3>1. Verificar a planilha</h3>
    <p>Confira se as abas, os cabeçalhos e os parâmetros de configuração estão no lugar.</p>
    <button class="secundario" id="btnVerificar" onclick="verificar()">Verificar instalação</button>
    <div id="resultado"></div>

    <h3>2. Preparar a estrutura</h3>
    <p>Cria abas, cabeçalhos e parâmetros que faltarem, <b>sem apagar dados</b>.
    A escolha entre começar do zero ou explorar com dados de amostra e os
    dados da escola são feitos depois, na <b>tela de instalação do
    aplicativo</b> — não aqui na planilha.</p>
    <button class="principal" id="btnPreparar" onclick="preparar()">Preparar estrutura</button>

    <h3>3. Implantar o aplicativo</h3>
    <ol>
      <li>Nesta planilha, abra <b>Extensões → Apps Script</b>.</li>
      <li>Clique em <b>Implantar → Nova implantação</b>.</li>
      <li>Escolha o tipo <b>Aplicativo da Web</b>.</li>
      <li>Em "Executar como", escolha <b>você mesmo</b>; em acesso, escolha quem poderá abrir (só você, sua escola/domínio ou qualquer pessoa com o link).</li>
      <li>Clique em <b>Implantar</b> e autorize o acesso quando o Google pedir (uma única vez, é normal).</li>
      <li>Copie o endereço do aplicativo gerado (termina em <b>/exec</b>).</li>
    </ol>

    <h3>4. Guardar o link do seu EduPonto</h3>
    <p>Cole aqui o endereço copiado no passo anterior e salve. Ele fica guardado nesta planilha.</p>
    <input type="text" id="link" placeholder="https://script.google.com/macros/s/.../exec">
    <br>
    <button class="principal" id="btnSalvarLink" onclick="salvarLink()">Salvar link</button>
    <button class="secundario" id="btnAbrir" onclick="abrirApp()" style="display:none">Abrir meu EduPonto</button>

    <h3>Para quem distribui o EduPonto</h3>
    <p class="aviso"><b>Sigilo:</b> se esta planilha tem dados reais da sua
    escola, <b>não compartilhe o link dela antes de sanitizar</b> — quem
    copiar leva os dados junto. O botão abaixo <b>substitui todos os dados
    por uma amostra fictícia</b> (escola modelo, calendário genérico,
    professores, turmas e matriz de exemplo, nenhum nome ou matrícula real)
    e volta a instalação ao estado inicial. <b>Não tem volta:</b> faça antes
    uma cópia de segurança da planilha com os dados reais. Só depois de
    sanitizar e conferir as abas, compartilhe o link de cópia
    (<b>/copy</b>).</p>
    <button class="secundario" id="btnModelo" onclick="prepararModelo()">Preparar modelo para distribuição (sanitizar)</button>
    <div id="resultadoModelo"></div>
  </div>

<script>
  var estado = ${estadoJson};
  var linkSalvo = estado.linkAplicativo || '';
  function setStatus(msg, erro) {
    var el = document.getElementById('status');
    el.textContent = msg || '';
    el.style.color = erro ? '#b91c1c' : '#15803d';
  }
  function travar(t) {
    ['btnVerificar','btnPreparar','btnSalvarLink','btnAbrir','btnModelo'].forEach(function(id) {
      document.getElementById(id).disabled = !!t;
    });
  }
  function mostrarAviso() {
    document.getElementById('telaAviso').style.display = '';
    document.getElementById('telaAssistente').style.display = 'none';
  }
  function mostrarAssistente() {
    document.getElementById('telaAviso').style.display = 'none';
    document.getElementById('telaAssistente').style.display = '';
  }
  function comecarInstalacao() {
    mostrarAssistente();
    verificar();
  }


  function render(resultado) {
    estado.instalacaoConcluida = !!resultado.instalacaoConcluida;
    estado.modoInstalacao = resultado.modoInstalacao || '';
    var html = '';
    function linha(item) {
      return '<div class="item ' + (item.ok ? 'ok' : 'falta') + '">' +
        (item.ok ? '✓ ' : '✗ ') + item.rotulo +
        (item.ok ? '' : ' — ' + item.detalhe) + '</div>';
    }
    (resultado.itens || []).forEach(function(i) { html += linha(i); });
    (resultado.parametros || []).forEach(function(i) { html += linha(i); });
    html += '<p><b>' + (resultado.ok
      ? 'Tudo certo por aqui. Siga para a implantação (passo 3).'
      : 'Faltam itens acima. Clique em "Preparar estrutura" (passo 2).') + '</b></p>';
    document.getElementById('resultado').innerHTML = html;
    if (resultado.linkAplicativo) {
      linkSalvo = resultado.linkAplicativo;
      document.getElementById('link').value = linkSalvo;
      document.getElementById('btnAbrir').style.display = '';
    }
  }
  function verificar() {
    travar(true); setStatus('Verificando...');
    google.script.run
      .withSuccessHandler(function(r) { travar(false); setStatus('Verificação concluída.'); render(r); })
      .withFailureHandler(function(e) { travar(false); setStatus('Erro ao verificar: ' + e.message, true); })
      .verificarInstalacao();
  }
  function preparar() {
    travar(true); setStatus('Preparando estrutura...');
    google.script.run
      .withSuccessHandler(function(r) { travar(false); setStatus('Estrutura preparada. Siga para a implantação (passo 3).'); render(r); })
      .withFailureHandler(function(e) { travar(false); setStatus('Erro ao preparar: ' + e.message, true); })
      .prepararInstalacao({});
  }
  function salvarLink() {
    var url = document.getElementById('link').value;
    travar(true); setStatus('Salvando link...');
    google.script.run
      .withSuccessHandler(function(r) {
        travar(false);
        linkSalvo = r.linkAplicativo;
        document.getElementById('btnAbrir').style.display = '';
        setStatus('Link salvo. Agora abra o seu EduPonto e conclua a instalação na tela do aplicativo.');
      })
      .withFailureHandler(function(e) { travar(false); setStatus(e.message, true); })
      .salvarLinkAplicativo(url);
  }
  function prepararModelo() {
    var aviso = 'SANITIZAR esta planilha para distribuição?\\n\\n' +
      'Antes de continuar, faça uma CÓPIA DE SEGURANÇA da planilha com os ' +
      'dados reais. Esta ação NÃO TEM VOLTA.\\n\\n' +
      'O que acontece: Configurações, Professores, Disciplinas, Turmas, ' +
      'Matriz, Calendário e Períodos são SUBSTITUÍDOS por uma amostra ' +
      'fictícia (escola modelo, calendário genérico, nomes e matrículas de ' +
      'exemplo). Nenhum dado real deve restar nessas abas. A instalação ' +
      'volta ao estado inicial e o link do aplicativo é apagado.\\n\\n' +
      'Só depois de sanitizar e conferir as abas é que você deve ' +
      'compartilhar o link de cópia (/copy). Continuar?';
    if (!confirm(aviso)) return;
    if (!confirm('Confirmação final: você já fez a cópia de segurança dos dados reais e quer substituir os dados desta planilha pela amostra fictícia?')) return;
    travar(true); setStatus('Sanitizando o modelo...');
    google.script.run
      .withSuccessHandler(function(r) {
        travar(false);
        estado.instalacaoConcluida = false;
        estado.modoInstalacao = '';
        linkSalvo = '';
        document.getElementById('link').value = '';
        document.getElementById('btnAbrir').style.display = 'none';
        setStatus('Modelo sanitizado e pronto para distribuição.');
        var resumo = (r && r.resumo) ? (' Amostra gerada: ' + r.resumo.professores +
          ' professores, ' + r.resumo.disciplinas + ' disciplinas, ' +
          r.resumo.turmas + ' turmas, ' + r.resumo.alocacoes + ' alocações e ' +
          r.resumo.diasCalendario + ' dias de calendário.') : '';
        document.getElementById('resultadoModelo').innerHTML =
          '<p class="aviso"><b>Modelo sanitizado.</b>' + resumo + ' Confira as ' +
          'abas Configurações, Professores, Disciplinas, Turmas, ' +
          'Matriz_Alocação, Calendário e Períodos para garantir que não ' +
          'restou nenhum dado real (confira também a aba Dashboard, que não ' +
          'é alterada). Só então compartilhe o link de cópia desta planilha ' +
          '(o endereço terminado em <b>/copy</b>). Cada novo usuário faz a ' +
          'própria cópia, prepara a estrutura aqui, implanta e conclui a ' +
          'instalação na tela do aplicativo.</p>';
        if (r && r.verificacao) render(r.verificacao);
      })
      .withFailureHandler(function(e) { travar(false); setStatus('Erro ao sanitizar o modelo: ' + e.message, true); })
      .prepararModeloDistribuicao();
  }
  function abrirApp() {
    if (linkSalvo) window.open(linkSalvo, '_blank');
  }
  // Primeira tela: aviso curto se ainda não instalou; senão, direto no
  // assistente (com "Rever passo a passo" para voltar ao aviso).
  if (linkSalvo) {
    document.getElementById('link').value = linkSalvo;
    document.getElementById('btnAbrir').style.display = '';
  }
  if (!estado.instalacaoConcluida) {
    mostrarAviso();
  } else {
    mostrarAssistente();
    verificar();
  }
</script>
</body>
</html>`;
}
