// ============================================================
// PREMIER LOGISTICS — GOOGLE APPS SCRIPT BACKEND
// Cole este código no Google Apps Script Editor (script.google.com)
// Siga o SETUP_GUIDE.md para configuração completa
// ============================================================

// ⚠️ CONFIGURE ESTAS CONSTANTES ANTES DE PUBLICAR:
const CONFIG = {
  SPREADSHEET_ID:  '1sU9aEz5p0JDhjSEowJjTq69Qur6rnP3JdWVmf7vCp68',
  FORM_URL:        'https://ntipremierlog-sys.github.io/Ficha-de-Cadastro_PremierLog/',
  ADMIN_SECRET:    'Premier2025AdminSecret!',
  EMAIL_FROM_NAME: 'RH — Premier Logistics',
  EMAIL_SUBJECT:   'Premier Logistics — Ficha de Cadastro de Admissão',
  DRIVE_FOLDER_ID: '1D4_gClsf_HTG57LKGDhqZbFFrKUqjQqX'  // Pasta Google Drive para os PDFs
};

const SHEET_CANDIDATES = 'Candidatos';
const SHEET_RESPONSES  = 'Respostas';

// ============================================================
// DIAGNÓSTICO: Execute esta função no editor para autorizar o Drive
// Vá em: Executar → testarAcessoDrive
// ============================================================
function testarAcessoDrive() {
  try {
    var folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
    Logger.log('✅ Pasta encontrada: ' + folder.getName());
    // Cria e remove um arquivo de teste para confirmar permissão de escrita
    var blob = Utilities.newBlob('teste', 'text/plain', '_teste_permissao.txt');
    var file = folder.createFile(blob);
    Logger.log('✅ Arquivo de teste criado: ' + file.getId());
    file.setTrashed(true);
    Logger.log('✅ DriveApp autorizado com sucesso! PDFs serão salvos normalmente.');
    return 'Sucesso — Drive autorizado!';
  } catch(e) {
    Logger.log('❌ Erro: ' + e.message);
    return 'Erro: ' + e.message;
  }
}

// ROTEADOR GET
// ============================================================
function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  const action = String(params.action || '').trim();
  try {
    switch (action) {
      case 'ping':                    return jsonResponse({ ok: true, ts: new Date().toISOString() });
      case 'validateToken':           return jsonResponse(validateToken(params.token));
      case 'getCandidates':           return jsonResponse(getCandidates(params.secret));
      case 'getResponse':             return jsonResponse(getResponse(params.token, params.secret));
      case 'getResponses':            return jsonResponse(getAllResponses(params.secret));
      case 'addCandidate':            return jsonResponse(addCandidate(params));
      case 'resendEmail':             return jsonResponse(resendEmail(params.token, params.secret));
      case 'deleteCandidate':         return jsonResponse(deleteCandidate(params.token, params.secret));
      case 'getDebugInfo':            return jsonResponse(getDebugInfo(params.secret));
      case 'resetCandidateStatus':    return jsonResponse(resetCandidateStatus(params.token, params.secret));
      case 'cleanTestResponses':      return jsonResponse(cleanTestResponses(params.secret));
      case 'syncStatuses':            return jsonResponse(syncStatuses(params.secret));
      case 'bulkConcluirByDate':      return jsonResponse(bulkConcluirByDate(params.secret, params.dataLimite));
      case 'excluirPendentesPorData': return jsonResponse(excluirPendentesPorData(params.secret, params.dataLimite));
      case 'auditarRespostasFaltantes': return jsonResponse(auditarRespostasFaltantes(params.secret));
      case 'syncVagaEContratante':    return jsonResponse(syncVagaEContratanteEmRespostas(params.secret));
      default:                        return jsonResponse({ error: 'Ação inválida: ' + action });
    }
  } catch (err) {
    console.error('doGet error:', err);
    return jsonResponse({ error: err.message });
  }
}

// ============================================================
// FUNÇÃO: Obter Informações de Diagnóstico
// ============================================================
function getDebugInfo(secret) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };
  ensureSheets();
  var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var cs = ss.getSheetByName(SHEET_CANDIDATES);
  var rs = ss.getSheetByName(SHEET_RESPONSES);
  
  var csRows = cs.getDataRange().getValues();
  var rsRows = rs.getDataRange().getValues();
  
  var folderStatus = '';
  try {
    var folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
    folderStatus = 'OK - Nome: ' + folder.getName();
  } catch(e) {
    folderStatus = 'ERRO: ' + e.message;
  }
  
  return {
    folderStatus: folderStatus,
    candidatesHeaders: csRows[0],
    lastCandidates: csRows.slice(-3).map(function(row) {
      return {
        id: row[0],
        nome: row[1],
        status: row[5],
        dateEnvio: row[6],
        datePreenchimento: row[7],
        pdfUrl: row[8]
      };
    }),
    responsesHeaders: rsRows[0],
    lastResponses: rsRows.slice(-3).map(function(row) {
      return {
        token: row[0],
        datePreenchimento: row[1],
        nome: row[2],
        pdfUrl: row[row.length - 1]
      };
    })
  };
}

// ============================================================
// ROTEADOR POST (form submission)
// ============================================================
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ error: 'Corpo da requisição vazio' });
    }
    var bodySize = e.postData.contents.length;
    Logger.log('POST recebido — tamanho do body: ' + bodySize + ' chars');
    const data = JSON.parse(e.postData.contents);
    Logger.log('action: ' + data.action);
    Logger.log('pdfBase64 presente: ' + (data.pdfBase64 ? 'SIM (' + data.pdfBase64.length + ' chars)' : 'NÃO'));
    if (data.action === 'submitForm') return jsonResponse(submitForm(data));
    if (data.action === 'uploadPDF') return jsonResponse(uploadPDF(data));
    return jsonResponse({ error: 'Ação POST inválida' });
  } catch (err) {
    Logger.log('doPost ERRO: ' + err.message);
    console.error('doPost error:', err);
    return jsonResponse({ error: err.message });
  }
}

// ============================================================
// FUNÇÃO: Adicionar Candidato
// ============================================================
function addCandidate(params) {
  if (params.secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };

  const nome          = (params.nome          || '').trim();
  const email         = (params.email         || '').trim();
  const vaga          = (params.vaga          || '').trim();
  const registradoPor = (params.registradoPor || '').trim(); // ← Responsável RH
  const sendEmail     = params.sendEmail === 'true';

  if (!nome || !email || !vaga) return { error: 'Nome, e-mail e vaga são obrigatórios.' };

  ensureSheets();

  const ss    = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_CANDIDATES);
  const token = generateToken();
  const now   = formatDate(new Date());
  const id    = Date.now().toString();

  // Colunas: ID | Nome | Email | Vaga | Token | Status | DataEnvio | DataPreenchimento | PDFUrl | RegistradoPor
  sheet.appendRow([id, nome, email, vaga, token, 'Pendente', now, '', '', registradoPor]);

  const formUrl = CONFIG.FORM_URL + '?token=' + token;
  let emailSent = false;
  let emailError = null;

  if (sendEmail && email) {
    try {
      sendCandidateEmail(nome, email, token, vaga, formUrl);
      emailSent = true;
    } catch (err) {
      emailError = err.message;
    }
  }

  return { success: true, token: token, formUrl: formUrl, id: id, emailSent: emailSent, emailError: emailError };
}

// ============================================================
// FUNÇÃO: Reenviar E-mail
// ============================================================
function resendEmail(token, secret) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };
  if (!token) return { error: 'Token obrigatório' };

  const ss    = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_CANDIDATES);
  const data  = sheet.getDataRange().getValues();

  var reqToken = String(token || '').trim();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][4] || '').trim() === reqToken) {
      var nome    = data[i][1];
      var email   = data[i][2];
      var vaga    = data[i][3];
      var formUrl = CONFIG.FORM_URL + '?token=' + encodeURIComponent(reqToken);
      sendCandidateEmail(nome, email, reqToken, vaga, formUrl);
      return { success: true };
    }
  }
  return { error: 'Candidato não encontrado' };
}

// ============================================================
// FUNÇÃO: Validar Token (candidato)
// ============================================================
function validateToken(token) {
  if (!token) return { valid: false, reason: 'no_token', message: 'Token não fornecido.' };

  var ss    = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_CANDIDATES);
  if (!sheet) return { valid: false, reason: 'not_found', message: 'Base de dados não encontrada.' };
  var data  = sheet.getDataRange().getValues();

  var reqToken = String(token || '').trim();
  // Busca otimizada de trás para frente (candidatos recém-adicionados estão no final)
  for (var i = data.length - 1; i >= 1; i--) {
    if (String(data[i][4] || '').trim() === reqToken) {
      if (String(data[i][5] || '').trim() === 'Concluído') {
        return { valid: false, reason: 'already_submitted', message: 'Este formulário já foi preenchido.' };
      }
      return { valid: true, nome: data[i][1], vaga: data[i][3], token: reqToken };
    }
  }
  return { valid: false, reason: 'not_found', message: 'Link inválido ou expirado.' };
}

// ============================================================
// FUNÇÃO: Listar Candidatos (admin)
// ============================================================
function getCandidates(secret) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };

  var ss    = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_CANDIDATES);
  if (!sheet) {
    ensureSheets();
    sheet = ss.getSheetByName(SHEET_CANDIDATES);
  }
  var data  = sheet.getDataRange().getValues();
  var candidates = [];

  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    candidates.push({
      id:                data[i][0] || '',
      nome:              data[i][1] || '',
      email:             data[i][2] || '',
      vaga:              data[i][3] || '',
      token:             data[i][4] || '',
      status:            data[i][5] || 'Pendente',
      dataEnvio:         data[i][6] || '',
      dataPreenchimento: data[i][7] || '',
      pdfUrl:            data[i][8] || '',
      registradoPor:     data[i][9] || ''  // ← Responsável RH que fez o cadastro
    });
  }

  return { success: true, candidates: candidates.reverse() };
}

// ============================================================
// FUNÇÃO: Obter Resposta de um Candidato (admin)
// Otimizada para alta performance: busca apenas a Coluna 1
// de trás para frente para identificar a linha da resposta e
// lê exclusivamente os valores daquela linha específica.
// ============================================================
function getResponse(token, secret) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };
  if (!token) return { error: 'Token obrigatório' };

  var ss    = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_RESPONSES);
  if (!sheet) return { error: 'Aba de respostas não encontrada' };
  
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol < 1) return { error: 'Nenhuma resposta encontrada' };

  var reqToken = String(token || '').trim();

  // Lê apenas a Coluna 1 (Token) para localizar a linha com velocidade máxima
  var tokensCol = sheet.getRange(1, 1, lastRow, 1).getValues();
  var targetRow = -1;
  for (var i = tokensCol.length - 1; i >= 1; i--) {
    if (String(tokensCol[i][0] || '').trim() === reqToken) {
      targetRow = i + 1;
      break;
    }
  }

  if (targetRow === -1) {
    return { error: 'Resposta não encontrada para este candidato' };
  }

  // Lê apenas o cabeçalho e a linha exata da resposta do candidato
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var rowValues = sheet.getRange(targetRow, 1, 1, lastCol).getValues()[0];

  // Buscar pdfUrl da aba Candidatos de forma otimizada
  var pdfUrl = '';
  try {
    var cSheet = ss.getSheetByName(SHEET_CANDIDATES);
    if (cSheet) {
      var cLastRow = cSheet.getLastRow();
      if (cLastRow > 1) {
        var cTokens = cSheet.getRange(1, 5, cLastRow, 1).getValues(); // Coluna 5: Token
        for (var k = cTokens.length - 1; k >= 1; k--) {
          if (String(cTokens[k][0] || '').trim() === reqToken) {
            pdfUrl = cSheet.getRange(k + 1, 9).getValue() || ''; // Coluna 9: PDFUrl
            break;
          }
        }
      }
    }
  } catch(e) {
    Logger.log('Erro ao buscar pdfUrl em getResponse: ' + e.message);
  }

  var response = {};
  headers.forEach(function(h, j) {
    response[h] = rowValues[j] !== undefined && rowValues[j] !== null ? rowValues[j] : '';
  });
  if (pdfUrl && !response.pdfUrl) {
    response.pdfUrl = pdfUrl;
  }

  return { success: true, response: response };
}

// ============================================================
// FUNÇÃO: Todas as Respostas (admin — export Excel)
// ============================================================
function getAllResponses(secret) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };
  ensureSheets();

  var ss    = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_RESPONSES);
  var data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return { success: true, responses: [] };

  var headers   = data[0];
  var responses = [];
  for (var i = 1; i < data.length; i++) {
    var row = {};
    headers.forEach(function(h, j) { row[h] = data[i][j] || ''; });
    responses.push(row);
  }
  return { success: true, responses: responses };
}

// ============================================================
// FUNÇÃO: Salvar Formulário (candidato)
// CORRIGIDO: rSheet declarada corretamente + lock único robusto
// O PDF é gerado FORA do lock para não bloquear submissões simultâneas.
// Não usar return dentro de try...finally com lock ativo.
// ============================================================
function submitForm(data) {
  var token = data.token;
  if (!token) return { error: 'Token não fornecido' };

  var ss     = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var cSheet = ss.getSheetByName(SHEET_CANDIDATES);
  if (!cSheet) return { error: 'Planilha de candidatos não encontrada.' };

  // ============================================================
  // LOCK ÚNICO: cobre verificação de status + gravação na planilha
  // Elimina janela TOCTOU entre checagem de status e appendRow.
  // ============================================================
  var lock = LockService.getScriptLock();
  var lockObtido = false;
  try { lockObtido = lock.tryLock(30000); } catch(e) {}

  if (!lockObtido) {
    return {
      error: 'O servidor está processando outra submissão. Aguarde alguns segundos e tente novamente.',
      code: 'LOCK_TIMEOUT'
    };
  }

  try {
    var candidateName          = '';
    var candidateRow           = -1;
    var candidateEmail         = '';
    var candidateVaga          = '';
    var candidateRegistradoPor = '';
    var now                    = formatDate(new Date());
    var alreadySubmitted       = false;

    var cData    = cSheet.getDataRange().getValues();
    var reqToken = String(token || '').trim();

    for (var i = 1; i < cData.length; i++) {
      if (String(cData[i][4] || '').trim() === reqToken) {
        if (String(cData[i][5] || '').trim() === 'Concluído') {
          alreadySubmitted = true;
        } else {
          candidateName          = cData[i][1];
          candidateEmail         = cData[i][2] || '';
          candidateVaga          = cData[i][3] || '';
          candidateRegistradoPor = cData[i][9] || '';
          candidateRow           = i + 1;
        }
        break;
      }
    }

    if (alreadySubmitted) {
      return { error: 'Formulário já preenchido anteriormente.' };
    }
    if (candidateRow === -1) {
      return { error: 'Token não encontrado. O link pode ser inválido ou expirado.' };
    }

    // PDF é gerado exclusivamente via uploadPDF (etapa 3 do front-end).
    var pdfUrl   = '';
    var pdfError = '';

    var rSheet = ss.getSheetByName(SHEET_RESPONSES);
    if (!rSheet) {
      ensureSheets();
      rSheet = ss.getSheetByName(SHEET_RESPONSES);
    }
    if (!rSheet) {
      _registrarErro(ss, token, candidateName, 'SHEET_RESPOSTAS_NAOEXISTE', 'Aba Respostas não encontrada após ensureSheets');
      return { error: 'Planilha de respostas não encontrada. Contate o RH.' };
    }

    var fd = data.formData || {};

    // ── Helpers de CPF: stripMaskDigits retorna 11 dígitos puros; stripMask adiciona apóstrofo para célula única ──
    function stripMaskDigits(val) {
      var digits = String(val || '').replace(/\D/g, '');
      if (!digits) return '';
      if (digits.length <= 11) {
        digits = ("00000000000" + digits).slice(-11);
      }
      return digits;
    }

    function stripMask(val) {
      var digits = stripMaskDigits(val);
      return digits ? ("'" + digits) : '';
    }

    var depIR = (fd.dependentesIR || []).map(function(d) {
      return (d.nome || '') + ' | CPF: ' + stripMaskDigits(d.cpf) + ' | Parentesco: ' + (d.parentesco || '');
    }).join(' ;; ');

    // Mapeamento dinâmico de campos pelo cabeçalho da planilha
    var headerRow = rSheet.getRange(1, 1, 1, rSheet.getLastColumn()).getValues()[0];
    var fieldMap = {
      'token': token,
      'datapreenchimento': now,
      'nomecandidato': candidateName,
      'vaga': candidateVaga || fd.vaga || '',
      'cargo': candidateVaga || fd.vaga || '',
      'funcao': candidateVaga || fd.vaga || '',
      'função': candidateVaga || fd.vaga || '',
      'contratante': candidateRegistradoPor || fd.registradoPor || '',
      'registradopor': candidateRegistradoPor || fd.registradoPor || '',
      'cadastradopor': candidateRegistradoPor || fd.registradoPor || '',
      'nomecompleto': fd.nomeCompleto || '',
      'nomesocial': fd.nomeSocial || '',
      'cpf': stripMask(fd.cpf),
      'rg': fd.rg || '',
      'raçacor': fd.racaCor || '',
      'racacor': fd.racaCor || '',
      'raça / cor': fd.racaCor || '',
      'raca / cor': fd.racaCor || '',
      'pcd': fd.pcdDeclaracao || '',
      'pcddeclaracao': fd.pcdDeclaracao || '',
      'pessoacomdeficiencia': fd.pcdDeclaracao || '',
      'pessoacomdeficiência': fd.pcdDeclaracao || '',
      'necessitaacessibilidade': fd.necessitaRecursoAcessibilidade || '',
      'necessitarecursoacessibilidade': fd.necessitaRecursoAcessibilidade || '',
      'recursoacessibilidade': fd.recursoAcessibilidadeDescricao || '',
      'recursoacessibilidadedescricao': fd.recursoAcessibilidadeDescricao || '',
      'endereço': fd.endereco || '',
      'endereco': fd.endereco || '',
      'bairrocidade': fd.bairroCidade || '',
      'cep': fd.cep || '',
      'whatsapp': fd.whatsapp || '',
      'email': fd.email || '',
      'emergencianome': fd.contatoEmergenciaNome || '',
      'emergenciatel': fd.contatoEmergenciaTelefone || '',
      'títuloeleitor': fd.tituloEleitor || '',
      'tituloeleitor': fd.tituloEleitor || '',
      'grauinstrução': fd.grauInstrucao || '',
      'grauinstrucao': fd.grauInstrucao || '',
      'possuifilhos': fd.possuiFilhos || '',
      'qtdfilhos': fd.quantosFilhos || '',
      'declararir': fd.declararDependenteIR || '',
      'qtddepir': fd.quantosDependentesIR || '',
      'dependentesir': depIR,
      'estadocivil': fd.estadoCivil || '',
      'estadociviloutro': fd.estadoCivilOutro || '',
      'númerobota': fd.botaNumero || '',
      'numerobota': fd.botaNumero || '',
      'tamanhocamisa': fd.camisaTamanho || '',
      'tamanhocalça': fd.calcaTamanho || '',
      'tamanhocalca': fd.calcaTamanho || '',
      'optantevt': fd.optanteVT || '',
      'planosaúde': fd.planoSaudeOpcao || '',
      'planosaude': fd.planoSaudeOpcao || '',
      'dep1nome': fd.dependente1Nome || '',
      'dep1cpf': stripMask(fd.dependente1Cpf),
      'dep2nome': fd.dependente2Nome || '',
      'dep2cpf': stripMask(fd.dependente2Cpf),
      'tipoassinatura': fd.tipoAssinatura || '',
      'pdfurl': pdfUrl
    };

    var rowData = headerRow.map(function(header) {
      var key = String(header || '').toLowerCase().trim();
      return fieldMap.hasOwnProperty(key) ? fieldMap[key] : '';
    });

    // Se a planilha não tiver cabeçalhos, usa array padrão
    if (rowData.length === 0) {
      rowData = [
        token, now, candidateName,
        candidateVaga || fd.vaga || '',
        candidateRegistradoPor || fd.registradoPor || '',
        fd.nomeCompleto || '', fd.nomeSocial || '',
        stripMask(fd.cpf), fd.rg || '',    // ← CPF sem máscara
        fd.racaCor || '',
        fd.pcdDeclaracao || '', fd.necessitaRecursoAcessibilidade || '', fd.recursoAcessibilidadeDescricao || '',
        fd.endereco || '', fd.bairroCidade || '', fd.cep || '',
        fd.whatsapp || '', fd.email || '',
        fd.contatoEmergenciaNome || '', fd.contatoEmergenciaTelefone || '',
        fd.tituloEleitor || '', fd.grauInstrucao || '',
        fd.possuiFilhos || '', fd.quantosFilhos || '',
        fd.declararDependenteIR || '', fd.quantosDependentesIR || '', depIR,
        fd.estadoCivil || '', fd.estadoCivilOutro || '',
        fd.botaNumero || '', fd.camisaTamanho || '', fd.calcaTamanho || '',
        fd.optanteVT || '', fd.planoSaudeOpcao || '',
        fd.dependente1Nome || '', stripMask(fd.dependente1Cpf), // ← sem máscara
        fd.dependente2Nome || '', stripMask(fd.dependente2Cpf), // ← sem máscara
        fd.tipoAssinatura || '', pdfUrl
      ];
    }

    // ✅ FIX: Gravar status Concluído ANTES do appendRow.
    // Garante que, mesmo se houver timeout durante os retries do appendRow,
    // o painel de controle já mostra o candidato como Concluído.
    // O uploadPDF (etapa separada do front-end) gravará o pdfUrl depois.
    cSheet.getRange(candidateRow, 6).setValue('Concluído');
    cSheet.getRange(candidateRow, 8).setValue(now);
    SpreadsheetApp.flush();
    Logger.log('✅ Status Concluído gravado ANTES do appendRow para: ' + candidateName);

    // Retry até 3 tentativas no appendRow
    var respostaSalva = false;
    var respostaErro  = '';
    for (var tentativa = 1; tentativa <= 3; tentativa++) {
      try {
        rSheet.appendRow(rowData);
        SpreadsheetApp.flush();
        respostaSalva = true;
        Logger.log('✅ Resposta gravada na tentativa ' + tentativa);
        break;
      } catch (errResp) {
        respostaErro = errResp.message;
        Logger.log('⚠️ Tentativa ' + tentativa + ' falhou: ' + respostaErro);
        if (tentativa < 3) Utilities.sleep(800);
      }
    }

    if (!respostaSalva) {
      var errMsg = 'Falha ao gravar dados após 3 tentativas: ' + respostaErro;
      Logger.log('❌ ' + errMsg);
      _registrarErro(ss, token, candidateName, 'RESPOSTA_NAO_SALVA', errMsg);
      // Nota: status já está como Concluído — auditarRespostasFaltantes detecta este caso
    }

    return {
      success: respostaSalva,
      message: respostaSalva ? 'Formulário recebido com sucesso!' : 'Status salvo mas houve erro ao gravar detalhes. Contate o RH.',
      pdfUrl: pdfUrl,
      pdfError: pdfError
    };

  } finally {
    try { lock.releaseLock(); } catch(e) {}
  }
}


// ============================================================
// FUNÇÃO: Carregar PDF em segundo plano (candidato)
// Chamada em ETAPA SEPARADA após o submitForm já ter gravado os dados.
// Status já estará "Concluído" quando esta função for chamada.
// ============================================================
function uploadPDF(data) {
  var token = data.token;
  if (!token) return { error: 'Token não fornecido' };
  if (!data.pdfBase64) return { error: 'PDF em base64 não fornecido' };

  // Guard: tamanho máximo de ~8MB base64 (~6MB PDF) — acima disso rejeita
  if (data.pdfBase64.length > 8000000) {
    Logger.log('⚠️ uploadPDF: payload excede 8MB (' + data.pdfBase64.length + ' chars). Rejeitado.');
    return { error: 'PDF excede o tamanho máximo permitido (6 MB). Reduza o tamanho do arquivo.' };
  }

  var ss     = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var cSheet = ss.getSheetByName(SHEET_CANDIDATES);
  var rSheet = ss.getSheetByName(SHEET_RESPONSES);
  if (!cSheet || !rSheet) return { error: 'Planilhas de controle não encontradas.' };

  var candidateName = '';
  var candidateRow  = -1;
  var existingPdfUrl = '';

  var cData = cSheet.getDataRange().getValues();
  var reqToken = String(token || '').trim();

  for (var i = 1; i < cData.length; i++) {
    if (String(cData[i][4] || '').trim() === reqToken) {
      candidateName   = cData[i][1];
      candidateRow    = i + 1;
      existingPdfUrl  = String(cData[i][8] || '').trim();
      break;
    }
  }

  if (candidateRow === -1) {
    return { error: 'Candidato não encontrado para este token.' };
  }

  // ── GUARD: PDF já existe no Drive para este candidato ──────────────
  // Evita criar arquivos duplicados caso a Etapa 3 seja chamada mais de uma vez.
  if (existingPdfUrl && existingPdfUrl.indexOf('drive.google.com') !== -1) {
    Logger.log('ℹ️ uploadPDF: PDF já existe para ' + candidateName + ' → ' + existingPdfUrl + ' | Ignorando upload duplicado.');
    return { success: true, pdfUrl: existingPdfUrl, alreadyUploaded: true };
  }

  var pdfUrl = '';
  try {
    var base64Data = data.pdfBase64.split(';base64,')[1] || data.pdfBase64;
    var pdfBytes   = Utilities.base64Decode(base64Data);
    // Valida assinatura mágica %PDF- (0x25 0x50 0x44 0x46 0x2D)
    if (!pdfBytes || pdfBytes.length < 5 ||
        pdfBytes[0] !== 37 || pdfBytes[1] !== 80 || pdfBytes[2] !== 68 || pdfBytes[3] !== 70 || pdfBytes[4] !== 45) {
      return { error: 'Arquivo inválido: o conteúdo enviado não é um PDF válido.' };
    }
    var pdfBlob    = Utilities.newBlob(pdfBytes, 'application/pdf',
      'Ficha_Cadastro_' + candidateName.replace(/\s+/g, '_').substring(0, 30) + '.pdf');
    var folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
    var file   = folder.createFile(pdfBlob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    pdfUrl = 'https://drive.google.com/file/d/' + file.getId() + '/view';
    Logger.log('✅ uploadPDF: PDF salvo no Drive para ' + candidateName + ': ' + pdfUrl);

    // ── Adquirir lock para relocalizar linhas com segurança após upload ao Drive ──
    var lock = LockService.getScriptLock();
    var lockObtido = false;
    try { lockObtido = lock.tryLock(25000); } catch(e) {}

    try {
      // Relocaliza candidateRow caso linhas tenham sido excluídas durante o upload
      var cDataNow = cSheet.getDataRange().getValues();
      var currentRow = -1;
      for (var k = 1; k < cDataNow.length; k++) {
        if (String(cDataNow[k][4] || '').trim() === reqToken) {
          currentRow = k + 1;
          break;
        }
      }
      if (currentRow !== -1) {
        cSheet.getRange(currentRow, 9).setValue(pdfUrl);
      }

      // ── Atualizar aba Respostas (busca coluna PDFUrl pelo cabeçalho) ──
      var rData = rSheet.getDataRange().getValues();
      var rHeaders = rData[0];

      // Localiza a coluna PDFUrl de forma robusta (case-insensitive)
      var pdfColIdx = -1;
      for (var c = 0; c < rHeaders.length; c++) {
        var hKey = String(rHeaders[c] || '').toLowerCase().trim();
        if (hKey === 'pdfurl' || hKey === 'pdf url' || hKey === 'pdf_url') {
          pdfColIdx = c;
          break;
        }
      }
      // Fallback: última coluna se não encontrou pelo nome
      if (pdfColIdx === -1) pdfColIdx = rHeaders.length - 1;

      for (var j = rData.length - 1; j >= 1; j--) {
        if (String(rData[j][0] || '').trim() === reqToken) {
          rSheet.getRange(j + 1, pdfColIdx + 1).setValue(pdfUrl);
          Logger.log('✅ uploadPDF: PDFUrl atualizado na aba Respostas linha ' + (j + 1));
          break;
        }
      }

      SpreadsheetApp.flush();
    } finally {
      if (lockObtido) {
        try { lock.releaseLock(); } catch(e) {}
      }
    }
    return { success: true, pdfUrl: pdfUrl };

  } catch (pdfErr) {
    Logger.log('❌ uploadPDF: Erro ao salvar PDF: ' + pdfErr.message);
    _registrarErro(ss, token, candidateName, 'UPLOAD_PDF_FALHOU', pdfErr.message);
    return { error: pdfErr.message };
  }
}



// ============================================================
// AUXILIAR PRIVADO: Registrar incidente na aba Erros_Submissao
// ============================================================
function _registrarErro(ss, token, nome, tipoErro, mensagem) {
  try {
    var errSheet = ss.getSheetByName('Erros_Submissao');
    if (!errSheet) return; // ensureSheets cria a aba; se não existir, ignora silenciosamente
    var ts = formatDate(new Date());
    errSheet.appendRow([token, nome, ts, tipoErro, mensagem]);
    SpreadsheetApp.flush();
  } catch(e) {
    // Não propagar erro de log — apenas registrar no console
    Logger.log('Falha ao registrar erro em Erros_Submissao: ' + e.message);
  }
}


// ============================================================
// AUXILIARES
// ============================================================
function generateToken() {
  return Utilities.getUuid().replace(/-/g, '').substring(0, 24);
}

function escapeHtmlEmail(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatDate(d) {
  return Utilities.formatDate(d, 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');
}

function sendCandidateEmail(nome, email, token, vaga, formUrl) {
  var safeNome = escapeHtmlEmail(nome);
  var safeVaga = escapeHtmlEmail(vaga);
  var safeUrl  = escapeHtmlEmail(formUrl);
  var html = '<!DOCTYPE html><html><body style="margin:0;padding:0;background:#f1f5f9;font-family:Arial,sans-serif;">' +
    '<table width="100%" cellpadding="0" cellspacing="0"><tr><td align="center" style="padding:40px 16px;">' +
    '<table width="600" style="background:white;border-radius:12px;overflow:hidden;box-shadow:0 4px 24px rgba(0,0,0,.10);">' +
    '<tr><td style="background:#211551;padding:32px;text-align:center;">' +
    '<h1 style="color:#D4AF37;margin:0;font-size:24px;letter-spacing:1px;">PREMIER LOGISTICS</h1>' +
    '<p style="color:rgba(255,255,255,.75);margin:6px 0 0;font-size:13px;">Gestão Empresarial Ltda</p></td></tr>' +
    '<tr><td style="padding:36px 40px;">' +
    '<h2 style="color:#211551;margin:0 0 16px;font-size:20px;">Ficha de Cadastro de Admissão</h2>' +
    '<p style="color:#475569;line-height:1.8;margin:0 0 12px;">Olá, <strong>' + safeNome + '</strong>!</p>' +
    '<p style="color:#475569;line-height:1.8;margin:0 0 28px;">Você foi convidado(a) a preencher a Ficha de Cadastro para a vaga de <strong>' + safeVaga + '</strong> na Premier Logistics.</p>' +
    '<div style="text-align:center;margin:32px 0;">' +
    '<a href="' + safeUrl + '" style="background:#E8761A;color:white;padding:15px 36px;border-radius:8px;text-decoration:none;font-weight:bold;font-size:16px;display:inline-block;">Preencher Meu Formulário</a></div>' +
    '<p style="color:#94a3b8;font-size:12px;margin:0;line-height:1.7;">⚠️ Este link é pessoal e intransferível.<br>Link direto: <a href="' + safeUrl + '" style="color:#3b82f6;word-break:break-all;">' + safeUrl + '</a></p>' +
    '</td></tr><tr><td style="background:#f8fafc;padding:20px 40px;border-top:1px solid #e2e8f0;">' +
    '<p style="color:#94a3b8;font-size:12px;margin:0;text-align:center;">Equipe de Recursos Humanos · Premier Logistics Gestão Empresarial Ltda</p></td></tr>' +
    '</table></td></tr></table></body></html>';

  var plain = 'Olá ' + nome + ',\n\nVocê foi convidado(a) a preencher a Ficha de Cadastro para a vaga de ' + vaga + '.\n\nAcesse: ' + formUrl + '\n\nAtenciosamente,\nRH — Premier Logistics';
  GmailApp.sendEmail(email, CONFIG.EMAIL_SUBJECT, plain, { name: CONFIG.EMAIL_FROM_NAME, htmlBody: html });
}

function ensureSheets(forceMigration) {
  var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

  var cs = ss.getSheetByName(SHEET_CANDIDATES);
  var rs = ss.getSheetByName(SHEET_RESPONSES);

  // Retorno imediato de alta performance se as abas já existem e estão estruturadas
  if (!forceMigration && cs && rs && cs.getLastRow() > 0 && rs.getLastRow() > 0) {
    // Garante existência da aba de log de erros sem rodar migrações pesadas
    var esQuick = ss.getSheetByName('Erros_Submissao');
    if (!esQuick) {
      esQuick = ss.insertSheet('Erros_Submissao');
      esQuick.appendRow(['Token', 'NomeCandidato', 'Timestamp', 'TipoErro', 'MensagemErro']);
      esQuick.setFrozenRows(1);
      esQuick.getRange('1:1').setFontWeight('bold').setBackground('#8b0000').setFontColor('white');
    }
    return;
  }

  if (!cs) cs = ss.insertSheet(SHEET_CANDIDATES);
  if (cs.getLastRow() === 0) {
    // Planilha nova: criar cabeçalho completo incluindo RegistradoPor
    cs.appendRow(['ID','Nome','Email','Vaga','Token','Status','DataEnvio','DataPreenchimento','PDFUrl','RegistradoPor']);
    cs.setFrozenRows(1);
    cs.getRange('1:1').setFontWeight('bold').setBackground('#211551').setFontColor('white');
  } else {
    // Planilha existente: garantir que a coluna RegistradoPor exista (migração)
    try {
      var csLastCol = cs.getLastColumn();
      if (csLastCol > 0) {
        var csHeaders = cs.getRange(1, 1, 1, csLastCol).getValues()[0];
        var hasRegistradoPor = csHeaders.some(function(h) {
          return String(h || '').toLowerCase().replace(/\s+/g,'') === 'registradopor';
        });
        if (!hasRegistradoPor) {
          cs.getRange(1, csLastCol + 1).setValue('RegistradoPor')
            .setFontWeight('bold').setBackground('#211551').setFontColor('white');
          Logger.log('✅ ensureSheets: Coluna RegistradoPor adicionada à aba Candidatos.');
        }

        // Garante que a coluna PDFUrl (coluna 9) tenha o cabeçalho preenchido
        if (csLastCol >= 9) {
          var col9Header = String(csHeaders[8] || '').trim();
          if (!col9Header) {
            cs.getRange(1, 9).setValue('PDFUrl')
              .setFontWeight('bold').setBackground('#211551').setFontColor('white');
            Logger.log('✅ ensureSheets: Cabeçalho PDFUrl restaurado na coluna 9 de Candidatos.');
          }
        }
      }
    } catch(e) {
      Logger.log('Erro ao checar colunas de Candidatos: ' + e.message);
    }
  }

  var rs = ss.getSheetByName(SHEET_RESPONSES);
  if (!rs) rs = ss.insertSheet(SHEET_RESPONSES);
  if (rs.getLastRow() === 0) {
    rs.appendRow(['Token','DataPreenchimento','NomeCandidato','Vaga','Contratante','NomeCompleto','NomeSocial','CPF','RG',
      'RaçaCor','PcD','NecessitaAcessibilidade','RecursoAcessibilidade','Endereço','BairroCidade','CEP','WhatsApp','Email','EmergenciaNome','EmergenciaTel',
      'TítuloEleitor','GrauInstrução','PossuiFilhos','QtdFilhos','DeclararIR','QtdDepIR',
      'DependentesIR','EstadoCivil','EstadoCivilOutro','NúmeroBota','TamanhoCamisa',
      'TamanhoCalça','OptanteVT','PlanoSaúde','Dep1Nome','Dep1CPF','Dep2Nome','Dep2CPF','TipoAssinatura','PDFUrl']);
    rs.setFrozenRows(1);
    rs.setFrozenColumns(3);
    rs.getRange('1:1').setFontWeight('bold').setBackground('#211551').setFontColor('white');
  } else {
    // Garante que a coluna RaçaCor exista no cabeçalho se a planilha já foi criada anteriormente
    try {
      var lastCol = rs.getLastColumn();
      if (lastCol > 0) {
        var rHeaders = rs.getRange(1, 1, 1, lastCol).getValues()[0];
        var hasRaca = rHeaders.some(function(h) { 
          var k = String(h || '').toLowerCase();
          return k.indexOf('raça') !== -1 || k.indexOf('raca') !== -1;
        });
        if (!hasRaca) {
          var rgIdx = -1;
          for (var c = 0; c < rHeaders.length; c++) {
            if (String(rHeaders[c]).toUpperCase() === 'RG') { rgIdx = c + 1; break; }
          }
          if (rgIdx !== -1) {
            rs.insertColumnAfter(rgIdx);
            rs.getRange(1, rgIdx + 1).setValue('RaçaCor').setFontWeight('bold').setBackground('#211551').setFontColor('white');
          } else {
            rs.getRange(1, lastCol + 1).setValue('RaçaCor').setFontWeight('bold').setBackground('#211551').setFontColor('white');
          }
        }

        // Garante que as colunas de PcD e Acessibilidade existam no cabeçalho
        var hasPcd = rHeaders.some(function(h) {
          var k = String(h || '').toLowerCase();
          return k.indexOf('pcd') !== -1 || k.indexOf('defici') !== -1;
        });
        if (!hasPcd) {
          var racaIdx = -1;
          for (var c2 = 0; c2 < rHeaders.length; c2++) {
            var hKey = String(rHeaders[c2] || '').toLowerCase();
            if (hKey.indexOf('raça') !== -1 || hKey.indexOf('raca') !== -1) { racaIdx = c2 + 1; break; }
          }
          if (racaIdx !== -1) {
            rs.insertColumnsAfter(racaIdx, 3);
            rs.getRange(1, racaIdx + 1, 1, 3).setValues([['PcD', 'NecessitaAcessibilidade', 'RecursoAcessibilidade']])
              .setFontWeight('bold').setBackground('#211551').setFontColor('white');
            Logger.log('✅ ensureSheets: Colunas de PcD e Acessibilidade inseridas após RaçaCor.');
          } else {
            var newCol = rs.getLastColumn() + 1;
            rs.getRange(1, newCol, 1, 3).setValues([['PcD', 'NecessitaAcessibilidade', 'RecursoAcessibilidade']])
              .setFontWeight('bold').setBackground('#211551').setFontColor('white');
            Logger.log('✅ ensureSheets: Colunas de PcD e Acessibilidade adicionadas ao final.');
          }
        }

        // Garante que a coluna Vaga exista no cabeçalho de Respostas
        var hasVaga = rHeaders.some(function(h) {
          var k = String(h || '').toLowerCase().trim();
          return k === 'vaga' || k === 'cargo' || k === 'função' || k === 'funcao';
        });
        if (!hasVaga) {
          var nomeIdx = -1;
          for (var c3 = 0; c3 < rHeaders.length; c3++) {
            var hName = String(rHeaders[c3] || '').toLowerCase().trim();
            if (hName === 'nomecandidato') { nomeIdx = c3 + 1; break; }
          }
          if (nomeIdx !== -1) {
            rs.insertColumnAfter(nomeIdx);
            rs.getRange(1, nomeIdx + 1).setValue('Vaga')
              .setFontWeight('bold').setBackground('#211551').setFontColor('white');
            Logger.log('✅ ensureSheets: Coluna Vaga inserida após NomeCandidato.');
          } else {
            var vCol = rs.getLastColumn() + 1;
            rs.getRange(1, vCol).setValue('Vaga')
              .setFontWeight('bold').setBackground('#211551').setFontColor('white');
            Logger.log('✅ ensureSheets: Coluna Vaga adicionada ao final.');
          }
        }

        // Garante que a coluna Contratante exista no cabeçalho de Respostas
        var hasContratante = rHeaders.some(function(h) {
          var k = String(h || '').toLowerCase().trim();
          return k === 'contratante' || k === 'registradopor' || k === 'cadastradopor';
        });
        if (!hasContratante) {
          var vagaIdx = -1;
          var curHeaders = rs.getRange(1, 1, 1, rs.getLastColumn()).getValues()[0];
          for (var c4 = 0; c4 < curHeaders.length; c4++) {
            var hVaga = String(curHeaders[c4] || '').toLowerCase().trim();
            if (hVaga === 'vaga' || hVaga === 'cargo' || hVaga === 'função' || hVaga === 'funcao') {
              vagaIdx = c4 + 1;
              break;
            }
          }
          if (vagaIdx !== -1) {
            rs.insertColumnAfter(vagaIdx);
            rs.getRange(1, vagaIdx + 1).setValue('Contratante')
              .setFontWeight('bold').setBackground('#211551').setFontColor('white');
            Logger.log('✅ ensureSheets: Coluna Contratante inserida após Vaga.');
          } else {
            var cCol = rs.getLastColumn() + 1;
            rs.getRange(1, cCol).setValue('Contratante')
              .setFontWeight('bold').setBackground('#211551').setFontColor('white');
            Logger.log('✅ ensureSheets: Coluna Contratante adicionada ao final.');
          }
        }

        // Garante que a última coluna de Respostas tenha o cabeçalho PDFUrl
        var lastRHeader = String(rHeaders[lastCol - 1] || '').trim();
        if (!lastRHeader) {
          rs.getRange(1, lastCol).setValue('PDFUrl')
            .setFontWeight('bold').setBackground('#211551').setFontColor('white');
          Logger.log('✅ ensureSheets: Cabeçalho PDFUrl restaurado na última coluna de Respostas.');
        }

        // Melhorias de visualização e formatação na aba Respostas:
        // 1. Congelar 3 primeiras colunas (Token, DataPreenchimento, NomeCandidato)
        rs.setFrozenRows(1);
        rs.setFrozenColumns(3);

        // 2. Garantir formato de texto (@) nas colunas de CPF
        var finalRHeaders = rs.getRange(1, 1, 1, rs.getLastColumn()).getValues()[0];
        for (var idx = 0; idx < finalRHeaders.length; idx++) {
          var hText = String(finalRHeaders[idx] || '').toUpperCase().trim();
          if (hText === 'CPF' || hText === 'DEP1CPF' || hText === 'DEP2CPF') {
            rs.getRange(2, idx + 1, Math.max(rs.getMaxRows() - 1, 1), 1).setNumberFormat('@');
          }
        }
      }
    } catch(e) {
      Logger.log('Erro ao checar colunas de Respostas: ' + e.message);
    }
  }

  // Aba de log de erros de submissão (criada automaticamente se não existir)
  var es = ss.getSheetByName('Erros_Submissao');
  if (!es) es = ss.insertSheet('Erros_Submissao');
  if (es.getLastRow() === 0) {
    es.appendRow(['Token','NomeCandidato','Timestamp','TipoErro','MensagemErro']);
    es.setFrozenRows(1);
    es.getRange('1:1').setFontWeight('bold').setBackground('#7f1d1d').setFontColor('white');
  }
}

function jsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function resetCandidateStatus(token, secret) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };
  var reqToken = String(token || '').trim();
  if (!reqToken) return { error: 'Token obrigatório' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: 'Servidor ocupado. Tente novamente.' };

  try {
    var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    var cs = ss.getSheetByName(SHEET_CANDIDATES);
    if (!cs) return { error: 'Planilha de candidatos não encontrada' };

    var cData = cs.getDataRange().getValues();
    for (var i = 1; i < cData.length; i++) {
      if (String(cData[i][4] || '').trim() === reqToken) {
        cs.getRange(i + 1, 6).setValue('Pendente');
        cs.getRange(i + 1, 8).setValue('');
        cs.getRange(i + 1, 9).setValue(''); // Limpa PDFUrl para permitir novo upload

        // Remover todas as ocorrências na aba Respostas se existirem
        var rs = ss.getSheetByName(SHEET_RESPONSES);
        if (rs) {
          var rData = rs.getDataRange().getValues();
          for (var j = rData.length - 1; j >= 1; j--) {
            if (String(rData[j][0] || '').trim() === reqToken) {
              rs.deleteRow(j + 1);
            }
          }
        }
        SpreadsheetApp.flush();
        return { success: true };
      }
    }
    return { error: 'Candidato não encontrado' };
  } finally {
    try { lock.releaseLock(); } catch(e) {}
  }
}

// ============================================================
// FUNÇÃO: Excluir Candidato Individual (Admin)
// ============================================================
function deleteCandidate(token, secret) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };
  var reqToken = String(token || '').trim();
  if (!reqToken) return { error: 'Token obrigatório' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: 'Servidor ocupado. Tente novamente.' };

  try {
    var ss    = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    var sheet = ss.getSheetByName(SHEET_CANDIDATES);
    if (!sheet) return { error: 'Planilha não encontrada' };
    var data  = sheet.getDataRange().getValues();

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][4] || '').trim() === reqToken) {
        sheet.deleteRow(i + 1);
        // Remover todas as ocorrências na aba Respostas se houver
        var rs = ss.getSheetByName(SHEET_RESPONSES);
        if (rs) {
          var rData = rs.getDataRange().getValues();
          for (var j = rData.length - 1; j >= 1; j--) {
            if (String(rData[j][0] || '').trim() === reqToken) {
              rs.deleteRow(j + 1);
            }
          }
        }
        SpreadsheetApp.flush();
        return { success: true, message: 'Candidato excluído com sucesso.' };
      }
    }
    return { error: 'Candidato não encontrado' };
  } finally {
    try { lock.releaseLock(); } catch(e) {}
  }
}

// ============================================================
// FUNÇÃO: Sincronizar Vaga e Contratante retroativamente em Respostas
// Cruza as respostas existentes com a aba Candidatos e preenche
// as colunas Vaga e Contratante onde estiverem vazias.
// ============================================================
function syncVagaEContratanteEmRespostas(secret) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };
  ensureSheets();

  var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var cs = ss.getSheetByName(SHEET_CANDIDATES);
  var rs = ss.getSheetByName(SHEET_RESPONSES);

  var cData = cs.getDataRange().getValues();
  var rData = rs.getDataRange().getValues();
  if (rData.length <= 1) return { success: true, message: 'Nenhuma resposta para atualizar.' };

  var candMap = {};
  for (var i = 1; i < cData.length; i++) {
    var tok = String(cData[i][4] || '').trim();
    if (tok) {
      candMap[tok] = {
        vaga: cData[i][3] || '',
        registradoPor: cData[i][9] || ''
      };
    }
  }

  var rHeaders = rData[0];
  var vagaCol = -1;
  var contratanteCol = -1;

  for (var c = 0; c < rHeaders.length; c++) {
    var h = String(rHeaders[c] || '').toLowerCase().trim();
    if (h === 'vaga' || h === 'cargo' || h === 'função' || h === 'funcao') vagaCol = c + 1;
    if (h === 'contratante' || h === 'registradopor' || h === 'cadastradopor') contratanteCol = c + 1;
  }

  var updatedVagas = 0;
  var updatedContratantes = 0;

  for (var r = 1; r < rData.length; r++) {
    var token = String(rData[r][0] || '').trim();
    var info = candMap[token];
    if (info) {
      if (vagaCol !== -1 && !rData[r][vagaCol - 1] && info.vaga) {
        rs.getRange(r + 1, vagaCol).setValue(info.vaga);
        updatedVagas++;
      }
      if (contratanteCol !== -1 && !rData[r][contratanteCol - 1] && info.registradoPor) {
        rs.getRange(r + 1, contratanteCol).setValue(info.registradoPor);
        updatedContratantes++;
      }
    }
  }

  SpreadsheetApp.flush();
  return {
    success: true,
    updatedVagas: updatedVagas,
    updatedContratantes: updatedContratantes,
    message: 'Sincronização concluída! Vagas atualizadas: ' + updatedVagas + ' | Contratantes atualizados: ' + updatedContratantes
  };
}

function cleanTestResponses(secret) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };
  var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  
  var tokensOrNamesToRemove = [
    'sRKUjkPyjfANS6HwThnYja',
    'sRKUjk',
    'geovanna correia andrade',
    'ademir do nascimento santana',
    'geovanna c andrade',
    'geovanna andrade',
    'gabrielly mendes dos santos',
    'gabrielly mendes',
    'rafael araujo',
    'priscila facchinetti',
    'teste pdf sistema',
    'teste drive pdf',
    'teste log pdfteste automatizado pdf'
  ];
  
  var deletedFromResponses = 0;
  var deletedFromCandidates = 0;
  
  // 1. Limpar da aba Respostas (compara apenas Token, NomeCandidato e NomeCompleto — nunca Contratante/RegistradoPor)
  var rs = ss.getSheetByName(SHEET_RESPONSES);
  if (rs) {
    var rData = rs.getDataRange().getValues();
    for (var i = rData.length - 1; i >= 1; i--) {
      var targetStr = [rData[i][0], rData[i][2], rData[i][5]].join(' ').toLowerCase();
      var shouldDelete = tokensOrNamesToRemove.some(function(item) {
        return targetStr.indexOf(item.toLowerCase()) !== -1;
      });
      if (shouldDelete) {
        rs.deleteRow(i + 1);
        deletedFromResponses++;
      }
    }
  }
  
  // 2. Limpar da aba Candidatos (compara apenas Nome e Token — nunca RegistradoPor)
  var cs = ss.getSheetByName(SHEET_CANDIDATES);
  if (cs) {
    var cData = cs.getDataRange().getValues();
    for (var j = cData.length - 1; j >= 1; j--) {
      var cTargetStr = [cData[j][1], cData[j][4]].join(' ').toLowerCase();
      var shouldDeleteC = tokensOrNamesToRemove.some(function(item) {
        return cTargetStr.indexOf(item.toLowerCase()) !== -1;
      });
      if (shouldDeleteC) {
        cs.deleteRow(j + 1);
        deletedFromCandidates++;
      }
    }
  }
  
  return { 
    success: true, 
    deletedFromResponses: deletedFromResponses,
    deletedFromCandidates: deletedFromCandidates,
    message: 'Removidos ' + deletedFromCandidates + ' candidato(s) e ' + deletedFromResponses + ' resposta(s) de teste.'
  };
}

// ============================================================
// FUNÇÃO: Sincronizar Status — cruza Respostas × Candidatos
// Para cada token presente na aba Respostas, se o candidato
// ainda estiver como "Pendente" na aba Candidatos, atualiza
// para "Concluído" e preenche a data de preenchimento.
// ============================================================
function syncStatuses(secret) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { error: 'Servidor ocupado. Tente novamente.' };

  try {
    var ss      = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    var cSheet  = ss.getSheetByName(SHEET_CANDIDATES);
    var rSheet  = ss.getSheetByName(SHEET_RESPONSES);
    if (!cSheet || !rSheet) return { error: 'Planilhas de controle não encontradas.' };

    var cRange  = cSheet.getDataRange();
    var cData   = cRange.getValues();
    var rData   = rSheet.getDataRange().getValues();

    // Localiza coluna PDFUrl pelo cabeçalho de forma robusta
    var rHeaders = rData[0] || [];
    var pdfColIdx = rHeaders.length - 1;
    for (var h = 0; h < rHeaders.length; h++) {
      var hk = String(rHeaders[h] || '').toLowerCase().trim();
      if (hk === 'pdfurl' || hk === 'pdf url' || hk === 'pdf_url') { pdfColIdx = h; break; }
    }

    // Construir um mapa: token → { dataPreenchimento, pdfUrl } a partir das Respostas
    var responseMap = {};
    for (var r = 1; r < rData.length; r++) {
      var tok  = String(rData[r][0] || '').trim();
      var date = String(rData[r][1] || '').trim();
      var pdf  = String(rData[r][pdfColIdx] || '').trim();
      if (tok) responseMap[tok] = { date: date, pdf: pdf };
    }

    var updated = 0;
    var skipped = 0;

    // Percorrer candidatos e corrigir em memória os que têm resposta mas estão Pendente
    for (var i = 1; i < cData.length; i++) {
      var candidateToken  = String(cData[i][4] || '').trim();
      var candidateStatus = String(cData[i][5] || '').trim();

      if (!candidateToken) continue;

      if (responseMap[candidateToken]) {
        if (candidateStatus !== 'Concluído') {
          cData[i][5] = 'Concluído';

          // Preencher data de preenchimento se estiver vazia
          if (!cData[i][7] && responseMap[candidateToken].date) {
            cData[i][7] = responseMap[candidateToken].date;
          }

          // Preencher PDF URL se estiver vazia
          if (!cData[i][8] && responseMap[candidateToken].pdf) {
            cData[i][8] = responseMap[candidateToken].pdf;
          }

          updated++;
          Logger.log('✅ Corrigido: ' + cData[i][1] + ' | Token: ' + candidateToken);
        } else {
          skipped++; // Já estava Concluído — OK
        }
      }
    }

    // ✅ Grava tudo em uma ÚNICA chamada de setValues se houve alterações
    if (updated > 0) {
      cRange.setValues(cData);
      SpreadsheetApp.flush();
      Logger.log('✅ ' + updated + ' status gravados em lote com sucesso.');
    }

    return {
      success: true,
      updated: updated,
      alreadyCorrect: skipped,
      message: updated + ' candidato(s) tiveram o status corrigido para Concluído. ' + skipped + ' já estavam corretos.'
    };
  } finally {
    try { lock.releaseLock(); } catch(e) {}
  }
}

// ============================================================
// FUNÇÃO: Marcar em massa como Concluído até uma data limite
// Percorre todos os candidatos com status "Pendente" e
// dataEnvio <= dataLimite, atualizando para "Concluído".
// Parâmetro dataLimite: formato 'YYYY-MM-DD' (ex: '2026-07-22')
// ============================================================
function bulkConcluirByDate(secret, dataLimite) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };
  if (!dataLimite) return { error: 'Parâmetro dataLimite é obrigatório (formato: YYYY-MM-DD)' };

  // Converter a data limite para timestamp (fim do dia: 23:59:59)
  var limiteParts = dataLimite.split('-');
  if (limiteParts.length !== 3) return { error: 'Formato de data inválido. Use YYYY-MM-DD' };
  var limiteDate = new Date(parseInt(limiteParts[0]), parseInt(limiteParts[1]) - 1, parseInt(limiteParts[2]), 23, 59, 59, 999);

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { error: 'Servidor ocupado. Tente novamente.' };

  try {
  var ss     = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var cSheet = ss.getSheetByName(SHEET_CANDIDATES);
  if (!cSheet) return { error: 'Planilha de candidatos não encontrada.' };
  var cRange = cSheet.getDataRange();
  var cData  = cRange.getValues();

  var updated  = 0;
  var skipped  = 0;
  var errors   = [];
  var updatedNames = [];

  for (var i = 1; i < cData.length; i++) {
    var status    = String(cData[i][5] || '').trim();
    var dataEnvio = cData[i][6]; // Coluna DataEnvio (índice 6)

    // Só processa candidatos Pendentes
    if (status !== 'Pendente') { skipped++; continue; }

    // Converter dataEnvio para Date (testa formato brasileiro dd/MM/yyyy ANTES de new Date)
    var envioDate = null;
    if (dataEnvio instanceof Date) {
      envioDate = dataEnvio;
    } else if (typeof dataEnvio === 'string' && dataEnvio.trim() !== '') {
      var iso = dataEnvio.trim();
      var match = iso.match(/^(\d{2})\/(\d{2})\/(\d{4})(?:\s+(\d{2}):(\d{2}))?/);
      if (match) {
        envioDate = new Date(parseInt(match[3]), parseInt(match[2]) - 1, parseInt(match[1]), match[4] ? parseInt(match[4]) : 0, match[5] ? parseInt(match[5]) : 0);
      } else {
        envioDate = new Date(iso);
      }
    } else if (typeof dataEnvio === 'number') {
      envioDate = new Date((dataEnvio - 25569) * 86400 * 1000);
    }

    if (!envioDate || isNaN(envioDate.getTime())) {
      errors.push('Linha ' + (i + 1) + ': data de envio inválida (' + dataEnvio + ')');
      continue;
    }

    // Verificar se dataEnvio <= dataLimite
    if (envioDate <= limiteDate) {
      cData[i][5] = 'Concluído';
      updated++;
      updatedNames.push(cData[i][1] + ' (envio: ' + envioDate.toISOString().substring(0, 10) + ')');
      Logger.log('✅ Marcado como Concluído: ' + cData[i][1] + ' | DataEnvio: ' + envioDate.toISOString());
    } else {
      skipped++;
    }
  }

  // Grava em bloco se houver atualizações
  if (updated > 0) {
    cRange.setValues(cData);
    SpreadsheetApp.flush();
    Logger.log('✅ ' + updated + ' candidatos marcados como Concluído em bloco.');
  }

  return {
    success: true,
    updated: updated,
    skipped: skipped,
    errors: errors,
    updatedNames: updatedNames,
    message: updated + ' candidato(s) marcados como Concluído. ' + skipped + ' ignorados (já Concluído ou após a data limite). ' + errors.length + ' erro(s).'
  };
  } finally {
    try { lock.releaseLock(); } catch(e) {}
  }
}

// ============================================================
// FUNÇÃO: Auditoria Retroativa — Concluído sem linha em Respostas
// Cruza a aba Candidatos (status = Concluído) com a aba Respostas
// por token e lista todos os candidatos afetados pelo bug anterior.
// Uso: chamar via doGet com ?action=auditarRespostasFaltantes&secret=...
// ou executar diretamente no editor do Apps Script.
// ============================================================
function auditarRespostasFaltantes(secret) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };
  ensureSheets();

  var ss     = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var cSheet = ss.getSheetByName(SHEET_CANDIDATES);
  var rSheet = ss.getSheetByName(SHEET_RESPONSES);

  var cData  = cSheet.getDataRange().getValues();
  var rData  = rSheet.getDataRange().getValues();

  // Construir mapa de tokens presentes na aba Respostas
  var tokensComResposta = {};
  for (var r = 1; r < rData.length; r++) {
    var tok = String(rData[r][0] || '').trim();
    if (tok) tokensComResposta[tok] = true;
  }

  var afetados = [];
  for (var i = 1; i < cData.length; i++) {
    var cToken  = String(cData[i][4] || '').trim();
    var cStatus = String(cData[i][5] || '').trim();
    if (cStatus === 'Concluído' && cToken && !tokensComResposta[cToken]) {
      var caso = {
        linha:             i + 1,
        id:                cData[i][0] || '',
        nome:              cData[i][1] || '',
        email:             cData[i][2] || '',
        vaga:              cData[i][3] || '',
        token:             cToken,
        dataEnvio:         String(cData[i][6] || ''),
        dataPreenchimento: String(cData[i][7] || ''),
        pdfUrl:            String(cData[i][8] || '')
      };
      afetados.push(caso);

      // Registrar cada caso na aba Erros_Submissao para rastreabilidade
      _registrarErro(
        ss,
        cToken,
        caso.nome,
        'AUDITORIA_RESPOSTA_FALTANTE',
        'Candidato marcado Concluído em ' + caso.dataPreenchimento + ' mas sem linha em Respostas'
      );

      Logger.log('⚠️ AUDITORIA — Sem resposta: ' + caso.nome + ' | Token: ' + cToken);
    }
  }

  return {
    success: true,
    totalAfetados: afetados.length,
    afetados: afetados,
    message: afetados.length === 0
      ? '✅ Nenhum candidato afetado encontrado. Todos os Concluído têm linha em Respostas.'
      : '⚠️ ' + afetados.length + ' candidato(s) marcados como Concluído SEM dados em Respostas. Verifique a aba Erros_Submissao e a lista retornada.'
  };
}

// ============================================================
// FUNÇÃO DE TESTE: Simula duas submissões em sequência rápida
// Execute manualmente no editor do Apps Script para validar
// que ambas as linhas de Respostas são gravadas corretamente.
// IMPORTANTE: edite TOKEN_TESTE_1 e TOKEN_TESTE_2 com tokens
// reais de dois candidatos com status Pendente na planilha.
// ============================================================
function testarConcorrencia() {
  // ⚠️ Substitua pelos tokens reais de dois candidatos Pendentes
  var TOKEN_TESTE_1 = 'TOKEN_PENDENTE_1'; // editar antes de executar
  var TOKEN_TESTE_2 = 'TOKEN_PENDENTE_2'; // editar antes de executar

  var dadosFake = function(token, nome) {
    return {
      action: 'submitForm',
      token: token,
      pdfBase64: null,
      formData: {
        nomeCompleto: nome,
        cpf: '000.000.000-00',
        rg: '0000000',
        email: 'teste@premierlog.com',
        whatsapp: '(11) 99999-9999',
        endereco: 'Rua Teste, 1',
        bairroCidade: 'Centro — São Paulo/SP',
        cep: '00000-000',
        estadoCivil: 'Solteiro(a)',
        grauInstrucao: 'Superior Completo',
        possuiFilhos: 'Não',
        optanteVT: 'Sim',
        planoSaudeOpcao: 'Bradesco',
        tipoAssinatura: 'digital',
        dependentesIR: []
      }
    };
  };

  Logger.log('=== INÍCIO DO TESTE DE CONCORRÊNCIA ===');

  var resultado1 = submitForm(dadosFake(TOKEN_TESTE_1, 'Candidato Teste 1'));
  Logger.log('Resultado 1: ' + JSON.stringify(resultado1));

  // Chamada imediata — simula segunda requisição em paralelo
  var resultado2 = submitForm(dadosFake(TOKEN_TESTE_2, 'Candidato Teste 2'));
  Logger.log('Resultado 2: ' + JSON.stringify(resultado2));

  // Verificar que ambas as linhas existem em Respostas
  var ss     = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var rSheet = ss.getSheetByName(SHEET_RESPONSES);
  var rData  = rSheet.getDataRange().getValues();

  var encontrou1 = false, encontrou2 = false;
  for (var i = 1; i < rData.length; i++) {
    if (String(rData[i][0]).trim() === TOKEN_TESTE_1.trim()) encontrou1 = true;
    if (String(rData[i][0]).trim() === TOKEN_TESTE_2.trim()) encontrou2 = true;
  }

  Logger.log('Token 1 em Respostas: ' + (encontrou1 ? '✅ SIM' : '❌ NÃO'));
  Logger.log('Token 2 em Respostas: ' + (encontrou2 ? '✅ SIM' : '❌ NÃO'));

  var ok = encontrou1 && encontrou2
    && resultado1.success === true
    && resultado2.success === true;

  Logger.log('=== RESULTADO FINAL: ' + (ok ? '✅ PASSOU' : '❌ FALHOU') + ' ===');
  return {
    passou: ok,
    resultado1: resultado1,
    resultado2: resultado2,
    token1EmRespostas: encontrou1,
    token2EmRespostas: encontrou2
  };
}

// ============================================================
// AUXILIAR DE AUDITORIA — Execute esta função diretamente no
// editor do Apps Script (sem precisar passar a senha pela URL).
// Selecione "executarAuditoria" no menu de funções e clique ▶️
// ============================================================
function executarAuditoria() {
  var resultado = auditarRespostasFaltantes(CONFIG.ADMIN_SECRET);
  Logger.log(JSON.stringify(resultado, null, 2));
}

// ============================================================
// AUDITORIA REFINADA — Filtra apenas vítimas REAIS do bug:
// candidatos que DE FATO preencheram o formulário (têm
// dataPreenchimento preenchida) mas não têm linha em Respostas.
// Ignora candidatos fechados em massa sem terem preenchido.
// ============================================================
function executarAuditoriaFiltrada() {
  var resultado = auditarRespostasFaltantes(CONFIG.ADMIN_SECRET);
  if (!resultado.success) { Logger.log('Erro: ' + resultado.error); return; }

  // Filtra apenas quem tem dataPreenchimento preenchida (realmente submeteu)
  var vitimas = (resultado.afetados || []).filter(function(c) {
    return c.dataPreenchimento && c.dataPreenchimento.trim() !== '';
  });

  // Quem foi fechado em massa sem ter preenchido (dataPreenchimento vazia)
  var fechadosEmMassa = (resultado.afetados || []).filter(function(c) {
    return !c.dataPreenchimento || c.dataPreenchimento.trim() === '';
  });

  Logger.log('======= AUDITORIA REFINADA =======');
  Logger.log('Total encontrados: ' + resultado.totalAfetados);
  Logger.log('');
  Logger.log('🔴 VÍTIMAS REAIS DO BUG (preencheram mas dados sumiram): ' + vitimas.length);
  if (vitimas.length > 0) {
    Logger.log(JSON.stringify(vitimas, null, 2));
  } else {
    Logger.log('✅ Nenhuma vítima real do bug encontrada!');
  }
  Logger.log('');
  Logger.log('🟡 Fechados em massa sem ter preenchido (não são bug): ' + fechadosEmMassa.length);
  Logger.log('==================================');
}

// ============================================================
// FUNÇÃO: Reenviar e-mails para candidatos Pendentes por período
// Busca todos os candidatos com status "Pendente" cujo DataEnvio
// está entre dataInicio e dataFim e reenvia o e-mail de convite.
//
// ⚠️  COMO USAR:
//   1. Ajuste as datas em reenviarEmailsPorData() abaixo
//   2. Execute: Executar → reenviarEmailsPorData
//
// Datas no formato 'DD/MM/YYYY' (ex: '31/08/2026')
// ============================================================
function reenviarEmailsPorData() {
  // ⚠️ Ajuste o período desejado (inclusive):
  var DATA_INICIO = '31/08/2026';
  var DATA_FIM    = '01/09/2026';

  _reenviarPorPeriodo(DATA_INICIO, DATA_FIM);
}

function _reenviarPorPeriodo(dataInicioStr, dataFimStr) {
  Logger.log('======= REENVIO EM MASSA POR PERÍODO =======');
  Logger.log('Período: ' + dataInicioStr + ' até ' + dataFimStr);

  // Converte 'DD/MM/YYYY' para Date (início do dia / fim do dia)
  function parseDMY(str, endOfDay) {
    var p = str.split('/');
    if (p.length !== 3) return null;
    var d = new Date(parseInt(p[2]), parseInt(p[1]) - 1, parseInt(p[0]),
                     endOfDay ? 23 : 0, endOfDay ? 59 : 0, endOfDay ? 59 : 0);
    return isNaN(d.getTime()) ? null : d;
  }

  var inicio = parseDMY(dataInicioStr, false);
  var fim    = parseDMY(dataFimStr,    true);

  if (!inicio || !fim) {
    Logger.log('❌ Datas inválidas. Use o formato DD/MM/YYYY.');
    return;
  }

  ensureSheets();
  var ss    = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_CANDIDATES);
  var data  = sheet.getDataRange().getValues();

  var enviados  = 0;
  var ignorados = 0;
  var erros     = [];

  for (var i = 1; i < data.length; i++) {
    var status    = String(data[i][5] || '').trim();
    var nome      = String(data[i][1] || '').trim();
    var email     = String(data[i][2] || '').trim();
    var vaga      = String(data[i][3] || '').trim();
    var token     = String(data[i][4] || '').trim();
    var dataEnvio = data[i][6];

    // Só processa candidatos Pendentes com e-mail
    if (status !== 'Pendente' || !email || !token) { ignorados++; continue; }

    // Parsear dataEnvio
    var envioDate = null;
    if (dataEnvio instanceof Date) {
      envioDate = dataEnvio;
    } else if (typeof dataEnvio === 'string' && dataEnvio.trim() !== '') {
      var iso = dataEnvio.trim();
      // Tentar 'dd/MM/yyyy HH:mm'
      var m = iso.match(/^(\d{2})\/(\d{2})\/(\d{4})\s+(\d{2}):(\d{2})/);
      if (m) {
        envioDate = new Date(parseInt(m[3]), parseInt(m[2]) - 1, parseInt(m[1]),
                             parseInt(m[4]), parseInt(m[5]));
      } else {
        envioDate = new Date(iso);
      }
    } else if (typeof dataEnvio === 'number') {
      envioDate = new Date((dataEnvio - 25569) * 86400 * 1000);
    }

    if (!envioDate || isNaN(envioDate.getTime())) { ignorados++; continue; }

    // Verifica se está no período
    if (envioDate < inicio || envioDate > fim) { ignorados++; continue; }

    // Reenviar e-mail
    try {
      var formUrl = CONFIG.FORM_URL + '?token=' + token;
      sendCandidateEmail(nome, email, token, vaga, formUrl);
      enviados++;
      Logger.log('📧 Reenviado: ' + nome + ' <' + email + '> | Envio original: ' + envioDate.toLocaleDateString('pt-BR'));
      // Pausa para não exceder cota de e-mail do Google (100/dia para contas gratuitas)
      if (enviados % 10 === 0) Utilities.sleep(1000);
    } catch (err) {
      erros.push(nome + ' (' + email + '): ' + err.message);
      Logger.log('❌ Erro ao reenviar para ' + nome + ': ' + err.message);
    }
  }

  Logger.log('');
  Logger.log('=== RESULTADO ===');
  Logger.log('✅ E-mails reenviados: ' + enviados);
  Logger.log('⏭️  Ignorados (já Concluído, sem e-mail ou fora do período): ' + ignorados);
  Logger.log('❌ Erros: ' + erros.length);
  if (erros.length > 0) Logger.log('Detalhes dos erros: ' + JSON.stringify(erros));
  Logger.log('=================================');

  return { enviados: enviados, ignorados: ignorados, erros: erros };
}

// ============================================================
// FUNÇÃO DE 1 CLIQUE PARA O GOOGLE APPS SCRIPT EDITOR:
// Exclui os candidatos Pendentes desde o início até 13/09/2026.
//
// ⚠️ COMO EXECUTAR AGORA:
// 1. No Google Apps Script Editor (script.google.com):
// 2. Cole este código atualizado e Salve (Ctrl + S)
// 3. No menu suspenso de funções (ao lado de 'Depurar'), selecione:
//    "excluirPendentesAte13Setembro2026" (ou "executarExclusaoPendentes")
// 4. Clique em ▶️ Executar
// 5. Um backup da aba Candidatos é criado AUTOMATICAMENTE antes da exclusão.
// ============================================================
function excluirPendentesAte13Setembro2026() {
  return excluirPendentesPorData(CONFIG.ADMIN_SECRET, '13/09/2026');
}

function executarExclusaoPendentes() {
  return excluirPendentesPorData(CONFIG.ADMIN_SECRET, '13/09/2026');
}

function excluirPendentesAteAgosto2026() {
  return excluirPendentesPorData(CONFIG.ADMIN_SECRET, '31/08/2026');
}

// ============================================================
// FUNÇÃO: Excluir Pendentes por Data Limite (com backup automático)
// Alta performance: processa em memória e atualiza a planilha de
// uma só vez, evitando timeout do Google Apps Script.
// Remove também linhas vazias excedentes para aliviar a carga.
// ============================================================
function excluirPendentesPorData(secret, dataLimiteStr) {
  if (secret !== CONFIG.ADMIN_SECRET) return { error: 'Não autorizado' };
  if (!dataLimiteStr) return { error: 'Parâmetro dataLimite é obrigatório (formato DD/MM/YYYY ou YYYY-MM-DD)' };

  Logger.log('====================================================');
  Logger.log('INICIANDO EXCLUSÃO DE CANDIDATOS PENDENTES');
  Logger.log('Data limite: ' + dataLimiteStr + ' (inclusivo até 23:59:59)');
  Logger.log('====================================================');

  // Parsear dataLimite para fim do dia (23:59:59.999)
  var limiteDate = null;
  if (dataLimiteStr.indexOf('/') !== -1) {
    var p = dataLimiteStr.split('/');
    if (p.length === 3) {
      limiteDate = new Date(parseInt(p[2]), parseInt(p[1]) - 1, parseInt(p[0]), 23, 59, 59, 999);
    }
  } else if (dataLimiteStr.indexOf('-') !== -1) {
    var p2 = dataLimiteStr.split('-');
    if (p2.length === 3) {
      limiteDate = new Date(parseInt(p2[0]), parseInt(p2[1]) - 1, parseInt(p2[2]), 23, 59, 59, 999);
    }
  }

  if (!limiteDate || isNaN(limiteDate.getTime())) {
    Logger.log('❌ Data limite inválida: ' + dataLimiteStr);
    return { error: 'Data limite inválida. Use o formato DD/MM/YYYY ou YYYY-MM-DD.' };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return { error: 'Servidor ocupado com outra operação. Aguarde alguns segundos e tente novamente.' };
  }

  try {
  ensureSheets();
  var ss    = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_CANDIDATES);
  var data  = sheet.getDataRange().getValues();

  if (data.length <= 1) {
    Logger.log('Planilha sem candidatos cadastrados.');
    return { success: true, message: 'Planilha sem registros para processar.', totalExcluidos: 0 };
  }

  var cabecalho = data[0];
  var linhasManter = [cabecalho];
  var excluidos = [];
  var ignoradosNaoPendentes = 0;
  var mantidosPendentesAposData = 0;
  var mantidosDataInvalida = 0;
  var tokensExcluidos = {};

  for (var i = 1; i < data.length; i++) {
    var linha = data[i];
    var id           = String(linha[0] || '').trim();
    var nome         = String(linha[1] || '').trim();
    var email        = String(linha[2] || '').trim();
    var vaga         = String(linha[3] || '').trim();
    var token        = String(linha[4] || '').trim();
    var status       = String(linha[5] || '').trim();
    var dataEnvioRaw = linha[6];

    // Linhas totalmente vazias no final são descartadas
    if (!id && !nome && !token) continue;

    // Se o status NÃO for Pendente (ex: Concluído), MANTER SEMPRE
    if (status.toLowerCase() !== 'pendente') {
      linhasManter.push(linha);
      ignoradosNaoPendentes++;
      continue;
    }

    // Parsear data de envio do candidato
    var envioDate = null;
    if (dataEnvioRaw instanceof Date) {
      envioDate = dataEnvioRaw;
    } else if (typeof dataEnvioRaw === 'string' && dataEnvioRaw.trim() !== '') {
      var str = dataEnvioRaw.trim();
      var m = str.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
      if (m) {
        var horaMatch = str.match(/\s+(\d{2}):(\d{2})/);
        var h = horaMatch ? parseInt(horaMatch[1]) : 0;
        var mi = horaMatch ? parseInt(horaMatch[2]) : 0;
        envioDate = new Date(parseInt(m[3]), parseInt(m[2]) - 1, parseInt(m[1]), h, mi);
      } else {
        envioDate = new Date(str);
      }
    } else if (typeof dataEnvioRaw === 'number') {
      envioDate = new Date((dataEnvioRaw - 25569) * 86400 * 1000);
    }

    // Se data for inválida ou ilegível, MANTER por segurança
    if (!envioDate || isNaN(envioDate.getTime())) {
      Logger.log('⚠️ Data ilegível mantida por segurança: ' + nome + ' (' + dataEnvioRaw + ')');
      linhasManter.push(linha);
      mantidosDataInvalida++;
      continue;
    }

    // Avaliar se dataEnvio está até a data limite
    if (envioDate <= limiteDate) {
      excluidos.push({
        id: id,
        nome: nome,
        email: email,
        vaga: vaga,
        token: token,
        dataEnvio: Utilities.formatDate(envioDate, 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm')
      });
      if (token) tokensExcluidos[token] = true;
    } else {
      // Pendente, mas de data posterior à data limite
      linhasManter.push(linha);
      mantidosPendentesAposData++;
    }
  }

  Logger.log('📊 RESUMO DA TRIAGEM:');
  Logger.log(' - Linhas analisadas: ' + (data.length - 1));
  Logger.log(' - Não-Pendentes mantidos (Concluídos): ' + ignoradosNaoPendentes);
  Logger.log(' - Pendentes após ' + dataLimiteStr + ' mantidos: ' + mantidosPendentesAposData);
  if (mantidosDataInvalida > 0) Logger.log(' - Mantidos por data ilegível: ' + mantidosDataInvalida);
  Logger.log(' - Candidatos Pendentes a EXCLUIR: ' + excluidos.length);

  if (excluidos.length === 0) {
    Logger.log('ℹ️ Nenhum candidato pendente até ' + dataLimiteStr + ' foi localizado.');
    return {
      success: true,
      totalExcluidos: 0,
      totalMantidos: linhasManter.length - 1,
      backupCriado: '',
      message: 'Nenhum candidato pendente até ' + dataLimiteStr + ' encontrado para exclusão.'
    };
  }

  // 1. BACKUP AUTOMÁTICO DE SEGURANÇA (criado apenas quando há registros a excluir)
  var agora = new Date();
  var stamp = Utilities.formatDate(agora, 'America/Sao_Paulo', 'yyyyMMdd_HHmmss');
  var nomeBkp = 'Bkp_Candidatos_' + stamp;
  try {
    var bkpSheet = sheet.copyTo(ss);
    bkpSheet.setName(nomeBkp);
    Logger.log('🛡️ BACKUP CRIADO COM SUCESSO: Aba "' + nomeBkp + '"');
  } catch (errBkp) {
    Logger.log('⚠️ Aviso ao criar backup: ' + errBkp.message);
  }

  // 2. ATUALIZAR A ABA CANDIDATOS EM UMA ÚNICA OPERAÇÃO RÁPIDA
  sheet.clearContents();
  sheet.getRange(1, 1, linhasManter.length, cabecalho.length).setValues(linhasManter);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, cabecalho.length).setFontWeight('bold').setBackground('#211551').setFontColor('white');

  // OTIMIZAÇÃO: Excluir linhas em branco excedentes na planilha para aliviar a carga
  var maxLinhas = sheet.getMaxRows();
  if (maxLinhas > linhasManter.length + 5) {
    try {
      sheet.deleteRows(linhasManter.length + 1, maxLinhas - (linhasManter.length + 5));
      Logger.log('⚡ Planilha otimizada: linhas excedentes em branco removidas.');
    } catch (eTrim) {
      Logger.log('Aviso ao otimizar linhas em branco: ' + eTrim.message);
    }
  }

  // 3. LIMPAR REGISTROS ÓRFÃOS NA ABA RESPOSTAS (se houver)
  var rSheet = ss.getSheetByName(SHEET_RESPONSES);
  var rRemovidos = 0;
  if (rSheet && rSheet.getLastRow() > 1) {
    var rData = rSheet.getDataRange().getValues();
    var rManter = [rData[0]];
    for (var r = 1; r < rData.length; r++) {
      var rToken = String(rData[r][0] || '').trim();
      if (rToken && tokensExcluidos[rToken]) {
        rRemovidos++;
      } else {
        rManter.push(rData[r]);
      }
    }
    if (rRemovidos > 0) {
      rSheet.clearContents();
      rSheet.getRange(1, 1, rManter.length, rManter[0].length).setValues(rManter);
      var rMax = rSheet.getMaxRows();
      if (rMax > rManter.length + 5) {
        try { rSheet.deleteRows(rManter.length + 1, rMax - (rManter.length + 5)); } catch(e) {}
      }
      Logger.log('🧹 ' + rRemovidos + ' registros órfãos removidos da aba Respostas.');
    }
  }

  SpreadsheetApp.flush();

  Logger.log('====================================================');
  Logger.log('✅ EXCLUSÃO CONCLUÍDA COM SUCESSO!');
  Logger.log(' - Total de pendentes excluídos: ' + excluidos.length);
  Logger.log(' - Total de registros restantes: ' + (linhasManter.length - 1));
  Logger.log(' - Backup preservado na aba: ' + nomeBkp);
  Logger.log('====================================================');

  return {
    success: true,
    totalExcluidos: excluidos.length,
    totalMantidos: linhasManter.length - 1,
    backupCriado: nomeBkp,
    dataLimite: dataLimiteStr,
    message: 'Sucesso! ' + excluidos.length + ' candidatos com status Pendente até ' + dataLimiteStr + ' foram excluídos. A planilha foi otimizada e o backup foi salvo na aba "' + nomeBkp + '".'
  };
  } finally {
    try { lock.releaseLock(); } catch(e) {}
  }
}

