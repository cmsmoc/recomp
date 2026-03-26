// ============================================================
// CONSELHO MUNICIPAL DE SAÚDE — SISTEMA DE RECOMPOSIÇÃO v2.0
// Code.gs — Google Apps Script Backend
// ============================================================

const SPREADSHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();

// ────────────────────────────────────────────────────────────
// ROTEAMENTO PRINCIPAL
// ────────────────────────────────────────────────────────────

function doGet(e) {
  const action = e.parameter.action;
  let result;
  try {
    switch (action) {
      case "getDashboard":         result = getDashboard();                      break;
      case "getEntidades":         result = getEntidades();                      break;
      case "getConselheiros":      result = getConselheiros();                   break;
      case "getInscricoes":        result = getInscricoes();                     break;
      case "getInconsistencias":   result = getInconsistencias();                break;
      case "getConfig":            result = getConfig();                         break;
      case "validarSenha":         result = validarSenha(e.parameter.senha);    break;
      case "getRenovacoes":        result = getRenovacoes();                     break;
      case "getAvaliacoes":        result = getAvaliacoes();                     break;
      case "getRegrasInconsistencias": result = getRegrasInconsistencias();      break;
      case "getStatusManuais":     result = getStatusManuais();                  break;
      case "healthCheck":          result = healthCheck();                       break;
      default:                     result = { erro: "Ação inválida: " + action };
    }
  } catch (err) {
    result = { erro: err.message, stack: err.stack };
  }
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let result;
  try {
    const data = JSON.parse(e.postData.contents);
    switch (data.action) {
      case "saveAvaliacao":        result = saveAvaliacao(data);                 break;
      case "saveConfig":           result = saveConfig(data);                   break;
      case "saveAnotacao":         result = saveAnotacao(data);                 break;
      case "saveRegraInconsistencia": result = saveRegraInconsistencia(data);   break;
      case "saveStatusManual":     result = saveStatusManual(data);             break;
      default:                     result = { erro: "Ação inválida" };
    }
  } catch (err) {
    result = { erro: err.message };
  }
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ────────────────────────────────────────────────────────────
// SETUP 2.0 — cria TODAS as abas necessárias
// ────────────────────────────────────────────────────────────

function setupConfig2() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const criadas = [];
  const jaExistiam = [];

  // ── ABA: config ──
  let cfg = ss.getSheetByName("config");
  if (!cfg) {
    cfg = ss.insertSheet("config");
    cfg.appendRow(["chave", "valor", "descricao"]);
    cfg.appendRow(["senha_admin",       "cms2024",        "Senha do painel admin"]);
    cfg.appendRow(["total_cadeiras",    "32",             "Total de vagas no conselho"]);
    cfg.appendRow(["municipio",         "Montes Claros",  "Nome do município"]);
    cfg.appendRow(["uf",                "MG",             "UF"]);
    cfg.appendRow(["ano_mandato",       "2024-2026",      "Período do mandato"]);
    cfg.appendRow(["cadeiras_usuarios", "16",             "Cadeiras do segmento Usuário"]);
    cfg.appendRow(["cadeiras_trabalhadores","8",          "Cadeiras do segmento Trabalhador"]);
    cfg.appendRow(["cadeiras_gestores", "8",              "Cadeiras do segmento Gestor/Prestador"]);
    cfg.appendRow(["ultima_atualizacao",new Date().toISOString(), "Última atualização"]);
    criadas.push("config");
  } else { jaExistiam.push("config"); }

  // ── ABA: avaliacoes ──
  let aval = ss.getSheetByName("avaliacoes");
  if (!aval) {
    aval = ss.insertSheet("avaliacoes");
    aval.appendRow(["entidade","timestamp","autor","nota","anotacao"]);
    criadas.push("avaliacoes");
  } else { jaExistiam.push("avaliacoes"); }

  // ── ABA: regras_inconsistencias ──
  // Cada linha = uma regra que pode ser ligada/desligada com parâmetros
  let regras = ss.getSheetByName("regras_inconsistencias");
  if (!regras) {
    regras = ss.insertSheet("regras_inconsistencias");
    regras.appendRow([
      "id", "nome", "descricao", "ativa", "severidade",
      "param1_nome", "param1_valor",
      "param2_nome", "param2_valor"
    ]);
    // Regras padrão
    const linhasRegras = [
      ["CPF_DUPLICADO",      "CPF Duplicado",              "Detecta CPF igual em mais de uma renovação",                            "SIM", "CRITICO",  "",                 "",  "",              ""],
      ["MANDATO_INVALIDO",   "Mandato Inválido",           "Conselheiro com 2º mandato tentando renovar",                          "SIM", "CRITICO",  "mandatos_max",     "2", "",              ""],
      ["DADOS_FALTANTES",    "Dados Faltantes",            "Renovação sem titular, suplente, ofício ou declaração",                 "SIM", "ALERTA",   "",                 "",  "",              ""],
      ["CNPJ_INVALIDO",      "CNPJ Inválido",              "CNPJ com formato inválido (deve ter 14 dígitos)",                       "SIM", "ALERTA",   "",                 "",  "",              ""],
      ["DOCS_FALTANTES",     "Docs Faltantes (Inscrição)", "Inscrição com documentos obrigatórios ausentes",                       "SIM", "ALERTA",   "",                 "",  "",              ""],
      ["SEM_RESPOSTA",       "Sem Resposta",               "Entidade da lista mestre sem renovação nem inscrição",                  "SIM", "INFO",     "",                 "",  "",              ""],
      ["CLS_MULTIPLAS_CADEIRAS","CLS com múltiplas cadeiras","Valida que CLS Ind ocupa no máximo 3 cadeiras (regra de exceção)",    "SIM", "ALERTA",   "cls_ind_max",      "3", "cls_ind_nome",  "CLS Ind"],
      ["PRESTADOR_SEM_PAR",  "Prestador sem par",          "Cadeira T/S de prestador sem o par correspondente preenchido",         "SIM", "ALERTA",   "",                 "",  "",              ""],
      ["TITULAR_EXERCE_DIRECAO","Titular exerce direção",  "Titular indicado que também exerce direção na entidade",               "SIM", "ALERTA",   "",                 "",  "",              ""],
    ];
    linhasRegras.forEach(r => regras.appendRow(r));
    criadas.push("regras_inconsistencias");
  } else { jaExistiam.push("regras_inconsistencias"); }

  // ── ABA: status_manual ──
  // Permite sobrescrever o status automático de uma entidade + observação/tooltip
  let statusManual = ss.getSheetByName("status_manual");
  if (!statusManual) {
    statusManual = ss.insertSheet("status_manual");
    statusManual.appendRow([
      "entidade", "status_manual", "observacao", "autor", "timestamp"
    ]);
    // Linha de exemplo (comentada como guia)
    statusManual.appendRow([
      "EXEMPLO — apague esta linha",
      "COMPLETO",
      "Observação que aparece como tooltip no card da entidade",
      "admin",
      new Date().toISOString()
    ]);
    criadas.push("status_manual");
  } else { jaExistiam.push("status_manual"); }

  // ── ABA: cadeiras ──
  // Define os IDs únicos de cada cadeira, com regras de tipo A/B ou T/S
  let cadeiras = ss.getSheetByName("cadeiras");
  if (!cadeiras) {
    cadeiras = ss.insertSheet("cadeiras");
    cadeiras.appendRow([
      "ID_CADEIRA", "SEGMENTO", "SUBTIPO", "TIPO_PAR", "ENTIDADE_TITULAR", "ENTIDADE_SUPLENTE",
      "OBSERVACAO"
    ]);
    // Cadeiras padrão (par A/B = mesma entidade para titular e suplente)
    // Cadeiras T/S = entidades diferentes para titular e suplente
    // PRESTADORES — 6 cadeiras individuais (T/S)
    const cadeirasPadrao = [
      ["ID-P1-T","GESTOR/PRESTADOR","PRESTADOR","T/S","Fundação de Saúde Dilson de Quadros Godinho (HDG)","Associação de Pais e Amigos dos Excepcionais (APAE)","Par PRESTADOR 1"],
      ["ID-P1-S","GESTOR/PRESTADOR","PRESTADOR","T/S","Fundação de Saúde Dilson de Quadros Godinho (HDG)","Associação de Pais e Amigos dos Excepcionais (APAE)","Par PRESTADOR 1"],
      ["ID-P2-T","GESTOR/PRESTADOR","PRESTADOR","T/S","Grupo de Apoio à Prevenção e aos Portadores da AIDS (GRAPPA)","Associação Sociedade Educacional Mendonça e Silva (Capelo Gaivota)","Par PRESTADOR 2"],
      ["ID-P2-S","GESTOR/PRESTADOR","PRESTADOR","T/S","Grupo de Apoio à Prevenção e aos Portadores da AIDS (GRAPPA)","Associação Sociedade Educacional Mendonça e Silva (Capelo Gaivota)","Par PRESTADOR 2"],
      ["ID-P3-T","GESTOR/PRESTADOR","PRESTADOR","T/S","Irmandade Nossa Senhora das Mercês de Montes Claros – Santa Casa (HSC)","Fundação Clarice Albuquerque (Vovó Clarice)","Par PRESTADOR 3"],
      ["ID-P3-S","GESTOR/PRESTADOR","PRESTADOR","T/S","Irmandade Nossa Senhora das Mercês de Montes Claros – Santa Casa (HSC)","Fundação Clarice Albuquerque (Vovó Clarice)","Par PRESTADOR 3"],
      // USUÁRIOS — 6 cadeiras individuais (T/S), CLS Ind ocupa 3 excepcionalmente
      ["ID-U1-T","USUARIO","USUARIO","T/S","Conselho Local de Saúde Independência (CLS Ind)","Conselho Local de Saúde Independência (CLS Ind)","Par USUARIO 1 — exceção: mesmo CLS"],
      ["ID-U1-S","USUARIO","USUARIO","T/S","Conselho Local de Saúde Independência (CLS Ind)","Conselho Local de Saúde Independência (CLS Ind)","Par USUARIO 1 — exceção: mesmo CLS"],
      ["ID-U2-T","USUARIO","USUARIO","T/S","Conselho Local de Saúde Grande Renascença (CLS Ren)","Conselho Local de Saúde Independência (CLS Ind)","Par USUARIO 2"],
      ["ID-U2-S","USUARIO","USUARIO","T/S","Conselho Local de Saúde Grande Renascença (CLS Ren)","Conselho Local de Saúde Independência (CLS Ind)","Par USUARIO 2"],
      ["ID-U3-T","USUARIO","USUARIO","T/S","Conselho Local de Saúde Jardim Primavera II (CLS JD PR. II)","Conselho Local de Saúde Bela Vista/ Vila Atlântida (CLS Bl.V/V. Atl)","Par USUARIO 3"],
      ["ID-U3-S","USUARIO","USUARIO","T/S","Conselho Local de Saúde Jardim Primavera II (CLS JD PR. II)","Conselho Local de Saúde Bela Vista/ Vila Atlântida (CLS Bl.V/V. Atl)","Par USUARIO 3"],
    ];
    cadeirasPadrao.forEach(r => cadeiras.appendRow(r));
    criadas.push("cadeiras");
  } else { jaExistiam.push("cadeiras"); }

  // ── Adicionar coluna ID_CADEIRA em todosconselheiros (se não existir) ──
  let consSheet = ss.getSheetByName("todosconselheiros");
  let idCadeiraAdicionado = false;
  if (consSheet) {
    const headers = consSheet.getRange(1, 1, 1, consSheet.getLastColumn()).getValues()[0];
    if (!headers.includes("ID_CADEIRA")) {
      consSheet.insertColumnAfter(consSheet.getLastColumn());
      consSheet.getRange(1, consSheet.getLastColumn()).setValue("ID_CADEIRA");
      idCadeiraAdicionado = true;
    }
    // Também adiciona SUBTIPO se não existir
    const headers2 = consSheet.getRange(1, 1, 1, consSheet.getLastColumn()).getValues()[0];
    if (!headers2.includes("SUBTIPO")) {
      consSheet.insertColumnAfter(consSheet.getLastColumn());
      consSheet.getRange(1, consSheet.getLastColumn()).setValue("SUBTIPO");
    }
  }

  return {
    ok: true,
    mensagem: "setupConfig2 concluído",
    criadas: criadas,
    jaExistiam: jaExistiam,
    idCadeiraAdicionado: idCadeiraAdicionado,
    instrucoes: [
      "1. Preencha a coluna ID_CADEIRA em 'todosconselheiros' conforme a aba 'cadeiras'",
      "2. Preencha a coluna SUBTIPO com GESTOR ou PRESTADOR para o segmento GESTOR/PRESTADOR",
      "3. Na aba 'regras_inconsistencias', altere 'SIM'/'NÃO' na coluna 'ativa' para ligar/desligar regras",
      "4. Em 'status_manual', adicione linhas para sobrescrever o status automático de entidades",
      "5. Apague a linha de EXEMPLO em 'status_manual' antes de usar"
    ]
  };
}

// Alias para compatibilidade com o nome antigo
function setupConfig() {
  return setupConfig2();
}

// ────────────────────────────────────────────────────────────
// HEALTH CHECK — diagnóstico completo do sistema
// ────────────────────────────────────────────────────────────

function healthCheck() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const checks = [];
  const abasObrigatorias = [
    { nome: "config",               desc: "Configurações do sistema" },
    { nome: "todosconselheiros",    desc: "Lista de conselheiros atuais" },
    { nome: "entidades",            desc: "Lista mestre de entidades" },
    { nome: "renovacoes",           desc: "Respostas do formulário de renovação" },
    { nome: "inscritos",            desc: "Novas inscrições" },
    { nome: "avaliacoes",           desc: "Anotações da comissão" },
    { nome: "regras_inconsistencias", desc: "Regras de inconsistência (v2)" },
    { nome: "status_manual",        desc: "Status manuais de entidades (v2)" },
    { nome: "cadeiras",             desc: "Mapeamento de IDs de cadeiras (v2)" },
  ];

  // 1. Verificar abas
  abasObrigatorias.forEach(aba => {
    const sheet = ss.getSheetByName(aba.nome);
    if (!sheet) {
      checks.push({ tipo: "ABA_AUSENTE", ok: false, item: aba.nome, descricao: `Aba "${aba.nome}" não existe — execute setupConfig2()`, detalhe: aba.desc });
    } else {
      const nLinhas = Math.max(0, sheet.getLastRow() - 1);
      checks.push({ tipo: "ABA_OK", ok: true, item: aba.nome, descricao: `Aba "${aba.nome}" encontrada`, detalhe: `${nLinhas} linhas de dados` });
    }
  });

  // 2. Verificar colunas obrigatórias em todosconselheiros
  const consSheet = ss.getSheetByName("todosconselheiros");
  if (consSheet) {
    const colsObrig = ["SEGMENTO","ENTIDADE","CADEIRA","NOME","EMAIL","TELEFONE","RG","CPF","ENDERECO","MANDATO"];
    const colsV2 = ["ID_CADEIRA","SUBTIPO"];
    const headers = consSheet.getLastColumn() > 0
      ? consSheet.getRange(1,1,1,consSheet.getLastColumn()).getValues()[0].map(h=>String(h).trim())
      : [];
    colsObrig.forEach(col => {
      if (!headers.includes(col)) {
        checks.push({ tipo: "COLUNA_AUSENTE", ok: false, item: "todosconselheiros."+col, descricao: `Coluna obrigatória "${col}" ausente`, detalhe: "Necessária para funcionamento" });
      }
    });
    colsV2.forEach(col => {
      const presente = headers.includes(col);
      checks.push({ tipo: presente ? "COLUNA_V2_OK" : "COLUNA_V2_AUSENTE", ok: presente, item: "todosconselheiros."+col, descricao: presente ? `Coluna v2 "${col}" presente` : `Coluna v2 "${col}" ausente — execute setupConfig2()`, detalhe: "Funcionalidade nova v2" });
    });
  }

  // 3. Verificar config obrigatória
  const cfg = getConfigMap();
  const keysObrig = ["senha_admin","total_cadeiras","municipio","ano_mandato"];
  keysObrig.forEach(k => {
    const val = cfg[k];
    checks.push({ tipo: val ? "CONFIG_OK" : "CONFIG_AUSENTE", ok: !!val, item: "config."+k, descricao: val ? `Config "${k}" = "${val}"` : `Config "${k}" não definida`, detalhe: "" });
  });

  // 4. Contagens rápidas
  let contagens = {};
  try {
    const cons = getConselheiros();
    const ent  = getEntidades();
    const inc  = getInscricoes();
    contagens = {
      conselheiros:  cons.total,
      aptos:         cons.aptos,
      impedidos:     cons.impedidos,
      entidades:     ent.resumo.total,
      completo:      ent.resumo.completo,
      semResposta:   ent.resumo.semResposta,
      inscricoes:    inc.resumo.total
    };
    checks.push({ tipo: "CONTAGENS_OK", ok: true, item: "contagens", descricao: "Contagens calculadas com sucesso", detalhe: JSON.stringify(contagens) });
  } catch(err) {
    checks.push({ tipo: "CONTAGENS_ERRO", ok: false, item: "contagens", descricao: "Erro ao calcular contagens: " + err.message, detalhe: err.stack });
  }

  // 5. Verificar regras de inconsistência
  const regrasSheet = ss.getSheetByName("regras_inconsistencias");
  if (regrasSheet && regrasSheet.getLastRow() > 1) {
    const nRegras = regrasSheet.getLastRow() - 1;
    const regrasDados = getSheetData("regras_inconsistencias");
    const ativas = regrasDados.filter(r => String(r["ativa"]||"").toUpperCase() === "SIM").length;
    checks.push({ tipo: "REGRAS_OK", ok: true, item: "regras_inconsistencias", descricao: `${nRegras} regras encontradas`, detalhe: `${ativas} ativas / ${nRegras - ativas} desativadas` });
  }

  // 6. Verificar status manuais
  const smSheet = ss.getSheetByName("status_manual");
  if (smSheet && smSheet.getLastRow() > 1) {
    const smDados = getSheetData("status_manual");
    const reais = smDados.filter(r => String(r["entidade"]||"").indexOf("EXEMPLO") === -1);
    checks.push({ tipo: "STATUS_MANUAL_OK", ok: true, item: "status_manual", descricao: `${reais.length} status manuais configurados`, detalhe: "" });
  }

  const totalChecks = checks.length;
  const erros = checks.filter(c => !c.ok).length;
  const avisos = checks.filter(c => !c.ok && c.tipo.includes("V2")).length;

  return {
    ok: erros === 0,
    resumo: {
      total: totalChecks,
      ok: totalChecks - erros,
      erros: erros - avisos,
      avisos: avisos
    },
    contagens: contagens,
    checks: checks,
    timestamp: new Date().toISOString()
  };
}

// ────────────────────────────────────────────────────────────
// HELPERS DE LEITURA DE ABAS
// ────────────────────────────────────────────────────────────

function getSheetData(nomeAba) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(nomeAba);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0].map(h => String(h).trim());
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i] !== undefined ? row[i] : ""; });
    return obj;
  });
}

function getConfigMap() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName("config");
  if (!sheet) return {};
  const data = sheet.getDataRange().getValues();
  const map = {};
  data.slice(1).forEach(row => {
    if (row[0]) map[String(row[0]).trim()] = String(row[1] || "").trim();
  });
  return map;
}

// ────────────────────────────────────────────────────────────
// REGRAS DE INCONSISTÊNCIAS — leitura e gravação
// ────────────────────────────────────────────────────────────

function getRegrasInconsistencias() {
  const rows = getSheetData("regras_inconsistencias");
  const regras = rows.map(r => ({
    id:           String(r["id"]           || "").trim(),
    nome:         String(r["nome"]         || "").trim(),
    descricao:    String(r["descricao"]    || "").trim(),
    ativa:        String(r["ativa"]        || "NÃO").trim().toUpperCase() === "SIM",
    severidade:   String(r["severidade"]   || "ALERTA").trim(),
    param1Nome:   String(r["param1_nome"]  || "").trim(),
    param1Valor:  String(r["param1_valor"] || "").trim(),
    param2Nome:   String(r["param2_nome"]  || "").trim(),
    param2Valor:  String(r["param2_valor"] || "").trim(),
  }));
  return { ok: true, total: regras.length, regras: regras };
}

function saveRegraInconsistencia(data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName("regras_inconsistencias");
  if (!sheet) return { ok: false, erro: "Aba regras_inconsistencias não encontrada" };
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === data.id) {
      // Colunas: id(0), nome(1), descricao(2), ativa(3), severidade(4), p1n(5), p1v(6), p2n(7), p2v(8)
      if (data.ativa !== undefined)      sheet.getRange(i+1, 4).setValue(data.ativa ? "SIM" : "NÃO");
      if (data.severidade !== undefined) sheet.getRange(i+1, 5).setValue(data.severidade);
      if (data.param1Valor !== undefined) sheet.getRange(i+1, 7).setValue(data.param1Valor);
      if (data.param2Valor !== undefined) sheet.getRange(i+1, 9).setValue(data.param2Valor);
      return { ok: true };
    }
  }
  return { ok: false, erro: "Regra não encontrada: " + data.id };
}

// ────────────────────────────────────────────────────────────
// STATUS MANUAL — leitura e gravação
// ────────────────────────────────────────────────────────────

function getStatusManuais() {
  const rows = getSheetData("status_manual");
  const mapa = {};
  rows.forEach(r => {
    const ent = String(r["entidade"] || "").trim();
    if (ent && ent.indexOf("EXEMPLO") === -1) {
      mapa[normalizar(ent)] = {
        entidade:     ent,
        statusManual: String(r["status_manual"] || "").trim(),
        observacao:   String(r["observacao"]    || "").trim(),
        autor:        String(r["autor"]         || "").trim(),
        timestamp:    String(r["timestamp"]     || "").trim()
      };
    }
  });
  return { ok: true, total: Object.keys(mapa).length, statusManuais: mapa };
}

function saveStatusManual(data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName("status_manual");
  if (!sheet) return { ok: false, erro: "Aba status_manual não encontrada. Execute setupConfig2()." };
  const ts = new Date().toISOString();
  const rows = sheet.getDataRange().getValues();
  // Atualizar se já existe
  for (let i = 1; i < rows.length; i++) {
    if (normalizar(String(rows[i][0])) === normalizar(data.entidade)) {
      sheet.getRange(i+1, 2).setValue(data.statusManual || "");
      sheet.getRange(i+1, 3).setValue(data.observacao   || "");
      sheet.getRange(i+1, 4).setValue(data.autor        || "admin");
      sheet.getRange(i+1, 5).setValue(ts);
      return { ok: true, acao: "atualizado", timestamp: ts };
    }
  }
  // Inserir novo
  sheet.appendRow([data.entidade, data.statusManual || "", data.observacao || "", data.autor || "admin", ts]);
  return { ok: true, acao: "inserido", timestamp: ts };
}

// ────────────────────────────────────────────────────────────
// VALIDAÇÕES
// ────────────────────────────────────────────────────────────

function validarCNPJ(cnpj) {
  if (!cnpj) return false;
  const limpo = String(cnpj).replace(/\D/g, "");
  return limpo.length === 14;
}

function validarCPF(cpf) {
  if (!cpf) return false;
  const limpo = String(cpf).replace(/\D/g, "");
  return limpo.length === 11;
}

function mascararDado(dado) {
  if (!dado) return "";
  const s = String(dado).replace(/\D/g, "");
  if (s.length === 0) return "***";
  return s.substring(0, 3) + "." + "***" + "." + "***-" + s.substring(s.length - 2);
}

function mascararEndereco(end) {
  if (!end) return "";
  const partes = String(end).split(",");
  return partes[0] + ", ***";
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: getConfig
// ────────────────────────────────────────────────────────────

function getConfig() {
  const cfg = getConfigMap();
  const safe = Object.assign({}, cfg);
  delete safe.senha_admin;
  return { ok: true, config: safe };
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: validarSenha
// ────────────────────────────────────────────────────────────

function validarSenha(senha) {
  const cfg = getConfigMap();
  const senhaCorreta = cfg.senha_admin || "cms2024";
  return { ok: senha === senhaCorreta, valido: senha === senhaCorreta };
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: getConselheiros (com subtipo GESTOR/PRESTADOR e ID_CADEIRA)
// ────────────────────────────────────────────────────────────

function getConselheiros() {
  const rows = getSheetData("todosconselheiros");
  const statusManuaisResult = getStatusManuais();
  const smMapa = statusManuaisResult.statusManuais || {};

  const conselheiros = rows
    .filter(r => r["NOME"] && String(r["NOME"]).trim() !== "")
    .map(r => {
      const mandato  = parseInt(r["MANDATO"]) || 1;
      const impedido = mandato >= 2;
      const segmento = String(r["SEGMENTO"] || "").trim();
      const entidade = String(r["ENTIDADE"] || "").trim();

      // Subtipo: lê da coluna SUBTIPO se existir, ou infere pelo segmento
      let subtipo = String(r["SUBTIPO"] || "").trim().toUpperCase();
      if (!subtipo && segmento.toUpperCase().includes("GESTOR")) {
        subtipo = "GESTOR";
      }

      // Status manual tem prioridade sobre automático
      const smKey = normalizar(entidade);
      const sm = smMapa[smKey];

      return {
        segmento:   segmento,
        subtipo:    subtipo || "",
        entidade:   entidade,
        cadeira:    String(r["CADEIRA"]     || "").trim(),
        idCadeira:  String(r["ID_CADEIRA"]  || "").trim(),
        nome:       String(r["NOME"]        || "").trim(),
        email:      String(r["EMAIL"]       || "").trim(),
        telefone:   String(r["TELEFONE"]    || "").trim(),
        rg:         mascararDado(r["RG"]),
        cpf:        mascararDado(r["CPF"]),
        endereco:   mascararEndereco(r["ENDERECO"]),
        mandato:    mandato,
        impedido:   impedido,
        status:     impedido ? "IMPEDIDO" : "APTO",
        statusManual:  sm ? sm.statusManual : null,
        observacao:    sm ? sm.observacao   : null
      };
    });

  const segmentos = {};
  conselheiros.forEach(c => {
    if (!segmentos[c.segmento]) segmentos[c.segmento] = 0;
    segmentos[c.segmento]++;
  });

  // Contagem por subtipo
  const subtipos = {};
  conselheiros.forEach(c => {
    if (c.subtipo) {
      if (!subtipos[c.subtipo]) subtipos[c.subtipo] = 0;
      subtipos[c.subtipo]++;
    }
  });

  return {
    ok: true,
    total:      conselheiros.length,
    impedidos:  conselheiros.filter(c => c.impedido).length,
    aptos:      conselheiros.filter(c => !c.impedido).length,
    segmentos:  segmentos,
    subtipos:   subtipos,
    conselheiros: conselheiros
  };
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: getRenovacoes
// ────────────────────────────────────────────────────────────

function getRenovacoes() {
  const rows = getSheetData("renovacoes");
  const conselheiros = getSheetData("todosconselheiros");

  const renovacoes = rows.map(r => {
    const nomeEntidade = String(r["Nome completo da entidade"] || r["Nome fantasia"] || "").trim();
    const titularNome  = String(r["Titular Nome"] || "").trim();
    const suplNome     = String(r["Suplente Nome"] || "").trim();
    const oficioLink   = String(r["Ofício"] || "").trim();
    const confOficio   = String(r["Confirmação Ofício"] || "").trim().toUpperCase();
    const declaracao   = String(r["Declaração"] || "").trim();

    const consAtual = conselheiros.find(c =>
      normalizar(c["ENTIDADE"]) === normalizar(nomeEntidade)
    );
    const mandatoAtual = consAtual ? (parseInt(consAtual["MANDATO"]) || 1) : 1;
    const impedido = mandatoAtual >= 2;
    const oficioOk = confOficio === "SIM" || confOficio === "S" || oficioLink !== "";

    let substituicao = "nenhuma";
    if (consAtual) {
      const titularAtual = String(consAtual["NOME"] || "").trim();
      const titMudou = titularNome !== "" && normalizar(titularNome) !== normalizar(titularAtual);
      const supMudou = suplNome    !== "" && normalizar(suplNome)    !== normalizar(titularAtual);
      if (titMudou && supMudou) substituicao = "total";
      else if (titMudou || supMudou) substituicao = "parcial";
    }

    const nomeDeclarante  = String(r["Nome Declarante"]  || "").trim();
    const cargoDeclarante = String(r["Cargo Declarante"] || "").trim();
    const docCompleto = oficioOk && declaracao !== "" && nomeDeclarante !== "";

    let statusRenovacao;
    if (impedido) statusRenovacao = "IMPEDIDO";
    else if (docCompleto && titularNome !== "" && suplNome !== "") statusRenovacao = "COMPLETO";
    else if (titularNome !== "" || suplNome !== "" || oficioOk) statusRenovacao = "PENDENTE";
    else statusRenovacao = "NAO_RESPONDEU";

    return {
      carimbo:       r["Carimbo de data/hora"] || "",
      entidade:      nomeEntidade,
      nomeFantasia:  String(r["Nome fantasia"]  || "").trim(),
      sigla:         String(r["Sigla"]          || "").trim(),
      cnpj:          String(r["CNPJ"]           || "").trim(),
      telefone:      String(r["Telefone"]       || "").trim(),
      email:         String(r["Email"]          || "").trim(),
      area:          String(r["Área atuação"]   || "").trim(),
      diretor:       String(r["Diretor"]        || "").trim(),
      titular: {
        nome:         titularNome,
        telefone:     String(r["Titular Telefone"]      || "").trim(),
        email:        String(r["Titular Email"]         || "").trim(),
        rg:           mascararDado(r["Titular RG"]),
        cpf:          mascararDado(r["Titular CPF"]),
        nascimento:   String(r["Titular Nascimento"]    || "").trim(),
        endereco:     mascararEndereco(r["Titular Endereço"]),
        exerceDirecao:String(r["Titular exerce direção"] || "").trim()
      },
      suplente: {
        nome:         suplNome,
        telefone:     String(r["Suplente Telefone"]     || "").trim(),
        email:        String(r["Suplente Email"]        || "").trim(),
        rg:           mascararDado(r["Suplente RG"]),
        cpf:          mascararDado(r["Suplente CPF"]),
        nascimento:   String(r["Suplente Nascimento"]   || "").trim(),
        endereco:     mascararEndereco(r["Suplente Endereço"])
      },
      oficio:             oficioLink,
      confirmacaoOficio:  confOficio,
      declaracao:         declaracao,
      nomeDeclarante:     nomeDeclarante,
      cargoDeclarante:    cargoDeclarante,
      mandatoAtual:       mandatoAtual,
      impedido:           impedido,
      oficioOk:           oficioOk,
      substituicao:       substituicao,
      status:             statusRenovacao
    };
  });

  return { ok: true, total: renovacoes.length, renovacoes: renovacoes };
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: getEntidades (com status manual + tooltip)
// ────────────────────────────────────────────────────────────

function getEntidades() {
  const entAba    = getSheetData("entidades");
  const renovacoes = getRenovacoes();
  const renMap    = {};
  (renovacoes.renovacoes || []).forEach(r => { renMap[normalizar(r.entidade)] = r; });

  const inscricoes = getInscricoes();
  const inscMap   = {};
  (inscricoes.inscricoes || []).forEach(i => { inscMap[normalizar(i.nomeInstituicao)] = i; });

  const conselheiros = getConselheiros();
  const consMap = {};
  (conselheiros.conselheiros || []).forEach(c => { consMap[normalizar(c.entidade)] = c; });

  const avaliacoes = getAvaliacoes();
  const avalMap = {};
  (avaliacoes.avaliacoes || []).forEach(a => {
    if (!avalMap[normalizar(a.entidade)]) avalMap[normalizar(a.entidade)] = [];
    avalMap[normalizar(a.entidade)].push(a);
  });

  const smResult = getStatusManuais();
  const smMapa   = smResult.statusManuais || {};

  const entidades = entAba
    .filter(r => r["Nome da entidade"] && String(r["Nome da entidade"]).trim() !== "")
    .map((r, idx) => {
      const nome  = String(r["Nome da entidade"]).trim();
      const chave = normalizar(nome);
      const ren   = renMap[chave];
      const ins   = inscMap[chave];
      const cons  = consMap[chave];
      const avals = avalMap[chave] || [];
      const sm    = smMapa[chave];

      // Status automático
      let statusAuto;
      if (ren) statusAuto = ren.status;
      else if (ins) statusAuto = ins.statusGeral;
      else statusAuto = "SEM_RESPOSTA";

      // Status manual tem prioridade
      const status      = sm ? sm.statusManual : statusAuto;
      const observacao  = sm ? sm.observacao   : null;
      const statusFonte = sm ? "MANUAL"        : "AUTOMATICO";

      return {
        id:          idx + 1,
        nome:        nome,
        status:      status,
        statusAuto:  statusAuto,
        statusFonte: statusFonte,
        observacao:  observacao,
        renovacao:   ren  || null,
        inscricao:   ins  || null,
        conselheiro: cons ? {
          segmento:  cons.segmento,
          subtipo:   cons.subtipo,
          cadeira:   cons.cadeira,
          idCadeira: cons.idCadeira,
          mandato:   cons.mandato,
          impedido:  cons.impedido
        } : null,
        avaliacoes:      avals,
        ultimaAvaliacao: avals.length > 0 ? avals[avals.length - 1] : null
      };
    });

  const resumo = {
    total:       entidades.length,
    completo:    entidades.filter(e => e.status === "COMPLETO").length,
    pendente:    entidades.filter(e => e.status === "PENDENTE").length,
    impedido:    entidades.filter(e => e.status === "IMPEDIDO").length,
    semResposta: entidades.filter(e => e.status === "SEM_RESPOSTA" || e.status === "NAO_RESPONDEU").length,
    manuais:     entidades.filter(e => e.statusFonte === "MANUAL").length
  };

  return { ok: true, resumo: resumo, entidades: entidades };
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: getInscricoes
// ────────────────────────────────────────────────────────────

function getInscricoes() {
  const rows = getSheetData("inscritos");
  const inscricoes = rows.map(r => {
    const docs = {
      estatuto:       String(r["Estatuto"]       || "").trim(),
      ataFundacao:    String(r["Ata Fundação"]    || "").trim(),
      ataEleicao:     String(r["Ata Eleição"]     || "").trim(),
      docCNPJ:        String(r["Doc CNPJ"]        || "").trim(),
      utilidadePubl:  String(r["Utilidade Pública"]|| "").trim(),
      docsPresidente: String(r["Docs Presidente"] || "").trim()
    };
    const docsOk        = Object.values(docs).filter(v => v !== "").length;
    const totalDocs     = Object.keys(docs).length;
    const docsCompletos = docsOk === totalDocs;
    const docsFaltantes = Object.entries(docs).filter(([k,v]) => v === "").map(([k]) => k);
    const cnpjValido    = validarCNPJ(r["CNPJ"]);
    const segmento      = String(r["Segmento"] || "").trim();

    let statusGeral;
    if (docsCompletos && cnpjValido) statusGeral = "COMPLETO";
    else if (docsOk > 0) statusGeral = "INCOMPLETO";
    else statusGeral = "PENDENTE";

    return {
      carimbo:         r["Carimbo"] || "",
      nomeInstituicao: String(r["Nome Instituição"] || "").trim(),
      cnpj:            String(r["CNPJ"]             || "").trim(),
      cnpjValido:      cnpjValido,
      fundacao:        String(r["Fundação"]          || "").trim(),
      endereco:        mascararEndereco(r["Endereço"]),
      cep:             String(r["CEP"]               || "").trim(),
      telefone:        String(r["Telefone"]          || "").trim(),
      email:           String(r["Email"]             || "").trim(),
      segmento:        segmento,
      diretor:         String(r["Diretor"]           || "").trim(),
      telDiretor:      String(r["Tel Diretor"]       || "").trim(),
      emailDiretor:    String(r["Email Diretor"]     || "").trim(),
      links:           String(r["Links"]             || "").trim(),
      docs:            docs,
      docsOk:          docsOk,
      totalDocs:       totalDocs,
      docsCompletos:   docsCompletos,
      docsFaltantes:   docsFaltantes,
      statusGeral:     statusGeral
    };
  });

  const resumo = {
    total:      inscricoes.length,
    completo:   inscricoes.filter(i => i.statusGeral === "COMPLETO").length,
    incompleto: inscricoes.filter(i => i.statusGeral === "INCOMPLETO").length,
    pendente:   inscricoes.filter(i => i.statusGeral === "PENDENTE").length
  };

  return { ok: true, resumo: resumo, inscricoes: inscricoes };
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: getInconsistencias (com regras controláveis)
// ────────────────────────────────────────────────────────────

function getInconsistencias() {
  const problemas = [];

  // Carregar regras ativas com seus parâmetros
  let regrasMap = {};
  try {
    const regrasResult = getRegrasInconsistencias();
    (regrasResult.regras || []).forEach(r => { regrasMap[r.id] = r; });
  } catch(e) {
    // Se não tem a aba, usar defaults
    ["CPF_DUPLICADO","MANDATO_INVALIDO","DADOS_FALTANTES","CNPJ_INVALIDO","DOCS_FALTANTES","SEM_RESPOSTA",
     "CLS_MULTIPLAS_CADEIRAS","PRESTADOR_SEM_PAR","TITULAR_EXERCE_DIRECAO"].forEach(id => {
      regrasMap[id] = { id, ativa: true, severidade: id === "SEM_RESPOSTA" ? "INFO" : "ALERTA" };
    });
  }

  const regraAtiva   = (id) => regrasMap[id] ? regrasMap[id].ativa : true;
  const regraSev     = (id) => regrasMap[id] ? (regrasMap[id].severidade || "ALERTA") : "ALERTA";
  const regraParam   = (id, n) => {
    const r = regrasMap[id];
    if (!r) return null;
    if (n === 1) return r.param1Valor || null;
    if (n === 2) return r.param2Valor || null;
    return null;
  };

  const renovacoes   = getRenovacoes().renovacoes   || [];
  const conselheiros = getConselheiros().conselheiros || [];
  const inscricoes   = getInscricoes().inscricoes   || [];

  // ── 1. CPF Duplicado ──
  if (regraAtiva("CPF_DUPLICADO")) {
    const rowsRen = getSheetData("renovacoes");
    const cpfsRen = {};
    rowsRen.forEach(r => {
      const cpfT = String(r["Titular CPF"]  || "").replace(/\D/g, "");
      const cpfS = String(r["Suplente CPF"] || "").replace(/\D/g, "");
      const ent  = String(r["Nome completo da entidade"] || "").trim();
      if (cpfT && cpfT.length === 11) {
        if (cpfsRen[cpfT]) {
          problemas.push({ tipo:"CPF_DUPLICADO", severidade: regraSev("CPF_DUPLICADO"),
            descricao: `CPF do titular de "${ent}" já usado em "${cpfsRen[cpfT]}"`, entidade: ent });
        } else { cpfsRen[cpfT] = ent; }
      }
      if (cpfS && cpfS.length === 11) {
        if (cpfsRen[cpfS]) {
          problemas.push({ tipo:"CPF_DUPLICADO", severidade: regraSev("CPF_DUPLICADO"),
            descricao: `CPF do suplente de "${ent}" já usado em "${cpfsRen[cpfS]}"`, entidade: ent });
        } else { cpfsRen[cpfS] = ent; }
      }
    });
  }

  // ── 2. Mandato inválido ──
  if (regraAtiva("MANDATO_INVALIDO")) {
    const mandatosMax = parseInt(regraParam("MANDATO_INVALIDO", 1)) || 2;
    renovacoes.forEach(r => {
      if (r.impedido && r.status !== "IMPEDIDO") {
        problemas.push({ tipo:"MANDATO_INVALIDO", severidade: regraSev("MANDATO_INVALIDO"),
          descricao: `Entidade "${r.entidade}" tem conselheiro com mandato ${r.mandatoAtual} (impedido de recondução, máx. ${mandatosMax})`,
          entidade: r.entidade });
      }
    });
  }

  // ── 3. Dados faltantes nas renovações ──
  if (regraAtiva("DADOS_FALTANTES")) {
    renovacoes.forEach(r => {
      const faltantes = [];
      if (!r.titular.nome)  faltantes.push("nome do titular");
      if (!r.suplente.nome) faltantes.push("nome do suplente");
      if (!r.oficioOk)      faltantes.push("ofício confirmado");
      if (!r.declaracao)    faltantes.push("declaração");
      if (faltantes.length > 0) {
        problemas.push({ tipo:"DADOS_FALTANTES", severidade: regraSev("DADOS_FALTANTES"),
          descricao: `Renovação de "${r.entidade}" incompleta: faltam ${faltantes.join(", ")}`,
          entidade: r.entidade, faltantes: faltantes });
      }
    });
  }

  // ── 4. CNPJ inválido ──
  if (regraAtiva("CNPJ_INVALIDO")) {
    [...renovacoes, ...inscricoes].forEach(item => {
      const nome = item.entidade || item.nomeInstituicao;
      if (item.cnpj && !validarCNPJ(item.cnpj)) {
        problemas.push({ tipo:"CNPJ_INVALIDO", severidade: regraSev("CNPJ_INVALIDO"),
          descricao: `CNPJ inválido para "${nome}": ${item.cnpj}`, entidade: nome });
      }
    });
  }

  // ── 5. Docs faltantes nas inscrições ──
  if (regraAtiva("DOCS_FALTANTES")) {
    inscricoes.forEach(i => {
      if (i.docsFaltantes && i.docsFaltantes.length > 0) {
        problemas.push({ tipo:"DOCS_FALTANTES", severidade: regraSev("DOCS_FALTANTES"),
          descricao: `Inscrição de "${i.nomeInstituicao}" sem: ${i.docsFaltantes.join(", ")}`,
          entidade: i.nomeInstituicao, faltantes: i.docsFaltantes });
      }
    });
  }

  // ── 6. Sem resposta ──
  if (regraAtiva("SEM_RESPOSTA")) {
    const entidades = getSheetData("entidades")
      .map(r => String(r["Nome da entidade"] || "").trim()).filter(n => n !== "");
    const comResposta = new Set([
      ...renovacoes.map(r => normalizar(r.entidade)),
      ...inscricoes.map(i => normalizar(i.nomeInstituicao))
    ]);
    entidades.forEach(nome => {
      if (!comResposta.has(normalizar(nome))) {
        problemas.push({ tipo:"SEM_RESPOSTA", severidade: regraSev("SEM_RESPOSTA"),
          descricao: `Entidade "${nome}" ainda não respondeu`, entidade: nome });
      }
    });
  }

  // ── 7. CLS Ind com múltiplas cadeiras ──
  if (regraAtiva("CLS_MULTIPLAS_CADEIRAS")) {
    const clsMax  = parseInt(regraParam("CLS_MULTIPLAS_CADEIRAS", 1)) || 3;
    const clsNome = regraParam("CLS_MULTIPLAS_CADEIRAS", 2) || "CLS Ind";
    const clsCons = conselheiros.filter(c => normalizar(c.entidade).includes(normalizar(clsNome)));
    if (clsCons.length > clsMax) {
      problemas.push({ tipo:"CLS_MULTIPLAS_CADEIRAS", severidade: regraSev("CLS_MULTIPLAS_CADEIRAS"),
        descricao: `"${clsNome}" ocupa ${clsCons.length} cadeiras (limite de exceção: ${clsMax}). Verifique se é intencional.`,
        entidade: clsNome });
    }
  }

  // ── 8. Prestador sem par ──
  if (regraAtiva("PRESTADOR_SEM_PAR")) {
    // Verifica cadeiras T/S de prestadores: para cada ID-Px, deve existir T e S
    const cadeirasPares = {};
    conselheiros.forEach(c => {
      const id = c.idCadeira || "";
      if (id.match(/^ID-P\d+-(T|S)$/)) {
        const base = id.replace(/-[TS]$/, "");
        if (!cadeirasPares[base]) cadeirasPares[base] = { T: null, S: null };
        const tipo = id.endsWith("-T") ? "T" : "S";
        cadeirasPares[base][tipo] = c;
      }
    });
    Object.entries(cadeirasPares).forEach(([base, par]) => {
      if (!par.T) problemas.push({ tipo:"PRESTADOR_SEM_PAR", severidade: regraSev("PRESTADOR_SEM_PAR"),
        descricao: `Cadeira titular (${base}-T) sem conselheiro cadastrado`, entidade: base });
      if (!par.S) problemas.push({ tipo:"PRESTADOR_SEM_PAR", severidade: regraSev("PRESTADOR_SEM_PAR"),
        descricao: `Cadeira suplente (${base}-S) sem conselheiro cadastrado`, entidade: base });
    });
  }

  // ── 9. Titular exerce direção ──
  if (regraAtiva("TITULAR_EXERCE_DIRECAO")) {
    renovacoes.forEach(r => {
      const ex = String(r.titular?.exerceDirecao || "").toUpperCase();
      if (ex === "SIM" || ex === "S") {
        problemas.push({ tipo:"TITULAR_EXERCE_DIRECAO", severidade: regraSev("TITULAR_EXERCE_DIRECAO"),
          descricao: `Titular indicado por "${r.entidade}" exerce direção na entidade — verificar impedimento`,
          entidade: r.entidade });
      }
    });
  }

  const resumo = {
    total:   problemas.length,
    critico: problemas.filter(p => p.severidade === "CRITICO").length,
    alerta:  problemas.filter(p => p.severidade === "ALERTA").length,
    info:    problemas.filter(p => p.severidade === "INFO").length
  };

  return { ok: true, resumo: resumo, inconsistencias: problemas };
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: getDashboard
// ────────────────────────────────────────────────────────────

function getDashboard() {
  const cfg        = getConfigMap();
  const entResult  = getEntidades();
  const consResult = getConselheiros();
  const incResult  = getInconsistencias();
  const renResult  = getRenovacoes();
  const insResult  = getInscricoes();

  const totalCadeiras = parseInt(cfg.total_cadeiras) || 32;
  const completos     = entResult.resumo.completo || 0;
  const progresso     = totalCadeiras > 0 ? Math.round((completos / totalCadeiras) * 100) : 0;

  const fases = [
    { fase: "Envio de ofícios",      status: "CONCLUIDO",    data: "" },
    { fase: "Recebimento respostas", status: "EM_ANDAMENTO", data: "" },
    { fase: "Análise documental",    status: "PENDENTE",     data: "" },
    { fase: "Homologação",           status: "PENDENTE",     data: "" }
  ];

  const segmentoMap = {};
  (consResult.conselheiros || []).forEach(c => {
    if (!segmentoMap[c.segmento]) segmentoMap[c.segmento] = 0;
    segmentoMap[c.segmento]++;
  });

  const substituicoes = { nenhuma: 0, parcial: 0, total: 0 };
  (renResult.renovacoes || []).forEach(r => {
    substituicoes[r.substituicao] = (substituicoes[r.substituicao] || 0) + 1;
  });

  return {
    ok: true,
    municipio:       cfg.municipio   || "Município",
    anoMandato:      cfg.ano_mandato || "2024-2026",
    dataAtualizacao: new Date().toISOString(),
    totais: {
      cadeiras:        totalCadeiras,
      entidades:       entResult.resumo.total,
      completos:       completos,
      pendentes:       entResult.resumo.pendente,
      impedidos:       consResult.impedidos,
      semResposta:     entResult.resumo.semResposta,
      inscricoes:      insResult.resumo.total,
      inconsistencias: incResult.resumo.total,
      manuais:         entResult.resumo.manuais
    },
    progresso:     progresso,
    fases:         fases,
    segmentos:     segmentoMap,
    subtipos:      consResult.subtipos || {},
    substituicoes: substituicoes,
    alertas: {
      criticos: incResult.resumo.critico,
      alertas:  incResult.resumo.alerta,
      info:     incResult.resumo.info,
      itens:    (incResult.inconsistencias || []).filter(i => i.severidade !== "INFO").slice(0, 5)
    }
  };
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: getAvaliacoes
// ────────────────────────────────────────────────────────────

function getAvaliacoes() {
  const rows = getSheetData("avaliacoes");
  const avaliacoes = rows.map(r => ({
    entidade:  String(r["entidade"]  || "").trim(),
    timestamp: String(r["timestamp"] || "").trim(),
    autor:     String(r["autor"]     || "").trim(),
    nota:      String(r["nota"]      || "").trim(),
    anotacao:  String(r["anotacao"]  || "").trim()
  }));
  return { ok: true, total: avaliacoes.length, avaliacoes: avaliacoes };
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: saveAvaliacao
// ────────────────────────────────────────────────────────────

function saveAvaliacao(data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName("avaliacoes");
  if (!sheet) {
    sheet = ss.insertSheet("avaliacoes");
    sheet.appendRow(["entidade","timestamp","autor","nota","anotacao"]);
  }
  const ts = new Date().toISOString();
  sheet.appendRow([data.entidade||"", ts, data.autor||"admin", data.nota||"", data.anotacao||""]);
  return { ok: true, timestamp: ts };
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: saveConfig
// ────────────────────────────────────────────────────────────

function saveConfig(data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName("config");
  if (!sheet) { setupConfig2(); sheet = ss.getSheetByName("config"); }
  const rows = sheet.getDataRange().getValues();
  let encontrou = false;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.chave) {
      sheet.getRange(i+1, 2).setValue(data.valor);
      encontrou = true; break;
    }
  }
  if (!encontrou) sheet.appendRow([data.chave, data.valor, ""]);
  return { ok: true };
}

// ────────────────────────────────────────────────────────────
// FUNÇÃO: saveAnotacao
// ────────────────────────────────────────────────────────────

function saveAnotacao(data) {
  return saveAvaliacao({
    entidade: data.entidade, autor: data.autor || "admin",
    nota: data.nota || "", anotacao: data.anotacao || ""
  });
}

// ────────────────────────────────────────────────────────────
// UTILITÁRIOS
// ────────────────────────────────────────────────────────────

function normalizar(str) {
  return String(str || "").trim().toLowerCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, " ");
}

// ────────────────────────────────────────────────────────────
// TESTES / DEBUG LOCAL
// ────────────────────────────────────────────────────────────

function testar() {
  Logger.log(JSON.stringify(getDashboard(), null, 2));
}

function testarHealthCheck() {
  Logger.log(JSON.stringify(healthCheck(), null, 2));
}

function testarRegras() {
  Logger.log(JSON.stringify(getRegrasInconsistencias(), null, 2));
}

function rodarSetup() {
  Logger.log(JSON.stringify(setupConfig2(), null, 2));
}
