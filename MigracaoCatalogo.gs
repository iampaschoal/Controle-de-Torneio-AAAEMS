function obterCatalogoIntermed2026AAAEMS_() {
  return [
    ["Futebol de Campo", "Coletivo", "Chaveamento"],
    ["Futsal Masc", "Coletivo", "Chaveamento"],
    ["Futsal Fem", "Coletivo", "Chaveamento"],
    ["Basquete Masc", "Coletivo", "Chaveamento"],
    ["Basquete Fem", "Coletivo", "Chaveamento"],
    ["Handebol Masc", "Coletivo", "Chaveamento"],
    ["Handebol Fem", "Coletivo", "Chaveamento"],
    ["Vôlei Masc", "Coletivo", "Chaveamento"],
    ["Vôlei Fem", "Coletivo", "Chaveamento"],
    ["Judô Masc", "Coletivo", "Resultados por categoria"],
    ["Judô Fem", "Coletivo", "Resultados por categoria"],
    ["Pebolim Masc", "Coletivo", "Chaveamento"],
    ["Pebolim Fem", "Coletivo", "Chaveamento"],
    ["Peteca Masc", "Coletivo", "Chaveamento"],
    ["Peteca Fem", "Coletivo", "Chaveamento"],
    ["Tênis de Mesa Masc", "Individual", "Chaveamento"],
    ["Tênis de Mesa Fem", "Individual", "Chaveamento"],
    ["Sinuca Masc", "Individual", "Chaveamento"],
    ["Sinuca Fem", "Individual", "Chaveamento"],
    ["Tênis de Campo Masc", "Individual", "Chaveamento"],
    ["Tênis de Campo Fem", "Individual", "Chaveamento"],
    ["Atletismo Masc", "Individual", "Resultados por prova"],
    ["Atletismo Fem", "Individual", "Resultados por prova"],
    ["Natação Masc", "Individual", "Resultados por prova"],
    ["Natação Fem", "Individual", "Resultados por prova"],
    ["Xadrez", "Individual", "Classificação manual"]
  ];
}

function planejarMigracaoCatalogoAAAEMS_(atuais, confirmacoes) {
  const catalogo = obterCatalogoIntermed2026AAAEMS_();
  const porNome = new Map();
  const porConfirmacao = new Map();

  for (const linha of atuais) {
    const nome = linha[0];
    if (!nome) continue;
    if (porNome.has(nome)) throw new Error("Modalidade repetida em Configurações: " + nome);
    porNome.set(nome, linha);
  }

  for (const [nome, valor] of confirmacoes) {
    if (!porNome.has(nome)) continue;
    if (porConfirmacao.has(nome)) throw new Error("Confirmação repetida em Cenário Atual: " + nome);
    porConfirmacao.set(nome, valor);
  }

  const novas = [];
  const preservadas = [];
  const formatosAlterados = [];
  for (const [nome, grupo, formato] of catalogo) {
    const anterior = porNome.get(nome);
    if (!anterior) {
      novas.push({ nome, grupo, formato });
      continue;
    }

    const alterouFormato = anterior[2] !== formato;
    preservadas.push({
      nome,
      confirmadaAntes: porConfirmacao.get(nome) === true,
      requerNovaConfirmacao: alterouFormato
    });
    if (alterouFormato) {
      formatosAlterados.push({ nome, anterior: anterior[2], novo: formato });
    }
  }

  const nomesNovos = new Set(catalogo.map(([nome]) => nome));
  return {
    total: catalogo.length,
    coletivas: catalogo.filter(([, grupo]) => grupo === "Coletivo").length,
    individuais: catalogo.filter(([, grupo]) => grupo === "Individual").length,
    novas,
    preservadas,
    formatosAlterados,
    abasAntigasPreservadas: [...porNome.keys()].filter(nome => !nomesNovos.has(nome))
  };
}

function conferirMigracaoCatalogoIntermed2026AAAEMS() {
  const planilha = abrirPlanilhaPainelAAAEMS_();
  const configuracoes = planilha.getSheetByName("Configurações");
  const cenarioAtual = planilha.getSheetByName("Cenário Atual");
  const atuais = configuracoes.getRange(
    AAAEMS_CONFIG.linhaInicial, 1, AAAEMS_CONFIG.modalidades.length, 7
  ).getValues();
  const confirmacoes = cenarioAtual.getRange(5, 10, 26, 2).getValues();

  Logger.log(JSON.stringify(planejarMigracaoCatalogoAAAEMS_(atuais, confirmacoes), null, 2));
}

function montarTabelasCatalogoIntermedAAAEMS_(tabelasAntigas) {
  const catalogo = obterCatalogoIntermed2026AAAEMS_();
  const blocos = [
    { origem: 19, destino: 300, largura: 7 },
    { origem: 44, destino: 330, largura: 7 },
    { origem: 94, destino: 360, largura: 10 },
    { origem: 117, destino: 390, largura: 12 }
  ];

  return blocos.map((bloco, indice) => {
    const antigas = tabelasAntigas[indice];
    const porNome = new Map(antigas.map((linha, i) => [linha[0], { linha, indice: i }]));
    if (antigas.length !== 19 || porNome.size !== antigas.length || porNome.has("")) {
      throw new Error("Confira os nomes da tabela antiga com cabeçalho na linha " + bloco.origem + ".");
    }

    const linhas = catalogo.map(([nome, grupo, formato]) => {
      const antiga = porNome.get(nome);
      const chave = formato === "Chaveamento";
      const emEspera = /^(Atletismo|Natação) /.test(nome);
      const padroes = [
        [nome, grupo, formato, !emEspera, chave ? "Oitavas" : "", chave ? "Não" : "", false],
        [nome, "", "", "", "", "", ""],
        [nome, "Padrão", "Padrão", "Padrão", "", "", "", "", "", ""],
        [nome, "Conforme fase", "", "", "", "Padrão", "Padrão", "Padrão", "", "", "", ""]
      ];
      const valores = antiga ? [...antiga.linha] : padroes[indice];
      if (indice === 0) {
        valores[1] = grupo;
        valores[2] = formato;
        if (!chave) {
          valores[4] = "";
          valores[5] = "";
        }
      }
      return { valores, linhaModelo: bloco.origem + 1 + (antiga?.indice ?? 0) };
    });

    return { ...bloco, linhas };
  });
}

function prepararTabelasCatalogoIntermed2026AAAEMS() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  const aba = planilha.getSheetByName("Configurações");
  const blocosOriginais = [[20, 7], [45, 7], [95, 10], [118, 12]];
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  try {
    const tabelasAntigas = blocosOriginais.map(([linha, largura]) => {
      const faixa = aba.getRange(linha, 1, 19, largura);
      const formulas = faixa.getFormulas();
      return faixa.getValues().map((linhaValores, i) =>
        linhaValores.map((valor, j) => formulas[i][j] || valor)
      );
    });
    const blocos = montarTabelasCatalogoIntermedAAAEMS_(tabelasAntigas);
    const destino = aba.getRange("A300:L416");
    if (!destino.isBlank() || destino.isPartOfMerge()) {
      throw new Error("A área A300:L416 já está ocupada. Nenhuma tabela foi escrita.");
    }

    const sheetId = aba.getSheetId();
    const reqs = [];
    function faixa(linha, largura) {
      return {
        sheetId, startRowIndex: linha - 1, endRowIndex: linha,
        startColumnIndex: 0, endColumnIndex: largura
      };
    }
    function copiar(origem, destino, largura, pasteType) {
      reqs.push({ copyPaste: {
        source: faixa(origem, largura), destination: faixa(destino, largura), pasteType
      } });
    }
    function celula(valor) {
      if (typeof valor === "boolean") return { userEnteredValue: { boolValue: valor } };
      if (typeof valor === "number") return { userEnteredValue: { numberValue: valor } };
      if (valor === "") return {};
      if (typeof valor !== "string") throw new Error("Valor inesperado na configuração antiga.");
      return { userEnteredValue: valor.startsWith("=")
        ? { formulaValue: valor } : { stringValue: valor } };
    }

    for (const bloco of blocos) {
      copiar(bloco.origem, bloco.destino, bloco.largura, "PASTE_NORMAL");
      bloco.linhas.forEach(({ linhaModelo }, i) => {
        copiar(linhaModelo, bloco.destino + 1 + i, bloco.largura, "PASTE_FORMAT");
        copiar(linhaModelo, bloco.destino + 1 + i, bloco.largura, "PASTE_DATA_VALIDATION");
      });
      if (bloco.destino === 300) {
        reqs.push({ setDataValidation: {
          range: {
            sheetId, startRowIndex: 300, endRowIndex: 326,
            startColumnIndex: 2, endColumnIndex: 3
          },
          rule: {
            condition: {
              type: "ONE_OF_LIST",
              values: [...new Set(obterCatalogoIntermed2026AAAEMS_().map(linha => linha[2]))]
                .map(userEnteredValue => ({ userEnteredValue }))
            },
            strict: true,
            showCustomUi: true
          }
        } });
      }
      reqs.push({ updateCells: {
        start: { sheetId, rowIndex: bloco.destino, columnIndex: 0 },
        rows: bloco.linhas.map(({ valores }) => ({ values: valores.map(celula) })),
        fields: "userEnteredValue"
      } });
    }

    Sheets.Spreadsheets.batchUpdate({ requests: reqs }, planilha.getId());
    Logger.log("OK — quatro tabelas preparadas em Configurações!A300:L416. O catálogo atual continua em uso.");
  } finally {
    lock.releaseLock();
  }
}

function montarConfirmacoesMigradasAAAEMS_(atuais, confirmacoes) {
  const plano = planejarMigracaoCatalogoAAAEMS_(atuais, confirmacoes);
  const porNome = new Map(plano.preservadas.map(item => [item.nome, item]));
  return obterCatalogoIntermed2026AAAEMS_().map(([nome]) => {
    const anterior = porNome.get(nome);
    return [nome, Boolean(anterior?.confirmadaAntes && !anterior.requerNovaConfirmacao)];
  });
}

function prepararConfirmacoesCatalogoIntermed2026AAAEMS() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  const configuracoes = planilha.getSheetByName("Configurações");
  const cenario = planilha.getSheetByName("Cenário Atual");
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  try {
    const catalogo = obterCatalogoIntermed2026AAAEMS_();
    const staged = configuracoes.getRange(301, 1, catalogo.length, 3).getValues();
    if (staged.some((linha, i) => linha.join("\t") !== catalogo[i].join("\t"))) {
      throw new Error("Prepare e confira o novo catálogo em Configurações antes das confirmações.");
    }

    const antigas = configuracoes.getRange("A20:G38").getValues();
    const confirmacoes = cenario.getRange("J5:K23").getValues();
    const novas = montarConfirmacoesMigradasAAAEMS_(antigas, confirmacoes);
    const destino = cenario.getRange(42, 14, novas.length + 1, 2);
    if (!destino.isBlank() || destino.isPartOfMerge()) {
      throw new Error("Cenário Atual!N42:O68 já está ocupado. Nenhuma confirmação foi alterada.");
    }

    const range = {
      sheetId: cenario.getSheetId(),
      startRowIndex: 42, endRowIndex: 42 + novas.length,
      startColumnIndex: 14, endColumnIndex: 15
    };
    Sheets.Spreadsheets.batchUpdate({ requests: [
      { updateCells: {
        start: { sheetId: range.sheetId, rowIndex: 41, columnIndex: 13 },
        rows: [
          { values: ["Modalidade", "Resultados oficiais"].map(stringValue => ({
            userEnteredValue: { stringValue },
            userEnteredFormat: { textFormat: { bold: true } }
          })) },
          ...novas.map(([nome, confirmado]) => ({ values: [
            { userEnteredValue: { stringValue: nome } },
            { userEnteredValue: { boolValue: confirmado } }
          ] }))
        ],
        fields: "userEnteredValue,userEnteredFormat.textFormat.bold"
      } },
      { setDataValidation: { range, rule: { condition: { type: "BOOLEAN" }, strict: true } } }
    ] }, planilha.getId());

    Logger.log("OK — 26 confirmações preparadas em Cenário Atual!N43:O68 por nome, sem alterar as caixas em K.");
  } finally {
    lock.releaseLock();
  }
}

function ativarCatalogoIntermed2026AAAEMS() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  const configuracoes = planilha.getSheetByName("Configurações");
  const cenario = planilha.getSheetByName("Cenário Atual");
  const catalogo = obterCatalogoIntermed2026AAAEMS_();
  const nomes = catalogo.map(([nome]) => nome);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const dados = configuracoes.getRange(301, 1, nomes.length, 4).getValues();
    if (dados.some((linha, i) =>
      linha.slice(0, 3).join("\t") !== catalogo[i].join("\t") || typeof linha[3] !== "boolean"
    )) throw new Error("Confira o novo catálogo em Configurações!A301:D326.");

    for (const linha of [331, 361, 391]) {
      const tabela = configuracoes.getRange(linha, 1, nomes.length, 1).getValues();
      if (tabela.some(([nome], i) => nome !== nomes[i])) {
        throw new Error("As modalidades estão fora de ordem na tabela que começa em A" + linha + ".");
      }
    }

    const confirmacoes = cenario.getRange(43, 14, nomes.length, 2).getValues();
    const porNome = new Map(confirmacoes);
    if (porNome.size !== nomes.length || nomes.some(nome => typeof porNome.get(nome) !== "boolean")) {
      throw new Error("As 26 confirmações precisam corresponder ao catálogo em Cenário Atual!N43:O68.");
    }

    const marcador = configuracoes.getRange("M300");
    const valor = marcador.getValue();
    if (valor === "INTERMED_2026") {
      Logger.log("O catálogo Intermed 2026 já está ativo.");
      return;
    }
    if (valor !== "" || marcador.getFormula()) {
      throw new Error("Configurações!M300 está ocupada. O catálogo anterior continua em uso.");
    }

    marcador.setValue("INTERMED_2026");
    SpreadsheetApp.flush();
    Logger.log("OK — catálogo Intermed 2026 ativo no painel e no chaveamento.");
  } finally {
    lock.releaseLock();
  }
}

function prepararAbasCatalogoIntermed2026AAAEMS() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  const configuracoes = planilha.getSheetByName("Configurações");
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    if (configuracoes.getRange("M300").getValue() !== "INTERMED_2026") {
      throw new Error("Ative o catálogo Intermed 2026 antes de preparar as abas.");
    }

    const criadas = [];
    for (const [nome, grupo, formato] of obterCatalogoIntermed2026AAAEMS_()) {
      if (planilha.getSheetByName(nome)) continue;

      const aba = planilha.insertSheet(nome);
      const categoria = grupo === "Coletivo" ? "coletivo" : "individual";
      const cor = AAAEMS.cores[categoria];
      configurarAba(aba, nome, categoria);
      aba.setTabColor(cor);

      if (formato !== "Chaveamento") {
        const primeiraColuna = formato === "Resultados por categoria" ? "Categoria" : "Prova";
        const colunas = formato === "Classificação manual"
          ? ["Colocação", "Atlética", "Status", "Observações", "", "", "", ""]
          : [primeiraColuna, "Atlética", "Atleta", "Resultado", "Colocação", "Pontos da prova", "Status", "Observações"];
        criarCabecalho(aba, colunas, cor);
        if (formato === "Resultados por categoria") {
          aba.getRange("F4").setValue("Pontos da categoria");
        }
      }

      criadas.push(nome);
    }

    SpreadsheetApp.flush();
    Logger.log("OK — " + criadas.length + " abas criadas." +
      (criadas.length ? " " + criadas.join(", ") : " Todas as abas já existem."));
  } finally {
    lock.releaseLock();
  }
}

function prepararClassificacaoXadrezAAAEMS() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  const configuracoes = planilha.getSheetByName("Configurações");
  const aba = planilha.getSheetByName("Xadrez");
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const config = obterFaixaCatalogoModalidadesAAAEMS_(configuracoes).getValues()
      .find(([nome]) => nome === "Xadrez");
    if (!aba || config?.[2] !== "Classificação manual") {
      throw new Error("Ative o catálogo com o Xadrez no formato Classificação manual.");
    }

    const destino = aba.getRange("Q4:R10");
    if (!destino.isBlank() || destino.isPartOfMerge()) {
      throw new Error("Xadrez!Q4:R10 está ocupado. A aba não foi alterada.");
    }

    const nomes = Object.keys(obterAtleticasChaveAAAEMS(planilha));
    if (!nomes.length) throw new Error("Cadastre as atléticas ativas antes de preparar o Xadrez.");

    const sheetId = aba.getSheetId();
    const rows = [
      { values: ["Colocação", "Atlética"].map(stringValue => ({
        userEnteredValue: { stringValue },
        userEnteredFormat: { textFormat: { bold: true } }
      })) },
      ...Array.from({ length: 6 }, (_, i) => ({
        values: [{ userEnteredValue: { numberValue: i + 1 } }, {}]
      }))
    ];

    Sheets.Spreadsheets.batchUpdate({ requests: [
      { updateCells: {
        start: { sheetId, rowIndex: 3, columnIndex: 16 },
        rows, fields: "userEnteredValue,userEnteredFormat.textFormat.bold"
      } },
      { setDataValidation: {
        range: { sheetId, startRowIndex: 4, endRowIndex: 10, startColumnIndex: 17, endColumnIndex: 18 },
        rule: {
          condition: { type: "ONE_OF_LIST", values: nomes.map(userEnteredValue => ({ userEnteredValue })) },
          strict: true, showCustomUi: true
        }
      } }
    ] }, planilha.getId());

    Logger.log("OK — classificação manual do Xadrez preparada em Q4:R10.");
  } finally {
    lock.releaseLock();
  }
}

function catalogoIntermedAtivoAAAEMS_(planilha) {
  return planilha.getSheetByName("Configurações")?.getRange("M300").getValue() === "INTERMED_2026";
}

function obterDiagnosticoCatalogoIntermedAAAEMS_(planilha) {
  const config = planilha.getSheetByName("Configurações");
  const catalogo = obterCatalogoIntermed2026AAAEMS_();
  const quantidade = catalogo.length;
  const ativos = config.getRange(301, 1, quantidade, 7).getValues();
  const pontosProprios = config.getRange(331, 1, quantidade, 1).getValues();
  const progressao = config.getRange(361, 1, quantidade, 1).getValues();
  const regras = config.getRange(391, 1, quantidade, 12).getValues();
  const erros = [];
  const pendencias = [];

  catalogo.forEach(([nome, grupo, formato], indice) => {
    const [nomeAtual, grupoAtual, formatoAtual, ativa, fase, terceiro, propria] = ativos[indice];
    if (nomeAtual !== nome || grupoAtual !== grupo || formatoAtual !== formato ||
      typeof ativa !== "boolean" || typeof propria !== "boolean") {
      erros.push("Confira " + nome + " na linha " + (301 + indice) + ".");
    }
    if (pontosProprios[indice][0] !== nome || progressao[indice][0] !== nome || regras[indice][0] !== nome) {
      erros.push("Tabelas de pontuação ou regras fora de ordem para " + nome + ".");
    }
    const aba = planilha.getSheetByName(nome);
    if (!aba) erros.push("Aba ausente: " + nome + ".");
    if (ativa !== true || formato !== "Chaveamento") return;
    const vagas = { Oitavas: 16, Quartas: 8, Semifinal: 4, Final: 2 }[fase];
    const regraTerceiro = terceiro === "Padrão" ? config.getRange("B13").getValue() : terceiro;
    if (!vagas || !["Sim", "Não"].includes(regraTerceiro) ||
      (regras[indice][1] !== "Conforme fase" && Number(regras[indice][1]) !== vagas) ||
      (fase === "Final" && regraTerceiro === "Sim")) {
      erros.push("Confira fase, vagas e terceiro lugar de " + nome + ".");
    } else if (aba && (aba.getMaxColumns() < 40 ||
      aba.getRange("AA1").getDisplayValue() !== "AAAEMS_CHAVE_V1")) {
      pendencias.push(nome + ": chaveamento ainda não gerado.");
    } else if (aba && aba.getRange("AB1").getDisplayValue() !== [fase, vagas, regraTerceiro].join("|")) {
      erros.push(nome + ": a chave existente diverge da configuração.");
    }
  });

  const pontos = config.getRange("Q7:Q15").getValues().flat();
  if (pontos.length !== 9 || pontos.some(valor => !Number.isFinite(valor) || valor < 0)) {
    erros.push("Confira os pontos oficiais e o desconto por W.O. em Configurações!Q7:Q15.");
  }

  try {
    if (!obterConfirmacoesCatalogoAtivoAAAEMS_(planilha)) {
      erros.push("Confirmações do catálogo novo ainda não estão em uso.");
    }
  } catch (erro) {
    erros.push(erro.message);
  }

  return { Erros: erros, Pendências: pendencias };
}

function mostrarDiagnosticoCatalogoIntermedAAAEMS_(planilha) {
  const diagnostico = obterDiagnosticoCatalogoIntermedAAAEMS_(planilha);
  const relatorio = Object.entries(diagnostico).map(([titulo, itens]) =>
    titulo + " (" + itens.length + ")\n" + (itens.join("\n") || "Nenhum.")
  ).join("\n\n");
  Logger.log(relatorio);
  SpreadsheetApp.getUi().alert("Catálogo Intermed 2026", relatorio, SpreadsheetApp.getUi().ButtonSet.OK);
}
