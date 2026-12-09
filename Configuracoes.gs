
// ==========================================
// AAAEMS - MÓDULO DE CONFIGURAÇÕES
// Versão 1.0
// ==========================================

const AAAEMS_CONFIG = {
  linhaCabecalho: 19,
  linhaInicial: 20,

  fases: [
    "Oitavas",
    "Quartas",
    "Semifinal",
    "Final"
  ],

  formatos: [
    "Chaveamento",
    "Menor tempo",
    "Maior distância",
    "Classificação manual"
  ],

  modalidades: [
    ["Futebol de Campo", "Coletivo", "Chaveamento"],
    ["Futsal Masc", "Coletivo", "Chaveamento"],
    ["Futsal Fem", "Coletivo", "Chaveamento"],
    ["Basquete Masc", "Coletivo", "Chaveamento"],
    ["Basquete Fem", "Coletivo", "Chaveamento"],
    ["Handebol Masc", "Coletivo", "Chaveamento"],
    ["Handebol Fem", "Coletivo", "Chaveamento"],
    ["Vôlei Masc", "Coletivo", "Chaveamento"],
    ["Vôlei Fem", "Coletivo", "Chaveamento"],

    ["Tênis de Mesa Masc", "Individual", "Chaveamento"],
    ["Tênis de Mesa Fem", "Individual", "Chaveamento"],
    ["Natação", "Individual", "Menor tempo"],
    ["Corrida", "Individual", "Menor tempo"],
    ["Arremesso de Peso", "Individual", "Maior distância"],
    ["Salto em Distância", "Individual", "Maior distância"],
    ["Sinuca", "Individual", "Chaveamento"],
    ["Xadrez", "Individual", "Classificação manual"],
    ["Truco", "Individual", "Chaveamento"],
    ["FIFA", "Individual", "Chaveamento"]
  ]
};


// ==========================================
// CONFIGURAR CENTRAL ADMINISTRATIVA
// ==========================================

function configurarTorneioAAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName("Configurações");
  if (catalogoIntermedAtivoAAAEMS_(ss)) {
    ss.setActiveSheet(aba);
    aba.getRange("A300:G326").activate();
    return mostrarDiagnosticoCatalogoIntermedAAAEMS_(ss);
  }


  if (!aba) {
    throw new Error("A aba Configurações não existe.");
  }

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  try {

    configurarDadosGeraisAAAEMS(aba);
    configurarModalidadesAAAEMS(aba);
    configurarPontuacaoPersonalizadaAAAEMS(aba);

    SpreadsheetApp.flush();

  } finally {
    lock.releaseLock();
  }

  ss.setActiveSheet(aba);

  ss.toast(
    "Central administrativa configurada.",
    "AAAEMS",
    5
  );

  validarConfiguracoesAAAEMS();
}


// ==========================================
// DADOS GERAIS E PONTUAÇÃO PADRÃO
// ==========================================

function configurarDadosGeraisAAAEMS(aba) {
  const azul = "#DBEAFE";

  aba.setHiddenGridlines(true);

  aba.setColumnWidth(1, 240);
  aba.setColumnWidth(2, 160);
  aba.setColumnWidth(3, 200);
  aba.setColumnWidths(4, 4, 155);

  aba.getRange("B5:B14")
    .setBackground(azul)
    .setFontColor("#1E40AF");

  // Validação do ano.
  const regraAno = SpreadsheetApp.newDataValidation()
    .requireNumberBetween(2000, 2100)
    .setAllowInvalid(false)
    .setHelpText("Informe um ano entre 2000 e 2100.")
    .build();

  aba.getRange("B6")
    .setDataValidation(regraAno)
    .setNumberFormat("0");

  // Pontuações numéricas e não negativas.
  const regraPontos = SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(0)
    .setAllowInvalid(false)
    .setHelpText("Informe uma pontuação maior ou igual a zero.")
    .build();

  aba.getRange("B7:B12")
    .setDataValidation(regraPontos)
    .setNumberFormat("0.##");

  // Configuração da disputa de terceiro lugar.
  const regraTerceiro = SpreadsheetApp.newDataValidation()
    .requireValueInList(["Sim", "Não"], true)
    .setAllowInvalid(false)
    .build();

  aba.getRange("B13")
    .setDataValidation(regraTerceiro);

  // Campo de observação sobre desempate.
  aba.getRange("B14")
    .setNote(
      "Informe o critério oficial de desempate do torneio."
    );

  aba.getRange("C5:C14")
    .setWrap(true);

  aba.setRowHeights(5, 10, 34);

  // Legenda da interface.
  aba.getRange("A16")
    .setValue("Campos editáveis")
    .setBackground(azul)
    .setFontColor("#1E40AF");

  aba.getRange("B16")
    .setValue("Preenchimento manual")
    .setFontColor("#64748B");

  // Nenhuma pontuação é fixada automaticamente.
}


// ==========================================
// CONFIGURAÇÃO INDIVIDUAL DAS MODALIDADES
// ==========================================

function configurarModalidadesAAAEMS(aba) {
  const linha = AAAEMS_CONFIG.linhaInicial;
  const quantidade = AAAEMS_CONFIG.modalidades.length;

  aba.getRange("A18:G18")
    .setBackground("#334155")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold");

  aba.getRange("A18")
    .setValue("CONFIGURAÇÃO DAS MODALIDADES");

  const cabecalho = [
    "Modalidade",
    "Categoria",
    "Formato",
    "Ativa",
    "Fase inicial",
    "3º lugar",
    "Pontuação própria"
  ];

  aba.getRange(19, 1, 1, 7)
    .setValues([cabecalho])
    .setBackground("#475569")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setWrap(true);

  const intervalo = aba.getRange(
    linha, 1, quantidade, 7
  );

  const atuais = intervalo.getValues();

  const dados = AAAEMS_CONFIG.modalidades.map(
    ([nome, categoria, formato], i) => {

      // Preserva configurações já preenchidas.
      if (atuais[i][0] === nome) {
        return atuais[i];
      }

      // Evita sobrescrever dados inesperados.
      if (atuais[i].some(v => v !== "")) {
        throw new Error(
          "Dados inesperados na linha " + (linha + i)
        );
      }

      return [
        nome,
        categoria,
        formato,
        true,
        formato === "Chaveamento" ? "Oitavas" : "",
        formato === "Chaveamento" ? "Padrão" : "",
        false
      ];
    }
  );

  intervalo.setValues(dados);

  intervalo
    .setFontFamily("Arial")
    .setFontSize(10)
    .setVerticalAlignment("middle");

  // Lista suspensa: formato.
  const regraFormato = SpreadsheetApp.newDataValidation()
    .requireValueInList(AAAEMS_CONFIG.formatos, true)
    .setAllowInvalid(false)
    .build();

  aba.getRange(linha, 3, quantidade, 1)
    .setDataValidation(regraFormato);

  // Caixas de seleção, preservando os valores.
  const regraCheckbox = SpreadsheetApp.newDataValidation()
    .requireCheckbox()
    .setAllowInvalid(false)
    .build();

  aba.getRange(linha, 4, quantidade, 1)
    .setDataValidation(regraCheckbox);

  aba.getRange(linha, 7, quantidade, 1)
    .setDataValidation(regraCheckbox);

  // Fase inicial.
  const regraFase = SpreadsheetApp.newDataValidation()
    .requireValueInList(AAAEMS_CONFIG.fases, true)
    .setAllowInvalid(false)
    .build();

  aba.getRange(linha, 5, quantidade, 1)
    .setDataValidation(regraFase);

  // Disputa de terceiro lugar.
  const regraTerceiro = SpreadsheetApp.newDataValidation()
    .requireValueInList(["Padrão", "Sim", "Não"], true)
    .setAllowInvalid(false)
    .build();

  aba.getRange(linha, 6, quantidade, 1)
    .setDataValidation(regraTerceiro);

  // Identificação dos campos editáveis.
  aba.getRange(linha, 3, quantidade, 5)
    .setBackground("#DBEAFE")
    .setFontColor("#1E40AF");

  aba.getRange(linha, 1, quantidade, 2)
    .setBackground("#F1F5F9");

  aba.getRange(linha, 4, quantidade, 4)
    .setHorizontalAlignment("center");

  aba.setRowHeights(linha, quantidade, 32);
  aba.setRowHeight(19, 38);
}


// ==========================================
// PONTUAÇÃO PERSONALIZADA
// ==========================================

function configurarPontuacaoPersonalizadaAAAEMS(aba) {
  const quantidade = AAAEMS_CONFIG.modalidades.length;

  aba.getRange("A42:G42")
    .setBackground("#334155")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold");

  aba.getRange("A42")
    .setValue("PONTUAÇÃO POR MODALIDADE");

  aba.getRange("A43:G43")
    .setFontColor("#64748B");

  aba.getRange("A43")
    .setValue(
      "Preencha somente as modalidades com pontuação própria."
    );

  const cabecalho = [
    "Modalidade",
    "1º lugar",
    "2º lugar",
    "3º lugar",
    "4º lugar",
    "Quartas",
    "Oitavas"
  ];

  aba.getRange("A44:G44")
    .setValues([cabecalho])
    .setBackground("#475569")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  const nomes = AAAEMS_CONFIG.modalidades.map(
    modalidade => [modalidade[0]]
  );

  const intervaloNomes = aba.getRange(
    45, 1, quantidade, 1
  );

  const atuais = intervaloNomes.getValues();

  atuais.forEach(([nome], i) => {
    if (nome && nome !== nomes[i][0]) {
      throw new Error(
        "Modalidade inesperada na linha " + (45 + i)
      );
    }
  });

  intervaloNomes
    .setValues(nomes)
    .setBackground("#F1F5F9");

  const regraPontos = SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(0)
    .setAllowInvalid(false)
    .build();

  aba.getRange(45, 2, quantidade, 6)
    .setDataValidation(regraPontos)
    .setNumberFormat("0.##")
    .setBackground("#DBEAFE")
    .setFontColor("#1E40AF")
    .setHorizontalAlignment("center");

  aba.setRowHeights(45, quantidade, 32);
}


// ==========================================
// VALIDAÇÃO DAS CONFIGURAÇÕES
// ==========================================

function validarConfiguracoesAAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName("Configurações");
  if (catalogoIntermedAtivoAAAEMS_(ss)) {
    return mostrarDiagnosticoCatalogoIntermedAAAEMS_(ss);
  }


  if (!aba) {
    throw new Error("Aba Configurações não encontrada.");
  }

  const erros = [];
  const pendencias = [];

  const quantidade = AAAEMS_CONFIG.modalidades.length;

  const dados = aba.getRange(
    AAAEMS_CONFIG.linhaInicial,
    1,
    quantidade,
    7
  ).getValues();

  const pontosProprios = aba.getRange(
    45, 1, quantidade, 7
  ).getValues();

  let ativas = 0;

  if (aba.getRange("A19").getValue() !== "Modalidade") {
    erros.push("Cabeçalho das modalidades ausente.");
  }

  if (aba.getRange("A44").getValue() !== "Modalidade") {
    erros.push("Tabela de pontuação própria ausente.");
  }

  dados.forEach((registro, i) => {

    const [
      nome,
      categoria,
      formato,
      ativa,
      fase,
      terceiro,
      propria
    ] = registro;

    const esperado = AAAEMS_CONFIG.modalidades[i];

    if (nome !== esperado[0]) {
      erros.push("Modalidade incorreta na linha " + (20 + i));
    }

    if (categoria !== esperado[1]) {
      erros.push(nome + ": categoria incorreta.");
    }

    if (!AAAEMS_CONFIG.formatos.includes(formato)) {
      erros.push(nome + ": formato inválido.");
    }

    if (typeof ativa !== "boolean") {
      erros.push(nome + ": configuração de ativação inválida.");
    }

    if (typeof propria !== "boolean") {
      erros.push(nome + ": pontuação própria inválida.");
    }

    if (pontosProprios[i][0] !== esperado[0]) {
      erros.push(nome + ": tabela de pontos incompatível.");
    }

    if (ativa === true) {
      ativas++;

      if (formato === "Chaveamento") {

        if (!AAAEMS_CONFIG.fases.includes(fase)) {
          erros.push(nome + ": fase inicial inválida.");
        }

        if (!["Padrão", "Sim", "Não"].includes(terceiro)) {
          erros.push(nome + ": configuração de 3º lugar inválida.");
        }
      }

      if (propria === true) {
        const pontos = pontosProprios[i].slice(1);

        if (pontos.some(v => v === "")) {
          pendencias.push(
            nome + ": completar pontuação própria."
          );
        }
      }
    }

    pontosProprios[i].slice(1).forEach(v => {
      if (v !== "" && (
        typeof v !== "number" || v < 0
      )) {
        erros.push(nome + ": pontuação inválida.");
      }
    });
  });

  // Confere as regras padrão.
  const pontosPadrao = aba.getRange("B7:B12")
    .getValues()
    .flat();

  pontosPadrao.forEach((valor, i) => {

    if (valor === "") {
      pendencias.push(
        aba.getRange(7 + i, 1).getValue() +
        ": não informada."
      );

    } else if (
      typeof valor !== "number" || valor < 0
    ) {
      erros.push("Pontuação padrão inválida.");
    }
  });

  if (!aba.getRange("B5").getValue()) {
    pendencias.push("Nome do torneio não informado.");
  }

  if (!aba.getRange("B6").getValue()) {
    pendencias.push("Ano não informado.");
  }

  if (!aba.getRange("B13").getValue()) {
    pendencias.push("Definir disputa de terceiro lugar.");
  }

  if (!aba.getRange("B14").getValue()) {
    pendencias.push("Definir critério de desempate.");
  }

  if (ativas === 0) {
    pendencias.push("Nenhuma modalidade ativa.");
  }

  const status = erros.length === 0
    ? "ESTRUTURA APROVADA"
    : "REVISÃO NECESSÁRIA";

  const relatorio = [
    "VALIDAÇÃO DAS CONFIGURAÇÕES AAAEMS",
    "",
    "Modalidades previstas: " + quantidade,
    "Modalidades cadastradas: " +
      dados.filter(r => r[0] !== "").length,
    "Modalidades ativas: " + ativas,
    "",
    "Erros: " + erros.length,
    erros.join("\n") || "Nenhum erro estrutural.",
    "",
    "Pendências: " + pendencias.length,
    pendencias.join("\n") || "Nenhuma pendência.",
    "",
    "STATUS: " + status
  ].join("\n");

  Logger.log(relatorio);

  SpreadsheetApp.getUi().alert(relatorio);
}
