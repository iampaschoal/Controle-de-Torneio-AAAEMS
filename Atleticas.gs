
// =============================================
// AAAEMS - CADASTRO CENTRAL DE ATLÉTICAS
// Versão 1.1
// =============================================

const AAAEMS_ATLETICAS = {
  aba: "Atléticas",
  inicio: 5,
  fim: 104,
  capacidade: 100,
  intervalo: "ATLETICAS_ATIVAS"
};


// =============================================
// CONFIGURAR CADASTRO
// =============================================

function configurarAtleticasAAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName("Atléticas");

  if (!aba) {
    throw new Error("Aba Atléticas não encontrada.");
  }

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  try {
    aba.setHiddenGridlines(true);
    aba.setFrozenRows(4);

    aba.getRange("A1")
      .setValue("ATLÉTICAS");

    aba.getRange("A4:F4")
      .setValues([[
        "ID",
        "Nome da Atlética",
        "Sigla",
        "Instituição",
        "Status",
        "Observações"
      ]])
      .setBackground("#334155")
      .setFontColor("#FFFFFF")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");

    const larguras = [
      110, 250, 110, 240, 120, 260
    ];

    larguras.forEach((largura, i) => {
      aba.setColumnWidth(i + 1, largura);
    });

    aba.getRange("A5:F104")
      .setFontFamily("Arial")
      .setFontSize(10)
      .setVerticalAlignment("middle");

    aba.setRowHeights(5, 100, 30);

    // Campos automáticos
    aba.getRange("A5:A104")
      .setBackground("#F1F5F9")
      .setFontColor("#64748B")
      .setHorizontalAlignment("center")
      .setNote("Identificador automático. Não editar.");

    // Campos editáveis
    aba.getRange("B5:F104")
      .setBackground("#DBEAFE")
      .setFontColor("#1E40AF");

    aba.getRange("B5:D104")
      .setNumberFormat("@");

    const regraStatus = SpreadsheetApp
      .newDataValidation()
      .requireValueInList(
        ["Ativa", "Inativa"],
        true
      )
      .setAllowInvalid(false)
      .build();

    aba.getRange("E5:E104")
      .setDataValidation(regraStatus)
      .setHorizontalAlignment("center");

    configurarIndicadoresAtleticasAAAEMS(aba);
    configurarListaAtleticasAAAEMS(ss, aba);
    configurarCoresAtleticasAAAEMS(aba);
    atualizarCadastroAtleticasAAAEMS();

    SpreadsheetApp.flush();

  } finally {
    lock.releaseLock();
  }

  ss.setActiveSheet(aba);
  validarAtleticasAAAEMS();
}


// =============================================
// INDICADORES
// =============================================

function configurarIndicadoresAtleticasAAAEMS(aba) {
  aba.setColumnWidth(8, 180);
  aba.setColumnWidth(9, 120);

  aba.getRange("H5:I5")
    .setValues([["Indicador", "Quantidade"]])
    .setBackground("#334155")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold");

  aba.getRange("H6:H8").setValues([
    ["Cadastradas"],
    ["Ativas"],
    ["Inativas"]
  ]);

  aba.getRange("I6")
    .setFormula('=COUNTA(B5:B104)');

  aba.getRange("I7")
    .setFormula(
      '=COUNTIFS(B5:B104;"<>";E5:E104;"Ativa")'
    );

  aba.getRange("I8")
    .setFormula(
      '=COUNTIFS(B5:B104;"<>";E5:E104;"Inativa")'
    );

  aba.getRange("H6:I8")
    .setBackground("#F1F5F9")
    .setFontWeight("bold");

  aba.getRange("I6:I8")
    .setHorizontalAlignment("center")
    .setFontSize(14);

  aba.getRange("I7").setFontColor("#16A34A");
  aba.getRange("I8").setFontColor("#DC2626");
}


// =============================================
// LISTA DINÂMICA PARA OS CHAVEAMENTOS
// =============================================

function configurarListaAtleticasAAAEMS(ss, aba) {
  aba.getRange("K4")
    .setValue("ATLÉTICAS ATIVAS");

  aba.getRange("K5").setFormula(
    '=IFERROR(SORT(UNIQUE(FILTER(B5:B104;B5:B104<>"";E5:E104="Ativa")));"")'
  );

  ss.setNamedRange(
    AAAEMS_ATLETICAS.intervalo,
    aba.getRange("K5:K104")
  );

  aba.hideColumns(11);
}


// =============================================
// FORMATAÇÃO CONDICIONAL
// =============================================

function configurarCoresAtleticasAAAEMS(aba) {
  const regras = [

    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("Ativa")
      .setBackground("#DCFCE7")
      .setFontColor("#166534")
      .setRanges([aba.getRange("E5:E104")])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("Inativa")
      .setBackground("#FEE2E2")
      .setFontColor("#991B1B")
      .setRanges([aba.getRange("E5:E104")])
      .build(),

    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(
        '=AND(B5<>"";COUNTIF($B$5:$B$104;B5)>1)'
      )
      .setBackground("#FEE2E2")
      .setFontColor("#991B1B")
      .setRanges([aba.getRange("B5:B104")])
      .build()

  ];

  aba.setConditionalFormatRules(regras);
}


// =============================================
// GERAÇÃO AUTOMÁTICA DE IDENTIFICADORES
// =============================================

function atualizarCadastroAtleticasAAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName("Atléticas");

  const dados = aba.getRange("A5:F104").getValues();

  const props = PropertiesService
    .getDocumentProperties();

  let maiorId = Number(
    props.getProperty("AAAEMS_ULTIMO_ID") || 0
  );

  dados.forEach(linha => {
    const match = String(linha[0])
      .match(/^ATL-(\d+)$/);

    if (match) {
      maiorId = Math.max(
        maiorId,
        Number(match[1])
      );
    }
  });

  dados.forEach(linha => {
    const nome = String(linha[1]).trim();

    if (!nome) return;

    if (!linha[0]) {
      maiorId++;

      linha[0] =
        "ATL-" + String(maiorId).padStart(3, "0");
    }

    if (!linha[4]) {
      linha[4] = "Ativa";
    }
  });

  props.setProperty(
    "AAAEMS_ULTIMO_ID",
    String(maiorId)
  );

  aba.getRange("A5:A104").setValues(
    dados.map(linha => [linha[0]])
  );

  aba.getRange("E5:E104").setValues(
    dados.map(linha => [linha[4]])
  );
}


// =============================================
// GATILHO CENTRAL DE EDIÇÃO
// =============================================


function onEdit(e) {
  if (!e || !e.range) return;

  const nomeAba = e.range.getSheet().getName();

  // Cadastro central de participantes.
  if (nomeAba === "Atléticas") {
    processarEdicaoAtleticasAAAEMS(e);
    return;
  }

  // Motor geral de chaveamentos.
  processarEdicaoChaveAAAEMS(e);

  // Próximas integrações:
  // Modalidades individuais
  // Motor de pontuação
  // Melhor e pior cenário
}



function processarEdicaoAtleticasAAAEMS(e) {
  if (e.range.getLastRow() < 5) return;
  if (e.range.getRow() > 104) return;

  if (e.range.getLastColumn() < 2) return;
  if (e.range.getColumn() > 6) return;

  const lock = LockService.getDocumentLock();

  if (!lock.tryLock(5000)) {
    e.source.toast(
      "Utilize o menu AAAEMS > Atualizar cadastro.",
      "AAAEMS"
    );

    return;
  }

  try {
    atualizarCadastroAtleticasAAAEMS();

    SpreadsheetApp.flush();

  } finally {
    lock.releaseLock();
  }
}


// =============================================
// ATUALIZAÇÃO MANUAL
// =============================================

function atualizarAtleticasMenuAAAEMS() {
  const lock = LockService.getDocumentLock();

  lock.waitLock(30000);

  try {
    atualizarCadastroAtleticasAAAEMS();

    SpreadsheetApp.flush();

  } finally {
    lock.releaseLock();
  }

  validarAtleticasAAAEMS();
}


// =============================================
// VALIDAR CADASTRO
// =============================================

function validarAtleticasAAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName("Atléticas");

  SpreadsheetApp.flush();

  const dados = aba.getRange("A5:F104").getValues();

  const erros = [];
  const nomes = new Set();
  const ids = new Set();

  let cadastradas = 0;
  let ativas = 0;
  let inativas = 0;

  dados.forEach((linha, i) => {
    const [id, nome, sigla, instituicao, status] = linha;

    const nomeLimpo = String(nome).trim();

    if (!nomeLimpo) {
      if (linha.some(valor => valor !== "")) {
        erros.push(
          "Linha " + (i + 5) + ": cadastro sem nome."
        );
      }
      return;
    }

    cadastradas++;

    const chave = nomeLimpo.toLowerCase();

    if (nomes.has(chave)) {
      erros.push("Nome duplicado: " + nomeLimpo);
    }

    nomes.add(chave);

    if (!/^ATL-\d+$/.test(String(id))) {
      erros.push(nomeLimpo + ": ID inválido.");

    } else if (ids.has(id)) {
      erros.push("ID duplicado: " + id);
    }

    ids.add(id);

    if (status === "Ativa") {
      ativas++;

    } else if (status === "Inativa") {
      inativas++;

    } else {
      erros.push(nomeLimpo + ": status inválido.");
    }
  });

  const lista = ss.getRangeByName(
    AAAEMS_ATLETICAS.intervalo
  );

  if (!lista) {
    erros.push("Lista dinâmica não encontrada.");

  } else {
    const esperadas = [...new Set(
      dados
        .filter(linha => linha[1] && linha[4] === "Ativa")
        .map(linha => String(linha[1]))
    )].sort();

    const encontradas = lista.getValues()
      .flat()
      .filter(String)
      .map(String)
      .sort();

    if (
      JSON.stringify(esperadas) !==
      JSON.stringify(encontradas)
    ) {
      erros.push(
        "Lista dinâmica incompatível com o cadastro."
      );
    }
  }

  const indicadores = aba.getRange("I6:I8")
    .getValues()
    .flat();

  if (
    indicadores[0] !== cadastradas ||
    indicadores[1] !== ativas ||
    indicadores[2] !== inativas
  ) {
    erros.push("Indicadores inconsistentes.");
  }

  const relatorio = [
    "VALIDAÇÃO DO CADASTRO AAAEMS",
    "",
    "Capacidade: 100 atléticas",
    "Cadastradas: " + cadastradas,
    "Ativas: " + ativas,
    "Inativas: " + inativas,
    "",
    "Erros: " + erros.length,
    erros.join("\n") || "Nenhum erro encontrado.",
    "",
    "STATUS: " + (
      erros.length === 0
        ? "ESTRUTURA APROVADA"
        : "REVISÃO NECESSÁRIA"
    )
  ].join("\n");

  Logger.log(relatorio);

  SpreadsheetApp.getUi().alert(relatorio);
}
