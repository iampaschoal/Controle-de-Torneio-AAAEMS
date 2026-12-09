
// ==================================================
// AAAEMS - IDENTIDADE VISUAL INSTITUCIONAL
// Módulo: Tema.gs
// Versão 1.0
// ==================================================

const AAAEMS_TEMA = {

  versao: "1.0",

  fonte: "Arial",

  cores: {
    primario: "#032444",
    secundario: "#FFC800",

    branco: "#FFFFFF",
    texto: "#032444",
    textoSecundario: "#64748B",

    cabecalho: "#032444",
    subcabecalho: "#173B5C",

    editavel: "#EDF5FF",
    automatico: "#F1F5F9",
    borda: "#CBD5E1",

    vencedor: "#DCFCE7",
    eliminado: "#FEE2E2",

    campeao: "#FFF4CC",

    verde: "#166534",
    vermelho: "#991B1B"
  }
};


// ==================================================
// APLICAR TEMA EM TODAS AS ABAS
// ==================================================

function aplicarTemaAAAEMS() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const lock = LockService.getDocumentLock();

  lock.waitLock(30000);

  let total = 0;

  try {

    AAAEMS.abas.forEach(([nome, categoria]) => {

      const aba = ss.getSheetByName(nome);

      if (!aba) return;

      aplicarTemaAbaAAAEMS(aba, categoria);

      total++;

    });

    SpreadsheetApp.flush();

  } finally {

    lock.releaseLock();

  }

  ss.toast(
    "Identidade visual aplicada em " +
    total + " abas.",
    "AAAEMS",
    5
  );

  validarTemaAAAEMS();
}


// ==================================================
// APLICAR TEMA EM UMA ÚNICA ABA
// ==================================================

function aplicarTemaAbaAAAEMS(aba, categoria) {

  const nome = aba.getName();
  const cores = AAAEMS_TEMA.cores;

  aba.setHiddenGridlines(true);

  let intervalo;

  if (nome === "Configurações") {

    intervalo = aba.getRange("A1:L240");

  } else if (nome === "Atléticas") {

    intervalo = aba.getRange("A1:I104");

  } else if (
    aba.getMaxColumns() >= 40 &&
    aba.getRange("AA1").getValue() ===
      AAAEMS_CHAVE.versao
  ) {

    intervalo = aba.getRange("A1:O50");

  } else {

    intervalo = aba.getRange("A1:H50");

  }

  intervalo
    .setFontFamily(AAAEMS_TEMA.fonte)
    .setVerticalAlignment("middle");

  converterCoresAAAEMS(intervalo);

  aplicarTituloAAAEMS(aba);

  aplicarCorAbaAAAEMS(aba, categoria);

  if (nome === "Atléticas") {

    estilizarCadastroAAAEMS(aba);

  }

  if (nome === "Configurações") {

    estilizarConfiguracoesAAAEMS(aba);

  }

  if (
    aba.getMaxColumns() >= 40 &&
    aba.getRange("AA1").getValue() ===
      AAAEMS_CHAVE.versao
  ) {

    estilizarChaveamentoAAAEMS(aba);

  }

  if (
    categoria === "melhor" ||
    categoria === "pior"
  ) {

    estilizarCenarioAAAEMS(aba);

  }
}


// ==================================================
// CONVERSÃO DAS CORES ANTERIORES
// Preserva resultados e formatações funcionais.
// ==================================================

function converterCoresAAAEMS(intervalo) {

  const c = AAAEMS_TEMA.cores;

  const mapaFundos = {

    "#334155": c.primario,
    "#475569": c.subcabecalho,
    "#2563eb": c.primario,
    "#7c3aed": c.primario,

    "#16a34a": c.primario,
    "#dc2626": c.primario,

    "#dbeafe": c.editavel,
    "#e2e8f0": c.automatico,

    "#d4a017": c.secundario,
    "#fef3c7": c.campeao

  };

  const mapaTextos = {

    "#1e40af": c.texto,
    "#1e293b": c.texto,
    "#334155": c.texto,

    "#16a34a": c.verde,
    "#dc2626": c.vermelho

  };

  const fundos = intervalo.getBackgrounds();
  const textos = intervalo.getFontColors();

  for (let i = 0; i < fundos.length; i++) {

    for (let j = 0; j < fundos[i].length; j++) {

      const fundoOriginal =
        String(fundos[i][j]).toLowerCase();

      const textoOriginal =
        String(textos[i][j]).toLowerCase();

      if (mapaFundos[fundoOriginal]) {

        fundos[i][j] =
          mapaFundos[fundoOriginal];

      }

      if (mapaTextos[textoOriginal]) {

        textos[i][j] =
          mapaTextos[textoOriginal];

      }

      // Contraste adequado no amarelo institucional.
      if (fundoOriginal === "#d4a017") {

        textos[i][j] = c.primario;

      }

    }

  }

  intervalo.setBackgrounds(fundos);
  intervalo.setFontColors(textos);
}


// ==================================================
// PADRÃO DE TÍTULOS
// ==================================================

function aplicarTituloAAAEMS(aba) {

  const cores = AAAEMS_TEMA.cores;

  const titulo = aba.getRange("A1");

  const mescladas = titulo.getMergedRanges();

  const faixa = mescladas.length
    ? mescladas[0]
    : titulo;

  faixa
    .setBackground(cores.primario)
    .setFontColor(cores.branco)
    .setFontWeight("bold")
    .setFontSize(20);

  aba.setRowHeights(1, 2, 32);

  const subtitulo = aba.getRange("A3");

  const mescladasSub =
    subtitulo.getMergedRanges();

  const faixaSub = mescladasSub.length
    ? mescladasSub[0]
    : subtitulo;

  faixaSub
    .setBackground(cores.automatico)
    .setFontColor(cores.textoSecundario)
    .setFontSize(10);

  faixaSub.setBorder(
    null,
    null,
    true,
    null,
    null,
    null,
    cores.secundario,
    SpreadsheetApp.BorderStyle.SOLID_MEDIUM
  );
}


// ==================================================
// CORES DAS GUIAS
// ==================================================

function aplicarCorAbaAAAEMS(aba, categoria) {

  const cores = AAAEMS_TEMA.cores;

  let cor = cores.primario;

  if (categoria === "individual") {

    cor = "#50677D";

  }

  if (categoria === "melhor") {

    cor = "#16A34A";

  }

  if (categoria === "pior") {

    cor = "#DC2626";

  }

  aba.setTabColor(cor);
}


// ==================================================
// ESTILIZAÇÃO DO CADASTRO
// ==================================================

function estilizarCadastroAAAEMS(aba) {

  const cores = AAAEMS_TEMA.cores;

  aba.getRange("A4:F4")
    .setBackground(cores.primario)
    .setFontColor(cores.branco)
    .setFontWeight("bold");

  aba.getRange("A5:A104")
    .setBackground(cores.automatico)
    .setFontColor(cores.textoSecundario);

  aba.getRange("B5:F104")
    .setBackground(cores.editavel)
    .setFontColor(cores.texto);

  // As regras condicionais dos status continuam
  // responsáveis pelo verde e vermelho.

  aba.getRange("A5:F104")
    .setBorder(
      true,
      true,
      true,
      true,
      true,
      true,
      "#E2E8F0",
      SpreadsheetApp.BorderStyle.SOLID
    );

  aba.getRange("H5:I5")
    .setBackground(cores.primario)
    .setFontColor(cores.branco);

  aba.getRange("H6:I8")
    .setBackground(cores.automatico);

  aba.getRange("I6")
    .setFontColor(cores.primario);

  aba.getRange("I7")
    .setFontColor(cores.verde);

  aba.getRange("I8")
    .setFontColor(cores.vermelho);
}


// ==================================================
// ESTILIZAÇÃO DO CONFIGURADOR
// ==================================================

function estilizarConfiguracoesAAAEMS(aba) {

  const cores = AAAEMS_TEMA.cores;

  const titulos = [
    "A18:G18",
    "A42:G42",
    "A67:G67",
    "A92:J92",
    "A115:L115",
    "A138:L138"
  ];

  titulos.forEach(ref => {

    const faixa = aba.getRange(ref);

    if (!faixa.getCell(1, 1).getValue()) return;

    faixa
      .setBackground(cores.primario)
      .setFontColor(cores.branco)
      .setFontWeight("bold");

    faixa.setBorder(
      null,
      null,
      true,
      null,
      null,
      null,
      cores.secundario,
      SpreadsheetApp.BorderStyle.SOLID
    );

  });

  const cabecalhos = [
    "A4:C4",
    "A19:G19",
    "A44:G44",
    "A68:C68",
    "A94:J94",
    "A117:L117",
    "A140:L140"
  ];

  cabecalhos.forEach(ref => {

    const faixa = aba.getRange(ref);

    if (!faixa.getCell(1, 1).getValue()) return;

    faixa
      .setBackground(cores.subcabecalho)
      .setFontColor(cores.branco)
      .setFontWeight("bold")
      .setWrap(true);

  });
}


// ==================================================
// ESTILIZAÇÃO DO CHAVEAMENTO BILATERAL
// ==================================================

function estilizarChaveamentoAAAEMS(aba) {

  const cores = AAAEMS_TEMA.cores;

  aba.getRange("A1:O2")
    .setBackground(cores.primario)
    .setFontColor(cores.branco)
    .setHorizontalAlignment("center");

  aba.getRange("B4:F4")
    .setFontColor(cores.primario)
    .setFontWeight("bold");

  aba.getRange("J4:N4")
    .setFontColor(cores.primario)
    .setFontWeight("bold");

  aba.getRange("H4")
    .setFontColor(cores.primario)
    .setFontWeight("bold");

  aba.getRange("H7")
    .setBackground(cores.secundario)
    .setFontColor(cores.primario)
    .setFontWeight("bold");

  aba.getRange("H8:H9")
    .setBackground(cores.campeao)
    .setFontColor(cores.primario)
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  const dados = aba.getRange("B6:N46")
    .getValues();

  // Identifica os cabeçalhos de cada confronto
  // sem modificar participantes ou resultados.

  dados.forEach((linha, i) => {

    linha.forEach((valor, j) => {

      if (/^J\d{2}\s\|/.test(String(valor))) {

        aba.getRange(i + 6, j + 2)
          .setBackground(cores.primario)
          .setFontColor(cores.branco)
          .setFontWeight("bold");

      }

    });

  });

  aba.getRange("B47:N48")
    .setFontColor(cores.textoSecundario)
    .setFontSize(9);
}


// ==================================================
// ESTILIZAÇÃO DOS CENÁRIOS
// ==================================================

function estilizarCenarioAAAEMS(aba) {

  const cores = AAAEMS_TEMA.cores;

  aba.getRange("A4:F4")
    .setBackground(cores.primario)
    .setFontColor(cores.branco)
    .setFontWeight("bold");

  const melhor =
    aba.getName() === "Melhor Cenário";

  aba.getRange("E5:E50")
    .setFontColor(
      melhor
        ? cores.verde
        : cores.texto
    );

  aba.getRange("F5:F50")
    .setFontColor(
      melhor
        ? cores.texto
        : cores.vermelho
    );
}


// ==================================================
// VALIDAÇÃO DA IDENTIDADE VISUAL
// ==================================================

function validarTemaAAAEMS() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const erros = [];

  let conferidas = 0;

  AAAEMS.abas.forEach(([nome, categoria]) => {

    const aba = ss.getSheetByName(nome);

    if (!aba) {

      erros.push(nome + ": aba não encontrada.");

      return;

    }

    conferidas++;

    const fundoTitulo = aba.getRange("A1")
      .getBackground()
      .toUpperCase();

    if (
      fundoTitulo !==
      AAAEMS_TEMA.cores.primario.toUpperCase()
    ) {

      erros.push(
        nome + ": cor do título incorreta."
      );

    }

    let corEsperada = AAAEMS_TEMA.cores.primario;

    if (categoria === "individual") {
      corEsperada = "#50677D";
    }

    if (categoria === "melhor") {
      corEsperada = "#16A34A";
    }

    if (categoria === "pior") {
      corEsperada = "#DC2626";
    }

    const corAtual = String(
      aba.getTabColor() || ""
    ).toUpperCase();

    if (corAtual !== corEsperada.toUpperCase()) {

      erros.push(
        nome + ": cor da guia incorreta."
      );

    }

  });

  const relatorio = [
    "IDENTIDADE VISUAL AAAEMS",
    "",
    "Versão: " + AAAEMS_TEMA.versao,
    "Abas conferidas: " + conferidas,
    "Abas previstas: " + AAAEMS.abas.length,
    "",
    "Azul institucional: #032444",
    "Amarelo institucional: #FFC800",
    "",
    "Erros: " + erros.length,
    erros.join("\n") || "Nenhum erro encontrado.",
    "",
    "STATUS: " + (
      erros.length === 0
        ? "TEMA APROVADO"
        : "REVISÃO NECESSÁRIA"
    )
  ].join("\n");

  Logger.log(relatorio);

  SpreadsheetApp.getUi().alert(relatorio);
}
