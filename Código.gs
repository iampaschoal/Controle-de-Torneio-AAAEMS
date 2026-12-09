
const AAAEMS = {
  nome: "AAAEMS - Controle esportivo em torneio",


  cores: {
    administrativo: "#032444",
    coletivo: "#032444",
    individual: "#50677D",
    melhor: "#16A34A",
    pior: "#DC2626",
    texto: "#FFFFFF",
    fundo: "#F1F5F9"
  },


  abas: [
    ["Início", "administrativo"],
    ["Configurações", "administrativo"],
    ["Atléticas", "administrativo"],

    ["Futebol de Campo", "coletivo"],
    ["Futsal Masc", "coletivo"],
    ["Futsal Fem", "coletivo"],
    ["Basquete Masc", "coletivo"],
    ["Basquete Fem", "coletivo"],
    ["Handebol Masc", "coletivo"],
    ["Handebol Fem", "coletivo"],
    ["Vôlei Masc", "coletivo"],
    ["Vôlei Fem", "coletivo"],

    ["Tênis de Mesa Masc", "individual"],
    ["Tênis de Mesa Fem", "individual"],
    ["Natação", "individual"],
    ["Corrida", "individual"],
    ["Arremesso de Peso", "individual"],
    ["Salto em Distância", "individual"],
    ["Sinuca", "individual"],
    ["Xadrez", "individual"],
    ["Truco", "individual"],
    ["FIFA", "individual"],

    ["Melhor Cenário", "melhor"],
    ["Pior Cenário", "pior"]
  ]
};







function onOpen() {

  const ui = SpreadsheetApp.getUi();

  ui.createMenu("AAAEMS")

    .addItem(
      "Criar estrutura",
      "criarEstruturaAAAEMS"
    )

    .addItem(
      "Validar estrutura",
      "validarEstruturaAAAEMS"
    )

    .addSeparator()

    .addItem(
      "Configurar torneio",
      "configurarTorneioAAAEMS"
    )

    .addItem(
      "Validar configurações",
      "validarConfiguracoesAAAEMS"
    )

    .addSeparator()

    .addItem(
      "Configurar regulamento 2.0",
      "configurarRegulamentoV2AAAEMS"
    )

    .addItem(
      "Validar regulamento 2.0",
      "validarRegulamentoV2AAAEMS"
    )

    .addSeparator()

    .addItem(
      "Configurar cadastro de atléticas",
      "configurarAtleticasAAAEMS"
    )

    .addItem(
      "Atualizar cadastro",
      "atualizarAtleticasMenuAAAEMS"
    )

    .addItem(
      "Validar cadastro de atléticas",
      "validarAtleticasAAAEMS"
    )

    .addSeparator()

    .addSubMenu(

      ui.createMenu("Chaveamentos")

        .addItem(
          "Gerar chaveamento da modalidade",
          "gerarChaveamentoAAAEMS"
        )

        .addItem(
          "Atualizar chaveamento",
          "atualizarChaveamentoAAAEMS"
        )

        .addItem(
          "Validar chaveamento",
          "validarChaveamentoAAAEMS"
        )

    )

    .addSubMenu(

      ui.createMenu("Identidade visual")

        .addItem(
          "Aplicar tema AAAEMS",
          "aplicarTemaAAAEMS"
        )

        .addItem(
          "Validar identidade visual",
          "validarTemaAAAEMS"
        )

    )

    .addToUi();
}







// CRIAÇÃO DA ESTRUTURA

function criarEstruturaAAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (catalogoIntermedAtivoAAAEMS_(ss)) {
    return prepararAbasCatalogoIntermed2026AAAEMS();
  }

  const lock = LockService.getDocumentLock();

  lock.waitLock(30000);

  let criadas = 0;

  try {
    ss.rename(AAAEMS.nome);

    // Reaproveita a aba padrão se estiver vazia.
    const existentes = ss.getSheets();

    if (
      existentes.length === 1 &&
      existentes[0].getLastRow() === 0 &&
      !ss.getSheetByName("Início")
    ) {
      existentes[0].setName("Início");
    }

    AAAEMS.abas.forEach(([nome, categoria], indice) => {
      let aba = ss.getSheetByName(nome);

      if (!aba) {
        aba = ss.insertSheet(nome);
        criadas++;
      }

      aba.setTabColor(AAAEMS.cores[categoria]);

      // Não sobrescreve abas que já possuem dados.
      if (aba.getLastRow() === 0) {
        configurarAba(aba, nome, categoria);
      }

      ss.setActiveSheet(aba);
      ss.moveActiveSheet(indice + 1);
    });

    ss.setActiveSheet(ss.getSheetByName("Início"));

    SpreadsheetApp.flush();

  } finally {
    lock.releaseLock();
  }

  ss.toast(
    criadas + " novas abas criadas.",
    "AAAEMS",
    5
  );

  validarEstruturaAAAEMS();
}


// CONFIGURAÇÃO VISUAL DAS ABAS

function configurarAba(aba, nome, categoria) {
  const cor = AAAEMS.cores[categoria];

  aba.setHiddenGridlines(true);
  aba.setFrozenRows(4);

  aba.setColumnWidths(1, 8, 145);

  aba.getRange("A1:H50")
    .setFontFamily("Arial")
    .setFontSize(10)
    .setVerticalAlignment("middle");

  aba.getRange("A1:H2")
    .merge()
    .setValue(nome.toUpperCase())
    .setBackground(cor)
    .setFontColor(AAAEMS.cores.texto)
    .setFontSize(20)
    .setFontWeight("bold")
    .setHorizontalAlignment("left");

  aba.setRowHeights(1, 2, 30);

  aba.getRange("A3:H3")
    .merge()
    .setValue("AAAEMS | Controle esportivo em torneio")
    .setBackground(AAAEMS.cores.fundo)
    .setFontColor("#64748B");

  configurarConteudo(aba, nome, categoria);
}


// CABEÇALHOS DAS TABELAS

function criarCabecalho(aba, colunas, cor) {
  aba.getRange(4, 1, 1, colunas.length)
    .setValues([colunas])
    .setBackground(cor)
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setWrap(true);

  aba.setRowHeight(4, 40);
}


// CONTEÚDO INICIAL DE CADA ABA

function configurarConteudo(aba, nome, categoria) {
  const cor = AAAEMS.cores[categoria];

  if (nome === "Início") {
    criarCabecalho(
      aba,
      ["Seção", "Descrição"],
      cor
    );

    const dados = [
      ["Configurações", "Regras do campeonato"],
      ["Atléticas", "Cadastro de participantes"],
      ["Coletivos", "Chaveamentos das equipes"],
      ["Individuais", "Controle das provas"],
      ["Melhor Cenário", "Pontuação máxima possível"],
      ["Pior Cenário", "Pontuação mínima garantida"]
    ];

    aba.getRange(5, 1, dados.length, 2)
      .setValues(dados);

    aba.setColumnWidth(1, 220);
    aba.setColumnWidth(2, 360);

    return;
  }


  if (nome === "Configurações") {
    criarCabecalho(
      aba,
      ["Parâmetro", "Valor", "Descrição"],
      cor
    );

    const dados = [
      ["Nome do torneio", "", "Identificação do evento"],
      ["Ano", "", "Ano da competição"],
      ["Pontuação 1º lugar", "", "Campeão"],
      ["Pontuação 2º lugar", "", "Vice-campeão"],
      ["Pontuação 3º lugar", "", "Terceiro colocado"],
      ["Pontuação 4º lugar", "", "Quarto colocado"],
      ["Eliminado nas quartas", "", "Pontos da fase"],
      ["Eliminado nas oitavas", "", "Pontos da fase"],
      ["Disputa de terceiro lugar", "", "Sim ou não"],
      ["Critério de desempate", "", "Conforme regulamento"]
    ];

    aba.getRange(5, 1, dados.length, 3)
      .setValues(dados);

    aba.getRange("B5:B14")
      .setBackground("#DBEAFE");

    aba.setColumnWidth(1, 240);
    aba.setColumnWidth(2, 200);
    aba.setColumnWidth(3, 330);

    return;
  }


  if (nome === "Atléticas") {
    criarCabecalho(
      aba,
      ["ID", "Nome da Atlética", "Sigla", "Instituição",
        "Status", "Observações"],
      cor
    );

    aba.setColumnWidth(2, 240);
    aba.setColumnWidth(4, 240);

    return;
  }


  if (categoria === "melhor" || categoria === "pior") {
    criarCabecalho(
      aba,
      [
        "Posição",
        "Atlética",
        "Pontos garantidos",
        "Pontos possíveis adicionais",
        "Pontuação máxima",
        "Pontuação mínima"
      ],
      cor
    );

    aba.setColumnWidth(2, 240);

    return;
  }


  const provasDesempenho = [
    "Natação",
    "Corrida",
    "Arremesso de Peso",
    "Salto em Distância"
  ];

  if (provasDesempenho.includes(nome)) {
    criarCabecalho(
      aba,
      [
        "Prova",
        "Categoria",
        "Atlética",
        "Atleta",
        "Resultado",
        "Colocação",
        "Pontuação",
        "Status"
      ],
      cor
    );

    return;
  }


  // Formato inicial das modalidades eliminatórias.
  criarCabecalho(
    aba,
    [
      "Jogo",
      "Fase",
      "Atlética A",
      "Atlética B",
      "Vencedor",
      "Eliminado",
      "Status",
      "Observações"
    ],
    cor
  );

  aba.getRange("E5:E50")
    .setBackground("#DBEAFE");

  aba.setColumnWidths(3, 4, 180);
}


// VALIDAÇÃO DA ESTRUTURA

function validarEstruturaAAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (catalogoIntermedAtivoAAAEMS_(ss)) {
    return mostrarDiagnosticoCatalogoIntermedAAAEMS_(ss);
  }


  const esperadas = AAAEMS.abas.map(item => item[0]);
  const existentes = ss.getSheets().map(
    aba => aba.getName()
  );

  const faltando = esperadas.filter(
    nome => !existentes.includes(nome)
  );

  const extras = existentes.filter(
    nome => !esperadas.includes(nome)
  );

  const problemas = [];

  if (ss.getName() !== AAAEMS.nome) {
    problemas.push("Nome da planilha incorreto.");
  }

  AAAEMS.abas.forEach(([nome, categoria], indice) => {
    const aba = ss.getSheetByName(nome);

    if (!aba) return;

    if (aba.getIndex() !== indice + 1) {
      problemas.push(nome + ": posição incorreta.");
    }

    const corAtual = aba.getTabColor() || "";

    if (
      corAtual.toUpperCase() !==
      AAAEMS.cores[categoria].toUpperCase()
    ) {
      problemas.push(nome + ": cor incorreta.");
    }

    const titulosAceitos = nome === "Configurações"
      ? ["CONFIGURAÇÕES", "CONFIGURADOR DE TORNEIO"]
      : [nome.toUpperCase()];

    if (!titulosAceitos.includes(
      aba.getRange("A1").getDisplayValue()
    )) {
      problemas.push(nome + ": título incorreto.");
    }

    if (!aba.getRange("A4").getDisplayValue()) {
      problemas.push(nome + ": cabeçalho ausente.");
    }
  });

  const aprovado =
    faltando.length === 0 &&
    extras.length === 0 &&
    problemas.length === 0;

  const relatorio = [
    "VALIDAÇÃO ESTRUTURAL AAAEMS",
    "",
    "Abas previstas: " + esperadas.length,
    "Abas encontradas: " + existentes.length,
    "",
    "Abas ausentes: " +
    (faltando.join(", ") || "Nenhuma"),
    "Abas extras: " +
    (extras.join(", ") || "Nenhuma"),
    "",
    "Inconsistências: " +
    (problemas.join("\n") || "Nenhuma"),
    "",
    "STATUS: " +
    (aprovado ? "APROVADO" : "REVISÃO NECESSÁRIA")
  ].join("\n");

  Logger.log(relatorio);

  SpreadsheetApp.getUi().alert(relatorio);
}
