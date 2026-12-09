
// ==================================================
// AAAEMS - CONFIGURADOR DE TORNEIO 2.0
// Módulo: Regulamento.gs
// ==================================================

const AAAEMS_REG = {
  aba: "Configurações",
  versao: "2.0",

  linhas: {
    geral: 69,
    progressao: 95,
    especiais: 118,
    provas: 141
  },

  capacidadeProvas: 100,

  cores: {
    titulo: "#334155",
    cabecalho: "#475569",
    editavel: "#DBEAFE",
    automatico: "#F1F5F9",
    texto: "#1E40AF"
  }
};


// ==================================================
// FUNÇÃO PRINCIPAL
// ==================================================

function configurarRegulamentoV2AAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(AAAEMS_REG.aba);
  if (catalogoIntermedAtivoAAAEMS_(ss)) {
    ss.setActiveSheet(aba);
    aba.getRange("A390:L416").activate();
    return mostrarDiagnosticoCatalogoIntermedAAAEMS_(ss);
  }

  if (!aba) {
    throw new Error("Aba Configurações não encontrada.");
  }

  if (aba.getRange("A19").getValue() !== "Modalidade") {
    throw new Error(
      "Execute primeiro o configurador original."
    );
  }

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  try {
    const linhasNecessarias = 240;

    if (aba.getMaxRows() < linhasNecessarias) {
      aba.insertRowsAfter(
        aba.getMaxRows(),
        linhasNecessarias - aba.getMaxRows()
      );
    }

    if (aba.getMaxColumns() < 12) {
      aba.insertColumnsAfter(
        aba.getMaxColumns(),
        12 - aba.getMaxColumns()
      );
    }

    configurarPontuacaoGeralV2AAAEMS(aba);
    configurarProgressaoV2AAAEMS(aba);
    configurarRegrasEspeciaisV2AAAEMS(aba);
    configurarProvasV2AAAEMS(aba);

    SpreadsheetApp.flush();

  } finally {
    lock.releaseLock();
  }

  ss.setActiveSheet(aba);
  aba.getRange("A67").activate();

  ss.toast(
    "Configurador 2.0 instalado.",
    "AAAEMS",
    5
  );

  validarRegulamentoV2AAAEMS();
}


// ==================================================
// FUNÇÕES AUXILIARES
// ==================================================

function tituloRegAAAEMS(aba, linha, largura, texto) {
  aba.getRange(linha, 1, 1, largura)
    .setBackground(AAAEMS_REG.cores.titulo)
    .setFontColor("#FFFFFF")
    .setFontWeight("bold");

  aba.getRange(linha, 1).setValue(texto);
  aba.setRowHeight(linha, 32);
}


function cabecalhoRegAAAEMS(aba, linha, colunas) {
  aba.getRange(linha, 1, 1, colunas.length)
    .setValues([colunas])
    .setBackground(AAAEMS_REG.cores.cabecalho)
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setWrap(true);

  aba.setRowHeight(linha, 52);
}


function listaRegAAAEMS(intervalo, opcoes) {
  const regra = SpreadsheetApp.newDataValidation()
    .requireValueInList(opcoes, true)
    .setAllowInvalid(false)
    .build();

  intervalo.setDataValidation(regra);
}


function numeroRegAAAEMS(intervalo) {
  const regra = SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(0)
    .setAllowInvalid(false)
    .setHelpText("Informe um número maior ou igual a zero.")
    .build();

  intervalo
    .setDataValidation(regra)
    .setNumberFormat("0.##");
}


function editavelRegAAAEMS(intervalo) {
  intervalo
    .setBackground(AAAEMS_REG.cores.editavel)
    .setFontColor(AAAEMS_REG.cores.texto)
    .setVerticalAlignment("middle");
}


// Preserva os dados já existentes.
// Só inicializa registros inteiramente vazios.

function inicializarRegAAAEMS(intervalo, padrao) {
  const atuais = intervalo.getValues();

  const dados = padrao.map((registro, i) => {
    const atual = atuais[i];

    if (atual.every(v => v === "")) {
      return registro;
    }

    if (atual[0] !== registro[0]) {
      throw new Error(
        "Dados inesperados na linha " +
        (intervalo.getRow() + i)
      );
    }

    return atual;
  });

  intervalo.setValues(dados);
}


// ==================================================
// BLOCO 04 - PONTUAÇÃO GERAL ACUMULATIVA
// ==================================================

function configurarPontuacaoGeralV2AAAEMS(aba) {

  tituloRegAAAEMS(
    aba, 67, 7,
    "PONTUAÇÃO ACUMULATIVA E REGRAS GERAIS"
  );

  cabecalhoRegAAAEMS(
    aba, 68,
    ["Parâmetro", "Valor", "Descrição"]
  );

  const dados = [
    [
      "Pontuar participação",
      "",
      "Ativa pontos por participação."
    ],
    [
      "Pontuar progressão",
      "",
      "Ativa pontos por avanço de fase."
    ],
    [
      "Pontuar colocação",
      "",
      "Utiliza a tabela de colocações original."
    ],
    [
      "Pontos de participação",
      "",
      "Pontos iniciais conforme regulamento."
    ],
    [
      "Avanço para quartas",
      "",
      "Pontos adicionais pela classificação."
    ],
    [
      "Avanço para semifinal",
      "",
      "Pontos adicionais pela classificação."
    ],
    [
      "Avanço para final",
      "",
      "Pontos adicionais pela classificação."
    ],
    [
      "Vitória na final",
      "",
      "Bônus de progressão pelo título, se existir."
    ],
    [
      "Condição de participação",
      "",
      "Define quando os pontos são concedidos."
    ],
    [
      "Pontuar avanço por W.O.",
      "",
      "Aplica pontos de progressão ao vencedor."
    ],
    [
      "Pontuar avanço por BYE",
      "",
      "Aplica pontos de progressão em vaga livre."
    ],
    [
      "Pontuar cabeça de chave",
      "",
      "Aplica pontos de fases puladas."
    ],
    [
      "Participação do perdedor por W.O.",
      "",
      "Define se mantém pontos de participação."
    ],
    [
      "Pontos anteriores do perdedor por W.O.",
      "",
      "Define se mantém pontos já acumulados."
    ],
    [
      "Penalidade por W.O.",
      "",
      "Quantidade de pontos a descontar."
    ],
    [
      "Penalidade por desclassificação",
      "",
      "Quantidade de pontos a descontar."
    ],
    [
      "Pontos anteriores na desclassificação",
      "",
      "Define se mantém pontos já acumulados."
    ],
    [
      "Permitir pontuação negativa",
      "",
      "Permite total negativo na modalidade."
    ],
    [
      "Base de participação individual",
      "",
      "Define a unidade de pontuação."
    ],
    [
      "Sem disputa de terceiro lugar",
      "",
      "Define a colocação dos semifinalistas eliminados."
    ],
    [
      "Observações do regulamento",
      "",
      "Regras complementares."
    ]
  ];

  inicializarRegAAAEMS(
    aba.getRange(69, 1, dados.length, 3),
    dados
  );

  editavelRegAAAEMS(
    aba.getRange("B69:B89")
  );

  aba.getRange("A69:C89").setWrap(true);
  aba.setRowHeights(69, 21, 55);

  const simNao = ["Sim", "Não"];

  [
    69, 70, 71, 78, 79, 80, 86
  ].forEach(linha => {
    listaRegAAAEMS(
      aba.getRange("B" + linha),
      simNao
    );
  });

  numeroRegAAAEMS(
    aba.getRange("B72:B76")
  );

  numeroRegAAAEMS(
    aba.getRange("B83:B84")
  );

  listaRegAAAEMS(
    aba.getRange("B77"),
    [
      "Inscrição confirmada",
      "Comparecimento confirmado",
      "Partida ou prova disputada"
    ]
  );

  listaRegAAAEMS(
    aba.getRange("B81"),
    ["Manter", "Retirar"]
  );

  listaRegAAAEMS(
    aba.getRange("B82"),
    ["Manter", "Retirar"]
  );

  listaRegAAAEMS(
    aba.getRange("B85"),
    ["Manter", "Retirar"]
  );

  listaRegAAAEMS(
    aba.getRange("B87"),
    [
      "Por atlética na modalidade",
      "Por atlética na prova",
      "Por atleta na prova"
    ]
  );

  listaRegAAAEMS(
    aba.getRange("B88"),
    [
      "Ambos em 3º lugar",
      "Ambos em 4º lugar",
      "Sem pontos de colocação",
      "Classificação manual"
    ]
  );

  aba.getRange("B76").setNote(
    "Não confundir com os pontos de campeão da " +
    "tabela de colocação. Os valores são adicionais."
  );

  aba.getRange("B83:B84").setNote(
    "Informe o valor positivo a ser descontado."
  );

  aba.getRange("B89").setWrap(true);
}


// ==================================================
// BLOCO 05 - PROGRESSÃO POR MODALIDADE
// ==================================================

function configurarProgressaoV2AAAEMS(aba) {
  const modalidades = AAAEMS_CONFIG.modalidades;
  const quantidade = modalidades.length;

  tituloRegAAAEMS(
    aba, 92, 10,
    "PONTUAÇÃO ACUMULATIVA POR MODALIDADE"
  );

  aba.getRange("A93").setValue(
    "Padrão herda a regra geral. Valor vazio herda a pontuação geral."
  );

  cabecalhoRegAAAEMS(
    aba, 94,
    [
      "Modalidade",
      "Participação",
      "Progressão",
      "Colocação",
      "Pts participação",
      "Avanço quartas",
      "Avanço semifinal",
      "Avanço final",
      "Vitória final",
      "Observações"
    ]
  );

  const dados = modalidades.map(([nome]) => [
    nome,
    "Padrão",
    "Padrão",
    "Padrão",
    "",
    "",
    "",
    "",
    "",
    ""
  ]);

  inicializarRegAAAEMS(
    aba.getRange(95, 1, quantidade, 10),
    dados
  );

  listaRegAAAEMS(
    aba.getRange(95, 2, quantidade, 3),
    ["Padrão", "Sim", "Não"]
  );

  numeroRegAAAEMS(
    aba.getRange(95, 5, quantidade, 5)
  );

  editavelRegAAAEMS(
    aba.getRange(95, 2, quantidade, 9)
  );

  aba.getRange(95, 1, quantidade, 1)
    .setBackground(AAAEMS_REG.cores.automatico);

  aba.setRowHeights(95, quantidade, 35);
  aba.getRange("E95:I113").setNote(
    "Deixe vazio para herdar a pontuação geral. " +
    "Informe zero para não conceder pontos."
  );
}


// ==================================================
// BLOCO 06 - REGRAS ESPECIAIS DO CHAVEAMENTO
// ==================================================

function configurarRegrasEspeciaisV2AAAEMS(aba) {
  const modalidades = AAAEMS_CONFIG.modalidades;
  const quantidade = modalidades.length;

  tituloRegAAAEMS(
    aba, 115, 12,
    "REGRAS ESPECIAIS E TAMANHO DO CHAVEAMENTO"
  );

  aba.getRange("A116").setValue(
    "A chave deve reproduzir os confrontos oficiais."
  );

  cabecalhoRegAAAEMS(
    aba, 117,
    [
      "Modalidade",
      "Vagas na chave",
      "Permitir BYE",
      "Permitir cabeça de chave",
      "Permitir W.O.",
      "Pontuar BYE",
      "Pontuar cabeça de chave",
      "Pontuar W.O.",
      "Penalidade W.O.",
      "Penalidade desclassificação",
      "Participantes previstos",
      "Observações"
    ]
  );

  const dados = modalidades.map(
    ([nome, categoria, formato]) => [
      nome,
      "Conforme fase",
      "",
      "",
      "",
      "Padrão",
      "Padrão",
      "Padrão",
      "",
      "",
      "",
      ""
    ]
  );

  inicializarRegAAAEMS(
    aba.getRange(118, 1, quantidade, 12),
    dados
  );

  listaRegAAAEMS(
    aba.getRange(118, 2, quantidade, 1),
    [
      "Conforme fase",
      "2",
      "4",
      "8",
      "16"
    ]
  );

  listaRegAAAEMS(
    aba.getRange(118, 3, quantidade, 3),
    ["Sim", "Não"]
  );

  listaRegAAAEMS(
    aba.getRange(118, 6, quantidade, 3),
    ["Padrão", "Sim", "Não"]
  );

  numeroRegAAAEMS(
    aba.getRange(118, 9, quantidade, 2)
  );

  const regraQuantidade = SpreadsheetApp
    .newDataValidation()
    .requireFormulaSatisfied(
      '=AND(ISNUMBER(K118);K118=INT(K118);K118>=0;K118<=100)'
    )
    .setAllowInvalid(false)
    .setHelpText("Informe um inteiro entre 0 e 100.")
    .build();

  aba.getRange(118, 11, quantidade, 1)
    .setDataValidation(regraQuantidade);

  editavelRegAAAEMS(
    aba.getRange(118, 2, quantidade, 11)
  );

  aba.getRange(118, 1, quantidade, 1)
    .setBackground(AAAEMS_REG.cores.automatico);

  aba.setRowHeights(118, quantidade, 35);

  aba.getRange("B118:B136").setNote(
    "Conforme fase utiliza a fase inicial definida " +
    "na tabela original: oitavas=16, quartas=8, " +
    "semifinal=4 e final=2."
  );

  aba.getRange("K118:K136").setNote(
    "Quantidade prevista de inscritos. " +
    "Não determina automaticamente os confrontos."
  );
}


// ==================================================
// BLOCO 07 - CONFIGURAÇÃO DE PROVAS INDIVIDUAIS
// ==================================================

function configurarProvasV2AAAEMS(aba) {
  const quantidade = AAAEMS_REG.capacidadeProvas;

  tituloRegAAAEMS(
    aba, 138, 12,
    "CONFIGURAÇÃO DE PROVAS INDIVIDUAIS"
  );

  aba.getRange("A139").setValue(
    "Cadastre uma linha para cada prova e categoria."
  );

  cabecalhoRegAAAEMS(
    aba, 140,
    [
      "Modalidade",
      "Nome da prova",
      "Categoria",
      "Formato",
      "Status",
      "Pts participação",
      "Pts 1º lugar",
      "Pts 2º lugar",
      "Pts 3º lugar",
      "Pts 4º lugar",
      "Unidade",
      "Observações"
    ]
  );

  const modalidadesIndividuais =
    AAAEMS_CONFIG.modalidades
      .filter(item => item[1] === "Individual")
      .map(item => item[0]);

  listaRegAAAEMS(
    aba.getRange(141, 1, quantidade, 1),
    modalidadesIndividuais
  );

  listaRegAAAEMS(
    aba.getRange(141, 4, quantidade, 1),
    [
      "Menor tempo",
      "Maior distância",
      "Classificação manual"
    ]
  );

  listaRegAAAEMS(
    aba.getRange(141, 5, quantidade, 1),
    ["Ativa", "Inativa"]
  );

  numeroRegAAAEMS(
    aba.getRange(141, 6, quantidade, 5)
  );

  listaRegAAAEMS(
    aba.getRange(141, 11, quantidade, 1),
    [
      "Segundos",
      "Milissegundos",
      "Metros",
      "Centímetros",
      "Posição"
    ]
  );

  editavelRegAAAEMS(
    aba.getRange(141, 1, quantidade, 12)
  );

  aba.getRange(141, 1, quantidade, 12)
    .setFontFamily("Arial")
    .setFontSize(10);

  aba.setRowHeights(141, quantidade, 35);

  aba.getRange("F141:J240").setNote(
    "Vazio herda a regra da modalidade. " +
    "Zero significa nenhum ponto."
  );
}


// ==================================================
// VALIDAÇÃO DO CONFIGURADOR 2.0
// ==================================================

function validarRegulamentoV2AAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName("Configurações");
  if (catalogoIntermedAtivoAAAEMS_(ss)) {
    return mostrarDiagnosticoCatalogoIntermedAAAEMS_(ss);
  }


  const erros = [];
  const pendencias = [];

  const quantidade = AAAEMS_CONFIG.modalidades.length;

  const geral = aba.getRange("B69:B89")
    .getValues()
    .flat();

  const progressao = aba.getRange(
    95, 1, quantidade, 10
  ).getValues();

  const especiais = aba.getRange(
    118, 1, quantidade, 12
  ).getValues();

  const configuracoes = aba.getRange(
    20, 1, quantidade, 7
  ).getValues();

  const pontosPadrao = aba.getRange(
    "B7:B12"
  ).getValues().flat();

  const pontosProprios = aba.getRange(
    45, 1, quantidade, 7
  ).getValues();

  const provas = aba.getRange(
    "A141:L240"
  ).getValues();

  const titulos = [
    ["A67", "PONTUAÇÃO ACUMULATIVA E REGRAS GERAIS"],
    ["A92", "PONTUAÇÃO ACUMULATIVA POR MODALIDADE"],
    ["A115", "REGRAS ESPECIAIS E TAMANHO DO CHAVEAMENTO"],
    ["A138", "CONFIGURAÇÃO DE PROVAS INDIVIDUAIS"]
  ];

  titulos.forEach(([celula, esperado]) => {
    if (aba.getRange(celula).getValue() !== esperado) {
      erros.push("Bloco ausente: " + esperado);
    }
  });

  const ehNumero = v =>
    typeof v === "number" &&
    Number.isFinite(v) &&
    v >= 0;

  const regraEfetiva = (valor, padrao) =>
    valor === "Padrão" || valor === ""
      ? padrao
      : valor;

  const pontoEfetivo = (valor, padrao) =>
    valor === "" ? padrao : valor;

  let ativas = 0;
  let chaveamentos = 0;
  let provasCadastradas = 0;

  // Validação das regras gerais.

  [0, 1, 2, 9, 10, 11, 17].forEach(i => {
    if (geral[i] === "") {
      pendencias.push(
        aba.getRange(69 + i, 1).getValue()
      );
    } else if (!["Sim", "Não"].includes(geral[i])) {
      erros.push(
        "Opção inválida na linha " + (69 + i)
      );
    }
  });

  [3, 4, 5, 6, 7, 14, 15].forEach(i => {
    if (geral[i] !== "" && !ehNumero(geral[i])) {
      erros.push(
        "Pontuação inválida na linha " + (69 + i)
      );
    }
  });

  // Validação por modalidade.

  const fases = {
    "Oitavas": 16,
    "Quartas": 8,
    "Semifinal": 4,
    "Final": 2
  };

  AAAEMS_CONFIG.modalidades.forEach(
    ([nome], i) => {

      const p = progressao[i];
      const e = especiais[i];
      const c = configuracoes[i];

      if (p[0] !== nome || e[0] !== nome || c[0] !== nome) {
        erros.push(nome + ": registro incompatível.");
        return;
      }

      p.slice(1, 4).forEach(v => {
        if (!["Padrão", "Sim", "Não"].includes(v)) {
          erros.push(nome + ": modo de pontos inválido.");
        }
      });

      p.slice(4, 9).forEach(v => {
        if (v !== "" && !ehNumero(v)) {
          erros.push(nome + ": pontos inválidos.");
        }
      });

      e.slice(8, 10).forEach(v => {
        if (v !== "" && !ehNumero(v)) {
          erros.push(nome + ": penalidade inválida.");
        }
      });

      if (c[3] !== true) return;

      ativas++;

      const participacao = regraEfetiva(
        p[1], geral[0]
      );

      const acumular = regraEfetiva(
        p[2], geral[1]
      );

      const colocacao = regraEfetiva(
        p[3], geral[2]
      );

      if (participacao === "Sim") {

        if (!ehNumero(pontoEfetivo(p[4], geral[3]))) {
          pendencias.push(
            nome + ": pontos de participação."
          );
        }

        if (!geral[8]) {
          pendencias.push(
            nome + ": condição de participação."
          );
        }
      }

      if (colocacao === "Sim") {
        const pontos = c[6] === true
          ? pontosProprios[i].slice(1)
          : pontosPadrao;

        if (pontos.some(v => !ehNumero(v))) {
          pendencias.push(
            nome + ": completar pontos de colocação."
          );
        }
      }

      if (c[2] !== "Chaveamento") return;

      chaveamentos++;

      const vagasFase = fases[c[4]];

      const vagas = e[1] === "Conforme fase"
        ? vagasFase
        : Number(e[1]);

      if (![2, 4, 8, 16].includes(vagas)) {
        erros.push(nome + ": tamanho de chave inválido.");
      }

      if (vagas !== vagasFase) {
        erros.push(
          nome + ": fase inicial e tamanho da chave divergem."
        );
      }

      const previstos = e[10];

      if (previstos !== "") {
        if (
          !Number.isInteger(previstos) ||
          previstos < 0 ||
          previstos > vagas
        ) {
          erros.push(
            nome + ": quantidade prevista incompatível."
          );
        }
      }

      if (acumular === "Sim") {
        for (let j = 5; j <= 8; j++) {
          const valor = pontoEfetivo(
            p[j],
            geral[j - 1]
          );

          if (!ehNumero(valor)) {
            pendencias.push(
              nome + ": completar pontos de progressão."
            );
            break;
          }
        }
      }

      if (e.slice(2, 5).some(v => v === "")) {
        pendencias.push(
          nome + ": definir BYE, cabeça de chave e W.O."
        );
      }
    }
  );

  // Validação das provas individuais.

  const chavesProvas = new Set();

  const individuais = AAAEMS_CONFIG.modalidades
    .filter(item => item[1] === "Individual")
    .map(item => item[0]);

  provas.forEach((p, i) => {
    if (p.every(v => v === "")) return;

    provasCadastradas++;

    const linha = 141 + i;

    if (!individuais.includes(p[0])) {
      erros.push(
        "Prova linha " + linha + ": modalidade inválida."
      );
    }

    if (!p[1] || !p[2] || !p[3] || !p[4]) {
      pendencias.push(
        "Prova linha " + linha + ": cadastro incompleto."
      );
    }

    if (p[0] && p[1] && p[2]) {

      const chave = [p[0], p[1], p[2]]
        .map(v => String(v).trim().toLowerCase())
        .join("|");

      if (chavesProvas.has(chave)) {
        erros.push(
          "Prova duplicada na linha " + linha
        );
      }

      chavesProvas.add(chave);
    }

    p.slice(5, 10).forEach(v => {
      if (v !== "" && !ehNumero(v)) {
        erros.push(
          "Prova linha " + linha + ": pontos inválidos."
        );
      }
    });
  });

  const status = erros.length
    ? "REVISÃO NECESSÁRIA"
    : "ESTRUTURA APROVADA";

  const resumo = [
    "VALIDAÇÃO AAAEMS - CONFIGURADOR 2.0",
    "",
    "Modalidades previstas: " + quantidade,
    "Modalidades ativas: " + ativas,
    "Chaveamentos ativos: " + chaveamentos,
    "Provas cadastradas: " + provasCadastradas,
    "",
    "Erros: " + erros.length,
    "Pendências identificadas: " + pendencias.length,
    "",
    "STATUS: " + status,
    "",
    erros.length
      ? erros.slice(0, 12).join("\n")
      : "Nenhum erro estrutural identificado.",
    "",
    "Pendências de regulamento não impedem a instalação.",
    "Consulte o registro de execução para detalhes."
  ].join("\n");

  Logger.log(
    resumo +
    "\n\nERROS:\n" +
    erros.join("\n") +
    "\n\nPENDÊNCIAS:\n" +
    pendencias.join("\n")
  );

  SpreadsheetApp.getUi().alert(resumo);
}
