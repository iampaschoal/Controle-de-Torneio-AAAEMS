
// ==================================================
// AAAEMS - MOTOR GERAL DE CHAVEAMENTOS
// Versão 1.0
// ==================================================

const AAAEMS_CHAVE = {
  versao: "AAAEMS_CHAVE_V1",
  bye: "BYE - VAGA LIVRE",

  fases: {
    "Oitavas": 16,
    "Quartas": 8,
    "Semifinal": 4,
    "Final": 2
  },

  resultados: [
    "A venceu",
    "B venceu",
    "A venceu por W.O.",
    "B venceu por W.O.",
    "Cabeça de chave"
  ],


  cores: {
    titulo: "#032444",
    cabecalho: "#032444",
    editavel: "#EDF5FF",
    automatico: "#F1F5F9",
    vencedor: "#DCFCE7",
    eliminado: "#FEE2E2",
    ouro: "#FFF4CC",
    texto: "#032444",
    alerta: "#FFF4CC"
  },


  linhaTecnica: 5,
  colunaTecnica: 27
};


// ==================================================
// LEITURA DAS CONFIGURAÇÕES DO TORNEIO
// ==================================================

function obterLocalCatalogoModalidadesAAAEMS_(abaConfiguracoes) {
  return abaConfiguracoes.getRange("M300").getValue() === "INTERMED_2026"
    ? { catalogo: 301, especiais: 391, quantidade: 26 }
    : { catalogo: 20, especiais: 118, quantidade: AAAEMS_CONFIG.modalidades.length };
}

function obterFaixaCatalogoModalidadesAAAEMS_(abaConfiguracoes) {
  const { catalogo, quantidade } = obterLocalCatalogoModalidadesAAAEMS_(abaConfiguracoes);
  return abaConfiguracoes.getRange(catalogo, 1, quantidade, 7);
}

function obterConfiguracaoChaveAAAEMS(nome, planilha) {
  const ss = planilha || SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName("Configurações");

  const { catalogo, especiais, quantidade } = obterLocalCatalogoModalidadesAAAEMS_(aba);
  const indice = aba.getRange(catalogo, 1, quantidade, 1).getValues().findIndex(
    item => item[0] === nome
  );

  if (indice < 0) {
    throw new Error("Modalidade não cadastrada.");
  }

  const config = aba.getRange(
    catalogo + indice, 1, 1, 7
  ).getValues()[0];

  const especial = aba.getRange(
    especiais + indice, 1, 1, 12
  ).getValues()[0];
  if (especial[0] !== nome) {
    throw new Error("As regras especiais de " + nome + " estão fora de ordem no catálogo.");
  }

  if (config[3] !== true) {
    throw new Error("A modalidade está inativa.");
  }

  if (config[2] !== "Chaveamento") {
    throw new Error(
      "A modalidade não utiliza chaveamento."
    );
  }

  const fase = config[4];
  const tamanho = AAAEMS_CHAVE.fases[fase];

  if (!tamanho) {
    throw new Error("Fase inicial inválida.");
  }

  const vagas = especial[1] === "Conforme fase"
    ? tamanho
    : Number(especial[1]);

  if (vagas !== tamanho) {
    throw new Error(
      "O tamanho da chave diverge da fase inicial."
    );
  }

  const terceiro = config[5] === "Padrão"
    ? aba.getRange("B13").getValue()
    : config[5];

  if (!["Sim", "Não"].includes(terceiro)) {
    throw new Error(
      "Defina a disputa de terceiro lugar."
    );
  }

  if (terceiro === "Sim" && tamanho === 2) {
    throw new Error(
      "Uma final direta não permite terceiro lugar."
    );
  }

  return {
    nome: nome,
    categoriaTema: config[1] === "Individual" ? "individual" : "coletivo",
    fase: fase,
    tamanho: tamanho,
    terceiro: terceiro === "Sim",
    bye: especial[2] === "Sim",
    cabeca: especial[3] === "Sim",
    wo: especial[4] === "Sim",
    previstos: especial[10],

    assinatura: [
      fase,
      tamanho,
      terceiro
    ].join("|")
  };
}


// ==================================================
// LEITURA DO CADASTRO DE ATLÉTICAS
// ==================================================

function obterAtleticasChaveAAAEMS(planilha) {
  const ss = planilha || SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName("Atléticas");

  const dados = aba.getRange(
    "A5:E104"
  ).getValues();

  const mapa = {};
  const nomes = new Set();
  const ids = new Set();

  dados.forEach(linha => {
    const id = String(linha[0]).trim();
    const nome = String(linha[1]).trim();
    const status = linha[4];

    if (!nome) return;

    if (!/^ATL-\d+$/.test(id)) {
      throw new Error(nome + ": ID inválido.");
    }

    const chave = nome.toLowerCase();

    if (
      nomes.has(chave) ||
      ids.has(id) ||
      chave === AAAEMS_CHAVE.bye.toLowerCase()
    ) {
      throw new Error(
        "Cadastro duplicado ou inválido: " + nome
      );
    }

    nomes.add(chave);
    ids.add(id);

    if (status === "Ativa") {
      mapa[nome] = id;
    }
  });

  return mapa;
}


// ==================================================
// CONSTRUÇÃO DA ÁRVORE DE CONFRONTOS
// ==================================================

function montarArvoreChaveAAAEMS(config) {
  const jogos = [];
  const tamanho = config.tamanho;

  let numero = 1;

  const etapas = [
    {
      fase: "Oitavas",
      vagas: 16,
      colunaE: 2,
      colunaD: 14
    },
    {
      fase: "Quartas",
      vagas: 8,
      colunaE: 4,
      colunaD: 12
    },
    {
      fase: "Semifinal",
      vagas: 4,
      colunaE: 6,
      colunaD: 10
    }
  ];

  let anterioresE = [];
  let anterioresD = [];

  etapas.forEach(etapa => {
    if (etapa.vagas > tamanho) return;

    const jogosPorLado = etapa.vagas / 4;

    const atuaisE = [];
    const atuaisD = [];

    ["Esquerda", "Direita"].forEach(lado => {
      const anteriores = lado === "Esquerda"
        ? anterioresE
        : anterioresD;

      for (let i = 0; i < jogosPorLado; i++) {

        const linha = 3 +
          ((i + 0.5) * 32 / jogosPorLado);

        const jogo = {
          id: "J" + String(numero++).padStart(2, "0"),
          fase: etapa.fase,
          lado: lado,

          linha: linha,

          coluna: lado === "Esquerda"
            ? etapa.colunaE
            : etapa.colunaD,

          inicial: anteriores.length === 0,

          origemA: anteriores[i * 2] || "",
          origemB: anteriores[i * 2 + 1] || "",

          terceiro: false
        };

        jogos.push(jogo);

        if (lado === "Esquerda") {
          atuaisE.push(jogo.id);
        } else {
          atuaisD.push(jogo.id);
        }
      }
    });

    anterioresE = atuaisE;
    anterioresD = atuaisD;
  });

  const final = {
    id: "J" + String(numero++).padStart(2, "0"),
    fase: "Final",
    lado: "Centro",
    linha: 19,
    coluna: 8,
    inicial: tamanho === 2,
    origemA: anterioresE[0] || "",
    origemB: anterioresD[0] || "",
    terceiro: false
  };

  jogos.push(final);

  if (config.terceiro) {
    jogos.push({
      id: "J" + String(numero++).padStart(2, "0"),
      fase: "3º lugar",
      lado: "Centro",
      linha: 40,
      coluna: 8,
      inicial: false,
      origemA: anterioresE[0],
      origemB: anterioresD[0],
      terceiro: true
    });
  }

  return jogos;
}


// ==================================================
// GERAR CHAVEAMENTO DA MODALIDADE ATUAL
// ==================================================

function gerarChaveamentoAAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getActiveSheet();

  gerarChaveamentoModalidadeAAAEMS(aba.getName());
}


function gerarChaveamentoModalidadeAAAEMS(nome, somenteNova = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(nome);

  if (!aba) {
    throw new Error("Aba da modalidade não encontrada.");
  }

  const config = obterConfiguracaoChaveAAAEMS(nome);
  const atleticas = obterAtleticasChaveAAAEMS();

  if (Object.keys(atleticas).length < 2) {
    throw new Error(
      "Cadastre pelo menos duas atléticas ativas."
    );
  }

  const lock = LockService.getScriptLock()
  lock.waitLock(30000);

  try {

    if (somenteNova && aba.getMaxColumns() >= 27 &&
      aba.getRange("AA1").getValue() === AAAEMS_CHAVE.versao) {
      return false;
    }

    if (aba.getMaxColumns() < 40) {
      aba.insertColumnsAfter(
        aba.getMaxColumns(),
        40 - aba.getMaxColumns()
      );
    }

    if (aba.getMaxRows() < 50) {
      aba.insertRowsAfter(
        aba.getMaxRows(),
        50 - aba.getMaxRows()
      );
    }

    const marcador = aba.getRange("AA1").getValue();

    if (marcador === AAAEMS_CHAVE.versao) {

      if (
        aba.getRange("AB1").getValue() !==
        config.assinatura
      ) {
        throw new Error(
          "A fase inicial ou terceiro lugar foi alterado. " +
          "Não recriaremos uma chave existente automaticamente."
        );
      }

      atualizarChaveInternaAAAEMS(
        aba, config, atleticas
      );

    } else {

      // Segurança: não sobrescrever confrontos existentes.
      const existentes = aba.getRange(
        "A5:O50"
      ).getValues();

      if (existentes.some(
        linha => linha.some(v => v !== "")
      )) {
        throw new Error(
          "A modalidade já possui dados. " +
          "A geração foi cancelada para preservá-los."
        );
      }

      const tecnicos = aba.getRange(
        "AA1:AN20"
      ).getValues();

      if (tecnicos.some(
        linha => linha.some(v => v !== "")
      )) {
        throw new Error(
          "A área técnica contém dados inesperados."
        );
      }

      const jogos = montarArvoreChaveAAAEMS(config);

      desenharChaveamentoAAAEMS(
        aba, config, jogos, atleticas
      );

      configurarBaseTecnicaChaveAAAEMS(
        aba, config
      );

      aplicarTemaAbaAAAEMS(aba, config.categoriaTema);

      atualizarChaveInternaAAAEMS(
        aba, config, atleticas
      );
    }

    SpreadsheetApp.flush();

  } finally {
    lock.releaseLock();
  }

  ss.setActiveSheet(aba);

  ss.toast(
    "Chaveamento disponível.",
    "AAAEMS",
    5
  );
  return true;
}

function gerarChaveamentosPendentesAAAEMS() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  const configuracoes = planilha.getSheetByName("Configurações");
  const catalogo = obterFaixaCatalogoModalidadesAAAEMS_(configuracoes).getValues();
  const gerados = [];
  const preservados = [];
  const falhas = [];

  for (const [nome, , formato, ativa] of catalogo) {
    if (!nome || ativa !== true || formato !== "Chaveamento") continue;
    const aba = planilha.getSheetByName(nome);
    try {
      const existeChave = aba && aba.getMaxColumns() >= 27 &&
        aba.getRange("AA1").getValue() === AAAEMS_CHAVE.versao;
      if (existeChave || !gerarChaveamentoModalidadeAAAEMS(nome, true)) {
        preservados.push(nome);
      } else {
        gerados.push(nome);
      }
    } catch (erro) {
      falhas.push({ nome, erro: erro.message });
    }
  }

  Logger.log(JSON.stringify({ gerados, preservados, falhas }, null, 2));
  if (falhas.length) {
    throw new Error("Algumas chaves não foram geradas. Confira os detalhes no registro de execução.");
  }
}


// ==================================================
// INTERFACE VISUAL BILATERAL
// ==================================================

function desenharChaveamentoAAAEMS(
  aba, config, jogos, atleticas
) {
  const cores = AAAEMS_CHAVE.cores;

  aba.setFrozenRows(0);

  aba.getRange("A1:O50")
    .breakApart()
    .clear();

  aba.setHiddenGridlines(true);

  aba.getRange("A1:O50")
    .setFontFamily("Arial")
    .setFontSize(10)
    .setVerticalAlignment("middle")
    .setBackground("#FFFFFF")
    .setFontColor(cores.texto);

  aba.setColumnWidths(1, 15, 24);

  [2, 4, 6, 8, 10, 12, 14].forEach(coluna => {
    aba.setColumnWidth(
      coluna,
      coluna === 8 ? 210 : 185
    );
  });

  aba.setRowHeights(1, 50, 26);

  aba.getRange("A1:O2")
    .merge()
    .setValue(config.nome.toUpperCase())
    .setBackground("#334155")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setFontSize(22)
    .setHorizontalAlignment("center");

  aba.getRange("A3:O3")
    .merge()
    .setValue(
      "AAAEMS | " + config.fase +
      " | " + config.tamanho + " vagas"
    )
    .setBackground("#F1F5F9")
    .setFontColor("#64748B")
    .setHorizontalAlignment("center");

  aba.getRange("B4:F4")
    .merge()
    .setValue("CHAVE ESQUERDA")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  aba.getRange("J4:N4")
    .merge()
    .setValue("CHAVE DIREITA")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  aba.getRange("H4")
    .setValue("FINAL")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  const titulos = {
    2: "OITAVAS",
    4: "QUARTAS",
    6: "SEMIFINAL",
    10: "SEMIFINAL",
    12: "QUARTAS",
    14: "OITAVAS"
  };

  Object.keys(titulos).forEach(c => {
    const coluna = Number(c);

    if (jogos.some(j => j.coluna === coluna)) {
      aba.getRange(5, coluna)
        .setValue(titulos[coluna])
        .setBackground("#E2E8F0")
        .setFontWeight("bold")
        .setHorizontalAlignment("center");
    }
  });

  // Quadro de campeã.

  aba.getRange("H7")
    .setValue("CAMPEÃ DA MODALIDADE")
    .setBackground("#D4A017")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  aba.getRange("H8:H9")
    .merge()
    .setBackground(cores.ouro)
    .setFontWeight("bold")
    .setFontSize(14)
    .setWrap(true)
    .setHorizontalAlignment("center");

  const participantes = Object.keys(atleticas).sort();

  if (config.bye || config.cabeca) {
    participantes.push(AAAEMS_CHAVE.bye);
  }

  const regraParticipante = SpreadsheetApp
    .newDataValidation()
    .requireValueInList(participantes, true)
    .setAllowInvalid(false)
    .setHelpText(
      "Selecione uma atlética ou uma vaga livre confirmada."
    )
    .build();

  const resultados = [
    "A venceu",
    "B venceu"
  ];

  if (config.wo) {
    resultados.push(
      "A venceu por W.O.",
      "B venceu por W.O."
    );
  }

  if (config.cabeca) {
    resultados.push("Cabeça de chave");
  }

  const regraResultado = SpreadsheetApp
    .newDataValidation()
    .requireValueInList(resultados, true)
    .setAllowInvalid(false)
    .build();

  jogos.forEach(jogo => {
    const r = jogo.linha;
    const c = jogo.coluna;

    aba.getRange(r, c, 5, 1)
      .setBorder(
        true, true, true, true,
        false, true,
        "#CBD5E1",
        SpreadsheetApp.BorderStyle.SOLID
      );

    aba.getRange(r, c)
      .setValue(jogo.id + " | " + jogo.fase)
      .setBackground(cores.cabecalho)
      .setFontColor("#FFFFFF")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");

    const equipes = aba.getRange(r + 1, c, 2, 1);

    equipes
      .setBackground(
        jogo.inicial
          ? cores.editavel
          : cores.automatico
      )
      .setWrap(true)
      .setHorizontalAlignment("left");

    if (jogo.inicial) {
      equipes.setDataValidation(regraParticipante);

      aba.getRange(r + 1, c)
        .setNote("Participante A");

      aba.getRange(r + 2, c)
        .setNote("Participante B");
    } else {
      equipes.setNote(
        "Participantes definidos automaticamente."
      );
    }

    aba.getRange(r + 3, c)
      .setDataValidation(regraResultado)
      .setBackground(cores.editavel)
      .setFontColor("#1E40AF")
      .setNote(
        "A corresponde à primeira atlética; " +
        "B corresponde à segunda."
      );

    aba.getRange(r + 4, c)
      .setBackground(cores.automatico)
      .setFontColor("#64748B")
      .setWrap(true)
      .setFontSize(9);
  });

  // Conectores entre as fases.
  desenharConectoresChaveAAAEMS(aba, jogos);

  aba.getRange("B47:N47")
    .merge()
    .setValue(
      "AZUL: preenchimento manual | CINZA: automático"
    )
    .setFontColor("#64748B");

  aba.getRange("B48:N48")
    .merge()
    .setValue(
      "A = primeira equipe | B = segunda equipe | " +
      "BYE = vaga livre confirmada"
    )
    .setFontColor("#64748B");

  aba.setFrozenRows(5);
}


// ==================================================
// CONECTORES VISUAIS
// ==================================================

function desenharConectoresChaveAAAEMS(aba, jogos) {
  const mapa = {};

  jogos.forEach(j => mapa[j.id] = j);

  const cor = "#94A3B8";
  const estilo = SpreadsheetApp.BorderStyle.SOLID;

  jogos.forEach(destino => {
    if (destino.terceiro) return;

    [destino.origemA, destino.origemB]
      .filter(Boolean)
      .forEach(id => {
        const origem = mapa[id];

        if (!origem) return;

        const esquerda =
          origem.coluna < destino.coluna;

        const colunaConector = origem.coluna +
          (esquerda ? 1 : -1);

        const linhaOrigem = origem.linha + 2;
        const linhaDestino = destino.linha + 2;

        const inicio = Math.min(
          linhaOrigem, linhaDestino
        );

        const quantidade =
          Math.abs(linhaOrigem - linhaDestino) + 1;

        aba.getRange(
          inicio,
          colunaConector,
          quantidade,
          1
        ).setBorder(
          null, true, null, null,
          null, null, cor, estilo
        );

        [linhaOrigem, linhaDestino].forEach(linha => {
          aba.getRange(linha, colunaConector)
            .setBorder(
              true, null, null, null,
              null, null, cor, estilo
            );
        });
      });
  });
}


// ==================================================
// BASE TÉCNICA OCULTA
// ==================================================

function configurarBaseTecnicaChaveAAAEMS(
  aba, config
) {
  aba.getRange("AA1")
    .setValue(AAAEMS_CHAVE.versao);

  aba.getRange("AB1")
    .setValue(config.assinatura);

  aba.getRange("AA4:AN4").setValues([[
    "Jogo",
    "Fase",
    "Lado",
    "Participante A",
    "Participante B",
    "ID A",
    "ID B",
    "Vencedora",
    "Eliminada",
    "ID vencedora",
    "ID eliminada",
    "Tipo de avanço",
    "Estado",
    "Resultado informado"
  ]]);

  aba.hideColumns(27, 14);
}


// ==================================================
// PROCESSAMENTO DOS CONFRONTOS
// ==================================================


function atualizarChaveInternaAAAEMS(
  aba, config, atleticas
) {

  // Atualiza as listas conforme o regulamento.
  atualizarListasChaveAAAEMS(
    aba, config, atleticas
  );

  const jogos = montarArvoreChaveAAAEMS(config);
  const bye = AAAEMS_CHAVE.bye;
  const cores = AAAEMS_CHAVE.cores;


  const anteriores = {};

  aba.getRange("AA5:AN20")
    .getValues()
    .forEach(linha => {
      if (linha[0]) {
        anteriores[linha[0]] = linha;
      }
    });

  const resultadoJogos = {};
  const registros = [];
  const contagem = {};

  const entradas = {};

  // Ler todas as posições iniciais.
  jogos.filter(j => j.inicial)
    .forEach(j => {

      const valores = aba.getRange(
        j.linha + 1,
        j.coluna,
        2,
        1
      ).getValues().flat();

      entradas[j.id] = valores.map(v =>
        String(v).trim()
      );

      entradas[j.id].forEach(nome => {
        if (nome && nome !== bye) {
          contagem[nome] = (contagem[nome] || 0) + 1;
        }
      });
    });


  function obterOrigem(id, eliminado) {
    const origem = resultadoJogos[id];

    if (!origem || origem.tipo === "W.O. DUPLO") return null;

    if (
      origem.estado !== "CONCLUÍDO" &&
      origem.estado !== "VAZIO"
    ) {
      return null;
    }

    return (
      eliminado
        ? origem.eliminada
        : origem.vencedora
    ) || bye;
  }


  jogos.forEach(jogo => {

    const r = jogo.linha;
    const c = jogo.coluna;

    let a;
    let b;

    if (jogo.inicial) {
      [a, b] = entradas[jogo.id];

      a = a || null;
      b = b || null;

    } else {

      a = obterOrigem(
        jogo.origemA, jogo.terceiro
      );

      b = obterOrigem(
        jogo.origemB, jogo.terceiro
      );

      aba.getRange(r + 1, c, 2, 1)
        .setValues([
          [a || ""],
          [b || ""]
        ]);
    }

    const celulaResultado = aba.getRange(r + 3, c);

    let escolha = String(
      celulaResultado.getValue()
    );

    const idA = atleticas[a] || "";
    const idB = atleticas[b] || "";

    const anterior = anteriores[jogo.id];

    // Invalida resultados dependentes quando
    // algum participante do confronto muda.

    if (anterior && (
      anterior[3] !== (a || "") ||
      anterior[4] !== (b || "") ||
      anterior[5] !== idA ||
      anterior[6] !== idB
    )) {
      celulaResultado.clearContent();
      escolha = "";
    }

    let estado = "PENDENTE";
    let tipo = "";
    let vencedora = "";
    let eliminada = "";
    let mensagem = "";

    const origens = [resultadoJogos[jogo.origemA], resultadoJogos[jogo.origemB]];
    const semisComWODuplo = origens.filter(origem => origem?.tipo === "W.O. DUPLO");
    const outraSemi = origens.find(origem => origem?.tipo !== "W.O. DUPLO");

    const duplicada =
      (a && a !== bye && contagem[a] > 1) ||
      (b && b !== bye && contagem[b] > 1);

    const invalida =
      (a && a !== bye && !idA) ||
      (b && b !== bye && !idB);

    if (duplicada || invalida) {

      estado = "ERRO";
      mensagem = duplicada
        ? "Atlética duplicada na chave."
        : "Atlética inválida ou inativa.";

    } else if (
      a && b &&
      a !== bye &&
      b !== bye &&
      a === b
    ) {

      estado = "ERRO";
      mensagem = "Confronto duplicado.";

    } else if (jogo.fase === "Final" && semisComWODuplo.length) {
      if (semisComWODuplo.length === 2 ||
        (outraSemi && ["ERRO", "VAZIO", "CONCLUÍDO"].includes(outraSemi.estado) &&
          (outraSemi.tipo !== "VITÓRIA NORMAL" || !outraSemi.vencedora))) {
        estado = "ERRO";
        mensagem = "W.O. duplo na semifinal: revisar encerramento.";
      } else if (outraSemi?.estado === "CONCLUÍDO") {
        vencedora = outraSemi.vencedora;
        tipo = "FINAL DISPENSADA POR W.O. DUPLO";
        estado = "CONCLUÍDO";
        mensagem = "Final dispensada por W.O. duplo na semifinal.";
      } else {
        mensagem = "Aguardando o resultado da outra semifinal.";
      }

    } else if (!a || !b) {

      mensagem = "Aguardando participantes.";

    } else if (
      (a === bye || b === bye) &&
      !config.bye &&
      !config.cabeca &&
      !jogo.terceiro
    ) {

      estado = "ERRO";
      mensagem = "Vaga livre não permitida.";

    } else if (a === bye && b === bye) {

      estado = "VAZIO";
      tipo = "VAGA LIVRE";
      mensagem = "Confronto sem participantes.";

    } else if (a === bye || b === bye) {

      if (jogo.terceiro) {
        mensagem =
          "Terceiro lugar exige revisão.";
      } else {

        const cabeca =
          escolha === "Cabeça de chave";

        if (cabeca && !config.cabeca) {

          estado = "ERRO";
          mensagem =
            "Cabeça de chave não permitida.";

        } else if (
          !cabeca && !config.bye
        ) {

          mensagem =
            "Confirme como cabeça de chave.";

        } else {

          vencedora = a === bye ? b : a;
          tipo = cabeca
            ? "CABEÇA DE CHAVE"
            : "BYE";

          estado = "CONCLUÍDO";

          mensagem = cabeca
            ? "Classificação direta."
            : "Avanço automático por BYE.";
        }
      }

    } else if (
      escolha === "A venceu" ||
      escolha === "B venceu"
    ) {

      vencedora = escolha === "A venceu"
        ? a
        : b;

      eliminada = vencedora === a ? b : a;

      tipo = "VITÓRIA NORMAL";
      estado = "CONCLUÍDO";
      mensagem = "Resultado confirmado.";

    } else if (
      escolha === "A venceu por W.O." ||
      escolha === "B venceu por W.O."
    ) {

      if (!config.wo) {

        estado = "ERRO";
        mensagem = "W.O. não permitido.";

      } else {

        vencedora =
          escolha === "A venceu por W.O."
            ? a
            : b;

        eliminada =
          vencedora === a ? b : a;

        tipo = "W.O.";
        estado = "CONCLUÍDO";
        mensagem = "Classificação por W.O.";
      }

    } else if (escolha === "W.O. duplo") {
      if (!config.wo || !["Semifinal", "Final"].includes(jogo.fase) ||
        !idA || !idB || idA === idB) {
        estado = "ERRO";
        mensagem = "W.O. duplo exige uma semifinal ou final com duas atléticas distintas.";
      } else {
        vencedora = "";
        eliminada = "";
        tipo = "W.O. DUPLO";
        estado = "CONCLUÍDO";
        mensagem = jogo.fase + " encerrada por W.O. duplo.";
      }

    } else if (escolha) {

      estado = "ERRO";
      mensagem = "Resultado incompatível.";

    } else {

      mensagem = "Aguardando resultado.";
    }


    // Remove resultados prematuros ou incompatíveis.

    if (
      escolha &&
      (
        estado === "ERRO" ||
        !a ||
        !b ||
        estado === "VAZIO" ||
        (
          tipo === "BYE" &&
          escolha !== ""
        ) ||
        (
          jogo.terceiro &&
          (a === bye || b === bye)
        )
      )
    ) {
      celulaResultado.clearContent();
      escolha = "";
    }


    // Atualização das cores da interface.

    const fundoPadrao = jogo.inicial
      ? cores.editavel
      : cores.automatico;

    const celulaA = aba.getRange(r + 1, c);
    const celulaB = aba.getRange(r + 2, c);

    celulaA.setBackground(fundoPadrao);
    celulaB.setBackground(fundoPadrao);

    if (vencedora && vencedora === a) {
      celulaA.setBackground(cores.vencedor);
    }

    if (vencedora && vencedora === b) {
      celulaB.setBackground(cores.vencedor);
    }

    if (eliminada && eliminada === a) {
      celulaA.setBackground(cores.eliminado);
    }

    if (eliminada && eliminada === b) {
      celulaB.setBackground(cores.eliminado);
    }

    aba.getRange(r + 4, c)
      .setValue(mensagem)
      .setBackground(
        estado === "ERRO"
          ? cores.eliminado
          : estado === "CONCLUÍDO"
            ? cores.vencedor
            : cores.automatico
      );

    resultadoJogos[jogo.id] = {
      vencedora,
      eliminada,
      estado,
      tipo
    };

    registros.push([
      jogo.id,
      jogo.fase,
      jogo.lado,
      a || "",
      b || "",
      idA,
      idB,
      vencedora,
      eliminada,
      atleticas[vencedora] || "",
      atleticas[eliminada] || "",
      tipo,
      estado,
      escolha
    ]);
  });


  // Atualização da campeã.

  const final = jogos.find(
    j => j.fase === "Final"
  );

  const campea =
    resultadoJogos[final.id].vencedora;

  aba.getRange("H8")
    .setValue(campea || "A definir");


  // Recalcula a base técnica sem duplicar registros.

  aba.getRange("AA5:AN20")
    .clearContent();

  aba.getRange(
    5, 27, registros.length, 14
  ).setValues(registros);

  SpreadsheetApp.flush();
}


// ==================================================
// ATUALIZAÇÃO MANUAL
// ==================================================

function atualizarChaveamentoAAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getActiveSheet();

  if (
    aba.getRange("AA1").getValue() !==
    AAAEMS_CHAVE.versao
  ) {
    throw new Error(
      "Esta modalidade ainda não possui chaveamento."
    );
  }

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  try {

    const config = obterConfiguracaoChaveAAAEMS(
      aba.getName()
    );

    if (
      aba.getRange("AB1").getValue() !==
      config.assinatura
    ) {
      throw new Error(
        "A estrutura configurada foi alterada."
      );
    }

    atualizarChaveInternaAAAEMS(
      aba,
      config,
      obterAtleticasChaveAAAEMS()
    );

  } finally {
    lock.releaseLock();
  }

  ss.toast(
    "Chaveamento atualizado.",
    "AAAEMS",
    3
  );
}


// ==================================================
// PROCESSAMENTO AUTOMÁTICO DE EDIÇÕES
// ==================================================

function processarEdicaoChaveAAAEMS(e) {
  const aba = e.range.getSheet();

  if (aba.getName() === "Configurações") return;

  if (aba.getMaxColumns() < 40) return;

  if (
    aba.getRange("AA1").getValue() !==
    AAAEMS_CHAVE.versao
  ) {
    return;
  }

  if (e.range.getLastRow() < 7) return;
  if (e.range.getRow() > 44) return;
  if (e.range.getColumn() > 14) return;

  const configuracoes = e.source.getSheetByName("Configurações");
  if (!configuracoes || !obterFaixaCatalogoModalidadesAAAEMS_(configuracoes).getValues()
    .some(([nome, , formato, ativa]) =>
      nome === aba.getName() && formato === "Chaveamento" && ativa === true
    )) return;

  const lock = LockService.getScriptLock()

  if (!lock.tryLock(5000)) {
    e.source.toast(
      "Use AAAEMS > Atualizar chaveamento.",
      "AAAEMS"
    );
    return;
  }

  try {

    const config = obterConfiguracaoChaveAAAEMS(
      aba.getName()
    );

    if (
      aba.getRange("AB1").getValue() !==
      config.assinatura
    ) {
      throw new Error(
        "Configuração estrutural alterada."
      );
    }

    atualizarChaveInternaAAAEMS(
      aba,
      config,
      obterAtleticasChaveAAAEMS()
    );

  } catch (erro) {

    e.source.toast(
      erro.message,
      "AAAEMS - Atenção",
      8
    );

    Logger.log(erro.message);

  } finally {
    lock.releaseLock();
  }
}


// ==================================================
// VALIDAÇÃO GERAL DO CHAVEAMENTO
// ==================================================

function validarChaveamentoAAAEMS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getActiveSheet();

  atualizarChaveamentoAAAEMS();

  const config = obterConfiguracaoChaveAAAEMS(
    aba.getName()
  );

  const jogos = montarArvoreChaveAAAEMS(config);

  const dados = aba.getRange(
    5, 27, jogos.length, 14
  ).getValues();

  const erros = [];
  const participantes = new Set();

  let concluidos = 0;
  let pendentes = 0;
  let vazios = 0;
  let wo = 0;
  let byes = 0;
  let cabecas = 0;
  let vagasPendentes = 0;

  jogos.forEach(j => {
    if (!j.inicial) return;

    const entradas = aba.getRange(
      j.linha + 1,
      j.coluna,
      2,
      1
    ).getValues().flat();

    entradas.forEach(valor => {

      const nome = String(valor).trim();

      if (!nome) {
        vagasPendentes++;
        return;
      }

      if (nome === AAAEMS_CHAVE.bye) return;

      if (participantes.has(nome)) {
        erros.push("Atlética duplicada: " + nome);
      }

      participantes.add(nome);
    });
  });

  dados.forEach((linha, i) => {

    if (linha[0] !== jogos[i].id) {
      erros.push("Registro de jogo incompatível.");
    }

    if (linha[12] === "ERRO") {
      erros.push(linha[0] + ": verificar confronto.");
    }

    if (linha[12] === "CONCLUÍDO") concluidos++;
    if (linha[12] === "PENDENTE") pendentes++;
    if (linha[12] === "VAZIO") vazios++;

    if (linha[11] === "W.O.") wo++;
    if (linha[11] === "BYE") byes++;
    if (linha[11] === "CABEÇA DE CHAVE") cabecas++;
  });

  const quantidadeDivergente =
    config.previstos !== "" &&
    Number(config.previstos) !== participantes.size;

  const montagemCompleta =
    vagasPendentes === 0 &&
    participantes.size >= 2 &&
    !quantidadeDivergente &&
    erros.length === 0;

  const status = erros.length
    ? "REVISÃO NECESSÁRIA"
    : montagemCompleta
      ? "MONTAGEM APROVADA"
      : "MONTAGEM PENDENTE";

  const relatorio = [
    "VALIDAÇÃO DE CHAVEAMENTO AAAEMS",
    "",
    "Modalidade: " + config.nome,
    "Fase inicial: " + config.fase,
    "Capacidade: " + config.tamanho,
    "Participantes: " + participantes.size,
    "Vagas não preenchidas: " + vagasPendentes,
    "",
    "Confrontos previstos: " + jogos.length,
    "Concluídos: " + concluidos,
    "Pendentes: " + pendentes,
    "Sem participantes: " + vazios,
    "",
    "W.O.: " + wo,
    "BYE: " + byes,
    "Cabeças de chave: " + cabecas,
    "",
    quantidadeDivergente
      ? "ATENÇÃO: quantidade prevista divergente."
      : "Quantidade de participantes conferida.",
    "",
    "Erros: " + erros.length,
    erros.join("\n") || "Nenhum erro.",
    "",
    "STATUS: " + status
  ].join("\n");

  Logger.log(relatorio);

  SpreadsheetApp.getUi().alert(relatorio);
}


// ==================================================
// ATUALIZAÇÃO DINÂMICA DAS LISTAS DO CHAVEAMENTO
// ==================================================

function atualizarListasChaveAAAEMS(
  aba, config, atleticas
) {

  const jogos = montarArvoreChaveAAAEMS(config);

  // Participantes ativos do cadastro central.
  const participantes = Object.keys(atleticas).sort();

  // Disponibiliza vagas livres quando permitido.
  if (config.bye || config.cabeca) {
    participantes.push(AAAEMS_CHAVE.bye);
  }

  const regraParticipantes = SpreadsheetApp
    .newDataValidation()
    .requireValueInList(participantes, true)
    .setAllowInvalid(false)
    .setHelpText(
      "Selecione uma atlética ou uma vaga livre confirmada."
    )
    .build();

  // Resultados permitidos pelo regulamento.
  const resultados = [
    "A venceu",
    "B venceu"
  ];

  if (config.wo) {
    resultados.push(
      "A venceu por W.O.",
      "B venceu por W.O."
    );
  }

  if (config.cabeca) {
    resultados.push("Cabeça de chave");
  }

  const regraResultados = SpreadsheetApp
    .newDataValidation()
    .requireValueInList(resultados, true)
    .setAllowInvalid(false)
    .setHelpText(
      "Selecione o resultado oficial do confronto."
    )
    .build();

  const regraResultadoWODuplo = config.wo
    ? regraResultados.copy()
      .requireValueInList([...resultados, "W.O. duplo"], true)
      .build()
    : regraResultados;

  jogos.forEach(jogo => {

    // Atualiza as listas dos participantes iniciais.
    if (jogo.inicial) {

      aba.getRange(
        jogo.linha + 1,
        jogo.coluna,
        2,
        1
      ).setDataValidation(regraParticipantes);

    }

    // Atualiza as opções de resultado.
    aba.getRange(
      jogo.linha + 3,
      jogo.coluna
    ).setDataValidation(
      ["Semifinal", "Final"].includes(jogo.fase)
        ? regraResultadoWODuplo : regraResultados
    );

  });

}
