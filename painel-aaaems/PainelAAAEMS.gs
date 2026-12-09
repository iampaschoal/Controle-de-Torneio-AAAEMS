function abrirPlanilhaPainelAAAEMS_() {
  const id = PropertiesService.getScriptProperties().getProperty("AAAEMS_PLANILHA_ID");
  if (id) return SpreadsheetApp.openById(id);
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  if (planilha) return planilha;
  throw new Error("Configure AAAEMS_PLANILHA_ID nas propriedades do script.");
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('AAAEMS | Painel esportivo')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getPainelAAAEMS() {
  const file = abrirPlanilhaPainelAAAEMS_();
  const read = (tab, range) =>
    file.getSheetByName(tab).getRange(range).getDisplayValues();

  const teams = read('Atléticas', 'A5:E104')
    .filter(([id, name, , , status]) => id && name && status === 'Ativa')
    .map(([id, name, short]) => ({ id, name: name.trim(), short }));

  const standings = read('Cenário Atual', 'A5:D104')
    .filter(row => row[3])
    .map(([rank, name, points, id]) => ({ rank, name, points, id }));

  const catalogo = obterFaixaCatalogoModalidadesAAAEMS_(
    file.getSheetByName('Configurações')
  ).getDisplayValues();

  const sports = catalogo
    .filter(row => row[0] && row[3].toUpperCase() === 'TRUE')
    .map(([name, group, format]) => {
      const tab = file.getSheetByName(name);
      const hasBracket = format === "Chaveamento" && tab && tab.getMaxColumns() >= 40 &&
        tab.getRange('AA1').getDisplayValue() === 'AAAEMS_CHAVE_V1';
      const rows = hasBracket ? tab.getRange('AA5:AN20').getDisplayValues() : [];
      const faseInicial = rows[0]?.[1];

      const games = rows.filter(row => row[0])
        .map(([code, phase, , a, b, aId, bId, winner, , , , type, state, result]) => ({
          code, phase, a, b, aId, bId, winner, type, state, result,
          inicial: Boolean(faseInicial) && phase === faseInicial
        }));

      return {
        name, group, format, games,
        sheet: tab ? tab.getSheetId() : null,
        permiteWO: Boolean(hasBracket && obterConfiguracaoChaveAAAEMS(name, file).wo)
      };
    });

  const cobertura = obterCoberturaCenariosAAAEMS_(file);
  const coletivosIntegrados = [
    { chave: "futebol", nome: "Futebol de Campo", confirmacao: "K5" },
    { chave: "futsalMasc", nome: "Futsal Masc", confirmacao: "K6" },
    { chave: "futsalFem", nome: "Futsal Fem", confirmacao: "K7" },
    { chave: "basqueteMasc", nome: "Basquete Masc", confirmacao: "K8" },
    { chave: "basqueteFem", nome: "Basquete Fem", confirmacao: "K9" },
    { chave: "handebolMasc", nome: "Handebol Masc", confirmacao: "K10" },
    { chave: "handebolFem", nome: "Handebol Fem", confirmacao: "K11" },
    { chave: "voleiMasc", nome: "Vôlei Masc", confirmacao: "K12" },
    { chave: "voleiFem", nome: "Vôlei Fem", confirmacao: "K13" },
    { chave: "pebolimMasc", nome: "Pebolim Masc" },
    { chave: "pebolimFem", nome: "Pebolim Fem" },
    { chave: "petecaMasc", nome: "Peteca Masc" },
    { chave: "petecaFem", nome: "Peteca Fem" }
  ];

  const apuracoesOficiais = {};
  const projecoes = {};
  const confirmacoesMigradas = obterConfirmacoesCatalogoAtivoAAAEMS_(file);

  for (const { chave, nome, confirmacao } of coletivosIntegrados) {
    const modalidade = sports.find(item =>
      item.name === nome && item.group === "Coletivo" && item.format === "Chaveamento");
    if (!modalidade) continue;
    if (!modalidade.games.length) {
      apuracoesOficiais[chave] = { estado: "Chaveamento ainda não gerado", colocacoes: [] };
      projecoes[chave] = { estado: "Chaveamento ainda não gerado", cenarios: [] };
      continue;
    }
    apuracoesOficiais[chave] = obterApuracaoOficialColetivoAAAEMS_(
      file, nome, confirmacoesMigradas?.get(nome) ?? confirmacao
    );
    projecoes[chave] = obterProjecoesModalidadeIntermedAAAEMS_(file, nome);
  }

  for (const { chave, nome, confirmacao } of listarIndividuaisComChaveAAAEMS_()) {
    if (!sports.some(item =>
      item.name === nome && item.group === "Individual" && item.format === "Chaveamento"
    )) continue;
    apuracoesOficiais[chave] = obterApuracaoOficialIndividualChaveAAAEMS_(
      file, nome, confirmacoesMigradas?.get(nome) ?? confirmacao
    );
    projecoes[chave] = obterProjecaoIndividualChaveAAAEMS_(file, nome);
  }

  if (sports.some(({ name, group, format }) =>
    name === "Xadrez" && group === "Individual" && format === "Classificação manual"
  )) {
    apuracoesOficiais.xadrez = obterApuracaoXadrezAAAEMS_(file, confirmacoesMigradas?.get("Xadrez"));
    projecoes.xadrez = obterProjecaoXadrezAAAEMS_(apuracoesOficiais.xadrez);
  }

  for (const [chave, nome] of [["judoMasc", "Judô Masc"], ["judoFem", "Judô Fem"]]) {
    if (!sports.some(item =>
      item.name === nome && item.group === "Coletivo" && item.format === "Resultados por categoria"
    )) continue;
    apuracoesOficiais[chave] = obterApuracaoJudoAAAEMS_(file, nome, confirmacoesMigradas?.get(nome));
    projecoes[chave] = obterProjecaoJudoAAAEMS_(apuracoesOficiais[chave]);
  }

  const pontosOficiaisPorAtletica =
    somarPontosOficiaisPorAtleticaAAAEMS_(apuracoesOficiais);
  const classificacaoOficial = classificarApuracoesOficiaisAAAEMS_(
    teams, apuracoesOficiais, pontosOficiaisPorAtletica
  );

  return {
    sheetUrl: file.getUrl(),
    updatedAt: new Date().toISOString(),
    teams,
    current: read('Cenário Atual', 'A3')[0][0],
    standings,
    sports,
    coberturaCenarios: {
      incluidas: cobertura.incluidas.map(({ nome, estado, cenarios }) => ({
        nome,
        estado,
        desfechos: cenarios.length
      })),
      faltantes: cobertura.faltantes
    },
    apuracoesOficiais,
    pontosOficiaisPorAtletica,
    classificacaoOficial,
    projecoes,
    torneio: {
      terceiroLugarGeral: read('Configurações', 'B13')[0][0],
      coletivos: catalogo
        .filter(([nome, grupo, formato]) =>
          nome && grupo === 'Coletivo' && formato === 'Chaveamento'
        )
        .map(([nome, , , ativa, faseInicial, terceiroLugar]) => ({
          nome,
          ativa: ativa === 'TRUE',
          faseInicial,
          terceiroLugar
        })),
      individuais: catalogo
        .filter(([nome, grupo]) => nome && grupo === 'Individual')
        .map(([nome, , formato, ativa, faseInicial, terceiroLugar]) => ({
          nome,
          formato,
          ativa: ativa === 'TRUE',
          faseInicial,
          terceiroLugar
        }))
    },
    regulamento: {
      nome: read('Configurações', 'Q5')[0][0],
      pontosPorColocacao: file.getSheetByName('Configurações')
        .getRange('Q7:Q14').getValues().flat(),
      descontoWO: file.getSheetByName('Configurações')
        .getRange('Q15').getValue()
    }
  };
}

function obterConfirmacoesCatalogoAtivoAAAEMS_(planilha) {
  const configuracoes = planilha.getSheetByName("Configurações");
  const local = obterLocalCatalogoModalidadesAAAEMS_(configuracoes);
  if (local.catalogo === 20) return null;

  const linhas = planilha.getSheetByName("Cenário Atual")
    .getRange(43, 14, local.quantidade, 2).getValues();
  const catalogo = obterFaixaCatalogoModalidadesAAAEMS_(configuracoes).getValues();
  const confirmacoes = new Map();
  for (let i = 0; i < linhas.length; i++) {
    const [nome, confirmado] = linhas[i];
    if (!nome || typeof confirmado !== "boolean" || confirmacoes.has(nome)) {
      throw new Error("Confira as confirmações oficiais em Cenário Atual!N43:O68.");
    }
    confirmacoes.set(nome, "O" + (43 + i));
  }
  if (catalogo.some(([nome]) => !confirmacoes.has(nome))) {
    throw new Error("As confirmações oficiais não correspondem ao catálogo ativo.");
  }
  return confirmacoes;
}

function testarClassificacaoGeralIntermedAAAEMS() {
  const ids = Array.from({ length: 6 }, (_, i) => "ATL-00" + (i + 1));
  const [a, b, c, d, e, f] = ids;
  const modalidade = "Futebol de Campo";
  const pontos = [10, 7, 5, 4, 3, 2];
  const nome = new Map(ids.map((id, i) => [id, "Atlética " + (i + 1)]));
  const partida = (codigo, fase, idA, idB, decidida = true) => [
    codigo, fase, "", nome.get(idA), nome.get(idB), idA, idB,
    decidida ? nome.get(idA) : "", decidida ? nome.get(idB) : "",
    decidida ? idA : "", decidida ? idB : "",
    decidida ? "VITÓRIA NORMAL" : "", decidida ? "CONCLUÍDO" : "PENDENTE",
    decidida ? "A venceu" : ""
  ];
  const jogos = [
    partida("J09", "Quartas", a, e), partida("J11", "Quartas", b, f),
    partida("J13", "Semifinal", a, c), partida("J14", "Semifinal", b, d),
    partida("J15", "Final", a, b, false)
  ];
  let futebolConfirmado = false;
  const abas = {
    [modalidade]: { getDisplayValues: () => jogos },
    "Judô Masc": { getValues: () => [
      ["Absoluto", nome.get(a), "", "", 1], ["Absoluto", nome.get(b), "", "", 2]
    ] },
    "Xadrez": { getValues: () => [
      ["Colocação", "Atlética"], [1, nome.get(b)], [2, nome.get(a)],
      [3, ""], [4, ""], [5, ""], [6, ""]
    ] },
    "Atléticas": { getValues: () => ids.map(id => [id, nome.get(id), "", "", "Ativa"]) },
    "Configurações": { getValues: () => pontos.map(p => [p]) }
  };
  const planilha = { getSheetByName: aba => ({
    getLastRow: () => 6,
    getRange: faixa => aba === "Cenário Atual"
      ? { getValue: () => faixa !== "O43" || futebolConfirmado }
      : abas[aba]
  }) };

  const judo = obterApuracaoJudoAAAEMS_(planilha, "Judô Masc", "O52");
  const xadrez = obterApuracaoXadrezAAAEMS_(planilha, "O68");
  const apurarFutebol = () => obterApuracaoOficialColetivoAAAEMS_(planilha, modalidade, "O43");
  const apuracoesPendentes = { futebol: apurarFutebol(), judo, xadrez };
  const antes = somarPontosOficiaisPorAtleticaAAAEMS_(apuracoesPendentes);
  if (antes[a] !== 17 || antes[b] !== 17 || apuracoesPendentes.futebol.colocacoes.length) {
    throw new Error("O total atual deve incluir só Judô e Xadrez confirmados.");
  }

  const atleticas = ids.map(id => ({ id, nome: nome.get(id) }));
  const projeções = [
    { nome: modalidade, ...obterProjecaoColetivoComWOAAAEMS_(planilha, modalidade) },
    { nome: "Judô Masc", ...obterProjecaoJudoAAAEMS_(judo) },
    { nome: "Xadrez", ...obterProjecaoXadrezAAAEMS_(xadrez) }
  ];
  const { combinacoes, melhor, pior } = cruzarCenariosTorneioAAAEMS_(atleticas, projeções, a);
  if (combinacoes !== 2 || melhor.de !== 1 || melhor.pontosReferencia !== 27 ||
    pior.ate !== 2 || pior.pontosReferencia !== 24) {
    throw new Error("As projeções precisam combinar Judô e Xadrez com os dois desfechos da final.");
  }
  Logger.log("OK — Futebol, Judô e Xadrez: dois desfechos, melhor em 1º com 27 e pior em 2º com 24.");

  jogos[4] = partida("J15", "Final", a, b);
  futebolConfirmado = true;
  const depois = somarPontosOficiaisPorAtleticaAAAEMS_({ futebol: apurarFutebol(), judo, xadrez });
  if (depois[a] !== 27 || depois[b] !== 24 || depois[c] !== 5 || depois[d] !== 4) {
    throw new Error("Total oficial incorreto depois da confirmação do Futebol.");
  }
  Logger.log("OK — confirmação do Futebol atualiza o total oficial sem duplicar Judô e Xadrez.");
}

function testarApuracaoJudoAAAEMS() {
  let confirmado = false;
  const linhas = [
    ["Leve", "A", "", "", 1], ["Leve", "B", "", "", 2],
    ["Absoluto", "B", "", "", 1], ["Absoluto", "A", "", "", 2]
  ];
  const abas = {
    "Cenário Atual": { getValue: () => confirmado },
    "Judô Masc": { getValues: () => linhas },
    "Atléticas": { getValues: () => [
      ["ATL-001", "A", "", "", "Ativa"], ["ATL-002", "B", "", "", "Ativa"]
    ] },
    "Configurações": { getValues: () => [10, 7, 5, 4, 3, 2].map(p => [p]) }
  };
  const planilha = { getSheetByName: nome => ({
    getLastRow: () => linhas.length + 4, getRange: () => abas[nome]
  }) };
  const apurar = () => obterApuracaoJudoAAAEMS_(planilha, "Judô Masc", "O52");
  if (apurar().estado !== "Aguardando confirmação oficial") throw new Error("Confirmação ignorada.");

  confirmado = true;
  const oficial = apurar();
  const modalidade = { nome: "Judô Masc", ...obterProjecaoJudoAAAEMS_(oficial) };
  const atleticas = [{ id: "ATL-001", nome: "A" }, { id: "ATL-002", nome: "B" }];
  const oficialSomado = somarPontosOficiaisPorAtleticaAAAEMS_({ judoMasc: oficial });
  const geral = cruzarCenariosTorneioAAAEMS_(atleticas, [modalidade], "ATL-001");
  if (oficial.estado !== "Apuração oficial" || oficial.colocacoes.length !== 2 ||
    oficial.colocacoes.some(linha => linha.colocacao !== 1 || linha.pontos !== 8.5) ||
    oficialSomado["ATL-001"] !== 8.5 || oficialSomado["ATL-002"] !== 8.5 ||
    geral.combinacoes !== 1 || geral.melhor.pontosReferencia !== 8.5) {
    throw new Error("Apuração ou projeção do Judô incorreta.");
  }

  linhas[3][1] = "B";
  if (apurar().colocacoes.length) throw new Error("Atlética repetida na categoria.");
  Logger.log("OK — Judô confirmado: rateio oficial e um desfecho na projeção geral.");
}

function testarApuracaoXadrezAAAEMS() {
  let confirmado = false;
  const classificacao = [["Colocação", "Atlética"], [1, "A"], [2, "B"],
    [3, ""], [4, ""], [5, ""], [6, ""]];
  const abas = {
    "Cenário Atual": { getValue: () => confirmado },
    "Xadrez": { getValues: () => classificacao },
    "Atléticas": { getValues: () => [
      ["ATL-001", "A", "", "", "Ativa"], ["ATL-002", "B", "", "", "Ativa"]
    ] },
    "Configurações": { getValues: () => [10, 7, 5, 4, 3, 2].map(p => [p]) }
  };
  const planilha = { getSheetByName: nome => ({ getRange: () => abas[nome] }) };
  const apurar = () => obterApuracaoXadrezAAAEMS_(planilha, "O68");
  if (apurar().estado !== "Aguardando confirmação oficial") throw new Error("Confirmação ignorada.");

  confirmado = true;
  const oficial = apurar();
  const projecao = obterProjecaoXadrezAAAEMS_(oficial);
  const totais = somarPontosOficiaisPorAtleticaAAAEMS_({ xadrez: oficial });
  if (oficial.estado !== "Apuração oficial" ||
    totais["ATL-001"] !== 10 || totais["ATL-002"] !== 7 ||
    projecao.estado !== "Classificação registrada" ||
    projecao.cenarios.length !== 1 || projecao.cenarios[0].confrontosDiretos.length) {
    throw new Error("Pontuação ou projeção do Xadrez incorreta.");
  }

  classificacao[2][1] = "A";
  if (apurar().colocacoes.length) throw new Error("Atlética duplicada foi aceita.");
  classificacao[1][1] = "";
  if (apurar().colocacoes.length) throw new Error("Lacuna nas colocações foi aceita.");
  Logger.log("OK — Xadrez manual: confirmação, pontos gerais e desfecho único.");
}

function testarApuracaoTenisMesaMascAAAEMS() {
  const modalidade = "Tênis de Mesa Masc";
  function jogo(codigo, fase, a, b, vencedora = a) {
    const eliminada = vencedora === a ? b : a;
    return [
      codigo, fase, "", a, b, a, b, vencedora, eliminada,
      vencedora, eliminada, "VITÓRIA NORMAL", "CONCLUÍDO", vencedora === a ? "A venceu" : "B venceu"
    ];
  }
  const jogos = [
    jogo("J09", "Quartas", "A", "E"),
    jogo("J11", "Quartas", "B", "F"),
    jogo("J13", "Semifinal", "A", "C"),
    jogo("J14", "Semifinal", "B", "D"),
    jogo("J15", "Final", "A", "B"),
    ["J16", "3º lugar"]
  ];
  let confirmado = false;
  const faixas = {
    [modalidade]: {
      AA1: { getDisplayValue: () => "AAAEMS_CHAVE_V1" },
      "AA5:AN20": { getDisplayValues: () => jogos }
    },
    "Cenário Atual": { K14: { getValue: () => confirmado } },
    "Configurações": { "Q7:Q12": { getValues: () => [10, 7, 5, 4, 3, 2].map(p => [p]) } }
  };
  const planilha = {
    getSheetByName: nome => ({
      getMaxColumns: () => 40,
      getRange: faixa => faixas[nome][faixa]
    })
  };
  const apurar = () => obterApuracaoOficialIndividualChaveAAAEMS_(planilha, modalidade, "K14");

  if (apurar().colocacoes.length || obterProjecaoIndividualChaveAAAEMS_(planilha, modalidade).cenarios.length) {
    throw new Error("O jogo de terceiro lugar deve bloquear a apuração e a projeção.");
  }
  jogos.pop();
  if (apurar().estado !== "Aguardando confirmação oficial") {
    throw new Error("O Tênis de Mesa deve aguardar confirmação oficial.");
  }

  confirmado = true;
  const primeira = apurar();
  const totaisAntes = somarPontosOficiaisPorAtleticaAAAEMS_({ tenisMesaMasc: primeira });
  jogos[4] = jogo("J15", "Final", "A", "B", "B");
  const corrigida = apurar();
  const totaisDepois = somarPontosOficiaisPorAtleticaAAAEMS_({ tenisMesaMasc: corrigida });
  const projecao = obterProjecaoIndividualChaveAAAEMS_(planilha, modalidade);

  if (primeira.estado !== "Apuração oficial" || corrigida.estado !== "Apuração oficial" ||
    totaisAntes.A !== 10 || totaisAntes.C !== 5 || totaisAntes.D !== 4 ||
    totaisDepois.A !== 7 || totaisDepois.B !== 10 || totaisDepois.C !== 4 || totaisDepois.D !== 5 ||
    corrigida.confrontosDiretos.length !== 0 ||
    projecao.estado !== "Final registrada" || projecao.cenarios.length !== 1 ||
    projecao.cenarios[0].confrontosDiretos.length !== 0) {
    throw new Error("A apuração, a correção ou a projeção do Tênis de Mesa divergiu.");
  }

  Logger.log("OK — Tênis de Mesa sem terceiro jogo: confirmação, correção e total oficial.");
}

function classificarApuracoesOficiaisAAAEMS_(atleticas, apuracoes, pontosPorAtletica) {
  const oficiais = Object.values(apuracoes).filter(apuracao =>
    apuracao.estado === "Apuração oficial"
  );
  if (!oficiais.length) return [];

  const linhas = new Map(atleticas.map(({ id, name }) => [
    id, { id, nome: name, pontos: pontosPorAtletica[id] ?? 0, colocacoes: [0, 0, 0, 0, 0, 0] }
  ]));

  for (const { colocacoes } of oficiais) {
    for (const { id, colocacao } of colocacoes) {
      const linha = linhas.get(id);
      if (linha && Number.isInteger(colocacao) && colocacao >= 1 && colocacao <= 6) {
        linha.colocacoes[colocacao - 1]++;
      }
    }
  }

  return ordenarClassificacaoTorneioAAAEMS_(linhas.values(), oficiais)
    .map(({ id, nome, pontos, posicao }) => ({ id, nome, pontos, posicao }));
}

function testarDesempateOficialAAAEMS() {
  const atleticas = ["A", "B", "C"].map(id => ({ id, name: id }));
  const futebol = {
    estado: "Apuração oficial",
    colocacoes: [
      { id: "A", colocacao: 1, pontos: 10 },
      { id: "B", colocacao: 2, pontos: 7 }
    ],
    confrontosDiretos: [{ idVencedora: "A", idEliminada: "B", tipo: "VITÓRIA NORMAL" }]
  };
  const futsal = {
    estado: "Apuração oficial",
    colocacoes: [
      { id: "B", colocacao: 1, pontos: 10 },
      { id: "A", colocacao: 2, pontos: 7 }
    ],
    confrontosDiretos: []
  };
  const classificar = apuracoes => classificarApuracoesOficiaisAAAEMS_(
    atleticas, apuracoes, somarPontosOficiaisPorAtleticaAAAEMS_(apuracoes)
  );
  const conferir = (apuracoes, esperado) => {
    const recebido = classificar(apuracoes).map(linha => linha.id + ":" + linha.posicao).join(",");
    if (recebido !== esperado) throw new Error("Classificação inesperada: " + recebido);
  };

  conferir({ futebol, futsal }, "A:1,B:2,C:3");
  conferir({
    futebol,
    futsal: { ...futsal, confrontosDiretos: [
      { idVencedora: "B", idEliminada: "A", tipo: "VITÓRIA NORMAL" }
    ] }
  }, "A:1,B:1,C:3");
  conferir({
    futebol,
    futsal: { ...futsal, estado: "Aguardando confirmação oficial", colocacoes: [] }
  }, "A:1,B:2,C:3");
  conferir({}, "");
  Logger.log("OK — classificação oficial desempata pelo confronto direto e preserva empate residual.");
}

function somarPontosOficiaisPorAtleticaAAAEMS_(apuracoesOficiais) {
  const totais = {};

  for (const apuracao of Object.values(apuracoesOficiais)) {
    const { colocacoes, rateios = [], penalidades = [] } = apuracao;

    for (const { id, pontos } of [...colocacoes, ...rateios, ...penalidades]) {
      totais[id] = (totais[id] ?? 0) + pontos;
    }
  }

  return totais;
}

function testarTotalOficialAAAEMS() {
  function verificar(descricao, colocacoes, esperado) {
    const recebido = somarPontosOficiaisPorAtleticaAAAEMS_({
      futebol: { colocacoes }
    });

    const ids = Object.keys(esperado);
    const passou = Object.keys(recebido).length === ids.length &&
      ids.every(id => recebido[id] === esperado[id]);

    if (!passou) {
      throw new Error(
        descricao + " | Esperado " + JSON.stringify(esperado) +
        " | Recebido " + JSON.stringify(recebido)
      );
    }

    console.log("OK — " + descricao + " | " + JSON.stringify(recebido));
  }

  const resultadoOriginal = [
    { id: "ATL-001", pontos: 10 },
    { id: "ATL-009", pontos: 7 }
  ];
  const totalOriginal = { "ATL-001": 10, "ATL-009": 7 };

  verificar("Sem confirmação oficial", [], {});
  verificar("Primeira consulta", resultadoOriginal, totalOriginal);
  verificar("Segunda consulta sem duplicação", resultadoOriginal, totalOriginal);
  verificar("Correção troca a campeã", [
    { id: "ATL-009", pontos: 10 },
    { id: "ATL-001", pontos: 7 }
  ], { "ATL-001": 7, "ATL-009": 10 });
}

function salvarResultadoPainelAAAEMS(edicao) {
  const resultadosAceitos = [
    "A venceu",
    "B venceu",
    "A venceu por W.O.",
    "B venceu por W.O.",
    "W.O. duplo"
  ];

  if (!edicao || !resultadosAceitos.includes(edicao.resultado)) {
    throw new Error("Selecione um resultado válido.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const planilha = abrirPlanilhaPainelAAAEMS_();
    const config = obterConfiguracaoChaveAAAEMS(edicao.modalidade, planilha);
    const aba = planilha.getSheetByName(edicao.modalidade);

    if (!aba || aba.getMaxColumns() < 40 ||
      aba.getRange("AA1").getValue() !== AAAEMS_CHAVE.versao) {
      throw new Error("Esta modalidade ainda não possui chaveamento.");
    }

    if (aba.getRange("AB1").getValue() !== config.assinatura) {
      throw new Error("A configuração da chave mudou. Atualize o painel.");
    }

    const jogo = montarArvoreChaveAAAEMS(config)
      .find(item => item.id === edicao.jogo);

    const registro = aba.getRange("AA5:AN20").getValues()
      .find(linha => linha[0] === edicao.jogo);

    if (!jogo || !registro || !registro[5] || !registro[6] ||
      registro[5] === registro[6] || registro[12] === "ERRO") {
      throw new Error("O jogo precisa ter duas atléticas válidas.");
    }

    const porWO = edicao.resultado.endsWith(" por W.O.") ||
      edicao.resultado === "W.O. duplo";

    if (porWO && !config.wo) {
      throw new Error("W.O. está desabilitado para esta modalidade.");
    }

    if (edicao.resultado === "W.O. duplo" &&
      !["Semifinal", "Final"].includes(jogo.fase)) {
      throw new Error("W.O. duplo só pode ser registrado na semifinal ou na final.");
    }

    const entradas = aba.getRange(jogo.linha + 1, jogo.coluna, 3, 1);
    const [nomeA, nomeB, resultadoAtual] = entradas.getDisplayValues()
      .map(([valor]) => valor.trim());
    const atleticas = obterAtleticasChaveAAAEMS(planilha);

    if (registro[5] !== edicao.idA || registro[6] !== edicao.idB ||
      registro[5] !== atleticas[nomeA] || registro[6] !== atleticas[nomeB] ||
      resultadoAtual !== edicao.resultadoAnterior) {
      throw new Error("O confronto ou o resultado mudou. Atualize o painel e tente novamente.");
    }

    aba.getRange(jogo.linha + 3, jogo.coluna).setValue(edicao.resultado);
    atualizarChaveInternaAAAEMS(aba, config, atleticas);
    return getPainelAAAEMS();
  } finally {
    lock.releaseLock();
  }
}

function salvarParticipantesPainelAAAEMS(edicao) {
  const campos = ["modalidade", "jogo", "a", "b", "aAnterior", "bAnterior"];

  if (!edicao || campos.some(campo => typeof edicao[campo] !== "string")) {
    throw new Error("Dados do confronto incompletos.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const planilha = abrirPlanilhaPainelAAAEMS_();
    const aba = planilha.getSheetByName(edicao.modalidade);
    const config = obterConfiguracaoChaveAAAEMS(edicao.modalidade, planilha);

    if (!aba || aba.getMaxColumns() < 40 ||
      aba.getRange("AA1").getValue() !== AAAEMS_CHAVE.versao ||
      aba.getRange("AB1").getValue() !== config.assinatura) {
      throw new Error("O chaveamento está ausente ou a configuração mudou.");
    }

    const jogosIniciais = montarArvoreChaveAAAEMS(config)
      .filter(jogo => jogo.inicial);
    const jogo = jogosIniciais.find(item => item.id === edicao.jogo);

    if (!jogo) {
      throw new Error("Só é possível editar as vagas da fase inicial.");
    }

    const celulas = aba.getRange(jogo.linha + 1, jogo.coluna, 3, 1);
    const [aAtual, bAtual] = celulas.getDisplayValues()
      .map(([valor]) => valor.trim());

    if (aAtual !== edicao.aAnterior.trim() ||
      bAtual !== edicao.bAnterior.trim()) {
      throw new Error("As vagas mudaram. Atualize o painel e tente novamente.");
    }

    const a = edicao.a.trim();
    const b = edicao.b.trim();
    if (a === aAtual && b === bAtual) return getPainelAAAEMS();

    const atleticas = obterAtleticasChaveAAAEMS(planilha);
    const bye = AAAEMS_CHAVE.bye;
    const nomeValido = nome => nome === "" ||
      (nome === bye
        ? Boolean(config.bye || config.cabeca)
        : Object.prototype.hasOwnProperty.call(atleticas, nome));

    if (!nomeValido(a) || !nomeValido(b)) {
      throw new Error("Selecione uma atlética ativa ou uma vaga livre permitida.");
    }

    const escolhidas = [a, b].filter(nome => nome && nome !== bye);
    const ocupadas = new Set();

    for (const outro of jogosIniciais) {
      if (outro.id === jogo.id) continue;
      const vagas = aba.getRange(outro.linha + 1, outro.coluna, 2, 1)
        .getDisplayValues();
      for (const [nome] of vagas) ocupadas.add(nome.trim());
    }

    if (new Set(escolhidas).size !== escolhidas.length ||
      escolhidas.some(nome => ocupadas.has(nome))) {
      throw new Error("Uma das atléticas já está em outra vaga da chave.");
    }

    if (edicao.confirmado !== true) {
      throw new Error("Confirme a alteração das vagas antes de salvar.");
    }

    celulas.setValues([[a], [b], [""]]);
    atualizarChaveInternaAAAEMS(aba, config, atleticas);
    return getPainelAAAEMS();
  } finally {
    lock.releaseLock();
  }
}

function conferirRemocaoTerceiroLugarPainelAAAEMS_(aba, config) {
  const modalidade = aba.getName();
  const assinatura = aba.getRange("AB1").getValue();

  if (!config.terceiro || assinatura !== config.assinatura) {
    throw new Error(modalidade + ": a configuração e a chave precisam estar alinhadas.");
  }

  const jogo = montarArvoreChaveAAAEMS(config)
    .find(item => item.terceiro);

  if (!jogo) {
    throw new Error(modalidade + ": jogo de terceiro lugar não encontrado.");
  }

  const registro = aba.getRange("AA5:AN20").getValues()
    .find(linha => linha[0] === jogo.id);
  const resultadoNaChave = aba.getRange(jogo.linha + 3, jogo.coluna)
    .getDisplayValue().trim();

  if (!registro || registro[1] !== jogo.fase ||
    registro[12] !== "PENDENTE" || registro[13] || resultadoNaChave) {
    throw new Error(modalidade + ": confira o jogo de terceiro lugar antes de removê-lo.");
  }

  return jogo;
}

function salvarTerceiroLugarPainelAAAEMS(edicao) {
  if (!edicao || !["Sim", "Não"].includes(edicao.geral) ||
    !Array.isArray(edicao.modalidades)) {
    throw new Error("Escolha Sim ou Não para o padrão do torneio.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const planilha = abrirPlanilhaPainelAAAEMS_();
    const configuracoes = planilha.getSheetByName("Configurações");
    const geralAtual = configuracoes.getRange("B13").getValue();

    if (geralAtual !== edicao.geralAnterior) {
      throw new Error("O padrão do torneio mudou. Atualize o painel.");
    }

    const faixaCatalogo = obterFaixaCatalogoModalidadesAAAEMS_(configuracoes);
    const linhas = faixaCatalogo.getValues();
    const modalidadesComChave = new Set(
      linhas
        .filter(([nome, grupo, formato]) =>
          nome && nome !== "Xadrez" &&
          ["Coletivo", "Individual"].includes(grupo) &&
          formato === "Chaveamento")
        .map(([nome]) => nome)
    );

    const escolhas = new Map();
    for (const item of edicao.modalidades) {
      if (!item || !modalidadesComChave.has(item.nome) || escolhas.has(item.nome) ||
        !["Padrão", "Sim", "Não"].includes(item.opcao)) {
        throw new Error("Confira as opções das modalidades.");
      }
      escolhas.set(item.nome, item);
    }

    const requests = [];
    const escrever = (aba, linha, coluna, texto) => {
      requests.push({
        updateCells: {
          start: { sheetId: aba.getSheetId(), rowIndex: linha - 1, columnIndex: coluna - 1 },
          rows: [{ values: [{ userEnteredValue: { stringValue: texto } }] }],
          fields: "userEnteredValue"
        }
      });
    };

    const limpar = (aba, linha, coluna, altura, largura, campos) => {
      requests.push({
        updateCells: {
          range: {
            sheetId: aba.getSheetId(),
            startRowIndex: linha - 1,
            endRowIndex: linha - 1 + altura,
            startColumnIndex: coluna - 1,
            endColumnIndex: coluna - 1 + largura
          },
          rows: [],
          fields: campos
        }
      });
    };

    if (geralAtual !== edicao.geral) {
      escrever(configuracoes, 13, 2, edicao.geral);
    }

    linhas.forEach(([nome, grupo, formato, ativa, fase, opcaoAtual], indice) => {
      if (!nome || formato !== "Chaveamento") return;

      const escolha = escolhas.get(nome);
      if (escolha && escolha.anterior !== opcaoAtual) {
        throw new Error(nome + ": a opção mudou. Atualize o painel.");
      }

      const novaOpcao = escolha ? escolha.opcao : opcaoAtual;
      const regraAtual = opcaoAtual === "Padrão" ? geralAtual : opcaoAtual;
      const novaRegra = novaOpcao === "Padrão" ? edicao.geral : novaOpcao;

      if (novaOpcao !== opcaoAtual) {
        escrever(configuracoes, faixaCatalogo.getRow() + indice, 6, novaOpcao);
      }
      if (regraAtual === novaRegra) return;

      if (ativa && fase === "Final" && novaRegra === "Sim") {
        throw new Error(nome + ": uma final direta não permite terceiro lugar.");
      }

      const aba = planilha.getSheetByName(nome);
      const temChave = aba && aba.getMaxColumns() >= 40 &&
        aba.getRange("AA1").getValue() === AAAEMS_CHAVE.versao;
      if (!temChave) return;

      if (!ativa || !modalidadesComChave.has(nome) ||
        regraAtual !== "Sim" || novaRegra !== "Não") {
        throw new Error(nome + ": essa mudança em uma chave existente requer revisão.");
      }

      const config = obterConfiguracaoChaveAAAEMS(nome, planilha);
      const jogo = conferirRemocaoTerceiroLugarPainelAAAEMS_(aba, config);
      const indiceJogo = aba.getRange("AA5:AA20").getValues()
        .findIndex(([id]) => id === jogo.id);

      limpar(aba, jogo.linha, jogo.coluna, 5, 1,
        "userEnteredValue,userEnteredFormat,dataValidation,note");
      limpar(aba, 5 + indiceJogo, 27, 1, 14, "userEnteredValue");
      escrever(aba, 1, 28, [config.fase, config.tamanho, "Não"].join("|"));
    });

    if (requests.length) {
      Sheets.Spreadsheets.batchUpdate({ requests }, planilha.getId());
    }

    return getPainelAAAEMS();
  } finally {
    lock.releaseLock();
  }
}

function testarSomaEntreModalidadesAAAEMS() {
  const totais = somarPontosOficiaisPorAtleticaAAAEMS_({
    futebol: {
      colocacoes: [
        { id: "ATL-001", pontos: 10 },
        { id: "ATL-009", pontos: 7 }
      ]
    },
    futsalMasc: {
      colocacoes: [
        { id: "ATL-009", pontos: 10 },
        { id: "ATL-001", pontos: 5 },
        { id: "ATL-002", pontos: 7 }
      ]
    }
  });

  if (
    Object.keys(totais).length !== 3 ||
    totais["ATL-001"] !== 15 ||
    totais["ATL-009"] !== 17 ||
    totais["ATL-002"] !== 7
  ) {
    throw new Error("Totais inesperados: " + JSON.stringify(totais));
  }

  console.log("OK — Soma entre modalidades | " + JSON.stringify(totais));
}

function testarDescontoWONoTotalAAAEMS() {
  const apuracoes = {
    futebol: {
      colocacoes: [{ id: "ATL-001", pontos: 10 }],
      penalidades: [{ id: "ATL-009", pontos: -10 }]
    },
    futsalMasc: {
      colocacoes: [{ id: "ATL-009", pontos: 7 }]
    }
  };

  const primeira = somarPontosOficiaisPorAtleticaAAAEMS_(apuracoes);
  const segunda = somarPontosOficiaisPorAtleticaAAAEMS_(apuracoes);

  if (
    primeira["ATL-001"] !== 10 || primeira["ATL-009"] !== -3 ||
    segunda["ATL-001"] !== 10 || segunda["ATL-009"] !== -3
  ) {
    throw new Error("Totais inesperados: " + JSON.stringify({ primeira, segunda }));
  }

  Logger.log("OK — desconto por W.O. aplicado uma vez: " + JSON.stringify(segunda));
}
