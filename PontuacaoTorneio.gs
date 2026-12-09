function calcularColocacoesIntermedAAAEMS(
  jogos, idCampea, pontos, aceitarWO = false
) {
  if (pontos.length < 6 ||
    pontos.slice(0, 6).some(valor => !Number.isFinite(valor) || valor < 0)) {
    throw new Error("Confira os pontos do 1º ao 6º lugar.");
  }

  const finais = jogos.filter(jogo => jogo.fase === "Final");
  if (finais.length !== 1) {
    throw new Error("A chave precisa ter uma única final.");
  }

  const final = finais[0];
  if (!final.idA || !final.idB || final.idA === final.idB ||
    ![final.idA, final.idB].includes(idCampea)) {
    throw new Error("A campeã precisa ser uma das duas finalistas.");
  }

  const idVice = idCampea === final.idA ? final.idB : final.idA;

  function quemPerdeuPara(fase, idVencedora) {
    const partidas = jogos.filter(jogo =>
      jogo.fase === fase && jogo.idVencedora === idVencedora
    );

    const tipo = partidas[0]?.tipo;
    const tipoAceito = tipo === "VITÓRIA NORMAL" ||
      (aceitarWO && tipo === "W.O.");

    if (partidas.length !== 1 || !partidas[0].idEliminada || !tipoAceito) {
      throw new Error("Confira o resultado de " + fase + " para " + idVencedora + ".");
    }

    return partidas[0].idEliminada;
  }

  const ordem = [
    idCampea,
    idVice,
    quemPerdeuPara("Semifinal", idCampea),
    quemPerdeuPara("Semifinal", idVice),
    quemPerdeuPara("Quartas", idCampea),
    quemPerdeuPara("Quartas", idVice)
  ];

  if (new Set(ordem).size !== ordem.length) {
    throw new Error("Há uma atlética em mais de uma colocação. Confira a chave.");
  }

  return ordem.map((id, i) => ({
    colocacao: i + 1,
    id,
    pontos: pontos[i]
  }));
}

function testarPontuacaoIntermedAAAEMS() {
  const jogos = [
    { fase: "Quartas", idVencedora: "ATL-001", idEliminada: "ATL-002", tipo: "VITÓRIA NORMAL" },
    { fase: "Quartas", idVencedora: "ATL-009", idEliminada: "ATL-014", tipo: "VITÓRIA NORMAL" },
    { fase: "Semifinal", idVencedora: "ATL-001", idEliminada: "ATL-011", tipo: "VITÓRIA NORMAL" },
    { fase: "Semifinal", idVencedora: "ATL-009", idEliminada: "ATL-008", tipo: "VITÓRIA NORMAL" },
    { fase: "Final", idA: "ATL-001", idB: "ATL-009" }
  ];

  const pontos = [10, 7, 5, 4, 3, 2];
  const cenarios = [
    ["ATL-001", ["ATL-001", "ATL-009", "ATL-011", "ATL-008", "ATL-002", "ATL-014"]],
    ["ATL-009", ["ATL-009", "ATL-001", "ATL-008", "ATL-011", "ATL-014", "ATL-002"]]
  ];

  for (const [campea, esperadas] of cenarios) {
    const apuracao = calcularColocacoesIntermedAAAEMS(jogos, campea, pontos);

    const passou = apuracao.length === esperadas.length &&
      apuracao.every((linha, i) =>
        linha.colocacao === i + 1 &&
        linha.id === esperadas[i] &&
        linha.pontos === pontos[i]
      );

    if (!passou) {
      throw new Error("A apuração divergiu para a campeã " + campea + ".");
    }

    Logger.log("OK — campeã " + campea + ": " + JSON.stringify(apuracao));
  }
}

function obterProjecoesModalidadeIntermedAAAEMS_(
  planilha, nomeModalidade, aceitarWOFinal = false
) {
  const aba = planilha.getSheetByName(nomeModalidade);
  const configuracoes = planilha.getSheetByName("Configurações");

  const pontos = configuracoes.getRange("Q7:Q12").getValues().flat();
  const jogos = aba.getRange("AA5:AN20").getDisplayValues()
    .filter(linha => linha[0])
    .map(linha => ({
      fase: linha[1],
      nomeA: linha[3],
      nomeB: linha[4],
      idA: linha[5],
      idB: linha[6],
      idVencedora: linha[9],
      idEliminada: linha[10],
      tipo: linha[11],
      estado: linha[12]
    }));

  const finais = jogos.filter(jogo => jogo.fase === "Final");
  const final = finais[0];

  if (finais.length !== 1) {
    return { estado: "Confira a final no chaveamento", cenarios: [] };
  }

  if (!final.idA || !final.idB) {
    const faseInicial = jogos[0]?.fase;
    const jogosIniciais = jogos.filter(jogo => jogo.fase === faseInicial);
    const vagasEmBranco = jogosIniciais.reduce(
      (total, jogo) => total + Number(!jogo.nomeA) + Number(!jogo.nomeB),
      0
    );

    if (vagasEmBranco > 0) {
      return {
        estado: faseInicial + ": " + vagasEmBranco + " vagas ainda não preenchidas",
        cenarios: []
      };
    }
    if (final.estado !== "PENDENTE") {
      return { estado: "Confira o estado da final", cenarios: [] };
    }

    const quartas = jogos.filter(jogo => jogo.fase === "Quartas");
    const semifinais = jogos.filter(jogo => jogo.fase === "Semifinal");

    if (quartas.length !== 4 || semifinais.length !== 2) {
      return { estado: "Formato ainda não coberto pela simulação", cenarios: [] };
    }

    if (quartas.some(jogo => jogo.estado === "PENDENTE") &&
      quartas.every(jogo => jogo.idA && jogo.idB)) {
      try {
        return {
          estado: "Projeção a partir das quartas",
          cenarios: simularQuartasIntermedAAAEMS_(quartas, pontos, semifinais)
        };
      } catch (erro) {
        return { estado: erro.message, cenarios: [] };
      }
    }

    if (quartas.some(jogo => jogo.estado !== "CONCLUÍDO") ||
      semifinais.some(jogo => !jogo.idA || !jogo.idB)) {
      return { estado: "Aguardando a definição das semifinais", cenarios: [] };
    }

    if (quartas.some(jogo =>
      jogo.tipo !== "VITÓRIA NORMAL" &&
      !(aceitarWOFinal && jogo.tipo === "W.O.")
    )) {
      return {
        estado: "As quartas exigem revisão de W.O. ou outra exceção",
        cenarios: []
      };
    }

    try {
      return {
        estado: "Projeção a partir das semifinais",
        cenarios: simularSemifinaisIntermedAAAEMS_(
            quartas, semifinais, pontos, aceitarWOFinal,
            jogos.filter(jogo => jogo.fase === "Oitavas" && jogo.estado === "CONCLUÍDO")
        )
      };
    } catch (erro) {
      return { estado: erro.message, cenarios: [] };
    }
  }

  const finalRegistrada = final.estado === "CONCLUÍDO";

  const tipoFinalAceito = final.tipo === "VITÓRIA NORMAL" ||
    (aceitarWOFinal && final.tipo === "W.O.");

  if (finalRegistrada && !tipoFinalAceito) {
    return {
      estado: "Final exige revisão de W.O. ou outra exceção",
      cenarios: []
    };
  }

  if (!finalRegistrada && final.estado !== "PENDENTE") {
    return {
      estado: "Confira o estado da final",
      cenarios: []
    };
  }

  const jogosParaApuracao = jogos.filter(jogo =>
    jogo.fase === "Final" || jogo.estado === "CONCLUÍDO"
  );
  const vencedoras = finalRegistrada
    ? [final.idVencedora]
    : [final.idA, final.idB];

  try {
    return {
      estado: finalRegistrada ? "Final registrada" : "Final pendente",
      cenarios: vencedoras.map(idCampea => ({
        idCampea,
        confrontosDiretos: listarConfrontosDiretosAAAEMS_(jogosParaApuracao.map(jogo =>
          jogo === final && !finalRegistrada
            ? {
                idVencedora: idCampea,
                idEliminada: idCampea === final.idA ? final.idB : final.idA,
                tipo: "VITÓRIA NORMAL"
              }
            : jogo
        )),
        colocacoes: calcularColocacoesIntermedAAAEMS(
          jogosParaApuracao, idCampea, pontos, aceitarWOFinal
        )
      }))
    };
  } catch (erro) {
    return {
      estado: erro.message,
      cenarios: []
    };
  }
}

function obterProjecoesFutebolIntermedAAAEMS_(planilha) {
  return obterProjecoesModalidadeIntermedAAAEMS_(
    planilha, "Futebol de Campo"
  );
}

function testarPontuacaoFutebolRealAAAEMS() {
  const planilha = abrirPlanilhaPainelAAAEMS_();
  const projecao = obterProjecoesFutebolIntermedAAAEMS_(planilha);

  Logger.log(projecao.estado);

  for (const cenario of projecao.cenarios) {
    Logger.log(
      "Campeã " + cenario.idCampea + ": " +
      JSON.stringify(cenario.colocacoes)
    );
  }
}

function testarPontuacaoFutsalMascAAAEMS() {
  const planilha = abrirPlanilhaPainelAAAEMS_();
  const projecao = obterProjecoesModalidadeIntermedAAAEMS_(
    planilha, "Futsal Masc"
  );

  Logger.log(JSON.stringify(projecao));
}

function listarConfrontosDiretosAAAEMS_(jogos) {
  return jogos
    .filter(({ idVencedora, idEliminada, tipo }) =>
      idVencedora && idEliminada && idVencedora !== idEliminada &&
      (tipo === "VITÓRIA NORMAL" || tipo === "W.O.")
    )
    .map(({ idVencedora, idEliminada, tipo }) => ({ idVencedora, idEliminada, tipo }));
}

function simularSemifinaisIntermedAAAEMS_(
  quartas, semifinais, pontos, aceitarWO = false, oitavasConcluidas = []
) {
  const finalistasPossiveis = semifinais.flatMap(jogo => [jogo.idA, jogo.idB]);

  if (semifinais.length !== 2 ||
    finalistasPossiveis.some(id => !id) ||
    new Set(finalistasPossiveis).size !== 4) {
    throw new Error("As duas semifinais precisam ter quatro atléticas distintas.");
  }

  const vencedorasPossiveis = semifinais.map(jogo => {
    if (jogo.estado === "PENDENTE") return [jogo.idA, jogo.idB];

    if (jogo.estado === "CONCLUÍDO" &&
      (jogo.tipo === "VITÓRIA NORMAL" || (aceitarWO && jogo.tipo === "W.O.")) &&
      [jogo.idA, jogo.idB].includes(jogo.idVencedora)) {
      return [jogo.idVencedora];
    }

    throw new Error("Uma semifinal exige revisão antes da simulação.");
  });

  const cenarios = [];

  for (const idA of vencedorasPossiveis[0]) {
    for (const idB of vencedorasPossiveis[1]) {
      const resultadosSemis = [idA, idB].map((idVencedora, i) => ({
        fase: "Semifinal",
        idVencedora,
        idEliminada: idVencedora === semifinais[i].idA
          ? semifinais[i].idB
          : semifinais[i].idA,
        tipo: semifinais[i].estado === "CONCLUÍDO"
          ? semifinais[i].tipo
          : "VITÓRIA NORMAL"
      }));

      const jogos = [...quartas, ...resultadosSemis, { fase: "Final", idA, idB }];

      for (const idCampea of [idA, idB]) {
        cenarios.push({
          finalistas: [idA, idB],
          idCampea,
          confrontosDiretos: listarConfrontosDiretosAAAEMS_([
            ...oitavasConcluidas,
            ...quartas,
            ...resultadosSemis,
            {
              idVencedora: idCampea,
              idEliminada: idCampea === idA ? idB : idA,
              tipo: "VITÓRIA NORMAL"
            }
          ]),
          colocacoes: calcularColocacoesIntermedAAAEMS(
            jogos, idCampea, pontos, aceitarWO
          )
        });
      }
    }
  }

  return cenarios;
}

function testarSimulacaoSemifinaisAAAEMS() {
  const pontos = [10, 7, 5, 4, 3, 2];
  const medAlfenas = "ATL-001";

  // Chave fictícia: a Med Alfenas perdeu nas quartas para a equipe A.
  const quartas = [
    ["A", medAlfenas],
    ["B", "E"],
    ["C", "F"],
    ["D", "G"]
  ].map(([idVencedora, idEliminada]) => ({
    fase: "Quartas",
    idVencedora,
    idEliminada,
    tipo: "VITÓRIA NORMAL"
  }));

  const semi1 = { idA: "A", idB: "B", estado: "PENDENTE" };
  const semi2 = { idA: "C", idB: "D", estado: "PENDENTE" };

  const concluida = (jogo, idVencedora) => ({
    ...jogo,
    estado: "CONCLUÍDO",
    tipo: "VITÓRIA NORMAL",
    idVencedora
  });

  const casos = [
    ["Duas semifinais pendentes", [semi1, semi2], 8],
    ["Uma semifinal decidida", [concluida(semi1, "A"), semi2], 4],
    ["Duas semifinais decididas", [concluida(semi1, "A"), concluida(semi2, "C")], 2]
  ];

  for (const [nome, semifinais, totalEsperado] of casos) {
    const cenarios = simularSemifinaisIntermedAAAEMS_(quartas, semifinais, pontos);

    if (cenarios.length !== totalEsperado) {
      throw new Error(nome + ": esperava " + totalEsperado + " desfechos.");
    }

    for (const cenario of cenarios) {
      semifinais.forEach((semi, i) => {
        if (semi.estado === "CONCLUÍDO" &&
          cenario.finalistas[i] !== semi.idVencedora) {
          throw new Error("A simulação alterou uma semifinal já decidida.");
        }
      });

      const pontosMed = cenario.colocacoes
        .find(linha => linha.id === medAlfenas)?.pontos ?? 0;

      const esperado = cenario.idCampea === "A"
        ? 3
        : cenario.finalistas.includes("A") ? 2 : 0;

      if (pontosMed !== esperado) {
        throw new Error("Pontuação incorreta da Med Alfenas: " + pontosMed);
      }
    }

    Logger.log("OK — " + nome + ": " + cenarios.length + " desfechos.");
  }
}

function simularQuartasIntermedAAAEMS_(quartas, pontos, semifinaisRegistradas = []) {
  const participantes = quartas.flatMap(jogo => [jogo.idA, jogo.idB]);

  if (quartas.length !== 4 ||
    participantes.some(id => !id) ||
    new Set(participantes).size !== 8) {
    throw new Error("As quartas precisam ter oito atléticas distintas.");
  }

  const opcoes = quartas.map(jogo => {
    if (jogo.estado === "PENDENTE") return [jogo.idA, jogo.idB];

    if (jogo.estado === "CONCLUÍDO" &&
      jogo.tipo === "VITÓRIA NORMAL" &&
      [jogo.idA, jogo.idB].includes(jogo.idVencedora) &&
      jogo.idEliminada === (
        jogo.idVencedora === jogo.idA ? jogo.idB : jogo.idA
      )) {
      return [jogo.idVencedora];
    }

    throw new Error("Uma partida das quartas exige revisão antes da simulação.");
  });

  const combinacoes = opcoes.reduce(
    (parciais, vencedoras) => parciais.flatMap(parcial =>
      vencedoras.map(id => [...parcial, id])
    ),
    [[]]
  );

  return combinacoes.flatMap(vencedoras => {
    const resultadosQuartas = vencedoras.map((idVencedora, i) => ({
      fase: "Quartas",
      idVencedora,
      idEliminada: idVencedora === quartas[i].idA
        ? quartas[i].idB
        : quartas[i].idA,
      tipo: "VITÓRIA NORMAL"
    }));

    const semifinais = [
      [vencedoras[0], vencedoras[1]],
      [vencedoras[2], vencedoras[3]]
    ].map(([idA, idB], i) => {
      const registrada = semifinaisRegistradas[i];

      if (!registrada || registrada.estado === "PENDENTE") {
        return { idA, idB, estado: "PENDENTE" };
      }

      if (registrada.idA !== idA || registrada.idB !== idB) {
        throw new Error("Os participantes da semifinal divergem da chave registrada.");
      }

      return registrada;
    });

    return simularSemifinaisIntermedAAAEMS_(
      resultadosQuartas, semifinais, pontos
    );
  });
}

function testarSimulacaoQuartasAAAEMS() {
  const pontos = [10, 7, 5, 4, 3, 2];
  const quartas = [
    ["A", "B"], ["C", "D"], ["E", "F"], ["G", "H"]
  ].map(([idA, idB]) => ({ idA, idB, estado: "PENDENTE" }));

  const indiceDaQuarta = id => quartas.findIndex(jogo =>
    jogo.idA === id || jogo.idB === id
  );

  const primeiraDecidida = [{
    ...quartas[0],
    estado: "CONCLUÍDO",
    tipo: "VITÓRIA NORMAL",
    idVencedora: "A",
    idEliminada: "B"
  }, ...quartas.slice(1)];

  const casos = [
    ["Quatro quartas pendentes", quartas, 128],
    ["Primeira quarta decidida", primeiraDecidida, 64]
  ];

  for (const [nome, jogos, totalEsperado] of casos) {
    const cenarios = simularQuartasIntermedAAAEMS_(jogos, pontos);

    if (cenarios.length !== totalEsperado) {
      throw new Error(nome + ": esperava " + totalEsperado + " desfechos.");
    }

    for (const cenario of cenarios) {
      const [esquerda, direita] = cenario.finalistas;
      if (indiceDaQuarta(esquerda) > 1 || indiceDaQuarta(direita) < 2) {
        throw new Error("A final precisa ter uma equipe de cada lado da chave.");
      }

      const [campea, vice, terceira, quarta, quinta, sexta] =
        cenario.colocacoes.map(linha => indiceDaQuarta(linha.id));

      if (Math.floor(campea / 2) !== Math.floor(terceira / 2) ||
        campea === terceira ||
        Math.floor(vice / 2) !== Math.floor(quarta / 2) ||
        vice === quarta ||
        campea !== quinta || vice !== sexta) {
        throw new Error("Uma colocação herdada veio do jogo errado.");
      }

      if (totalEsperado === 64 &&
        cenario.colocacoes.slice(0, 4).some(linha => linha.id === "B")) {
        throw new Error("A equipe B já foi eliminada nas quartas.");
      }
    }

    Logger.log("OK — " + nome + ": " + cenarios.length + " desfechos.");
  }
}

function simularOitavasIntermedAAAEMS_(oitavas, pontos) {
  const participantes = oitavas.flatMap(jogo => [jogo.idA, jogo.idB]);

  if (oitavas.length !== 8 ||
    participantes.some(id => !id) ||
    new Set(participantes).size !== 16) {
    throw new Error("As oitavas precisam ter 16 atléticas distintas.");
  }

  const opcoes = oitavas.map(jogo => {
    if (jogo.estado === "PENDENTE") return [jogo.idA, jogo.idB];

    if (jogo.estado === "CONCLUÍDO" &&
      jogo.tipo === "VITÓRIA NORMAL" &&
      [jogo.idA, jogo.idB].includes(jogo.idVencedora) &&
      jogo.idEliminada === (
        jogo.idVencedora === jogo.idA ? jogo.idB : jogo.idA
      )) {
      return [jogo.idVencedora];
    }

    throw new Error("Um jogo das oitavas exige revisão antes da simulação.");
  });

  const combinacoes = opcoes.reduce(
    (parciais, vencedoras) => parciais.flatMap(parcial =>
      vencedoras.map(id => [...parcial, id])
    ),
    [[]]
  );

  return combinacoes.flatMap(vencedoras => {
    const quartas = Array.from({ length: 4 }, (_, i) => ({
      idA: vencedoras[i * 2],
      idB: vencedoras[i * 2 + 1],
      estado: "PENDENTE"
    }));

    return simularQuartasIntermedAAAEMS_(quartas, pontos);
  });
}

function ordenarClassificacaoTorneioAAAEMS_(linhas, desfechos) {
  function comparar(a, b) {
    if (a.pontos !== b.pontos) return b.pontos - a.pontos;

    for (let i = 0; i < a.colocacoes.length; i++) {
      const diferenca = b.colocacoes[i] - a.colocacoes[i];
      if (diferenca) return diferenca;
    }

    return 0;
  }

  const geral = [...linhas].sort(comparar);
  const empatadasPeloTitulo = geral.filter(linha => comparar(linha, geral[0]) === 0);
  let vencedoraDireta = null;
  if (empatadasPeloTitulo.length === 2 &&
    desfechos.every(desfecho => Array.isArray(desfecho.confrontosDiretos))) {
    const [a, b] = empatadasPeloTitulo;
    const entreAsDuas = desfechos.flatMap(desfecho => desfecho.confrontosDiretos)
      .filter(({ idVencedora, idEliminada }) =>
        (idVencedora === a.id && idEliminada === b.id) ||
        (idVencedora === b.id && idEliminada === a.id)
      );
    if (entreAsDuas.every(confronto => confronto.tipo === "VITÓRIA NORMAL")) {
      const saldo = entreAsDuas.reduce((total, confronto) =>
        total + (confronto.idVencedora === a.id ? 1 : -1), 0);
      if (saldo) vencedoraDireta = saldo > 0 ? a.id : b.id;
    }
  }

  function compararClassificacao(a, b) {
    return comparar(a, b) || (vencedoraDireta
      ? Number(b.id === vencedoraDireta) - Number(a.id === vencedoraDireta)
      : 0);
  }

  if (vencedoraDireta && geral[1].id === vencedoraDireta) {
    [geral[0], geral[1]] = [geral[1], geral[0]];
  }

  for (let inicio = 0; inicio < geral.length;) {
    let fim = inicio + 1;
    while (fim < geral.length && compararClassificacao(geral[inicio], geral[fim]) === 0) fim++;
    for (let i = inicio; i < fim; i++) {
      geral[i] = { ...geral[i], posicao: inicio + 1, ate: fim };
    }
    inicio = fim;
  }
  return geral;
}

function cruzarCenariosTorneioAAAEMS_(atleticas, modalidades, idReferencia) {
  const ids = atleticas.map(atletica => atletica.id);
  const nomes = modalidades.map(modalidade => modalidade.nome);

  if (!ids.includes(idReferencia) || new Set(ids).size !== ids.length ||
    new Set(nomes).size !== nomes.length || !modalidades.length ||
    modalidades.some(modalidade => !modalidade.cenarios.length)) {
    throw new Error("Confira as atléticas e as modalidades da projeção.");
  }

  const totais = new Map(atleticas.map(atletica => [
    atletica.id,
    {
      id: atletica.id,
      nome: atletica.nome,
      pontos: 0,
      colocacoes: [0, 0, 0, 0, 0, 0]
    }
  ]));

  let melhor = null;
  let pior = null;
  let combinacoes = 0;
  const desfechos = [];

  function registrarClassificacao() {
    combinacoes++;
    const geral = ordenarClassificacaoTorneioAAAEMS_(totais.values(), desfechos);
    const referencia = geral.find(linha => linha.id === idReferencia);
    const de = referencia.posicao;
    const ate = referencia.ate;
    const registrarMelhor = !melhor || de < melhor.de;
    const registrarPior = !pior || ate > pior.ate;
    if (!registrarMelhor && !registrarPior) return;

    const exemplo = {
      de,
      ate,
      pontosReferencia: referencia.pontos,
      geral: geral.map(linha => ({
        ...linha, colocacoes: [...linha.colocacoes]
      })),
      desfechos: [...desfechos]
    };

    if (registrarMelhor) melhor = exemplo;
    if (registrarPior) pior = exemplo;
  }

  function visitar(indice) {
    if (indice === modalidades.length) {
      registrarClassificacao();
      return;
    }

    const modalidade = modalidades[indice];

    for (const cenario of modalidade.cenarios) {
      const linhas = cenario.colocacoes;
      const rateios = cenario.rateios ?? [];
      const penalidades = cenario.penalidades ?? [];

      for (const { id, pontos } of rateios) {
        if (!totais.has(id) || !Number.isFinite(pontos) || pontos < 0) {
          throw new Error("Rateio inválido em " + modalidade.nome + ".");
        }
      }

      for (const { id, pontos } of penalidades) {
        if (!totais.has(id) || !Number.isFinite(pontos) || pontos > 0) {
          throw new Error("Penalidade inválida em " + modalidade.nome + ".");
        }
      }

      const equipes = new Set();
      const posicoes = new Set();

      for (const { id, colocacao, pontos } of linhas) {
        if (
          !totais.has(id) || equipes.has(id) ||
          (posicoes.has(colocacao) && cenario.posicoesCompartilhadas !== true) ||
          !Number.isInteger(colocacao) || colocacao < 1 || colocacao > 6 ||
          !Number.isFinite(pontos) || pontos < 0
        ) {
          throw new Error("Colocação inválida em " + modalidade.nome + ".");
        }

        equipes.add(id);
        posicoes.add(colocacao);
      }

      for (const { id, colocacao, pontos } of linhas) {
        const total = totais.get(id);
        total.pontos += pontos;
        total.colocacoes[colocacao - 1]++;
      }

      const ajustes = [...rateios, ...penalidades];

      for (const { id, pontos } of ajustes) {
        totais.get(id).pontos += pontos;
      }

      desfechos.push({
        modalidade: modalidade.nome,
        idCampea: cenario.idCampea,
        colocacoes: linhas,
        confrontosDiretos: cenario.confrontosDiretos
      });

      visitar(indice + 1);
      desfechos.pop();

      for (const { id, pontos } of ajustes) {
        totais.get(id).pontos -= pontos;
      }

      for (const { id, colocacao, pontos } of linhas) {
        const total = totais.get(id);
        total.pontos -= pontos;
        total.colocacoes[colocacao - 1]--;
      }
    }
  }

  visitar(0);
  return { combinacoes, melhor, pior };
}

function testarCenariosGeraisAAAEMS() {
  const pontos = [10, 7, 5, 4, 3, 2];
  const atleticas = [
    { id: "A", nome: "Med Alfenas" },
    { id: "U", nome: "Med Unifal" },
    { id: "B", nome: "Rival B" },
    { id: "C", nome: "Rival C" },
    ...["D", "E", "F", "G"].map(id => ({ id, nome: "Equipe " + id }))
  ];

  const desfecho = ordem => ({
    idCampea: ordem[0],
    colocacoes: ordem.map((id, i) => ({
      id,
      colocacao: i + 1,
      pontos: pontos[i]
    }))
  });

  const medVence = desfecho(["A", "U", "B", "D", "E", "C"]);
  const unifalVence = desfecho(["U", "A", "B", "D", "E", "C"]);
  const rivalBVence = desfecho(["B", "C", "U", "A", "F", "G"]);
  const rivalCVence = desfecho(["C", "B", "U", "A", "F", "G"]);

  const cruzar = (futebol, futsal) => cruzarCenariosTorneioAAAEMS_(
    atleticas,
    [
      { nome: "Futebol de Campo", cenarios: futebol },
      { nome: "Futsal", cenarios: futsal }
    ],
    "A"
  );

  const geral = cruzar(
    [medVence, unifalVence],
    [rivalBVence, rivalCVence]
  );

  if (geral.combinacoes !== 4 || geral.melhor.de !== 1 ||
    geral.melhor.ate !== 1 || geral.pior.de !== 4 || geral.pior.ate !== 4) {
    throw new Error("Esperava 4 combinações, com a Med entre 1º e 4º.");
  }

  const comB = cruzar([medVence], [rivalBVence]).melhor;
  const comC = cruzar([medVence], [rivalCVence]).melhor;

  if (comB.de !== 2 || comC.de !== 1 ||
    comB.pontosReferencia !== 14 || comC.pontosReferencia !== 14) {
    throw new Error("O resultado entre as rivais deveria mudar a posição da Med.");
  }

  Logger.log("OK — 4 combinações. Melhor: 1º. Pior: 4º.");
  Logger.log("OK — Com os mesmos 14 pontos, Med fica em 2º se B vencer e em 1º se C vencer.");
}

function testarCenarioGeralRealAAAEMS() {
  const planilha = abrirPlanilhaPainelAAAEMS_();
  const nomes = ["Futebol de Campo", "Futsal Masc"];

  const atleticas = planilha.getSheetByName("Atléticas")
    .getRange("A5:E104").getDisplayValues()
    .filter(([id, nome, , , status]) => id && nome && status === "Ativa")
    .map(([id, nome]) => ({ id, nome: nome.trim() }));

  const estadosAceitos = new Set([
    "Projeção a partir das semifinais",
    "Final pendente",
    "Final registrada"
  ]);

  const incluidas = [];
  const fora = [];

  for (const nome of nomes) {
    const projecao = obterProjecaoColetivoComWOAAAEMS_(planilha, nome);

    if (estadosAceitos.has(projecao.estado) && projecao.cenarios.length) {
      incluidas.push({ nome, cenarios: projecao.cenarios });
      Logger.log(nome + ": " + projecao.cenarios.length + " desfecho(s) incluído(s).");
    } else {
      fora.push({ nome, motivo: projecao.estado });
      Logger.log(nome + ": fora do cálculo — " + projecao.estado);
    }
  }

  if (incluidas.length < 2) {
    Logger.log("Piloto parcial: ainda não há duas modalidades prontas para cruzar.");
    return;
  }

  const resultado = cruzarCenariosTorneioAAAEMS_(atleticas, incluidas, "ATL-001");

  Logger.log(JSON.stringify({
    cobertura: "Piloto parcial — Futebol de Campo e Futsal Masculino",
    combinacoes: resultado.combinacoes,
    fora,
    melhor: resultado.melhor,
    pior: resultado.pior
  }));
}

function obterCoberturaCenariosAAAEMS_(planilha) {
  const configuracoes = planilha.getSheetByName("Configurações");
  const modalidades = obterFaixaCatalogoModalidadesAAAEMS_(configuracoes).getValues();

  const estadosAceitos = new Set([
    "Projeção a partir das semifinais",
    "Final pendente",
    "Final registrada"
  ]);

  const incluidas = [];
  const faltantes = [];

  for (const [nome, grupo, formato, ativa] of modalidades) {
    if (!nome || ativa !== true) continue;

    if (nome === "Xadrez" && grupo === "Individual" && formato === "Classificação manual") {
      const confirmacao = obterConfirmacoesCatalogoAtivoAAAEMS_(planilha)?.get(nome);
      const projecao = obterProjecaoXadrezAAAEMS_(obterApuracaoXadrezAAAEMS_(planilha, confirmacao));
      if (projecao.cenarios.length) incluidas.push({ nome, ...projecao });
      else faltantes.push({ nome, motivo: projecao.estado });
      continue;
    }

    if (grupo === "Coletivo" && formato === "Resultados por categoria" &&
      ["Judô Masc", "Judô Fem"].includes(nome)) {
      const confirmacao = obterConfirmacoesCatalogoAtivoAAAEMS_(planilha)?.get(nome);
      const projecao = obterProjecaoJudoAAAEMS_(obterApuracaoJudoAAAEMS_(planilha, nome, confirmacao));
      if (projecao.cenarios.length) incluidas.push({ nome, ...projecao });
      else faltantes.push({ nome, motivo: projecao.estado });
      continue;
    }

    const individual = grupo === "Individual" &&
      listarIndividuaisComChaveAAAEMS_().some(item => item.nome === nome);
    if ((grupo !== "Coletivo" && !individual) || formato !== "Chaveamento") {
      faltantes.push({ nome, motivo: "Formato ainda não integrado ao cenário geral" });
      continue;
    }

    const aba = planilha.getSheetByName(nome);
    if (!aba || aba.getMaxColumns() < 40 ||
      aba.getRange("AA1").getDisplayValue() !== "AAAEMS_CHAVE_V1") {
      faltantes.push({ nome, motivo: "Chaveamento ainda não gerado" });
      continue;
    }

    const projecao = individual
      ? obterProjecaoIndividualChaveAAAEMS_(planilha, nome)
      : obterProjecaoColetivoComWOAAAEMS_(planilha, nome);

    if (estadosAceitos.has(projecao.estado) && projecao.cenarios.length) {
      incluidas.push({ nome, estado: projecao.estado, cenarios: projecao.cenarios });
    } else {
      const motivo = projecao.estado === "Projeção a partir das quartas"
        ? "Aguardando as semifinais para entrar no cenário geral"
        : projecao.estado;
      faltantes.push({ nome, motivo });
    }
  }

  return { incluidas, faltantes };
}

function testarCoberturaCenariosAAAEMS() {
  const planilha = abrirPlanilhaPainelAAAEMS_();
  const { incluidas, faltantes } = obterCoberturaCenariosAAAEMS_(planilha);

  Logger.log(JSON.stringify({
    incluidas: incluidas.map(({ nome, estado, cenarios }) => ({
      nome, estado, desfechos: cenarios.length
    })),
    faltantes
  }));
}

function listarIndividuaisComChaveAAAEMS_() {
  return [
    { chave: "tenisMesaMasc", nome: "Tênis de Mesa Masc", confirmacao: "K14" },
    { chave: "tenisMesaFem", nome: "Tênis de Mesa Fem", confirmacao: "K15" },
    { chave: "sinucaMasc", nome: "Sinuca Masc" },
    { chave: "sinucaFem", nome: "Sinuca Fem" },
    { chave: "tenisCampoMasc", nome: "Tênis de Campo Masc" },
    { chave: "tenisCampoFem", nome: "Tênis de Campo Fem" }
  ];
}

function obterApuracaoXadrezAAAEMS_(planilha, confirmacao) {
  const pendente = estado => ({ estado, colocacoes: [] });
  if (!confirmacao || planilha.getSheetByName("Cenário Atual").getRange(confirmacao).getValue() !== true) {
    return pendente("Aguardando confirmação oficial");
  }

  const aba = planilha.getSheetByName("Xadrez");
  if (!aba) return pendente("Aba Xadrez ainda não preparada");

  const [cabecalho, ...linhas] = aba.getRange("Q4:R10").getValues();
  if (cabecalho[0] !== "Colocação" || cabecalho[1] !== "Atlética") {
    return pendente("Prepare a classificação manual do Xadrez em Q4:R10");
  }

  const atleticas = new Map(Object.entries(obterAtleticasChaveAAAEMS(planilha)));
  const pontos = planilha.getSheetByName("Configurações").getRange("Q7:Q12").getValues().flat();
  const colocacoes = [];
  const ids = new Set();
  for (const [indice, [posicao, nome]] of linhas.entries()) {
    if (posicao !== indice + 1) return pendente("Confira as posições da classificação manual");
    if (!nome) continue;
    const id = atleticas.get(String(nome).trim());
    if (!id || ids.has(id) || posicao !== colocacoes.length + 1 ||
      !Number.isFinite(pontos[indice]) || pontos[indice] < 0) {
      return pendente("Confira a ordem e as atléticas da classificação manual");
    }
    ids.add(id);
    colocacoes.push({ id, colocacao: posicao, pontos: pontos[indice] });
  }

  return colocacoes.length
    ? { estado: "Apuração oficial", colocacoes, confrontosDiretos: [] }
    : pendente("Aguardando preenchimento da classificação manual");
}

function obterProjecaoXadrezAAAEMS_(apuracao) {
  if (apuracao.estado !== "Apuração oficial") return { estado: apuracao.estado, cenarios: [] };
  return {
    estado: "Classificação registrada",
    cenarios: [{
      idCampea: apuracao.colocacoes[0].id,
      colocacoes: apuracao.colocacoes,
      confrontosDiretos: []
    }]
  };
}

function conferirChaveIndividualSemTerceiroAAAEMS_(planilha, modalidade) {
  const aba = planilha.getSheetByName(modalidade);
  if (!aba || aba.getMaxColumns() < 40 ||
    aba.getRange("AA1").getDisplayValue() !== "AAAEMS_CHAVE_V1") {
    return "Chaveamento ainda não gerado";
  }

  const linhas = aba.getRange("AA5:AN20").getDisplayValues();
  if (linhas.some(linha => linha[0] && linha[1] === "3º lugar")) {
    return "Desative a disputa de terceiro lugar para usar a classificação pelas semifinais";
  }

  return null;
}

function obterApuracaoOficialIndividualChaveAAAEMS_(planilha, modalidade, confirmacao) {
  const motivo = conferirChaveIndividualSemTerceiroAAAEMS_(planilha, modalidade);
  if (motivo) return { estado: motivo, colocacoes: [] };

  const apuracao = obterApuracaoOficialColetivoAAAEMS_(planilha, modalidade, confirmacao);
  return { ...apuracao, confrontosDiretos: [] };
}

function obterProjecaoIndividualChaveAAAEMS_(planilha, modalidade) {
  const motivo = conferirChaveIndividualSemTerceiroAAAEMS_(planilha, modalidade);
  if (motivo) return { estado: motivo, cenarios: [] };

  const projecao = obterProjecaoColetivoComWOAAAEMS_(planilha, modalidade);
  return {
    ...projecao,
    cenarios: projecao.cenarios.map(cenario => ({ ...cenario, confrontosDiretos: [] }))
  };
}

function obterApuracaoOficialColetivoAAAEMS_(
  planilha, modalidade, celulaConfirmacao
) {
  const confirmado = celulaConfirmacao && planilha.getSheetByName("Cenário Atual")
    .getRange(celulaConfirmacao)
    .getValue() === true;

  if (!confirmado) {
    return {
      estado: "Aguardando confirmação oficial",
      colocacoes: []
    };
  }

  const apuracaoDupla = calcularApuracaoWODuploAAAEMS_(planilha, modalidade);
  if (apuracaoDupla) return apuracaoDupla;

  const projecao = obterProjecoesModalidadeIntermedAAAEMS_(
    planilha, modalidade, true
  );

  if (projecao.estado !== "Final registrada" || projecao.cenarios.length !== 1) {
    return {
      estado: "Aguardando resultado válido da final",
      colocacoes: []
    };
  }

  const ajuste = ajustarCenarioComWOsAAAEMS_(
    planilha, modalidade, projecao.cenarios[0]
  );

  return {
    estado: "Apuração oficial",
    colocacoes: ajuste.colocacoes,
    penalidades: ajuste.penalidades,
    confrontosDiretos: ajuste.confrontosDiretos
  };
}

function calcularApuracaoWODuploAAAEMS_(planilha, modalidade) {
  const linhasTecnicas = planilha.getSheetByName(modalidade)
    .getRange("AA5:AN20").getDisplayValues();
  const semifinais = linhasTecnicas.filter(linha => linha[0] && linha[1] === "Semifinal");
  const duplas = semifinais.filter(linha => linha[11] === "W.O. DUPLO");

  if (!duplas.length) {
    return calcularApuracaoWODuploFinalAAAEMS_(planilha, linhasTecnicas);
  }

  const revisar = {
    estado: "W.O. duplo na semifinal: revisar apuração",
    colocacoes: []
  };
  if (semifinais.length !== 2 || duplas.length !== 1) return revisar;

  const dupla = duplas[0];
  const outra = semifinais.find(linha => linha !== dupla);
  if (dupla[12] !== "CONCLUÍDO" || dupla[13] !== "W.O. duplo" ||
    dupla.slice(7, 11).some(Boolean) ||
    identificarWOsSimplesAAAEMS_(linhasTecnicas).length) return revisar;

  if (outra[12] === "PENDENTE") {
    return { estado: "Aguardando o resultado da outra semifinal", colocacoes: [] };
  }

  const finais = linhasTecnicas.filter(linha => linha[0] && linha[1] === "Final");
  const final = finais[0];
  const idVencedora = outra[9];
  const idPerdedora = outra[10];
  if (outra[11] !== "VITÓRIA NORMAL" || outra[12] !== "CONCLUÍDO" ||
    !idVencedora || !idPerdedora || idVencedora === idPerdedora ||
    ![outra[5], outra[6]].includes(idVencedora) ||
    ![outra[5], outra[6]].includes(idPerdedora) ||
    finais.length !== 1 || final[11] !== "FINAL DISPENSADA POR W.O. DUPLO" ||
    final[12] !== "CONCLUÍDO" || final[9] !== idVencedora || final[10]) return revisar;

  const eliminadasWO = [dupla[5], dupla[6]];
  const quartasPorEliminada = eliminadasWO.map(id => linhasTecnicas.filter(linha =>
    linha[0] && linha[1] === "Quartas" && linha[9] === id &&
    linha[11] === "VITÓRIA NORMAL" && linha[12] === "CONCLUÍDO"
  ));
  if (quartasPorEliminada.some(partidas => partidas.length !== 1)) return revisar;

  const perderamNasQuartas = quartasPorEliminada.map(([linha]) => linha[10]);
  const participantes = [idVencedora, idPerdedora, ...eliminadasWO, ...perderamNasQuartas];
  if (participantes.some(id => !id) ||
    new Set(participantes).size !== participantes.length) return revisar;

  const regras = planilha.getSheetByName("Configurações")
    .getRange("Q7:Q15").getValues().flat();

  return {
    estado: "Apuração oficial",
    idCampea: idVencedora,
    ...calcularWODuploSemifinalAAAEMS_(
      { idVencedora, idPerdedora, eliminadasWO, perderamNasQuartas },
      regras.slice(0, 8), regras[8]
    )
  };
}

function calcularApuracaoWODuploFinalAAAEMS_(planilha, linhasTecnicas) {
  const woDuploFinal = lerWODuploFinalAAAEMS_(linhasTecnicas);

  if (woDuploFinal) {
    if (identificarWOsSimplesAAAEMS_(linhasTecnicas).length) {
      return {
        estado: "W.O. duplo com W.O. simples na mesma chave: revisar apuração",
        colocacoes: []
      };
    }

    const jogos = linhasTecnicas.filter(linha => linha[0]).map(linha => ({
      fase: linha[1],
      idVencedora: linha[9],
      idEliminada: linha[10],
      estado: linha[12]
    }));

    const { idA, idB } = woDuploFinal;
    const grupos = identificarGruposWODuploFinalAAAEMS_(jogos, idA, idB);
    const regras = planilha.getSheetByName("Configurações")
      .getRange("Q7:Q15").getValues().flat();
    const descontoWO = regras[8];

    if (!Number.isFinite(descontoWO) || descontoWO < 0) {
      throw new Error("Confira o desconto por W.O. em Configurações!Q15.");
    }

    return {
      estado: "Apuração oficial",
      colocacoes: [],
      rateios: calcularRateiosWODuploFinalAAAEMS_(grupos, regras.slice(0, 8)),
      penalidades: [idA, idB].map(id => ({ id, pontos: -descontoWO }))
    };
  }
  return null;
}

function ajustarCenarioComWOsAAAEMS_(planilha, modalidade, cenario) {
  const linhas = planilha.getSheetByName(modalidade)
    .getRange("AA5:AN20").getDisplayValues();
  const wos = identificarWOsSimplesAAAEMS_(linhas);

  let colocacoes = cenario.colocacoes;
  const penalidades = [];

  if (wos.length) {
    const descontoWO = planilha.getSheetByName("Configurações")
      .getRange("Q15").getValue();

    for (const { idPerdedora } of wos) {
      const ajuste = aplicarWOSimplesAAAEMS_(colocacoes, idPerdedora, descontoWO);
      colocacoes = ajuste.colocacoes;
      penalidades.push(...ajuste.penalidades);
    }
  }

  return { ...cenario, colocacoes, penalidades };
}

function obterProjecaoColetivoComWOAAAEMS_(planilha, modalidade) {
  const dupla = calcularApuracaoWODuploAAAEMS_(planilha, modalidade);

  if (dupla) {
    if (dupla.estado !== "Apuração oficial") {
      return { estado: dupla.estado, cenarios: [] };
    }

    return {
      estado: "Final registrada",
      cenarios: [{
        idCampea: dupla.idCampea ?? null,
        colocacoes: dupla.colocacoes,
        rateios: dupla.rateios,
        penalidades: dupla.penalidades
      }]
    };
  }
  const projecao = obterProjecoesModalidadeIntermedAAAEMS_(
    planilha, modalidade, true
  );

  if (
    projecao.estado !== "Final registrada" &&
    projecao.estado !== "Final pendente" &&
    projecao.estado !== "Projeção a partir das semifinais"
  ) {
    return projecao;
  }

  return {
    ...projecao,
    cenarios: projecao.cenarios.map(cenario =>
      ajustarCenarioComWOsAAAEMS_(planilha, modalidade, cenario)
    )
  };
}

function obterApuracaoOficialFutebolAAAEMS_(planilha) {
  return obterApuracaoOficialColetivoAAAEMS_(
    planilha, "Futebol de Campo", "K5"
  );
}

function testarApuracaoOficialFutebolAAAEMS() {
  const planilha = abrirPlanilhaPainelAAAEMS_();
  Logger.log(JSON.stringify(obterApuracaoOficialFutebolAAAEMS_(planilha)));
}

function testarProjecaoGeralCompletaAAAEMS() {
  const planilha = abrirPlanilhaPainelAAAEMS_();
  const { incluidas, faltantes } = obterCoberturaCenariosAAAEMS_(planilha);

  Logger.log(JSON.stringify({
    incluidas: incluidas.map(({ nome, estado, cenarios }) => ({
      nome,
      estado,
      desfechos: cenarios.length
    })),
    faltantes
  }));

  if (!incluidas.length) {
    Logger.log("Nenhuma modalidade elegível para a projeção geral.");
    return;
  }

  const combinacoesPrevistas = incluidas.reduce(
    (total, modalidade) => total * modalidade.cenarios.length,
    1
  );

  // Limite provisório para este teste no Apps Script.
  if (combinacoesPrevistas > 100000) {
    Logger.log("Teste adiado: " + combinacoesPrevistas + " combinações previstas.");
    return;
  }

  const atleticas = planilha.getSheetByName("Atléticas")
    .getRange("A5:E104").getDisplayValues()
    .filter(([id, nome, , , status]) => id && nome && status === "Ativa")
    .map(([id, nome]) => ({ id, nome: nome.trim() }));

  const { combinacoes, melhor, pior } =
    cruzarCenariosTorneioAAAEMS_(atleticas, incluidas, "ATL-001");

  if (combinacoes !== combinacoesPrevistas) {
    throw new Error("A quantidade calculada diverge da quantidade prevista.");
  }

  Logger.log(JSON.stringify({
    combinacoes,
    melhor: {
      de: melhor.de,
      ate: melhor.ate,
      pontos: melhor.pontosReferencia
    },
    pior: {
      de: pior.de,
      ate: pior.ate,
      pontos: pior.pontosReferencia
    }
  }));
}

function obterProjecaoGeralPainelAAAEMS(idReferencia) {
  const planilha = abrirPlanilhaPainelAAAEMS_();
  const { incluidas, faltantes } = obterCoberturaCenariosAAAEMS_(planilha);
  const cobertura = {
    incluidas: incluidas.map(({ nome, estado, cenarios }) => ({
      nome,
      estado,
      desfechos: cenarios.length
    })),
    faltantes
  };

  if (!incluidas.length) {
    return { estado: "Sem modalidades elegíveis", cobertura };
  }

  const combinacoesPrevistas = incluidas.reduce(
    (total, modalidade) => total * modalidade.cenarios.length,
    1
  );

  if (combinacoesPrevistas > 100000) {
    return {
      estado: "Limite provisório de combinações atingido",
      cobertura,
      combinacoesPrevistas
    };
  }

  const atleticas = planilha.getSheetByName("Atléticas")
    .getRange("A5:E104").getDisplayValues()
    .filter(([id, nome, , , status]) => id && nome && status === "Ativa")
    .map(([id, nome]) => ({ id, nome: nome.trim() }));

  const referencia = idReferencia || "ATL-001";
  const resultado = cruzarCenariosTorneioAAAEMS_(
    atleticas, incluidas, referencia
  );

  return { estado: "Calculada", cobertura, ...resultado };
}

function aplicarWOSimplesAAAEMS_(colocacoes, idPerdedora, descontoWO) {
  if (!idPerdedora || !Number.isFinite(descontoWO) || descontoWO < 0) {
    throw new Error("Confira a atlética perdedora e o desconto por W.O.");
  }

  return {
    colocacoes: colocacoes.filter(linha => linha.id !== idPerdedora),
    penalidades: [{ id: idPerdedora, pontos: -descontoWO }]
  };
}

function testarWOSimplesAAAEMS() {
  const colocacoes = [
    { colocacao: 1, id: "ATL-001", pontos: 10 },
    { colocacao: 2, id: "ATL-009", pontos: 7 },
    { colocacao: 3, id: "ATL-002", pontos: 5 }
  ];

  const comColocacao = aplicarWOSimplesAAAEMS_(colocacoes, "ATL-009", 10);
  if (
    comColocacao.colocacoes.map(linha => linha.colocacao).join(",") !== "1,3" ||
    comColocacao.penalidades[0].id !== "ATL-009" ||
    comColocacao.penalidades[0].pontos !== -10
  ) {
    throw new Error("Falha ao deixar a colocação vaga e aplicar o desconto.");
  }
  Logger.log("OK — 2º lugar vago, 3º lugar mantido e desconto de 10 pontos.");

  const semColocacao = aplicarWOSimplesAAAEMS_(colocacoes, "ATL-014", 10);
  if (
    semColocacao.colocacoes.length !== 3 ||
    semColocacao.penalidades[0].id !== "ATL-014" ||
    semColocacao.penalidades[0].pontos !== -10
  ) {
    throw new Error("Falha ao aplicar W.O. a uma atlética sem colocação.");
  }
  Logger.log("OK — desconto de 10 pontos mesmo sem colocação pontuável.");
}

function identificarWOsSimplesAAAEMS_(linhas) {
  return linhas
    .filter(linha => linha[0] && linha[11] === "W.O." && linha[12] === "CONCLUÍDO")
    .map(([jogo, fase, , , , idA, idB, , , idVencedora, idEliminada]) => {
      const participantes = new Set([idA, idB]);

      if (
        !idVencedora || !idEliminada ||
        idVencedora === idEliminada ||
        !participantes.has(idVencedora) ||
        !participantes.has(idEliminada)
      ) {
        throw new Error("Confira os participantes do W.O. em " + jogo + ".");
      }

      return { jogo, fase, idVencedora, idPerdedora: idEliminada };
    });
}

function testarLeituraWOFutebolAAAEMS() {
  const planilha = abrirPlanilhaPainelAAAEMS_();
  const linhas = planilha.getSheetByName("Futebol de Campo")
    .getRange("AA5:AN20").getDisplayValues();

  const wos = identificarWOsSimplesAAAEMS_(linhas);
  Logger.log(JSON.stringify(wos));
}

function testarFinalPorWOAAAEMS() {
  function jogo(codigo, fase, vencedora, perdedora, tipo = "VITÓRIA NORMAL") {
    return [
      codigo, fase, "", vencedora, perdedora, vencedora, perdedora,
      "", "", vencedora, perdedora, tipo, "CONCLUÍDO", ""
    ];
  }

  const jogos = [
    jogo("J09", "Quartas", "ATL-001", "ATL-002"),
    jogo("J11", "Quartas", "ATL-009", "ATL-014"),
    jogo("J13", "Semifinal", "ATL-001", "ATL-011"),
    jogo("J14", "Semifinal", "ATL-009", "ATL-008"),
    jogo("J15", "Final", "ATL-001", "ATL-009", "W.O.")
  ];

  const planilhaSimulada = {
    getSheetByName: () => ({
      getRange: faixa => ({
        getDisplayValues: () => jogos,
        getValues: () => [[10], [7], [5], [4], [3], [2]],
        getValue: () => faixa === "K5" ? true : 10
      })
    })
  };

  const apuracao = obterApuracaoOficialFutebolAAAEMS_(planilhaSimulada);
  const posicoes = apuracao.colocacoes.map(linha => linha.colocacao).join(",");
  const campea = apuracao.colocacoes.find(linha => linha.colocacao === 1);
  const terceira = apuracao.colocacoes.find(linha => linha.colocacao === 3);
  const penalidade = apuracao.penalidades?.[0];

  if (
    apuracao.estado !== "Apuração oficial" ||
    posicoes !== "1,3,4,5,6" ||
    campea?.id !== "ATL-001" || campea?.pontos !== 10 ||
    terceira?.id !== "ATL-011" || terceira?.pontos !== 5 ||
    apuracao.penalidades?.length !== 1 ||
    penalidade?.id !== "ATL-009" || penalidade?.pontos !== -10
  ) {
    throw new Error("Apuração inesperada: " + JSON.stringify(apuracao));
  }

  Logger.log("OK — campeã com 10 pontos, 2º lugar vago, 3º mantido e perdedora com −10.");

  const projecao = obterProjecaoColetivoComWOAAAEMS_(
    planilhaSimulada, "Futebol de Campo"
  );
  const cenario = projecao.cenarios[0];

  if (
    projecao.estado !== "Final registrada" ||
    projecao.cenarios.length !== 1 ||
    cenario.colocacoes.some(linha => linha.colocacao === 2) ||
    cenario.penalidades.length !== 1 ||
    cenario.penalidades[0].id !== "ATL-009" ||
    cenario.penalidades[0].pontos !== -10
  ) {
    throw new Error("Projeção inesperada: " + JSON.stringify(projecao));
  }

  Logger.log("OK — projeção inclui a final por W.O., com vice vago e desconto de 10 pontos.");

  const casos = [
    { codigo: "J13", fase: "Semifinal", vaga: 3, perdedora: "ATL-011" },
    { codigo: "J09", fase: "Quartas", vaga: 5, perdedora: "ATL-002" }
  ];

  for (const { codigo, fase, vaga, perdedora } of casos) {
    const jogosDoCaso = jogos.map(linha => {
      const copia = [...linha];
      copia[11] = copia[0] === codigo ? "W.O." : "VITÓRIA NORMAL";
      return copia;
    });

    const planilhaDoCaso = {
      getSheetByName: nome => ({
        getRange: faixa => faixa === "AA5:AN20"
          ? { getDisplayValues: () => jogosDoCaso }
          : planilhaSimulada.getSheetByName(nome).getRange(faixa)
      })
    };

    const resultado = obterApuracaoOficialFutebolAAAEMS_(planilhaDoCaso);
    const posicoesEsperadas = [1, 2, 3, 4, 5, 6].filter(posicao => posicao !== vaga);
    const penalidade = resultado.penalidades?.[0];

    if (
      resultado.estado !== "Apuração oficial" ||
      resultado.colocacoes.map(linha => linha.colocacao).join(",") !==
      posicoesEsperadas.join(",") ||
      resultado.colocacoes.some(linha => linha.id === perdedora) ||
      resultado.penalidades?.length !== 1 ||
      penalidade?.id !== perdedora || penalidade?.pontos !== -10
    ) {
      throw new Error(fase + ": " + JSON.stringify(resultado));
    }

    Logger.log("OK — W.O. nas " + fase.toLowerCase() +
      " | " + vaga + "º lugar vago e desconto de 10 pontos.");
  }
  const jogosFinalPendente = jogos.map(linha => {
    const copia = [...linha];

    if (copia[0] === "J13") {
      copia[11] = "W.O.";
    }

    if (copia[0] === "J15") {
      copia[9] = "";
      copia[10] = "";
      copia[11] = "";
      copia[12] = "PENDENTE";
    }

    return copia;
  });

  const planilhaFinalPendente = {
    getSheetByName: nome => ({
      getRange: faixa => faixa === "AA5:AN20"
        ? { getDisplayValues: () => jogosFinalPendente }
        : planilhaSimulada.getSheetByName(nome).getRange(faixa)
    })
  };

  const projecaoPendente = obterProjecaoColetivoComWOAAAEMS_(
    planilhaFinalPendente, "Futebol de Campo"
  );

  if (
    projecaoPendente.estado !== "Final pendente" ||
    projecaoPendente.cenarios.length !== 2
  ) {
    throw new Error("Esperava dois desfechos: " + JSON.stringify(projecaoPendente));
  }

  for (const [idCampea, vaga, posicaoMantida] of [
    ["ATL-001", 3, 4],
    ["ATL-009", 4, 3]
  ]) {
    const cenarioPendente = projecaoPendente.cenarios.find(
      cenario => cenario.idCampea === idCampea
    );
    const penalidade = cenarioPendente?.penalidades?.[0];

    if (
      !cenarioPendente ||
      cenarioPendente.colocacoes.some(linha =>
        linha.colocacao === vaga || linha.id === "ATL-011"
      ) ||
      !cenarioPendente.colocacoes.some(linha =>
        linha.colocacao === posicaoMantida && linha.id === "ATL-008"
      ) ||
      cenarioPendente.penalidades?.length !== 1 ||
      penalidade?.id !== "ATL-011" || penalidade?.pontos !== -10
    ) {
      throw new Error("Desfecho incorreto para " + idCampea);
    }
  }

  Logger.log("OK — final pendente com W.O. na semifinal: 3º ou 4º vago e desconto nos dois desfechos.");

  const jogosSemifinalPendente = [
    jogo("J10", "Quartas", "ATL-011", "ATL-003"),
    jogo("J12", "Quartas", "ATL-008", "ATL-004"),
    ...jogosFinalPendente.map(linha => {
      const copia = [...linha];

      if (copia[0] === "J14" || copia[0] === "J15") {
        copia[9] = "";
        copia[10] = "";
        copia[11] = "";
        copia[12] = "PENDENTE";
      }

      if (copia[0] === "J15") {
        copia[4] = "";
        copia[6] = "";
      }

      return copia;
    })
  ];

  const planilhaSemifinalPendente = {
    getSheetByName: nome => ({
      getRange: faixa => faixa === "AA5:AN20"
        ? { getDisplayValues: () => jogosSemifinalPendente }
        : planilhaSimulada.getSheetByName(nome).getRange(faixa)
    })
  };

  const projecaoSemis = obterProjecaoColetivoComWOAAAEMS_(
    planilhaSemifinalPendente, "Futebol de Campo"
  );

  if (
    projecaoSemis.estado !== "Projeção a partir das semifinais" ||
    projecaoSemis.cenarios.length !== 4
  ) {
    throw new Error("Esperava quatro desfechos: " + JSON.stringify(projecaoSemis));
  }

  for (const cenario of projecaoSemis.cenarios) {
    const vaga = cenario.idCampea === "ATL-001" ? 3 : 4;
    const penalidade = cenario.penalidades?.[0];

    if (
      !cenario.finalistas.includes("ATL-001") ||
      cenario.colocacoes.some(linha =>
        linha.colocacao === vaga || linha.id === "ATL-011"
      ) ||
      cenario.penalidades?.length !== 1 ||
      penalidade?.id !== "ATL-011" ||
      penalidade?.pontos !== -10
    ) {
      throw new Error("Desfecho incorreto: " + JSON.stringify(cenario));
    }
  }

  Logger.log("OK — semifinal por W.O.: quatro desfechos com desconto de 10 pontos.");

  const jogosWOQuartas = jogosSemifinalPendente.map(linha => {
    const copia = [...linha];

    if (copia[0] === "J09") {
      copia[11] = "W.O.";
    }

    if (copia[0] === "J13") {
      copia[9] = "";
      copia[10] = "";
      copia[11] = "";
      copia[12] = "PENDENTE";
    }

    if (copia[0] === "J15") {
      copia[3] = "";
      copia[5] = "";
    }

    return copia;
  });

  const planilhaWOQuartas = {
    getSheetByName: nome => ({
      getRange: faixa => faixa === "AA5:AN20"
        ? { getDisplayValues: () => jogosWOQuartas }
        : planilhaSimulada.getSheetByName(nome).getRange(faixa)
    })
  };

  const projecaoQuartas = obterProjecaoColetivoComWOAAAEMS_(
    planilhaWOQuartas, "Futebol de Campo"
  );

  if (
    projecaoQuartas.estado !== "Projeção a partir das semifinais" ||
    projecaoQuartas.cenarios.length !== 8
  ) {
    throw new Error("Esperava oito desfechos: " + JSON.stringify(projecaoQuartas));
  }

  for (const cenario of projecaoQuartas.cenarios) {
    const medNaFinal = cenario.finalistas.includes("ATL-001");
    const vaga = cenario.idCampea === "ATL-001" ? 5 : 6;
    const posicoesEsperadas = [1, 2, 3, 4, 5, 6]
      .filter(posicao => !medNaFinal || posicao !== vaga);
    const posicoes = cenario.colocacoes.map(linha => linha.colocacao);
    const penalidade = cenario.penalidades?.[0];

    if (
      posicoes.join(",") !== posicoesEsperadas.join(",") ||
      cenario.colocacoes.some(linha => linha.id === "ATL-002") ||
      cenario.penalidades?.length !== 1 ||
      penalidade?.id !== "ATL-002" ||
      penalidade?.pontos !== -10
    ) {
      throw new Error("Desfecho incorreto: " + JSON.stringify(cenario));
    }
  }

  Logger.log("OK — W.O. nas quartas: desconto nos oito desfechos, com ou sem colocação pontuável.");

  const jogosWOOitavas = [
    jogo("J01", "Oitavas", "ATL-001", "ATL-016", "W.O."),
    ...jogosFinalPendente.map(linha =>
      linha[0] === "J13" ? jogo("J13", "Semifinal", "ATL-001", "ATL-011") : linha
    )
  ];

  const planilhaWOOitavas = {
    getSheetByName: nome => ({
      getRange: faixa => faixa === "AA5:AN20"
        ? { getDisplayValues: () => jogosWOOitavas }
        : planilhaSimulada.getSheetByName(nome).getRange(faixa)
    })
  };

  const projecaoOitavas = obterProjecaoColetivoComWOAAAEMS_(
    planilhaWOOitavas, "Futebol de Campo"
  );

  if (
    projecaoOitavas.estado !== "Final pendente" ||
    projecaoOitavas.cenarios.length !== 2 ||
    projecaoOitavas.cenarios.some(({ colocacoes, penalidades }) =>
      colocacoes.map(linha => linha.colocacao).join(",") !== "1,2,3,4,5,6" ||
      penalidades?.length !== 1 ||
      penalidades[0].id !== "ATL-016" ||
      penalidades[0].pontos !== -10
    )
  ) {
    throw new Error("Projeção inesperada: " + JSON.stringify(projecaoOitavas));
  }

  Logger.log("OK — W.O. nas oitavas: seis colocações mantidas e desconto nos dois desfechos.");

}



function testarWOProjetadoAAAEMS() {
  const atleticas = [
    { id: "ATL-001", nome: "Med Alfenas" },
    { id: "ATL-009", nome: "Inatel" }
  ];

  const modalidades = [
    {
      nome: "Futebol de Campo",
      cenarios: [
        {
          idCampea: "ATL-001",
          colocacoes: [{ id: "ATL-001", colocacao: 1, pontos: 10 }],
          penalidades: [{ id: "ATL-009", pontos: -10 }]
        },
        {
          idCampea: "ATL-001",
          colocacoes: [
            { id: "ATL-001", colocacao: 1, pontos: 10 },
            { id: "ATL-009", colocacao: 2, pontos: 7 }
          ]
        }
      ]
    },
    {
      nome: "Futsal Masc",
      cenarios: [{
        idCampea: "ATL-009",
        colocacoes: [{ id: "ATL-009", colocacao: 1, pontos: 10 }]
      }]
    }
  ];

  const { combinacoes, melhor, pior } =
    cruzarCenariosTorneioAAAEMS_(atleticas, modalidades, "ATL-009");

  const inatelNoPior = pior.geral.find(linha => linha.id === "ATL-009");

  if (
    combinacoes !== 2 ||
    pior.ate !== 2 || pior.pontosReferencia !== 0 ||
    inatelNoPior?.colocacoes[1] !== 0 ||
    melhor.de !== 1 || melhor.pontosReferencia !== 17
  ) {
    throw new Error("Resultado inesperado: " +
      JSON.stringify({ combinacoes, melhor, pior }));
  }

  Logger.log("OK — Inatel em 2º com 0 pontos após W.O. e em 1º com 17 sem W.O.");
}

function calcularRateiosWODuploFinalAAAEMS_(grupos, pontos) {
  if (
    grupos.length !== 3 ||
    grupos.some(grupo => grupo.length !== 2 || grupo.some(id => !id)) ||
    new Set(grupos.flat()).size !== 6 ||
    pontos.length < 8 ||
    pontos.slice(0, 8).some(valor => !Number.isFinite(valor) || valor < 0)
  ) {
    throw new Error("Confira as seis atléticas e os pontos do 1º ao 8º lugar.");
  }

  return grupos.flatMap((ids, indice) => {
    const inicio = 2 + indice * 2;
    const valor = (pontos[inicio] + pontos[inicio + 1]) / 2;
    return ids.map(id => ({ id, pontos: valor }));
  });
}

function testarRateiosWODuploFinalAAAEMS() {
  const rateios = calcularRateiosWODuploFinalAAAEMS_(
    [
      ["ATL-011", "ATL-008"],
      ["ATL-002", "ATL-014"],
      ["ATL-003", "ATL-004"]
    ],
    [10, 7, 5, 4, 3, 2, 0, 0]
  );

  const esperado = [4.5, 4.5, 2.5, 2.5, 0, 0];

  if (
    rateios.length !== esperado.length ||
    rateios.some((linha, indice) => linha.pontos !== esperado[indice])
  ) {
    throw new Error("Rateio incorreto: " + JSON.stringify(rateios));
  }

  Logger.log("OK — W.O. duplo na final: 4,5 / 2,5 / 0 pontos por atlética.");
}

function identificarGruposWODuploFinalAAAEMS_(jogos, idA, idB) {
  if (!idA || !idB || idA === idB) {
    throw new Error("Confira as duas finalistas do W.O. duplo.");
  }

  function perdedoraDe(fase, idVencedora) {
    const partidas = jogos.filter(jogo =>
      jogo.fase === fase &&
      jogo.estado === "CONCLUÍDO" &&
      jogo.idVencedora === idVencedora
    );

    if (partidas.length !== 1 || !partidas[0].idEliminada) {
      throw new Error("Confira " + fase + " para " + idVencedora + ".");
    }

    return partidas[0].idEliminada;
  }

  const finalistas = [idA, idB];
  const semifinalistasEliminadas = finalistas.map(id =>
    perdedoraDe("Semifinal", id)
  );

  return [
    semifinalistasEliminadas,
    finalistas.map(id => perdedoraDe("Quartas", id)),
    semifinalistasEliminadas.map(id => perdedoraDe("Quartas", id))
  ];
}

function testarGruposWODuploFinalAAAEMS() {
  const jogos = [
    ["Semifinal", "ATL-001", "ATL-011"],
    ["Semifinal", "ATL-009", "ATL-008"],
    ["Quartas", "ATL-001", "ATL-002"],
    ["Quartas", "ATL-009", "ATL-014"],
    ["Quartas", "ATL-011", "ATL-003"],
    ["Quartas", "ATL-008", "ATL-004"]
  ].map(([fase, idVencedora, idEliminada]) => ({
    fase, idVencedora, idEliminada, estado: "CONCLUÍDO"
  }));

  const grupos = identificarGruposWODuploFinalAAAEMS_(
    jogos, "ATL-001", "ATL-009"
  );
  const rateios = calcularRateiosWODuploFinalAAAEMS_(
    grupos, [10, 7, 5, 4, 3, 2, 0, 0]
  );
  const recebido = Object.fromEntries(rateios.map(({ id, pontos }) => [id, pontos]));

  if (
    recebido["ATL-011"] !== 4.5 || recebido["ATL-008"] !== 4.5 ||
    recebido["ATL-002"] !== 2.5 || recebido["ATL-014"] !== 2.5 ||
    recebido["ATL-003"] !== 0 || recebido["ATL-004"] !== 0
  ) {
    throw new Error("Grupos ou rateios incorretos: " + JSON.stringify(rateios));
  }

  Logger.log("OK — os três grupos do W.O. duplo foram identificados pelo chaveamento.");
}

function lerWODuploFinalAAAEMS_(linhas) {
  const finais = linhas.filter(linha => linha[0] && linha[1] === "Final");

  if (!finais.some(linha => linha[11] === "W.O. DUPLO")) {
    return null;
  }

  const [jogo, , , , , idA, idB, vencedora, eliminada, idVencedora,
    idEliminada, , estado, escolha] = finais[0];

  if (
    finais.length !== 1 ||
    estado !== "CONCLUÍDO" || escolha !== "W.O. duplo" ||
    !idA || !idB || idA === idB ||
    vencedora || eliminada || idVencedora || idEliminada
  ) {
    throw new Error("Confira o registro técnico do W.O. duplo na final.");
  }

  return { jogo, idA, idB };
}

function testarRegistroWODuploFinalAAAEMS() {
  const linha = [
    "J15", "Final", "", "Med Alfenas", "Inatel", "ATL-001", "ATL-009",
    "", "", "", "", "W.O. DUPLO", "CONCLUÍDO", "W.O. duplo"
  ];

  const registro = lerWODuploFinalAAAEMS_([linha]);

  const linhaNormal = [...linha];
  linhaNormal[11] = "VITÓRIA NORMAL";
  linhaNormal[13] = "A venceu";

  if (
    registro?.jogo !== "J15" ||
    registro.idA !== "ATL-001" || registro.idB !== "ATL-009" ||
    lerWODuploFinalAAAEMS_([linhaNormal]) !== null
  ) {
    throw new Error("Leitura inesperada: " + JSON.stringify(registro));
  }

  Logger.log("OK — final por W.O. duplo reconhecida com as duas finalistas.");
}

function testarApuracaoWODuploFinalAAAEMS() {
  const jogos = [
    ["J09", "Quartas", "ATL-001", "ATL-002"],
    ["J10", "Quartas", "ATL-011", "ATL-003"],
    ["J11", "Quartas", "ATL-009", "ATL-014"],
    ["J12", "Quartas", "ATL-008", "ATL-004"],
    ["J13", "Semifinal", "ATL-001", "ATL-011"],
    ["J14", "Semifinal", "ATL-009", "ATL-008"]
  ].map(([codigo, fase, vencedora, perdedora]) => [
    codigo, fase, "", vencedora, perdedora, vencedora, perdedora,
    vencedora, perdedora, vencedora, perdedora,
    "VITÓRIA NORMAL", "CONCLUÍDO", "A venceu"
  ]);

  jogos.push([
    "J15", "Final", "", "Med Alfenas", "Inatel", "ATL-001", "ATL-009",
    "", "", "", "", "W.O. DUPLO", "CONCLUÍDO", "W.O. duplo"
  ]);

  const faixas = {
    "Cenário Atual": { K5: { getValue: () => true } },
    "Futebol de Campo": { "AA5:AN20": { getDisplayValues: () => jogos } },
    "Configurações": {
      "Q7:Q15": {
        getValues: () => [10, 7, 5, 4, 3, 2, 0, 0, 10].map(pontos => [pontos])
      }
    }
  };

  const planilhaSimulada = {
    getSheetByName: nome => ({ getRange: faixa => faixas[nome][faixa] })
  };

  const apuracao = obterApuracaoOficialFutebolAAAEMS_(planilhaSimulada);
  const totais = somarPontosOficiaisPorAtleticaAAAEMS_({ futebol: apuracao });
  const esperado = {
    "ATL-001": -10, "ATL-009": -10,
    "ATL-011": 4.5, "ATL-008": 4.5,
    "ATL-002": 2.5, "ATL-014": 2.5,
    "ATL-003": 0, "ATL-004": 0
  };

  if (
    apuracao.estado !== "Apuração oficial" ||
    apuracao.colocacoes.length !== 0 ||
    apuracao.rateios?.length !== 6 ||
    apuracao.penalidades?.length !== 2 ||
    Object.keys(totais).length !== 8 ||
    Object.entries(esperado).some(([id, pontos]) => totais[id] !== pontos)
  ) {
    throw new Error("Apuração inesperada: " + JSON.stringify({ apuracao, totais }));
  }

  Logger.log("OK — final por W.O. duplo: seis rateios e dois descontos no total geral.");

  const projecao = obterProjecaoColetivoComWOAAAEMS_(
    planilhaSimulada, "Futebol de Campo"
  );

  if (
    projecao.estado !== "Final registrada" ||
    projecao.cenarios.length !== 1 ||
    projecao.cenarios[0].idCampea !== null
  ) {
    throw new Error("Projeção inesperada: " + JSON.stringify(projecao));
  }

  const atleticas = Object.keys(esperado).map(id => ({ id, nome: id }));

  const resultado = cruzarCenariosTorneioAAAEMS_(
    atleticas,
    [{ nome: "Futebol de Campo", cenarios: projecao.cenarios }],
    "ATL-001"
  );

  if (
    resultado.combinacoes !== 1 ||
    [resultado.melhor, resultado.pior].some(extremo =>
      extremo.pontosReferencia !== -10 ||
      extremo.geral.length !== atleticas.length ||
      extremo.geral.some(linha =>
        linha.pontos !== esperado[linha.id] ||
        linha.colocacoes.some(quantidade => quantidade !== 0)
      )
    )
  ) {
    throw new Error("Classificação projetada incorreta: " + JSON.stringify(resultado));
  }

  Logger.log("OK — final por W.O. duplo: uma combinação, com rateios e descontos na projeção geral.");

}

function calcularWODuploSemifinalAAAEMS_(dados, pontos, descontoWO) {
  const { idVencedora, idPerdedora, eliminadasWO, perderamNasQuartas } = dados;
  const ids = [idVencedora, idPerdedora, ...eliminadasWO, ...perderamNasQuartas];

  if (
    eliminadasWO.length !== 2 || perderamNasQuartas.length !== 2 ||
    ids.some(id => !id) || new Set(ids).size !== ids.length ||
    pontos.length < 8 ||
    pontos.slice(0, 8).some(valor => !Number.isFinite(valor) || valor < 0) ||
    !Number.isFinite(descontoWO) || descontoWO < 0
  ) {
    throw new Error("Confira as atléticas, as colocações e o desconto do W.O. duplo.");
  }

  const valorRateio = (pontos[5] + pontos[7]) / 2;

  return {
    colocacoes: [
      { id: idVencedora, colocacao: 1, pontos: pontos[0] },
      { id: idPerdedora, colocacao: 3, pontos: pontos[2] }
    ],
    rateios: perderamNasQuartas.map(id => ({ id, pontos: valorRateio })),
    penalidades: eliminadasWO.map(id => ({ id, pontos: -descontoWO }))
  };
}

function testarWODuploSemifinalAAAEMS() {
  const dados = {
    idVencedora: "ATL-001",
    idPerdedora: "ATL-011",
    eliminadasWO: ["ATL-009", "ATL-008"],
    perderamNasQuartas: ["ATL-014", "ATL-004"]
  };
  const pontos = [10, 7, 5, 4, 3, 2, 0, 0];
  const resultado = calcularWODuploSemifinalAAAEMS_(dados, pontos, 10);
  const esperado = {
    colocacoes: [
      { id: "ATL-001", colocacao: 1, pontos: 10 },
      { id: "ATL-011", colocacao: 3, pontos: 5 }
    ],
    rateios: [
      { id: "ATL-014", pontos: 1 },
      { id: "ATL-004", pontos: 1 }
    ],
    penalidades: [
      { id: "ATL-009", pontos: -10 },
      { id: "ATL-008", pontos: -10 }
    ]
  };

  if (JSON.stringify(resultado) !== JSON.stringify(esperado)) {
    throw new Error("Apuração inesperada: " + JSON.stringify(resultado));
  }

  const configurado = calcularWODuploSemifinalAAAEMS_(
    dados, [12, 9, 6, 5, 4, 3, 2, 1], 8
  );
  if (
    configurado.colocacoes[0].pontos !== 12 ||
    configurado.colocacoes[1].pontos !== 6 ||
    configurado.rateios.some(linha => linha.pontos !== 2) ||
    configurado.penalidades.some(linha => linha.pontos !== -8)
  ) {
    throw new Error("Pontuação configurada não respeitada: " + JSON.stringify(configurado));
  }

  Logger.log("OK — W.O. duplo na semifinal: 1º, 3º, rateio de 6º e 8º e dois descontos.");
  Logger.log("OK — W.O. duplo na semifinal respeita os pontos e o desconto configurados.");
}

function testarApuracaoWODuploSemifinalAAAEMS() {
  function jogo(codigo, fase, a, b, vencedora, eliminada, tipo, estado, escolha) {
    return [
      codigo, fase, "", a, b, a, b, vencedora, eliminada,
      vencedora, eliminada, tipo, estado, escolha
    ];
  }

  const nomes = ["ATL-001", "ATL-011", "ATL-009", "ATL-008", "ATL-014", "ATL-004"];
  const [campea, terceira, eliminadaA, eliminadaB, rateioA, rateioB] = nomes;
  const normal = "VITÓRIA NORMAL";
  const concluido = "CONCLUÍDO";
  const jogos = [
    jogo("J11", "Quartas", eliminadaA, rateioA, eliminadaA, rateioA, normal, concluido, "A venceu"),
    jogo("J12", "Quartas", eliminadaB, rateioB, eliminadaB, rateioB, normal, concluido, "A venceu"),
    jogo("J13", "Semifinal", campea, terceira, campea, terceira, normal, concluido, "A venceu"),
    jogo("J14", "Semifinal", eliminadaA, eliminadaB, "", "", "W.O. DUPLO", concluido, "W.O. duplo"),
    jogo("J15", "Final", campea, "", campea, "", "FINAL DISPENSADA POR W.O. DUPLO", concluido, "")
  ];

  let confirmado = false;
  const faixas = {
    "Cenário Atual": { K5: { getValue: () => confirmado } },
    "Futebol de Campo": { "AA5:AN20": { getDisplayValues: () => jogos } },
    "Configurações": {
      "Q7:Q15": { getValues: () => [10, 7, 5, 4, 3, 2, 0, 0, 10].map(p => [p]) }
    }
  };
  const planilha = {
    getSheetByName: nome => ({ getRange: faixa => faixas[nome][faixa] })
  };

  if (obterApuracaoOficialFutebolAAAEMS_(planilha).estado !== "Aguardando confirmação oficial") {
    throw new Error("A apuração oficial deve aguardar confirmação.");
  }

  const modalidade = "Futebol de Campo";
  const projecao = obterProjecaoColetivoComWOAAAEMS_(planilha, modalidade);
  confirmado = true;
  const oficial = obterApuracaoOficialFutebolAAAEMS_(planilha);
  if (
    projecao.estado !== "Final registrada" || projecao.cenarios.length !== 1 ||
    oficial.estado !== "Apuração oficial" || oficial.idCampea !== campea ||
    JSON.stringify(projecao.cenarios[0]) !== JSON.stringify({
      idCampea: campea, colocacoes: oficial.colocacoes,
      rateios: oficial.rateios, penalidades: oficial.penalidades
    })
  ) throw new Error("A apuração oficial e a projeção divergiram.");

  const resultado = cruzarCenariosTorneioAAAEMS_(
    nomes.map(id => ({ id, nome: id })), [{ nome: modalidade, cenarios: projecao.cenarios }], campea
  );
  const esperado = [10, 5, -10, -10, 1, 1];
  if (resultado.combinacoes !== 1 || resultado.melhor.de !== 1 ||
    nomes.some((id, i) => resultado.melhor.geral.find(linha => linha.id === id)?.pontos !== esperado[i])) {
    throw new Error("Classificação projetada incorreta: " + JSON.stringify(resultado));
  }
  Logger.log("OK — final dispensada: apuração oficial e uma combinação com os mesmos pontos.");

  jogos[2] = jogo("J13", "Semifinal", campea, terceira, "", "", "", "PENDENTE", "");
  jogos[4] = jogo("J15", "Final", "", "", "", "", "", "PENDENTE", "");
  const pendente = obterProjecaoColetivoComWOAAAEMS_(planilha, modalidade);
  if (pendente.estado !== "Aguardando o resultado da outra semifinal" || pendente.cenarios.length) {
    throw new Error("A final dispensada ainda depende da outra semifinal.");
  }
  Logger.log("OK — com a outra semifinal pendente, a apuração da final dispensada fica em espera.");
}

function obterApuracaoJudoAAAEMS_(planilha, modalidade, confirmacao) {
  const pendente = estado => ({ estado, colocacoes: [] });
  if (!confirmacao || planilha.getSheetByName("Cenário Atual").getRange(confirmacao).getValue() !== true) {
    return pendente("Aguardando confirmação oficial");
  }
  const aba = planilha.getSheetByName(modalidade);
  if (!aba) return pendente("Aba da modalidade ainda não preparada");
  const ultimaLinha = aba.getLastRow();
  if (ultimaLinha < 5) return pendente("Aguardando resultados por categoria");

  const atleticas = new Map(Object.entries(obterAtleticasChaveAAAEMS(planilha)));
  const resultados = [];
  for (const [categoria, nome, , , colocacao] of aba.getRange(5, 1, ultimaLinha - 4, 5).getValues()) {
    if (categoria === "" && nome === "" && colocacao === "") continue;
    const id = atleticas.get(String(nome).trim());
    if (!String(categoria).trim() || !id || !Number.isInteger(colocacao) || colocacao < 1) {
      return pendente("Confira a categoria, a atlética e a colocação em cada linha do Judô");
    }
    resultados.push({ categoria: String(categoria).trim().toLowerCase(), id, colocacao });
  }
  if (!resultados.length) return pendente("Aguardando resultados por categoria");

  const pontosGerais = planilha.getSheetByName("Configurações")
    .getRange("Q7:Q12").getValues().flat();
  try {
    const colocacoes = calcularClassificacaoJudoAAAEMS_(resultados, [10, 7, 5, 4, 3, 2], pontosGerais)
      .filter(linha => linha.colocacao <= 6);
    return { estado: "Apuração oficial", colocacoes };
  } catch (erro) {
    return pendente(erro.message);
  }
}

function obterProjecaoJudoAAAEMS_(apuracao) {
  if (apuracao.estado !== "Apuração oficial") return { estado: apuracao.estado, cenarios: [] };
  const campeas = apuracao.colocacoes.filter(linha => linha.colocacao === 1);
  return {
    estado: "Classificação registrada",
    cenarios: [{
      idCampea: campeas.length === 1 ? campeas[0].id : null,
      colocacoes: apuracao.colocacoes,
      posicoesCompartilhadas: true
    }]
  };
}

function calcularClassificacaoJudoAAAEMS_(resultados, pontosCategoria, pontosGerais) {
  for (const tabela of [pontosCategoria, pontosGerais]) {
    if (tabela.length < 6 || tabela.slice(0, 6).some(pontos =>
      !Number.isFinite(pontos) || pontos < 0
    )) throw new Error("Confira os pontos do 1º ao 6º lugar no Judô.");
  }

  const categorias = new Map();
  const porAtletica = new Map();
  for (const { categoria, id, colocacao } of resultados) {
    if (!categoria || !id || !Number.isInteger(colocacao) || colocacao < 1) {
      throw new Error("Confira a categoria, a atlética e a colocação no Judô.");
    }
    if (!categorias.has(categoria)) categorias.set(categoria, { ids: new Set(), vagas: new Set() });
    const { ids, vagas } = categorias.get(categoria);
    if (ids.has(id) || vagas.has(colocacao)) {
      throw new Error("Atlética ou colocação repetida na categoria " + categoria + ".");
    }
    ids.add(id);
    vagas.add(colocacao);

    if (!porAtletica.has(id)) porAtletica.set(id, { id, pontosCategorias: 0, medalhas: [0, 0, 0, 0, 0, 0] });
    const total = porAtletica.get(id);
    if (colocacao <= 6) {
      total.pontosCategorias += pontosCategoria[colocacao - 1];
      total.medalhas[colocacao - 1]++;
    }
  }

  function comparar(a, b) {
    const diferenca = b.pontosCategorias - a.pontosCategorias;
    if (diferenca) return diferenca;
    for (let i = 0; i < a.medalhas.length; i++) {
      if (a.medalhas[i] !== b.medalhas[i]) return b.medalhas[i] - a.medalhas[i];
    }
    return 0;
  }

  const ordem = [...porAtletica.values()].sort(comparar);
  const classificacao = [];
  for (let inicio = 0; inicio < ordem.length;) {
    let fim = inicio + 1;
    while (fim < ordem.length && comparar(ordem[inicio], ordem[fim]) === 0) fim++;
    const pontos = pontosGerais.slice(inicio, Math.min(fim, 6))
      .reduce((total, valor) => total + valor, 0) / (fim - inicio);

    for (let i = inicio; i < fim; i++) {
      const { id, pontosCategorias } = ordem[i];
      classificacao.push({ id, pontosCategorias, colocacao: inicio + 1, pontos });
    }
    inicio = fim;
  }

  return classificacao;
}

function testarClassificacaoJudoAAAEMS() {
  const pontos = [10, 7, 5, 4, 3, 2];
  const resultados = [
    ["Leve", "A", 1], ["Leve", "B", 2], ["Leve", "C", 3],
    ["Absoluto", "B", 1], ["Absoluto", "A", 2], ["Absoluto", "D", 3]
  ].map(([categoria, id, colocacao]) => ({ categoria, id, colocacao }));
  const empatadas = calcularClassificacaoJudoAAAEMS_(resultados, pontos, pontos);
  const esperado = ["A:17:1:8.5", "B:17:1:8.5", "C:5:3:4.5", "D:5:3:4.5"];
  const recebido = empatadas.map(item =>
    [item.id, item.pontosCategorias, item.colocacao, item.pontos].join(":"));
  if (recebido.join(",") !== esperado.join(",")) {
    throw new Error("Rateio incorreto no Judô: " + recebido.join(","));
  }

  const desempate = calcularClassificacaoJudoAAAEMS_([
    { categoria: "Leve", id: "A", colocacao: 2 },
    { categoria: "Absoluto", id: "A", colocacao: 5 },
    { categoria: "Absoluto", id: "B", colocacao: 1 }
  ], pontos, pontos);
  if (desempate[0].id !== "B" || desempate[0].pontos !== 10 || desempate[1].pontos !== 7) {
    throw new Error("O maior número de primeiros lugares deve desempatar o Judô.");
  }
  Logger.log("OK — Judô: soma por categoria, desempate por colocações e rateio em empate residual.");
}

function testarDesempateConfrontoDiretoAAAEMS() {
  const atleticas = ["A", "B", "C"].map(id => ({ id, nome: id }));
  const modalidade = (nome, primeira, segunda, confrontosDiretos) => ({
    nome,
    cenarios: [{
      colocacoes: [
        { id: primeira, colocacao: 1, pontos: 10 },
        { id: segunda, colocacao: 2, pontos: 7 }
      ],
      confrontosDiretos
    }]
  });
  const vitoria = (idVencedora, idEliminada, tipo = "VITÓRIA NORMAL") => ({
    idVencedora, idEliminada, tipo
  });
  const futebol = modalidade("Futebol", "A", "B", [vitoria("A", "B")]);
  const futsal = modalidade("Futsal", "B", "A", []);
  const volei = {
    nome: "Vôlei",
    cenarios: [{ colocacoes: [], confrontosDiretos: [vitoria("B", "A"), vitoria("C", "A")] }]
  };
  function conferir(modalidades, de, ate, campea) {
    const { melhor, pior } = cruzarCenariosTorneioAAAEMS_(atleticas, modalidades, "B");
    if (melhor.de !== de || pior.ate !== ate ||
      (campea && melhor.geral[0].id !== campea)) {
      throw new Error("Desempate incorreto: " + JSON.stringify({ melhor, pior }));
    }
  }

  conferir([futebol, futsal], 2, 2, "A");
  conferir([futebol, modalidade("Futsal", "B", "A", [vitoria("B", "A")]), volei], 1, 1, "B");
  conferir([futebol, futsal, volei], 1, 2);
  conferir([modalidade("Futebol", "A", "B", [vitoria("A", "B", "W.O.")]), futsal], 1, 2);
  conferir([futebol, modalidade("Futsal", "B", "A", undefined)], 1, 2);
  Logger.log("OK — confronto direto decide o título entre duas atléticas quando os dados são suficientes.");
}
