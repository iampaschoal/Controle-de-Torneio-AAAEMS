
    const primary = "ATL-001";
    const byId = id => document.getElementById(id);
    const escape = value => String(value ?? "").replace(/[&<>"']/g, char => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"})[char]);
    const isLive = Boolean(window.google?.script?.run);
    const selections = {best: primary, worst: primary};
    let data = JSON.parse(byId("snapshot").textContent);
    let page = "current", group = "Todas", sport = "";
    let editandoChave = false;
    let jogoEmEdicaoMobile = "";
    let competicaoCenario = "geral";
    let salvandoResultado = false;

    function table(headers, rows, className = "") {
      return '<div class="scroll" tabindex="0"><table class="' + className + '"><thead><tr>' + headers.map(x => '<th scope="col">' + escape(x) + '</th>').join("") +
        '</tr></thead><tbody>' + rows.map(({cells, focus}) => '<tr class="' + (focus ? 'focus' : '') + '">' + cells.map(x => '<td>' + escape(x === "" || x == null ? "—" : x) + '</td>').join("") + '</tr>').join("") + '</tbody></table></div>';
    }

    function currentView() {
      const pontosPorAtletica = data.pontosOficiaisPorAtletica ?? {};
      const oficial = data.classificacaoOficial;
      const temApuracao = oficial
        ? oficial.length > 0
        : Object.keys(pontosPorAtletica).length > 0;
      const classificacao = oficial?.length ? oficial : data.teams.map(atletica => ({
        id: atletica.id,
        nome: atletica.name,
        pontos: pontosPorAtletica[atletica.id] ?? 0
      })).sort((a, b) => b.pontos - a.pontos || a.nome.localeCompare(b.nome, "pt-BR"));

      let posicao = 0;
      const linhas = classificacao.map((atletica, indice) => {
        if (indice === 0 || atletica.pontos !== classificacao[indice - 1].pontos) {
          posicao = indice + 1;
        }
        return {
          cells: [
            temApuracao ? (atletica.posicao ?? posicao) + "º" : "—",
            atletica.nome,
            temApuracao ? atletica.pontos : "—"
          ],
          focus: atletica.id === primary
        };
      });

      const medAlfenas = linhas.find(linha => linha.focus);
      const stats = [
        [medAlfenas?.cells[2] ?? "—", "Pontos da Med Alfenas"],
        [medAlfenas?.cells[0] ?? "—", "Posição atual"],
        [data.teams.length, "Atléticas ativas"]
      ];
      const mensagem = temApuracao
        ? "Pontuação oficial das modalidades já confirmadas."
        : "A classificação aparece após a primeira confirmação de resultados oficiais.";

      const indicadores = byId("indicadores-cenario");
      indicadores.innerHTML = stats.map(([valor, rotulo]) =>
        '<div class="stat"><strong>' + escape(valor) +
        '</strong><span>' + escape(rotulo) + '</span></div>'
      ).join("");
      indicadores.hidden = false;

      return '<section class="panel"><h2>Classificação geral</h2>' +
        '<p class="status-message muted"' + (temApuracao ? '' : ' data-tone="warning"') + '>' + escape(mensagem) + '</p>' +
        table(["Posição", "Atlética", "Pontos oficiais"], linhas, "ranking-table") + '</section>';
    }

    function modalidadeProjetadaView(mode, teamId, chave, nome) {
      const futebol = data.projecoes?.[chave];
      if (!futebol) return "";

      const titulo = '<section class="panel projection-panel"><h2>' + escape(nome) + '</h2>';

      if (!futebol.cenarios.length) {
        return titulo + '<p class="muted">' + escape(futebol.estado) + '</p></section>';
      }

      const pontosDaAtletica = cenario =>
        cenario.colocacoes.find(linha => linha.id === teamId)?.pontos ?? 0;

      const ordenados = [...futebol.cenarios].sort((a, b) =>
        mode === "best"
          ? pontosDaAtletica(b) - pontosDaAtletica(a)
          : pontosDaAtletica(a) - pontosDaAtletica(b)
      );
      const cenario = ordenados[0];
      const nomes = new Map(data.teams.map(atletica => [atletica.id, atletica.name]));
      const campea = nomes.get(cenario.idCampea) || cenario.idCampea;
      const descricao = futebol.estado === "Classificação registrada"
        ? "Classificação confirmada"
        : futebol.estado === "Final registrada"
          ? "Vencedora registrada: " + campea
          : "Desfecho simulado: " + campea + " vence a final";

      const linhas = cenario.colocacoes.map(linha => ({
        cells: [linha.colocacao + "º", nomes.get(linha.id) || linha.id, linha.pontos],
        focus: linha.id === teamId
      }));

      return titulo +
        '<p class="muted">' + escape(descricao) + '</p>' +
        table(["Colocação na modalidade", "Atlética", "Pontos"], linhas) +
        '</section>';
    }

    const projecoesGeraisPorDados = new WeakMap();

function classificacaoProjetadaGeralView(mode, teamId) {
  const titulo = mode === "best"
    ? "Melhor classificação geral projetada"
    : "Pior classificação geral projetada";

  const inicio = '<section class="panel projection-panel"><h2>' + titulo + '</h2>';
  const mensagem = (texto, tom = "") =>
    '<p class="muted status-message" role="status" data-tone="' +
    escape(tom) + '">' + escape(texto) + '</p>';

  if (!isLive || !data.updatedAt) {
    return inicio + mensagem("Aguardando dados da planilha.") + '</section>';
  }

  const dadosDaConsulta = data;
  let porAtletica = projecoesGeraisPorDados.get(dadosDaConsulta);
  if (!porAtletica) {
    porAtletica = new Map();
    projecoesGeraisPorDados.set(dadosDaConsulta, porAtletica);
  }

  let consulta = porAtletica.get(teamId);
  if (!consulta) {
    consulta = { estado: "carregando" };
    porAtletica.set(teamId, consulta);

    AAAEMSApi.consultarProjecaoGeral(teamId)
      .then(resultado => {
        consulta.estado = "concluida";
        consulta.resultado = resultado;
      })
      .catch(erro => {
        consulta.estado = "erro";
        consulta.mensagem = erro?.message || String(erro);
      })
      .finally(() => {
        const exibindoConsulta =
          data === dadosDaConsulta &&
          (page === "best" || page === "worst") &&
          competicaoCenario === "geral" &&
          (selections[page] || primary) === teamId;

        if (exibindoConsulta) render();
      });
  }

  if (consulta.estado === "carregando") {
    return inicio + mensagem("Calculando a projeção geral…", "loading") + '</section>';
  }

  if (consulta.estado === "erro") {
    return inicio +
      mensagem("Falha ao calcular a projeção geral. " + consulta.mensagem, "error") +
      mensagem("Use Atualizar dados para tentar novamente.") +
      '</section>';
  }

  const resultado = consulta.resultado;
  if (resultado.estado !== "Calculada") {
    const detalhe = resultado.combinacoesPrevistas
      ? " · " + resultado.combinacoesPrevistas + " combinações previstas"
      : "";
    return inicio + mensagem(resultado.estado + detalhe) + '</section>';
  }

  const extremo = mode === "best" ? resultado.melhor : resultado.pior;
  const posicao = extremo.de === extremo.ate
    ? extremo.de + "º"
    : extremo.de + "º a " + extremo.ate + "º";

  const { incluidas, faltantes } = resultado.cobertura;
  const cobertura = incluidas.length + " de " +
    (incluidas.length + faltantes.length) + " modalidades na projeção";
  const resumo = (faltantes.length ? "Projeção parcial · " : "") +
    cobertura + " · " + resultado.combinacoes + " combinações";

  const linhas = extremo.geral.map(atletica => ({
    cells: [atletica.nome, atletica.pontos],
    focus: atletica.id === teamId
  }));

  return inicio +
    '<div class="projection-metrics">' +
    '<div class="stat"><strong>' + escape(posicao) + '</strong><span>Posição projetada</span></div>' +
    '<div class="stat"><strong>' + escape(extremo.pontosReferencia) + '</strong><span>Pontos projetados</span></div>' +
    '</div>' +
    '<p class="status-message projection-meta"' + (faltantes.length ? ' data-tone="warning"' : '') + '>' + escape(resumo) + '</p>' +
    (extremo.de !== extremo.ate
      ? mensagem("A posição dentro da faixa depende do desempate.")
      : '') +
    table(["Atlética", "Pontos projetados"], linhas, "ranking-table") +
    '</section>';
}

    function jogosDaProjecaoView(team) {
      const involved = data.sports.filter(s => s.games.some(g => g.aId === team || g.bId === team));
      return '<details id="jogos-projecao"><summary>Jogos registrados da atlética</summary>' +
        (involved.length ? table(["Modalidade", "Jogos registrados"], involved.map(s => ({cells: [s.name, s.games.filter(g => g.aId === team || g.bId === team).map(g => g.code + " · " + g.phase).join(", ")]}))) : '<p class="muted">Nenhum confronto com essa atlética na base disponível.</p>') +
        '</details>';
    }

    function numeroJogo(jogo) {
      const codigo = /^J(\d+)$/.exec(jogo.code);
      return codigo ? Number(codigo[1]) : jogo.code;
    }

    function rotuloJogo(jogo) {
      return jogo.phase + " - Jogo " + numeroJogo(jogo);
    }

    function bracketCard(game, top, connector, hasFeeder, permiteWO) {
      const focus = game.aId === primary || game.bId === primary;
      const rotulosDeResultado = {
        "BYE": "BYE",
        "W.O.": "W.O.",
        "W.O. DUPLO": "W.O. duplo",
        "FINAL DISPENSADA POR W.O. DUPLO": "Final dispensada"
      };
      const status = game.state === "CONCLUÍDO"
        ? rotulosDeResultado[game.type] ?? "Concluído"
        : (game.state || "Pendente").toLocaleLowerCase("pt-BR");
      const editable = isLive && editandoChave && game.aId && game.bId &&
        game.aId !== game.bId && game.state !== "ERRO" &&
        typeof game.result === "string";

      const nameRow = (lado, nome, editar = editable) => {
        const vencedora = nome && nome === game.winner;
        const resultado = lado + " venceu";
        const radio = editar
          ? '<input type="radio" name="resultado" value="' + resultado + '"' +
            ' aria-label="Vitória de ' + escape(nome || lado) + '"' +
            (game.result === resultado ? ' checked' : '') + '>'
          : '';
        const tag = editar ? "label" : "div";
        return '<' + tag + ' class="match-team' + (vencedora ? ' is-winner' : '') + '">' +
          '<small>' + lado + '</small><span>' + escape(nome || "A definir") + '</span>' +
          (vencedora && !editar ? '<span class="winner-mark" role="img" aria-label="Vencedora">✓</span>' : '') +
          radio + '</' + tag + '>';
      };

      const equipes = nameRow("A", game.a) + nameRow("B", game.b);
      let seletorWO = '';
      if (permiteWO) {
        const opcoes = ["A venceu por W.O.", "B venceu por W.O."];
        if (game.phase === "Semifinal" || game.phase === "Final") opcoes.push("W.O. duplo");
        seletorWO = '<div class="match-result-wo"><select name="resultadoWO" aria-label="' +
          escape("W.O. de " + rotuloJogo(game)) + '">' +
          '<option value="">Registrar W.O.</option>' +
          opcoes.map(opcao => '<option' + (game.result === opcao ? ' selected' : '') +
            '>' + escape(opcao) + '</option>').join("") + '</select></div>';
        if (game.state === "CONCLUÍDO" || game.result) {
          seletorWO = '<details class="match-result-edit"><summary>Opções de W.O.</summary>' +
            seletorWO + '</details>';
        }
      }
      const editor = editable
        ? '<form class="match-result match-result-inline" data-result-game="' +
        escape(game.code) + '">' + equipes + seletorWO +
        '<div class="match-result-actions" hidden>' +
        '<button type="submit">Confirmar resultado</button>' +
        '</div></form>'
        : equipes;
      const editarVagas = isLive && editandoChave && game.inicial === true
        ? '<button type="button" data-editar-vagas="' + escape(game.code) + '">Editar atléticas</button>'
        : '';
      const podeEditar = editable || editarVagas;
      const aberto = podeEditar && jogoEmEdicaoMobile === game.code;
      const botaoMobile = podeEditar ? '<button class="match-mobile-edit" type="button" data-editar-jogo-mobile="' +
        escape(game.code) + '" aria-expanded="' + Boolean(aberto) + '" aria-label="' +
        escape((aberto ? "Fechar edição de " : "Editar ") + rotuloJogo(game)) + '">' +
        (aberto ? 'Fechar' : 'Editar') + '</button>' : '';
      const position = top == null ? "" : '--top:calc(' + top + ' * var(--match-step));';
      const link = connector == null ? "" : '--connector-height:calc(' + Math.abs(connector) +
        ' * var(--match-step));--connector-top:' + (connector < 0 ? 'calc(50% - var(--connector-height))' : '50%') + ';';
      return '<article class="match' + (aberto ? ' match-edit-open' : '') + (focus ? ' is-focus' : '') + (connector != null ? ' is-linked' : '') + (hasFeeder ? ' has-feeder' : '') + '" style="' + position + link + '">' +
        (hasFeeder ? '<span class="match-in" aria-hidden="true"></span>' : '') +
        '<header class="match-head"><strong>Jogo ' + escape(numeroJogo(game)) + '</strong><span>' + escape(status) + '</span></header>' +
        (editable ? '<div class="match-mobile-preview">' + nameRow("A", game.a, false) + nameRow("B", game.b, false) + '</div>' : '') +
        editor + editarVagas + botaoMobile + '</article>';
    }

    function bracketView(games, permiteWO) {
      const phaseOrder = ["Oitavas", "Quartas", "Semifinal", "Final"];
      const rounds = phaseOrder.map(name => ({name, games: games.filter(g => g.phase === name).sort((a, b) => a.code.localeCompare(b.code, "pt-BR", {numeric: true}))})).filter(r => r.games.length);
      const featured = Math.max(1, ...rounds.map(r => Math.ceil(r.games.length / 2)));
      const extra = games.filter(g => !phaseOrder.includes(g.phase));
      const fasesExtras = [...new Set(extra.map(game => game.phase || "Outros jogos"))];
      const laterais = rounds.filter(round => round.name !== "Final");
      const final = rounds.find(round => round.name === "Final");
      const metade = (round, direita) => {
        const meio = Math.ceil(round.games.length / 2);
        return { ...round, games: direita ? round.games.slice(meio) : round.games.slice(0, meio), direita };
      };
      const esquerda = laterais.map(round => metade(round, false));
      const direita = laterais.map(round => metade(round, true));
      const colunas = [...esquerda, ...(final ? [final] : []), ...direita.slice().reverse()];
      const center = (index, count) => (index + .5) * featured / count;
      const conectam = (origem, destino) => origem && destino &&
        phaseOrder.indexOf(destino.name) === phaseOrder.indexOf(origem.name) + 1 &&
        origem.games.length === (destino.name === "Final" ? 1 : 2 * destino.games.length) &&
        destino.games.length > 0;
      return (colunas.length ?
        '<div class="bracket-scroll" role="region" aria-label="Chaveamento" tabindex="0" data-bracket-sport="' +
        escape(sport) + '"><div class="bracket' + (isLive && editandoChave ? ' bracket-editing' : '') +
        '" style="--rounds:' + colunas.length + ';--match-rows:' + featured + '">' + colunas.map((round, i) => {
        const isFinal = round === final;
        const passo = round.direita ? -1 : 1;
        const next = isFinal ? null : colunas[i + passo];
        const previous = colunas[i - passo];
        const connects = conectam(round, next);
        const hasFeeder = conectam(previous, round);
        const classes = (round.direita ? ' round-right' : '') + (isFinal ? ' round-final' : '') +
          (isFinal && conectam(colunas[i + 1], round) ? ' has-right-finalist' : '');
        return '<section class="round' + classes + '"><h3>' + escape(round.name) + '</h3><div class="round-body">' + round.games.map((game, index) => {
          const y = center(index, round.games.length);
          return bracketCard(game, y, connects ? center(Math.floor(index / 2), next.games.length) - y : null, hasFeeder, permiteWO);
        }).join("") + '</div></section>';
      }).join("") + '</div></div>' : '') + fasesExtras.map(fase =>
        '<section class="bracket-extra"><h3>' + escape(fase) + '</h3>' +
        extra.filter(game => (game.phase || "Outros jogos") === fase)
          .map(game => bracketCard(game, null, null, false, permiteWO)).join("") + '</section>').join("");
    }

    function sportsView() {
      const items = data.sports.filter(s => group === "Todas" || s.group === group);
      const selected = items.find(s => s.name === sport) || items[0];
      if (sport !== selected?.name) jogoEmEdicaoMobile = "";
      sport = selected?.name || "";
      byId("filtros-modalidades").innerHTML =
        '<div class="scenario-filter"><label for="grupo-modalidade">Grupo</label><select id="grupo-modalidade">' +
        AAAEMSApi.gruposModalidade.map(({ chave, rotulo }) =>
          '<option value="' + escape(chave) + '"' + (chave === group ? ' selected' : '') +
          '>' + escape(rotulo) + '</option>').join("") + '</select></div>' +
        '<div class="scenario-filter"><label for="modalidade">Modalidade</label><select id="modalidade"' +
        (items.length ? '>' : ' disabled><option>Nenhuma modalidade</option>') +
        items.map(s => '<option value="' + escape(s.name) + '"' + (s.name === sport ? ' selected' : '') +
          '>' + escape(s.name) + '</option>').join("") + '</select></div>';

      if (!selected) return '<p class="muted">Nenhuma modalidade ativa neste grupo.</p>';

      return '<section class="panel"><div class="sport-heading"><h2>' + escape(selected.name) + '</h2>' + (data.sheetUrl && selected.sheet != null ? '<a href="' + escape(data.sheetUrl) + '#gid=' + encodeURIComponent(selected.sheet) + '" target="_blank" rel="noopener">Abrir na planilha</a>' : '') + '</div>' +
          (isLive && selected.games.length
            ? '<div class="bracket-tools"><button id="alternar-edicao-chave" type="button" aria-pressed="' +
            editandoChave + '">' +
            (editandoChave ? "Voltar à visualização" : "Editar jogos") +
            '</button></div>'
            : '') +
          (selected.games.length ? bracketView(selected.games, selected.permiteWO === true) : '<p class="muted">Sem chaveamento disponível no painel.</p>') + '</section>';
    }

    function settingsView() {
      const regra = data.regulamento;

      if (!regra) {
        return '<section class="panel"><h2>Regulamento</h2>' +
          '<p>Abra o painel pelo Apps Script para consultar a tabela.</p></section>';
      }

      const linhas = regra.pontosPorColocacao.map((pontos, i) => ({
        cells: [(i + 1) + "º lugar", pontos]
      }));
      linhas.push({cells: ["Desconto por W.O.", regra.descontoWO]});

      return '<section class="panel"><h2>' +
        escape(regra.nome || "Regulamento") +
        '</h2>' + table(["Colocação ou desconto", "Pontos"], linhas) +
        '</section>';
    }

    function torneioView() {
      const torneio = data.torneio;
      if (!torneio) return "";

      const geral = torneio.terceiroLugarGeral;
      const excecoes = [...(torneio.coletivos || []), ...(torneio.individuais || [])]
        .filter(m =>
          m.ativa !== false &&
          m.nome !== "Xadrez" &&
          (!m.formato || m.formato === "Chaveamento") &&
          ["Sim", "Não"].includes(m.terceiroLugar) &&
          m.terceiroLugar !== geral
        ).length;

      const resumo = geral === "Não"
        ? (excecoes
          ? "O padrão do torneio é não ter jogos de terceiro lugar, com exceções por modalidade."
          : "Este torneio está configurado para não ter jogos de terceiro lugar.")
        : geral === "Sim"
          ? (excecoes
            ? "O padrão do torneio é ter jogos de terceiro lugar, com exceções por modalidade."
            : "Este torneio está configurado para ter jogos de terceiro lugar.")
          : "O padrão de disputa de terceiro lugar ainda está a definir.";
      const opcoes = (atual, valores) => valores.map(([valor, rotulo]) =>
        '<option value="' + escape(valor) + '"' +
        (atual === valor ? ' selected' : '') + '>' +
        escape(rotulo) + '</option>'
      ).join("");

      function tabelaModalidades(id, modalidades, ocultar) {
        const linhas = modalidades.map(modalidade => {
          const formato = modalidade.formato || "Chaveamento";
          const usaChave = formato === "Chaveamento";
          const revisarFormato = modalidade.nome === "Xadrez";

          const seletor = usaChave && !revisarFormato
            ? '<select data-modalidade="' + escape(modalidade.nome) + '"' +
            ' aria-label="Terceiro lugar em ' + escape(modalidade.nome) + '">' +
            opcoes(modalidade.terceiroLugar, [
              ["", "A definir"], ["Padrão", "Seguir o torneio"],
              ["Sim", "Sim"], ["Não", "Não"]
            ]) + '</select>'
            : (revisarFormato ? "Revisar formato" : "Não se aplica");


          return '<tr><td>' + escape(modalidade.nome) + '</td><td>' +
            escape(formato) + '</td><td>' + seletor + '</td></tr>';
        }).join("");

        return '<div id="' + id + '" class="scroll" tabindex="0"' +
          (ocultar ? ' hidden' : '') + '><table><thead><tr>' +
          '<th scope="col">Modalidade</th><th scope="col">Formato</th>' +
          '<th scope="col">Opção</th>' +
          '</tr></thead><tbody>' + linhas + '</tbody></table></div>';
      }

      return '<section class="panel"><h2>Configurador de torneio</h2>' +
        '<p class="muted">' + escape(resumo) + '</p>' +
        '<p class="selector"><label for="grupo-torneio">Exibir modalidades</label>' +
        '<select id="grupo-torneio"><option value="coletivos">Coletivos</option>' +
        '<option value="individuais">Individuais</option></select></p>' +
        '<form id="form-torneio">' +
        '<p class="selector"><label for="terceiro-geral">Disputa de terceiro lugar</label>' +
        '<select id="terceiro-geral">' +
        opcoes(geral, [["", "A definir"], ["Sim", "Sim"], ["Não", "Não"]]) +
        '</select></p>' +
        tabelaModalidades("torneio-coletivos", torneio.coletivos || [], false) +
        tabelaModalidades("torneio-individuais", torneio.individuais || [], true) +
        '<p><label><input type="checkbox" name="confirmar" required> ' +
        'Confirmo que desativar a disputa remove o jogo de terceiro lugar pendente das chaves afetadas.</label></p>' +
        '<p id="mensagem-torneio" role="status"></p>' +
        '<p><button type="submit"' + (isLive ? '' : ' disabled') +
        '>Salvar configuração</button></p></form></section>';
    }

    function coberturaCenariosView() {
      const cobertura = data.coberturaCenarios;
      if (!cobertura) return "";

      const {incluidas, faltantes} = cobertura;
      const total = incluidas.length + faltantes.length;

      const linhas = [
        ...incluidas.map(item => ({
          cells: [item.nome, "Incluída", item.estado]
        })),
        ...faltantes.map(item => ({
          cells: [item.nome, "Pendente", item.motivo]
        }))
      ];

      return '<details id="cobertura-projecao"><summary>' + incluidas.length + ' de ' + total +
        ' modalidades na projeção' + (faltantes.length ? ' · cobertura parcial' : '') + '</summary>' +
        (faltantes.length
          ? '<p class="muted">Cobertura parcial. As modalidades pendentes ainda podem mudar a classificação geral.</p>'
          : '') +
        table(["Modalidade", "Situação", "Detalhe"], linhas) +
        '</details>';
    }

function cenarioComFiltroView(mode, teamId) {
const competicoes = AAAEMSApi.competicoesCenario.filter(competicao =>
  competicao.chave === "geral" || data.sports.some(modalidade => modalidade.name === competicao.nome)
);
const { chave, nome } = competicoes.find(item => item.chave === competicaoCenario)
  ?? competicoes[0];
competicaoCenario = chave;

byId("filtro-cenario").innerHTML =
  '<label for="competicao-cenario">Competição</label>' +
  '<select id="competicao-cenario">' +
  competicoes.map(competicao =>
    '<option value="' + escape(competicao.chave) + '"' +
    (competicao.chave === chave ? ' selected' : '') + '>' +
    escape(competicao.rotulo) + '</option>'
  ).join("") +
  '</select>';


      if (chave === "geral") {
        return mode === "current"
          ? currentView()
          : classificacaoProjetadaGeralView(mode, teamId) +
            '<section class="panel projection-panel"><h2>Detalhes da projeção</h2>' +
            coberturaCenariosView() + jogosDaProjecaoView(teamId) + '</section>';
      }

      if (mode === "current") {
        const apuracao = data.apuracoesOficiais?.[chave];

if (apuracao) {
  const nomes = new Map(data.teams.map(atletica => [atletica.id, atletica.name]));
  const nomeDaAtletica = id => nomes.get(id) || id;

  const colocacoes = apuracao.colocacoes.map(({ colocacao, id, pontos }) => ({
    cells: [colocacao + "º", nomeDaAtletica(id), pontos],
    focus: id === teamId
  }));

  const ajustes = [
    ...(apuracao.rateios ?? []).map(linha => ({ ...linha, tipo: "Rateio" })),
    ...(apuracao.penalidades ?? []).map(linha => ({ ...linha, tipo: "Desconto por W.O." }))
  ].map(({ id, pontos, tipo }) => ({
    cells: [nomeDaAtletica(id), tipo, pontos],
    focus: id === teamId
  }));

  return '<section class="panel"><h2>' + escape(nome) + '</h2>' +
    '<p class="muted">' + escape(apuracao.estado) + '</p>' +
    (colocacoes.length
      ? table(["Colocação na modalidade", "Atlética", "Pontos oficiais"], colocacoes, "ranking-table")
      : '') +
    (ajustes.length
      ? table(["Atlética", "Ajuste", "Pontos"], ajustes)
      : '') +
    '</section>';
}
        const final = data.sports.find(item => item.name === nome)
          ?.games.find(jogo => jogo.phase === "Final");

        const estado = final?.state === "CONCLUÍDO"
          ? "Final registrada. A apuração oficial da modalidade ainda não está disponível nesta tela."
          : final?.a && final?.b
            ? "Final pendente: " + final.a + " × " + final.b
            : "Aguardando a definição das finalistas.";

        return '<section class="panel"><h2>' + escape(nome) + '</h2>' +
          '<p class="muted">' + escape(estado) + '</p></section>';
      }

      return modalidadeProjetadaView(mode, teamId, chave, nome) +
        '<section class="panel projection-panel">' + jogosDaProjecaoView(teamId) + '</section>';
    }

    function render() {
      const active = document.activeElement;
      const chaveAnterior = byId("view").querySelector(".bracket-scroll");
      const posicaoChave = chaveAnterior?.scrollLeft;
      const detalhesAbertos = byId("view").querySelectorAll(".projection-panel > details[open]");
      const focus = active?.id ? "#" + active.id : active?.dataset.page ? '[data-page="' + active.dataset.page + '"]' : "";
      const linkPlanilha = byId("sheet-link");
      linkPlanilha.hidden = !data.sheetUrl;
      if (data.sheetUrl) linkPlanilha.href = data.sheetUrl;
      byId("navigation").innerHTML = AAAEMSApi.renderizarMenu(page);
      const teamId = selections[page] || primary;
      const team = data.teams.find(t => t.id === teamId)?.name || "Med Alfenas";
      byId("filtro-cenario").hidden = page === "settings" || page === "sports";
      byId("indicadores-cenario").hidden = true;
      byId("filtros-modalidades").hidden = page !== "sports";
      const filtroAtletica = byId("filtro-atletica");
      filtroAtletica.hidden = page !== "best" && page !== "worst";
      if (!filtroAtletica.hidden) {
        filtroAtletica.innerHTML = '<label for="team">Atlética de referência</label><select id="team">' +
          data.teams.map(t => '<option value="' + escape(t.id) + '"' +
            (t.id === teamId ? ' selected' : '') + '>' + escape(t.name) + '</option>').join("") + '</select>';
      }
      byId("heading").innerHTML = "<span>" + escape(team) + "</span><h1>" + escape(AAAEMSApi.rotuloPagina(page)) + "</h1><p>" + (page === "current" ? "Classificação geral do torneio" : page === "sports" ? "Confrontos e resultados por modalidade" : "Projeções com base no chaveamento") + "</p>";
      byId("view").innerHTML =
        page === "settings" ? settingsView() + torneioView() :
          page === "sports" ? sportsView() :
            cenarioComFiltroView(page, teamId);
      for (const detalhe of detalhesAbertos) byId(detalhe.id)?.setAttribute("open", "");
      const chaveAtual = byId("view").querySelector(".bracket-scroll");
      if (chaveAnterior && chaveAtual?.dataset.bracketSport === chaveAnterior.dataset.bracketSport) {
        chaveAtual.scrollLeft = posicaoChave;
      }
      if (focus && !active?.isConnected) document.querySelector(focus)?.focus();
    }

    function apresentarMensagem(elemento, texto, tom = "") {
      elemento.dataset.tone = tom;
      elemento.textContent = texto;
    }

    function setSource(message, tom = "") {
      const date = data.updatedAt ? new Date(data.updatedAt).toLocaleString("pt-BR", {timeZone: "America/Sao_Paulo", dateStyle: "short", timeStyle: "short"}) : "";
      apresentarMensagem(byId("source"), message + (date && !tom ? " · " + date + " (Brasília)" : ""), tom);
    }

    async function loadLive() {
      const botao = byId("reload");
      botao.disabled = true;
      setSource("Consultando Google Planilhas", "loading");

      try {
        data = await AAAEMSApi.consultarPainel();
        setSource("Dados da planilha");
        render();
      } catch (erro) {
        const detalhe = erro?.message || String(erro);
        setSource("Falha ao consultar a planilha: " + detalhe, "error");
      } finally {
        botao.disabled = false;
      }
    }

    const menuMobile = byId("menu-mobile");
    const navegacaoPainel = byId("navegacao-painel");
    menuMobile.addEventListener("click", () => {
      const aberto = menuMobile.getAttribute("aria-expanded") === "true";
      menuMobile.setAttribute("aria-expanded", String(!aberto));
    });
    menuMobile.closest("header").addEventListener("keydown", e => {
      if (e.key !== "Escape" || menuMobile.getAttribute("aria-expanded") !== "true") return;
      menuMobile.setAttribute("aria-expanded", "false");
      menuMobile.focus();
    });

    document.addEventListener("click", e => {
      if (menuMobile.getAttribute("aria-expanded") === "true" &&
          !menuMobile.contains(e.target) &&
          (!navegacaoPainel.contains(e.target) || e.target.closest("#sheet-link"))) {
        menuMobile.setAttribute("aria-expanded", "false");
      }
      const button = e.target.closest("button");
      if (!button) return;
      if (button.id === "alternar-edicao-chave") {
        editandoChave = !editandoChave;
        jogoEmEdicaoMobile = "";
        render();
        return;
      }
      if (button.dataset.editarJogoMobile) {
        const jogo = button.dataset.editarJogoMobile;
        jogoEmEdicaoMobile = jogoEmEdicaoMobile === jogo ? "" : jogo;
        const topo = button.closest(".match").getBoundingClientRect().top;
        render();
        const novoBotao = [...byId("view").querySelectorAll("[data-editar-jogo-mobile]")]
          .find(item => item.dataset.editarJogoMobile === jogo);
        if (novoBotao) {
          novoBotao.focus({ preventScroll: true });
          window.scrollBy(0, novoBotao.closest(".match").getBoundingClientRect().top - topo);
        }
        return;
      }
      if (button.dataset.page) {
        const fecharMenu = menuMobile.getAttribute("aria-expanded") === "true";
        if (fecharMenu) menuMobile.setAttribute("aria-expanded", "false");
        page = button.dataset.page;
        render();
        if (fecharMenu && menuMobile.getClientRects().length) menuMobile.focus();
      }
    });
    document.addEventListener("change", e => {
      if (e.target.id === "grupo-modalidade") {group = e.target.value; render();}
      if (e.target.id === "modalidade") {sport = e.target.value; jogoEmEdicaoMobile = ""; render();}
      if (e.target.id === "team") {selections[page] = e.target.value; render();}
      if (e.target.id === "competicao-cenario") {
        competicaoCenario = e.target.value;
        render();
      }
    });
    function restaurarResultado(form, resultado) {
      for (const radio of form.querySelectorAll('input[name="resultado"]')) {
        radio.checked = radio.value === resultado;
      }
      const seletor = form.elements.namedItem("resultadoWO");
      if (seletor) {
        seletor.value = Array.from(seletor.options).some(opcao => opcao.value === resultado)
          ? resultado : "";
      }
    }

    document.addEventListener("toggle", e => {
      const detalhes = e.target;
      if (!detalhes.matches("details.match-result-edit") || detalhes.open) return;

      const form = detalhes.closest("form[data-result-game]");
      const modalidade = data.sports.find(item => item.name === sport);
      const jogo = modalidade?.games.find(item => item.code === form?.dataset.resultGame);
      const seletor = form?.elements.namedItem("resultadoWO");
      if (!jogo || !seletor?.value || seletor.value === jogo.result || seletor.disabled) return;

      restaurarResultado(form, jogo.result);
      form.querySelector(".match-result-actions").hidden = true;
    }, true);

    document.addEventListener("change", e => {
      const controle = e.target;
      if (!isLive || !controle.matches('input[name="resultado"], select[name="resultadoWO"]')) return;

      const form = controle.closest("form[data-result-game]");
      if (!form) return;

      const modalidade = data.sports.find(item => item.name === sport);
      const jogo = modalidade?.games.find(item => item.code === form.dataset.resultGame);
      const botao = form.querySelector('button[type="submit"]');
      if (!jogo || botao.disabled) return;
      if (salvandoResultado) {
        restaurarResultado(form, jogo.result);
        botao.closest(".match-result-actions").hidden = true;
        setSource("Aguarde o salvamento anterior e selecione o resultado novamente.", "warning");
        return;
      }
      const porWO = controle.name === "resultadoWO";
      if (porWO && controle.value) {
        for (const radio of form.querySelectorAll('input[name="resultado"]')) radio.checked = false;
      } else if (!porWO) {
        const seletor = form.elements.namedItem("resultadoWO");
        if (seletor) seletor.value = "";
      }

      if (!jogo.result && !porWO) {
        form.requestSubmit(botao);
        return;
      }

      botao.closest(".match-result-actions").hidden =
        !controle.value || controle.value === jogo.result;
    });

    document.addEventListener("submit", e => {
      const form = e.target;
      if (!form.matches("form[data-result-game]")) return;
      e.preventDefault();
      if (!isLive) return;

      const modalidade = data.sports.find(item => item.name === sport);
      const jogo = modalidade?.games.find(item => item.code === form.dataset.resultGame);
      const resultado = form.elements.namedItem("resultadoWO")?.value ||
        form.elements.namedItem("resultado").value;
      if (!jogo || !resultado || resultado === jogo.result) return;

      const botao = form.querySelector('button[type="submit"]');
      if (botao.disabled || salvandoResultado) return;
      salvandoResultado = true;

      botao.disabled = true;
      const controles = form.querySelectorAll('input[name="resultado"], select[name="resultadoWO"]');
      for (const controle of controles) controle.disabled = true;
      setSource("Salvando resultado", "loading");

      AAAEMSApi.salvarResultado({
        modalidade: modalidade.name,
        jogo: jogo.code,
        idA: jogo.aId,
        idB: jogo.bId,
        resultadoAnterior: jogo.result,
        resultado
      }).then(
        atualizado => {
          salvandoResultado = false;
          data = atualizado;
          setSource("Resultado salvo. Chaveamento atualizado", "success");
          render();
        },
        erro => {
          salvandoResultado = false;
          botao.disabled = false;
          for (const controle of controles) controle.disabled = false;
          restaurarResultado(form, jogo.result);
          botao.closest(".match-result-actions").hidden = true;
          setSource(erro?.message || "Falha ao salvar. Atualize os dados antes de tentar novamente.", "error");
        }
      );
    });
    const janelaVagas = byId("janela-vagas");
    const formVagas = byId("form-vagas");
    let confrontoEmEdicao = null;

    function preencherListaDeVaga(lista, nomeAtual) {
      lista.replaceChildren(new Option("A definir", ""));
      for (const {name} of data.teams) {
        lista.add(new Option(name, name));
      }
      if (nomeAtual && !data.teams.some(time => time.name === nomeAtual)) {
        lista.add(new Option(nomeAtual + " (atual)", nomeAtual));
      }
      lista.value = nomeAtual;
    }

    document.addEventListener("click", e => {
      const botao = e.target.closest("button[data-editar-vagas]");
      if (!botao || !isLive) return;

      const modalidade = data.sports.find(item => item.name === sport);
      const jogo = modalidade?.games.find(item => item.code === botao.dataset.editarVagas);
      if (!jogo?.inicial) return;

      confrontoEmEdicao = {
        modalidade: modalidade.name,
        jogo: jogo.code,
        aAnterior: jogo.a || "",
        bAnterior: jogo.b || ""
      };

      formVagas.reset();
      preencherListaDeVaga(byId("vaga-a"), confrontoEmEdicao.aAnterior);
      preencherListaDeVaga(byId("vaga-b"), confrontoEmEdicao.bAnterior);
      byId("titulo-vagas").textContent = "Editar atléticas · " + rotuloJogo(jogo);
      apresentarMensagem(byId("mensagem-vagas"), "");
      janelaVagas.showModal();
    });

    byId("cancelar-vagas").addEventListener("click", () => janelaVagas.close());

    formVagas.addEventListener("submit", e => {
      e.preventDefault();
      if (!isLive || !confrontoEmEdicao) return;

      const salvar = formVagas.querySelector('button[type="submit"]');
      const cancelar = byId("cancelar-vagas");
      if (salvar.disabled) return;

      const edicao = {
        ...confrontoEmEdicao,
        a: byId("vaga-a").value,
        b: byId("vaga-b").value,
        confirmado: formVagas.elements.namedItem("confirmado").checked
      };

      salvar.disabled = true;
      cancelar.disabled = true;
      apresentarMensagem(byId("mensagem-vagas"), "Salvando vagas…", "loading");

      AAAEMSApi.salvarParticipantes(edicao).then(
        atualizado => {
          data = atualizado;
          salvar.disabled = false;
          cancelar.disabled = false;
          janelaVagas.close();
          setSource("Vagas salvas. Chaveamento atualizado", "success");
          render();
        },
        erro => {
          salvar.disabled = false;
          cancelar.disabled = false;
          apresentarMensagem(byId("mensagem-vagas"),
            erro?.message || "Não foi possível salvar as vagas.", "error");
        }
      );
    });

    janelaVagas.addEventListener("cancel", e => {
      if (byId("cancelar-vagas").disabled) e.preventDefault();
    });
    document.addEventListener("submit", e => {
      const form = e.target;
      if (form.id !== "form-torneio") return;
      e.preventDefault();

      if (!isLive || !data.torneio ||
        !form.elements.namedItem("confirmar").checked) return;

      const mensagem = byId("mensagem-torneio");
      const geral = byId("terceiro-geral").value;

      if (!["Sim", "Não"].includes(geral)) {
        apresentarMensagem(mensagem, "Escolha Sim ou Não no padrão do torneio.", "warning");
        return;
      }

      const botao = form.querySelector('button[type="submit"]');
      if (botao.disabled) return;

      const anterior = data.torneio;
      const modalidades = [...form.querySelectorAll("select[data-modalidade]")]
        .map(seletor => {
          const nome = seletor.dataset.modalidade;
          const salva = [...anterior.coletivos, ...(anterior.individuais || [])]
            .find(item => item.nome === nome);
          return {nome, opcao: seletor.value, anterior: salva?.terceiroLugar};
        }).filter(item => item.opcao && item.opcao !== item.anterior);

      botao.disabled = true;
      apresentarMensagem(mensagem, "Salvando configuração…", "loading");

      AAAEMSApi.salvarTerceiroLugar({
        geral,
        geralAnterior: anterior.terceiroLugarGeral,
        modalidades
      }).then(
        () => {
          apresentarMensagem(mensagem, "Configuração salva. Atualizando os chaveamentos…", "success");
          loadLive();
        },
        erro => {
          botao.disabled = false;
          apresentarMensagem(mensagem, erro?.message || "Não foi possível salvar a configuração.", "error");
        }
      );
    });
    document.addEventListener("change", e => {
      if (e.target.id !== "grupo-torneio") return;

      const mostrarIndividuais = e.target.value === "individuais";
      byId("torneio-coletivos").hidden = mostrarIndividuais;
      byId("torneio-individuais").hidden = !mostrarIndividuais;
    });
    render();
    setSource("Prévia com dados capturados da planilha");
    if (isLive) {byId("reload").hidden = false; byId("reload").addEventListener("click", loadLive); loadLive();}
