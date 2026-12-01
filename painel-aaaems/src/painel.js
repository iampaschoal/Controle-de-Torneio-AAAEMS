
    const sheet = "https://docs.google.com/spreadsheets/d/1G3-OqP4BSTNvpS4NjiQsOdgTJY23oBcQNgQ6TwlUCSA/edit";
    const primary = "ATL-001";
    const byId = id => document.getElementById(id);
    const escape = value => String(value ?? "").replace(/[&<>"']/g, char => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"})[char]);
    const isLive = Boolean(window.google?.script?.run);
    const selections = {best: primary, worst: primary};
    let data = JSON.parse(byId("snapshot").textContent);
    let page = "current", group = "Todas", sport = "";
    let editandoChave = false;
    let competicaoCenario = "geral";
    let salvandoResultado = false;
    byId("sheet-link").href = sheet;

    function table(headers, rows) {
      return '<div class="scroll" tabindex="0"><table><thead><tr>' + headers.map(x => '<th scope="col">' + escape(x) + '</th>').join("") +
        '</tr></thead><tbody>' + rows.map(({cells, focus}) => '<tr class="' + (focus ? 'focus' : '') + '">' + cells.map(x => '<td>' + escape(x === "" || x == null ? "—" : x) + '</td>').join("") + '</tr>').join("") + '</tbody></table></div>';
    }

    function currentView() {
      const pontosPorAtletica = data.pontosOficiaisPorAtletica ?? {};
      const temApuracao = Object.keys(pontosPorAtletica).length > 0;
      const classificacao = data.teams.map(atletica => ({
        ...atletica,
        pontos: pontosPorAtletica[atletica.id] ?? 0
      }));
      classificacao.sort((a, b) =>
        b.pontos - a.pontos || a.name.localeCompare(b.name, "pt-BR")
      );

      let posicao = 0;
      const linhas = classificacao.map((atletica, indice) => {
        if (indice === 0 || atletica.pontos !== classificacao[indice - 1].pontos) {
          posicao = indice + 1;
        }
        return {
          cells: [
            temApuracao ? posicao + "º" : "—",
            atletica.name,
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
        ? "Pontuação oficial parcial. Atléticas empatadas em pontos compartilham a posição."
        : "Aguardando a primeira apuração oficial.";

      return '<div class="stats">' + stats.map(([valor, rotulo]) =>
        '<div class="stat"><strong>' + escape(valor) +
        '</strong><span>' + escape(rotulo) + '</span></div>'
      ).join("") + '</div>' +
        '<section class="panel"><h2>Classificação geral</h2>' +
        '<p class="muted">' + escape(mensagem) + '</p>' +
        table(["Posição", "Atlética", "Pontos oficiais"], linhas) + '</section>';
    }

    function modalidadeProjetadaView(mode, teamId, chave, nome) {
      const futebol = data.projecoes?.[chave];
      if (!futebol) return "";

      const titulo = '<section class="panel"><h2>' + escape(nome) + '</h2>';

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
      const descricao = futebol.estado === "Final registrada"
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

    function projectionView(mode, team) {
      const best = mode === "best";
      const involved = data.sports.filter(s => s.games.some(g => g.aId === team || g.bId === team));
      return '<section class="panel"><div class="selector"><label for="team">Atlética de referência</label><select id="team">' + data.teams.map(t => '<option value="' + escape(t.id) + '" ' + (t.id === team ? 'selected' : '') + '>' + escape(t.name) + '</option>').join("") + '</select></div>' +
        '<p class="notice">Projeção de pontos e posições pendente das regras oficiais de pontuação e desempate.</p>' +
        '<h2>' + (best ? 'Caminho para o melhor resultado' : 'Caminho para o pior resultado') + '</h2>' +
        '<p class="muted">' + (best ? 'A projeção usará vitórias da atlética nos jogos restantes e os demais resultados possíveis que mais favoreçam sua posição.' : 'A projeção usará derrotas da atlética nos jogos restantes e os demais resultados possíveis que mais desfavoreçam sua posição.') + '</p>' +
        (involved.length ? table(["Modalidade", "Jogos registrados"], involved.map(s => ({cells: [s.name, s.games.filter(g => g.aId === team || g.bId === team).map(g => g.code + " · " + g.phase).join(", ")]}))) : '<p class="muted">Nenhum confronto com essa atlética na base disponível.</p>') +
        '</section><section class="panel"><h2>' + (best ? 'Classificação geral projetada' : 'Posição projetada') + '</h2><p class="muted">Aguardando apuração.</p></section>';
    }

    function rotuloJogo(jogo) {
      const codigo = /^J(\d+)$/.exec(jogo.code);
      const numero = codigo ? Number(codigo[1]) : jogo.code;
      return jogo.phase + " - Jogo " + numero;
    }

    function bracketCard(game, top, connector, hasFeeder) {
      const focus = game.aId === primary || game.bId === primary;
      const status = game.state === "CONCLUÍDO" ? (game.type === "BYE" || game.type === "W.O." ? game.type : "Concluído") : (game.state || "Pendente").toLocaleLowerCase("pt-BR");
      const editable = isLive && editandoChave && game.aId && game.bId &&
        game.aId !== game.bId && game.state !== "ERRO" &&
        typeof game.result === "string";

      const nameRow = (lado, nome) => {
        const resultado = lado + " venceu";
        const vencedora = nome && nome === game.winner;
        const radio = editable
          ? '<input type="radio" name="resultado" value="' + resultado + '"' +
          ' aria-label="Vitória de ' + escape(nome || lado) + '"' +
          (game.result === resultado ? ' checked' : '') + ' required>'
          : '';
        const tag = editable ? "label" : "div";

        return '<' + tag + ' class="match-team' + (vencedora ? ' is-winner' : '') + '">' +
          '<small>' + lado + '</small><span>' + escape(nome || "A definir") + '</span>' +
          radio + '</' + tag + '>';
      };

      const equipes = nameRow("A", game.a) + nameRow("B", game.b);
      const editor = editable
        ? '<form class="match-result match-result-inline" data-result-game="' +
        escape(game.code) + '">' + equipes +
        '<div class="match-result-actions" hidden>' +
        '<button type="submit">Confirmar correção</button>' +
        '</div></form>'
        : equipes;
      const editarVagas = isLive && editandoChave && game.inicial === true
        ? '<button type="button" data-editar-vagas="' + escape(game.code) + '">Editar atléticas</button>'
        : '';
      const position = top == null ? "" : '--top:' + top + 'px;';
      const link = connector == null ? "" : '--connector-top:' + (connector < 0 ? 'calc(50% - ' + Math.abs(connector) + 'px)' : '50%') + ';--connector-height:' + Math.abs(connector) + 'px;';
      return '<article class="match' + (focus ? ' is-focus' : '') + (connector != null ? ' is-linked' : '') + (hasFeeder ? ' has-feeder' : '') + '" style="' + position + link + '">' +
        (hasFeeder ? '<span class="match-in" aria-hidden="true"></span>' : '') +
        '<header class="match-head"><strong>' + escape(rotuloJogo(game)) + '</strong><span>' + escape(status) + '</span></header>' +
        editor + editarVagas + '</article>';
    }

    function bracketView(games) {
      const phaseOrder = ["Oitavas", "Quartas", "Semifinal", "Final"];
      const rounds = phaseOrder.map(name => ({name, games: games.filter(g => g.phase === name).sort((a, b) => a.code.localeCompare(b.code, "pt-BR", {numeric: true}))})).filter(r => r.games.length);
      const featured = Math.max(1, ...rounds.map(r => r.games.length));
      const height = featured * (isLive && editandoChave ? 220 : 110);
      const extra = games.filter(g => !phaseOrder.includes(g.phase));
      const center = (index, count) => (index + .5) * height / count;
      return (rounds.length ? '<div class="bracket-scroll" role="region" aria-label="Chaveamento por fase" tabindex="0"><div class="bracket" style="--rounds:' + rounds.length + ';--board-width:' + (rounds.length * 232 - 32) + 'px;--board-height:' + height + 'px">' + rounds.map((round, i) => {
        const next = rounds[i + 1];
        const previous = rounds[i - 1];
        const connects = next && phaseOrder.indexOf(next.name) === phaseOrder.indexOf(round.name) + 1 && round.games.length === 2 * next.games.length;
        const hasFeeder = previous && phaseOrder.indexOf(round.name) === phaseOrder.indexOf(previous.name) + 1 && previous.games.length === 2 * round.games.length;
        return '<section class="round"><h3>' + escape(round.name) + '</h3><div class="round-body">' + round.games.map((game, index) => {
          const y = center(index, round.games.length);
          return bracketCard(game, y, connects ? center(Math.floor(index / 2), next.games.length) - y : null, hasFeeder);
        }).join("") + '</div></section>';
      }).join("") + '</div></div>' : '') + extra.map(game => '<section class="bracket-extra"><h3>' + escape(game.phase || "Outros jogos") + '</h3>' + bracketCard(game, null, null, false) + '</section>').join("");
    }

    function sportsView() {
      const items = data.sports.filter(s => group === "Todas" || s.group === group);
      const selected = items.find(s => s.name === sport) || items[0];
      sport = selected?.name || "";
      const botoesGrupo = AAAEMSApi.gruposModalidade.map(({ chave, rotulo }) =>
  '<button type="button" data-group="' + escape(chave) +
  '" aria-pressed="' + (group === chave) + '">' +
  escape(rotulo) + '</button>'
).join("");

return '<section class="panel"><h2>Modalidades ativas</h2><div class="seg">' +
  botoesGrupo + '</div>' +
'<div class="sport-grid">' + items.map(s =>
  '<button type="button" data-sport="' + escape(s.name) +
  '" aria-pressed="' + (s.name === sport) + '">' +
  escape(s.name) + '<small>' +
  (s.games.length ? s.games.length + ' confrontos' : escape(s.format || "Formato pendente")) +
  '</small></button>'
).join("") + '</div></section>' +
        (!selected ? "" : '<section class="panel"><div class="sport-heading"><h2>' + escape(selected.name) + '</h2>' + (selected.sheet != null ? '<a href="' + sheet + '#gid=' + encodeURIComponent(selected.sheet) + '" target="_blank" rel="noopener">Abrir na planilha</a>' : '') + '</div>' +
          (isLive && selected.games.length
            ? '<div class="bracket-tools"><button id="alternar-edicao-chave" type="button" aria-pressed="' +
            editandoChave + '">' +
            (editandoChave ? "Voltar à visualização" : "Editar jogos") +
            '</button></div>'
            : '') +
          (selected.games.length ? bracketView(selected.games) : '<p class="muted">Sem chaveamento disponível no painel.</p>') + '</section>');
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

      return '<section class="panel"><h2>Cobertura da projeção geral</h2>' +
        '<p><strong>' + incluidas.length + ' de ' + total +
        ' modalidades na projeção</strong></p>' +
        (faltantes.length
          ? '<p class="muted">Cobertura parcial. As modalidades pendentes ainda podem mudar a classificação geral.</p>'
          : '') +
        '<details><summary>Ver situação por modalidade</summary>' +
        table(["Modalidade", "Situação", "Detalhe"], linhas) +
        '</details></section>';
    }

    function cenarioComFiltroView(mode, teamId) {
const { chave, nome } = AAAEMSApi.obterCompeticaoCenario(competicaoCenario);

const filtro = '<div class="selector">' +
  '<label for="competicao-cenario">Competição</label>' +
  '<select id="competicao-cenario">' +
  AAAEMSApi.competicoesCenario.map(competicao =>
    '<option value="' + escape(competicao.chave) + '"' +
    (competicao.chave === chave ? ' selected' : '') + '>' +
    escape(competicao.rotulo) + '</option>'
  ).join("") +
  '</select></div>';


      if (chave === "geral") {
        return filtro + (mode === "current"
          ? currentView()
          : coberturaCenariosView() + projectionView(mode, teamId));
      }

      if (mode === "current") {
        const apuracao = data.apuracoesOficiais?.[chave];

if (apuracao) {
  const nomes = new Map(data.teams.map(atletica => [atletica.id, atletica.name]));
  const linhas = apuracao.colocacoes.map(linha => ({
    cells: [linha.colocacao + "º", nomes.get(linha.id) || linha.id, linha.pontos],
    focus: linha.id === teamId
  }));

  return filtro + '<section class="panel"><h2>' + escape(nome) + '</h2>' +
    '<p class="muted">' + escape(apuracao.estado) + '</p>' +
    (linhas.length
      ? table(["Colocação na modalidade", "Atlética", "Pontos oficiais"], linhas)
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

        return filtro + '<section class="panel"><h2>' + escape(nome) + '</h2>' +
          '<p class="muted">' + escape(estado) + '</p></section>';
      }

      return filtro + modalidadeProjetadaView(mode, teamId, chave, nome) +
        projectionView(mode, teamId);
    }

    function render() {
      const active = document.activeElement;
      const focus = active?.id ? "#" + active.id : active?.dataset.page ? '[data-page="' + active.dataset.page + '"]' : active?.dataset.group ? '[data-group="' + active.dataset.group + '"]' : "";
      byId("navigation").innerHTML = AAAEMSApi.renderizarMenu(page);
      const teamId = selections[page] || primary;
      const team = data.teams.find(t => t.id === teamId)?.name || "Med Alfenas";
      byId("heading").innerHTML = "<span>" + escape(team) + "</span><h1>" + escape(AAAEMSApi.rotuloPagina(page)) + "</h1><p>" + (page === "current" ? "Classificação geral do torneio" : page === "sports" ? "Confrontos e resultados por modalidade" : "Projeções com base no chaveamento") + "</p>";
      byId("view").innerHTML =
        page === "settings" ? settingsView() + torneioView() :
          page === "sports" ? sportsView() :
            cenarioComFiltroView(page, teamId);
      if (focus && !active?.isConnected) document.querySelector(focus)?.focus();
    }

    function setSource(message) {
      const date = data.updatedAt ? new Date(data.updatedAt).toLocaleString("pt-BR", {timeZone: "America/Sao_Paulo", dateStyle: "short", timeStyle: "short"}) : "";
      byId("source").textContent = message + (date ? " · " + date + " (Brasília)" : "");
    }

    async function loadLive() {
      const botao = byId("reload");
      botao.disabled = true;
      setSource("Consultando Google Planilhas");

      try {
        data = await AAAEMSApi.consultarPainel();
        setSource("Dados da planilha");
        render();
      } catch (erro) {
        const detalhe = erro?.message || String(erro);
        setSource("Falha ao consultar a planilha: " + detalhe);
      } finally {
        botao.disabled = false;
      }
    }

    document.addEventListener("click", e => {
      const button = e.target.closest("button");
      if (!button) return;
      if (button.id === "alternar-edicao-chave") {
        editandoChave = !editandoChave;
        render();
        return;
      }
      if (button.dataset.page) {page = button.dataset.page; render();}
      if (button.dataset.group) {group = button.dataset.group; render();}
      if (button.dataset.sport) {sport = button.dataset.sport; render();[...document.querySelectorAll("[data-sport]")].find(b => b.dataset.sport === sport)?.focus();}
    });
    document.addEventListener("change", e => {
      if (e.target.id === "team") {selections[page] = e.target.value; render();}
      if (e.target.id === "competicao-cenario") {
        competicaoCenario = e.target.value;
        render();
      }
    });
    document.addEventListener("change", e => {
      const radio = e.target;
      if (!isLive || !radio.matches('input[type="radio"][name="resultado"]')) return;

      const form = radio.closest("form[data-result-game]");
      if (!form) return;

      const modalidade = data.sports.find(item => item.name === sport);
      const jogo = modalidade?.games.find(item => item.code === form.dataset.resultGame);
      const botao = form.querySelector('button[type="submit"]');
      if (salvandoResultado) {
        for (const opcao of form.querySelectorAll('input[name="resultado"]')) {
          opcao.checked = opcao.value === jogo.result;
        }
        botao.closest(".match-result-actions").hidden = true;
        setSource("Aguarde o salvamento anterior e selecione o resultado novamente.");
        return;
      }
      if (!jogo || botao.disabled) return;

      if (!jogo.result) {
        form.requestSubmit(botao);
        return;
      }

      botao.closest(".match-result-actions").hidden = radio.value === jogo.result;
    });

    document.addEventListener("submit", e => {
      const form = e.target;
      if (!form.matches("form[data-result-game]")) return;
      e.preventDefault();
      if (!isLive) return;

      const modalidade = data.sports.find(item => item.name === sport);
      const jogo = modalidade?.games.find(item => item.code === form.dataset.resultGame);
      const resultado = form.elements.namedItem("resultado").value;
      if (!jogo || !resultado || resultado === jogo.result) return;

      const botao = form.querySelector('button[type="submit"]');
      if (botao.disabled || salvandoResultado) return;
      salvandoResultado = true;

      const radios = form.querySelectorAll('input[name="resultado"]');
      botao.disabled = true;
      for (const radio of radios) radio.disabled = true;
      setSource("Salvando resultado");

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
          setSource("Resultado salvo. Chaveamento atualizado");
          render();
        },
        erro => {
          salvandoResultado = false;
          botao.disabled = false;
          for (const radio of radios) {
            radio.disabled = false;
            radio.checked = radio.value === jogo.result;
          }
          botao.closest(".match-result-actions").hidden = true;
          setSource(erro?.message || "Falha ao salvar. Atualize os dados antes de tentar novamente.");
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
      byId("mensagem-vagas").textContent = "";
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
      byId("mensagem-vagas").textContent = "Salvando vagas…";

      AAAEMSApi.salvarParticipantes(edicao).then(
        atualizado => {
          data = atualizado;
          salvar.disabled = false;
          cancelar.disabled = false;
          janelaVagas.close();
          setSource("Vagas salvas. Chaveamento atualizado");
          render();
        },
        erro => {
          salvar.disabled = false;
          cancelar.disabled = false;
          byId("mensagem-vagas").textContent =
            erro?.message || "Não foi possível salvar as vagas.";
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
        mensagem.textContent = "Escolha Sim ou Não no padrão do torneio.";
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
      mensagem.textContent = "Salvando configuração…";

      AAAEMSApi.salvarTerceiroLugar({
        geral,
        geralAnterior: anterior.terceiroLugarGeral,
        modalidades
      }).then(
        () => {
          mensagem.textContent = "Configuração salva. Atualizando os chaveamentos…";
          loadLive();
        },
        erro => {
          botao.disabled = false;
          mensagem.textContent =
            erro?.message || "Não foi possível salvar a configuração.";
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
