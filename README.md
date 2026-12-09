# AAAEMS — Controle esportivo em torneio

**Em que posição estamos e até onde ainda podemos chegar?** Durante um torneio, a resposta muda a cada rodada. O AAAEMS reúne o chaveamento e a classificação oficial em um painel responsivo criado para a Med Alfenas. Pelo celular, dá para acompanhar os jogos e consultar a melhor e a pior posição que uma atlética ainda pode alcançar.

## Como a classificação pode mudar

Escolha uma atlética de referência para explorar os dois extremos. Cada cenário mostra a posição e os pontos de uma combinação possível de resultados nas modalidades que já podem ser projetadas.

Nas capturas abaixo, oito combinações foram avaliadas. A Med Alfenas pode ficar em **1º com 13 pontos** no melhor cenário ou em **2º com 12 pontos** no pior. Naquele momento, só duas das 22 modalidades entravam no cálculo, por isso o painel sinaliza **projeção parcial**.

<p>
  <img src="docs/capturas/mobile-melhor-cenario.png" alt="Melhor cenário no celular, Med Alfenas em primeiro com 13 pontos" width="290">
  <img src="docs/capturas/mobile-pior-cenario.png" alt="Pior cenário no celular, Med Alfenas em segundo com 12 pontos" width="290">
</p>

Nas modalidades com chaveamento, a projeção geral começa nas semifinais. À medida que os resultados são registrados e novas modalidades entram na projeção, a faixa de posições possíveis é recalculada. A classificação oficial, exibida em **Cenário atual**, soma os pontos das modalidades com apuração confirmada.

## Da quadra ao painel

O organizador filtra a modalidade, encontra o confronto e registra a vencedora ou o W.O., conforme o regulamento. A vencedora avança na chave, e o painel passa a usar o resultado nas próximas consultas. Na tela de configurações, o usuário consulta a tabela de pontos e define se haverá disputa de terceiro lugar.

<p>
  <img src="docs/capturas/mobile-cenario-atual.png" alt="Cenário atual no celular com pontos oficiais, posição e atléticas ativas" width="290">
  <img src="docs/capturas/mobile-configuracoes.png" alt="Regulamento e configuração de terceiro lugar no celular" width="290">
</p>

O chaveamento tem duas metades ligadas à final no centro. No celular, é possível percorrer as fases na horizontal e abrir a edição de um jogo por vez.

<details>
<summary>Ver o chaveamento e a classificação no desktop</summary>

Capturas de demonstração com dados fictícios.

![Chaveamento espelhado com a final no centro](docs/capturas/chaveamento.png)

![Painel com pontuação oficial e classificação geral](docs/capturas/classificacao.png)

</details>

## Como o projeto é organizado

O Google Planilhas armazena as regras e os resultados. O Google Apps Script valida as alterações, atualiza o chaveamento e calcula a classificação e as projeções. O frontend usa TypeScript, JavaScript e CSS, reunidos pelo esbuild em um HTML que roda no Apps Script.

| Área | Arquivos |
| --- | --- |
| Estrutura, cadastro e aparência da planilha | [Código.gs](Código.gs), [Atleticas.gs](Atleticas.gs), [Tema.gs](Tema.gs) |
| Catálogo e regras do torneio | [Configuracoes.gs](Configuracoes.gs), [Regulamento.gs](Regulamento.gs), [MigracaoCatalogo.gs](MigracaoCatalogo.gs) |
| Chaveamento, apuração e projeções | [Chaveamentos.gs](Chaveamentos.gs), [PontuacaoTorneio.gs](PontuacaoTorneio.gs) |
| Painel web | [PainelAAAEMS.gs](painel-aaaems/PainelAAAEMS.gs), [código do frontend](painel-aaaems/src) |

## Build e configuração

```bash
cd painel-aaaems
npm ci
npm run build
```

O build valida o TypeScript e gera `painel-aaaems/dist/Index.html`.

1. No Apps Script associado à sua planilha de torneio, adicione os arquivos `.gs` da raiz e `painel-aaaems/PainelAAAEMS.gs`.
2. Crie o arquivo HTML `Index` no editor e cole nele o conteúdo do `Index.html` gerado pelo build.
3. Em **Configurações do projeto → Propriedades do script**, defina `AAAEMS_PLANILHA_ID` com o ID da sua planilha. O código também aceita uma planilha ativa quando o contexto da execução a disponibiliza.
4. Para rodar a migração do catálogo, habilite o serviço avançado **Google Sheets API**.
5. Teste o aplicativo da Web com uma planilha de teste que já tenha catálogo, atléticas e regras de pontuação configurados.

A apuração por provas de Atletismo e Natação ainda está pendente.
