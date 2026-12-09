# AAAEMS — Controle esportivo em torneio

Painel responsivo para a Med Alfenas acompanhar torneios universitários pelo celular e pelo desktop. O foco é mostrar a posição oficial da atlética e calcular **a melhor e a pior colocação ainda possíveis** conforme os resultados do torneio.

As projeções cruzam os desfechos dos jogos restantes nas modalidades elegíveis para a atlética selecionada. O painel exibe a posição, os pontos projetados e a cobertura do cálculo. Quando apenas parte das modalidades entra na projeção, a tela sinaliza essa condição.

## Funcionalidades

- Chaveamento espelhado por modalidade, com edição de confrontos e resultados pelo painel.
- Registro de W.O. simples e duplo conforme as regras configuradas.
- Classificação geral atualizada a partir de resultados confirmados como oficiais.
- Projeção de melhor e pior posição a partir dos desfechos possíveis das modalidades elegíveis, com indicação de cobertura parcial.

## Capturas de tela

### Painel no celular

<p>
  <img src="docs/capturas/mobile-cenario-atual.png" alt="Cenário atual no celular com pontos oficiais, posição e atléticas ativas" width="290">
  <img src="docs/capturas/mobile-configuracoes.png" alt="Regulamento e configuração do torneio no celular" width="290">
</p>

### Melhor e pior cenário no celular

Nas capturas, a Med Alfenas pode ficar em **1º com 13 pontos** ou em **2º com 12 pontos**, considerando as modalidades incluídas naquele momento.

<p>
  <img src="docs/capturas/mobile-melhor-cenario.png" alt="Melhor cenário da Med Alfenas em primeiro lugar com 13 pontos" width="290">
  <img src="docs/capturas/mobile-pior-cenario.png" alt="Pior cenário da Med Alfenas em segundo lugar com 12 pontos" width="290">
</p>

### Painel no desktop

As duas capturas abaixo usam dados fictícios.

#### Classificação geral

![Painel com pontuação oficial e classificação geral](docs/capturas/classificacao.png)

#### Chaveamento

![Chaveamento espelhado com a final no centro](docs/capturas/chaveamento.png)

## Estrutura

| Arquivo | Responsabilidade |
| --- | --- |
| `Código.gs` | Menu e estrutura inicial da planilha |
| `Atleticas.gs` | Cadastro de atléticas e acionamento das rotinas ao editar a planilha |
| `Tema.gs` | Identidade visual e formatação das abas |
| `Configuracoes.gs` e `Regulamento.gs` | Catálogo, configurações e regras de pontuação |
| `Chaveamentos.gs` | Geração da chave e avanço das equipes |
| `PontuacaoTorneio.gs` | Apuração, W.O., desempates e projeções |
| `MigracaoCatalogo.gs` | Migração do catálogo Intermed 2026 |
| `painel-aaaems/PainelAAAEMS.gs` | Entrada web e operações do painel |
| `painel-aaaems/src/` | Código-fonte e estilos do frontend |

## Build local

O frontend usa TypeScript, JavaScript, CSS e esbuild. O backend roda no Google Apps Script e usa o Google Planilhas como fonte de dados.

```bash
cd painel-aaaems
npm ci
npm run build
```

O build valida o TypeScript e gera `painel-aaaems/dist/Index.html` para o Apps Script.

## Configuração no Apps Script

1. Abra o projeto Apps Script associado à sua planilha de torneio e adicione os arquivos `.gs` da raiz e `painel-aaaems/PainelAAAEMS.gs`.
2. Crie o arquivo HTML `Index` no editor e cole nele o conteúdo de `painel-aaaems/dist/Index.html`.
3. Em **Configurações do projeto → Propriedades do script**, configure `AAAEMS_PLANILHA_ID` com o ID da própria planilha. Nas execuções com uma planilha ativa, o código também pode usá-la como origem.
4. Se for executar a migração do catálogo, habilite o serviço avançado **Google Sheets API** no Apps Script.
5. Teste como aplicativo da Web usando uma planilha de teste com o catálogo, as atléticas e as regras do torneio configurados.

Os pontos do cenário atual entram após a confirmação oficial. As projeções gerais cruzam os desfechos das modalidades elegíveis. Em chaveamentos, a cobertura geral começa nas semifinais.

## Escopo atual

- A apuração por provas de Atletismo e Natação está pendente.
