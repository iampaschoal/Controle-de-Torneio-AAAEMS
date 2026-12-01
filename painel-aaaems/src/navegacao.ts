const paginas = {
  current: "Cenário atual",
  best: "Melhor cenário",
  worst: "Pior cenário",
  sports: "Modalidades",
  settings: "Configurações"
} as const;

export type Pagina = keyof typeof paginas;

export function rotuloPagina(pagina: Pagina): string {
  return paginas[pagina];
}

export function renderizarMenu(paginaAtual: Pagina): string {
  return Object.entries(paginas).map(([id, rotulo]) => {
    const ativa = id === paginaAtual ? ' aria-current="page"' : "";

    return '<button type="button" data-page="' + id + '"' + ativa + '>' +
      rotulo + '</button>';
  }).join("");
}