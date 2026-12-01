export const competicoesCenario = [
  { chave: "geral", nome: "Geral", rotulo: "Geral" },
  {
    chave: "futebol",
    nome: "Futebol de Campo",
    rotulo: "Futebol de Campo"
  },
  {
    chave: "futsalMasc",
    nome: "Futsal Masc",
    rotulo: "Futsal Masculino"
  },
  {
    chave: "futsalFem",
    nome: "Futsal Fem",
    rotulo: "Futsal Feminino"
  }
] as const;

export type ChaveCompeticaoCenario =
  typeof competicoesCenario[number]["chave"];

export function obterCompeticaoCenario(valor: string) {
  return competicoesCenario.find(competicao => competicao.chave === valor)
    ?? competicoesCenario[0];
}
export const gruposModalidade = [
  { chave: "Todas", rotulo: "Todas" },
  { chave: "Coletivo", rotulo: "Coletivas" },
  { chave: "Individual", rotulo: "Individuais" }
] as const;

export type ChaveGrupoModalidade =
  typeof gruposModalidade[number]["chave"];