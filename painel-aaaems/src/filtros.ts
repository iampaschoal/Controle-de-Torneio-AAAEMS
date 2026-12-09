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
  },
  { chave: "basqueteMasc", nome: "Basquete Masc", rotulo: "Basquete Masculino" },
  { chave: "basqueteFem", nome: "Basquete Fem", rotulo: "Basquete Feminino" },
  { chave: "handebolMasc", nome: "Handebol Masc", rotulo: "Handebol Masculino" },
  { chave: "handebolFem", nome: "Handebol Fem", rotulo: "Handebol Feminino" },
  { chave: "voleiMasc", nome: "Vôlei Masc", rotulo: "Vôlei Masculino" },
  { chave: "voleiFem", nome: "Vôlei Fem", rotulo: "Vôlei Feminino" },
  { chave: "judoMasc", nome: "Judô Masc", rotulo: "Judô Masculino" },
  { chave: "judoFem", nome: "Judô Fem", rotulo: "Judô Feminino" },
  { chave: "pebolimMasc", nome: "Pebolim Masc", rotulo: "Pebolim Masculino" },
  { chave: "pebolimFem", nome: "Pebolim Fem", rotulo: "Pebolim Feminino" },
  { chave: "petecaMasc", nome: "Peteca Masc", rotulo: "Peteca Masculina" },
  { chave: "petecaFem", nome: "Peteca Fem", rotulo: "Peteca Feminina" },
  { chave: "tenisMesaMasc", nome: "Tênis de Mesa Masc", rotulo: "Tênis de Mesa Masculino" },
  { chave: "tenisMesaFem", nome: "Tênis de Mesa Fem", rotulo: "Tênis de Mesa Feminino" },
  { chave: "sinucaMasc", nome: "Sinuca Masc", rotulo: "Sinuca Masculina" },
  { chave: "sinucaFem", nome: "Sinuca Fem", rotulo: "Sinuca Feminina" },
  { chave: "tenisCampoMasc", nome: "Tênis de Campo Masc", rotulo: "Tênis de Campo Masculino" },
  { chave: "tenisCampoFem", nome: "Tênis de Campo Fem", rotulo: "Tênis de Campo Feminino" },
  { chave: "xadrez", nome: "Xadrez", rotulo: "Xadrez Misto" }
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
