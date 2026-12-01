export interface Atletica {
  id: string;
  name: string;
  short: string;
}

export interface Jogo {
  code: string;
  phase: string;
  a: string;
  b: string;
  aId: string;
  bId: string;
  winner: string;
  type: string;
  state: string;
  result: string;
  inicial: boolean;
}

export interface Modalidade {
  name: string;
  group: string;
  format: string;
  sheet: number | null;
  games: Jogo[];
}

export interface LinhaClassificacao {
  id: string;
  name: string;
  rank: string;
  points: string;
}

export interface DadosPainel {
  updatedAt: string | null;
  current: string;
  teams: Atletica[];
  sports: Modalidade[];
  standings: LinhaClassificacao[];
}