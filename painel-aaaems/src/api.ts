import type { DadosPainel } from "./tipos";

export interface EdicaoResultado {
  modalidade: string;
  jogo: string;
  idA: string;
  idB: string;
  resultadoAnterior: string;
  resultado: "A venceu" | "B venceu" | "A venceu por W.O." |
    "B venceu por W.O." | "W.O. duplo";
}

export interface EdicaoTerceiroLugar {
  geral: "Sim" | "Não";
  geralAnterior: string;
  modalidades: {
    nome: string;
    opcao: "Padrão" | "Sim" | "Não";
    anterior: string;
  }[];
}

interface ExtremoProjecaoGeral {
  de: number;
  ate: number;
  pontosReferencia: number;
  geral: {
    id: string;
    nome: string;
    pontos: number;
    colocacoes: number[];
  }[];
}

export interface CoberturaProjecaoGeral {
  incluidas: { nome: string; estado: string; desfechos: number }[];
  faltantes: { nome: string; motivo: string }[];
}

export type ProjecaoGeral =
  | {
      estado: "Calculada";
      cobertura: CoberturaProjecaoGeral;
      combinacoes: number;
      melhor: ExtremoProjecaoGeral;
      pior: ExtremoProjecaoGeral;
    }
  | {
      estado: "Sem modalidades elegíveis";
      cobertura: CoberturaProjecaoGeral;
    }
  | {
      estado: "Limite provisório de combinações atingido";
      cobertura: CoberturaProjecaoGeral;
      combinacoesPrevistas: number;
    };

interface AppsScriptRun {
  withSuccessHandler<T>(handler: (dados: T) => void): AppsScriptRun;
  obterProjecaoGeralPainelAAAEMS(idReferencia: string): void;
  withFailureHandler(handler: (erro: unknown) => void): AppsScriptRun;
  getPainelAAAEMS(): void;
  salvarResultadoPainelAAAEMS(edicao: EdicaoResultado): void;
  salvarParticipantesPainelAAAEMS(edicao: EdicaoParticipantes): void;
  salvarTerceiroLugarPainelAAAEMS(edicao: EdicaoTerceiroLugar): void;
}

export interface EdicaoParticipantes {
  modalidade: string;
  jogo: string;
  aAnterior: string;
  bAnterior: string;
  a: string;
  b: string;
  confirmado: boolean;
}

type JanelaAppsScript = Window & {
  google?: {
    script?: {
      run?: AppsScriptRun;
    };
  };
};

function solicitarPainel<T = DadosPainel>(
  enviar: (run: AppsScriptRun) => void
): Promise<T> {
  const run = (window as JanelaAppsScript).google?.script?.run;

  if (!run) {
    return Promise.reject(
      new Error("Abra o painel pelo Apps Script para acessar a planilha.")
    );
  }

  return new Promise<T>((resolve, reject) => {
    const chamada = run.withSuccessHandler(resolve).withFailureHandler(reject);
    enviar(chamada);
  });
}

export function consultarPainel(): Promise<DadosPainel> {
  return solicitarPainel(run => run.getPainelAAAEMS());
}

export function salvarResultado(edicao: EdicaoResultado): Promise<DadosPainel> {
  return solicitarPainel(run => run.salvarResultadoPainelAAAEMS(edicao));
}

export function salvarParticipantes(
  edicao: EdicaoParticipantes
): Promise<DadosPainel> {
  return solicitarPainel(run => run.salvarParticipantesPainelAAAEMS(edicao));
}

export function salvarTerceiroLugar(
  edicao: EdicaoTerceiroLugar
): Promise<DadosPainel> {
  return solicitarPainel(run => run.salvarTerceiroLugarPainelAAAEMS(edicao));
}

export function consultarProjecaoGeral(
  idReferencia: string
): Promise<ProjecaoGeral> {
  return solicitarPainel<ProjecaoGeral>(
    run => run.obterProjecaoGeralPainelAAAEMS(idReferencia)
  );
}
