import type { DadosPainel } from "./tipos";

export interface EdicaoResultado {
  modalidade: string;
  jogo: string;
  idA: string;
  idB: string;
  resultadoAnterior: string;
  resultado: "A venceu" | "B venceu";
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

interface AppsScriptRun {
  withSuccessHandler(handler: (dados: DadosPainel) => void): AppsScriptRun;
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

function solicitarPainel(enviar: (run: AppsScriptRun) => void): Promise<DadosPainel> {
  const run = (window as JanelaAppsScript).google?.script?.run;

  if (!run) {
    return Promise.reject(
      new Error("Abra o painel pelo Apps Script para acessar a planilha.")
    );
  }

  return new Promise<DadosPainel>((resolve, reject) => {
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