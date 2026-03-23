/**
 * Módulo de Cálculo de Tempo de Contribuição Previdenciária
 *
 * Este módulo orquestra todo o fluxo de cálculo:
 * 1. Detecta e resolve sobreposições (concomitância)
 * 2. Calcula o tempo de cada período individualmente
 * 3. Soma todos os períodos
 * 4. Normaliza o tempo total conforme regras previdenciárias
 *
 * @module contribuicao
 */

import type {
  VinculoEmpregaticio,
  TempoContribuicao,
  ResultadoCalculo,
} from "./types";
import { calcularPeriodo, somarTempos } from "./calcular-periodo";
import { normalizarTempo } from "./normalizar-tempo";
import { mesclarPeriodos } from "./detectar-sobreposicao";

// Re-exportar todos os tipos e funções individuais para conveniência
export * from "./types";
export { calcularPeriodo, somarTempos } from "./calcular-periodo";
export { normalizarTempo } from "./normalizar-tempo";
export { mesclarPeriodos } from "./detectar-sobreposicao";
export { importarPlanilha } from "./importar-planilha";
export type { VinculoImportado } from "./importar-planilha";
export { exportarPlanilha } from "./exportar-planilha";

/**
 * Calcula o tempo total de contribuição previdenciária a partir de uma lista
 * de vínculos empregatícios.
 *
 * Esta é a função principal do módulo. Ela:
 * - Detecta e resolve sobreposições entre vínculos
 * - Calcula o tempo de cada período individual
 * - Soma e normaliza o tempo total conforme as regras previdenciárias
 *
 * @param vinculos - Array de vínculos empregatícios com dataInicial e dataFinal
 * @returns Resultado completo com tempo normalizado, bruto, períodos e sobreposições
 *
 * @example
 * const resultado = calcularTempoContribuicao([
 *   { dataInicial: "2010-03-15", dataFinal: "2015-07-20" },
 *   { dataInicial: "2015-08-01", dataFinal: "2020-12-31" },
 *   { dataInicial: "2014-06-01", dataFinal: "2016-01-15" }, // sobrepõe com o primeiro
 * ]);
 *
 * console.log(resultado.totalNormalizado);
 * // => { anos: X, meses: Y, dias: Z }
 *
 * console.log(resultado.sobreposicoes);
 * // => [{ dataInicial: "2014-06-01", dataFinal: "2015-07-20", descricao: "..." }]
 */
export function calcularTempoContribuicao(
  vinculos: VinculoEmpregaticio[]
): ResultadoCalculo {
  if (vinculos.length === 0) {
    return {
      totalNormalizado: { anos: 0, meses: 0, dias: 0 },
      totalBruto: { anos: 0, meses: 0, dias: 0 },
      periodos: [],
      sobreposicoes: [],
    };
  }

  // Passo 1: Detectar e resolver sobreposições
  const { vinculosMesclados, sobreposicoes } = mesclarPeriodos(vinculos);

  // Passo 2: Calcular o tempo de cada período individual
  const periodos = vinculosMesclados.map((vinculo) => {
    const tempo = calcularPeriodo(vinculo.dataInicial, vinculo.dataFinal);
    return {
      dataInicial: vinculo.dataInicial,
      dataFinal: vinculo.dataFinal,
      tempo,
    };
  });

  // Passo 3: Somar todos os períodos
  const totalBruto = periodos.reduce<TempoContribuicao>(
    (acc, periodo) => somarTempos(acc, periodo.tempo),
    { anos: 0, meses: 0, dias: 0 }
  );

  // Passo 4: Normalizar o tempo total
  const totalNormalizado = normalizarTempo(totalBruto);

  return {
    totalNormalizado,
    totalBruto,
    periodos,
    sobreposicoes,
  };
}
