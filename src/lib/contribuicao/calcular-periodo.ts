import type { TempoContribuicao } from "./types";

/**
 * Analisa uma string de data no formato YYYY-MM-DD e retorna os componentes
 * numéricos (ano, mês, dia) sem depender do fuso horário do sistema.
 */
function parseDateComponents(dateStr: string): {
  year: number;
  month: number;
  day: number;
} {
  const [year, month, day] = dateStr.split("-").map(Number);
  return { year, month, day };
}

/**
 * Retorna o último dia de um determinado mês/ano.
 */
function ultimoDiaDoMes(year: number, month: number): number {
  // Mês em Date é 0-indexed; new Date(year, month, 0) retorna o último dia do mês anterior
  // Então new Date(year, month, 0).getDate() dá o último dia do mês "month" (1-indexed)
  return new Date(year, month, 0).getDate();
}

/**
 * Calcula a diferença entre duas datas em anos, meses e dias.
 *
 * Usa aritmética de calendário pura (sem converter para milissegundos)
 * para garantir precisão exata conforme a regra previdenciária.
 *
 * @param dataInicial - Data inicial no formato YYYY-MM-DD
 * @param dataFinal - Data final no formato YYYY-MM-DD
 * @returns Objeto com anos, meses e dias de diferença
 *
 * @example
 * calcularPeriodo("2020-01-15", "2023-06-20")
 * // => { anos: 3, meses: 5, dias: 5 }
 */
export function calcularPeriodo(
  dataInicial: string,
  dataFinal: string
): TempoContribuicao {
  const inicio = parseDateComponents(dataInicial);
  const fim = parseDateComponents(dataFinal);

  let anos = fim.year - inicio.year;
  let meses = fim.month - inicio.month;
  let dias = fim.day - inicio.day;

  // Se os dias ficaram negativos, empresta um mês
  if (dias < 0) {
    meses -= 1;
    // Pega o total de dias do mês anterior ao mês final
    const mesAnterior = fim.month - 1 <= 0 ? 12 : fim.month - 1;
    const anoDoMesAnterior = fim.month - 1 <= 0 ? fim.year - 1 : fim.year;
    dias += ultimoDiaDoMes(anoDoMesAnterior, mesAnterior);
  }

  // Se os meses ficaram negativos, empresta um ano
  if (meses < 0) {
    anos -= 1;
    meses += 12;
  }

  return { anos, meses, dias };
}

/**
 * Soma dois objetos TempoContribuicao sem normalizar.
 * A normalização deve ser feita separadamente após a soma total.
 */
export function somarTempos(
  a: TempoContribuicao,
  b: TempoContribuicao
): TempoContribuicao {
  return {
    anos: a.anos + b.anos,
    meses: a.meses + b.meses,
    dias: a.dias + b.dias,
  };
}
