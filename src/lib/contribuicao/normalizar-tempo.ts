import type { TempoContribuicao } from "./types";

/**
 * Normaliza um objeto TempoContribuicao aplicando as regras previdenciárias padrão:
 *
 * 1. A cada 30 dias acumulados → converte para 1 mês (resto % 30 = dias finais)
 * 2. A cada 12 meses acumulados → converte para 1 ano (resto % 12 = meses finais)
 *
 * @param tempo - Objeto com anos, meses e dias (possivelmente não normalizado)
 * @returns Novo objeto TempoContribuicao normalizado
 *
 * @example
 * normalizarTempo({ anos: 0, meses: 14, dias: 65 })
 * // => { anos: 1, meses: 4, dias: 5 }
 * // Explicação: 65 dias = 2 meses + 5 dias → 14 + 2 = 16 meses = 1 ano + 4 meses
 */
export function normalizarTempo(tempo: TempoContribuicao): TempoContribuicao {
  let { anos, meses, dias } = tempo;

  // Passo 1: Converter dias excedentes em meses (30 dias = 1 mês)
  const mesesExtraDeDias = Math.floor(dias / 30);
  dias = dias % 30;
  meses += mesesExtraDeDias;

  // Passo 2: Converter meses excedentes em anos (12 meses = 1 ano)
  const anosExtraDeMeses = Math.floor(meses / 12);
  meses = meses % 12;
  anos += anosExtraDeMeses;

  return { anos, meses, dias };
}
