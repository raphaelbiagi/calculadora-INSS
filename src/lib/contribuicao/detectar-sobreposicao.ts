import type { VinculoEmpregaticio, Sobreposicao } from "./types";

/**
 * Converte uma string de data YYYY-MM-DD para um timestamp numérico
 * usando Date.UTC para evitar problemas de fuso horário.
 */
function toTimestamp(dateStr: string): number {
  const [year, month, day] = dateStr.split("-").map(Number);
  return Date.UTC(year, month - 1, day);
}

/**
 * Formata um timestamp UTC de volta para o formato YYYY-MM-DD.
 */
function toDateString(timestamp: number): string {
  const d = new Date(timestamp);
  const year = d.getUTCFullYear();
  const month = String(d.getUTCMonth() + 1).padStart(2, "0");
  const day = String(d.getUTCDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

/**
 * Representa um intervalo com timestamps para processamento interno.
 */
interface Intervalo {
  inicio: number;
  fim: number;
}

/**
 * Detecta sobreposições (concomitância) entre vínculos empregatícios e
 * mescla os períodos sobrepostos para evitar contagem em duplicidade.
 *
 * Algoritmo:
 * 1. Ordena todos os vínculos pela data inicial
 * 2. Percorre sequencialmente, mesclando intervalos que se sobrepõem
 * 3. Registra cada sobreposição detectada para transparência
 *
 * @param vinculos - Array de vínculos empregatícios
 * @returns Objeto com vínculos mesclados (sem sobreposição) e lista de sobreposições encontradas
 *
 * @example
 * mesclarPeriodos([
 *   { dataInicial: "2020-01-01", dataFinal: "2022-06-30" },
 *   { dataInicial: "2021-01-01", dataFinal: "2023-12-31" },
 * ])
 * // Retorna um único período mesclado de 2020-01-01 a 2023-12-31
 * // e registra a sobreposição de 2021-01-01 a 2022-06-30
 */
export function mesclarPeriodos(vinculos: VinculoEmpregaticio[]): {
  vinculosMesclados: VinculoEmpregaticio[];
  sobreposicoes: Sobreposicao[];
} {
  if (vinculos.length === 0) {
    return { vinculosMesclados: [], sobreposicoes: [] };
  }

  // Converter para intervalos com timestamps e ordenar por data inicial
  const intervalos: Intervalo[] = vinculos
    .map((v) => ({
      inicio: toTimestamp(v.dataInicial),
      fim: toTimestamp(v.dataFinal),
    }))
    .sort((a, b) => a.inicio - b.inicio);

  const mesclados: Intervalo[] = [];
  const sobreposicoes: Sobreposicao[] = [];

  let atual = { ...intervalos[0] };

  for (let i = 1; i < intervalos.length; i++) {
    const proximo = intervalos[i];

    if (proximo.inicio <= atual.fim) {
      // Há sobreposição — registrar o intervalo concomitante
      const inicioSobreposicao = proximo.inicio;
      const fimSobreposicao = Math.min(atual.fim, proximo.fim);

      sobreposicoes.push({
        dataInicial: toDateString(inicioSobreposicao),
        dataFinal: toDateString(fimSobreposicao),
        descricao:
          `Concomitância detectada: período de ` +
          `${toDateString(inicioSobreposicao)} a ${toDateString(fimSobreposicao)} ` +
          `está presente em mais de um vínculo. O tempo será contado apenas uma vez.`,
      });

      // Mesclar: estender o intervalo atual se necessário
      atual.fim = Math.max(atual.fim, proximo.fim);
    } else {
      // Não há sobreposição — finalizar o intervalo atual e começar novo
      mesclados.push(atual);
      atual = { ...proximo };
    }
  }

  // Adicionar o último intervalo
  mesclados.push(atual);

  // Converter de volta para VinculoEmpregaticio
  const vinculosMesclados: VinculoEmpregaticio[] = mesclados.map((i) => ({
    dataInicial: toDateString(i.inicio),
    dataFinal: toDateString(i.fim),
  }));

  return { vinculosMesclados, sobreposicoes };
}
