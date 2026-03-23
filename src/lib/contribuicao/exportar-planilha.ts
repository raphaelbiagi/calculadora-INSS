import * as XLSX from "xlsx";
import type { ResultadoCalculo } from "./types";

/**
 * Formata uma data YYYY-MM-DD para DD/MM/YYYY (padrão brasileiro).
 */
function formatarDataBR(dateStr: string): string {
  const [year, month, day] = dateStr.split("-");
  return `${day}/${month}/${year}`;
}

/**
 * Exporta o resultado do cálculo de contribuição para um arquivo Excel (.xlsx).
 *
 * O arquivo gerado contém duas abas:
 *
 * **Aba "Vínculos"**: Lista cada período individual com:
 * - Data Inicial, Data Final, Anos, Meses, Dias
 *
 * **Aba "Resumo"**: Contém o tempo total normalizado:
 * - Total de Anos, Meses e Dias
 *
 * Se houver sobreposições detectadas, uma terceira aba "Sobreposições" é incluída.
 *
 * @param resultado - Objeto ResultadoCalculo com os dados calculados
 * @returns Buffer (Uint8Array) do arquivo .xlsx pronto para download
 *
 * @example
 * const buffer = exportarPlanilha(resultado);
 * // No browser:
 * const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
 * const url = URL.createObjectURL(blob);
 * // Criar link de download...
 */
export function exportarPlanilha(resultado: ResultadoCalculo): Uint8Array {
  const workbook = XLSX.utils.book_new();

  // --- Aba "Vínculos" ---
  const vinculosData = resultado.periodos.map((p) => ({
    "Data Inicial": formatarDataBR(p.dataInicial),
    "Data Final": formatarDataBR(p.dataFinal),
    Anos: p.tempo.anos,
    Meses: p.tempo.meses,
    Dias: p.tempo.dias,
  }));

  const vinculosSheet = XLSX.utils.json_to_sheet(vinculosData);

  // Definir largura das colunas para melhor legibilidade
  vinculosSheet["!cols"] = [
    { wch: 15 }, // Data Inicial
    { wch: 15 }, // Data Final
    { wch: 8 }, // Anos
    { wch: 8 }, // Meses
    { wch: 8 }, // Dias
  ];

  XLSX.utils.book_append_sheet(workbook, vinculosSheet, "Vínculos");

  // --- Aba "Resumo" ---
  const resumoData = [
    {
      Descrição: "Tempo Total Bruto (soma simples)",
      Anos: resultado.totalBruto.anos,
      Meses: resultado.totalBruto.meses,
      Dias: resultado.totalBruto.dias,
    },
    {
      Descrição: "Tempo Total Normalizado (regra previdenciária)",
      Anos: resultado.totalNormalizado.anos,
      Meses: resultado.totalNormalizado.meses,
      Dias: resultado.totalNormalizado.dias,
    },
  ];

  const resumoSheet = XLSX.utils.json_to_sheet(resumoData);

  resumoSheet["!cols"] = [
    { wch: 45 }, // Descrição
    { wch: 8 }, // Anos
    { wch: 8 }, // Meses
    { wch: 8 }, // Dias
  ];

  XLSX.utils.book_append_sheet(workbook, resumoSheet, "Resumo");

  // --- Aba "Sobreposições" (condicional) ---
  if (resultado.sobreposicoes.length > 0) {
    const sobreposicoesData = resultado.sobreposicoes.map((s) => ({
      "Data Inicial": formatarDataBR(s.dataInicial),
      "Data Final": formatarDataBR(s.dataFinal),
      Descrição: s.descricao,
    }));

    const sobreposicoesSheet = XLSX.utils.json_to_sheet(sobreposicoesData);

    sobreposicoesSheet["!cols"] = [
      { wch: 15 }, // Data Inicial
      { wch: 15 }, // Data Final
      { wch: 80 }, // Descrição
    ];

    XLSX.utils.book_append_sheet(
      workbook,
      sobreposicoesSheet,
      "Sobreposições"
    );
  }

  // Gerar o buffer do arquivo
  const buffer = XLSX.write(workbook, {
    bookType: "xlsx",
    type: "array",
  });

  return new Uint8Array(buffer);
}
