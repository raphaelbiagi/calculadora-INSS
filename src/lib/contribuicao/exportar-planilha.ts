import * as XLSX from "xlsx";
import type { ResultadoCalculo } from "./types";
import { calcularPeriodo } from "./calcular-periodo";

/** Interface estendida para suportar nome da empresa ao exportar */
export interface VinculoExport {
  empresa?: string;
  dataInicial: string;
  dataFinal: string;
}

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
 * O arquivo gerado contém abas:
 * **Aba "Vínculos"**: Lista cada período original com Empresa, Datas e Tempo.
 * **Aba "Resumo"**: Contém o tempo total bruto e normalizado.
 * **Aba "Sobreposições"**: Se houver.
 *
 * @param vinculos - Array original de vínculos (usado para exibir empresa e período não-mesclado)
 * @param resultado - Objeto ResultadoCalculo com totais e sobreposições
 * @returns Buffer (Uint8Array) do arquivo .xlsx pronto para download
 */
export function exportarPlanilha(
  vinculos: VinculoExport[],
  resultado: ResultadoCalculo
): Uint8Array {
  const workbook = XLSX.utils.book_new();

  // --- Aba "Vínculos" (Usa os vínculos originais e calcula tempo individual) ---
  const vinculosData = vinculos.map((v) => {
    const tempo = calcularPeriodo(v.dataInicial, v.dataFinal);
    return {
      "Vínculo / Empresa": v.empresa || "Sem nome",
      "Data Inicial": formatarDataBR(v.dataInicial),
      "Data Final": formatarDataBR(v.dataFinal),
      "Tempo de Contribuição": `${tempo.anos}a ${tempo.meses}m ${tempo.dias}d`,
      Anos: tempo.anos,
      Meses: tempo.meses,
      Dias: tempo.dias,
    };
  });

  const vinculosSheet = XLSX.utils.json_to_sheet(vinculosData);

  // Definir largura das colunas para melhor legibilidade
  vinculosSheet["!cols"] = [
    { wch: 30 }, // Vínculo / Empresa
    { wch: 15 }, // Data Inicial
    { wch: 15 }, // Data Final
    { wch: 25 }, // Tempo de Contribuição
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
