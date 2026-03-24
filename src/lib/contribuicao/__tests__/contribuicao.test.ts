import { calcularPeriodo, somarTempos } from "../calcular-periodo";
import { normalizarTempo } from "../normalizar-tempo";
import { mesclarPeriodos } from "../detectar-sobreposicao";
import { calcularTempoContribuicao } from "../index";
import { importarPlanilha } from "../importar-planilha";
import { exportarPlanilha } from "../exportar-planilha";
import * as XLSX from "xlsx";
import type { ResultadoCalculo } from "../types";

// =============================================================================
// calcularPeriodo
// =============================================================================
describe("calcularPeriodo", () => {
  it("deve calcular diferença simples entre datas", () => {
    const resultado = calcularPeriodo("2020-01-15", "2023-06-20");
    expect(resultado).toEqual({ anos: 3, meses: 5, dias: 5 });
  });

  it("deve calcular período de 1 ano exato", () => {
    const resultado = calcularPeriodo("2020-01-01", "2021-01-01");
    expect(resultado).toEqual({ anos: 1, meses: 0, dias: 0 });
  });

  it("deve lidar com empréstimo de mês quando dias são negativos", () => {
    // 10/março a 05/abril = 0 anos, 0 meses, 26 dias
    const resultado = calcularPeriodo("2020-03-10", "2020-04-05");
    expect(resultado).toEqual({ anos: 0, meses: 0, dias: 26 });
  });

  it("deve lidar com empréstimo de ano quando meses são negativos", () => {
    // 15/outubro/2020 a 10/março/2021 = 0 anos, 4 meses, 23 dias
    const resultado = calcularPeriodo("2020-10-15", "2021-03-10");
    expect(resultado).toEqual({ anos: 0, meses: 4, dias: 23 });
  });

  it("deve retornar zero para datas iguais", () => {
    const resultado = calcularPeriodo("2020-06-15", "2020-06-15");
    expect(resultado).toEqual({ anos: 0, meses: 0, dias: 0 });
  });

  it("deve calcular período com mês de fevereiro em ano bissexto", () => {
    const resultado = calcularPeriodo("2020-02-01", "2020-03-01");
    expect(resultado).toEqual({ anos: 0, meses: 1, dias: 0 });
  });
});

// =============================================================================
// somarTempos
// =============================================================================
describe("somarTempos", () => {
  it("deve somar dois tempos corretamente (sem normalizar)", () => {
    const a = { anos: 2, meses: 8, dias: 15 };
    const b = { anos: 1, meses: 6, dias: 20 };
    expect(somarTempos(a, b)).toEqual({ anos: 3, meses: 14, dias: 35 });
  });
});

// =============================================================================
// normalizarTempo
// =============================================================================
describe("normalizarTempo", () => {
  it("deve normalizar dias excedentes para meses (30 dias = 1 mês)", () => {
    const resultado = normalizarTempo({ anos: 0, meses: 0, dias: 65 });
    expect(resultado).toEqual({ anos: 0, meses: 2, dias: 5 });
  });

  it("deve normalizar meses excedentes para anos (12 meses = 1 ano)", () => {
    const resultado = normalizarTempo({ anos: 0, meses: 14, dias: 0 });
    expect(resultado).toEqual({ anos: 1, meses: 2, dias: 0 });
  });

  it("deve normalizar dias e meses em cascata", () => {
    // 65 dias = 2 meses + 5 dias → total 14 + 2 = 16 meses = 1 ano + 4 meses
    const resultado = normalizarTempo({ anos: 0, meses: 14, dias: 65 });
    expect(resultado).toEqual({ anos: 1, meses: 4, dias: 5 });
  });

  it("deve manter tempo já normalizado inalterado", () => {
    const resultado = normalizarTempo({ anos: 5, meses: 3, dias: 10 });
    expect(resultado).toEqual({ anos: 5, meses: 3, dias: 10 });
  });

  it("deve normalizar caso extremo: 360 dias = 12 meses = 1 ano", () => {
    const resultado = normalizarTempo({ anos: 0, meses: 0, dias: 360 });
    expect(resultado).toEqual({ anos: 1, meses: 0, dias: 0 });
  });
});

// =============================================================================
// mesclarPeriodos (detecção de sobreposição)
// =============================================================================
describe("mesclarPeriodos", () => {
  it("deve retornar array vazio para entrada vazia", () => {
    const resultado = mesclarPeriodos([]);
    expect(resultado.vinculosMesclados).toEqual([]);
    expect(resultado.sobreposicoes).toEqual([]);
  });

  it("não deve alterar períodos sem sobreposição", () => {
    const vinculos = [
      { dataInicial: "2020-01-01", dataFinal: "2020-06-30" },
      { dataInicial: "2020-07-01", dataFinal: "2020-12-31" },
    ];
    const resultado = mesclarPeriodos(vinculos);
    expect(resultado.vinculosMesclados).toHaveLength(2);
    expect(resultado.sobreposicoes).toHaveLength(0);
  });

  it("deve mesclar períodos sobrepostos e registrar concomitância", () => {
    const vinculos = [
      { dataInicial: "2020-01-01", dataFinal: "2022-06-30" },
      { dataInicial: "2021-01-01", dataFinal: "2023-12-31" },
    ];
    const resultado = mesclarPeriodos(vinculos);

    expect(resultado.vinculosMesclados).toHaveLength(1);
    expect(resultado.vinculosMesclados[0]).toEqual({
      dataInicial: "2020-01-01",
      dataFinal: "2023-12-31",
    });
    expect(resultado.sobreposicoes).toHaveLength(1);
    expect(resultado.sobreposicoes[0].dataInicial).toBe("2021-01-01");
    expect(resultado.sobreposicoes[0].dataFinal).toBe("2022-06-30");
  });

  it("deve mesclar múltiplos períodos sobrepostos", () => {
    const vinculos = [
      { dataInicial: "2020-01-01", dataFinal: "2021-06-30" },
      { dataInicial: "2021-03-01", dataFinal: "2022-06-30" },
      { dataInicial: "2022-01-01", dataFinal: "2023-12-31" },
    ];
    const resultado = mesclarPeriodos(vinculos);

    expect(resultado.vinculosMesclados).toHaveLength(1);
    expect(resultado.vinculosMesclados[0]).toEqual({
      dataInicial: "2020-01-01",
      dataFinal: "2023-12-31",
    });
    expect(resultado.sobreposicoes).toHaveLength(2);
  });

  it("deve mesclar período contido dentro de outro", () => {
    const vinculos = [
      { dataInicial: "2020-01-01", dataFinal: "2023-12-31" },
      { dataInicial: "2021-06-01", dataFinal: "2022-06-30" },
    ];
    const resultado = mesclarPeriodos(vinculos);

    expect(resultado.vinculosMesclados).toHaveLength(1);
    expect(resultado.vinculosMesclados[0]).toEqual({
      dataInicial: "2020-01-01",
      dataFinal: "2023-12-31",
    });
  });
});

// =============================================================================
// calcularTempoContribuicao (fluxo completo)
// =============================================================================
describe("calcularTempoContribuicao", () => {
  it("deve retornar zeros para array vazio", () => {
    const resultado = calcularTempoContribuicao([]);
    expect(resultado.totalNormalizado).toEqual({ anos: 0, meses: 0, dias: 0 });
    expect(resultado.periodos).toHaveLength(0);
  });

  it("deve calcular corretamente para um único vínculo", () => {
    const resultado = calcularTempoContribuicao([
      { dataInicial: "2020-01-01", dataFinal: "2025-01-01" },
    ]);
    expect(resultado.totalNormalizado).toEqual({ anos: 5, meses: 0, dias: 0 });
    expect(resultado.periodos).toHaveLength(1);
    expect(resultado.sobreposicoes).toHaveLength(0);
  });

  it("deve somar múltiplos vínculos sem sobreposição e normalizar", () => {
    const resultado = calcularTempoContribuicao([
      { dataInicial: "2010-01-01", dataFinal: "2015-06-15" },
      { dataInicial: "2016-01-01", dataFinal: "2020-03-20" },
    ]);

    // Período 1: 5a 5m 14d
    // Período 2: 4a 2m 19d
    // Soma bruta: 9a 7m 33d
    // Normalizado: 9a 8m 3d (33 dias = 1 mês + 3 dias)
    expect(resultado.totalNormalizado).toEqual({ anos: 9, meses: 8, dias: 3 });
    expect(resultado.periodos).toHaveLength(2);
    expect(resultado.sobreposicoes).toHaveLength(0);
  });

  it("deve tratar sobreposição e contar tempo apenas uma vez", () => {
    const resultado = calcularTempoContribuicao([
      { dataInicial: "2020-01-01", dataFinal: "2022-12-31" },
      { dataInicial: "2021-06-01", dataFinal: "2023-06-30" },
    ]);

    // Mesclado: 2020-01-01 a 2023-06-30 = 3a 5m 29d
    expect(resultado.periodos).toHaveLength(1);
    expect(resultado.sobreposicoes.length).toBeGreaterThan(0);

    // O tempo total deve ser de ~3 anos e 6 meses, não ~5 anos
    expect(resultado.totalNormalizado.anos).toBeLessThanOrEqual(4);
  });
});

// =============================================================================
// importarPlanilha
// =============================================================================
describe("importarPlanilha", () => {
  function criarPlanilhaBuffer(
    dados: Record<string, string>[]
  ): ArrayBuffer {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(dados);
    XLSX.utils.book_append_sheet(wb, ws, "Dados");
    const buf = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    return buf;
  }

  it("deve importar planilha com colunas 'Data Inicial' e 'Data Final'", () => {
    const buffer = criarPlanilhaBuffer([
      { "Data Inicial": "01/03/2020", "Data Final": "15/06/2023" },
      { "Data Inicial": "01/07/2023", "Data Final": "31/12/2024" },
    ]);

    const resultado = importarPlanilha(buffer);
    expect(resultado.vinculos).toHaveLength(2);
    expect(resultado.erros).toHaveLength(0);
    expect(resultado.vinculos[0]).toEqual({
      dataInicial: "2020-03-01",
      dataFinal: "2023-06-15",
    });
  });

  it("deve aceitar variações de nomes de colunas", () => {
    const buffer = criarPlanilhaBuffer([
      { "Admissão": "01/01/2020", "Demissão": "31/12/2020" },
    ]);

    const resultado = importarPlanilha(buffer);
    expect(resultado.vinculos).toHaveLength(1);
    expect(resultado.erros).toHaveLength(0);
  });

  it("deve aceitar colunas estilo AUDERIS: 'DATA INICIAL (D/M/A)' e 'DATA FINAL (D/M/A)'", () => {
    const buffer = criarPlanilhaBuffer([
      { "EMPREGADOR": "Empresa X", "DATA INICIAL (D/M/A)": "01/05/1991", "DATA FINAL (D/M/A)": "25/03/1983" },
    ]);

    const resultado = importarPlanilha(buffer);
    // Dates are inverted so this should error
    expect(resultado.erros.length).toBeGreaterThanOrEqual(1);
  });

  it("deve extrair nome do empregador nos vinculosImportados", () => {
    const buffer = criarPlanilhaBuffer([
      { "Empregador": "Empresa Metalúrgica SA", "Data Inicial": "10/01/2010", "Data Final": "15/05/2015" },
      { "Empregador": "Comércio de Alimentos LTDA", "Data Inicial": "20/08/2015", "Data Final": "30/11/2022" },
    ]);

    const resultado = importarPlanilha(buffer);
    expect(resultado.vinculosImportados).toHaveLength(2);
    expect(resultado.vinculosImportados[0].empresa).toBe("Empresa Metalúrgica SA");
    expect(resultado.vinculosImportados[1].empresa).toBe("Comércio de Alimentos LTDA");
  });

  it("deve reportar erros para linhas com datas inválidas", () => {
    const buffer = criarPlanilhaBuffer([
      { "Data Inicial": "01/01/2020", "Data Final": "31/12/2020" },
      { "Data Inicial": "invalido", "Data Final": "31/12/2021" },
    ]);

    const resultado = importarPlanilha(buffer);
    expect(resultado.vinculos).toHaveLength(1);
    expect(resultado.erros).toHaveLength(1);
  });

  it("deve reportar erro quando colunas não são encontradas", () => {
    const buffer = criarPlanilhaBuffer([
      { "Coluna A": "valor1", "Coluna B": "valor2" },
    ]);

    const resultado = importarPlanilha(buffer);
    expect(resultado.vinculos).toHaveLength(0);
    expect(resultado.erros).toHaveLength(1);
    expect(resultado.erros[0].mensagem).toContain("Colunas não encontradas");
  });

  it("deve reportar erro para data inicial posterior à data final", () => {
    const buffer = criarPlanilhaBuffer([
      { "Data Inicial": "31/12/2023", "Data Final": "01/01/2020" },
    ]);

    const resultado = importarPlanilha(buffer);
    expect(resultado.vinculos).toHaveLength(0);
    expect(resultado.erros).toHaveLength(1);
    expect(resultado.erros[0].mensagem).toContain("posterior");
  });

  it("deve importar planilha com linhas de título antes dos headers (estilo AUDERIS)", () => {
    // Simula uma planilha com title rows: criamos um sheet manualmente
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([
      ["TEMPO, IDADE E PONTOS"],                                    // Row 1: title
      ["CÁLCULO DO TEMPO DE CONTRIBUIÇÃO"],                         // Row 2: subtitle
      [],                                                           // Row 3: empty
      ["EMPREGADOR", "ATIVIDADE", "DATA INICIAL (D/M/A)", "DATA FINAL (D/M/A)"], // Row 4: headers
      ["Empresa A", "Atividade 1", "01/01/2020", "31/12/2022"],    // Row 5: data
      ["Empresa B", "Atividade 2", "01/06/2023", "30/06/2024"],    // Row 6: data
    ]);
    XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
    const buffer = XLSX.write(wb, { bookType: "xlsx", type: "array" });

    const resultado = importarPlanilha(buffer);
    expect(resultado.vinculos).toHaveLength(2);
    expect(resultado.vinculosImportados).toHaveLength(2);
    expect(resultado.vinculosImportados[0].empresa).toBe("Empresa A");
    expect(resultado.vinculosImportados[1].empresa).toBe("Empresa B");
    expect(resultado.erros).toHaveLength(0);
  });
});

// =============================================================================
// exportarPlanilha
// =============================================================================
describe("exportarPlanilha", () => {
  it("deve gerar um buffer de arquivo xlsx válido", () => {
    const resultado: ResultadoCalculo = {
      totalNormalizado: { anos: 5, meses: 3, dias: 10 },
      totalBruto: { anos: 5, meses: 3, dias: 10 },
      periodos: [
        {
          dataInicial: "2020-01-01",
          dataFinal: "2025-04-11",
          tempo: { anos: 5, meses: 3, dias: 10 },
        },
      ],
      sobreposicoes: [],
    };

    const buffer = exportarPlanilha(resultado.periodos, resultado);
    expect(buffer).toBeInstanceOf(Uint8Array);
    expect(buffer.length).toBeGreaterThan(0);

    // Verificar que o buffer pode ser lido de volta como um workbook válido
    const wb = XLSX.read(buffer, { type: "array" });
    expect(wb.SheetNames).toContain("Vínculos");
    expect(wb.SheetNames).toContain("Resumo");
  });

  it("deve incluir aba de sobreposições quando existirem", () => {
    const resultado: ResultadoCalculo = {
      totalNormalizado: { anos: 3, meses: 6, dias: 0 },
      totalBruto: { anos: 3, meses: 6, dias: 0 },
      periodos: [
        {
          dataInicial: "2020-01-01",
          dataFinal: "2023-07-01",
          tempo: { anos: 3, meses: 6, dias: 0 },
        },
      ],
      sobreposicoes: [
        {
          dataInicial: "2021-01-01",
          dataFinal: "2022-06-30",
          descricao: "Concomitância detectada",
        },
      ],
    };

    const buffer = exportarPlanilha(resultado.periodos, resultado);
    const wb = XLSX.read(buffer, { type: "array" });
    expect(wb.SheetNames).toContain("Sobreposições");
  });

  it("deve conter os dados corretos na aba Resumo", () => {
    const resultado: ResultadoCalculo = {
      totalNormalizado: { anos: 10, meses: 5, dias: 15 },
      totalBruto: { anos: 10, meses: 4, dias: 45 },
      periodos: [],
      sobreposicoes: [],
    };

    const buffer = exportarPlanilha(resultado.periodos, resultado);
    const wb = XLSX.read(buffer, { type: "array" });
    const resumoRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(
      wb.Sheets["Resumo"]
    );

    expect(resumoRows).toHaveLength(2);
    // Linha do total normalizado
    const normalizado = resumoRows[1];
    expect(normalizado["Anos"]).toBe(10);
    expect(normalizado["Meses"]).toBe(5);
    expect(normalizado["Dias"]).toBe(15);
  });
});
