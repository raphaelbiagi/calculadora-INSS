import * as XLSX from "xlsx";
import type {
  ResultadoImportacao,
  ErroImportacao,
} from "./types";

/**
 * Representa um vínculo importado com nome do empregador.
 */
export interface VinculoImportado {
  empresa: string;
  dataInicial: string;
  dataFinal: string;
}

/**
 * Padrões regex para identificar colunas de data inicial (case-insensitive).
 * Suporta variações como: "DATA INICIAL (D/M/A)", "Data Inicial", "Admissão", etc.
 */
const PATTERNS_DATA_INICIAL = [
  /data\s*inicial/i,
  /dt\s*\.?\s*inicio/i,
  /dt\s*\.?\s*início/i,
  /admiss[aã]o/i,
  /^inicio$/i,
  /^início$/i,
];

/**
 * Padrões regex para identificar colunas de data final (case-insensitive).
 */
const PATTERNS_DATA_FINAL = [
  /data\s*final/i,
  /dt\s*\.?\s*fim/i,
  /demiss[aã]o/i,
  /data\s*de?\s*sa[ií]da/i,
  /^fim$/i,
  /^sa[ií]da$/i,
];

/**
 * Padrões regex para identificar a coluna de empregador/empresa.
 */
const PATTERNS_EMPREGADOR = [
  /empregador/i,
  /empresa/i,
  /v[ií]nculo/i,
  /raz[aã]o\s*social/i,
  /estabelecimento/i,
];

/**
 * Tenta identificar a chave (header) correta usando padrões regex.
 */
function encontrarColuna(
  headers: string[],
  patterns: RegExp[]
): string | null {
  for (const header of headers) {
    const headerTrimmed = header.trim();
    for (const pattern of patterns) {
      if (pattern.test(headerTrimmed)) {
        return header;
      }
    }
  }
  return null;
}

/**
 * Converte um valor de data do Excel para o formato YYYY-MM-DD.
 *
 * Suporta:
 * - Números seriais do Excel (dias desde 1900-01-01)
 * - Strings DD/MM/YYYY ou D/M/YYYY (com ou sem zero à esquerda)
 * - Strings YYYY-MM-DD
 * - Objetos Date
 */
function converterData(valor: unknown): string | null {
  if (valor === null || valor === undefined || valor === "") {
    return null;
  }

  // Caso 1: Número serial do Excel
  if (typeof valor === "number") {
    const date = XLSX.SSF.parse_date_code(valor);
    if (date) {
      const year = date.y;
      const month = String(date.m).padStart(2, "0");
      const day = String(date.d).padStart(2, "0");
      return `${year}-${month}-${day}`;
    }
    return null;
  }

  // Caso 2: Objeto Date (pode vir do xlsx em alguns modos)
  if (valor instanceof Date) {
    const year = valor.getFullYear();
    const month = String(valor.getMonth() + 1).padStart(2, "0");
    const day = String(valor.getDate()).padStart(2, "0");
    return `${year}-${month}-${day}`;
  }

  // Caso 3: String de data
  if (typeof valor === "string") {
    const trimmed = valor.trim();

    // Formato YYYY-MM-DD
    if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(trimmed)) {
      const [y, m, d] = trimmed.split("-");
      return `${y}-${m.padStart(2, "0")}-${d.padStart(2, "0")}`;
    }

    // Formato DD/MM/YYYY ou D/M/YYYY (com ou sem zero à esquerda)
    const match = trimmed.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (match) {
      return `${match[3]}-${match[2].padStart(2, "0")}-${match[1].padStart(2, "0")}`;
    }
  }

  return null;
}

/**
 * Busca a linha que contém os headers reais da planilha.
 *
 * Planilhas como as do AUDERIS têm linhas de título/cabeçalho
 * antes dos dados reais. Esta função percorre a planilha raw
 * procurando a primeira linha que contenha padrões de "Data Inicial".
 *
 * @returns O número da linha (0-indexed relativo ao range) onde os headers estão,
 *          ou -1 se não encontrar.
 */
function encontrarLinhaHeader(
  sheet: XLSX.WorkSheet
): number {
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1");

  for (let row = range.s.r; row <= Math.min(range.e.r, 20); row++) {
    for (let col = range.s.c; col <= range.e.c; col++) {
      const cellAddr = XLSX.utils.encode_cell({ r: row, c: col });
      const cell = sheet[cellAddr];
      if (cell && typeof cell.v === "string") {
        const val = cell.v.trim();
        for (const pattern of PATTERNS_DATA_INICIAL) {
          if (pattern.test(val)) {
            return row;
          }
        }
      }
    }
  }

  return -1;
}

/**
 * Importa vínculos empregatícios a partir de um arquivo Excel (.xlsx ou .xls).
 *
 * Suporta planilhas com linhas de título antes dos headers reais (ex: AUDERIS).
 * Identifica automaticamente a linha de cabeçalho procurando padrões como
 * "DATA INICIAL", "Data Final", "EMPREGADOR", etc.
 *
 * @param buffer - ArrayBuffer do arquivo Excel lido
 * @returns Objeto com os vínculos extraídos (incluindo nome do empregador) e erros
 */
export function importarPlanilha(buffer: ArrayBuffer): ResultadoImportacao & { vinculosImportados: VinculoImportado[] } {
  const workbook = XLSX.read(buffer, { type: "array", cellDates: false });

  const sheetName = workbook.SheetNames[0];
  if (!sheetName) {
    return {
      vinculos: [],
      vinculosImportados: [],
      erros: [{ linha: 0, mensagem: "Planilha vazia: nenhuma aba encontrada." }],
    };
  }

  const sheet = workbook.Sheets[sheetName];

  // Passo 1: Encontrar a linha de header real
  const headerRow = encontrarLinhaHeader(sheet);

  let rows: Record<string, unknown>[];

  if (headerRow >= 0) {
    // Converter a planilha usando a linha de header detectada
    const range = XLSX.utils.decode_range(sheet["!ref"] || "A1");
    range.s.r = headerRow; // começar da linha do header
    sheet["!ref"] = XLSX.utils.encode_range(range);
    rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, {
      defval: "",
    });
  } else {
    // Fallback: usar a primeira linha como header
    rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, {
      defval: "",
    });
  }

  if (rows.length === 0) {
    return {
      vinculos: [],
      vinculosImportados: [],
      erros: [
        { linha: 0, mensagem: "Planilha sem dados: nenhuma linha encontrada." },
      ],
    };
  }

  // Passo 2: Identificar colunas por padrão regex
  const headers = Object.keys(rows[0]);
  const colunaInicial = encontrarColuna(headers, PATTERNS_DATA_INICIAL);
  const colunaFinal = encontrarColuna(headers, PATTERNS_DATA_FINAL);
  const colunaEmpregador = encontrarColuna(headers, PATTERNS_EMPREGADOR);

  if (!colunaInicial || !colunaFinal) {
    const msg = [];
    if (!colunaInicial) msg.push("Data Inicial");
    if (!colunaFinal) msg.push("Data Final");
    return {
      vinculos: [],
      vinculosImportados: [],
      erros: [
        {
          linha: 0,
          mensagem:
            `Colunas não encontradas: ${msg.join(", ")}. ` +
            `Verifique se a planilha contém colunas com nomes como ` +
            `"Data Inicial", "Data Final", "Admissão", "Demissão", etc.`,
        },
      ],
    };
  }

  const vinculos: { dataInicial: string; dataFinal: string }[] = [];
  const vinculosImportados: VinculoImportado[] = [];
  const erros: ErroImportacao[] = [];

  // O offset da linha no Excel = headerRow (0-indexed) + 1 (para 1-indexed) + 1 (header row itself)
  const linhaBase = (headerRow >= 0 ? headerRow : 0) + 2;

  rows.forEach((row, index) => {
    const linhaExcel = linhaBase + index;

    const dataInicialRaw = row[colunaInicial];
    const dataFinalRaw = row[colunaFinal];
    const empregadorRaw = colunaEmpregador ? row[colunaEmpregador] : "";

    const dataInicial = converterData(dataInicialRaw);
    const dataFinal = converterData(dataFinalRaw);

    if (!dataInicial && !dataFinal) {
      // Linha vazia — ignorar
      return;
    }

    if (!dataInicial) {
      erros.push({
        linha: linhaExcel,
        mensagem: `Data Inicial inválida ou ausente: "${String(dataInicialRaw)}"`,
      });
      return;
    }

    if (!dataFinal) {
      erros.push({
        linha: linhaExcel,
        mensagem: `Data Final inválida ou ausente: "${String(dataFinalRaw)}"`,
      });
      return;
    }

    if (dataInicial > dataFinal) {
      erros.push({
        linha: linhaExcel,
        mensagem: `Data Inicial (${dataInicial}) é posterior à Data Final (${dataFinal}).`,
      });
      return;
    }

    const empresa = empregadorRaw
      ? String(empregadorRaw).trim()
      : `Vínculo #${vinculos.length + 1}`;

    vinculos.push({ dataInicial, dataFinal });
    vinculosImportados.push({ empresa, dataInicial, dataFinal });
  });

  return { vinculos, vinculosImportados, erros };
}
