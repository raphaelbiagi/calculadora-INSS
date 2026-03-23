/**
 * Interfaces e Types para o módulo de cálculo de tempo de contribuição previdenciária.
 */

/** Representa um vínculo empregatício com datas de início e fim. */
export interface VinculoEmpregaticio {
  /** Data inicial do vínculo no formato YYYY-MM-DD */
  dataInicial: string;
  /** Data final do vínculo no formato YYYY-MM-DD */
  dataFinal: string;
}

/** Representa um período de tempo em anos, meses e dias. */
export interface TempoContribuicao {
  anos: number;
  meses: number;
  dias: number;
}

/** Representa um período individual calculado com suas datas e tempo. */
export interface PeriodoCalculado {
  dataInicial: string;
  dataFinal: string;
  tempo: TempoContribuicao;
}

/** Representa um intervalo de sobreposição detectado entre vínculos. */
export interface Sobreposicao {
  dataInicial: string;
  dataFinal: string;
  /** Descrição legível da sobreposição detectada */
  descricao: string;
}

/** Resultado completo do cálculo de tempo de contribuição. */
export interface ResultadoCalculo {
  /** Tempo total normalizado (após aplicar regras previdenciárias) */
  totalNormalizado: TempoContribuicao;
  /** Tempo total bruto (soma simples antes da normalização) */
  totalBruto: TempoContribuicao;
  /** Lista de períodos individuais calculados (já com sobreposições resolvidas) */
  periodos: PeriodoCalculado[];
  /** Lista de sobreposições detectadas */
  sobreposicoes: Sobreposicao[];
}

/** Interface para mapeamento de dados lidos de uma planilha Excel. */
export interface PlanilhaVinculo {
  /** Valor bruto da coluna "Data Inicial" na planilha */
  dataInicial: unknown;
  /** Valor bruto da coluna "Data Final" na planilha */
  dataFinal: unknown;
  /** Número da linha na planilha (para mensagens de erro) */
  linha: number;
}

/** Resultado da importação de uma planilha. */
export interface ResultadoImportacao {
  /** Vínculos extraídos com sucesso */
  vinculos: VinculoEmpregaticio[];
  /** Erros encontrados durante a importação */
  erros: ErroImportacao[];
}

/** Erro encontrado ao importar uma linha da planilha. */
export interface ErroImportacao {
  linha: number;
  mensagem: string;
}
