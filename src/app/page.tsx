"use client";

import { useState, useCallback, useRef } from "react";
import {
  calcularTempoContribuicao,
  importarPlanilha,
  exportarPlanilha,
  calcularPeriodo,
} from "@/lib/contribuicao";
import type {
  VinculoEmpregaticio,
  ResultadoCalculo,
  ErroImportacao,
} from "@/lib/contribuicao";

/** Representa um vínculo na UI com nome da empresa. */
interface VinculoUI extends VinculoEmpregaticio {
  empresa: string;
}

/** Converte data YYYY-MM-DD para DD/MM/YYYY para exibição. */
function formatarDataBR(d: string): string {
  const [y, m, day] = d.split("-");
  return `${day}/${m}/${y}`;
}

/** Pad numérico para exibição (ex: 1 → "01"). */
function pad(n: number): string {
  return String(n).padStart(2, "0");
}

export default function Home() {
  // --- State ---
  const [nomeCliente, setNomeCliente] = useState("");
  const [vinculos, setVinculos] = useState<VinculoUI[]>([]);
  const [empresa, setEmpresa] = useState("");
  const [dataInicial, setDataInicial] = useState("");
  const [dataFinal, setDataFinal] = useState("");
  const [resultado, setResultado] = useState<ResultadoCalculo | null>(null);
  const [importErrors, setImportErrors] = useState<ErroImportacao[]>([]);
  const fileRef = useRef<HTMLInputElement>(null);

  // --- Recalculate whenever vinculos change ---
  const recalcular = useCallback((lista: VinculoUI[]) => {
    if (lista.length === 0) {
      setResultado(null);
      return;
    }
    const res = calcularTempoContribuicao(
      lista.map((v) => ({
        dataInicial: v.dataInicial,
        dataFinal: v.dataFinal,
      }))
    );
    setResultado(res);
  }, []);

  // --- Add vínculo ---
  const handleAdicionar = () => {
    if (!dataInicial || !dataFinal) return;
    if (dataInicial > dataFinal) {
      alert("Data Inicial não pode ser posterior à Data Final.");
      return;
    }
    const novoVinculo: VinculoUI = {
      empresa: empresa || "Sem nome",
      dataInicial,
      dataFinal,
    };
    const novaLista = [...vinculos, novoVinculo];
    setVinculos(novaLista);
    recalcular(novaLista);
    setEmpresa("");
    setDataInicial("");
    setDataFinal("");
  };

  // --- Remove vínculo ---
  const handleRemover = (index: number) => {
    const novaLista = vinculos.filter((_, i) => i !== index);
    setVinculos(novaLista);
    recalcular(novaLista);
  };

  // --- Import Excel ---
  const handleImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const buffer = await file.arrayBuffer();
    const res = importarPlanilha(buffer);

    if (res.erros.length > 0) {
      setImportErrors(res.erros);
    } else {
      setImportErrors([]);
    }

    if (res.vinculosImportados && res.vinculosImportados.length > 0) {
      const novos: VinculoUI[] = res.vinculosImportados.map((v) => ({
        empresa: v.empresa,
        dataInicial: v.dataInicial,
        dataFinal: v.dataFinal,
      }));
      const novaLista = [...vinculos, ...novos];
      setVinculos(novaLista);
      recalcular(novaLista);
    }

    // Reset file input
    if (fileRef.current) fileRef.current.value = "";
  };

  // --- Export Excel ---
  const handleExport = () => {
    if (!resultado) return;
    const buffer = exportarPlanilha(vinculos, resultado);
    const blob = new Blob([buffer as any], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    const nomeArquivo = nomeCliente
      ? `contribuicao_${nomeCliente.replace(/\s+/g, "_")}.xlsx`
      : "contribuicao_previdenciaria.xlsx";
    a.download = nomeArquivo;
    a.click();
    URL.revokeObjectURL(url);
  };

  // --- Clear all ---
  const handleLimpar = () => {
    setVinculos([]);
    setResultado(null);
    setImportErrors([]);
    setNomeCliente("");
  };

  const total = resultado?.totalNormalizado ?? { anos: 0, meses: 0, dias: 0 };

  return (
    <div className="app-container">
      <div className="main-content">
        {/* Header */}
        <header className="header">
          <h1 className="header-title">Calculadora de Tempo de Contribuição</h1>
          <div className="header-actions">
            <button className="header-btn" onClick={handleLimpar}>
              🗑️ Limpar Tudo
            </button>
          </div>
        </header>

        {/* Content */}
        <div className="page-content">
          {/* Left Panel */}
          <div className="left-panel">
            {/* Client Name */}
            <section className="client-section">
              <h2 className="client-section-title">Dados do Cliente</h2>
              <p className="client-section-subtitle">
                Informe o nome do cliente para identificar a simulação.
              </p>
              <div className="client-input-row">
                <div className="client-input-group">
                  <label htmlFor="nome-cliente">Nome do Cliente</label>
                  <input
                    id="nome-cliente"
                    type="text"
                    placeholder="Ex: João da Silva"
                    value={nomeCliente}
                    onChange={(e) => setNomeCliente(e.target.value)}
                  />
                </div>
              </div>
            </section>

            {/* Vínculos */}
            <section className="vinculos-section">
              <div className="vinculos-header">
                <h2 className="vinculos-title">Vínculos Empregatícios</h2>
              </div>
              <p className="vinculos-subtitle">
                Insira os períodos trabalhados para compor o tempo total.
              </p>

              <div className="vinculos-form">
                <div className="form-group empresa">
                  <label htmlFor="empresa">Vínculo / Empresa</label>
                  <input
                    id="empresa"
                    type="text"
                    placeholder="Ex: Advocacia X"
                    value={empresa}
                    onChange={(e) => setEmpresa(e.target.value)}
                  />
                </div>
                <div className="form-group">
                  <label htmlFor="data-inicial">Data Inicial</label>
                  <input
                    id="data-inicial"
                    type="date"
                    value={dataInicial}
                    onChange={(e) => setDataInicial(e.target.value)}
                  />
                </div>
                <div className="form-group">
                  <label htmlFor="data-final">Data Final</label>
                  <input
                    id="data-final"
                    type="date"
                    value={dataFinal}
                    onChange={(e) => setDataFinal(e.target.value)}
                  />
                </div>
                <button
                  className="btn-adicionar"
                  onClick={handleAdicionar}
                  type="button"
                >
                  ＋ Adicionar
                </button>
              </div>

              {/* Import Errors */}
              {importErrors.length > 0 && (
                <div className="import-errors" style={{ marginBottom: 16 }}>
                  <div className="import-errors-title">
                    ⚠️ Erros na importação
                  </div>
                  {importErrors.map((err, i) => (
                    <div key={i} className="import-error-item">
                      {err.linha > 0
                        ? `Linha ${err.linha}: ${err.mensagem}`
                        : err.mensagem}
                    </div>
                  ))}
                </div>
              )}

              {/* Table */}
              <div className="vinculos-table-wrapper">
                <table className="vinculos-table">
                  <thead>
                    <tr>
                      <th>Vínculo</th>
                      <th>Data Inicial</th>
                      <th>Data Final</th>
                      <th>Anos</th>
                      <th>Meses</th>
                      <th>Dias</th>
                      <th></th>
                    </tr>
                  </thead>
                  <tbody>
                    {vinculos.length === 0 ? (
                      <tr>
                        <td colSpan={7}>
                          <div className="empty-state">
                            <div className="empty-icon">📋</div>
                            Nenhum vínculo adicionado.
                            <br />
                            Adicione manualmente ou importe uma planilha.
                          </div>
                        </td>
                      </tr>
                    ) : (
                      vinculos.map((v, i) => {
                        const tempo =
                          v.dataInicial && v.dataFinal
                            ? calcularPeriodo(v.dataInicial, v.dataFinal)
                            : null;
                        return (
                          <tr key={i}>
                            <td className="empresa-name">{v.empresa}</td>
                            <td>{formatarDataBR(v.dataInicial)}</td>
                            <td>{formatarDataBR(v.dataFinal)}</td>
                            <td className="numero-col">
                              {tempo ? pad(tempo.anos) : "—"}
                            </td>
                            <td className="numero-col">
                              {tempo ? pad(tempo.meses) : "—"}
                            </td>
                            <td className="numero-col">
                              {tempo ? pad(tempo.dias) : "—"}
                            </td>
                            <td>
                              <button
                                className="btn-remover"
                                onClick={() => handleRemover(i)}
                                title="Remover"
                              >
                                ✕
                              </button>
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </section>
          </div>

          {/* Right Panel */}
          <div className="right-panel">
            {/* Result Card */}
            <div className="result-card">
              <div className="result-card-header">
                <span className="result-card-label">Resultado Consolidado</span>
                <span className="result-card-badge">📐 Cálculo Exato</span>
              </div>
              <h2 className="result-card-title">Tempo de Contribuição</h2>

              <div className="result-numbers">
                <div className="result-number-block">
                  <div className="result-number-value">{pad(total.anos)}</div>
                  <div className="result-number-label">Anos</div>
                </div>
                <div className="result-divider" />
                <div className="result-number-block">
                  <div className="result-number-value">{pad(total.meses)}</div>
                  <div className="result-number-label">Meses</div>
                </div>
                <div className="result-divider" />
                <div className="result-number-block">
                  <div className="result-number-value">{pad(total.dias)}</div>
                  <div className="result-number-label">Dias</div>
                </div>
              </div>

              <div className="result-note">
                Cálculo exato aplicando a regra previdenciária padrão: 30 dias =
                1 mês, 12 meses = 1 ano.
                {resultado?.sobreposicoes &&
                  resultado.sobreposicoes.length > 0 &&
                  ` ${resultado.sobreposicoes.length} sobreposição(ões) detectada(s) e resolvida(s).`}
              </div>
            </div>

            {/* Sobreposições */}
            {resultado?.sobreposicoes && resultado.sobreposicoes.length > 0 && (
              <div className="sobreposicao-alert">
                <div className="sobreposicao-alert-title">
                  ⚠️ Concomitância Detectada
                </div>
                {resultado.sobreposicoes.map((s, i) => (
                  <div key={i} className="sobreposicao-alert-item">
                    {formatarDataBR(s.dataInicial)} a{" "}
                    {formatarDataBR(s.dataFinal)} — tempo contado apenas uma
                    vez.
                  </div>
                ))}
              </div>
            )}

            {/* Actions */}
            <div className="action-buttons">
              <button
                className="btn-action primary"
                onClick={handleExport}
                disabled={!resultado}
              >
                📄 Exportar Relatório
              </button>

              <label className="file-import-label">
                📥 Importar Planilha
                <input
                  ref={fileRef}
                  type="file"
                  accept=".xlsx,.xls"
                  onChange={handleImport}
                />
              </label>

              <button className="btn-action ghost" onClick={handleLimpar}>
                🔄 Nova Simulação
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
