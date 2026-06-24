"use client";

import { useState, useCallback } from "react";
import * as XLSX from "xlsx";

interface Cabecalho {
  dataHora: string;  // ex: "17/06/2026 14:39:51"
  periodo: string;   // ex: "16/06/2026 A 16/06/2026"
  filial: string;    // ex: "0002-ORIGINAL."
}

interface FuncionarioRow {
  cracha: string;
  nome: string;
  rec_vj: number;
  man_fp: number;
  rec_rq: number;
  rec_oc: number;
  man_rq: number;
  ent_rq: number;
  dig_rq: number;
  dig_oc: number;
  total: number;
  invalido: boolean;
}

type ColKey = "data" | "cracha" | "nome" | "rec_vj" | "man_fp" | "rec_rq" | "rec_oc" | "man_rq" | "ent_rq" | "dig_rq" | "dig_oc" | "total";

const ALL_COLUMNS: { key: ColKey; label: string; defaultOn: boolean; numeric: boolean }[] = [
  { key: "data",    label: "DATA",                defaultOn: true,  numeric: false },
  { key: "cracha",  label: "N. CRACHÁ",           defaultOn: true,  numeric: false },
  { key: "nome",    label: "NOME DO FUNCIONÁRIO", defaultOn: true,  numeric: false },
  { key: "rec_vj",  label: "REC.VJ",              defaultOn: false, numeric: true  },
  { key: "man_fp",  label: "MAN.FP",              defaultOn: false, numeric: true  },
  { key: "rec_rq",  label: "REC.RQ",              defaultOn: false, numeric: true  },
  { key: "rec_oc",  label: "REC.OC",              defaultOn: false, numeric: true  },
  { key: "man_rq",  label: "MAN.RQ",              defaultOn: false, numeric: true  },
  { key: "ent_rq",  label: "ENT.RQ",              defaultOn: false, numeric: true  },
  { key: "dig_rq",  label: "DIG.RQ",              defaultOn: true,  numeric: true  },
  { key: "dig_oc",  label: "DIG.OC",              defaultOn: true,  numeric: true  },
  { key: "total",   label: "TOTAL",               defaultOn: false, numeric: true  },
];

function parseCabecalho(content: string): Cabecalho {
  const dataHora = content.match(/(\d{2}\/\d{2}\/\d{4}\s+\d{2}:\d{2}:\d{2})/)?.[1]?.trim() ?? "";
  const periodo  = content.match(/(\d{2}\/\d{2}\/\d{4}\s+A\s+\d{2}\/\d{2}\/\d{4})/)?.[1]?.trim() ?? "";
  const filial   = content.match(/Filial:\s*(.+?)[\r\n]/)?.[1]?.trim() ?? "";
  return { dataHora, periodo, filial };
}

function parseTxt(content: string): FuncionarioRow[] {
  const lines = content.split("\n");
  const rows: FuncionarioRow[] = [];

  for (const line of lines) {
    // Colunas: CRACHA NOME REC.VJ MAN.FP REC.RQ REC.OC MAN.RQ ENT.RQ DIG.RQ DIG.OC TOTAL
    const match = line.match(/^(\d{8})\s+(.+?)\s{2,}(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)/);
    if (match) {
      const cracha = match[1];
      const nome = match[2].trim().replace(/\s{2,}/g, " ");
      const invalido = /^0+$/.test(cracha);
      rows.push({
        cracha,
        nome,
        rec_vj: parseInt(match[3], 10),
        man_fp: parseInt(match[4], 10),
        rec_rq: parseInt(match[5], 10),
        rec_oc: parseInt(match[6], 10),
        man_rq: parseInt(match[7], 10),
        ent_rq: parseInt(match[8], 10),
        dig_rq: parseInt(match[9], 10),
        dig_oc: parseInt(match[10], 10),
        total:  parseInt(match[11], 10),
        invalido,
      });
    }
  }

  return rows;
}

function getCellValue(row: FuncionarioRow, key: ColKey, removerZeros: boolean, dataFormatada: string): string | number {
  if (key === "data")   return dataFormatada;
  if (key === "cracha") return removerZeros ? String(parseInt(row.cracha, 10)) : row.cracha;
  return row[key as keyof FuncionarioRow] as string | number;
}

function exportToExcel(
  rows: FuncionarioRow[],
  filename: string,
  removerZeros: boolean,
  ocultarInvalidos: boolean,
  activeCols: ColKey[],
  cabecalho: Cabecalho | null,
) {
  const filtered = ocultarInvalidos ? rows.filter((r) => !r.invalido) : rows;
  const cols = ALL_COLUMNS.filter((c) => activeCols.includes(c.key));

  // Data no formato dd/mm/aa a partir do cabeçalho
  const dataCompleta = cabecalho?.dataHora?.split(" ")[0] ?? ""; // "17/06/2026"
  const dataFormatada = dataCompleta.length === 10
    ? `${dataCompleta.slice(0, 6)}${dataCompleta.slice(8)}` // "17/06/26"
    : dataCompleta;

  const header = cols.map((c) => c.label);
  const dataRows = filtered.map((r) => cols.map((c) => getCellValue(r, c.key, removerZeros, dataFormatada)));

  let totalLabelPlaced = false;
  const totalRow = cols.map((c) => {
    if (!c.numeric) {
      if (!totalLabelPlaced) { totalLabelPlaced = true; return "TOTAL"; }
      return "";
    }
    return filtered.reduce((s, r) => s + (r[c.key as keyof FuncionarioRow] as number), 0);
  });

  // Linhas de cabeçalho do relatório (sem a data — agora está na coluna)
  const metaRows: (string | number)[][] = [];
  if (cabecalho?.dataHora) metaRows.push([`Emitido em: ${cabecalho.dataHora}`]);
  if (cabecalho?.periodo)  metaRows.push([`Período: ${cabecalho.periodo}`]);
  if (cabecalho?.filial)   metaRows.push([`Filial: ${cabecalho.filial}`]);
  if (metaRows.length)     metaRows.push([]);

  const ws = XLSX.utils.aoa_to_sheet([...metaRows, header, ...dataRows, totalRow]);
  ws["!cols"] = cols.map((c) => ({ wch: c.key === "nome" ? 32 : c.key === "cracha" ? 12 : c.key === "data" ? 10 : 10 }));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Produtividade");
  const filial  = cabecalho?.filial?.replace(/[\\/:*?"<>|]/g, "").trim() ?? "";
  const [data, hora] = (cabecalho?.dataHora ?? "").split(" ");
  const horaFmt = (hora ?? "").replace(/:/g, "-");
  const exportName = [filial, data, horaFmt].filter(Boolean).join(" - ") + ".xlsx";
  XLSX.writeFile(wb, exportName || filename.replace(/\.txt$/i, ".xlsx"));
}

export default function Home() {
  const [rows, setRows] = useState<FuncionarioRow[]>([]);
  const [cabecalho, setCabecalho] = useState<Cabecalho | null>(null);
  const [filename, setFilename] = useState("");
  const [dragging, setDragging] = useState(false);
  const [error, setError] = useState("");
  function loadPref<T>(key: string, fallback: T): T {
    try {
      const v = localStorage.getItem(key);
      return v !== null ? JSON.parse(v) : fallback;
    } catch { return fallback; }
  }
  function savePref(key: string, value: unknown) {
    try { localStorage.setItem(key, JSON.stringify(value)); } catch { /* noop */ }
  }

  const [removerZeros, setRemoverZerosRaw] = useState(() =>
    loadPref("opt_removerZeros", true)
  );
  const [ocultarInvalidos, setOcultarInvalidosRaw] = useState(() =>
    loadPref("opt_ocultarInvalidos", true)
  );
  const [activeCols, setActiveColsRaw] = useState<ColKey[]>(() =>
    loadPref("opt_activeCols", ALL_COLUMNS.filter((c) => c.defaultOn).map((c) => c.key))
  );

  const setRemoverZeros = (v: boolean) => { setRemoverZerosRaw(v); savePref("opt_removerZeros", v); };
  const setOcultarInvalidos = (v: boolean) => { setOcultarInvalidosRaw(v); savePref("opt_ocultarInvalidos", v); };
  const toggleCol = (key: ColKey) =>
    setActiveColsRaw((prev) => {
      const next = prev.includes(key) ? prev.filter((k) => k !== key) : [...prev, key];
      savePref("opt_activeCols", next);
      return next;
    });

  const visibleRows = ocultarInvalidos ? rows.filter((r) => !r.invalido) : rows;
  const activeDefs = ALL_COLUMNS.filter((c) => activeCols.includes(c.key));
  const formatCracha = (c: string) => removerZeros ? String(parseInt(c, 10)) : c;
  const dataCompleta = cabecalho?.dataHora?.split(" ")[0] ?? "";
  const dataFormatada = dataCompleta.length === 10
    ? `${dataCompleta.slice(0, 6)}${dataCompleta.slice(8)}`
    : dataCompleta;

  const processFile = (file: File) => {
    if (!file.name.toLowerCase().endsWith(".txt")) {
      setError("Por favor, selecione um arquivo .txt");
      return;
    }
    setError("");
    setFilename(file.name);
    const reader = new FileReader();
    reader.onload = (e) => {
      const content = e.target?.result as string;
      const parsed = parseTxt(content);
      if (parsed.length === 0)
        setError("Nenhum funcionário encontrado. Verifique o formato do arquivo.");
      setRows(parsed);
      setCabecalho(parseCabecalho(content));
    };
    reader.readAsText(file, "latin1");
  };

  const onFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) processFile(file);
  };

  const onDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) processFile(file);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  return (
    <main className="min-h-screen bg-gray-50 flex flex-col items-center py-12 px-4">
      <div className="w-full max-w-5xl">
        <div className="mb-8 text-center">
          <h1 className="text-3xl font-bold text-gray-800">Conversor de Produtividade</h1>
          {cabecalho ? (
            <p className="text-gray-600 mt-2 font-medium">
              {[cabecalho.filial, cabecalho.periodo, cabecalho.dataHora.split(" ")[1]]
                .filter(Boolean)
                .join(" — ")}
            </p>
          ) : (
            <p className="text-gray-500 mt-2">
              Faça upload do Relatório de Produtividade (.txt) e exporte para Excel
            </p>
          )}
        </div>

        {/* Upload Area */}
        <div
          className={`border-2 border-dashed rounded-xl p-10 text-center cursor-pointer transition-colors ${
            dragging ? "border-blue-500 bg-blue-50" : "border-gray-300 bg-white hover:border-blue-400"
          }`}
          onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
          onDragLeave={() => setDragging(false)}
          onDrop={onDrop}
          onClick={() => document.getElementById("fileInput")?.click()}
        >
          <input id="fileInput" type="file" accept=".txt" className="hidden" onChange={onFileChange} />
          <div className="flex flex-col items-center gap-3">
            <svg className="w-12 h-12 text-gray-400" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={1.5}
                d="M9 13h6m-3-3v6m5 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z" />
            </svg>
            <p className="text-gray-600 font-medium">
              {filename ? filename : "Arraste o arquivo aqui ou clique para selecionar"}
            </p>
            <p className="text-gray-400 text-sm">Apenas arquivos .txt</p>
          </div>
        </div>

        {cabecalho && (
          <div className="mt-4 bg-white rounded-xl shadow px-5 py-4 flex flex-wrap gap-x-8 gap-y-1 text-sm text-gray-600">
            <span><span className="font-semibold text-gray-800">Emitido em:</span> {cabecalho.dataHora}</span>
            <span><span className="font-semibold text-gray-800">Período:</span> {cabecalho.periodo}</span>
            {cabecalho.filial && (
              <span><span className="font-semibold text-gray-800">Filial:</span> {cabecalho.filial}</span>
            )}
          </div>
        )}

        {error && (
          <div className="mt-4 p-3 bg-red-50 border border-red-200 rounded-lg text-red-600 text-sm">
            {error}
          </div>
        )}

        {rows.length > 0 && (
          <div className="mt-8 flex flex-col gap-6">

            {/* Options panel */}
            <div className="bg-white rounded-xl shadow p-5 flex flex-col gap-4">

              {/* Colunas */}
              <div>
                <p className="text-sm font-semibold text-gray-700 mb-2">Colunas a exportar</p>
                <div className="flex flex-wrap gap-x-5 gap-y-2">
                  {ALL_COLUMNS.map((col) => (
                    <label key={col.key} className="flex items-center gap-1.5 text-sm text-gray-600 cursor-pointer select-none">
                      <input
                        type="checkbox"
                        checked={activeCols.includes(col.key)}
                        onChange={() => toggleCol(col.key)}
                        className="w-4 h-4 accent-blue-600"
                      />
                      {col.label}
                    </label>
                  ))}
                </div>
              </div>

              <div className="border-t border-gray-100" />

              {/* Outras opções */}
              <div>
                <p className="text-sm font-semibold text-gray-700 mb-2">Outras opções</p>
                <div className="flex flex-col gap-2">
                  <label className="flex items-center gap-2 text-sm text-gray-600 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={ocultarInvalidos}
                      onChange={(e) => setOcultarInvalidos(e.target.checked)}
                      className="w-4 h-4 accent-blue-600"
                    />
                    Ocultar funcionários não cadastrados (crachá 00000000)
                  </label>
                  <label className="flex items-center gap-2 text-sm text-gray-600 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={removerZeros}
                      onChange={(e) => setRemoverZeros(e.target.checked)}
                      className="w-4 h-4 accent-blue-600"
                    />
                    Remover zeros do número do crachá
                    <span className="text-gray-400">({removerZeros ? "ex: 139" : "ex: 00000139"})</span>
                  </label>
                </div>
              </div>
            </div>

            {/* Table header + export button */}
            <div className="flex items-center justify-between">
              <h2 className="text-lg font-semibold text-gray-700">
                {visibleRows.length} funcionário{visibleRows.length !== 1 ? "s" : ""} exibido{visibleRows.length !== 1 ? "s" : ""}
                {rows.length !== visibleRows.length && (
                  <span className="text-sm font-normal text-gray-400 ml-2">
                    ({rows.length - visibleRows.length} não cadastrado{rows.length - visibleRows.length !== 1 ? "s" : ""} oculto{rows.length - visibleRows.length !== 1 ? "s" : ""})
                  </span>
                )}
              </h2>
              <button
                onClick={() => exportToExcel(rows, filename || "produtividade.xlsx", removerZeros, ocultarInvalidos, activeCols, cabecalho)}
                disabled={activeCols.length === 0}
                className="flex items-center gap-2 bg-green-600 hover:bg-green-700 disabled:bg-gray-300 disabled:cursor-not-allowed text-white font-medium px-5 py-2.5 rounded-lg transition-colors"
              >
                <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2}
                    d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" />
                </svg>
                Exportar Excel
              </button>
            </div>

            {/* Preview table */}
            {activeCols.length === 0 ? (
              <div className="bg-yellow-50 border border-yellow-200 rounded-lg p-4 text-yellow-700 text-sm">
                Selecione ao menos uma coluna para visualizar e exportar.
              </div>
            ) : (
              <div className="bg-white rounded-xl shadow overflow-x-auto">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="bg-gray-800 text-white">
                      {activeDefs.map((col) => (
                        <th
                          key={col.key}
                          className={`px-4 py-3 font-semibold ${col.numeric ? "text-center" : "text-left"}`}
                        >
                          {col.label}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {visibleRows.map((row, i) => (
                      <tr key={i} className={i % 2 === 0 ? "bg-white" : "bg-gray-50"}>
                        {activeDefs.map((col) => (
                          <td
                            key={col.key}
                            className={`px-4 py-2.5 ${col.key === "cracha" ? "font-mono text-gray-600" : col.numeric ? "text-center font-medium text-gray-700" : "text-gray-800"}`}
                          >
                            {col.key === "data" ? dataFormatada : col.key === "cracha" ? formatCracha(row.cracha) : row[col.key as keyof FuncionarioRow] as string | number}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr className="bg-gray-100 font-semibold border-t-2 border-gray-300">
                      {activeDefs.map((col, i) => {
                        if (!col.numeric) {
                          return (
                            <td key={col.key} className="px-4 py-3">
                              {i === 0 ? "TOTAL" : ""}
                            </td>
                          );
                        }
                        return (
                          <td key={col.key} className="px-4 py-3 text-center text-gray-700">
                            {visibleRows.reduce((s, r) => s + (r[col.key as keyof FuncionarioRow] as number), 0)}
                          </td>
                        );
                      })}
                    </tr>
                  </tfoot>
                </table>
              </div>
            )}
          </div>
        )}
      </div>
    </main>
  );
}
