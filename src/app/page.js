"use client";

import React, { useState } from "react";
import * as XLSX from "xlsx";
import { Upload, Download, FileSpreadsheet, AlertCircle, CheckCircle2 } from "lucide-react";

export default function Home() {
  const [results, setResults] = useState([]);
  const [checkedRows, setCheckedRows] = useState({});
  const [fileName, setFileName] = useState("");
  const [processed, setProcessed] = useState(false);

  const parseItalianNumber = (val) => {
    if (val === null || val === undefined || val === "") return 0;
    if (typeof val === "number") return val;

    const str = String(val).trim();
    if (!str) return 0;

    if (str.includes(".") && str.includes(",")) {
      const num = parseFloat(str.replace(/\./g, "").replace(",", "."));
      return isNaN(num) ? 0 : num;
    }

    if (str.includes(",")) {
      const num = parseFloat(str.replace(",", "."));
      return isNaN(num) ? 0 : num;
    }

    const num = parseFloat(str);
    return isNaN(num) ? 0 : num;
  };

  const formatExcelDate = (val) => {
    if (val === null || val === undefined || val === "") return "";
    if (typeof val === "number" && val > 20000) {
      const date = new Date(Math.round((val - 25569) * 86400 * 1000));
      const day = String(date.getUTCDate()).padStart(2, "0");
      const month = String(date.getUTCMonth() + 1).padStart(2, "0");
      const year = date.getUTCFullYear();
      return `${day}/${month}/${year}`;
    }
    return String(val).trim();
  };

  const toggleRowCheck = (idx) => {
    setCheckedRows((prev) => ({
      ...prev,
      [idx]: !prev[idx],
    }));
  };

  const handleFileUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setFileName(file.name);
    setCheckedRows({});
    const reader = new FileReader();

    reader.onload = (evt) => {
      const buffer = evt.target.result;
      const uint8 = new Uint8Array(buffer);

      const textDecoder = new TextDecoder("latin1");
      const rawText = textDecoder.decode(uint8);

      let rows = [];

      const isZipXlsx = uint8[0] === 0x50 && uint8[1] === 0x4b;
      if (!isZipXlsx && rawText.includes(";")) {
        rows = rawText
          .split(/\r?\n/)
          .map((line) => line.split(";").map((cell) => cell.replace(/^"|"$/g, "").trim()));
      } else {
        const workbook = XLSX.read(uint8, { type: "array" });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        rows = XLSX.utils.sheet_to_json(firstSheet, {
          header: 1,
          defval: "",
          raw: true,
        });
      }

      const reportRows = [];

      for (let i = 0; i < rows.length; i++) {
        const row = rows[i];
        if (!row || row.length === 0) continue;

        const ditta = String(row[0] ?? "").trim();
        const matr = String(row[1] ?? "").trim();
        const nome = String(row[2] ?? "").trim();
        const dataM = formatExcelDate(row[12]);

        if (!ditta && !matr && !nome) continue;
        if (ditta.toLowerCase() === "ditta" || isNaN(Number(ditta))) continue;

        const valAG = parseItalianNumber(row[32]);

        let sumAHtoAU = 0;
        for (let colIdx = 33; colIdx <= 46; colIdx++) {
          sumAHtoAU += parseItalianNumber(row[colIdx]);
        }

        const diff = Math.round((valAG - sumAHtoAU) * 100) / 100;

        if (diff !== 0) {
          reportRows.push({
            ditta,
            matr,
            nome,
            dataM,
            differenza: diff,
          });
        }
      }

      setResults(reportRows);
      setProcessed(true);
    };

    reader.readAsArrayBuffer(file);
  };

  const handleExportExcel = () => {
    const dataToExport = results.map((r) => ({
      Ditta: r.ditta,
      "Matr.": r.matr,
      "Nome e cognome": r.nome,
      "Data (M)": r.dataM,
      "Differenza Ore (AG - Somma AH:AU)": r.differenza,
    }));

    const worksheet = XLSX.utils.json_to_sheet(dataToExport);
    worksheet["!cols"] = [{ wch: 12 }, { wch: 10 }, { wch: 35 }, { wch: 14 }, { wch: 30 }];

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Report Differenze");

    const baseName = fileName.replace(/\.[^/.]+$/, "");
    XLSX.writeFile(workbook, `Report_${baseName || "Quadrature"}.xlsx`);
  };

  return (
    <main className="max-w-5xl mx-auto p-6 md:p-10">
      <div className="bg-white rounded-2xl shadow-sm border border-slate-200 p-6 md:p-8">
        <div className="flex items-center gap-3 mb-2">
          <FileSpreadsheet className="w-8 h-8 text-emerald-600" />
          <h1 className="text-2xl font-bold text-slate-800">
            Controllo Differenze Ore (AG − Somma AH:AU)
          </h1>
        </div>
        <p className="text-slate-600 mb-6">
          Carica il file Excel o CSV: il sistema calcolerà{" "}
          <code className="bg-slate-100 px-1.5 py-0.5 rounded text-sm">AG - SOMMA(AH:AU)</code>{" "}
          per ogni riga, mostrando ed esportando solo le righe con risultato diverso da zero.
        </p>

        <label className="flex flex-col items-center justify-center w-full h-40 border-2 border-dashed border-slate-300 rounded-xl cursor-pointer bg-slate-50 hover:bg-slate-100 transition">
          <div className="flex flex-col items-center justify-center pt-5 pb-6">
            <Upload className="w-10 h-10 text-slate-400 mb-2" />
            <p className="text-sm text-slate-700 font-medium">
              {fileName ? `File caricato: ${fileName}` : "Clicca per selezionare il file Excel (.xlsx, .xls, .csv)"}
            </p>
            <p className="text-xs text-slate-500 mt-1">
              Elaborazione locale nel browser — nessun dato viene inviato online
            </p>
          </div>
          <input
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleFileUpload}
            className="hidden"
          />
        </label>

        {processed && (
          <div className="mt-8">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 mb-4">
              <div>
                <div className="flex items-center gap-2">
                  {results.length > 0 ? (
                    <>
                      <AlertCircle className="w-5 h-5 text-amber-600" />
                      <span className="font-semibold text-slate-800">
                        Trovate {results.length} righe con differenza diversa da 0
                      </span>
                    </>
                  ) : (
                    <>
                      <CheckCircle2 className="w-5 h-5 text-emerald-600" />
                      <span className="font-semibold text-emerald-700">
                        Nessuna differenza trovata: tutte le righe restituiscono 0!
                      </span>
                    </>
                  )}
                </div>
                {results.length > 0 && (
                  <p className="text-xs text-slate-500 mt-1">
                    Suggerimento: clicca su una riga per evidenziarla in grigio come già controllata.
                  </p>
                )}
              </div>

              {results.length > 0 && (
                <button
                  onClick={handleExportExcel}
                  className="inline-flex items-center gap-2 bg-emerald-600 hover:bg-emerald-700 text-white font-medium px-4 py-2 rounded-lg transition shadow-sm"
                >
                  <Download className="w-4 h-4" />
                  Scarica Report Excel
                </button>
              )}
            </div>

            {results.length > 0 && (
              <div className="overflow-x-auto border border-slate-200 rounded-xl">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-100 border-b border-slate-200 text-xs uppercase text-slate-600">
                      <th className="py-3 px-4 font-semibold">Ditta (A)</th>
                      <th className="py-3 px-4 font-semibold">Matr. (B)</th>
                      <th className="py-3 px-4 font-semibold">Nome e cognome (C)</th>
                      <th className="py-3 px-4 font-semibold">Data (M)</th>
                      <th className="py-3 px-4 font-semibold text-right">
                        Risultato (AG − AH:AU)
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200 text-sm">
                    {results.map((item, idx) => {
                      const isChecked = !!checkedRows[idx];
                      return (
                        <tr
                          key={idx}
                          onClick={() => toggleRowCheck(idx)}
                          title="Clicca per segnare/deselezionare come controllata"
                          className={`cursor-pointer select-none transition-colors ${
                            isChecked
                              ? "bg-slate-100 text-slate-400"
                              : "hover:bg-slate-50 text-slate-800"
                          }`}
                        >
                          <td className="py-2.5 px-4 font-mono">{item.ditta}</td>
                          <td className="py-2.5 px-4 font-mono">{item.matr}</td>
                          <td className="py-2.5 px-4 font-medium">{item.nome}</td>
                          <td className="py-2.5 px-4 font-mono">{item.dataM}</td>
                          <td
                            className={`py-2.5 px-4 font-mono font-semibold text-right ${
                              isChecked
                                ? "text-slate-400"
                                : item.differenza > 0
                                ? "text-amber-600"
                                : "text-red-600"
                            }`}
                          >
                            {item.differenza.toLocaleString("it-IT", {
                              minimumFractionDigits: 2,
                              maximumFractionDigits: 2,
                            })}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}
      </div>
    </main>
  );
}
