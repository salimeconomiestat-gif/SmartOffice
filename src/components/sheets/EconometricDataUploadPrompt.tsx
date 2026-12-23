import React, { useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import { UploadCloud, FileSpreadsheet, Sparkles, CheckCircle2, AlertCircle } from 'lucide-react';
import { colIndexToLetter } from '../../engines/formulaEngine';
import type { SheetTab, XlsxContent } from '../../types/office';

interface EconometricDataUploadPromptProps {
  compact?: boolean;
  reason?: string;
  onImportWorkbook?: (next: XlsxContent) => void;
  onLoaded?: (summary: { sheetName: string; rows: number; cols: number }) => void;
}

export function buildIllustrativeMacroWorkbook(): XlsxContent {
  const headers = ['Year', 'Region', 'GDP_Index', 'Oil_Price', 'Inflation_Pct', 'Investment_Pct', 'Exports_Index'];
  const data: Array<Array<string | number>> = [
    [2008, 'North', 100.0, 97.3, 4.9, 24.2, 92.5],
    [2009, 'North', 101.6, 61.7, 5.7, 25.1, 84.3],
    [2010, 'North', 105.2, 79.5, 3.9, 26.4, 91.0],
    [2011, 'North', 108.3, 111.3, 4.5, 27.0, 98.4],
    [2012, 'North', 112.0, 111.7, 8.9, 27.8, 102.1],
    [2013, 'North', 115.1, 108.6, 3.3, 28.3, 105.6],
    [2014, 'East', 119.4, 99.0, 2.9, 29.1, 108.2],
    [2015, 'East', 123.8, 52.4, 4.8, 30.2, 96.4],
    [2016, 'East', 127.7, 43.7, 6.4, 29.5, 93.8],
    [2017, 'East', 129.4, 54.2, 5.6, 28.9, 97.9],
    [2018, 'East', 131.0, 71.3, 4.3, 29.8, 104.5],
    [2019, 'East', 132.3, 64.2, 2.0, 30.4, 107.2],
    [2020, 'South', 125.6, 41.8, 2.4, 26.8, 89.6],
    [2021, 'South', 129.9, 70.9, 7.2, 27.9, 101.3],
    [2022, 'South', 134.6, 100.9, 9.3, 29.4, 115.8],
    [2023, 'South', 140.1, 82.6, 9.1, 31.2, 121.4],
    [2024, 'South', 145.4, 80.5, 5.4, 32.5, 126.9],
    [2025, 'South', 150.8, 76.2, 4.1, 33.7, 132.2],
  ];
  const cells: SheetTab['cells'] = {};
  headers.forEach((h, c) => {
    cells[`${colIndexToLetter(c)}1`] = {
      raw: h,
      bold: true,
      bgColor: '#07152F',
      textColor: '#FFFFFF',
    };
  });
  data.forEach((row, r) => {
    row.forEach((val, c) => {
      cells[`${colIndexToLetter(c)}${r + 2}`] = { raw: String(val) };
    });
  });
  return {
    activeSheetId: 's1',
    sheets: [
      {
        id: 's1',
        name: 'Macro_Sample_Data',
        cells,
        conditionalRules: [],
        chart: {
          title: 'GDP Index vs Oil Price (Illustrative Sample)',
          type: 'line',
          labelCol: 0,
          valueCols: [2, 3],
          startRow: 2,
          endRow: data.length + 1,
        },
      },
    ],
  };
}

export const EconometricDataUploadPrompt: React.FC<EconometricDataUploadPromptProps> = ({
  compact = false,
  reason,
  onImportWorkbook,
  onLoaded,
}) => {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [status, setStatus] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  const parseAndLoadFile = async (file: File) => {
    setError(null);
    setStatus(null);
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const firstSheet = wb.SheetNames[0];
      if (!firstSheet) throw new Error('The uploaded file does not contain any worksheet.');
      const rows = XLSX.utils.sheet_to_json<Array<string | number>>(wb.Sheets[firstSheet], { header: 1 });
      const nonEmptyRows = rows.filter((r) => Array.isArray(r) && r.some((v) => v !== undefined && v !== null && String(v).trim() !== ''));
      if (nonEmptyRows.length < 5) {
        throw new Error(`Found only ${nonEmptyRows.length} non-empty rows. Please upload a dataset with a header row and at least 4 data observations.`);
      }
      const maxCols = Math.min(20, Math.max(...nonEmptyRows.map((r) => r.length)));
      const cells: SheetTab['cells'] = {};
      nonEmptyRows.slice(0, 500).forEach((row, r) => {
        row.slice(0, maxCols).forEach((val, c) => {
          cells[`${colIndexToLetter(c)}${r + 1}`] = {
            raw: val === undefined || val === null ? '' : String(val),
            bold: r === 0,
            ...(r === 0 ? { bgColor: '#07152F', textColor: '#FFFFFF' } : {}),
          };
        });
      });

      const nextWb: XlsxContent = {
        activeSheetId: 's1',
        sheets: [
          {
            id: 's1',
            name: firstSheet.slice(0, 28) || 'Imported_Data',
            cells,
            conditionalRules: [],
          },
        ],
      };

      onImportWorkbook?.(nextWb);
      setStatus(`Loaded "${firstSheet}" (${nonEmptyRows.length - 1} rows × ${maxCols} cols) into Active Sheet.`);
      onLoaded?.({ sheetName: firstSheet, rows: nonEmptyRows.length - 1, cols: maxCols });
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to parse file. Please upload a valid CSV, TSV, XLSX, or XLS file.');
    }
  };

  const handleLoadSample = () => {
    setError(null);
    const sampleWb = buildIllustrativeMacroWorkbook();
    onImportWorkbook?.(sampleWb);
    setStatus('Loaded illustrative macro dataset (18 rows × 7 cols) into Active Sheet.');
    onLoaded?.({ sheetName: 'Macro_Sample_Data', rows: 18, cols: 7 });
  };

  return (
    <div
      onDragOver={(e) => {
        e.preventDefault();
        setDragging(true);
      }}
      onDragLeave={() => setDragging(false)}
      onDrop={(e) => {
        e.preventDefault();
        setDragging(false);
        const file = e.dataTransfer.files?.[0];
        if (file) void parseAndLoadFile(file);
      }}
      className={`rounded-xl border-2 border-dashed transition ${
        dragging
          ? 'border-indigo-500 bg-indigo-50/70 dark:bg-indigo-950/40'
          : 'border-amber-400 bg-amber-50/60 dark:bg-amber-950/20'
      } ${compact ? 'p-3.5 space-y-2.5' : 'p-6 space-y-4 text-center'}`}
    >
      <input
        ref={inputRef}
        type="file"
        accept=".csv,.tsv,.xlsx,.xls"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void parseAndLoadFile(f);
          e.target.value = '';
        }}
      />

      <div className={`flex ${compact ? 'items-start gap-2.5 text-start' : 'flex-col items-center gap-2'}`}>
        <div className="w-10 h-10 rounded-full bg-indigo-100 dark:bg-indigo-900/50 text-indigo-600 dark:text-sky-300 flex items-center justify-center shrink-0">
          <UploadCloud className="w-5 h-5" />
        </div>
        <div className="space-y-1">
          <h4 className="text-sm font-bold text-slate-900 dark:text-slate-100">
            Data Required — Upload Your Dataset to Run Analysis
          </h4>
          <p className="text-xs text-slate-600 dark:text-slate-300">
            {reason ||
              'No sufficient numeric dataset was found in the active sheet. Upload an Excel (.xlsx / .xls), CSV, or TSV file here — it loads directly into Smart Sheets and syncs with all econometric models and curves.'}
          </p>
        </div>
      </div>

      <div className={`flex flex-wrap gap-2 ${compact ? 'justify-start' : 'justify-center'}`}>
        <button
          type="button"
          onClick={() => inputRef.current?.click()}
          className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-bold transition cursor-pointer"
        >
          <FileSpreadsheet className="w-4 h-4" /> Upload Excel / CSV / TSV
        </button>
        {onImportWorkbook && (
          <button
            type="button"
            onClick={handleLoadSample}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-[#07152F] hover:bg-slate-800 text-[#F5B942] text-xs font-semibold transition cursor-pointer"
          >
            <Sparkles className="w-3.5 h-3.5" /> Load Illustrative Sample to Sheet (18 rows)
          </button>
        )}
      </div>

      <div className="text-[10.5px] text-slate-500 dark:text-slate-400">
        Drag &amp; drop supported • Row 1 = column headers • Minimum 4 numeric observations (≥ 8 recommended for ADF/ARDL/VAR).
      </div>

      {status && (
        <div className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800 text-xs px-3 py-1.5 font-medium">
          <CheckCircle2 className="w-3.5 h-3.5 shrink-0" /> {status}
        </div>
      )}
      {error && (
        <div className="inline-flex items-center gap-1.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-xs px-3 py-1.5 font-medium">
          <AlertCircle className="w-3.5 h-3.5 shrink-0" /> {error}
        </div>
      )}
    </div>
  );
};
