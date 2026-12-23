import React, { useEffect, useState } from 'react';
import {
  Database,
  Play,
  Sparkles,
  Download,
  History,
  Table2,
  ShieldCheck,
  Terminal,
} from 'lucide-react';
import type {
  DocModuleType,
  DocumentContent,
  SqlQueryHistoryItem,
  XlsxContent,
  CellData,
} from '../types/office';
import { makeCellRef } from '../engines/formulaEngine';

interface DatabaseStudioProps {
  aiModel: string;
  onCreateDoc: (title: string, type: DocModuleType, content: DocumentContent) => Promise<void>;
}

interface SchemaTable {
  table: string;
  columns: Array<{ name: string; type: string; pk: boolean }>;
  rowCount: number;
}

const SAMPLE_QUERIES: Record<'workspace_ro' | 'sandbox_rw', Array<{ label: string; sql: string }>> = {
  workspace_ro: [
    {
      label: 'List Workspace Files',
      sql: 'SELECT id, title, type, folder, word_count, updated_at FROM documents ORDER BY updated_at DESC;',
    },
    {
      label: 'Research References',
      sql: 'SELECT citation_key, authors, year, journal FROM research_references ORDER BY year DESC;',
    },
    {
      label: 'Task Backlog Summary',
      sql: 'SELECT status, priority, COUNT(*) AS total FROM workspace_tasks GROUP BY status, priority;',
    },
  ],
  sandbox_rw: [
    {
      label: 'Regional Indicators',
      sql: 'SELECT region, year, gdp_growth_pct, digital_index, exports_usd_m FROM regional_indicators ORDER BY digital_index DESC;',
    },
    {
      label: 'Regional Averages',
      sql: 'SELECT region, ROUND(AVG(gdp_growth_pct), 2) AS avg_gdp_pct, ROUND(AVG(digital_index), 1) AS avg_digital_idx, SUM(exports_usd_m) AS total_exports_m FROM regional_indicators GROUP BY region;',
    },
    {
      label: 'Create & Insert Example',
      sql: "INSERT INTO regional_indicators (region, year, gdp_growth_pct, digital_index, exports_usd_m) VALUES ('Oran Industrial Hub', 2026, 4.9, 68.4, 312.5);\nSELECT * FROM regional_indicators ORDER BY id DESC LIMIT 5;",
    },
  ],
};

export const DatabaseStudio: React.FC<DatabaseStudioProps> = ({ aiModel, onCreateDoc }) => {
  const [target, setTarget] = useState<'workspace_ro' | 'sandbox_rw'>('sandbox_rw');
  const [schema, setSchema] = useState<SchemaTable[]>([]);
  const [history, setHistory] = useState<SqlQueryHistoryItem[]>([]);
  const [sqlText, setSqlText] = useState<string>(SAMPLE_QUERIES.sandbox_rw[0].sql);
  const [columns, setColumns] = useState<string[]>([]);
  const [rows, setRows] = useState<Array<Record<string, unknown>>>([]);
  const [durationMs, setDurationMs] = useState<number | null>(null);
  const [changesCount, setChangesCount] = useState<number>(0);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [running, setRunning] = useState(false);

  // Natural language to SQL
  const [nlPrompt, setNlPrompt] = useState('');
  const [nlExplanation, setNlExplanation] = useState<string | null>(null);
  const [nlLoading, setNlLoading] = useState(false);

  const loadSchemaAndHistory = async (activeTarget: 'workspace_ro' | 'sandbox_rw') => {
    try {
      const [schemaRes, histRes] = await Promise.all([
        fetch(`/api/db/schema?target=${activeTarget}`),
        fetch('/api/db/history'),
      ]);
      if (schemaRes.ok) {
        const sData = await schemaRes.json();
        setSchema(sData.tables || []);
      }
      if (histRes.ok) {
        const hData = await histRes.json();
        setHistory(hData.history || []);
      }
    } catch {
      // ignore transient startup polling error
    }
  };

  useEffect(() => {
    void loadSchemaAndHistory(target);
  }, [target]);

  const switchTarget = (nextTarget: 'workspace_ro' | 'sandbox_rw') => {
    setTarget(nextTarget);
    setSqlText(SAMPLE_QUERIES[nextTarget][0].sql);
    setColumns([]);
    setRows([]);
    setErrorMsg(null);
    setDurationMs(null);
  };

  const runSql = async (overrideSql?: string) => {
    const query = (overrideSql ?? sqlText).trim();
    if (!query) return;
    setRunning(true);
    setErrorMsg(null);
    try {
      const res = await fetch('/api/db/query', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ target, sql: query }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'SQL execution failed');
      setColumns(data.columns || []);
      setRows(data.rows || []);
      setDurationMs(data.durationMs ?? 0);
      setChangesCount(data.changes ?? 0);
      await loadSchemaAndHistory(target);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'SQL execution failed');
    } finally {
      setRunning(false);
    }
  };

  const handleGenerateSql = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!nlPrompt.trim()) return;
    setNlLoading(true);
    setErrorMsg(null);
    try {
      const res = await fetch('/api/ai/sql', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ prompt: nlPrompt, target, model: aiModel }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'AI SQL translation failed');
      if (data.sql) setSqlText(data.sql);
      setNlExplanation(data.explanation || null);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'AI SQL translation failed');
    } finally {
      setNlLoading(false);
    }
  };

  const exportResultsToExcel = async () => {
    if (!columns.length || !rows.length) return;
    const cells: Record<string, CellData> = {};
    columns.forEach((col, cIdx) => {
      cells[makeCellRef(cIdx, 1)] = { raw: col, bold: true };
    });
    rows.slice(0, 60).forEach((row, rIdx) => {
      columns.forEach((col, cIdx) => {
        const val = row[col];
        const isNum = typeof val === 'number';
        cells[makeCellRef(cIdx, rIdx + 2)] = {
          raw: val === null || val === undefined ? '' : String(val),
          format: isNum ? 'number' : 'general',
          align: isNum ? 'right' : 'left',
        };
      });
    });

    const content: XlsxContent = {
      activeSheetId: 'sheet-sql',
      sheets: [
        {
          id: 'sheet-sql',
          name: 'SQL Export',
          cells,
          conditionalRules: [],
          chart:
            columns.length >= 2
              ? {
                  type: 'column',
                  title: 'SQL Query Result',
                  labelCol: 0,
                  valueCols: [1],
                  startRow: 2,
                  endRow: Math.min(rows.length + 1, 12),
                }
              : undefined,
        },
      ],
    };

    await onCreateDoc(`SQL Export (${target === 'sandbox_rw' ? 'Sandbox' : 'Workspace'})`, 'xlsx', content);
  };

  return (
    <div className="flex-1 flex flex-col lg:flex-row min-h-0 bg-slate-50 dark:bg-slate-950 overflow-hidden">
      {/* Schema Browser & History */}
      <aside className="w-full lg:w-72 border-b lg:border-b-0 lg:border-e border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex flex-col overflow-hidden shrink-0">
        <div className="p-4 border-b border-slate-200 dark:border-slate-800 space-y-2.5">
          <div className="flex items-center gap-2 text-xs font-semibold text-slate-800 dark:text-slate-100">
            <Database className="w-4 h-4 text-blue-600" />
            SQLite Database Studio
          </div>
          <div className="grid grid-cols-2 gap-1.5 text-xs">
            <button
              type="button"
              onClick={() => switchTarget('sandbox_rw')}
              className={`px-2 py-1.5 rounded border font-medium whitespace-nowrap ${
                target === 'sandbox_rw'
                  ? 'bg-slate-900 dark:bg-blue-600 text-white border-transparent'
                  : 'border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300'
              }`}
            >
              Sandbox (RW)
            </button>
            <button
              type="button"
              onClick={() => switchTarget('workspace_ro')}
              className={`px-2 py-1.5 rounded border font-medium whitespace-nowrap ${
                target === 'workspace_ro'
                  ? 'bg-slate-900 dark:bg-blue-600 text-white border-transparent'
                  : 'border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300'
              }`}
            >
              Workspace (RO)
            </button>
          </div>
          <div className="flex items-center gap-1.5 text-[11px] text-slate-500">
            <ShieldCheck className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
            <span>
              {target === 'sandbox_rw'
                ? 'Full SQL DDL/DML enabled on sandbox_studio.db'
                : 'Read-only SELECT/PRAGMA protection on SmartOffice+ Workspace DB'}
            </span>
          </div>
        </div>

        <div className="flex-1 overflow-y-auto p-3 space-y-4">
          <div>
            <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-400 mb-2">
              Tables ({schema.length})
            </div>
            <div className="space-y-2">
              {schema.map((tbl) => (
                <div
                  key={tbl.table}
                  className="rounded border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/60 p-2.5"
                >
                  <button
                    type="button"
                    onClick={() => {
                      const q = `SELECT * FROM "${tbl.table}" LIMIT 50;`;
                      setSqlText(q);
                      void runSql(q);
                    }}
                    className="w-full flex items-center justify-between text-xs font-semibold text-slate-800 dark:text-slate-100 hover:text-blue-600"
                  >
                    <span className="flex items-center gap-1.5 truncate">
                      <Table2 className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                      <span className="truncate">{tbl.table}</span>
                    </span>
                    <span className="text-[11px] font-mono-tabular text-slate-400">{tbl.rowCount}</span>
                  </button>
                  <div className="mt-1.5 space-y-0.5 text-[11px] font-mono-tabular text-slate-500">
                    {tbl.columns.map((c) => (
                      <div key={c.name} className="flex justify-between gap-2">
                        <span className="truncate">
                          {c.pk ? 'PK ' : ''}
                          {c.name}
                        </span>
                        <span className="text-slate-400 uppercase">{c.type}</span>
                      </div>
                    ))}
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div>
            <div className="flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wider text-slate-400 mb-2">
              <History className="w-3 h-3" />
              Recent Queries
            </div>
            <div className="space-y-1.5">
              {history.slice(0, 8).map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => {
                    if (item.databaseTarget !== target) setTarget(item.databaseTarget);
                    setSqlText(item.sqlText);
                  }}
                  className="w-full text-left p-2 rounded border border-slate-200 dark:border-slate-800 hover:border-blue-400 text-[11px]"
                >
                  <div className="font-mono-tabular truncate text-slate-700 dark:text-slate-200">{item.sqlText}</div>
                  <div className="text-[10px] text-slate-400 font-mono-tabular mt-0.5">
                    {item.databaseTarget} · {item.rowCount} rows · {item.durationMs}ms
                  </div>
                </button>
              ))}
            </div>
          </div>
        </div>
      </aside>

      {/* Main SQL Workbench */}
      <div className="flex-1 flex flex-col min-w-0 overflow-hidden">
        <div className="p-4 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 space-y-3">
          <form onSubmit={handleGenerateSql} className="flex flex-wrap items-center gap-2">
            <div className="flex items-center gap-1.5 text-xs font-medium text-slate-600 dark:text-slate-300">
              <Sparkles className="w-3.5 h-3.5 text-blue-600" />
              Natural Language → SQL:
            </div>
            <input
              type="text"
              value={nlPrompt}
              onChange={(e) => setNlPrompt(e.target.value)}
              placeholder="e.g. 'Average GDP growth and digital index by region sorted descending'"
              className="flex-1 min-w-[240px] h-8 px-3 text-xs rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            />
            <button
              type="submit"
              disabled={nlLoading}
              className="h-8 px-3 rounded bg-blue-600 text-white text-xs font-medium hover:bg-blue-500 disabled:opacity-50 whitespace-nowrap"
            >
              {nlLoading ? 'Generating...' : 'Generate SQL'}
            </button>
          </form>

          {nlExplanation && (
            <div className="text-xs text-slate-600 dark:text-slate-300 bg-blue-50/70 dark:bg-blue-950/30 border border-blue-200 dark:border-blue-900 rounded px-3 py-1.5">
              {nlExplanation}
            </div>
          )}

          <div className="space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-1.5 overflow-x-auto">
                <Terminal className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                {SAMPLE_QUERIES[target].map((preset) => (
                  <button
                    key={preset.label}
                    type="button"
                    onClick={() => setSqlText(preset.sql)}
                    className="px-2.5 py-1 text-[11px] rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap shrink-0"
                  >
                    {preset.label}
                  </button>
                ))}
              </div>
              <div className="flex items-center gap-2">
                {rows.length > 0 && (
                  <button
                    type="button"
                    onClick={exportResultsToExcel}
                    className="flex items-center gap-1.5 h-8 px-3 rounded border border-slate-200 dark:border-slate-700 text-xs font-medium hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Export to Excel
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => void runSql()}
                  disabled={running}
                  className="flex items-center gap-1.5 h-8 px-4 rounded bg-slate-900 dark:bg-blue-600 text-white text-xs font-medium hover:opacity-90 disabled:opacity-50 whitespace-nowrap"
                >
                  <Play className="w-3.5 h-3.5" />
                  {running ? 'Executing...' : 'Run Query'}
                </button>
              </div>
            </div>

            <textarea
              value={sqlText}
              onChange={(e) => setSqlText(e.target.value)}
              rows={5}
              spellCheck={false}
              className="w-full p-3 rounded border border-slate-200 dark:border-slate-700 bg-slate-950 text-slate-100 font-mono-tabular text-xs leading-relaxed outline-none focus:border-blue-500"
            />
          </div>
        </div>

        {/* Results Table */}
        <div className="flex-1 overflow-auto p-4">
          {errorMsg && (
            <div className="mb-3 p-3 rounded border border-red-200 dark:border-red-900 bg-red-50 dark:bg-red-950/30 text-xs text-red-700 dark:text-red-300">
              {errorMsg}
            </div>
          )}

          {durationMs !== null && !errorMsg && (
            <div className="mb-2 flex items-center justify-between text-xs text-slate-500 font-mono-tabular">
              <span>
                {rows.length} row(s) returned · {changesCount} row(s) modified
              </span>
              <span>Execution time: {durationMs} ms</span>
            </div>
          )}

          {columns.length > 0 ? (
            <div className="rounded border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200">
                  <tr>
                    {columns.map((col) => (
                      <th key={col} className="py-2 px-3 font-semibold border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">
                        {col}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody className="font-mono-tabular">
                  {rows.map((row, i) => (
                    <tr key={i} className="border-t border-slate-100 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/40">
                      {columns.map((col) => {
                        const v = row[col];
                        return (
                          <td key={col} className="py-2 px-3 text-slate-700 dark:text-slate-200 max-w-xs truncate">
                            {v === null ? 'NULL' : String(v)}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          ) : (
            <div className="h-48 flex items-center justify-center text-xs text-slate-400 border border-dashed border-slate-200 dark:border-slate-800 rounded">
              Run a SQL query or click any table on the left to inspect data.
            </div>
          )}
        </div>

        <div className="h-6 px-4 border-t border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400 shrink-0">
          <span>SQLite Database Studio</span>
          <span className="font-medium">Developed by Slimani Salim</span>
        </div>
      </div>
    </div>
  );
};
