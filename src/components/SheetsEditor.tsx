import React, { useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Plus,
  Download,
  Upload,
  FileSpreadsheet,
  Trash2,
  BarChart3,
  Sparkles,
  ArrowUpDown,
  Bold,
  Italic,
  Underline,
  AlignLeft,
  AlignCenter,
  AlignRight,
  DollarSign,
  Percent,
  Hash,
  Calendar,
  Paintbrush,
  Lock,
  Unlock,
  Table2,
  Calculator,
  Target,
  Printer,
  Eye,
  X,
  Bot,
  LineChart,
} from 'lucide-react';
import type {
  XlsxContent,
  SheetTab,
  CellData,
  ConditionalRule,
  ExcelChartType,
  DocxContent,
  DocModuleType,
  DocumentContent,
} from '../types/office';
import {
  colIndexToLetter,
  evaluateCell,
  extractFormulaReferences,
  formatCellValue,
  makeCellRef,
  expandRange,
} from '../engines/formulaEngine';
import {
  computeDescriptiveStats,
  computeCorrelationMatrix,
  runMultipleOls,
  type DescriptiveSummary,
  type MatrixResult,
  type OlsRegressionResult,
} from '../engines/econometricsEngine';
import { exportXlsxFile, exportCsvFile } from '../engines/officeExport';
import { SmartSheetsAiModal, type SheetsAiSection } from './sheets/SmartSheetsAiModal';

interface SheetsEditorProps {
  title: string;
  content: XlsxContent;
  onChange: (next: XlsxContent) => void;
  aiModel: string;
  onCreateReportDoc?: (title: string, type: 'docx', content: DocxContent) => Promise<void>;
  onCreateDocument?: (title: string, type: DocModuleType, content: DocumentContent) => Promise<void>;
}

type ExcelRibbonTab =
  | 'File'
  | 'Home'
  | 'Insert'
  | 'Page Layout'
  | 'Formulas'
  | 'Data'
  | 'Data Science'
  | 'Review'
  | 'View'
  | 'Help';

const EXCEL_TABS: ExcelRibbonTab[] = [
  'File',
  'Home',
  'Insert',
  'Page Layout',
  'Formulas',
  'Data',
  'Data Science',
  'Review',
  'View',
  'Help',
];

const COLS = 12;
const ROWS = 28;

const FUNCTION_CATALOG: Record<string, string[]> = {
  Math: ['=SUM(B2:B6)', '=PRODUCT(B2:B6)', '=ROUND(B2,1)', '=ABS(D2)', '=POWER(B2,2)', '=SQRT(B2)'],
  Statistical: ['=AVERAGE(B2:B6)', '=MEDIAN(B2:B6)', '=STDEV(B2:B6)', '=VAR(B2:B6)', '=CORREL(B2:B6,C2:C6)', '=COUNTIF(F2:F6,"High Growth")'],
  Logical: ['=IF(E2>20,"High","Low")', '=IFS(E2>25,"A",E2>15,"B",1,"C")', '=IFERROR(C2/B2,0)', '=AND(B2>10,C2>10)'],
  Lookup: ['=VLOOKUP("North Africa SaaS",A2:F6,3)', '=XLOOKUP("North Africa SaaS",A2:A6,C2:C6)', '=INDEX(A2:F6,1,3)', '=MATCH("Energy Telemetry",A2:A6)'],
  Text: ['=CONCAT(A2," - ",F2)', '=UPPER(A2)', '=LEFT(A2,5)', '=LEN(A2)', '=TRIM(A2)'],
  Date: ['=TODAY()', '=NOW()', '=DATE(2026,12,10)', '=NETWORKDAYS("2026-01-01","2026-01-31")'],
  Financial: ['=PMT(0.05/12,60,100000)', '=NPV(0.08,B2:B6)', '=IRR(B2:B6)', '=FV(0.06,10,0,-10000)'],
};

export const SheetsEditor: React.FC<SheetsEditorProps> = ({
  title,
  content,
  onChange,
  aiModel,
  onCreateReportDoc,
  onCreateDocument,
}) => {
  const importFileRef = useRef<HTMLInputElement>(null);
  const [importNotice, setImportNotice] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);
  const [ribbonTab, setRibbonTab] = useState<ExcelRibbonTab>('Home');
  const [sheetsAiOpen, setSheetsAiOpen] = useState(false);
  const [sheetsAiSection, setSheetsAiSection] = useState<SheetsAiSection>('autolab');
  const [selectedRef, setSelectedRef] = useState<string>('A1');
  const [editingRef, setEditingRef] = useState<string | null>(null);
  const [editDraft, setEditDraft] = useState<string>('');
  const [showChart, setShowChart] = useState<boolean>(true);
  const [showFormulas, setShowFormulas] = useState<boolean>(false);
  const [tracePrecedents, setTracePrecedents] = useState<boolean>(false);
  const [filterText, setFilterText] = useState<string>('');
  const [copiedCellStyle, setCopiedCellStyle] = useState<Partial<CellData> | null>(null);

  // Pivot Table Builder state
  const [showPivotBuilder, setShowPivotBuilder] = useState(false);
  const [pivotRowCol, setPivotRowCol] = useState(5); // default F (Tier)
  const [pivotValCol, setPivotValCol] = useState(2); // default C (2026 Forecast)
  const [pivotAgg, setPivotAgg] = useState<'SUM' | 'AVERAGE' | 'COUNT' | 'MIN' | 'MAX'>('SUM');

  // Goal Seek & Stats & Named Range & Validation state
  const [showGoalSeek, setShowGoalSeek] = useState(false);
  const [gsTargetCell, setGsTargetCell] = useState('C7');
  const [gsDesiredVal, setGsDesiredVal] = useState('300');
  const [gsInputCell, setGsInputCell] = useState('C2');
  const [statsOutput, setStatsOutput] = useState<string | null>(null);
  const [namedRangeName, setNamedRangeName] = useState('');
  const [namedRangeRef, setNamedRangeRef] = useState('B2:B6');
  const [validationInput, setValidationInput] = useState('');
  const [showValidationModal, setShowValidationModal] = useState(false);
  const [condVal, setCondVal] = useState('20');
  const [showCondModal, setShowCondModal] = useState(false);

  // Data Science & Econometrics Lab state
  const [dsDependentCol, setDsDependentCol] = useState<number>(2);
  const [dsPredictorCols, setDsPredictorCols] = useState<number[]>([1]);
  const [dsOlsResult, setDsOlsResult] = useState<OlsRegressionResult | null>(null);
  const [dsOlsLabels, setDsOlsLabels] = useState<{ yName: string; xNames: string[] } | null>(null);
  const [dsCorrMatrix, setDsCorrMatrix] = useState<MatrixResult | null>(null);
  const [dsDescStats, setDsDescStats] = useState<DescriptiveSummary | null>(null);
  const [dsPanelMode, setDsPanelMode] = useState<'ols' | 'corr' | 'desc' | null>(null);
  const [dsError, setDsError] = useState<string | null>(null);

  // AI Analyst
  const [aiPrompt, setAiPrompt] = useState<string>('');
  const [aiSummary, setAiSummary] = useState<string | null>(null);
  const [aiPendingUpdates, setAiPendingUpdates] = useState<Array<{ cellRef: string; raw: string }>>([]);
  const [aiLoading, setAiLoading] = useState<boolean>(false);
  const [aiError, setAiError] = useState<string | null>(null);
  const [statusNote, setStatusNote] = useState<string | null>(null);

  const activeSheet: SheetTab = useMemo(
    () => content.sheets.find((s) => s.id === content.activeSheetId) || content.sheets[0],
    [content]
  );

  const namedRanges = content.namedRanges || [];

  const updateActiveSheet = (updater: (sheet: SheetTab) => SheetTab) => {
    if (activeSheet.isProtected || content.isWorkbookProtected) {
      setStatusNote('Sheet or workbook is protected. Unprotect in Review or File tab to edit.');
      return;
    }
    onChange({
      ...content,
      sheets: content.sheets.map((s) => (s.id === activeSheet.id ? updater(s) : s)),
    });
  };

  const toggleSheetProtection = () => {
    onChange({
      ...content,
      sheets: content.sheets.map((s) =>
        s.id === activeSheet.id ? { ...s, isProtected: !s.isProtected } : s
      ),
    });
  };

  const setCellRaw = (ref: string, raw: string) => {
    updateActiveSheet((sheet) => {
      const prev = sheet.cells[ref] || { raw: '' };
      return {
        ...sheet,
        cells: {
          ...sheet.cells,
          [ref]: { ...prev, raw },
        },
      };
    });
  };

  const patchSelectedCellStyle = (patch: Partial<CellData>) => {
    updateActiveSheet((sheet) => {
      const prev = sheet.cells[selectedRef] || { raw: '' };
      return {
        ...sheet,
        cells: {
          ...sheet.cells,
          [selectedRef]: { ...prev, ...patch },
        },
      };
    });
  };

  const startEdit = (ref: string) => {
    if (activeSheet.isProtected || content.isWorkbookProtected) return;
    setSelectedRef(ref);
    setEditingRef(ref);
    setEditDraft(activeSheet.cells[ref]?.raw ?? '');
  };

  const commitEdit = () => {
    if (editingRef) {
      setCellRaw(editingRef, editDraft);
      setEditingRef(null);
    }
  };

  const addSheetTab = () => {
    const idx = content.sheets.length + 1;
    const newId = `sheet-${Date.now()}`;
    onChange({
      ...content,
      activeSheetId: newId,
      sheets: [
        ...content.sheets,
        {
          id: newId,
          name: `Sheet ${idx}`,
          cells: { A1: { raw: 'Item', bold: true }, B1: { raw: 'Value', bold: true, align: 'right' } },
          conditionalRules: [],
        },
      ],
    });
  };

  const duplicateActiveSheet = () => {
    const newId = `sheet-${Date.now()}`;
    const copy: SheetTab = {
      ...structuredClone(activeSheet),
      id: newId,
      name: `${activeSheet.name} (Copy)`.slice(0, 28),
    };
    onChange({
      ...content,
      activeSheetId: newId,
      sheets: [...content.sheets, copy],
    });
  };

  const deleteActiveSheet = () => {
    if (content.sheets.length <= 1) return;
    const remaining = content.sheets.filter((s) => s.id !== activeSheet.id);
    onChange({
      ...content,
      activeSheetId: remaining[0].id,
      sheets: remaining,
    });
  };

  const insertRowAboveSelected = () => {
    const rowMatch = /(\d+)$/.exec(selectedRef);
    const targetRow = rowMatch ? parseInt(rowMatch[1], 10) : 2;
    updateActiveSheet((sheet) => {
      const nextCells: Record<string, CellData> = {};
      Object.entries(sheet.cells).forEach(([ref, data]) => {
        const m = /^([A-Z]+)(\d+)$/.exec(ref);
        if (!m) return;
        const r = parseInt(m[2], 10);
        if (r >= targetRow) nextCells[`${m[1]}${r + 1}`] = data;
        else nextCells[ref] = data;
      });
      return { ...sheet, cells: nextCells };
    });
    setStatusNote(`Inserted blank row at row ${targetRow}.`);
  };

  const removeDuplicateRows = () => {
    updateActiveSheet((sheet) => {
      const seen = new Set<string>();
      const nextCells: Record<string, CellData> = {};
      let writeRow = 1;
      for (let r = 1; r <= ROWS; r++) {
        const vals: string[] = [];
        let hasAny = false;
        for (let c = 0; c < COLS; c++) {
          const v = sheet.cells[makeCellRef(c, r)]?.raw || '';
          if (v) hasAny = true;
          vals.push(v);
        }
        if (!hasAny) continue;
        const sig = vals.join('|');
        if (r > 1 && seen.has(sig)) continue;
        seen.add(sig);
        for (let c = 0; c < COLS; c++) {
          const existing = sheet.cells[makeCellRef(c, r)];
          if (existing) nextCells[makeCellRef(c, writeRow)] = existing;
        }
        writeRow++;
      }
      return { ...sheet, cells: nextCells };
    });
    setStatusNote('Removed duplicate rows.');
  };

  const sortByColumn = (colIdx: number, asc: boolean) => {
    const rowData: Array<{ rowNum: number; cells: Record<number, CellData> }> = [];
    for (let r = 2; r <= ROWS; r++) {
      const rowCells: Record<number, CellData> = {};
      let hasAny = false;
      for (let c = 0; c < COLS; c++) {
        const ref = makeCellRef(c, r);
        if (activeSheet.cells[ref]?.raw) {
          rowCells[c] = activeSheet.cells[ref];
          hasAny = true;
        }
      }
      if (hasAny) rowData.push({ rowNum: r, cells: rowCells });
    }

    rowData.sort((a, b) => {
      const va = evaluateCell(makeCellRef(colIdx, a.rowNum), activeSheet.cells, new Set(), namedRanges);
      const vb = evaluateCell(makeCellRef(colIdx, b.rowNum), activeSheet.cells, new Set(), namedRanges);
      const na = Number(va);
      const nb = Number(vb);
      if (!Number.isNaN(na) && !Number.isNaN(nb)) {
        return asc ? na - nb : nb - na;
      }
      return asc ? String(va).localeCompare(String(vb)) : String(vb).localeCompare(String(va));
    });

    updateActiveSheet((sheet) => {
      const nextCells: Record<string, CellData> = {};
      for (let c = 0; c < COLS; c++) {
        const ref = makeCellRef(c, 1);
        if (sheet.cells[ref]) nextCells[ref] = sheet.cells[ref];
      }
      rowData.forEach((item, idx) => {
        const targetRow = idx + 2;
        for (let c = 0; c < COLS; c++) {
          if (item.cells[c]) {
            nextCells[makeCellRef(c, targetRow)] = item.cells[c];
          }
        }
      });
      return { ...sheet, cells: nextCells };
    });
  };

  const generatePivotSheet = () => {
    const groups = new Map<string, number[]>();
    for (let r = 2; r <= ROWS; r++) {
      const key = String(
        evaluateCell(makeCellRef(pivotRowCol, r), activeSheet.cells, new Set(), namedRanges) || ''
      ).trim();
      const rawVal = evaluateCell(makeCellRef(pivotValCol, r), activeSheet.cells, new Set(), namedRanges);
      const numVal = Number(rawVal);
      if (!key || key.startsWith('#')) continue;
      if (!groups.has(key)) groups.set(key, []);
      if (Number.isFinite(numVal)) groups.get(key)!.push(numVal);
    }

    const rowHeader = String(evaluateCell(makeCellRef(pivotRowCol, 1), activeSheet.cells) || 'Group');
    const valHeader = String(evaluateCell(makeCellRef(pivotValCol, 1), activeSheet.cells) || 'Value');

    const cells: Record<string, CellData> = {
      A1: { raw: `${rowHeader} (Pivot)`, bold: true },
      B1: { raw: `${pivotAgg} of ${valHeader}`, bold: true, align: 'right' },
      C1: { raw: 'Count', bold: true, align: 'right' },
    };

    let rowIdx = 2;
    for (const [k, vals] of groups.entries()) {
      const aggVal =
        pivotAgg === 'SUM'
          ? vals.reduce((a, b) => a + b, 0)
          : pivotAgg === 'AVERAGE'
          ? vals.length
            ? vals.reduce((a, b) => a + b, 0) / vals.length
            : 0
          : pivotAgg === 'MIN'
          ? vals.length
            ? Math.min(...vals)
            : 0
          : pivotAgg === 'MAX'
          ? vals.length
            ? Math.max(...vals)
            : 0
          : vals.length;

      cells[`A${rowIdx}`] = { raw: k };
      cells[`B${rowIdx}`] = { raw: String(Number(aggVal.toFixed(2))), format: 'number', align: 'right' };
      cells[`C${rowIdx}`] = { raw: String(vals.length), format: 'number', align: 'right' };
      rowIdx++;
    }

    cells[`A${rowIdx}`] = { raw: 'Grand Total', bold: true };
    cells[`B${rowIdx}`] = { raw: `=SUM(B2:B${rowIdx - 1})`, format: 'number', bold: true, align: 'right' };
    cells[`C${rowIdx}`] = { raw: `=SUM(C2:C${rowIdx - 1})`, format: 'number', bold: true, align: 'right' };

    const newId = `pivot-${Date.now()}`;
    onChange({
      ...content,
      activeSheetId: newId,
      sheets: [
        ...content.sheets,
        {
          id: newId,
          name: `Pivot_${activeSheet.name}`.slice(0, 24),
          cells,
          conditionalRules: [],
          chart: {
            type: 'column',
            title: `${pivotAgg} of ${valHeader} by ${rowHeader}`,
            labelCol: 0,
            valueCols: [1],
            startRow: 2,
            endRow: rowIdx - 1,
          },
        },
      ],
    });
    setShowPivotBuilder(false);
    setStatusNote('Generated Pivot Table worksheet.');
  };

  const runDescriptiveStatsAndRegression = () => {
    const colIdx = selectedRef.match(/^([A-Z]+)/)?.[1]
      ? selectedRef.match(/^([A-Z]+)/)![1].charCodeAt(0) - 65
      : 1;
    const xs: number[] = [];
    const ys: number[] = [];
    for (let r = 2; r <= ROWS; r++) {
      const yVal = Number(evaluateCell(makeCellRef(colIdx, r), activeSheet.cells, new Set(), namedRanges));
      const xVal = Number(evaluateCell(makeCellRef(Math.max(0, colIdx - 1), r), activeSheet.cells, new Set(), namedRanges));
      if (Number.isFinite(yVal) && activeSheet.cells[makeCellRef(colIdx, r)]?.raw) {
        ys.push(yVal);
        xs.push(Number.isFinite(xVal) ? xVal : ys.length);
      }
    }
    if (ys.length < 2) {
      setStatsOutput('Select a column with at least 2 numeric values in rows 2+.');
      return;
    }
    const n = ys.length;
    const mean = ys.reduce((a, b) => a + b, 0) / n;
    const sorted = [...ys].sort((a, b) => a - b);
    const median = n % 2 ? sorted[Math.floor(n / 2)] : (sorted[n / 2 - 1] + sorted[n / 2]) / 2;
    const stdev = Math.sqrt(ys.reduce((a, v) => a + (v - mean) ** 2, 0) / (n - 1));

    // Simple OLS regression Y ~ X
    const mx = xs.reduce((a, b) => a + b, 0) / n;
    let num = 0;
    let den = 0;
    for (let i = 0; i < n; i++) {
      num += (xs[i] - mx) * (ys[i] - mean);
      den += (xs[i] - mx) ** 2;
    }
    const slope = den ? num / den : 0;
    const intercept = mean - slope * mx;

    setStatsOutput(
      `Col ${colIndexToLetter(colIdx)} (n=${n}): Mean=${mean.toFixed(2)}, Median=${median.toFixed(2)}, StdDev=${stdev.toFixed(2)}, Min=${sorted[0]}, Max=${sorted[n - 1]} | Linear Trend: y = ${slope.toFixed(3)}x + ${intercept.toFixed(2)}`
    );
  };

  const runGoalSeek = () => {
    const target = Number(gsDesiredVal);
    if (!Number.isFinite(target)) return;
    const testCells = structuredClone(activeSheet.cells);
    const orig = Number(testCells[gsInputCell.toUpperCase()]?.raw || 0);
    let x = Number.isFinite(orig) ? orig : 10;

    for (let iter = 0; iter < 40; iter++) {
      testCells[gsInputCell.toUpperCase()] = { ...(testCells[gsInputCell.toUpperCase()] || {}), raw: String(x) };
      const y = Number(evaluateCell(gsTargetCell.toUpperCase(), testCells, new Set(), namedRanges));
      if (!Number.isFinite(y)) break;
      const err = y - target;
      if (Math.abs(err) < 0.001) break;
      const h = Math.max(0.01, Math.abs(x) * 0.001);
      testCells[gsInputCell.toUpperCase()] = { ...(testCells[gsInputCell.toUpperCase()] || {}), raw: String(x + h) };
      const y2 = Number(evaluateCell(gsTargetCell.toUpperCase(), testCells, new Set(), namedRanges));
      const deriv = (y2 - y) / h;
      if (Math.abs(deriv) < 1e-7) break;
      x = x - err / deriv;
    }

    setCellRaw(gsInputCell.toUpperCase(), String(Number(x.toFixed(2))));
    setStatusNote(`Goal Seek set ${gsInputCell.toUpperCase()} = ${Number(x.toFixed(2))} to target ${gsTargetCell.toUpperCase()} = ${target}.`);
    setShowGoalSeek(false);
  };

  // ---------- Econometrics & Data Science Lab Helpers ----------

  const numericColumns = useMemo(() => {
    const list: Array<{ colIdx: number; letter: string; label: string; rows: Array<{ row: number; val: number }> }> = [];
    for (let c = 0; c < COLS; c++) {
      const header = String(evaluateCell(makeCellRef(c, 1), activeSheet.cells, new Set(), namedRanges) || '').trim();
      const rows: Array<{ row: number; val: number }> = [];
      for (let r = 2; r <= ROWS; r++) {
        const ref = makeCellRef(c, r);
        const raw = activeSheet.cells[ref]?.raw;
        if (!raw) continue;
        const val = Number(evaluateCell(ref, activeSheet.cells, new Set(), namedRanges));
        if (Number.isFinite(val)) {
          rows.push({ row: r, val });
        }
      }
      if (rows.length >= 2) {
        list.push({
          colIdx: c,
          letter: colIndexToLetter(c),
          label: header || `Col ${colIndexToLetter(c)}`,
          rows,
        });
      }
    }
    return list;
  }, [activeSheet.cells, namedRanges]);

  const togglePredictorCol = (colIdx: number) => {
    setDsPredictorCols((prev) =>
      prev.includes(colIdx) ? prev.filter((c) => c !== colIdx) : [...prev, colIdx]
    );
  };

  const handleRunEconometricsOls = () => {
    setDsError(null);
    try {
      const yCol = numericColumns.find((c) => c.colIdx === dsDependentCol);
      const xColsMeta = numericColumns.filter(
        (c) => dsPredictorCols.includes(c.colIdx) && c.colIdx !== dsDependentCol
      );
      if (!yCol) throw new Error('Select a numeric dependent column (Y).');
      if (!xColsMeta.length) throw new Error('Select at least one numeric predictor column (X).');

      // Align observations by row number across Y and all X columns
      const yMap = new Map(yCol.rows.map((r) => [r.row, r.val]));
      const xMaps = xColsMeta.map((xc) => new Map(xc.rows.map((r) => [r.row, r.val])));
      const commonRows = Array.from(yMap.keys())
        .filter((r) => xMaps.every((m) => m.has(r)))
        .sort((a, b) => a - b);

      const yVals = commonRows.map((r) => yMap.get(r)!);
      const xInput = xColsMeta.map((xc, idx) => ({
        name: `${xc.label} (${xc.letter})`,
        values: commonRows.map((r) => xMaps[idx].get(r)!),
      }));

      const res = runMultipleOls(yVals, xInput);
      setDsOlsResult(res);
      setDsOlsLabels({ yName: `${yCol.label} (${yCol.letter})`, xNames: xInput.map((x) => x.name) });
      setDsPanelMode('ols');
    } catch (err) {
      setDsError(err instanceof Error ? err.message : 'OLS estimation failed');
    }
  };

  const handleRunCorrelationMatrix = () => {
    setDsError(null);
    try {
      if (numericColumns.length < 2) {
        throw new Error('At least 2 numeric columns are required for a correlation matrix.');
      }
      const rowSet = new Set(numericColumns[0].rows.map((r) => r.row));
      for (const col of numericColumns.slice(1)) {
        const s = new Set(col.rows.map((r) => r.row));
        for (const r of Array.from(rowSet)) {
          if (!s.has(r)) rowSet.delete(r);
        }
      }
      const commonRows = Array.from(rowSet).sort((a, b) => a - b);
      if (commonRows.length < 2) {
        throw new Error('Columns must share at least 2 aligned numeric rows.');
      }
      const input = numericColumns.map((col) => {
        const m = new Map(col.rows.map((r) => [r.row, r.val]));
        return {
          name: `${col.label} (${col.letter})`,
          values: commonRows.map((r) => m.get(r)!),
        };
      });
      setDsCorrMatrix(computeCorrelationMatrix(input));
      setDsPanelMode('corr');
    } catch (err) {
      setDsError(err instanceof Error ? err.message : 'Correlation matrix failed');
    }
  };

  const handleRunDescriptiveFull = () => {
    setDsError(null);
    try {
      const target = numericColumns.find((c) => c.colIdx === selectedColIdx) || numericColumns[0];
      if (!target) throw new Error('Select a column with numeric values.');
      const summary = computeDescriptiveStats(
        target.rows.map((r) => r.val),
        `${target.label} (${target.letter})`
      );
      setDsDescStats(summary);
      setDsPanelMode('desc');
    } catch (err) {
      setDsError(err instanceof Error ? err.message : 'Descriptive analysis failed');
    }
  };

  const handleZScoreStandardize = () => {
    setDsError(null);
    const target = numericColumns.find((c) => c.colIdx === selectedColIdx);
    if (!target) {
      setDsError('Select a numeric column first to standardize (Z-score).');
      return;
    }
    const vals = target.rows.map((r) => r.val);
    const mean = vals.reduce((a, b) => a + b, 0) / vals.length;
    const sd = Math.sqrt(vals.reduce((a, v) => a + (v - mean) ** 2, 0) / Math.max(1, vals.length - 1)) || 1;
    // Place Z-score series into first unused column or column after current
    let outCol = Math.min(COLS - 1, selectedColIdx + 1);
    for (let c = 0; c < COLS; c++) {
      if (!activeSheet.cells[makeCellRef(c, 1)]?.raw && !activeSheet.cells[makeCellRef(c, 2)]?.raw) {
        outCol = c;
        break;
      }
    }
    updateActiveSheet((sheet) => {
      const next = { ...sheet.cells };
      next[makeCellRef(outCol, 1)] = { raw: `Z_${target.label}`, bold: true, align: 'right' };
      for (const item of target.rows) {
        next[makeCellRef(outCol, item.row)] = {
          raw: ((item.val - mean) / sd).toFixed(4),
          format: 'number',
          decimals: 3,
          align: 'right',
        };
      }
      return { ...sheet, cells: next };
    });
    setStatusNote(`Created Z-score standardized column in ${colIndexToLetter(outCol)}.`);
  };

  const handleFillMissingMean = () => {
    setDsError(null);
    const target = numericColumns.find((c) => c.colIdx === selectedColIdx);
    if (!target) {
      setDsError('Select a numeric column first to impute missing cells.');
      return;
    }
    const mean = target.rows.reduce((a, r) => a + r.val, 0) / target.rows.length;
    const minRow = Math.min(...target.rows.map((r) => r.row));
    const maxRow = Math.max(...target.rows.map((r) => r.row));
    let filledCount = 0;
    updateActiveSheet((sheet) => {
      const next = { ...sheet.cells };
      for (let r = minRow; r <= maxRow; r++) {
        const ref = makeCellRef(selectedColIdx, r);
        if (!next[ref]?.raw?.trim()) {
          next[ref] = { raw: mean.toFixed(2), format: 'number', decimals: 2, align: 'right' };
          filledCount++;
        }
      }
      return { ...sheet, cells: next };
    });
    setStatusNote(
      filledCount > 0
        ? `Imputed ${filledCount} missing cell(s) in Col ${target.letter} with mean ${mean.toFixed(2)}.`
        : `No missing gaps found between rows ${minRow}–${maxRow} in Col ${target.letter}.`
    );
  };

  const handleExportEconometricsWord = async () => {
    if (!onCreateReportDoc || !dsOlsResult || !dsOlsLabels) return;
    const rowsHtml = dsOlsResult.coefficients
      .map(
        (c) => `<tr>
          <td>${c.name}</td>
          <td>${c.estimate.toFixed(4)}</td>
          <td>${c.stdError.toFixed(4)}</td>
          <td>${c.robustStdError.toFixed(4)}</td>
          <td>${c.tStat.toFixed(3)}</td>
          <td>${c.pValue.toFixed(4)}</td>
          <td>[${c.ciLow.toFixed(3)}, ${c.ciHigh.toFixed(3)}]</td>
          <td>${c.vif !== null ? c.vif.toFixed(2) : '—'}</td>
        </tr>`
      )
      .join('');
    const html = `
      <h1>Econometric Analysis Report — ${title}</h1>
      <p><strong>Dependent Variable (Y):</strong> ${dsOlsLabels.yName} · <strong>Observations (N):</strong> ${dsOlsResult.n}</p>
      <h2>1. Model Fit &amp; Specification Diagnostics</h2>
      <table>
        <tr><th>Metric</th><th>Value</th><th>Interpretation</th></tr>
        <tr><td>R² / Adjusted R²</td><td>${dsOlsResult.rSquared.toFixed(4)} / ${dsOlsResult.adjRSquared.toFixed(4)}</td><td>Proportion of variance explained</td></tr>
        <tr><td>F-Statistic (p-value)</td><td>${dsOlsResult.fStat.toFixed(3)} (p=${dsOlsResult.fPValue.toFixed(4)})</td><td>Joint significance test</td></tr>
        <tr><td>Durbin-Watson</td><td>${dsOlsResult.durbinWatson.toFixed(3)}</td><td>First-order residual autocorrelation (~2.0 ideal)</td></tr>
        <tr><td>Breusch-Pagan χ² (p-value)</td><td>${dsOlsResult.breuschPaganStat.toFixed(3)} (p=${dsOlsResult.breuschPaganP.toFixed(4)})</td><td>Heteroskedasticity test</td></tr>
        <tr><td>AIC / BIC</td><td>${dsOlsResult.aic.toFixed(2)} / ${dsOlsResult.bic.toFixed(2)}</td><td>Information criteria</td></tr>
      </table>
      <h2>2. OLS Estimates &amp; White HC1 Robust Standard Errors</h2>
      <table>
        <tr><th>Variable</th><th>Coef.</th><th>Std.Err</th><th>HC1 Robust SE</th><th>t-Stat</th><th>p-Value</th><th>95% CI</th><th>VIF</th></tr>
        ${rowsHtml}
      </table>
    `;
    await onCreateReportDoc(`${title} — Econometrics Report`, 'docx', {
      html,
      headerText: 'SmartOffice+ Econometrics Studio',
      footerText: title,
      showPageNumbers: true,
      margins: 'normal',
      direction: 'ltr',
    });
    setStatusNote('Exported econometric regression tables to a new Word document.');
  };

  const precedentSet = useMemo(() => {
    if (!tracePrecedents) return new Set<string>();
    const raw = activeSheet.cells[selectedRef]?.raw || '';
    return new Set(extractFormulaReferences(raw));
  }, [tracePrecedents, activeSheet.cells, selectedRef]);

  const checkConditionalTone = (ref: string, evaluated: string | number): ConditionalRule['tone'] | null => {
    for (const rule of activeSheet.conditionalRules || []) {
      const targets = expandRange(rule.range);
      if (!targets.includes(ref)) continue;
      const numVal = Number(evaluated);
      const targetNum = Number(rule.value);
      if (rule.operator === 'gt' && !Number.isNaN(numVal) && !Number.isNaN(targetNum) && numVal > targetNum) {
        return rule.tone;
      }
      if (rule.operator === 'lt' && !Number.isNaN(numVal) && !Number.isNaN(targetNum) && numVal < targetNum) {
        return rule.tone;
      }
      if (rule.operator === 'eq' && String(evaluated).toLowerCase() === rule.value.toLowerCase()) {
        return rule.tone;
      }
      if (rule.operator === 'contains' && String(evaluated).toLowerCase().includes(rule.value.toLowerCase())) {
        return rule.tone;
      }
    }
    return null;
  };

  const handleAiAnalyze = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!aiPrompt.trim()) return;
    setAiLoading(true);
    setAiError(null);
    setAiSummary(null);
    setAiPendingUpdates([]);
    try {
      const snapshotLines: string[] = [];
      for (let r = 1; r <= ROWS; r++) {
        const rowParts: string[] = [];
        for (let c = 0; c < COLS; c++) {
          const ref = makeCellRef(c, r);
          const raw = activeSheet.cells[ref]?.raw;
          if (raw) {
            const val = evaluateCell(ref, activeSheet.cells, new Set(), namedRanges);
            rowParts.push(`${ref}=${raw}(val:${val})`);
          }
        }
        if (rowParts.length) snapshotLines.push(rowParts.join(' | '));
      }

      const res = await fetch('/api/ai/xlsx/analyze', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          prompt: aiPrompt,
          sheetSnapshot: snapshotLines.join('\n') || 'Empty sheet',
          model: aiModel,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Analysis failed');
      setAiSummary(data.summary);
      setAiPendingUpdates(data.cellUpdates || []);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'AI analysis failed');
    } finally {
      setAiLoading(false);
    }
  };

  const applyAiUpdates = () => {
    if (!aiPendingUpdates.length) return;
    updateActiveSheet((sheet) => {
      const next = { ...sheet.cells };
      for (const u of aiPendingUpdates) {
        const ref = u.cellRef.toUpperCase();
        next[ref] = { ...(next[ref] || {}), raw: u.raw };
      }
      return { ...sheet, cells: next };
    });
    setAiPendingUpdates([]);
  };

  const chartData = useMemo(() => {
    const cfg = activeSheet.chart || {
      type: 'column' as ExcelChartType,
      title: 'Sheet Chart',
      labelCol: 0,
      valueCols: [1, 2],
      startRow: 2,
      endRow: 6,
      showLegend: true,
      showDataLabels: true,
    };
    const items: Array<{ label: string; values: number[] }> = [];
    for (let r = cfg.startRow; r <= cfg.endRow; r++) {
      const label = String(evaluateCell(makeCellRef(cfg.labelCol, r), activeSheet.cells, new Set(), namedRanges) || '');
      if (!label) continue;
      const values = cfg.valueCols.map((c) => {
        const v = Number(evaluateCell(makeCellRef(c, r), activeSheet.cells, new Set(), namedRanges));
        return Number.isFinite(v) ? v : 0;
      });
      items.push({ label, values });
    }
    const maxVal = Math.max(1, ...items.flatMap((i) => i.values));
    return { cfg, items, maxVal };
  }, [activeSheet, namedRanges]);

  const selectedCell = activeSheet.cells[selectedRef];
  const selectedColIdx = selectedRef.match(/^([A-Z]+)/)?.[1]
    ? selectedRef.match(/^([A-Z]+)/)![1].charCodeAt(0) - 65
    : 0;

  const renderSvgChart = () => {
    const { cfg, items, maxVal } = chartData;
    if (!items.length) {
      return (
        <div className="text-xs text-slate-400 py-8 text-center">
          Populate rows 2–6 with labels in Col A and numbers in Cols B–C to render charts.
        </div>
      );
    }

    if (cfg.type === 'pie' || cfg.type === 'doughnut') {
      const total = Math.max(1, items.reduce((acc, it) => acc + Math.max(0, it.values[0] || 0), 0));
      const palette = ['#2563eb', '#0f172a', '#d97706', '#059669', '#dc2626', '#7c3aed'];
      let cum = 0;
      const slices = items.map((it, i) => {
        const v = Math.max(0, it.values[0] || 0);
        const start = (cum / total) * 100;
        cum += v;
        const end = (cum / total) * 100;
        return `${palette[i % palette.length]} ${start.toFixed(1)}% ${end.toFixed(1)}%`;
      });
      return (
        <div className="flex flex-col items-center gap-4">
          <div
            className="w-40 h-40 rounded-full relative flex items-center justify-center"
            style={{ background: `conic-gradient(${slices.join(', ')})` }}
          >
            {cfg.type === 'doughnut' && (
              <div className="w-20 h-20 rounded-full bg-white dark:bg-slate-900" />
            )}
          </div>
          <div className="w-full space-y-1 text-[11px]">
            {items.map((it, i) => (
              <div key={it.label} className="flex items-center justify-between">
                <span className="flex items-center gap-1.5 truncate">
                  <span className="w-2.5 h-2.5 rounded-xs shrink-0" style={{ backgroundColor: palette[i % palette.length] }} />
                  <span className="truncate">{it.label}</span>
                </span>
                <span className="font-mono-tabular">{it.values[0]}</span>
              </div>
            ))}
          </div>
        </div>
      );
    }

    if (cfg.type === 'line' || cfg.type === 'area' || cfg.type === 'scatter') {
      const w = 260;
      const h = 150;
      const pad = 16;
      const pts = items.map((it, i) => {
        const x = pad + (i / Math.max(1, items.length - 1)) * (w - pad * 2);
        const y = h - pad - ((it.values[0] || 0) / maxVal) * (h - pad * 2);
        return { x, y, val: it.values[0] || 0, label: it.label };
      });
      const poly = pts.map((p) => `${p.x},${p.y}`).join(' ');
      const areaPoly = `${pad},${h - pad} ${poly} ${w - pad},${h - pad}`;
      return (
        <div className="space-y-2">
          <svg viewBox={`0 0 ${w} ${h}`} className="w-full h-40">
            <line x1={pad} y1={h - pad} x2={w - pad} y2={h - pad} stroke="currentColor" className="text-slate-300 dark:text-slate-700" />
            {cfg.type === 'area' && <polygon points={areaPoly} fill="rgba(37, 99, 235, 0.18)" />}
            {cfg.type !== 'scatter' && <polyline fill="none" stroke="#2563eb" strokeWidth="2.2" points={poly} />}
            {pts.map((p, idx) => (
              <g key={idx}>
                <circle cx={p.x} cy={p.y} r="3.5" fill="#2563eb" />
                {cfg.showDataLabels !== false && (
                  <text x={p.x} y={p.y - 6} textAnchor="middle" fontSize="9" fill="currentColor" className="text-slate-500">
                    {p.val}
                  </text>
                )}
              </g>
            ))}
          </svg>
          <div className="flex justify-between text-[10px] text-slate-400">
            {items.map((it) => (
              <span key={it.label} className="truncate max-w-[48px]">{it.label}</span>
            ))}
          </div>
        </div>
      );
    }

    if (cfg.type === 'column' || cfg.type === 'waterfall') {
      return (
        <div className="h-44 flex items-end gap-2 pt-4">
          {items.map((item) => (
            <div key={item.label} className="flex-1 flex flex-col items-center gap-1 h-full justify-end">
              <span className="text-[10px] font-mono-tabular text-slate-500">{item.values[0]}</span>
              <div className="w-full flex items-end justify-center gap-0.5 flex-1">
                {item.values.map((v, i) => (
                  <div
                    key={i}
                    className={`flex-1 rounded-t-xs ${i === 0 ? 'bg-slate-500' : 'bg-blue-600'}`}
                    style={{ height: `${Math.max(4, (v / maxVal) * 100)}%` }}
                  />
                ))}
              </div>
              <span className="text-[10px] text-slate-500 truncate max-w-[48px]">{item.label}</span>
            </div>
          ))}
        </div>
      );
    }

    // Horizontal Bar chart default
    return (
      <div className="space-y-3">
        {items.map((item) => (
          <div key={item.label} className="space-y-1">
            <div className="flex justify-between text-[11px] text-slate-600 dark:text-slate-300">
              <span className="truncate max-w-[140px]">{item.label}</span>
              <span className="font-mono-tabular">{item.values.map((v) => v.toFixed(1)).join(' / ')}</span>
            </div>
            <div className="space-y-1">
              {item.values.map((val, idx) => (
                <div key={idx} className="h-2 bg-slate-200 dark:bg-slate-800 rounded-sm overflow-hidden">
                  <div
                    className={`h-full rounded-sm ${idx === 0 ? 'bg-slate-500 dark:bg-slate-400' : 'bg-blue-600 dark:bg-blue-500'}`}
                    style={{ width: `${Math.min(100, (val / maxVal) * 100)}%` }}
                  />
                </div>
              ))}
            </div>
          </div>
        ))}
      </div>
    );
  };

  return (
    <div className="flex flex-col h-full bg-white dark:bg-slate-950">
      {/* Hidden Data File Importer (Excel, ODS, CSV, TSV, TXT, JSON) */}
      <input
        ref={importFileRef}
        type="file"
        accept=".xlsx,.xls,.ods,.csv,.tsv,.txt,.json"
        className="hidden"
        onChange={async (e) => {
          const file = e.target.files?.[0];
          e.target.value = '';
          if (!file) return;
          setImportNotice(null);
          try {
            const ext = file.name.split('.').pop()?.toLowerCase() || '';
            let nextSheets: SheetTab[] = [];

            if (ext === 'json') {
              const text = await file.text();
              const parsed = JSON.parse(text) as unknown;
              let aoa: Array<Array<string | number>> = [];
              if (Array.isArray(parsed) && parsed.length > 0) {
                if (Array.isArray(parsed[0])) {
                  aoa = parsed as Array<Array<string | number>>;
                } else if (typeof parsed[0] === 'object' && parsed[0] !== null) {
                  const keys = Array.from(
                    new Set(
                      (parsed as Array<Record<string, unknown>>).flatMap((o) =>
                        o && typeof o === 'object' ? Object.keys(o) : []
                      )
                    )
                  ).slice(0, 20);
                  aoa = [
                    keys,
                    ...(parsed as Array<Record<string, unknown>>).slice(0, 500).map((o) =>
                      keys.map((k) => {
                        const v = o?.[k];
                        return v === undefined || v === null ? '' : typeof v === 'number' ? v : String(v);
                      })
                    ),
                  ];
                }
              }
              if (!aoa.length) throw new Error('JSON file must be an array of objects or rows.');
              const cells: SheetTab['cells'] = {};
              aoa.slice(0, 500).forEach((row, r) => {
                row.slice(0, 20).forEach((val, c) => {
                  cells[`${colIndexToLetter(c)}${r + 1}`] = {
                    raw: val === undefined || val === null ? '' : String(val),
                    bold: r === 0,
                  };
                });
              });
              nextSheets = [{ id: `imp-${Date.now()}`, name: file.name.replace(/\.[^.]+$/, '').slice(0, 28) || 'JSON_Data', cells, conditionalRules: [] }];
            } else {
              const isText = ext === 'csv' || ext === 'tsv' || ext === 'txt';
              const wb = isText
                ? XLSX.read(await file.text(), { type: 'string' })
                : XLSX.read(await file.arrayBuffer(), { type: 'array' });
              if (!wb.SheetNames.length) throw new Error('No worksheets found in uploaded file.');
              nextSheets = wb.SheetNames.slice(0, 10).map((sheetName, idx) => {
                const rows = XLSX.utils.sheet_to_json<Array<string | number>>(wb.Sheets[sheetName], { header: 1 });
                const cells: SheetTab['cells'] = {};
                rows.slice(0, 500).forEach((row, r) => {
                  if (!Array.isArray(row)) return;
                  row.slice(0, 20).forEach((val, c) => {
                    cells[`${colIndexToLetter(c)}${r + 1}`] = {
                      raw: val === undefined || val === null ? '' : String(val),
                      bold: r === 0,
                    };
                  });
                });
                const numericCols: number[] = [];
                if (rows.length >= 2) {
                  const maxC = Math.min(20, rows[0]?.length || 0);
                  for (let c = 0; c < maxC; c++) {
                    const v = rows[1]?.[c];
                    const n = Number(String(v ?? '').replace(/[$,%\s]/g, ''));
                    if (v !== undefined && v !== null && String(v).trim() !== '' && Number.isFinite(n)) {
                      numericCols.push(c);
                    }
                  }
                }
                return {
                  id: `imp-${Date.now()}-${idx}`,
                  name: sheetName.slice(0, 28) || `Sheet ${idx + 1}`,
                  cells,
                  conditionalRules: [],
                  ...(numericCols.length >= 1
                    ? {
                        chart: {
                          type: 'bar' as ExcelChartType,
                          title: `${sheetName} Overview`,
                          labelCol: 0,
                          valueCols: numericCols.slice(0, 2),
                          startRow: 2,
                          endRow: Math.min(20, rows.length),
                        },
                      }
                    : {}),
                };
              });
            }

            const totalRows = Math.max(
              0,
              ...Object.keys(nextSheets[0].cells).map((ref) => {
                const m = /(\d+)$/.exec(ref);
                return m ? Number(m[1]) : 0;
              })
            );
            onChange({ activeSheetId: nextSheets[0].id, sheets: nextSheets });
            setSelectedRef('A1');
            setImportNotice({
              type: 'ok',
              text: `Imported "${file.name}" (${nextSheets.length} sheet${nextSheets.length > 1 ? 's' : ''}, ${totalRows} rows). Ready for Econometrics & Curves.`,
            });
            setTimeout(() => setImportNotice(null), 5000);
          } catch (err) {
            setImportNotice({
              type: 'err',
              text: err instanceof Error ? err.message : 'Failed to import data file.',
            });
          }
        }}
      />

      {/* Microsoft Excel Ribbon */}
      <div className="bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800">
        <div className="flex items-center justify-between px-4 pt-1.5 border-b border-slate-100 dark:border-slate-800 overflow-x-auto">
          <div className="flex items-center gap-1">
            {EXCEL_TABS.map((tab) => (
              <button
                key={tab}
                type="button"
                onClick={() => setRibbonTab(tab)}
                className={`px-3 py-1.5 text-xs font-medium rounded-t transition-colors whitespace-nowrap shrink-0 ${
                  ribbonTab === tab
                    ? 'bg-slate-100 dark:bg-slate-800 text-emerald-700 dark:text-emerald-400 border-b-2 border-emerald-600'
                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
                }`}
              >
                {tab}
              </button>
            ))}
          </div>
          <div className="flex items-center gap-2 pb-1 shrink-0">
            <button
              type="button"
              onClick={() => importFileRef.current?.click()}
              className="px-2.5 py-1 text-xs font-semibold rounded bg-emerald-600 text-white hover:bg-emerald-500 flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
              title="Import Excel (.xlsx, .xls, .ods), CSV, TSV, TXT, or JSON"
            >
              <Upload className="w-3.5 h-3.5" />
              Import Data
            </button>
            <button
              type="button"
              onClick={() => {
                setSheetsAiSection('autolab');
                setSheetsAiOpen(true);
              }}
              className="px-2.5 py-1 text-xs font-medium rounded bg-indigo-600 text-white hover:bg-indigo-500 flex items-center gap-1.5 whitespace-nowrap"
            >
              <Bot className="w-3.5 h-3.5" />
              Smart Sheets AI Lab
            </button>
            <button
              type="button"
              onClick={() => {
                setSheetsAiSection('pro_econometrics');
                setSheetsAiOpen(true);
              }}
              className="px-2.5 py-1 text-xs font-medium rounded bg-slate-900 dark:bg-blue-600 text-white hover:opacity-90 flex items-center gap-1 whitespace-nowrap"
            >
              <Calculator className="w-3.5 h-3.5" />
              Pro Econometrics
            </button>
            <button
              type="button"
              onClick={() => {
                setSheetsAiSection('advanced_econometrics');
                setSheetsAiOpen(true);
              }}
              className="px-2.5 py-1 text-xs font-medium rounded bg-[#07152F] text-[#F5B942] border border-[#F5B942]/40 hover:opacity-90 flex items-center gap-1 whitespace-nowrap"
            >
              <Sparkles className="w-3.5 h-3.5" />
              Advanced Eco
            </button>
            <button
              type="button"
              onClick={() => {
                setSheetsAiSection('auto_economic');
                setSheetsAiOpen(true);
              }}
              className="px-2.5 py-1 text-xs font-medium rounded bg-emerald-600 text-white hover:bg-emerald-500 flex items-center gap-1 whitespace-nowrap"
            >
              <Sparkles className="w-3.5 h-3.5" />
              Auto Economic
            </button>
            <button
              type="button"
              onClick={() => {
                setSheetsAiSection('curves');
                setSheetsAiOpen(true);
              }}
              className="px-2.5 py-1 text-xs font-medium rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1 whitespace-nowrap"
            >
              <LineChart className="w-3.5 h-3.5" />
              Smart Curves
            </button>
            <span className="text-[11px] text-slate-400 tabular-nums whitespace-nowrap">
              {content.sheets.length} sheets · {activeSheet.isProtected ? 'Protected' : 'Editable'}
            </span>
          </div>
        </div>

        <div className="px-4 py-2 flex flex-wrap items-center gap-2 text-xs min-h-[46px]">
          {ribbonTab === 'File' && (
            <>
              <button
                type="button"
                onClick={() => importFileRef.current?.click()}
                className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-emerald-600 hover:bg-emerald-500 text-white font-semibold whitespace-nowrap cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5" />
                Import Excel / CSV / TSV / JSON
              </button>
              <button
                type="button"
                onClick={() => {
                  onChange({
                    activeSheetId: 'sheet-1',
                    sheets: [{ id: 'sheet-1', name: 'Sheet 1', cells: {}, conditionalRules: [] }],
                  });
                  setSelectedRef('A1');
                  setImportNotice({ type: 'ok', text: 'Sheet cleared.' });
                  setTimeout(() => setImportNotice(null), 2500);
                }}
                className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-rose-200 dark:border-rose-800 text-rose-700 dark:text-rose-300 hover:bg-rose-50 dark:hover:bg-rose-950/40 whitespace-nowrap cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
                Clear Sheet
              </button>
              <button type="button" onClick={() => exportXlsxFile(title, content)} className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-slate-900 dark:bg-blue-600 text-white font-medium whitespace-nowrap">
                <Download className="w-3.5 h-3.5" />
                Export XLSX
              </button>
              <button type="button" onClick={() => exportCsvFile(title, activeSheet)} className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap">
                <Download className="w-3.5 h-3.5" />
                Export CSV
              </button>
              <button type="button" onClick={() => window.print()} className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap">
                <Printer className="w-3.5 h-3.5" />
                Print Preview
              </button>
              <button
                type="button"
                onClick={() => onChange({ ...content, isWorkbookProtected: !content.isWorkbookProtected })}
                className="flex items-center gap-1.5 px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap"
              >
                {content.isWorkbookProtected ? <Lock className="w-3.5 h-3.5 text-amber-500" /> : <Unlock className="w-3.5 h-3.5" />}
                {content.isWorkbookProtected ? 'Workbook Locked' : 'Protect Workbook'}
              </button>
            </>
          )}

          {ribbonTab === 'Home' && (
            <>
              <button type="button" onClick={() => patchSelectedCellStyle({ bold: !selectedCell?.bold })} className={`p-1.5 rounded ${selectedCell?.bold ? 'bg-slate-200 dark:bg-slate-700' : 'hover:bg-slate-100 dark:hover:bg-slate-800'}`} title="Bold"><Bold className="w-4 h-4" /></button>
              <button type="button" onClick={() => patchSelectedCellStyle({ italic: !selectedCell?.italic })} className={`p-1.5 rounded ${selectedCell?.italic ? 'bg-slate-200 dark:bg-slate-700' : 'hover:bg-slate-100 dark:hover:bg-slate-800'}`} title="Italic"><Italic className="w-4 h-4" /></button>
              <button type="button" onClick={() => patchSelectedCellStyle({ underline: !selectedCell?.underline })} className={`p-1.5 rounded ${selectedCell?.underline ? 'bg-slate-200 dark:bg-slate-700' : 'hover:bg-slate-100 dark:hover:bg-slate-800'}`} title="Underline"><Underline className="w-4 h-4" /></button>

              <label className="flex items-center gap-1 px-1.5 py-1 rounded border border-slate-200 dark:border-slate-700 cursor-pointer" title="Text Color">
                <span className="font-bold">A</span>
                <input type="color" value={selectedCell?.textColor || '#0f172a'} onChange={(e) => patchSelectedCellStyle({ textColor: e.target.value })} className="w-4 h-4 p-0 border-0 bg-transparent" />
              </label>
              <label className="flex items-center gap-1 px-1.5 py-1 rounded border border-slate-200 dark:border-slate-700 cursor-pointer" title="Fill Color">
                <span>Fill</span>
                <input type="color" value={selectedCell?.bgColor || '#ffffff'} onChange={(e) => patchSelectedCellStyle({ bgColor: e.target.value })} className="w-4 h-4 p-0 border-0 bg-transparent" />
              </label>

              <button
                type="button"
                onClick={() => {
                  if (!copiedCellStyle) {
                    setCopiedCellStyle({
                      bold: selectedCell?.bold,
                      italic: selectedCell?.italic,
                      format: selectedCell?.format,
                      align: selectedCell?.align,
                      bgColor: selectedCell?.bgColor,
                      textColor: selectedCell?.textColor,
                    });
                    setStatusNote('Format Painter armed — click target cell then click Format Painter again.');
                  } else {
                    patchSelectedCellStyle(copiedCellStyle);
                    setCopiedCellStyle(null);
                  }
                }}
                className={`p-1.5 rounded ${copiedCellStyle ? 'bg-blue-100 text-blue-700' : 'hover:bg-slate-100 dark:hover:bg-slate-800'}`}
                title="Format Painter"
              >
                <Paintbrush className="w-4 h-4" />
              </button>

              <div className="h-4 w-px bg-slate-200 dark:bg-slate-700" />
              <button type="button" onClick={() => patchSelectedCellStyle({ align: 'left' })} className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><AlignLeft className="w-4 h-4" /></button>
              <button type="button" onClick={() => patchSelectedCellStyle({ align: 'center' })} className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><AlignCenter className="w-4 h-4" /></button>
              <button type="button" onClick={() => patchSelectedCellStyle({ align: 'right' })} className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><AlignRight className="w-4 h-4" /></button>
              <button type="button" onClick={() => patchSelectedCellStyle({ wrapText: !selectedCell?.wrapText })} className={`px-2 py-1 rounded border ${selectedCell?.wrapText ? 'bg-blue-50 border-blue-300 text-blue-700' : 'border-slate-200 dark:border-slate-700'}`}>
                Wrap
              </button>
              <button
                type="button"
                onClick={() => patchSelectedCellStyle({ colSpan: selectedCell?.colSpan === 2 ? 1 : 2 })}
                className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700"
              >
                {selectedCell?.colSpan === 2 ? 'Unmerge' : 'Merge 2 Cols'}
              </button>

              <div className="h-4 w-px bg-slate-200 dark:bg-slate-700" />
              <button type="button" onClick={() => patchSelectedCellStyle({ format: 'currency' })} className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Currency"><DollarSign className="w-4 h-4" /></button>
              <button type="button" onClick={() => patchSelectedCellStyle({ format: 'percent' })} className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Percent"><Percent className="w-4 h-4" /></button>
              <button type="button" onClick={() => patchSelectedCellStyle({ format: 'number' })} className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Number"><Hash className="w-4 h-4" /></button>
              <button type="button" onClick={() => patchSelectedCellStyle({ format: 'date' })} className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800" title="Date"><Calendar className="w-4 h-4" /></button>
              <button type="button" onClick={() => patchSelectedCellStyle({ decimals: (selectedCell?.decimals ?? 2) + 1 })} className="px-1.5 py-1 rounded border border-slate-200 dark:border-slate-700 font-mono-tabular">.00→</button>
              <button type="button" onClick={() => patchSelectedCellStyle({ decimals: Math.max(0, (selectedCell?.decimals ?? 2) - 1) })} className="px-1.5 py-1 rounded border border-slate-200 dark:border-slate-700 font-mono-tabular">←.0</button>
              <button type="button" onClick={() => setShowCondModal((v) => !v)} className="px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800">
                Conditional Rule
              </button>
            </>
          )}

          {ribbonTab === 'Insert' && (
            <>
              <button type="button" onClick={insertRowAboveSelected} className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap">
                + Insert Row
              </button>
              <button type="button" onClick={() => setShowPivotBuilder((v) => !v)} className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-slate-900 dark:bg-blue-600 text-white whitespace-nowrap">
                <Table2 className="w-3.5 h-3.5" />
                Pivot Table
              </button>
              <span className="text-slate-500">Chart Type:</span>
              {(['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter', 'waterfall'] as ExcelChartType[]).map((ct) => (
                <button
                  key={ct}
                  type="button"
                  onClick={() => {
                    setShowChart(true);
                    updateActiveSheet((s) => ({
                      ...s,
                      chart: {
                        ...(s.chart || {
                          title: 'Worksheet Chart',
                          labelCol: 0,
                          valueCols: [1, 2],
                          startRow: 2,
                          endRow: 6,
                        }),
                        type: ct,
                      },
                    }));
                  }}
                  className={`px-2 py-1 rounded border capitalize whitespace-nowrap ${
                    chartData.cfg.type === ct
                      ? 'bg-blue-50 border-blue-400 text-blue-700 dark:bg-blue-950/40 dark:text-blue-300'
                      : 'border-slate-200 dark:border-slate-700'
                  }`}
                >
                  {ct}
                </button>
              ))}
            </>
          )}

          {ribbonTab === 'Page Layout' && (
            <>
              <label className="flex items-center gap-1.5 cursor-pointer">
                <input
                  type="checkbox"
                  checked={activeSheet.showGridlines !== false}
                  onChange={(e) => updateActiveSheet((s) => ({ ...s, showGridlines: e.target.checked }))}
                />
                <span>Show Gridlines</span>
              </label>
              <button type="button" onClick={() => window.print()} className="flex items-center gap-1.5 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700">
                <Printer className="w-3.5 h-3.5" />
                Print Sheet
              </button>
            </>
          )}

          {ribbonTab === 'Formulas' && (
            <>
              {Object.entries(FUNCTION_CATALOG).map(([cat, formulas]) => (
                <select
                  key={cat}
                  aria-label={`${cat} Functions`}
                  defaultValue=""
                  onChange={(e) => {
                    if (e.target.value) setCellRaw(selectedRef, e.target.value);
                    e.target.value = '';
                  }}
                  className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                >
                  <option value="">{cat}</option>
                  {formulas.map((f) => (
                    <option key={f} value={f}>{f}</option>
                  ))}
                </select>
              ))}
              <button
                type="button"
                onClick={() => setShowFormulas((v) => !v)}
                className={`px-2.5 py-1 rounded border ${showFormulas ? 'bg-blue-50 border-blue-400 text-blue-700' : 'border-slate-200 dark:border-slate-700'}`}
              >
                Show Formulas
              </button>
              <button
                type="button"
                onClick={() => setTracePrecedents((v) => !v)}
                className={`px-2.5 py-1 rounded border ${tracePrecedents ? 'bg-blue-50 border-blue-400 text-blue-700' : 'border-slate-200 dark:border-slate-700'}`}
              >
                Trace Precedents
              </button>
              <div className="flex items-center gap-1">
                <input type="text" value={namedRangeName} onChange={(e) => setNamedRangeName(e.target.value)} placeholder="Name" className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 w-20 bg-slate-50 dark:bg-slate-800" />
                <input type="text" value={namedRangeRef} onChange={(e) => setNamedRangeRef(e.target.value)} placeholder="B2:B6" className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 w-20 bg-slate-50 dark:bg-slate-800" />
                <button
                  type="button"
                  onClick={() => {
                    if (!namedRangeName.trim()) return;
                    onChange({
                      ...content,
                      namedRanges: [...namedRanges, { name: namedRangeName.trim(), range: namedRangeRef.trim() }],
                    });
                    setStatusNote(`Created named range "${namedRangeName.trim()}" = ${namedRangeRef.trim()}`);
                    setNamedRangeName('');
                  }}
                  className="h-7 px-2.5 rounded bg-slate-900 dark:bg-blue-600 text-white"
                >
                  Define Name
                </button>
              </div>
            </>
          )}

          {ribbonTab === 'Data' && (
            <>
              <button
                type="button"
                onClick={() => importFileRef.current?.click()}
                className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-emerald-600 hover:bg-emerald-500 text-white font-semibold whitespace-nowrap cursor-pointer"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Import Data (XLSX/CSV/JSON)
              </button>
              <button type="button" onClick={() => sortByColumn(selectedColIdx, true)} className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                <ArrowUpDown className="w-3.5 h-3.5" />
                Sort {colIndexToLetter(selectedColIdx)} A→Z
              </button>
              <button type="button" onClick={() => sortByColumn(selectedColIdx, false)} className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                Sort {colIndexToLetter(selectedColIdx)} Z→A
              </button>
              <input type="text" value={filterText} onChange={(e) => setFilterText(e.target.value)} placeholder="Filter rows..." className="h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 w-32" />
              <button type="button" onClick={removeDuplicateRows} className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                Remove Duplicates
              </button>
              <button type="button" onClick={() => setShowValidationModal((v) => !v)} className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                Data Validation List
              </button>
              <button type="button" onClick={runDescriptiveStatsAndRegression} className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 whitespace-nowrap">
                <Calculator className="w-3.5 h-3.5" />
                Stats &amp; Regression
              </button>
              <button type="button" onClick={() => setShowGoalSeek((v) => !v)} className="flex items-center gap-1 px-2.5 py-1.5 rounded bg-blue-600 text-white whitespace-nowrap">
                <Target className="w-3.5 h-3.5" />
                Goal Seek
              </button>
            </>
          )}

          {ribbonTab === 'Data Science' && (
            <div className="flex flex-wrap items-center gap-2 w-full">
              <label className="flex items-center gap-1.5">
                <span className="text-slate-500">Y:</span>
                <select
                  value={dsDependentCol}
                  onChange={(e) => setDsDependentCol(Number(e.target.value))}
                  className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                >
                  {numericColumns.map((col) => (
                    <option key={col.colIdx} value={col.colIdx}>
                      {col.letter}: {col.label}
                    </option>
                  ))}
                </select>
              </label>
              <div className="flex items-center gap-1">
                <span className="text-slate-500">X:</span>
                {numericColumns
                  .filter((c) => c.colIdx !== dsDependentCol)
                  .map((col) => {
                    const active = dsPredictorCols.includes(col.colIdx);
                    return (
                      <button
                        key={col.colIdx}
                        type="button"
                        onClick={() => togglePredictorCol(col.colIdx)}
                        className={`px-2 py-1 rounded border text-[11px] whitespace-nowrap ${
                          active
                            ? 'bg-emerald-600 border-emerald-600 text-white font-medium'
                            : 'border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800'
                        }`}
                      >
                        {col.letter}: {col.label}
                      </button>
                    );
                  })}
              </div>
              <div className="h-4 w-px bg-slate-200 dark:bg-slate-700" />
              <button
                type="button"
                onClick={handleRunEconometricsOls}
                className="px-2.5 py-1.5 rounded bg-slate-900 dark:bg-blue-600 text-white font-medium whitespace-nowrap"
              >
                Run OLS + HC1 + VIF
              </button>
              <button
                type="button"
                onClick={handleRunCorrelationMatrix}
                className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                Correlation Matrix
              </button>
              <button
                type="button"
                onClick={handleRunDescriptiveFull}
                className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                Descriptive &amp; Outliers
              </button>
              <button
                type="button"
                onClick={handleZScoreStandardize}
                className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                Z-Score Col {colIndexToLetter(selectedColIdx)}
              </button>
              <button
                type="button"
                onClick={handleFillMissingMean}
                className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                Impute Mean
              </button>
              {onCreateReportDoc && dsOlsResult && (
                <button
                  type="button"
                  onClick={handleExportEconometricsWord}
                  className="px-2.5 py-1.5 rounded bg-emerald-700 text-white font-medium whitespace-nowrap"
                >
                  Export Report to Word
                </button>
              )}
            </div>
          )}

          {ribbonTab === 'Review' && (
            <>
              <button
                type="button"
                onClick={toggleSheetProtection}
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded border whitespace-nowrap ${
                  activeSheet.isProtected ? 'border-amber-500 bg-amber-50 text-amber-800' : 'border-slate-200 dark:border-slate-700'
                }`}
              >
                {activeSheet.isProtected ? <Lock className="w-3.5 h-3.5" /> : <Unlock className="w-3.5 h-3.5" />}
                {activeSheet.isProtected ? 'Unprotect Sheet' : 'Protect Sheet'}
              </button>
              <input
                type="text"
                value={selectedCell?.note || ''}
                onChange={(e) => patchSelectedCellStyle({ note: e.target.value })}
                placeholder={`Cell note for ${selectedRef}...`}
                className="h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 w-56"
              />
            </>
          )}

          {ribbonTab === 'View' && (
            <>
              <button
                type="button"
                onClick={() => updateActiveSheet((s) => ({ ...s, freezeRow: s.freezeRow ? 0 : 1 }))}
                className={`px-2.5 py-1.5 rounded border whitespace-nowrap ${activeSheet.freezeRow ? 'bg-blue-50 border-blue-300 text-blue-700' : 'border-slate-200 dark:border-slate-700'}`}
              >
                {activeSheet.freezeRow ? 'Unfreeze Top Row' : 'Freeze Top Row'}
              </button>
              <button
                type="button"
                onClick={() => setShowChart((v) => !v)}
                className={`flex items-center gap-1.5 px-2.5 py-1.5 rounded border whitespace-nowrap ${showChart ? 'bg-blue-50 border-blue-300 text-blue-700' : 'border-slate-200 dark:border-slate-700'}`}
              >
                <BarChart3 className="w-3.5 h-3.5" />
                {showChart ? 'Hide Chart Panel' : 'Show Chart Panel'}
              </button>
              <button type="button" onClick={duplicateActiveSheet} className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700">Duplicate Sheet</button>
              <button type="button" onClick={deleteActiveSheet} className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 text-red-600">Delete Sheet</button>
            </>
          )}

          {ribbonTab === 'Help' && (
            <div className="text-xs text-slate-600 dark:text-slate-300">
              Supports 60+ Excel functions (Math, Statistical, Financial PMT/NPV/IRR, XLOOKUP/VLOOKUP/INDEX/MATCH, Text, Date), Pivot Tables, Goal Seek, and XLSX export.
            </div>
          )}
        </div>
      </div>

      {/* Sub-Drawers: Pivot Builder, Goal Seek, Conditional Rule, Data Validation, Stats */}
      {showPivotBuilder && (
        <div className="px-4 py-2.5 bg-slate-50 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center gap-3 text-xs">
          <span className="font-semibold">Pivot Table Builder:</span>
          <label className="flex items-center gap-1.5">
            <span>Rows (Group by Col):</span>
            <select value={pivotRowCol} onChange={(e) => setPivotRowCol(Number(e.target.value))} className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
              {Array.from({ length: 8 }, (_, c) => (
                <option key={c} value={c}>Col {colIndexToLetter(c)} ({String(evaluateCell(makeCellRef(c, 1), activeSheet.cells) || '')})</option>
              ))}
            </select>
          </label>
          <label className="flex items-center gap-1.5">
            <span>Values Col:</span>
            <select value={pivotValCol} onChange={(e) => setPivotValCol(Number(e.target.value))} className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
              {Array.from({ length: 8 }, (_, c) => (
                <option key={c} value={c}>Col {colIndexToLetter(c)} ({String(evaluateCell(makeCellRef(c, 1), activeSheet.cells) || '')})</option>
              ))}
            </select>
          </label>
          <select value={pivotAgg} onChange={(e) => setPivotAgg(e.target.value as typeof pivotAgg)} className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
            <option value="SUM">SUM</option>
            <option value="AVERAGE">AVERAGE</option>
            <option value="COUNT">COUNT</option>
            <option value="MIN">MIN</option>
            <option value="MAX">MAX</option>
          </select>
          <button type="button" onClick={generatePivotSheet} className="h-7 px-3 rounded bg-blue-600 text-white font-medium">Generate Pivot Sheet</button>
          <button type="button" onClick={() => setShowPivotBuilder(false)}><X className="w-4 h-4 text-slate-400" /></button>
        </div>
      )}

      {showGoalSeek && (
        <div className="px-4 py-2.5 bg-slate-50 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center gap-2 text-xs">
          <span className="font-semibold">What-If Goal Seek:</span>
          <span>Set cell</span>
          <input type="text" value={gsTargetCell} onChange={(e) => setGsTargetCell(e.target.value)} className="h-7 w-16 px-2 rounded border border-slate-200 dark:border-slate-700 font-mono-tabular bg-white dark:bg-slate-800" />
          <span>to value</span>
          <input type="text" value={gsDesiredVal} onChange={(e) => setGsDesiredVal(e.target.value)} className="h-7 w-20 px-2 rounded border border-slate-200 dark:border-slate-700 font-mono-tabular bg-white dark:bg-slate-800" />
          <span>by changing cell</span>
          <input type="text" value={gsInputCell} onChange={(e) => setGsInputCell(e.target.value)} className="h-7 w-16 px-2 rounded border border-slate-200 dark:border-slate-700 font-mono-tabular bg-white dark:bg-slate-800" />
          <button type="button" onClick={runGoalSeek} className="h-7 px-3 rounded bg-blue-600 text-white">Solve</button>
          <button type="button" onClick={() => setShowGoalSeek(false)}><X className="w-4 h-4 text-slate-400" /></button>
        </div>
      )}

      {showCondModal && (
        <div className="px-4 py-2 bg-slate-50 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex items-center gap-2 text-xs">
          <span>Highlight {selectedRef} if value &gt;</span>
          <input type="text" value={condVal} onChange={(e) => setCondVal(e.target.value)} className="h-7 w-20 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800" />
          <button
            type="button"
            onClick={() => {
              updateActiveSheet((s) => ({
                ...s,
                conditionalRules: [
                  ...(s.conditionalRules || []),
                  { id: `cr-${Date.now()}`, range: selectedRef, operator: 'gt', value: condVal, tone: 'positive' },
                ],
              }));
              setShowCondModal(false);
            }}
            className="h-7 px-3 rounded bg-emerald-600 text-white"
          >
            Add Rule
          </button>
          <button type="button" onClick={() => setShowCondModal(false)}><X className="w-4 h-4 text-slate-400" /></button>
        </div>
      )}

      {showValidationModal && (
        <div className="px-4 py-2 bg-slate-50 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex items-center gap-2 text-xs">
          <span>Dropdown options for {selectedRef} (comma-separated):</span>
          <input type="text" value={validationInput} onChange={(e) => setValidationInput(e.target.value)} placeholder="High, Medium, Low" className="h-7 w-56 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800" />
          <button
            type="button"
            onClick={() => {
              const items = validationInput.split(',').map((x) => x.trim()).filter(Boolean);
              patchSelectedCellStyle({ validationList: items.length ? items : undefined });
              setShowValidationModal(false);
            }}
            className="h-7 px-3 rounded bg-blue-600 text-white"
          >
            Apply Dropdown
          </button>
          <button type="button" onClick={() => setShowValidationModal(false)}><X className="w-4 h-4 text-slate-400" /></button>
        </div>
      )}

      {statsOutput && (
        <div className="px-4 py-2 bg-emerald-50 dark:bg-emerald-950/30 border-b border-emerald-200 dark:border-emerald-900 text-xs font-mono-tabular flex justify-between">
          <span>{statsOutput}</span>
          <button type="button" onClick={() => setStatsOutput(null)}><X className="w-3.5 h-3.5" /></button>
        </div>
      )}

      {(dsError || dsPanelMode) && (
        <div className="px-4 py-3 bg-slate-50 dark:bg-slate-900/95 border-b border-slate-200 dark:border-slate-800 text-xs space-y-3 max-h-72 overflow-y-auto">
          <div className="flex items-center justify-between gap-2">
            <span className="font-semibold text-slate-800 dark:text-slate-100">
              {dsError
                ? 'Econometrics Engine Notice'
                : dsPanelMode === 'ols'
                ? `OLS Regression Output — Y: ${dsOlsLabels?.yName}`
                : dsPanelMode === 'corr'
                ? 'Pearson Correlation Matrix'
                : `Descriptive & Distribution Diagnostics — ${dsDescStats?.label}`}
            </span>
            <div className="flex items-center gap-2">
              {dsOlsResult && (
                <button type="button" onClick={() => setDsPanelMode('ols')} className={`px-2 py-0.5 rounded border ${dsPanelMode === 'ols' ? 'bg-slate-900 text-white border-slate-900' : 'border-slate-200 dark:border-slate-700'}`}>OLS</button>
              )}
              {dsCorrMatrix && (
                <button type="button" onClick={() => setDsPanelMode('corr')} className={`px-2 py-0.5 rounded border ${dsPanelMode === 'corr' ? 'bg-slate-900 text-white border-slate-900' : 'border-slate-200 dark:border-slate-700'}`}>Correlation</button>
              )}
              {dsDescStats && (
                <button type="button" onClick={() => setDsPanelMode('desc')} className={`px-2 py-0.5 rounded border ${dsPanelMode === 'desc' ? 'bg-slate-900 text-white border-slate-900' : 'border-slate-200 dark:border-slate-700'}`}>Descriptive</button>
              )}
              <button type="button" onClick={() => { setDsPanelMode(null); setDsError(null); }}>
                <X className="w-4 h-4 text-slate-400" />
              </button>
            </div>
          </div>

          {dsError && <div className="text-red-600 dark:text-red-400">{dsError}</div>}

          {!dsError && dsPanelMode === 'ols' && dsOlsResult && (
            <div className="space-y-2.5">
              <div className="grid grid-cols-2 sm:grid-cols-6 gap-2 font-mono-tabular">
                <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                  <div className="text-[10px] text-slate-400">N / df</div>
                  <div className="font-semibold">{dsOlsResult.n} / {dsOlsResult.dfResidual}</div>
                </div>
                <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                  <div className="text-[10px] text-slate-400">R² / Adj R²</div>
                  <div className="font-semibold">{dsOlsResult.rSquared.toFixed(3)} / {dsOlsResult.adjRSquared.toFixed(3)}</div>
                </div>
                <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                  <div className="text-[10px] text-slate-400">F-Stat (p)</div>
                  <div className="font-semibold">{dsOlsResult.fStat.toFixed(2)} ({dsOlsResult.fPValue.toFixed(3)})</div>
                </div>
                <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                  <div className="text-[10px] text-slate-400">Durbin-Watson</div>
                  <div className="font-semibold">{dsOlsResult.durbinWatson.toFixed(3)}</div>
                </div>
                <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                  <div className="text-[10px] text-slate-400">Breusch-Pagan p</div>
                  <div className="font-semibold">{dsOlsResult.breuschPaganP.toFixed(4)}</div>
                </div>
                <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                  <div className="text-[10px] text-slate-400">AIC / BIC</div>
                  <div className="font-semibold">{dsOlsResult.aic.toFixed(1)} / {dsOlsResult.bic.toFixed(1)}</div>
                </div>
              </div>
              <div className="overflow-x-auto rounded border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950">
                <table className="w-full text-left border-collapse font-mono-tabular text-[11px]">
                  <thead className="bg-slate-100 dark:bg-slate-900 text-slate-600 dark:text-slate-300">
                    <tr>
                      <th className="py-1.5 px-2.5">Variable</th>
                      <th className="py-1.5 px-2.5 text-right">Estimate</th>
                      <th className="py-1.5 px-2.5 text-right">Std. Err</th>
                      <th className="py-1.5 px-2.5 text-right">HC1 Robust SE</th>
                      <th className="py-1.5 px-2.5 text-right">t-Stat</th>
                      <th className="py-1.5 px-2.5 text-right">p-Value</th>
                      <th className="py-1.5 px-2.5 text-right">95% CI</th>
                      <th className="py-1.5 px-2.5 text-right">VIF</th>
                    </tr>
                  </thead>
                  <tbody>
                    {dsOlsResult.coefficients.map((row) => (
                      <tr key={row.name} className="border-t border-slate-100 dark:border-slate-800">
                        <td className="py-1.5 px-2.5 font-sans font-medium">{row.name}</td>
                        <td className="py-1.5 px-2.5 text-right">{row.estimate.toFixed(4)}</td>
                        <td className="py-1.5 px-2.5 text-right">{row.stdError.toFixed(4)}</td>
                        <td className="py-1.5 px-2.5 text-right">{row.robustStdError.toFixed(4)}</td>
                        <td className="py-1.5 px-2.5 text-right">{row.tStat.toFixed(3)}</td>
                        <td className={`py-1.5 px-2.5 text-right font-semibold ${row.pValue < 0.05 ? 'text-emerald-600 dark:text-emerald-400' : ''}`}>
                          {row.pValue.toFixed(4)}
                        </td>
                        <td className="py-1.5 px-2.5 text-right">[{row.ciLow.toFixed(2)}, {row.ciHigh.toFixed(2)}]</td>
                        <td className="py-1.5 px-2.5 text-right">{row.vif !== null ? row.vif.toFixed(2) : '—'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {!dsError && dsPanelMode === 'corr' && dsCorrMatrix && (
            <div className="overflow-x-auto rounded border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950">
              <table className="w-full text-left border-collapse font-mono-tabular text-[11px]">
                <thead className="bg-slate-100 dark:bg-slate-900">
                  <tr>
                    <th className="py-1.5 px-2.5">Column</th>
                    {dsCorrMatrix.labels.map((lbl) => (
                      <th key={lbl} className="py-1.5 px-2.5 text-right">{lbl}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {dsCorrMatrix.labels.map((lbl, rIdx) => (
                    <tr key={lbl} className="border-t border-slate-100 dark:border-slate-800">
                      <td className="py-1.5 px-2.5 font-sans font-medium">{lbl}</td>
                      {dsCorrMatrix.correlation[rIdx].map((rVal, cIdx) => {
                        const strength = Math.abs(rVal);
                        const bg =
                          rIdx === cIdx
                            ? 'bg-slate-100 dark:bg-slate-800'
                            : rVal > 0
                            ? `rgba(16, 185, 129, ${(strength * 0.32).toFixed(2)})`
                            : `rgba(239, 68, 68, ${(strength * 0.32).toFixed(2)})`;
                        return (
                          <td
                            key={cIdx}
                            style={rIdx === cIdx ? undefined : { backgroundColor: bg }}
                            className="py-1.5 px-2.5 text-right"
                          >
                            {rVal.toFixed(3)}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          {!dsError && dsPanelMode === 'desc' && dsDescStats && (
            <div className="grid grid-cols-2 sm:grid-cols-6 gap-2 font-mono-tabular">
              <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                <div className="text-[10px] text-slate-400">Mean / Median</div>
                <div className="font-semibold">{dsDescStats.mean.toFixed(2)} / {dsDescStats.median.toFixed(2)}</div>
              </div>
              <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                <div className="text-[10px] text-slate-400">StdDev / IQR</div>
                <div className="font-semibold">{dsDescStats.stdDev.toFixed(2)} / {dsDescStats.iqr.toFixed(2)}</div>
              </div>
              <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                <div className="text-[10px] text-slate-400">Min / Max</div>
                <div className="font-semibold">{dsDescStats.min.toFixed(2)} / {dsDescStats.max.toFixed(2)}</div>
              </div>
              <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                <div className="text-[10px] text-slate-400">Skew / Ex.Kurtosis</div>
                <div className="font-semibold">{dsDescStats.skewness.toFixed(3)} / {dsDescStats.excessKurtosis.toFixed(3)}</div>
              </div>
              <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                <div className="text-[10px] text-slate-400">Jarque-Bera (p)</div>
                <div className="font-semibold">{dsDescStats.jarqueBeraStat.toFixed(2)} ({dsDescStats.jarqueBeraP.toFixed(3)})</div>
              </div>
              <div className="p-2 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
                <div className="text-[10px] text-slate-400">1.5×IQR Outliers</div>
                <div className="font-semibold">
                  {dsDescStats.outlierValues.length ? dsDescStats.outlierValues.join(', ') : 'None'}
                </div>
              </div>
            </div>
          )}
        </div>
      )}

      {importNotice && (
        <div
          className={`px-4 py-1.5 text-xs flex items-center justify-between gap-2 border-b ${
            importNotice.type === 'ok'
              ? 'bg-emerald-50 dark:bg-emerald-950/40 border-emerald-200 dark:border-emerald-800 text-emerald-800 dark:text-emerald-200'
              : 'bg-rose-50 dark:bg-rose-950/40 border-rose-200 dark:border-rose-800 text-rose-800 dark:text-rose-200'
          }`}
        >
          <span className="font-medium">{importNotice.text}</span>
          <button
            type="button"
            onClick={() => setImportNotice(null)}
            className="opacity-70 hover:opacity-100"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Formula Bar & AI Analysis Bar */}
      <div className="flex flex-wrap items-center gap-3 px-4 py-1.5 bg-slate-50 dark:bg-slate-900/70 border-b border-slate-200 dark:border-slate-800">
        <div className="flex items-center gap-2 flex-1 min-w-[260px]">
          <span className="px-2 py-1 text-xs font-mono-tabular font-semibold bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded min-w-[44px] text-center">
            {selectedRef}
          </span>
          <span className="text-xs font-serif-doc italic text-slate-400">fx</span>
          <input
            type="text"
            value={editingRef === selectedRef ? editDraft : selectedCell?.raw ?? ''}
            onChange={(e) => {
              if (editingRef !== selectedRef) setEditingRef(selectedRef);
              setEditDraft(e.target.value);
              setCellRaw(selectedRef, e.target.value);
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') commitEdit();
            }}
            placeholder="Value or formula (=SUM, =AVERAGE, =PMT, =NPV, =XLOOKUP, =CORREL...)"
            className="flex-1 h-7 px-2.5 text-xs font-mono-tabular rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100"
          />
        </div>

        <form onSubmit={handleAiAnalyze} className="flex items-center gap-1.5 flex-1 min-w-[260px]">
          <input
            type="text"
            value={aiPrompt}
            onChange={(e) => setAiPrompt(e.target.value)}
            placeholder="Ask AI for formulas or statistical analysis..."
            className="flex-1 h-7 px-2.5 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
          />
          <button
            type="submit"
            disabled={aiLoading}
            className="h-7 px-3 text-xs font-medium rounded bg-blue-600 text-white hover:bg-blue-500 disabled:opacity-50 flex items-center gap-1 whitespace-nowrap"
          >
            <Sparkles className="w-3 h-3" />
            {aiLoading ? 'Analyzing...' : 'Analyze'}
          </button>
        </form>
      </div>

      {(aiSummary || aiError || statusNote) && (
        <div className="px-4 py-2 bg-blue-50/70 dark:bg-blue-950/30 border-b border-blue-200 dark:border-blue-900 text-xs flex items-center justify-between gap-4">
          <div className="text-slate-700 dark:text-slate-200">
            {aiError ? <span className="text-red-600 dark:text-red-400">{aiError}</span> : aiSummary || statusNote}
          </div>
          <div className="flex items-center gap-2 shrink-0">
            {aiPendingUpdates.length > 0 && (
              <button
                type="button"
                onClick={applyAiUpdates}
                className="px-2.5 py-1 rounded bg-blue-600 text-white font-medium hover:bg-blue-500 whitespace-nowrap"
              >
                Apply {aiPendingUpdates.length} Cell Updates
              </button>
            )}
            <button type="button" onClick={() => { setAiSummary(null); setAiError(null); setStatusNote(null); }}>
              <X className="w-3.5 h-3.5 text-slate-400" />
            </button>
          </div>
        </div>
      )}

      {/* Main Grid + Live Chart Sidebar */}
      <div className="flex-1 flex flex-col lg:flex-row min-h-0 overflow-hidden">
        <div className="flex-1 overflow-auto">
          <table className="border-collapse w-full text-xs">
            <thead className="sticky top-0 z-20 bg-slate-100 dark:bg-slate-900">
              <tr>
                <th className="w-10 border border-slate-200 dark:border-slate-800 py-1.5 text-center font-mono-tabular text-slate-400 font-normal">
                  #
                </th>
                {Array.from({ length: COLS }).map((_, c) => (
                  <th key={c} className="min-w-[112px] border border-slate-200 dark:border-slate-800 py-1.5 px-2 text-center font-medium text-slate-600 dark:text-slate-300">
                    {colIndexToLetter(c)}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {Array.from({ length: ROWS }).map((_, rIdx) => {
                const rowNum = rIdx + 1;
                if (filterText.trim() && rowNum > 1) {
                  const rowMatches = Array.from({ length: COLS }).some((__, c) => {
                    const val = String(evaluateCell(makeCellRef(c, rowNum), activeSheet.cells, new Set(), namedRanges));
                    return val.toLowerCase().includes(filterText.trim().toLowerCase());
                  });
                  if (!rowMatches) return null;
                }

                const isFrozenRow = Boolean(activeSheet.freezeRow && rowNum === 1);

                return (
                  <tr
                    key={rowNum}
                    className={`hover:bg-slate-50/70 dark:hover:bg-slate-900/40 ${
                      isFrozenRow ? 'sticky top-[29px] z-10 bg-slate-50 dark:bg-slate-900 shadow-xs' : ''
                    }`}
                  >
                    <td className="border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900 text-center font-mono-tabular text-slate-400 py-1">
                      {rowNum}
                    </td>
                    {Array.from({ length: COLS }).map((__, cIdx) => {
                      const ref = makeCellRef(cIdx, rowNum);
                      const cell = activeSheet.cells[ref];
                      const isSelected = selectedRef === ref;
                      const isEditing = editingRef === ref;
                      const isPrecedent = precedentSet.has(ref);
                      const evaluated = evaluateCell(ref, activeSheet.cells, new Set(), namedRanges);
                      const display = showFormulas
                        ? cell?.raw ?? ''
                        : formatCellValue(evaluated, cell?.format, cell?.decimals ?? 2);
                      const tone = checkConditionalTone(ref, evaluated);

                      const toneClass =
                        tone === 'positive'
                          ? 'bg-emerald-50 dark:bg-emerald-950/40 text-emerald-700 dark:text-emerald-300'
                          : tone === 'warning'
                          ? 'bg-amber-50 dark:bg-amber-950/40 text-amber-700 dark:text-amber-300'
                          : tone === 'negative'
                          ? 'bg-red-50 dark:bg-red-950/40 text-red-700 dark:text-red-300'
                          : '';

                      return (
                        <td
                          key={ref}
                          title={cell?.note ? `Note: ${cell.note}` : undefined}
                          onClick={() => {
                            if (editingRef && editingRef !== ref) commitEdit();
                            setSelectedRef(ref);
                          }}
                          onDoubleClick={() => startEdit(ref)}
                          style={{
                            color: cell?.textColor,
                            backgroundColor: !toneClass ? cell?.bgColor : undefined,
                          }}
                          className={`${
                            activeSheet.showGridlines === false ? 'border-0' : 'border border-slate-200 dark:border-slate-800'
                          } px-2 py-1 h-8 cursor-cell font-mono-tabular ${toneClass} ${
                            isSelected
                              ? 'ring-2 ring-inset ring-blue-600 dark:ring-blue-500'
                              : isPrecedent
                              ? 'ring-1 ring-inset ring-sky-400 bg-sky-50/40 dark:bg-sky-950/30'
                              : ''
                          } ${cell?.bold ? 'font-semibold' : ''} ${cell?.italic ? 'italic' : ''} ${
                            cell?.underline ? 'underline' : ''
                          } ${
                            cell?.align === 'right'
                              ? 'text-right'
                              : cell?.align === 'center'
                              ? 'text-center'
                              : 'text-left'
                          }`}
                        >
                          {isEditing ? (
                            cell?.validationList?.length ? (
                              <select
                                autoFocus
                                value={editDraft}
                                onChange={(e) => {
                                  setCellRaw(ref, e.target.value);
                                  setEditingRef(null);
                                }}
                                onBlur={commitEdit}
                                className="w-full h-full bg-white dark:bg-slate-900 outline-none text-xs"
                              >
                                <option value="">Select...</option>
                                {cell.validationList.map((opt) => (
                                  <option key={opt} value={opt}>{opt}</option>
                                ))}
                              </select>
                            ) : (
                              <input
                                autoFocus
                                type="text"
                                value={editDraft}
                                onChange={(e) => setEditDraft(e.target.value)}
                                onBlur={commitEdit}
                                onKeyDown={(e) => {
                                  if (e.key === 'Enter') {
                                    commitEdit();
                                    setSelectedRef(makeCellRef(cIdx, Math.min(ROWS, rowNum + 1)));
                                  } else if (e.key === 'Tab') {
                                    e.preventDefault();
                                    commitEdit();
                                    setSelectedRef(makeCellRef(Math.min(COLS - 1, cIdx + 1), rowNum));
                                  } else if (e.key === 'Escape') {
                                    setEditingRef(null);
                                  }
                                }}
                                className="w-full h-full bg-transparent outline-none font-mono-tabular text-xs"
                              />
                            )
                          ) : (
                            <span className={cell?.wrapText ? 'whitespace-normal' : 'block truncate'}>
                              {display}
                            </span>
                          )}
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        {showChart && (
          <div className="w-full lg:w-80 border-t lg:border-t-0 lg:border-s border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-900/50 p-4 flex flex-col gap-4 overflow-y-auto shrink-0">
            {Object.keys(activeSheet.cells).length === 0 ? (
              <div className="rounded-xl border-2 border-dashed border-slate-300 dark:border-slate-700 p-5 text-center space-y-3 my-auto">
                <div className="w-10 h-10 mx-auto rounded-full bg-emerald-100 dark:bg-emerald-950/60 text-emerald-600 dark:text-emerald-400 flex items-center justify-center">
                  <Upload className="w-5 h-5" />
                </div>
                <div className="space-y-1">
                  <h4 className="text-xs font-bold text-slate-800 dark:text-slate-100">Empty Worksheet</h4>
                  <p className="text-[11px] text-slate-500 dark:text-slate-400">
                    Start typing in any cell or import your Excel, CSV, TSV, ODS, TXT, or JSON data file to generate charts and run econometric analysis.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => importFileRef.current?.click()}
                  className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-semibold transition cursor-pointer"
                >
                  <FileSpreadsheet className="w-4 h-4" />
                  Import Data File
                </button>
              </div>
            ) : (
              <>
                <div className="flex items-center justify-between gap-2">
                  <h4 className="text-xs font-semibold text-slate-700 dark:text-slate-200 truncate">
                    {chartData.cfg.title}
                  </h4>
                  <span className="text-[11px] text-slate-400 uppercase">{chartData.cfg.type}</span>
                </div>
                {renderSvgChart()}
              </>
            )}
          </div>
        )}
      </div>

      {/* Worksheet Tabs Footer */}
      <div className="flex items-center justify-between gap-2 px-4 py-1.5 bg-slate-100 dark:bg-slate-900 border-t border-slate-200 dark:border-slate-800">
        <div className="flex items-center gap-1 overflow-x-auto">
          {content.sheets.map((sheet) => (
            <button
              key={sheet.id}
              type="button"
              onClick={() => onChange({ ...content, activeSheetId: sheet.id })}
              className={`px-3 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                sheet.id === activeSheet.id
                  ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white border border-slate-200 dark:border-slate-700'
                  : 'text-slate-500 hover:text-slate-800 dark:hover:text-slate-200'
              }`}
            >
              {sheet.name}
            </button>
          ))}
          <button type="button" onClick={addSheetTab} className="p-1 rounded hover:bg-slate-200 dark:hover:bg-slate-800 text-slate-500" title="Add worksheet">
            <Plus className="w-3.5 h-3.5" />
          </button>
        </div>
        <div className="hidden sm:flex items-center gap-2 text-[11px] text-slate-400 tabular-nums">
          <Eye className="w-3 h-3" />
          <span>{showFormulas ? 'Formula Audit Mode' : 'Calculated View'}</span>
          <span className="text-slate-300 dark:text-slate-700">|</span>
          <span>Developed by Slimani Salim</span>
        </div>
      </div>

      {/* SMART SHEETS AI — 16-Panel Statistics, Econometrics, Time Series, Panel, ML & Curves Studio */}
      <SmartSheetsAiModal
        open={sheetsAiOpen}
        initialSection={sheetsAiSection}
        title={title}
        content={content}
        activeSheet={activeSheet}
        onClose={() => setSheetsAiOpen(false)}
        onReplaceWorkbook={onChange}
        onUpdateActiveSheetCells={updateActiveSheet}
        onCreateDocument={
          onCreateDocument ||
          (onCreateReportDoc
            ? async (t, type, c) => {
                if (type === 'docx') await onCreateReportDoc(t, 'docx', c as DocxContent);
              }
            : undefined)
        }
      />
    </div>
  );
};
