import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  MapPin,
  Sliders,
  Download,
  FilePlus2,
  Plus,
  Trash2,
  AlertCircle,
  ExternalLink,
  Loader2,
  CheckCircle2,
} from 'lucide-react';
import type {
  DocModuleType,
  PolicySimulationInput,
  PolicySimulationResult,
  RegionalDevIndicator,
} from '../types/office';

interface NationalDevLabStudioProps {
  onOpenDoc: (id: string) => void;
  onRefreshDocuments: () => void;
}

type GisMetric = 'score' | 'unemployment' | 'digital' | 'investment';

export const NationalDevLabStudio: React.FC<NationalDevLabStudioProps> = ({
  onOpenDoc,
  onRefreshDocuments,
}) => {
  const [regions, setRegions] = useState<RegionalDevIndicator[]>([]);
  const [geojson, setGeojson] = useState<unknown>(null);
  const [selectedRegionId, setSelectedRegionId] = useState<string>('');
  const [gisMetric, setGisMetric] = useState<GisMetric>('score');

  const [policy, setPolicy] = useState<PolicySimulationInput>({
    investmentDeltaPct: 12,
    taxRateDeltaPct: -2,
    digitalSpendDeltaPct: 20,
    horizonYears: 5,
  });
  const [simulation, setSimulation] = useState<PolicySimulationResult | null>(null);
  const [olsSummary, setOlsSummary] = useState<{
    rSquared: number;
    adjRSquared: number;
    fStat: number;
    coefficients: Array<{ name: string; estimate: number; robustPValue: number }>;
  } | null>(null);

  const [generatingDocs, setGeneratingDocs] = useState(false);
  const [createdDocs, setCreatedDocs] = useState<Array<{ id: string; title: string; type: DocModuleType }>>([]);
  const [showAddForm, setShowAddForm] = useState(false);
  const [newReg, setNewReg] = useState({
    regionCode: '',
    regionName: '',
    corridor: 'Highlands' as RegionalDevIndicator['corridor'],
    gdpGrowthPct: 3.8,
    unemploymentPct: 11.5,
    inflationPct: 4.1,
    publicInvestmentM: 1250,
    digitalIndex: 62,
    populationM: 1.1,
  });

  const loadRegions = useCallback(async () => {
    const res = await fetch('/api/devlab/regions');
    if (res.ok) {
      const data = await res.json();
      setRegions(data.regions || []);
      setGeojson(data.geojson || null);
      if (!selectedRegionId && data.regions?.length) {
        setSelectedRegionId(data.regions[0].id);
      }
    }
  }, [selectedRegionId]);

  const runSimulation = useCallback(async (inputs: PolicySimulationInput) => {
    const res = await fetch('/api/devlab/simulate', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(inputs),
    });
    if (res.ok) {
      const data = await res.json();
      setSimulation(data.simulation);
      setOlsSummary(data.olsSummary || null);
    }
  }, []);

  useEffect(() => {
    void loadRegions();
  }, [loadRegions]);

  useEffect(() => {
    if (regions.length > 0) {
      void runSimulation(policy);
    }
  }, [regions, policy, runSimulation]);

  const selectedRegion = useMemo(
    () => regions.find((r) => r.id === selectedRegionId) || regions[0] || null,
    [regions, selectedRegionId]
  );

  const simByRegionId = useMemo(() => {
    const map = new Map<string, PolicySimulationResult['regionalSummary'][number]>();
    for (const s of simulation?.regionalSummary || []) {
      map.set(s.id, s);
    }
    return map;
  }, [simulation]);

  const metricColor = (r: RegionalDevIndicator): { fill: string; display: string } => {
    const summary = simByRegionId.get(r.id);
    if (gisMetric === 'unemployment') {
      const fill = r.unemploymentPct >= 13 ? '#dc2626' : r.unemploymentPct >= 10.5 ? '#d97706' : '#16a34a';
      return { fill, display: `${r.unemploymentPct}%` };
    }
    if (gisMetric === 'digital') {
      const fill = r.digitalIndex >= 70 ? '#2563eb' : r.digitalIndex >= 55 ? '#0284c7' : '#64748b';
      return { fill, display: `${r.digitalIndex}/100` };
    }
    if (gisMetric === 'investment') {
      const fill = r.publicInvestmentM >= 1800 ? '#059669' : r.publicInvestmentM >= 1300 ? '#0d9488' : '#64748b';
      return { fill, display: `$${r.publicInvestmentM}M` };
    }
    const score = summary?.baseScore ?? 50;
    const fill = score >= 70 ? '#16a34a' : score >= 58 ? '#2563eb' : '#d97706';
    return { fill, display: `${score}` };
  };

  const handleDownloadGeoJson = () => {
    if (!geojson) return;
    const blob = new Blob([JSON.stringify(geojson, null, 2)], { type: 'application/geo+json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'national_development_regions.geojson';
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleGenerateDeliverables = async () => {
    setGeneratingDocs(true);
    try {
      const res = await fetch('/api/devlab/deliverables', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          ...policy,
          title: `National Policy Brief (${policy.horizonYears}-Yr Horizon)`,
        }),
      });
      if (res.ok) {
        const data = await res.json();
        setCreatedDocs(data.createdDocs || []);
        onRefreshDocuments();
      }
    } finally {
      setGeneratingDocs(false);
    }
  };

  const handleAddRegion = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newReg.regionCode.trim() || !newReg.regionName.trim()) return;
    const res = await fetch('/api/devlab/regions', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        ...newReg,
        mapX: 140 + ((regions.length * 65) % 260),
        mapY: 110 + ((regions.length * 48) % 210),
      }),
    });
    if (res.ok) {
      setShowAddForm(false);
      setNewReg({
        regionCode: '',
        regionName: '',
        corridor: 'Highlands',
        gdpGrowthPct: 3.8,
        unemploymentPct: 11.5,
        inflationPct: 4.1,
        publicInvestmentM: 1250,
        digitalIndex: 62,
        populationM: 1.1,
      });
      await loadRegions();
    }
  };

  const handleDeleteRegion = async (id: string) => {
    if (regions.length <= 3) return;
    await fetch(`/api/devlab/regions/${encodeURIComponent(id)}`, { method: 'DELETE' });
    await loadRegions();
  };

  // Scenario chart geometry
  const trajectory = simulation?.trajectory || [];
  const allVals = trajectory.flatMap((t) => [t.optimisticGdp, t.baselineGdp, t.pessimisticGdp]);
  const minVal = allVals.length ? Math.floor(Math.min(...allVals) - 0.5) : 0;
  const maxVal = allVals.length ? Math.ceil(Math.max(...allVals) + 0.5) : 8;
  const toChartX = (idx: number) => 46 + (idx / Math.max(trajectory.length - 1, 1)) * 410;
  const toChartY = (val: number) => 165 - ((val - minVal) / Math.max(maxVal - minVal, 1)) * 135;

  return (
    <div className="flex-1 overflow-y-auto p-6 space-y-6 bg-slate-50 dark:bg-slate-950">
      {/* Header */}
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <h1 className="text-xl font-bold tracking-tight text-slate-900 dark:text-white">
            National Development Intelligence Lab &amp; GIS Spatial Studio
          </h1>
          <p className="text-xs text-slate-500 dark:text-slate-400 mt-1 max-w-2xl">
            Regional economic comparison, spatial gap mapping, 3-scenario policy simulation, and traceable executive decision reports.
          </p>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={handleDownloadGeoJson}
            className="px-3 py-1.5 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-1.5 whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            Export GeoJSON
          </button>

          <button
            type="button"
            onClick={() => void handleGenerateDeliverables()}
            disabled={generatingDocs}
            className="px-3.5 py-1.5 text-xs font-semibold rounded-md bg-blue-600 hover:bg-blue-500 text-white flex items-center gap-1.5 whitespace-nowrap disabled:opacity-50"
          >
            {generatingDocs ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <FilePlus2 className="w-3.5 h-3.5" />}
            Generate Report &amp; Deck
          </button>
        </div>
      </div>

      {/* Created Deliverables Banner */}
      {createdDocs.length > 0 && (
        <div className="rounded-lg bg-white dark:bg-slate-900 border border-emerald-200 dark:border-emerald-800 p-4 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2 text-xs font-semibold text-emerald-700 dark:text-emerald-400">
            <CheckCircle2 className="w-4 h-4 shrink-0" />
            Generated policy deliverables with embedded simulation equations &amp; limitations:
          </div>
          <div className="flex items-center gap-2">
            {createdDocs.map((d) => (
              <button
                key={d.id}
                type="button"
                onClick={() => onOpenDoc(d.id)}
                className="px-3 py-1.5 text-xs font-medium rounded border border-slate-200 dark:border-slate-700 hover:border-blue-500 flex items-center gap-1.5"
              >
                <ExternalLink className="w-3 h-3" />
                {d.title} ({d.type.toUpperCase()})
              </button>
            ))}
          </div>
        </div>
      )}

      {/* Top KPI Strip */}
      {simulation && (
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
          <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
            <div className="text-[11px] font-medium text-slate-500">Tracked Regions</div>
            <div className="text-2xl font-bold tabular-nums mt-1">{regions.length}</div>
          </div>
          <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
            <div className="text-[11px] font-medium text-slate-500">Simulated Mean Growth</div>
            <div className="text-2xl font-bold tabular-nums text-emerald-600 dark:text-emerald-400 mt-1">
              {simulation.nationalAvgGrowth}%
            </div>
          </div>
          <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
            <div className="text-[11px] font-medium text-slate-500">Regional Gap Dispersion (SD)</div>
            <div className="text-2xl font-bold tabular-nums text-amber-600 dark:text-amber-400 mt-1">
              {simulation.nationalGapStdDev} pts
            </div>
          </div>
          <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800">
            <div className="text-[11px] font-medium text-slate-500">Cross-Regional OLS Fit (R²)</div>
            <div className="text-2xl font-bold tabular-nums text-blue-600 dark:text-blue-400 mt-1">
              {olsSummary ? olsSummary.rSquared.toFixed(3) : '—'}
            </div>
          </div>
        </div>
      )}

      {/* Spatial Choropleth Map + Policy Simulator Split */}
      <div className="grid grid-cols-1 xl:grid-cols-2 gap-4 items-stretch">
        {/* Left: GIS Choropleth Spatial Explorer */}
        <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 flex flex-col overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2 text-xs font-semibold text-slate-800 dark:text-slate-100">
              <MapPin className="w-4 h-4 text-blue-600" />
              GIS Spatial Development Choropleth
            </div>
            <div className="flex items-center gap-1">
              {(
                [
                  { id: 'score', label: 'Dev Score' },
                  { id: 'unemployment', label: 'Unemployment' },
                  { id: 'digital', label: 'Digital Index' },
                  { id: 'investment', label: 'Investment' },
                ] as Array<{ id: GisMetric; label: string }>
              ).map((m) => (
                <button
                  key={m.id}
                  type="button"
                  onClick={() => setGisMetric(m.id)}
                  className={`px-2 py-1 text-[11px] font-medium rounded whitespace-nowrap ${
                    gisMetric === m.id
                      ? 'bg-slate-900 dark:bg-blue-600 text-white'
                      : 'text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800'
                  }`}
                >
                  {m.label}
                </button>
              ))}
            </div>
          </div>

          <div className="p-4 flex-1 flex flex-col justify-between gap-4">
            <svg viewBox="0 0 500 390" className="w-full h-72 rounded bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
              {/* Stylized territorial contour + economic corridors */}
              <polygon
                points="75,65 425,52 440,140 395,250 340,365 215,365 135,280 65,175"
                fill="rgba(148, 163, 184, 0.12)"
                stroke="#94a3b8"
                strokeWidth="1.2"
              />
              <line x1="125" y1="96" x2="250" y2="72" stroke="#cbd5e1" strokeDasharray="4 3" />
              <line x1="250" y1="72" x2="375" y2="84" stroke="#cbd5e1" strokeDasharray="4 3" />
              <line x1="250" y1="72" x2="315" y2="138" stroke="#cbd5e1" strokeDasharray="4 3" />
              <line x1="315" y1="138" x2="338" y2="225" stroke="#cbd5e1" strokeDasharray="4 3" />
              <line x1="338" y1="225" x2="295" y2="345" stroke="#cbd5e1" strokeDasharray="4 3" />

              {regions.map((r) => {
                const { fill, display } = metricColor(r);
                const active = selectedRegion?.id === r.id;
                const radius = Math.max(14, Math.min(28, 12 + r.populationM * 4));
                return (
                  <g
                    key={r.id}
                    onClick={() => setSelectedRegionId(r.id)}
                    className="cursor-pointer"
                  >
                    <circle
                      cx={r.mapX}
                      cy={r.mapY}
                      r={radius}
                      fill={fill}
                      fillOpacity={0.22}
                      stroke={active ? '#0f172a' : fill}
                      strokeWidth={active ? 2.5 : 1.5}
                    />
                    <circle cx={r.mapX} cy={r.mapY} r={5} fill={fill} />
                    <text
                      x={r.mapX + radius + 5}
                      y={r.mapY - 2}
                      fontSize="10.5"
                      fontWeight="600"
                      fill="currentColor"
                      className="text-slate-800 dark:text-slate-100"
                    >
                      {r.regionName}
                    </text>
                    <text x={r.mapX + radius + 5} y={r.mapY + 11} fontSize="9.5" fill="#64748b">
                      {r.regionCode} · {display}
                    </text>
                  </g>
                );
              })}
            </svg>

            {selectedRegion && (
              <div className="p-3 rounded border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs">
                <div>
                  <div className="text-[10px] text-slate-400">Selected Region</div>
                  <div className="font-semibold truncate">{selectedRegion.regionName}</div>
                </div>
                <div>
                  <div className="text-[10px] text-slate-400">Coordinates</div>
                  <div className="font-mono-tabular">
                    {selectedRegion.lat.toFixed(2)}°, {selectedRegion.lon.toFixed(2)}°
                  </div>
                </div>
                <div>
                  <div className="text-[10px] text-slate-400">Dev Gap to Leading</div>
                  <div className="font-mono-tabular font-semibold text-amber-600 dark:text-amber-400">
                    {simByRegionId.get(selectedRegion.id)?.gapToLeading ?? 0} pts
                  </div>
                </div>
                <div>
                  <div className="text-[10px] text-slate-400">Public Investment</div>
                  <div className="font-mono-tabular font-semibold">${selectedRegion.publicInvestmentM}M</div>
                </div>
              </div>
            )}
          </div>
        </div>

        {/* Right: Policy Simulator Levers & 3-Scenario Trajectory */}
        <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 flex flex-col overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between gap-2">
            <div className="flex items-center gap-2 text-xs font-semibold text-slate-800 dark:text-slate-100">
              <Sliders className="w-4 h-4 text-emerald-600" />
              Policy Levers &amp; 3-Scenario Growth Simulator
            </div>
            <span className="text-[11px] font-mono-tabular text-slate-400">
              Horizon: {policy.horizonYears} yrs
            </span>
          </div>

          <div className="p-4 space-y-4">
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
              <label className="space-y-1">
                <div className="flex justify-between">
                  <span className="text-slate-600 dark:text-slate-300">Public Investment Δ</span>
                  <span className="font-mono-tabular font-semibold">
                    {policy.investmentDeltaPct >= 0 ? '+' : ''}
                    {policy.investmentDeltaPct}%
                  </span>
                </div>
                <input
                  type="range"
                  min={-30}
                  max={50}
                  value={policy.investmentDeltaPct}
                  onChange={(e) => setPolicy((p) => ({ ...p, investmentDeltaPct: Number(e.target.value) }))}
                  className="w-full accent-blue-600"
                />
              </label>

              <label className="space-y-1">
                <div className="flex justify-between">
                  <span className="text-slate-600 dark:text-slate-300">Corporate/Tax Burden Δ</span>
                  <span className="font-mono-tabular font-semibold">
                    {policy.taxRateDeltaPct >= 0 ? '+' : ''}
                    {policy.taxRateDeltaPct}%
                  </span>
                </div>
                <input
                  type="range"
                  min={-15}
                  max={15}
                  value={policy.taxRateDeltaPct}
                  onChange={(e) => setPolicy((p) => ({ ...p, taxRateDeltaPct: Number(e.target.value) }))}
                  className="w-full accent-blue-600"
                />
              </label>

              <label className="space-y-1">
                <div className="flex justify-between">
                  <span className="text-slate-600 dark:text-slate-300">Digital &amp; R&amp;D Capex Δ</span>
                  <span className="font-mono-tabular font-semibold">
                    {policy.digitalSpendDeltaPct >= 0 ? '+' : ''}
                    {policy.digitalSpendDeltaPct}%
                  </span>
                </div>
                <input
                  type="range"
                  min={-20}
                  max={50}
                  value={policy.digitalSpendDeltaPct}
                  onChange={(e) => setPolicy((p) => ({ ...p, digitalSpendDeltaPct: Number(e.target.value) }))}
                  className="w-full accent-blue-600"
                />
              </label>

              <label className="space-y-1">
                <div className="flex justify-between">
                  <span className="text-slate-600 dark:text-slate-300">Simulation Horizon</span>
                  <span className="font-mono-tabular font-semibold">{policy.horizonYears} Years</span>
                </div>
                <input
                  type="range"
                  min={2}
                  max={8}
                  value={policy.horizonYears}
                  onChange={(e) => setPolicy((p) => ({ ...p, horizonYears: Number(e.target.value) }))}
                  className="w-full accent-blue-600"
                />
              </label>
            </div>

            {/* Scenario Fan SVG Chart */}
            {trajectory.length > 0 && (
              <div className="space-y-2">
                <svg viewBox="0 0 480 200" className="w-full h-44 bg-slate-50 dark:bg-slate-950 rounded border border-slate-200 dark:border-slate-800">
                  {/* Horizontal Grid */}
                  {[0, 0.25, 0.5, 0.75, 1].map((frac) => {
                    const yVal = minVal + (maxVal - minVal) * frac;
                    const yPos = toChartY(yVal);
                    return (
                      <g key={frac}>
                        <line x1="46" y1={yPos} x2="460" y2={yPos} stroke="#e2e8f0" strokeWidth="1" />
                        <text x="8" y={yPos + 3} fontSize="9.5" fill="#64748b">
                          {yVal.toFixed(1)}%
                        </text>
                      </g>
                    );
                  })}

                  {/* Optimistic / Baseline / Pessimistic Paths */}
                  <polyline
                    fill="none"
                    stroke="#16a34a"
                    strokeWidth="2"
                    points={trajectory.map((t, i) => `${toChartX(i)},${toChartY(t.optimisticGdp)}`).join(' ')}
                  />
                  <polyline
                    fill="none"
                    stroke="#2563eb"
                    strokeWidth="2"
                    strokeDasharray="4 3"
                    points={trajectory.map((t, i) => `${toChartX(i)},${toChartY(t.baselineGdp)}`).join(' ')}
                  />
                  <polyline
                    fill="none"
                    stroke="#dc2626"
                    strokeWidth="2"
                    points={trajectory.map((t, i) => `${toChartX(i)},${toChartY(t.pessimisticGdp)}`).join(' ')}
                  />

                  {trajectory.map((t, i) => (
                    <g key={t.year}>
                      <circle cx={toChartX(i)} cy={toChartY(t.optimisticGdp)} r="3" fill="#16a34a" />
                      <circle cx={toChartX(i)} cy={toChartY(t.baselineGdp)} r="3" fill="#2563eb" />
                      <circle cx={toChartX(i)} cy={toChartY(t.pessimisticGdp)} r="3" fill="#dc2626" />
                      <text x={toChartX(i)} y="186" textAnchor="middle" fontSize="9.5" fill="#64748b">
                        {t.year}
                      </text>
                    </g>
                  ))}
                </svg>

                <div className="flex flex-wrap items-center justify-between text-[11px] text-slate-500">
                  <div className="flex items-center gap-4">
                    <span className="text-emerald-700 dark:text-emerald-400 font-semibold">— Optimistic GDP</span>
                    <span className="text-blue-600 dark:text-blue-400 font-semibold">- - Baseline GDP</span>
                    <span className="text-rose-600 dark:text-rose-400 font-semibold">— Pessimistic GDP</span>
                  </div>
                  <span className="font-mono-tabular">
                    End-Horizon Unemp: {trajectory[trajectory.length - 1]?.projectedUnemployment}% · Infl:{' '}
                    {trajectory[trajectory.length - 1]?.projectedInflation}%
                  </span>
                </div>
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Explicit Equations, Assumptions & Limitations Disclosure */}
      {simulation && (
        <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 p-5 space-y-3">
          <div className="flex items-center gap-2 text-xs font-bold text-slate-900 dark:text-white">
            <AlertCircle className="w-4 h-4 text-amber-600" />
            Model Transparency: Calibrated Equations, Assumptions &amp; Explicit Limitations
          </div>
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-4 text-xs">
            <div className="space-y-1.5">
              <div className="font-semibold text-slate-700 dark:text-slate-200">Structural Equations</div>
              {simulation.equations.map((eq, i) => (
                <div key={i} className="font-mono text-[11px] p-1.5 rounded bg-slate-50 dark:bg-slate-950 text-slate-700 dark:text-slate-300">
                  {eq}
                </div>
              ))}
            </div>
            <div className="space-y-1.5">
              <div className="font-semibold text-slate-700 dark:text-slate-200">Modeling Assumptions</div>
              <ul className="space-y-1 text-slate-600 dark:text-slate-400">
                {simulation.assumptions.map((a, i) => (
                  <li key={i}>• {a}</li>
                ))}
              </ul>
            </div>
            <div className="space-y-1.5">
              <div className="font-semibold text-slate-700 dark:text-slate-200">Known Analytical Limitations</div>
              <ul className="space-y-1 text-slate-600 dark:text-slate-400">
                {simulation.limitations.map((l, i) => (
                  <li key={i}>• {l}</li>
                ))}
              </ul>
            </div>
          </div>
        </div>
      )}

      {/* Regional Indicators Table & CRUD */}
      <div className="rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between gap-2">
          <span className="text-xs font-semibold text-slate-800 dark:text-slate-100">
            Regional Indicators &amp; Development Gap Matrix (SQLite)
          </span>
          <button
            type="button"
            onClick={() => setShowAddForm((v) => !v)}
            className="px-2.5 py-1 text-xs font-medium rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1"
          >
            <Plus className="w-3.5 h-3.5" />
            Add Region
          </button>
        </div>

        {showAddForm && (
          <form onSubmit={handleAddRegion} className="p-4 border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 grid grid-cols-2 sm:grid-cols-5 gap-2 text-xs">
            <input
              type="text"
              placeholder="Code (e.g. DZ-23)"
              value={newReg.regionCode}
              onChange={(e) => setNewReg((s) => ({ ...s, regionCode: e.target.value }))}
              className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
              required
            />
            <input
              type="text"
              placeholder="Region Name"
              value={newReg.regionName}
              onChange={(e) => setNewReg((s) => ({ ...s, regionName: e.target.value }))}
              className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
              required
            />
            <select
              value={newReg.corridor}
              onChange={(e) => setNewReg((s) => ({ ...s, corridor: e.target.value as RegionalDevIndicator['corridor'] }))}
              className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
            >
              <option value="North">North</option>
              <option value="West">West</option>
              <option value="East">East</option>
              <option value="Highlands">Highlands</option>
              <option value="South">South</option>
            </select>
            <input
              type="number"
              step="0.1"
              placeholder="GDP Growth %"
              value={newReg.gdpGrowthPct}
              onChange={(e) => setNewReg((s) => ({ ...s, gdpGrowthPct: Number(e.target.value) }))}
              className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
            />
            <button type="submit" className="h-8 px-3 rounded bg-blue-600 text-white font-semibold hover:bg-blue-500">
              Save Region
            </button>
          </form>
        )}

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900/60 text-[11px] font-semibold text-slate-500">
                <th className="py-2.5 px-4">Code</th>
                <th className="py-2.5 px-4">Region</th>
                <th className="py-2.5 px-4">Corridor</th>
                <th className="py-2.5 px-4 text-right">Growth</th>
                <th className="py-2.5 px-4 text-right">Unemp.</th>
                <th className="py-2.5 px-4 text-right">Digital</th>
                <th className="py-2.5 px-4 text-right">Invest. ($M)</th>
                <th className="py-2.5 px-4 text-right">Dev Score</th>
                <th className="py-2.5 px-4 text-right">Gap</th>
                <th className="py-2.5 px-4 text-right">Sim. Growth</th>
                <th className="py-2.5 px-3"></th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800 tabular-nums">
              {regions.map((r) => {
                const simRow = simByRegionId.get(r.id);
                return (
                  <tr
                    key={r.id}
                    onClick={() => setSelectedRegionId(r.id)}
                    className={`cursor-pointer hover:bg-slate-50 dark:hover:bg-slate-800/40 ${
                      selectedRegion?.id === r.id ? 'bg-blue-50/50 dark:bg-blue-950/20' : ''
                    }`}
                  >
                    <td className="py-2.5 px-4 font-mono text-slate-500">{r.regionCode}</td>
                    <td className="py-2.5 px-4 font-semibold text-slate-800 dark:text-slate-100">{r.regionName}</td>
                    <td className="py-2.5 px-4 text-slate-500">{r.corridor}</td>
                    <td className="py-2.5 px-4 text-right">{r.gdpGrowthPct}%</td>
                    <td className="py-2.5 px-4 text-right">{r.unemploymentPct}%</td>
                    <td className="py-2.5 px-4 text-right">{r.digitalIndex}</td>
                    <td className="py-2.5 px-4 text-right">${r.publicInvestmentM}</td>
                    <td className="py-2.5 px-4 text-right font-semibold">{simRow?.baseScore ?? '—'}</td>
                    <td className="py-2.5 px-4 text-right text-amber-600 dark:text-amber-400">
                      {simRow ? `${simRow.gapToLeading} pts` : '—'}
                    </td>
                    <td className="py-2.5 px-4 text-right font-semibold text-emerald-600 dark:text-emerald-400">
                      {simRow ? `${simRow.simulatedGrowthPct}%` : '—'}
                    </td>
                    <td className="py-2.5 px-3 text-right">
                      {regions.length > 3 && (
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            void handleDeleteRegion(r.id);
                          }}
                          className="text-slate-400 hover:text-rose-600"
                          title="Delete region"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      <div className="pt-4 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400">
        <span>National Development &amp; GIS Spatial Policy Lab</span>
        <span className="font-medium">Developed by Slimani Salim</span>
      </div>
    </div>
  );
};
