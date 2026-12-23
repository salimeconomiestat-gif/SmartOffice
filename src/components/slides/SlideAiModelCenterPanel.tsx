import React, { useEffect, useState } from 'react';
import {
  Cpu,
  HardDrive,
  RefreshCw,
  CheckCircle2,
  XCircle,
  AlertTriangle,
  Bot,
  ShieldCheck,
  Loader2,
  Server,
  Cloud,
} from 'lucide-react';
import type {
  SlideAiAgentId,
  SlideAiAgentSetting,
  SlideAiProviderProfile,
  SlideAgentJob,
  SlideHardwareProfile,
} from '../../types/office';

interface SlideAiModelCenterPanelProps {
  onStatusToast?: (msg: string) => void;
}

export const SlideAiModelCenterPanel: React.FC<SlideAiModelCenterPanelProps> = ({ onStatusToast }) => {
  const [hardware, setHardware] = useState<SlideHardwareProfile | null>(null);
  const [providers, setProviders] = useState<SlideAiProviderProfile[]>([]);
  const [agents, setAgents] = useState<SlideAiAgentSetting[]>([]);
  const [jobs, setJobs] = useState<SlideAgentJob[]>([]);
  const [loading, setLoading] = useState(true);
  const [probingId, setProbingId] = useState<string | null>(null);
  const [endpointDrafts, setEndpointDrafts] = useState<Record<string, string>>({});
  const [subView, setSubView] = useState<'models' | 'agents' | 'jobs'>('models');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const loadAll = async () => {
    setLoading(true);
    setErrorMsg(null);
    try {
      const [hwRes, provRes, agRes, jobRes] = await Promise.all([
        fetch('/api/slides-ai/hardware'),
        fetch('/api/slides-ai/providers'),
        fetch('/api/slides-ai/agents'),
        fetch('/api/slides-ai/jobs'),
      ]);
      if (hwRes.ok) {
        const d = await hwRes.json();
        setHardware(d.hardware || null);
      }
      if (provRes.ok) {
        const d = await provRes.json();
        const list = (d.providers || []) as SlideAiProviderProfile[];
        setProviders(list);
        const drafts: Record<string, string> = {};
        list.forEach((p) => {
          drafts[p.id] = p.endpointUrl;
        });
        setEndpointDrafts(drafts);
      }
      if (agRes.ok) {
        const d = await agRes.json();
        setAgents(d.agents || []);
      }
      if (jobRes.ok) {
        const d = await jobRes.json();
        setJobs(d.jobs || []);
      }
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Could not load AI Model Center state.');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    void loadAll();
  }, []);

  const probeProvider = async (id: string) => {
    setProbingId(id);
    setErrorMsg(null);
    try {
      const endpointUrl = endpointDrafts[id];
      if (endpointUrl && !endpointUrl.startsWith('local://') && !endpointUrl.startsWith('cloud://')) {
        const patchRes = await fetch(`/api/slides-ai/providers/${id}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ endpointUrl }),
        });
        if (!patchRes.ok) {
          const e = await patchRes.json().catch(() => ({}));
          setErrorMsg(e.error || 'Endpoint rejected.');
          setProbingId(null);
          return;
        }
      }
      const res = await fetch(`/api/slides-ai/providers/${id}/probe`, { method: 'POST' });
      const data = await res.json();
      if (res.ok && data.provider) {
        setProviders((prev) => prev.map((p) => (p.id === id ? data.provider : p)));
        onStatusToast?.(`${data.provider.name}: ${data.provider.status}`);
      } else {
        setErrorMsg(data.error || 'Connection test failed.');
      }
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Connection test error.');
    } finally {
      setProbingId(null);
    }
  };

  const updateProvider = async (
    id: string,
    patch: Partial<Pick<SlideAiProviderProfile, 'enabled' | 'defaultModel'>>
  ) => {
    const res = await fetch(`/api/slides-ai/providers/${id}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(patch),
    });
    if (res.ok) {
      const data = await res.json();
      setProviders((prev) => prev.map((p) => (p.id === id ? data.provider : p)));
    }
  };

  const updateAgent = async (
    id: SlideAiAgentId,
    patch: Partial<Pick<SlideAiAgentSetting, 'enabled' | 'preferredProviderId'>>
  ) => {
    const res = await fetch(`/api/slides-ai/agents/${id}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(patch),
    });
    if (res.ok) {
      const data = await res.json();
      setAgents((prev) => prev.map((a) => (a.id === id ? data.agent : a)));
    }
  };

  const cancelJob = async (id: string) => {
    const res = await fetch(`/api/slides-ai/jobs/${id}/cancel`, { method: 'POST' });
    if (res.ok) {
      const data = await res.json();
      setJobs((prev) => prev.map((j) => (j.id === id ? data.job : j)));
    }
  };

  const localProviders = providers.filter((p) => p.category === 'free_local_oss');
  const cloudProviders = providers.filter((p) => p.category !== 'free_local_oss');

  if (loading) {
    return (
      <div className="flex items-center justify-center py-16 text-xs text-slate-500 gap-2">
        <Loader2 className="w-4 h-4 animate-spin" />
        Detecting hardware &amp; loading AI Model Center...
      </div>
    );
  }

  return (
    <div className="space-y-5 text-xs">
      {/* Hardware Profile Banner */}
      {hardware && (
        <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900/70 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2 font-semibold text-slate-900 dark:text-white">
              <Cpu className="w-4 h-4 text-blue-600 dark:text-blue-400" />
              Hardware &amp; Local Inference Profile
            </div>
            <button
              type="button"
              onClick={() => void loadAll()}
              className="px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 hover:bg-white dark:hover:bg-slate-800 flex items-center gap-1 whitespace-nowrap"
            >
              <RefreshCw className="w-3 h-3" />
              Refresh Status
            </button>
          </div>
          <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
            <div className="p-2.5 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
              <div className="text-[11px] text-slate-500">CPU Cores</div>
              <div className="text-base font-bold font-mono-tabular mt-0.5">{hardware.cpuCores} cores</div>
              <div className="text-[10px] text-slate-400 truncate mt-0.5">{hardware.platform} / {hardware.arch}</div>
            </div>
            <div className="p-2.5 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
              <div className="text-[11px] text-slate-500">System RAM</div>
              <div className="text-base font-bold font-mono-tabular mt-0.5">{hardware.totalRamGb} GB</div>
              <div className="text-[10px] text-slate-400 font-mono-tabular mt-0.5">{hardware.freeRamGb} GB free</div>
            </div>
            <div className="p-2.5 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
              <div className="text-[11px] text-slate-500">Recommended Profile</div>
              <div className="text-sm font-bold text-blue-700 dark:text-blue-400 capitalize mt-0.5">
                {hardware.recommendedProfile.replace('_', ' ')}
              </div>
              <div className="text-[10px] text-slate-400 truncate mt-0.5">{hardware.quantizationHint}</div>
            </div>
            <div className="p-2.5 rounded bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
              <div className="text-[11px] text-slate-500">Recommended Local LLM</div>
              <div className="text-[11px] font-semibold text-slate-800 dark:text-slate-100 mt-0.5 truncate">
                {hardware.recommendedLlm}
              </div>
              <div className="text-[10px] text-slate-400 truncate mt-0.5">{hardware.recommendedImageEngine}</div>
            </div>
          </div>
          <div className="flex items-start gap-2 text-[11px] text-amber-800 dark:text-amber-300 bg-amber-50 dark:bg-amber-950/30 border border-amber-200 dark:border-amber-900/60 rounded px-3 py-2">
            <AlertTriangle className="w-3.5 h-3.5 shrink-0 mt-0.5" />
            <span>{hardware.disclosure}</span>
          </div>
        </div>
      )}

      {errorMsg && (
        <div className="px-3 py-2 rounded border border-rose-200 dark:border-rose-900 bg-rose-50 dark:bg-rose-950/30 text-rose-700 dark:text-rose-300 text-[11px]">
          {errorMsg}
        </div>
      )}

      {/* Sub-Navigation */}
      <div className="flex items-center gap-2 border-b border-slate-200 dark:border-slate-800 pb-2">
        <button
          type="button"
          onClick={() => setSubView('models')}
          className={`px-3 py-1.5 rounded font-medium flex items-center gap-1.5 whitespace-nowrap ${
            subView === 'models' ? 'bg-slate-900 dark:bg-blue-600 text-white' : 'text-slate-600 dark:text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800'
          }`}
        >
          <HardDrive className="w-3.5 h-3.5" />
          Model Providers ({providers.length})
        </button>
        <button
          type="button"
          onClick={() => setSubView('agents')}
          className={`px-3 py-1.5 rounded font-medium flex items-center gap-1.5 whitespace-nowrap ${
            subView === 'agents' ? 'bg-slate-900 dark:bg-blue-600 text-white' : 'text-slate-600 dark:text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800'
          }`}
        >
          <Bot className="w-3.5 h-3.5" />
          Agent Control Center ({agents.length})
        </button>
        <button
          type="button"
          onClick={() => setSubView('jobs')}
          className={`px-3 py-1.5 rounded font-medium flex items-center gap-1.5 whitespace-nowrap ${
            subView === 'jobs' ? 'bg-slate-900 dark:bg-blue-600 text-white' : 'text-slate-600 dark:text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800'
          }`}
        >
          <ShieldCheck className="w-3.5 h-3.5" />
          Run History &amp; Logs ({jobs.length})
        </button>
      </div>

      {subView === 'models' && (
        <div className="space-y-5">
          <div className="space-y-2.5">
            <div className="flex items-center gap-2 font-semibold text-slate-900 dark:text-white">
              <Server className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />
              Free &amp; Open-Source Local Inference Adapters ($0/token)
            </div>
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-3">
              {localProviders.map((p) => (
                <div
                  key={p.id}
                  className="p-3.5 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950 space-y-2.5"
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className="min-w-0">
                      <div className="font-semibold text-slate-900 dark:text-white flex items-center gap-2">
                        <span className="truncate">{p.name}</span>
                      </div>
                      <div className="text-[10px] text-slate-500 mt-0.5 uppercase tracking-wide font-medium">
                        {p.kind === 'image' ? 'Image Engine' : 'Text / LLM'} · Free Local Open-Source
                      </div>
                    </div>
                    <label className="flex items-center gap-1.5 text-[11px] shrink-0 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={p.enabled}
                        onChange={(e) => void updateProvider(p.id, { enabled: e.target.checked })}
                      />
                      Enabled
                    </label>
                  </div>

                  <div className="text-[11px] space-y-1 text-slate-600 dark:text-slate-300">
                    <div><span className="text-slate-400">License:</span> {p.license}</div>
                    <div><span className="text-slate-400">Hardware:</span> {p.hardwareRequirement}</div>
                    <div><span className="text-slate-400">Privacy:</span> {p.privacyNote}</div>
                  </div>

                  <div className="flex flex-wrap items-center gap-2 pt-1">
                    {!p.endpointUrl.startsWith('local://') && (
                      <input
                        type="text"
                        value={endpointDrafts[p.id] ?? p.endpointUrl}
                        onChange={(e) => setEndpointDrafts((prev) => ({ ...prev, [p.id]: e.target.value }))}
                        placeholder="http://127.0.0.1:11434"
                        className="flex-1 min-w-[160px] h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900 font-mono text-[11px]"
                      />
                    )}
                    <select
                      value={p.defaultModel}
                      onChange={(e) => void updateProvider(p.id, { defaultModel: e.target.value })}
                      className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px] max-w-[175px]"
                    >
                      {p.supportedModels.map((m) => (
                        <option key={m} value={m}>{m}</option>
                      ))}
                    </select>
                    <button
                      type="button"
                      disabled={probingId === p.id}
                      onClick={() => void probeProvider(p.id)}
                      className="h-7 px-2.5 rounded border border-slate-300 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 text-[11px] font-medium whitespace-nowrap flex items-center gap-1"
                    >
                      {probingId === p.id ? <Loader2 className="w-3 h-3 animate-spin" /> : <RefreshCw className="w-3 h-3" />}
                      Test Connection
                    </button>
                  </div>

                  <div className="flex items-center gap-1.5 text-[11px] pt-0.5">
                    {p.status === 'connected' ? (
                      <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                    ) : p.status === 'error' ? (
                      <XCircle className="w-3.5 h-3.5 text-rose-600 shrink-0" />
                    ) : (
                      <AlertTriangle className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                    )}
                    <span className={p.status === 'connected' ? 'text-emerald-700 dark:text-emerald-400' : 'text-slate-500'}>
                      {p.lastMessage || 'Not tested yet — click Test Connection to verify local runtime.'}
                    </span>
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div className="space-y-2.5">
            <div className="flex items-center gap-2 font-semibold text-slate-900 dark:text-white">
              <Cloud className="w-4 h-4 text-blue-600 dark:text-blue-400" />
              Optional Cloud AI Services (Never Required for Local Core)
            </div>
            <div className="grid grid-cols-1 gap-3">
              {cloudProviders.map((p) => (
                <div
                  key={p.id}
                  className="p-3.5 rounded-lg border border-blue-200 dark:border-blue-900/60 bg-blue-50/40 dark:bg-blue-950/20 space-y-2"
                >
                  <div className="flex items-start justify-between gap-2">
                    <div>
                      <div className="font-semibold text-slate-900 dark:text-white">{p.name}</div>
                      <div className="text-[10px] text-blue-700 dark:text-blue-400 font-medium mt-0.5 uppercase tracking-wide">
                        Cloud Tier · Optional Hybrid (Environment-Managed Credential)
                      </div>
                    </div>
                    <button
                      type="button"
                      disabled={probingId === p.id}
                      onClick={() => void probeProvider(p.id)}
                      className="h-7 px-2.5 rounded border border-blue-300 dark:border-blue-800 bg-white dark:bg-slate-900 text-[11px] font-medium whitespace-nowrap"
                    >
                      {probingId === p.id ? 'Checking...' : 'Check Server Status'}
                    </button>
                  </div>
                  <div className="text-[11px] space-y-1 text-slate-600 dark:text-slate-300">
                    <div><span className="text-slate-400">Pricing / Limits:</span> {p.pricingNote}</div>
                    <div><span className="text-slate-400">License:</span> {p.license}</div>
                    <div><span className="text-slate-400">Privacy:</span> {p.privacyNote}</div>
                  </div>
                  {p.lastMessage && (
                    <div className={`text-[11px] font-medium ${p.status === 'connected' ? 'text-emerald-700 dark:text-emerald-400' : 'text-amber-700 dark:text-amber-400'}`}>
                      {p.lastMessage}
                    </div>
                  )}
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {subView === 'agents' && (
        <div className="rounded-lg border border-slate-200 dark:border-slate-800 overflow-x-auto bg-white dark:bg-slate-950">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900 text-[11px] font-semibold text-slate-500">
                <th className="py-2.5 px-3">Active</th>
                <th className="py-2.5 px-3">Specialized Agent</th>
                <th className="py-2.5 px-3">Responsibilities</th>
                <th className="py-2.5 px-3">Assigned Engine</th>
                <th className="py-2.5 px-3">Last Status</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {agents.map((a) => (
                <tr key={a.id} className="align-top">
                  <td className="py-2.5 px-3">
                    <input
                      type="checkbox"
                      checked={a.enabled}
                      onChange={(e) => void updateAgent(a.id, { enabled: e.target.checked })}
                      aria-label={`Enable ${a.name}`}
                    />
                  </td>
                  <td className="py-2.5 px-3 whitespace-nowrap font-semibold text-slate-900 dark:text-white">
                    {a.name}
                    <div className="text-[10px] font-normal text-slate-400 capitalize">{a.kind}</div>
                  </td>
                  <td className="py-2.5 px-3 text-slate-600 dark:text-slate-300 min-w-[240px]">{a.role}</td>
                  <td className="py-2.5 px-3">
                    <select
                      value={a.preferredProviderId}
                      onChange={(e) => void updateAgent(a.id, { preferredProviderId: e.target.value })}
                      className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px]"
                    >
                      {providers.map((p) => (
                        <option key={p.id} value={p.id}>{p.name}</option>
                      ))}
                    </select>
                  </td>
                  <td className="py-2.5 px-3 whitespace-nowrap">
                    <span
                      className={`font-semibold capitalize ${
                        a.status === 'completed'
                          ? 'text-emerald-600 dark:text-emerald-400'
                          : a.status === 'error'
                          ? 'text-rose-600'
                          : 'text-slate-500'
                      }`}
                    >
                      {a.status}
                    </span>
                    {a.lastTask && <div className="text-[10px] text-slate-400 max-w-[180px] truncate">{a.lastTask}</div>}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      {subView === 'jobs' && (
        <div className="space-y-3">
          {jobs.length === 0 ? (
            <div className="p-8 rounded-lg border border-dashed border-slate-300 dark:border-slate-700 text-center text-slate-500">
              No multi-agent generation runs logged yet. Run a presentation workflow in the AI Presentation tab.
            </div>
          ) : (
            jobs.map((job) => (
              <div key={job.id} className="p-3.5 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950 space-y-2">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <div className="font-semibold text-slate-900 dark:text-white">{job.title}</div>
                    <div className="text-[11px] text-slate-500 font-mono-tabular">
                      {job.workflowId} · {job.executionMode} · {job.slideCount} slides · {job.generatedAssetsCount} assets · {job.estimatedCostNote}
                    </div>
                  </div>
                  <div className="flex items-center gap-2">
                    <span className={`font-semibold capitalize ${job.status === 'completed' ? 'text-emerald-600' : job.status === 'cancelled' ? 'text-amber-600' : 'text-blue-600'}`}>
                      {job.status}
                    </span>
                    {job.status === 'running' && (
                      <button
                        type="button"
                        onClick={() => void cancelJob(job.id)}
                        className="px-2 py-1 rounded border border-rose-300 text-rose-600 text-[11px]"
                      >
                        Cancel
                      </button>
                    )}
                  </div>
                </div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-1.5 pt-1">
                  {job.steps.map((s, i) => (
                    <div key={i} className="text-[11px] px-2.5 py-1.5 rounded bg-slate-50 dark:bg-slate-900 border border-slate-100 dark:border-slate-800 flex items-center justify-between gap-2">
                      <span className="font-medium truncate">{s.agentName}</span>
                      <span className="text-slate-400 font-mono-tabular shrink-0">{s.status} · {s.durationMs}ms</span>
                    </div>
                  ))}
                </div>
                {job.warnings.length > 0 && (
                  <div className="text-[10px] text-amber-700 dark:text-amber-400 space-y-0.5 pt-1">
                    {job.warnings.map((w, i) => <div key={i}>• {w}</div>)}
                  </div>
                )}
              </div>
            ))
          )}
        </div>
      )}
    </div>
  );
};
