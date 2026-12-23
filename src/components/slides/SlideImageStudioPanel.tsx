import React, { useEffect, useState } from 'react';
import {
  Sparkles,
  Wand2,
  Star,
  Trash2,
  Loader2,
  ImagePlus,
  Layers,
  Info,
} from 'lucide-react';
import type {
  SlideAiProviderProfile,
  SlideGeneratedAsset,
  SlideImageStylePreset,
  SlideItem,
} from '../../types/office';

interface SlideImageStudioPanelProps {
  activeSlide?: SlideItem;
  onInsertAssetIntoSlide: (asset: SlideGeneratedAsset) => void;
  onApplyAssetBackground: (asset: SlideGeneratedAsset) => void;
}

const IMAGE_STYLES: Array<{ id: SlideImageStylePreset; label: string }> = [
  { id: 'photorealistic', label: 'Photorealistic (Editorial)' },
  { id: 'cinematic', label: 'Cinematic Scene' },
  { id: 'scientific', label: 'Scientific Illustration' },
  { id: 'corporate', label: 'Corporate & Business' },
  { id: 'editorial', label: 'Editorial Magazine' },
  { id: 'minimalist', label: 'Minimalist' },
  { id: '3d_render', label: '3D Isometric Render' },
  { id: 'flat_vector', label: 'Flat Vector' },
  { id: 'infographic', label: 'Infographic Asset' },
  { id: 'architectural', label: 'Architectural Grid' },
  { id: 'geographic_gis', label: 'Geographic / GIS Map' },
  { id: 'background', label: 'Clean Slide Background' },
];

export const SlideImageStudioPanel: React.FC<SlideImageStudioPanelProps> = ({
  activeSlide,
  onInsertAssetIntoSlide,
  onApplyAssetBackground,
}) => {
  const [assets, setAssets] = useState<SlideGeneratedAsset[]>([]);
  const [providers, setProviders] = useState<SlideAiProviderProfile[]>([]);
  const [prompt, setPrompt] = useState('Executive digital transformation corridor with connected data nodes and clean lighting');
  const [negativePrompt, setNegativePrompt] = useState('blurry, watermark, cluttered text, low contrast');
  const [stylePreset, setStylePreset] = useState<SlideImageStylePreset>('corporate');
  const [aspectRatio, setAspectRatio] = useState<'16:9' | '4:3' | '1:1' | '3:4'>('16:9');
  const [seed, setSeed] = useState(4207);
  const [batchCount, setBatchCount] = useState(2);
  const [providerId, setProviderId] = useState('prov-procedural-svg');
  const [favoritesOnly, setFavoritesOnly] = useState(false);
  const [busy, setBusy] = useState(false);
  const [notice, setNotice] = useState<string | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const loadData = async () => {
    try {
      const [aRes, pRes] = await Promise.all([fetch('/api/slides-ai/assets'), fetch('/api/slides-ai/providers')]);
      if (aRes.ok) {
        const d = await aRes.json();
        setAssets(d.assets || []);
      }
      if (pRes.ok) {
        const d = await pRes.json();
        setProviders(((d.providers || []) as SlideAiProviderProfile[]).filter((p) => p.kind === 'image'));
      }
    } catch {
      // ignore offline load
    }
  };

  useEffect(() => {
    void loadData();
  }, []);

  const handleSuggestPrompt = async () => {
    if (!activeSlide) return;
    setBusy(true);
    setErrorMsg(null);
    try {
      const res = await fetch('/api/slides-ai/assets/suggest-prompt', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          title: activeSlide.title,
          subtitle: activeSlide.subtitle,
          bullets: activeSlide.bullets,
          visualStyle: stylePreset,
          useCloud: false,
        }),
      });
      const data = await res.json();
      if (res.ok) {
        setPrompt(data.prompt);
        setNegativePrompt(data.negativePrompt);
        if (data.recommendedStyle) setStylePreset(data.recommendedStyle);
      }
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Prompt assistant error.');
    } finally {
      setBusy(false);
    }
  };

  const handleGenerate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!prompt.trim()) return;
    setBusy(true);
    setErrorMsg(null);
    setNotice(null);
    try {
      const res = await fetch('/api/slides-ai/assets/generate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          prompt,
          negativePrompt,
          stylePreset,
          aspectRatio,
          seed,
          providerId,
          count: batchCount,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Image generation failed');
      setAssets((prev) => [...(data.assets || []), ...prev]);
      setNotice(data.note || 'Generated visual asset(s) saved locally.');
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Generation error.');
    } finally {
      setBusy(false);
    }
  };

  const handleFavorite = async (id: string) => {
    const res = await fetch(`/api/slides-ai/assets/${id}/favorite`, { method: 'PATCH' });
    if (res.ok) {
      const data = await res.json();
      setAssets((prev) => prev.map((a) => (a.id === id ? data.asset : a)));
    }
  };

  const handleDelete = async (id: string) => {
    const res = await fetch(`/api/slides-ai/assets/${id}`, { method: 'DELETE' });
    if (res.ok) {
      setAssets((prev) => prev.filter((a) => a.id !== id));
    }
  };

  const visibleAssets = favoritesOnly ? assets.filter((a) => a.isFavorite) : assets;

  return (
    <div className="space-y-5 text-xs">
      <form onSubmit={handleGenerate} className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900/70 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="font-semibold text-slate-900 dark:text-white">
            Image &amp; Visual Asset Generation Studio
          </div>
          {activeSlide && (
            <button
              type="button"
              disabled={busy}
              onClick={() => void handleSuggestPrompt()}
              className="px-2.5 py-1 rounded border border-blue-300 dark:border-blue-800 text-blue-700 dark:text-blue-300 bg-white dark:bg-slate-950 flex items-center gap-1"
            >
              <Wand2 className="w-3.5 h-3.5" />
              Prompt from Active Slide
            </button>
          )}
        </div>

        <textarea
          rows={2}
          value={prompt}
          onChange={(e) => setPrompt(e.target.value)}
          placeholder="Describe the illustration, background, GIS map motif, or scientific diagram visual..."
          className="w-full p-2.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950 outline-none resize-none"
        />

        <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5">
          <input
            type="text"
            value={negativePrompt}
            onChange={(e) => setNegativePrompt(e.target.value)}
            placeholder="Negative prompt (for ComfyUI / SDXL / FLUX)"
            className="h-8 px-2.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950"
          />
          <select
            value={providerId}
            onChange={(e) => setProviderId(e.target.value)}
            className="h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950"
          >
            {providers.length === 0 && (
              <option value="prov-procedural-svg">Local Vector Art Engine (Zero-GPU, CC0)</option>
            )}
            {providers.map((p) => (
              <option key={p.id} value={p.id}>
                {p.name} ({p.status})
              </option>
            ))}
          </select>
        </div>

        <div className="grid grid-cols-2 md:grid-cols-5 gap-2.5 items-center">
          <select
            value={stylePreset}
            onChange={(e) => setStylePreset(e.target.value as SlideImageStylePreset)}
            className="h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950"
          >
            {IMAGE_STYLES.map((s) => (
              <option key={s.id} value={s.id}>{s.label}</option>
            ))}
          </select>

          <select
            value={aspectRatio}
            onChange={(e) => setAspectRatio(e.target.value as typeof aspectRatio)}
            className="h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950"
          >
            <option value="16:9">16:9 Widescreen</option>
            <option value="4:3">4:3 Classic</option>
            <option value="1:1">1:1 Square</option>
            <option value="3:4">3:4 Portrait</option>
          </select>

          <label className="flex items-center gap-1.5 bg-white dark:bg-slate-950 border border-slate-300 dark:border-slate-700 rounded h-8 px-2">
            <span className="text-slate-400">Seed</span>
            <input
              type="number"
              value={seed}
              onChange={(e) => setSeed(Number(e.target.value))}
              className="w-full bg-transparent outline-none font-mono-tabular"
            />
          </label>

          <select
            value={batchCount}
            onChange={(e) => setBatchCount(Number(e.target.value))}
            className="h-8 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950"
          >
            <option value={1}>1 Variation</option>
            <option value={2}>Batch: 2 Assets</option>
            <option value={3}>Batch: 3 Assets</option>
            <option value={4}>Batch: 4 Assets</option>
          </select>

          <button
            type="submit"
            disabled={busy}
            className="h-8 px-4 rounded bg-blue-600 hover:bg-blue-500 text-white font-semibold flex items-center justify-center gap-1.5 whitespace-nowrap disabled:opacity-50"
          >
            {busy ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Sparkles className="w-3.5 h-3.5" />}
            Generate Local
          </button>
        </div>

        <div className="flex items-start gap-1.5 text-[11px] text-slate-500">
          <Info className="w-3.5 h-3.5 shrink-0 mt-0.5 text-blue-500" />
          <span>
            Zero-GPU Local Vector Art Engine produces crisp royalty-free CC0 SVG illustrations instantly on any device. For photorealistic raster diffusion (SDXL / FLUX.1 Schnell), start ComfyUI locally with 8–24 GB VRAM and test connection in AI Models.
          </span>
        </div>

        {notice && (
          <div className="px-3 py-2 rounded border border-blue-200 dark:border-blue-900 bg-blue-50/60 dark:bg-blue-950/30 text-blue-800 dark:text-blue-200 text-[11px]">
            {notice}
          </div>
        )}
        {errorMsg && (
          <div className="px-3 py-2 rounded border border-rose-200 dark:border-rose-900 bg-rose-50 dark:bg-rose-950/30 text-rose-700 dark:text-rose-300 text-[11px]">
            {errorMsg}
          </div>
        )}
      </form>

      {/* Asset Gallery */}
      <div className="space-y-3">
        <div className="flex items-center justify-between">
          <div className="font-semibold text-slate-900 dark:text-white">
            Generated Visual Library ({visibleAssets.length})
          </div>
          <label className="flex items-center gap-1.5 cursor-pointer text-slate-600 dark:text-slate-300">
            <input type="checkbox" checked={favoritesOnly} onChange={(e) => setFavoritesOnly(e.target.checked)} />
            Favorites Only
          </label>
        </div>

        {visibleAssets.length === 0 ? (
          <div className="p-8 rounded-lg border border-dashed border-slate-300 dark:border-slate-700 text-center text-slate-500">
            No generated assets yet. Use the form above to synthesize local CC0 visual illustrations or backgrounds.
          </div>
        ) : (
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
            {visibleAssets.map((asset) => (
              <div
                key={asset.id}
                className="rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950 overflow-hidden flex flex-col"
              >
                <div className="aspect-video bg-slate-900 overflow-hidden">
                  <img src={asset.dataUrl} alt={asset.prompt} className="w-full h-full object-cover" />
                </div>
                <div className="p-3 space-y-2 flex-1 flex flex-col justify-between">
                  <div>
                    <div className="font-medium text-slate-800 dark:text-slate-100 line-clamp-2">{asset.prompt}</div>
                    <div className="text-[10px] text-slate-400 font-mono-tabular mt-1">
                      {asset.stylePreset} · {asset.resolution} · seed {asset.seed}
                    </div>
                    <div className="text-[10px] text-emerald-700 dark:text-emerald-400 mt-0.5 truncate">
                      {asset.license}
                    </div>
                  </div>

                  <div className="flex items-center gap-1.5 pt-1">
                    <button
                      type="button"
                      onClick={() => onInsertAssetIntoSlide(asset)}
                      className="flex-1 h-7 px-2 rounded bg-blue-600 hover:bg-blue-500 text-white font-medium flex items-center justify-center gap-1"
                    >
                      <ImagePlus className="w-3 h-3" />
                      Insert
                    </button>
                    <button
                      type="button"
                      onClick={() => onApplyAssetBackground(asset)}
                      className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1"
                      title="Use as slide background"
                    >
                      <Layers className="w-3 h-3" />
                      BG
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleFavorite(asset.id)}
                      className={`h-7 px-2 rounded border border-slate-200 dark:border-slate-700 ${
                        asset.isFavorite ? 'text-amber-500' : 'text-slate-400'
                      }`}
                      title="Favorite"
                    >
                      <Star className={`w-3.5 h-3.5 ${asset.isFavorite ? 'fill-amber-400' : ''}`} />
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleDelete(asset.id)}
                      className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 text-rose-500 hover:bg-rose-50 dark:hover:bg-rose-950/30"
                      title="Delete"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
};
