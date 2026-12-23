import React, { useMemo, useState } from 'react';
import { Search, X, ShieldCheck, Plus } from 'lucide-react';
import { SLIDE_ASSET_LIBRARY, type SlideAssetItem } from '../../data/slideTemplates';

interface SlideAssetDrawerProps {
  open: boolean;
  onClose: () => void;
  onInsertSvgAsset: (asset: SlideAssetItem) => void;
  onApplyBackgroundAsset: (gradientCss: string) => void;
}

const CATEGORIES: Array<'All' | SlideAssetItem['category']> = [
  'All',
  'Technology',
  'Business',
  'Scientific',
  'GIS Maps',
  'Illustrations',
  'Icons',
  'Geometric',
  'Backgrounds',
];

export const SlideAssetDrawer: React.FC<SlideAssetDrawerProps> = ({
  open,
  onClose,
  onInsertSvgAsset,
  onApplyBackgroundAsset,
}) => {
  const [query, setQuery] = useState('');
  const [category, setCategory] = useState<'All' | SlideAssetItem['category']>('All');

  const items = useMemo(() => {
    const q = query.trim().toLowerCase();
    return SLIDE_ASSET_LIBRARY.filter((a) => {
      if (category !== 'All' && a.category !== category) return false;
      if (q && !`${a.title} ${a.category} ${a.tags.join(' ')}`.toLowerCase().includes(q)) return false;
      return true;
    });
  }, [query, category]);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/60 flex items-center justify-center p-4">
      <div className="w-full max-w-4xl max-h-[82vh] rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-2xl flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
          <div>
            <h3 className="text-sm font-bold text-slate-900 dark:text-white">
              Presentation Asset Library
            </h3>
            <p className="text-xs text-slate-500 flex items-center gap-1.5 mt-0.5">
              <ShieldCheck className="w-3.5 h-3.5 text-emerald-600" />
              Original license-cleared vector graphics, GIS maps &amp; backgrounds (CC0 / Royalty-Free)
            </p>
          </div>
          <button type="button" onClick={onClose} className="p-1.5 text-slate-400 hover:text-slate-900 dark:hover:text-white">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="px-5 py-3 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center gap-2 bg-slate-50/70 dark:bg-slate-950/60">
          <div className="relative flex-1 min-w-[200px]">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Search icons, GIS maps, diagrams, backgrounds..."
              className="w-full h-8 pl-8 pr-3 text-xs rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
            />
          </div>
          <div className="flex flex-wrap gap-1">
            {CATEGORIES.map((cat) => (
              <button
                key={cat}
                type="button"
                onClick={() => setCategory(cat)}
                className={`px-2.5 py-1 text-[11px] font-medium rounded-md transition-colors whitespace-nowrap ${
                  category === cat
                    ? 'bg-blue-600 text-white'
                    : 'bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300 border border-slate-200 dark:border-slate-700'
                }`}
              >
                {cat}
              </button>
            ))}
          </div>
        </div>

        <div className="flex-1 overflow-y-auto p-5 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
          {items.map((asset) => (
            <div
              key={asset.id}
              className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950 overflow-hidden flex flex-col"
            >
              <div className="aspect-video bg-slate-100 dark:bg-slate-900 flex items-center justify-center p-3 overflow-hidden">
                {asset.svgCode ? (
                  <div className="w-full h-full flex items-center justify-center [&>svg]:max-h-full [&>svg]:max-w-full" dangerouslySetInnerHTML={{ __html: asset.svgCode }} />
                ) : (
                  <div className="w-full h-full rounded-lg" style={{ background: asset.gradientBg }} />
                )}
              </div>
              <div className="p-3 space-y-2">
                <div className="text-xs font-semibold text-slate-900 dark:text-slate-100">{asset.title}</div>
                <div className="text-[11px] text-slate-500">
                  {asset.category} · {asset.attribution}
                </div>
                <div className="text-[10px] text-emerald-700 dark:text-emerald-400">
                  License: {asset.license}
                </div>
                <button
                  type="button"
                  onClick={() => {
                    if (asset.kind === 'background' && asset.gradientBg) {
                      onApplyBackgroundAsset(asset.gradientBg);
                    } else {
                      onInsertSvgAsset(asset);
                    }
                    onClose();
                  }}
                  className="w-full py-1.5 text-xs font-medium rounded-lg bg-slate-900 dark:bg-blue-600 text-white hover:opacity-90 flex items-center justify-center gap-1"
                >
                  <Plus className="w-3.5 h-3.5" />
                  {asset.kind === 'background' ? 'Apply Slide Background' : 'Insert Editable Vector'}
                </button>
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};
