import React, { useMemo, useState } from 'react';
import {
  Search,
  Star,
  Clock,
  Sparkles,
  Check,
  X,
  Eye,
  ArrowLeftRight,
  Building2,
  Bookmark,
} from 'lucide-react';
import {
  SLIDE_PRESETS,
  SLIDE_TEMPLATE_CATALOG,
  TEMPLATE_COLLECTIONS,
  buildTemplateDeck,
  getPresetById,
  type SlideTemplateCatalogItem,
  type TemplateCollectionId,
} from '../../data/slideTemplates';
import type { PptxContent, SlideUserTemplate } from '../../types/office';

interface SlideDesignGalleryProps {
  open: boolean;
  onClose: () => void;
  currentDeckTitle: string;
  currentDeck?: PptxContent;
  userTemplates: SlideUserTemplate[];
  onApplyTemplateDeck: (deck: PptxContent, templateName: string) => void;
  onApplyPresetThemeOnly: (presetId: string) => void;
  onSaveCurrentAsTemplate: (scope: 'my_design' | 'organization', name: string) => Promise<void>;
}

type GallerySection =
  | 'all'
  | TemplateCollectionId
  | 'presets'
  | 'favorites'
  | 'recent'
  | 'my_design'
  | 'organization'
  | 'ai_recommended';

export const SlideDesignGallery: React.FC<SlideDesignGalleryProps> = ({
  open,
  onClose,
  currentDeckTitle,
  userTemplates,
  onApplyTemplateDeck,
  onApplyPresetThemeOnly,
  onSaveCurrentAsTemplate,
}) => {
  const [section, setSection] = useState<GallerySection>('all');
  const [search, setSearch] = useState('');
  const [paletteFilter, setPaletteFilter] = useState('All');
  const [industryFilter, setIndustryFilter] = useState('All');
  const [styleFilter, setStyleFilter] = useState('All');
  const [rtlArabic, setRtlArabic] = useState(false);

  const [favorites, setFavorites] = useState<string[]>(() => {
    try {
      return JSON.parse(localStorage.getItem('so-slide-favs') || '[]');
    } catch {
      return [];
    }
  });
  const [recentIds, setRecentIds] = useState<string[]>(() => {
    try {
      return JSON.parse(localStorage.getItem('so-slide-recent') || '[]');
    } catch {
      return [];
    }
  });

  const [previewItem, setPreviewItem] = useState<SlideTemplateCatalogItem | null>(null);
  const [saveModalOpen, setSaveModalOpen] = useState(false);
  const [saveName, setSaveName] = useState(`${currentDeckTitle} Master`);
  const [saveScope, setSaveScope] = useState<'my_design' | 'organization'>('my_design');
  const [savingTpl, setSavingTpl] = useState(false);

  const aiRecommendedIds = useMemo(() => {
    const q = `${currentDeckTitle} ${search}`.toLowerCase();
    return SLIDE_TEMPLATE_CATALOG.filter((t) => {
      if (q.includes('econ') || q.includes('macro') || q.includes('algeria')) return t.collection === 'economics' || t.collection === 'gis';
      if (q.includes('ai') || q.includes('tech') || q.includes('data')) return t.collection === 'tech';
      if (q.includes('thesis') || q.includes('research') || q.includes('phd')) return t.collection === 'academic';
      return ['corporate-executive-premium', 'tech-futuristic-ai', 'economics-econometrics', 'gis-geographic-intelligence', 'professional-investor-pitch-deck'].includes(t.id);
    })
      .slice(0, 8)
      .map((t) => t.id);
  }, [currentDeckTitle, search]);

  const toggleFav = (id: string) => {
    const next = favorites.includes(id) ? favorites.filter((x) => x !== id) : [...favorites, id];
    setFavorites(next);
    localStorage.setItem('so-slide-favs', JSON.stringify(next));
  };

  const recordRecent = (id: string) => {
    const next = [id, ...recentIds.filter((x) => x !== id)].slice(0, 12);
    setRecentIds(next);
    localStorage.setItem('so-slide-recent', JSON.stringify(next));
  };

  const filteredTemplates = useMemo(() => {
    const q = search.trim().toLowerCase();
    return SLIDE_TEMPLATE_CATALOG.filter((item) => {
      if (section === 'favorites' && !favorites.includes(item.id)) return false;
      if (section === 'recent' && !recentIds.includes(item.id)) return false;
      if (section === 'ai_recommended' && !aiRecommendedIds.includes(item.id)) return false;
      if (
        ['corporate', 'tech', 'academic', 'economics', 'editorial', 'gis', 'professional'].includes(section) &&
        item.collection !== section
      ) {
        return false;
      }

      const preset = getPresetById(item.presetId);
      if (paletteFilter !== 'All' && preset.paletteFamily !== paletteFilter) return false;
      if (industryFilter !== 'All' && item.industry !== industryFilter) return false;
      if (styleFilter !== 'All' && item.style !== styleFilter) return false;

      if (q) {
        const hay = `${item.name} ${item.collectionLabel} ${item.industry} ${item.style} ${item.subtitle}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [section, search, paletteFilter, industryFilter, styleFilter, favorites, recentIds, aiRecommendedIds]);

  const filteredUserTemplates = useMemo(() => {
    return userTemplates.filter((u) => (section === 'organization' ? u.scope === 'organization' : u.scope === 'my_design'));
  }, [userTemplates, section]);

  if (!open) return null;

  const industries = ['All', ...Array.from(new Set(SLIDE_TEMPLATE_CATALOG.map((t) => t.industry)))];
  const palettes = ['All', 'Navy', 'Blue', 'Gold', 'Light', 'Dark', 'Emerald', 'Violet'];
  const styles = ['All', 'Executive', 'Technical', 'Editorial', 'Academic', 'Spatial'];

  const handleApplyTemplate = (item: SlideTemplateCatalogItem) => {
    recordRecent(item.id);
    const deck = buildTemplateDeck(item, { rtlArabic });
    onApplyTemplateDeck(deck, item.name);
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/65 backdrop-blur-xs flex items-center justify-center p-4">
      <div className="w-full max-w-6xl h-[88vh] rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 shadow-2xl flex flex-col overflow-hidden">
        {/* Top Header */}
        <div className="px-6 py-4 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between gap-4 shrink-0">
          <div>
            <h2 className="text-lg font-bold text-slate-900 dark:text-white">
              Smart Slides Design Gallery
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              70 categorized templates · 15 design systems · Editable PowerPoint &amp; Arabic RTL masters
            </p>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => setRtlArabic((v) => !v)}
              className={`px-3 py-1.5 text-xs font-medium rounded-lg border flex items-center gap-1.5 whitespace-nowrap ${
                rtlArabic
                  ? 'bg-blue-600 text-white border-blue-600'
                  : 'border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800'
              }`}
            >
              <ArrowLeftRight className="w-3.5 h-3.5" />
              {rtlArabic ? 'Arabic RTL Active' : 'Generate in Arabic RTL'}
            </button>
            <button
              type="button"
              onClick={() => setSaveModalOpen(true)}
              className="px-3 py-1.5 text-xs font-medium rounded-lg border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1.5 whitespace-nowrap"
            >
              <Bookmark className="w-3.5 h-3.5" />
              Save Current Deck as Template
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 rounded-lg text-slate-400 hover:text-slate-900 dark:hover:text-white hover:bg-slate-100 dark:hover:bg-slate-800"
              aria-label="Close Design Gallery"
            >
              <X className="w-5 h-5" />
            </button>
          </div>
        </div>

        {/* Save Template Modal Inline Bar */}
        {saveModalOpen && (
          <div className="px-6 py-3 bg-slate-50 dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center gap-3 text-xs">
            <span className="font-semibold text-slate-700 dark:text-slate-200">Save Reusable Template:</span>
            <input
              type="text"
              value={saveName}
              onChange={(e) => setSaveName(e.target.value)}
              placeholder="Template name..."
              className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 w-64"
            />
            <select
              value={saveScope}
              onChange={(e) => setSaveScope(e.target.value as 'my_design' | 'organization')}
              className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
            >
              <option value="my_design">My Designs</option>
              <option value="organization">Organization / University Library</option>
            </select>
            <button
              type="button"
              disabled={savingTpl || !saveName.trim()}
              onClick={async () => {
                setSavingTpl(true);
                await onSaveCurrentAsTemplate(saveScope, saveName.trim());
                setSavingTpl(false);
                setSaveModalOpen(false);
                setSection(saveScope);
              }}
              className="h-8 px-3.5 rounded bg-blue-600 text-white font-medium hover:bg-blue-500 disabled:opacity-50"
            >
              {savingTpl ? 'Saving...' : 'Save Template'}
            </button>
            <button type="button" onClick={() => setSaveModalOpen(false)} className="text-slate-400 hover:text-slate-700">
              Cancel
            </button>
          </div>
        )}

        {/* Filter Toolbar */}
        <div className="px-6 py-3 border-b border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/60 flex flex-wrap items-center gap-2.5 text-xs shrink-0">
          <div className="relative flex-1 min-w-[210px]">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search 70 templates, topics, GIS, econometrics..."
              className="w-full h-8 pl-8 pr-3 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 outline-none focus:border-blue-500"
            />
          </div>
          <select
            aria-label="Color palette filter"
            value={paletteFilter}
            onChange={(e) => setPaletteFilter(e.target.value)}
            className="h-8 px-2.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
          >
            {palettes.map((p) => (
              <option key={p} value={p}>
                Palette: {p}
              </option>
            ))}
          </select>
          <select
            aria-label="Industry filter"
            value={industryFilter}
            onChange={(e) => setIndustryFilter(e.target.value)}
            className="h-8 px-2.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
          >
            {industries.map((ind) => (
              <option key={ind} value={ind}>
                Industry: {ind}
              </option>
            ))}
          </select>
          <select
            aria-label="Style filter"
            value={styleFilter}
            onChange={(e) => setStyleFilter(e.target.value)}
            className="h-8 px-2.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
          >
            {styles.map((st) => (
              <option key={st} value={st}>
                Style: {st}
              </option>
            ))}
          </select>
        </div>

        {/* Main Gallery Body: Left Categories + Grid */}
        <div className="flex-1 flex min-h-0 overflow-hidden">
          <aside className="w-56 border-e border-slate-200 dark:border-slate-800 p-3 overflow-y-auto space-y-1 shrink-0 bg-slate-50/40 dark:bg-slate-950/30 text-xs">
            <button
              type="button"
              onClick={() => setSection('all')}
              className={`w-full text-left px-3 py-2 rounded-lg font-medium transition-colors ${
                section === 'all' ? 'bg-blue-600 text-white' : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              All Templates ({SLIDE_TEMPLATE_CATALOG.length})
            </button>
            <button
              type="button"
              onClick={() => setSection('presets')}
              className={`w-full text-left px-3 py-2 rounded-lg font-medium flex items-center justify-between transition-colors ${
                section === 'presets' ? 'bg-blue-600 text-white' : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              <span>15 Visual Presets</span>
              <span className="text-[11px] opacity-75 font-mono-tabular">15</span>
            </button>
            <button
              type="button"
              onClick={() => setSection('ai_recommended')}
              className={`w-full text-left px-3 py-2 rounded-lg font-medium flex items-center gap-2 transition-colors ${
                section === 'ai_recommended' ? 'bg-blue-600 text-white' : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              <Sparkles className="w-3.5 h-3.5 shrink-0" />
              <span>AI Recommended</span>
            </button>
            <button
              type="button"
              onClick={() => setSection('recent')}
              className={`w-full text-left px-3 py-2 rounded-lg font-medium flex items-center justify-between transition-colors ${
                section === 'recent' ? 'bg-blue-600 text-white' : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              <span className="flex items-center gap-2"><Clock className="w-3.5 h-3.5" /> Recently Used</span>
              <span className="text-[11px] opacity-75 font-mono-tabular">{recentIds.length}</span>
            </button>
            <button
              type="button"
              onClick={() => setSection('favorites')}
              className={`w-full text-left px-3 py-2 rounded-lg font-medium flex items-center justify-between transition-colors ${
                section === 'favorites' ? 'bg-blue-600 text-white' : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              <span className="flex items-center gap-2"><Star className="w-3.5 h-3.5" /> Favorites</span>
              <span className="text-[11px] opacity-75 font-mono-tabular">{favorites.length}</span>
            </button>
            <button
              type="button"
              onClick={() => setSection('my_design')}
              className={`w-full text-left px-3 py-2 rounded-lg font-medium flex items-center justify-between transition-colors ${
                section === 'my_design' ? 'bg-blue-600 text-white' : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              <span className="flex items-center gap-2"><Bookmark className="w-3.5 h-3.5" /> My Designs</span>
              <span className="text-[11px] opacity-75 font-mono-tabular">
                {userTemplates.filter((u) => u.scope === 'my_design').length}
              </span>
            </button>
            <button
              type="button"
              onClick={() => setSection('organization')}
              className={`w-full text-left px-3 py-2 rounded-lg font-medium flex items-center justify-between transition-colors ${
                section === 'organization' ? 'bg-blue-600 text-white' : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              <span className="flex items-center gap-2"><Building2 className="w-3.5 h-3.5" /> Organization</span>
              <span className="text-[11px] opacity-75 font-mono-tabular">
                {userTemplates.filter((u) => u.scope === 'organization').length}
              </span>
            </button>

            <div className="pt-3 pb-1 px-3 text-[11px] font-semibold text-slate-400">
              Collections
            </div>
            {TEMPLATE_COLLECTIONS.map((col) => (
              <button
                key={col.id}
                type="button"
                onClick={() => setSection(col.id)}
                className={`w-full text-left px-3 py-2 rounded-lg font-medium flex items-center justify-between transition-colors ${
                  section === col.id ? 'bg-blue-600 text-white' : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <span className="truncate">{col.shortLabel}</span>
                <span className="text-[11px] opacity-70 font-mono-tabular">10</span>
              </button>
            ))}
          </aside>

          {/* Content Grid */}
          <div className="flex-1 overflow-y-auto p-6">
            {section === 'presets' ? (
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-5">
                {SLIDE_PRESETS.map((preset) => (
                  <div
                    key={preset.id}
                    className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950 overflow-hidden flex flex-col"
                  >
                    <div
                      className="aspect-video p-5 flex flex-col justify-between relative"
                      style={{
                        background: preset.tokens.gradientCss || preset.tokens.bgHex,
                        color: preset.tokens.fgHex,
                      }}
                    >
                      <div className="text-[10px] font-semibold opacity-80" style={{ color: preset.tokens.accentHex }}>
                        {preset.styleTag} · {preset.paletteFamily}
                      </div>
                      <div>
                        <div
                          className="text-lg font-bold leading-snug"
                          style={{ fontFamily: preset.tokens.headingFont }}
                        >
                          {preset.name}
                        </div>
                        <div className="text-[11px] mt-1 opacity-80" style={{ color: preset.tokens.subHex }}>
                          {preset.tagline}
                        </div>
                      </div>
                      <div className="flex items-center gap-1.5">
                        {[preset.tokens.bgHex, preset.tokens.accentHex, preset.tokens.accentSecondaryHex, preset.tokens.fgHex].map(
                          (hex, i) => (
                            <span key={i} className="w-4 h-4 rounded-xs border border-white/20" style={{ backgroundColor: hex }} />
                          )
                        )}
                      </div>
                    </div>
                    <div className="p-3.5 flex items-center justify-between gap-2 border-t border-slate-100 dark:border-slate-800">
                      <span className="text-xs font-semibold text-slate-800 dark:text-slate-100 truncate">
                        {preset.name}
                      </span>
                      <button
                        type="button"
                        onClick={() => {
                          onApplyPresetThemeOnly(preset.id);
                          onClose();
                        }}
                        className="px-3 py-1.5 text-xs font-medium rounded-lg bg-slate-900 dark:bg-blue-600 text-white hover:opacity-90 whitespace-nowrap shrink-0"
                      >
                        Apply Theme
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            ) : section === 'my_design' || section === 'organization' ? (
              filteredUserTemplates.length === 0 ? (
                <div className="text-center py-16 space-y-3">
                  <p className="text-sm font-medium text-slate-700 dark:text-slate-200">
                    No saved templates in {section === 'organization' ? 'Organization Library' : 'My Designs'} yet.
                  </p>
                  <button
                    type="button"
                    onClick={() => setSaveModalOpen(true)}
                    className="px-4 py-2 text-xs font-medium rounded-lg bg-blue-600 text-white"
                  >
                    Save Current Presentation as Reusable Template
                  </button>
                </div>
              ) : (
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-5">
                  {filteredUserTemplates.map((tpl) => {
                    const preset = getPresetById(tpl.presetId);
                    return (
                      <div
                        key={tpl.id}
                        className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950 overflow-hidden flex flex-col"
                      >
                        <div
                          className="aspect-video p-5 flex flex-col justify-between"
                          style={{ background: preset.tokens.gradientCss || preset.tokens.bgHex, color: preset.tokens.fgHex }}
                        >
                          <div className="text-[10px]" style={{ color: preset.tokens.accentHex }}>
                            {tpl.category} · {tpl.deck.slides.length} slides
                          </div>
                          <div className="text-base font-bold">{tpl.name}</div>
                        </div>
                        <div className="p-3.5 flex items-center justify-between gap-2">
                          <span className="text-xs text-slate-500">{tpl.industry}</span>
                          <button
                            type="button"
                            onClick={() => {
                              onApplyTemplateDeck(tpl.deck, tpl.name);
                              onClose();
                            }}
                            className="px-3 py-1.5 text-xs font-medium rounded-lg bg-blue-600 text-white whitespace-nowrap"
                          >
                            Use Template
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )
            ) : (
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-5">
                {filteredTemplates.map((item) => {
                  const preset = getPresetById(item.presetId);
                  const isFav = favorites.includes(item.id);
                  return (
                    <div
                      key={item.id}
                      className="group rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-950 overflow-hidden flex flex-col hover:border-blue-500 transition-colors"
                    >
                      {/* Authentic Live Mini-Slide Thumbnail */}
                      <div
                        onClick={() => setPreviewItem(item)}
                        className="aspect-video p-4 flex flex-col justify-between relative cursor-pointer overflow-hidden"
                        style={{
                          background: preset.tokens.gradientCss || preset.tokens.bgHex,
                          color: preset.tokens.fgHex,
                        }}
                      >
                        <div className="flex items-center justify-between gap-2 text-[10px]">
                          <span className="font-semibold truncate" style={{ color: preset.tokens.accentHex }}>
                            {item.industry}
                          </span>
                          <button
                            type="button"
                            onClick={(e) => {
                              e.stopPropagation();
                              toggleFav(item.id);
                            }}
                            className="p-1 rounded hover:bg-black/20"
                            title="Favorite template"
                          >
                            <Star
                              className="w-3.5 h-3.5"
                              fill={isFav ? '#F5B942' : 'none'}
                              color={isFav ? '#F5B942' : preset.tokens.subHex}
                            />
                          </button>
                        </div>

                        <div className="my-auto">
                          <div
                            className="text-base font-bold leading-snug line-clamp-2"
                            style={{ fontFamily: preset.tokens.headingFont }}
                          >
                            {item.name}
                          </div>
                          <div
                            className="text-[11px] mt-1 line-clamp-2 opacity-85"
                            style={{ color: preset.tokens.subHex }}
                          >
                            {item.subtitle}
                          </div>
                        </div>

                        {/* Mini Visual Preview Strip representing real chart/diagram geometry */}
                        <div className="flex items-end justify-between gap-2 pt-2 border-t border-white/10">
                          <div className="flex items-end gap-1 h-4">
                            {[45, 72, 58, 95].map((hPct, bi) => (
                              <span
                                key={bi}
                                className="w-2 rounded-t-xs"
                                style={{
                                  height: `${hPct}%`,
                                  backgroundColor: bi % 2 === 0 ? preset.tokens.accentHex : preset.tokens.accentSecondaryHex,
                                }}
                              />
                            ))}
                          </div>
                          <span className="text-[10px] opacity-75" style={{ color: preset.tokens.subHex }}>
                            8 editable slides
                          </span>
                        </div>
                      </div>

                      <div className="p-3.5 flex flex-col gap-2.5 border-t border-slate-100 dark:border-slate-800">
                        <div className="flex items-center justify-between gap-2">
                          <div className="min-w-0">
                            <div className="text-xs font-semibold text-slate-900 dark:text-slate-100 truncate">
                              {item.name}
                            </div>
                            <div className="text-[11px] text-slate-500 truncate">
                              {item.style} · {item.defaultChartType} chart
                            </div>
                          </div>
                        </div>

                        <div className="flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => setPreviewItem(item)}
                            className="px-2.5 py-1.5 text-xs font-medium rounded-lg border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1 whitespace-nowrap"
                          >
                            <Eye className="w-3.5 h-3.5" />
                            Preview
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              onApplyPresetThemeOnly(item.presetId);
                              onClose();
                            }}
                            className="px-2.5 py-1.5 text-xs font-medium rounded-lg border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                          >
                            Theme Only
                          </button>
                          <button
                            type="button"
                            onClick={() => handleApplyTemplate(item)}
                            className="flex-1 px-3 py-1.5 text-xs font-medium rounded-lg bg-blue-600 text-white hover:bg-blue-500 flex items-center justify-center gap-1 whitespace-nowrap"
                          >
                            <Check className="w-3.5 h-3.5" />
                            Use Deck
                          </button>
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>

        {/* Multi-Slide Preview Overlay before applying */}
        {previewItem && (
          <div className="fixed inset-0 z-60 bg-slate-950/75 flex items-center justify-center p-6">
            <div className="w-full max-w-4xl rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 overflow-hidden shadow-2xl">
              <div className="px-5 py-3.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
                <div>
                  <h3 className="text-sm font-bold text-slate-900 dark:text-white">{previewItem.name}</h3>
                  <p className="text-xs text-slate-500">
                    {previewItem.collectionLabel} · {previewItem.style} · Preset: {getPresetById(previewItem.presetId).name}
                  </p>
                </div>
                <button type="button" onClick={() => setPreviewItem(null)} className="p-1 text-slate-400 hover:text-slate-900 dark:hover:text-white">
                  <X className="w-4 h-4" />
                </button>
              </div>
              <div className="p-5 grid grid-cols-2 md:grid-cols-4 gap-3 max-h-[60vh] overflow-y-auto bg-slate-50 dark:bg-slate-950">
                {buildTemplateDeck(previewItem, { rtlArabic }).slides.map((s, idx) => {
                  const tk = getPresetById(previewItem.presetId).tokens;
                  return (
                    <div
                      key={s.id}
                      dir={rtlArabic ? 'rtl' : 'ltr'}
                      className="aspect-video rounded-lg p-3 flex flex-col justify-between border border-white/10"
                      style={{ background: tk.gradientCss || tk.bgHex, color: tk.fgHex }}
                    >
                      <span className="text-[9px] font-mono-tabular opacity-70" style={{ color: tk.accentHex }}>
                        0{idx + 1} · {s.layout}
                      </span>
                      <div className="text-xs font-bold leading-tight line-clamp-2">{s.title}</div>
                      <div className="text-[9px] opacity-75 truncate" style={{ color: tk.subHex }}>
                        {s.subtitle || s.bullets?.[0] || s.kpis?.[0]?.label || 'Editable layout'}
                      </div>
                    </div>
                  );
                })}
              </div>
              <div className="px-5 py-3.5 border-t border-slate-200 dark:border-slate-800 flex items-center justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setPreviewItem(null)}
                  className="px-3.5 py-2 text-xs font-medium rounded-lg border border-slate-200 dark:border-slate-700"
                >
                  Back
                </button>
                <button
                  type="button"
                  onClick={() => {
                    onApplyPresetThemeOnly(previewItem.presetId);
                    setPreviewItem(null);
                    onClose();
                  }}
                  className="px-3.5 py-2 text-xs font-medium rounded-lg border border-slate-200 dark:border-slate-700"
                >
                  Apply Theme to Current Slides
                </button>
                <button
                  type="button"
                  onClick={() => {
                    handleApplyTemplate(previewItem);
                    setPreviewItem(null);
                  }}
                  className="px-4 py-2 text-xs font-medium rounded-lg bg-blue-600 text-white hover:bg-blue-500"
                >
                  Create Full Editable Deck
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
