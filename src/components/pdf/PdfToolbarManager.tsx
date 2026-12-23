import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  ChevronRight,
  Lock,
  Unlock,
  SlidersHorizontal,
  Search,
  Binoculars,
  FilePlus,
  Save,
  Undo2,
  Printer,
  Zap,
  X,
  RotateCcw,
} from 'lucide-react';

export type MainTabId =
  | 'home'
  | 'view'
  | 'comment'
  | 'protect'
  | 'forms'
  | 'organize'
  | 'convert'
  | 'share'
  | 'review'
  | 'bookmarks'
  | 'help'
  | 'edit'
  | 'agents'
  | 'visuals'
  | 'ocr';

export interface ToolbarConfig {
  mainTabs: Record<MainTabId, boolean>;
  otherToolbars: {
    quickAccess: boolean;
    quickFind: boolean;
    quickLaunch: boolean;
  };
  documentToolbars: {
    documentOptions: boolean;
    launchApplication: boolean;
    pageLayout: boolean;
    pageNavigation: boolean;
    pageZoom: boolean;
  };
  lockAllToolbars: boolean;
  lockAllToolPanes: boolean;
}

export const DEFAULT_TOOLBAR_CONFIG: ToolbarConfig = {
  mainTabs: {
    home: true,
    view: true,
    comment: true,
    protect: true,
    forms: true,
    organize: true,
    convert: true,
    share: true,
    review: true,
    bookmarks: true,
    help: true,
    edit: true,
    agents: true,
    visuals: true,
    ocr: true,
  },
  otherToolbars: {
    quickAccess: true,
    quickFind: true,
    quickLaunch: true,
  },
  documentToolbars: {
    documentOptions: true,
    launchApplication: true,
    pageLayout: true,
    pageNavigation: true,
    pageZoom: true,
  },
  lockAllToolbars: false,
  lockAllToolPanes: false,
};

export const MAIN_TAB_ITEMS: Array<{ id: MainTabId; label: string }> = [
  { id: 'home', label: 'Home' },
  { id: 'view', label: 'View' },
  { id: 'comment', label: 'Comment' },
  { id: 'protect', label: 'Protect' },
  { id: 'forms', label: 'Form' },
  { id: 'organize', label: 'Organize' },
  { id: 'convert', label: 'Convert' },
  { id: 'share', label: 'Share' },
  { id: 'review', label: 'Review' },
  { id: 'bookmarks', label: 'Bookmarks' },
  { id: 'help', label: 'Help' },
  { id: 'edit', label: 'Edit & Design' },
  { id: 'agents', label: 'AI Agents (26)' },
  { id: 'visuals', label: 'Charts & Mind Maps' },
  { id: 'ocr', label: 'OCR & Extract' },
];

export interface QuickLaunchAction {
  id: string;
  label: string;
  category: string;
  run: () => void;
}

/* ---------- TOOLBARS CONTEXT / DROPDOWN MENU (Matches PDF-XChange Toolbars menu) ---------- */
export const PdfToolbarsDropdownMenu: React.FC<{
  open: boolean;
  config: ToolbarConfig;
  onChange: (next: ToolbarConfig) => void;
  onJumpToTab: (tab: MainTabId) => void;
  onOpenCustomize: () => void;
  onClose: () => void;
}> = ({ open, config, onChange, onJumpToTab, onOpenCustomize, onClose }) => {
  const ref = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    const onDown = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) onClose();
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, [open, onClose]);

  if (!open) return null;

  const toggleMainTab = (id: MainTabId) => {
    if (config.lockAllToolbars) return;
    onChange({
      ...config,
      mainTabs: { ...config.mainTabs, [id]: !config.mainTabs[id] },
    });
  };

  const toggleOther = (key: keyof ToolbarConfig['otherToolbars']) => {
    if (config.lockAllToolbars) return;
    onChange({
      ...config,
      otherToolbars: { ...config.otherToolbars, [key]: !config.otherToolbars[key] },
    });
  };

  const toggleDoc = (key: keyof ToolbarConfig['documentToolbars']) => {
    if (config.lockAllToolbars) return;
    onChange({
      ...config,
      documentToolbars: { ...config.documentToolbars, [key]: !config.documentToolbars[key] },
    });
  };

  const CheckBox = ({ checked, disabled }: { checked: boolean; disabled?: boolean }) => (
    <span
      className={`w-4 h-4 rounded border flex items-center justify-center shrink-0 ${
        checked
          ? 'bg-blue-600 border-blue-500 text-white'
          : 'bg-slate-950 border-slate-600 text-transparent'
      } ${disabled ? 'opacity-50' : ''}`}
    >
      <Check className="w-3 h-3" />
    </span>
  );

  return (
    <div
      ref={ref}
      className="fixed right-4 top-20 z-50 w-64 max-h-[82vh] overflow-y-auto rounded-xl bg-[#0F172A] border border-slate-700 shadow-2xl p-1.5 text-xs text-slate-200 select-none"
    >
      <div className="px-2 py-1 text-[10px] font-bold uppercase tracking-wider text-slate-400 flex items-center justify-between">
        <span>Main Tabs</span>
        {config.lockAllToolbars && <span className="text-amber-300 flex items-center gap-0.5"><Lock className="w-2.5 h-2.5" /> Locked</span>}
      </div>
      <div className="space-y-0.5">
        {MAIN_TAB_ITEMS.map((item) => {
          const checked = config.mainTabs[item.id];
          return (
            <div
              key={item.id}
              className="flex items-center gap-1.5 px-2 py-1 rounded-md hover:bg-slate-800/90"
            >
              <button
                onClick={() => toggleMainTab(item.id)}
                disabled={config.lockAllToolbars}
                className="flex items-center gap-2 flex-1 text-left"
                title={config.lockAllToolbars ? 'Unlock toolbars to toggle tabs' : `Show/hide ${item.label}`}
              >
                <ChevronRight className="w-3 h-3 text-slate-500" />
                <CheckBox checked={checked} disabled={config.lockAllToolbars} />
                <span className={checked ? 'text-slate-100 font-medium' : 'text-slate-500 line-through'}>
                  {item.label}
                </span>
              </button>
              <button
                onClick={() => {
                  if (!checked && !config.lockAllToolbars) toggleMainTab(item.id);
                  onJumpToTab(item.id);
                  onClose();
                }}
                className="text-[10px] text-sky-400 hover:text-sky-300 px-1"
                title={`Open ${item.label} tab`}
              >
                Open
              </button>
            </div>
          );
        })}
      </div>

      <div className="h-px bg-slate-800 my-1.5" />
      <div className="px-2 py-1 text-[10px] font-bold uppercase tracking-wider text-slate-400">
        Other Main Toolbars
      </div>
      {([
        ['quickAccess', 'Quick Access'],
        ['quickFind', 'Quick Find'],
        ['quickLaunch', 'Quick Launch'],
      ] as const).map(([key, label]) => (
        <button
          key={key}
          onClick={() => toggleOther(key)}
          disabled={config.lockAllToolbars}
          className="w-full flex items-center gap-2 px-2 py-1 rounded-md hover:bg-slate-800/90 text-left"
        >
          <CheckBox checked={config.otherToolbars[key]} disabled={config.lockAllToolbars} />
          <span>{label}</span>
        </button>
      ))}

      <div className="h-px bg-slate-800 my-1.5" />
      <div className="px-2 py-1 text-[10px] font-bold uppercase tracking-wider text-slate-400">
        Document Toolbars
      </div>
      {([
        ['documentOptions', 'Document Options'],
        ['launchApplication', 'Launch Application'],
        ['pageLayout', 'Page Layout'],
        ['pageNavigation', 'Page Navigation'],
        ['pageZoom', 'Page Zoom'],
      ] as const).map(([key, label]) => (
        <button
          key={key}
          onClick={() => toggleDoc(key)}
          disabled={config.lockAllToolbars}
          className="w-full flex items-center gap-2 px-2 py-1 rounded-md hover:bg-slate-800/90 text-left"
        >
          <CheckBox checked={config.documentToolbars[key]} disabled={config.lockAllToolbars} />
          <span>{label}</span>
        </button>
      ))}

      <div className="h-px bg-slate-800 my-1.5" />
      <button
        onClick={() => onChange({ ...config, lockAllToolbars: !config.lockAllToolbars })}
        className={`w-full flex items-center gap-2 px-2 py-1.5 rounded-md hover:bg-slate-800/90 text-left ${
          config.lockAllToolbars ? 'text-amber-300 bg-amber-500/10' : ''
        }`}
      >
        {config.lockAllToolbars ? <Lock className="w-3.5 h-3.5 text-amber-400" /> : <Unlock className="w-3.5 h-3.5 text-slate-400" />}
        <span>Lock All Toolbars</span>
      </button>
      <button
        onClick={() => onChange({ ...config, lockAllToolPanes: !config.lockAllToolPanes })}
        className={`w-full flex items-center gap-2 px-2 py-1.5 rounded-md hover:bg-slate-800/90 text-left ${
          config.lockAllToolPanes ? 'text-amber-300 bg-amber-500/10' : ''
        }`}
      >
        {config.lockAllToolPanes ? <Lock className="w-3.5 h-3.5 text-amber-400" /> : <Unlock className="w-3.5 h-3.5 text-slate-400" />}
        <span>Lock All Tool-Panes</span>
      </button>
      <div className="h-px bg-slate-800 my-1" />
      <button
        onClick={() => {
          onClose();
          onOpenCustomize();
        }}
        className="w-full flex items-center gap-2 px-2 py-1.5 rounded-md hover:bg-slate-800/90 text-left font-medium text-sky-300"
      >
        <SlidersHorizontal className="w-3.5 h-3.5" />
        <span>Customize Toolbars...</span>
      </button>
    </div>
  );
};

/* ---------- QUICK ACCESS + QUICK FIND (Find... / Search...) + QUICK LAUNCH STRIP ---------- */
export const PdfQuickFindAndToolbarsStrip: React.FC<{
  config: ToolbarConfig;
  searchOpen: boolean;
  canUndo: boolean;
  quickActions: QuickLaunchAction[];
  onNewBlank: () => void;
  onExportPdf: () => void;
  onUndo: () => void;
  onPrint: () => void;
  onClickFind: () => void;
  onToggleSearchPane: () => void;
}> = ({
  config,
  searchOpen,
  canUndo,
  quickActions,
  onNewBlank,
  onExportPdf,
  onUndo,
  onPrint,
  onClickFind,
  onToggleSearchPane,
}) => {
  const [launchQuery, setLaunchQuery] = useState('');
  const [launchFocused, setLaunchFocused] = useState(false);

  const anyShown =
    config.otherToolbars.quickAccess ||
    config.otherToolbars.quickFind ||
    config.otherToolbars.quickLaunch;
  if (!anyShown) return null;

  const filteredActions = useMemo(() => {
    const q = launchQuery.trim().toLowerCase();
    if (!q) return quickActions.slice(0, 8);
    return quickActions
      .filter((a) => a.label.toLowerCase().includes(q) || a.category.toLowerCase().includes(q))
      .slice(0, 10);
  }, [launchQuery, quickActions]);

  return (
    <div className="px-3 py-1 bg-[#080E1B] border-b border-slate-800/90 flex flex-wrap items-center gap-2.5 text-[11px] shrink-0">
      {/* Quick Access */}
      {config.otherToolbars.quickAccess && (
        <div className="flex items-center gap-1 pr-2.5 border-r border-slate-800">
          <span className="text-[9px] uppercase tracking-wider text-slate-500 mr-1 hidden sm:inline">Quick Access</span>
          <button
            onClick={onNewBlank}
            className="p-1 rounded hover:bg-slate-800 text-slate-300 hover:text-white"
            title="New Blank PDF"
          >
            <FilePlus className="w-3.5 h-3.5" />
          </button>
          <button
            onClick={onExportPdf}
            className="p-1 rounded hover:bg-slate-800 text-sky-300 hover:text-white"
            title="Save / Export PDF"
          >
            <Save className="w-3.5 h-3.5" />
          </button>
          <button
            onClick={onUndo}
            disabled={!canUndo}
            className="p-1 rounded hover:bg-slate-800 text-slate-300 hover:text-white disabled:opacity-35"
            title="Undo"
          >
            <Undo2 className="w-3.5 h-3.5" />
          </button>
          <button
            onClick={onPrint}
            className="p-1 rounded hover:bg-slate-800 text-slate-300 hover:text-white"
            title="Print PDF"
          >
            <Printer className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Quick Find (exact match to image_22de6ad3.png: Find... + Search...) */}
      {config.otherToolbars.quickFind && (
        <div className="flex items-center gap-1 pr-2.5 border-r border-slate-800">
          <button
            onClick={onClickFind}
            className="flex items-center gap-1.5 px-2.5 py-1 rounded-md border border-transparent hover:bg-slate-800 hover:border-slate-700 text-slate-200 font-medium transition"
            title="Find text in current document (Ctrl+F)"
          >
            <Search className="w-3.5 h-3.5 text-sky-400" />
            <span>Find...</span>
          </button>
          <button
            onClick={onToggleSearchPane}
            className={`flex items-center gap-1.5 px-2.5 py-1 rounded-md border font-medium transition ${
              searchOpen
                ? 'bg-amber-400/20 border-amber-400/70 text-amber-100 shadow-inner'
                : 'border-transparent hover:bg-slate-800 hover:border-slate-700 text-slate-200'
            }`}
            title="Open Full Document & Advanced Criteria Search Pane (Ctrl+Shift+F)"
          >
            <Binoculars className="w-3.5 h-3.5 text-amber-300" />
            <span>Search...</span>
          </button>
        </div>
      )}

      {/* Quick Launch (type any tool/tab to execute immediately) */}
      {config.otherToolbars.quickLaunch && (
        <div className="relative flex-1 min-w-[180px] max-w-xs">
          <div className="flex items-center bg-slate-950 border border-slate-700/90 rounded-md px-2 py-0.5 focus-within:border-blue-500">
            <Zap className="w-3 h-3 text-amber-400 mr-1.5 shrink-0" />
            <input
              value={launchQuery}
              onFocus={() => setLaunchFocused(true)}
              onBlur={() => setTimeout(() => setLaunchFocused(false), 160)}
              onChange={(e) => setLaunchQuery(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter' && filteredActions[0]) {
                  filteredActions[0].run();
                  setLaunchQuery('');
                  setLaunchFocused(false);
                }
              }}
              placeholder="Quick Launch: type tool or tab (e.g. OCR, Crop, Export)..."
              className="w-full bg-transparent text-[11px] text-slate-100 placeholder:text-slate-500 focus:outline-none"
            />
          </div>
          {launchFocused && filteredActions.length > 0 && (
            <div className="absolute left-0 top-full mt-1 w-full rounded-lg bg-[#0F172A] border border-slate-700 shadow-2xl p-1 z-50 max-h-60 overflow-y-auto">
              {filteredActions.map((act) => (
                <button
                  key={act.id}
                  onMouseDown={(e) => {
                    e.preventDefault();
                    act.run();
                    setLaunchQuery('');
                    setLaunchFocused(false);
                  }}
                  className="w-full px-2 py-1.5 rounded hover:bg-slate-800 flex items-center justify-between text-left"
                >
                  <span className="text-slate-100 font-medium">{act.label}</span>
                  <span className="text-[9px] uppercase text-slate-400">{act.category}</span>
                </button>
              ))}
            </div>
          )}
        </div>
      )}
    </div>
  );
};

/* ---------- CUSTOMIZE TOOLBARS MODAL ---------- */
export const PdfCustomizeToolbarsModal: React.FC<{
  open: boolean;
  config: ToolbarConfig;
  onChange: (next: ToolbarConfig) => void;
  onClose: () => void;
}> = ({ open, config, onChange, onClose }) => {
  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-black/70 backdrop-blur-sm flex items-center justify-center p-4">
      <div className="bg-[#0B1222] border border-slate-700 rounded-2xl w-full max-w-lg shadow-2xl overflow-hidden text-xs flex flex-col max-h-[88vh]">
        <div className="px-4 py-3 border-b border-slate-800 flex items-center justify-between">
          <h3 className="text-sm font-bold text-white flex items-center gap-2">
            <SlidersHorizontal className="w-4 h-4 text-sky-400" /> Customize Toolbars &amp; Tabs
          </h3>
          <button onClick={onClose} className="text-slate-400 hover:text-white"><X className="w-4 h-4" /></button>
        </div>

        <div className="p-4 space-y-4 overflow-y-auto flex-1">
          <div className="flex flex-wrap gap-2">
            <button
              onClick={() => onChange({ ...config, lockAllToolbars: !config.lockAllToolbars })}
              className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg border font-medium ${
                config.lockAllToolbars ? 'bg-amber-500/20 border-amber-400 text-amber-100' : 'bg-slate-900 border-slate-700 text-slate-300'
              }`}
            >
              {config.lockAllToolbars ? <Lock className="w-3.5 h-3.5" /> : <Unlock className="w-3.5 h-3.5" />}
              Lock All Toolbars
            </button>
            <button
              onClick={() => onChange({ ...config, lockAllToolPanes: !config.lockAllToolPanes })}
              className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg border font-medium ${
                config.lockAllToolPanes ? 'bg-amber-500/20 border-amber-400 text-amber-100' : 'bg-slate-900 border-slate-700 text-slate-300'
              }`}
            >
              {config.lockAllToolPanes ? <Lock className="w-3.5 h-3.5" /> : <Unlock className="w-3.5 h-3.5" />}
              Lock All Tool-Panes
            </button>
          </div>

          <div>
            <div className="text-[11px] font-bold text-slate-300 mb-1.5 uppercase tracking-wider">Main Tabs</div>
            <div className="grid grid-cols-2 sm:grid-cols-3 gap-1.5">
              {MAIN_TAB_ITEMS.map((item) => (
                <label
                  key={item.id}
                  className="flex items-center gap-2 px-2.5 py-1.5 rounded-lg bg-slate-900 border border-slate-800 cursor-pointer"
                >
                  <input
                    type="checkbox"
                    disabled={config.lockAllToolbars}
                    checked={config.mainTabs[item.id]}
                    onChange={(e) =>
                      onChange({
                        ...config,
                        mainTabs: { ...config.mainTabs, [item.id]: e.target.checked },
                      })
                    }
                  />
                  <span className="truncate">{item.label}</span>
                </label>
              ))}
            </div>
          </div>

          <div>
            <div className="text-[11px] font-bold text-slate-300 mb-1.5 uppercase tracking-wider">Other Main Toolbars</div>
            <div className="grid grid-cols-3 gap-1.5">
              {([
                ['quickAccess', 'Quick Access'],
                ['quickFind', 'Quick Find'],
                ['quickLaunch', 'Quick Launch'],
              ] as const).map(([key, lbl]) => (
                <label
                  key={key}
                  className="flex items-center gap-2 px-2.5 py-1.5 rounded-lg bg-slate-900 border border-slate-800 cursor-pointer"
                >
                  <input
                    type="checkbox"
                    disabled={config.lockAllToolbars}
                    checked={config.otherToolbars[key]}
                    onChange={(e) =>
                      onChange({
                        ...config,
                        otherToolbars: { ...config.otherToolbars, [key]: e.target.checked },
                      })
                    }
                  />
                  <span>{lbl}</span>
                </label>
              ))}
            </div>
          </div>

          <div>
            <div className="text-[11px] font-bold text-slate-300 mb-1.5 uppercase tracking-wider">Document Toolbars</div>
            <div className="grid grid-cols-2 gap-1.5">
              {([
                ['documentOptions', 'Document Options'],
                ['launchApplication', 'Launch Application'],
                ['pageLayout', 'Page Layout'],
                ['pageNavigation', 'Page Navigation'],
                ['pageZoom', 'Page Zoom'],
              ] as const).map(([key, lbl]) => (
                <label
                  key={key}
                  className="flex items-center gap-2 px-2.5 py-1.5 rounded-lg bg-slate-900 border border-slate-800 cursor-pointer"
                >
                  <input
                    type="checkbox"
                    disabled={config.lockAllToolbars}
                    checked={config.documentToolbars[key]}
                    onChange={(e) =>
                      onChange({
                        ...config,
                        documentToolbars: { ...config.documentToolbars, [key]: e.target.checked },
                      })
                    }
                  />
                  <span>{lbl}</span>
                </label>
              ))}
            </div>
          </div>
        </div>

        <div className="px-4 py-3 border-t border-slate-800 flex items-center justify-between">
          <button
            onClick={() => onChange(DEFAULT_TOOLBAR_CONFIG)}
            className="px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-200 flex items-center gap-1.5"
          >
            <RotateCcw className="w-3.5 h-3.5" /> Reset Defaults
          </button>
          <button
            onClick={onClose}
            className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white font-semibold"
          >
            Done
          </button>
        </div>
      </div>
    </div>
  );
};
