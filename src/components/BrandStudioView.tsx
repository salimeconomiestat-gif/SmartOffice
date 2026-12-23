import React, { useMemo, useState } from 'react';
import { Check, Copy, Download, Play } from 'lucide-react';
import {
  SMART_ICON_CATALOG,
  SmartIcon,
  SmartModuleBadge,
  SmartOfficeSymbol,
} from './SmartIcons';

interface BrandStudioViewProps {
  onReplaySplash: () => void;
}

const BRAND_COLORS = [
  { name: 'Deep Navy', hex: '#07152F', role: 'Primary Dark Canvas & Authority Surface' },
  { name: 'Electric Blue', hex: '#1677FF', role: 'Primary Interactive Actions & Upper S Accent' },
  { name: 'Cyan', hex: '#16C8F4', role: 'Connectivity Highlights & Data Telemetry' },
  { name: 'Royal Purple', hex: '#773BFF', role: 'Smart AI Intelligence & Lower S Gradient' },
  { name: 'Premium Gold', hex: '#F5B942', role: 'Office+ Accent, Orbital Spark & Excellence' },
  { name: 'Pure White', hex: '#FFFFFF', role: 'Light Workspace Canvas & Dark-Mode Type' },
];

const ASSET_DOWNLOADS: Array<{
  title: string;
  usage: string;
  previewUrl: string;
  darkBg?: boolean;
  files: Array<{ label: string; href: string }>;
}> = [
  {
    title: 'Primary Horizontal Logo (Dark)',
    usage: 'Dark headers, splash overlays, video intros, presentation covers',
    previewUrl: '/brand/logo-horizontal-dark.svg',
    darkBg: true,
    files: [
      { label: 'SVG', href: '/brand/logo-horizontal-dark.svg' },
      { label: 'PNG', href: '/brand/logo-horizontal-dark.png' },
    ],
  },
  {
    title: 'Light-Background Horizontal Logo',
    usage: 'Light app surfaces, printed reports, documentation headers',
    previewUrl: '/brand/logo-horizontal-light.svg',
    files: [
      { label: 'SVG', href: '/brand/logo-horizontal-light.svg' },
      { label: 'PNG', href: '/brand/logo-horizontal-light.png' },
    ],
  },
  {
    title: 'Compact Symbol & Monochrome',
    usage: 'Sidebars, collapsed toolbars, stamps, single-ink watermarks',
    previewUrl: '/brand/logo-symbol.svg',
    files: [
      { label: 'Color SVG', href: '/brand/logo-symbol.svg' },
      { label: 'Color PNG', href: '/brand/logo-symbol.png' },
      { label: 'Mono SVG', href: '/brand/logo-monochrome.svg' },
      { label: 'Mono PNG', href: '/brand/logo-monochrome.png' },
    ],
  },
  {
    title: 'Application Icon (Cross-Platform)',
    usage: 'Core app launcher icon & universal 128–512px PNG pack',
    previewUrl: '/brand/app-icon.svg',
    darkBg: true,
    files: [
      { label: 'SVG', href: '/brand/app-icon.svg' },
      { label: '512 PNG', href: '/brand/app-icon-512.png' },
      { label: '256 PNG', href: '/brand/app-icon-256.png' },
      { label: '128 PNG', href: '/brand/app-icon-128.png' },
    ],
  },
  {
    title: 'Windows Desktop Icon (.ico)',
    usage: 'Windows installer, taskbar, and .exe multi-resolution icon (16–256px)',
    previewUrl: '/brand/windows-icon.svg',
    darkBg: true,
    files: [
      { label: 'ICO (Multi-Res)', href: '/brand/windows-icon.ico' },
      { label: 'SVG', href: '/brand/windows-icon.svg' },
      { label: '256 PNG', href: '/brand/windows-icon-256.png' },
    ],
  },
  {
    title: 'macOS & Linux Desktop Icons',
    usage: 'Apple squircle (1024px) & Freedesktop Linux circular emblem',
    previewUrl: '/brand/macos-icon.svg',
    darkBg: true,
    files: [
      { label: 'macOS SVG', href: '/brand/macos-icon.svg' },
      { label: 'macOS 1024 PNG', href: '/brand/macos-icon-1024.png' },
      { label: 'Linux SVG', href: '/brand/linux-icon.svg' },
      { label: 'Linux 512 PNG', href: '/brand/linux-icon-512.png' },
    ],
  },
  {
    title: 'Website Favicon & Header Lockup',
    usage: 'Browser tabs, bookmarks, and web documentation navigation bar',
    previewUrl: '/brand/website-header-logo.svg',
    darkBg: true,
    files: [
      { label: 'Header SVG', href: '/brand/website-header-logo.svg' },
      { label: 'Favicon SVG', href: '/brand/favicon.svg' },
      { label: 'Favicon ICO', href: '/brand/favicon.ico' },
    ],
  },
  {
    title: 'Installer Wizard Banner',
    usage: 'Desktop setup wizard left rail & header progress dialog',
    previewUrl: '/brand/installer-banner.svg',
    darkBg: true,
    files: [
      { label: 'SVG', href: '/brand/installer-banner.svg' },
      { label: 'PNG', href: '/brand/installer-banner.png' },
    ],
  },
  {
    title: 'Splash Screen & Slides/Docs Master',
    usage: 'Startup splash (1280×720), documentation banner, PPTX title master',
    previewUrl: '/brand/splash-screen.svg',
    darkBg: true,
    files: [
      { label: 'Splash SVG', href: '/brand/splash-screen.svg' },
      { label: 'Splash PNG', href: '/brand/splash-screen.png' },
      { label: 'Docs SVG', href: '/brand/docs-header-banner.svg' },
      { label: 'Slide Master SVG', href: '/brand/presentation-master-bg.svg' },
    ],
  },
];

export const BrandStudioView: React.FC<BrandStudioViewProps> = ({ onReplaySplash }) => {
  const [copiedHex, setCopiedHex] = useState<string | null>(null);
  const [iconSurface, setIconSurface] = useState<'light' | 'dark' | 'badge'>('badge');
  const [iconCategory, setIconCategory] = useState<'All' | 'Core Suite' | 'Intelligence & Science' | 'Platform & Actions'>('All');

  const visibleIcons = useMemo(
    () =>
      SMART_ICON_CATALOG.filter((item) =>
        iconCategory === 'All' ? true : item.category === iconCategory
      ),
    [iconCategory]
  );

  const copyHex = (hex: string) => {
    navigator.clipboard.writeText(hex);
    setCopiedHex(hex);
    window.setTimeout(() => setCopiedHex(null), 1500);
  };

  return (
    <div className="flex-1 overflow-y-auto p-6 md:p-8 bg-slate-50 dark:bg-slate-950 space-y-8">
      {/* Brand Hero */}
      <div className="max-w-6xl mx-auto rounded-xl bg-[#07152F] text-white border border-slate-800 p-6 md:p-8 flex flex-col lg:flex-row lg:items-center justify-between gap-6">
        <div className="flex items-start sm:items-center gap-5">
          <SmartOfficeSymbol className="w-16 h-16 shrink-0" uid="brand-hero" />
          <div className="space-y-1.5">
            <h1 className="text-2xl md:text-3xl font-bold tracking-tight">
              <span className="text-white">Smart</span>
              <span className="text-[#F5B942]">Office+</span>{' '}
              <span className="text-slate-300 font-medium text-lg">Brand &amp; Design System</span>
            </h1>
            <p className="text-sm text-slate-200">Work Smarter. Create More. Achieve Greater.</p>
            <p className="text-xs text-[#16C8F4]">
              The Next-Generation Intelligent Office Suite · Official Visual Identity, 23-Icon System &amp; Multi-Platform Exports
            </p>
          </div>
        </div>

        <button
          type="button"
          onClick={onReplaySplash}
          className="px-4 py-2 text-xs font-semibold rounded-md bg-[#1677FF] hover:bg-blue-500 text-white flex items-center gap-2 whitespace-nowrap shrink-0 self-start lg:self-center"
        >
          <Play className="w-3.5 h-3.5" />
          Replay Startup Animation
        </button>
      </div>

      {/* Official Palette */}
      <section className="max-w-6xl mx-auto space-y-3">
        <div className="flex items-center justify-between">
          <h2 className="text-sm font-bold text-slate-900 dark:text-white">Official Brand Palette</h2>
          <span className="text-xs text-slate-500 dark:text-slate-400">Click any swatch to copy HEX token</span>
        </div>
        <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-3">
          {BRAND_COLORS.map((c) => (
            <button
              key={c.hex}
              type="button"
              onClick={() => copyHex(c.hex)}
              className="text-start rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden hover:border-[#1677FF] transition-colors"
            >
              <div className="h-14 w-full border-b border-slate-200/70 dark:border-slate-800" style={{ backgroundColor: c.hex }} />
              <div className="p-3 space-y-1">
                <div className="flex items-center justify-between gap-1">
                  <span className="text-xs font-semibold text-slate-900 dark:text-white">{c.name}</span>
                  {copiedHex === c.hex ? (
                    <Check className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                  ) : (
                    <Copy className="w-3 h-3 text-slate-400 shrink-0" />
                  )}
                </div>
                <div className="font-mono-tabular text-[11px] font-semibold text-[#1677FF] dark:text-[#16C8F4]">
                  {c.hex}
                </div>
                <div className="text-[11px] text-slate-500 dark:text-slate-400 leading-snug">{c.role}</div>
              </div>
            </button>
          ))}
        </div>
      </section>

      {/* Custom 23-Icon System */}
      <section className="max-w-6xl mx-auto space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-sm font-bold text-slate-900 dark:text-white">
              Custom 23-Icon SVG System (1.8px Stroke · 24×24 Grid)
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Consistent geometry, rounded caps, and harmonized module badges across every SmartOffice+ capability.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="flex items-center gap-1 p-1 bg-slate-200/70 dark:bg-slate-900 rounded-md">
              {(['All', 'Core Suite', 'Intelligence & Science', 'Platform & Actions'] as const).map((cat) => (
                <button
                  key={cat}
                  type="button"
                  onClick={() => setIconCategory(cat)}
                  className={`px-2.5 py-1 text-[11px] font-medium rounded whitespace-nowrap shrink-0 ${
                    iconCategory === cat
                      ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-xs'
                      : 'text-slate-600 dark:text-slate-400'
                  }`}
                >
                  {cat}
                </button>
              ))}
            </div>

            <div className="flex items-center gap-1 p-1 bg-slate-200/70 dark:bg-slate-900 rounded-md">
              {(['badge', 'light', 'dark'] as const).map((mode) => (
                <button
                  key={mode}
                  type="button"
                  onClick={() => setIconSurface(mode)}
                  className={`px-2.5 py-1 text-[11px] font-medium rounded capitalize whitespace-nowrap shrink-0 ${
                    iconSurface === mode
                      ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-xs'
                      : 'text-slate-600 dark:text-slate-400'
                  }`}
                >
                  {mode === 'badge' ? 'Module Badges' : `${mode} Surface`}
                </button>
              ))}
            </div>
          </div>
        </div>

        <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-6 gap-3">
          {visibleIcons.map((item) => (
            <div
              key={item.name}
              className={`p-3.5 rounded-lg border flex flex-col items-center text-center gap-2.5 transition-colors ${
                iconSurface === 'dark'
                  ? 'bg-[#07152F] border-slate-800 text-white'
                  : 'bg-white dark:bg-slate-900 border-slate-200 dark:border-slate-800 text-slate-900 dark:text-white'
              }`}
            >
              {iconSurface === 'badge' ? (
                <SmartModuleBadge name={item.name} size="lg" />
              ) : (
                <div
                  className={`w-12 h-12 rounded-xl flex items-center justify-center border ${
                    iconSurface === 'dark'
                      ? 'bg-slate-900/70 border-slate-700 text-[#16C8F4]'
                      : 'bg-slate-50 dark:bg-slate-800 border-slate-200 dark:border-slate-700 text-[#07152F] dark:text-white'
                  }`}
                >
                  <SmartIcon name={item.name} className="w-6 h-6" />
                </div>
              )}
              <div>
                <div className="text-xs font-semibold leading-tight">{item.label}</div>
                <div
                  className={`text-[10px] mt-0.5 ${
                    iconSurface === 'dark' ? 'text-slate-400' : 'text-slate-500 dark:text-slate-400'
                  }`}
                >
                  {item.category}
                </div>
              </div>
            </div>
          ))}
        </div>
      </section>

      {/* Downloadable Brand Assets Grid */}
      <section className="max-w-6xl mx-auto space-y-4 pb-6">
        <div>
          <h2 className="text-sm font-bold text-slate-900 dark:text-white">
            Repository Brand Assets (`/public/brand/`)
          </h2>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Production vector SVG, multi-size PNG, and multi-resolution Windows/Favicon ICO exports stored directly in the codebase.
          </p>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
          {ASSET_DOWNLOADS.map((asset) => (
            <div
              key={asset.title}
              className="rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden flex flex-col justify-between"
            >
              <div
                className={`h-36 flex items-center justify-center p-4 border-b border-slate-200 dark:border-slate-800 ${
                  asset.darkBg ? 'bg-[#07152F]' : 'bg-white'
                }`}
              >
                <img
                  src={asset.previewUrl}
                  alt={asset.title}
                  className="max-h-full max-w-full object-contain"
                />
              </div>

              <div className="p-4 space-y-3">
                <div>
                  <div className="text-xs font-bold text-slate-900 dark:text-white">{asset.title}</div>
                  <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">{asset.usage}</div>
                </div>

                <div className="flex flex-wrap gap-1.5">
                  {asset.files.map((f) => (
                    <a
                      key={f.href}
                      href={f.href}
                      download
                      className="px-2.5 py-1 text-[11px] font-medium rounded border border-slate-200 dark:border-slate-700 hover:border-[#1677FF] hover:text-[#1677FF] dark:hover:text-[#16C8F4] flex items-center gap-1 whitespace-nowrap"
                    >
                      <Download className="w-3 h-3" />
                      {f.label}
                    </a>
                  ))}
                </div>
              </div>
            </div>
          ))}
        </div>
      </section>

      <div className="pt-4 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400">
        <span>SmartOffice+ Brand Identity Studio</span>
        <span className="font-medium">Developed by Slimani Salim</span>
      </div>
    </div>
  );
};
