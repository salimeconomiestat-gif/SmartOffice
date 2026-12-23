import React from 'react';

export type SmartIconName =
  | 'writer'
  | 'sheets'
  | 'slides'
  | 'pdf'
  | 'ai'
  | 'research'
  | 'analytics'
  | 'econometrics'
  | 'gis'
  | 'database'
  | 'automation'
  | 'fileIntelligence'
  | 'cloud'
  | 'collaboration'
  | 'security'
  | 'plugins'
  | 'settings'
  | 'search'
  | 'importExport'
  | 'translation'
  | 'review'
  | 'presentationDesign'
  | 'dataViz';

export interface SmartIconMeta {
  name: SmartIconName;
  label: string;
  category: 'Core Suite' | 'Intelligence & Science' | 'Platform & Actions';
  badgeBg: string;
  accentHex: string;
}

export const SMART_ICON_CATALOG: SmartIconMeta[] = [
  { name: 'writer', label: 'Smart Writer', category: 'Core Suite', badgeBg: 'bg-[#1677FF]', accentHex: '#1677FF' },
  { name: 'sheets', label: 'Smart Sheets', category: 'Core Suite', badgeBg: 'bg-emerald-600', accentHex: '#16A34A' },
  { name: 'slides', label: 'Smart Slides', category: 'Core Suite', badgeBg: 'bg-orange-600', accentHex: '#EA580C' },
  { name: 'pdf', label: 'Smart PDF', category: 'Core Suite', badgeBg: 'bg-red-600', accentHex: '#DC2626' },
  { name: 'ai', label: 'Smart AI', category: 'Intelligence & Science', badgeBg: 'bg-[#773BFF]', accentHex: '#773BFF' },
  { name: 'research', label: 'AI Research Studio', category: 'Intelligence & Science', badgeBg: 'bg-amber-700', accentHex: '#B45309' },
  { name: 'analytics', label: 'Smart Analytics', category: 'Intelligence & Science', badgeBg: 'bg-cyan-700', accentHex: '#0E7490' },
  { name: 'econometrics', label: 'Econometrics Lab', category: 'Intelligence & Science', badgeBg: 'bg-indigo-600', accentHex: '#4F46E5' },
  { name: 'gis', label: 'GIS Studio', category: 'Intelligence & Science', badgeBg: 'bg-green-700', accentHex: '#15803D' },
  { name: 'database', label: 'Database Studio', category: 'Intelligence & Science', badgeBg: 'bg-[#773BFF]', accentHex: '#773BFF' },
  { name: 'automation', label: 'Workflow Automation', category: 'Intelligence & Science', badgeBg: 'bg-teal-700', accentHex: '#0F766E' },
  { name: 'fileIntelligence', label: 'File Intelligence', category: 'Intelligence & Science', badgeBg: 'bg-blue-700', accentHex: '#1D4ED8' },
  { name: 'cloud', label: 'Cloud Workspace', category: 'Platform & Actions', badgeBg: 'bg-[#1677FF]', accentHex: '#1677FF' },
  { name: 'collaboration', label: 'Collaboration', category: 'Platform & Actions', badgeBg: 'bg-sky-600', accentHex: '#0284C7' },
  { name: 'security', label: 'Security Center', category: 'Platform & Actions', badgeBg: 'bg-slate-700', accentHex: '#334155' },
  { name: 'plugins', label: 'Plugin Marketplace', category: 'Platform & Actions', badgeBg: 'bg-violet-700', accentHex: '#6D28D9' },
  { name: 'settings', label: 'Settings', category: 'Platform & Actions', badgeBg: 'bg-slate-600', accentHex: '#475569' },
  { name: 'search', label: 'Search', category: 'Platform & Actions', badgeBg: 'bg-blue-600', accentHex: '#2563EB' },
  { name: 'importExport', label: 'Import & Export', category: 'Platform & Actions', badgeBg: 'bg-cyan-600', accentHex: '#0891B2' },
  { name: 'translation', label: 'Translation', category: 'Platform & Actions', badgeBg: 'bg-indigo-700', accentHex: '#4338CA' },
  { name: 'review', label: 'Document Review', category: 'Platform & Actions', badgeBg: 'bg-emerald-700', accentHex: '#047857' },
  { name: 'presentationDesign', label: 'Presentation Design', category: 'Platform & Actions', badgeBg: 'bg-orange-700', accentHex: '#C2410C' },
  { name: 'dataViz', label: 'Data Visualization', category: 'Platform & Actions', badgeBg: 'bg-[#1677FF]', accentHex: '#1677FF' },
];

export const SmartOfficeSymbol: React.FC<{
  className?: string;
  mono?: boolean;
  uid?: string;
}> = ({ className = 'w-7 h-7', mono = false, uid = 'so-sym' }) => (
  <svg viewBox="0 0 120 120" className={className} fill="none" aria-hidden="true">
    {!mono && (
      <defs>
        <linearGradient id={`${uid}-top`} x1="18%" y1="8%" x2="84%" y2="62%">
          <stop offset="0%" stopColor="#16C8F4" />
          <stop offset="55%" stopColor="#1677FF" />
          <stop offset="100%" stopColor="#1E4FD6" />
        </linearGradient>
        <linearGradient id={`${uid}-bot`} x1="20%" y1="38%" x2="86%" y2="96%">
          <stop offset="0%" stopColor="#1677FF" />
          <stop offset="52%" stopColor="#5B4DFF" />
          <stop offset="100%" stopColor="#773BFF" />
        </linearGradient>
        <linearGradient id={`${uid}-gold`} x1="0%" y1="85%" x2="100%" y2="10%">
          <stop offset="0%" stopColor="#E59A1A" />
          <stop offset="55%" stopColor="#F5B942" />
          <stop offset="100%" stopColor="#FFE08A" />
        </linearGradient>
      </defs>
    )}
    <path
      d="M 19 75 C 7 56, 17 27, 52 16 C 69 11, 84 12, 96 17 C 83 17, 68 19, 54 24 C 24 35, 16 57, 25 71 C 27 74, 21 78, 19 75 Z"
      fill={mono ? 'currentColor' : `url(#${uid}-gold)`}
      opacity={mono ? 0.85 : 0.96}
    />
    <path
      d="M 79 26 C 58 18, 30 23, 27 42 C 25 56, 42 61, 61 65 C 72 67, 81 71, 83 78 C 85 65, 76 54, 57 50 C 44 47, 41 42, 43 37 C 46 31, 61 30, 75 35 C 80 37, 84 30, 79 26 Z"
      fill={mono ? 'currentColor' : `url(#${uid}-top)`}
    />
    <path
      d="M 38 94 C 59 102, 88 97, 92 77 C 94 63, 77 58, 58 54 C 46 52, 37 47, 36 40 C 33 53, 42 64, 61 68 C 75 71, 78 76, 75 82 C 71 88, 56 89, 42 84 C 37 82, 33 89, 38 94 Z"
      fill={mono ? 'currentColor' : `url(#${uid}-bot)`}
    />
    <path
      d="M 97 7 L 99.8 15.2 L 108 18 L 99.8 20.8 L 97 29 L 94.2 20.8 L 86 18 L 94.2 15.2 Z"
      fill={mono ? 'currentColor' : `url(#${uid}-gold)`}
    />
    <circle cx="22" cy="73" r="3.4" fill={mono ? 'currentColor' : `url(#${uid}-gold)`} />
  </svg>
);

export const SmartIcon: React.FC<{
  name: SmartIconName;
  className?: string;
  strokeWidth?: number;
}> = ({ name, className = 'w-4 h-4', strokeWidth = 1.8 }) => {
  const baseProps = {
    viewBox: '0 0 24 24',
    fill: 'none',
    stroke: 'currentColor',
    strokeWidth,
    strokeLinecap: 'round' as const,
    strokeLinejoin: 'round' as const,
    className,
    'aria-hidden': true as const,
  };

  switch (name) {
    case 'writer':
      return (
        <svg {...baseProps}>
          <rect x="4" y="3" width="16" height="18" rx="3" />
          <path d="M8 8h8" />
          <path d="M8 12h8" />
          <path d="M8 16h5" />
        </svg>
      );
    case 'sheets':
      return (
        <svg {...baseProps}>
          <rect x="3.5" y="4" width="17" height="16" rx="2.5" />
          <path d="M3.5 9.5h17" />
          <path d="M9.5 4v16" />
          <path d="M14.5 9.5v10.5" />
          <path d="M3.5 14.5h17" />
        </svg>
      );
    case 'slides':
      return (
        <svg {...baseProps}>
          <rect x="3" y="4" width="18" height="12" rx="2.5" />
          <path d="M8 20h8" />
          <path d="M12 16v4" />
          <path d="M7.5 10.5l3-2.5 2.5 2 3.5-3" />
        </svg>
      );
    case 'pdf':
      return (
        <svg {...baseProps}>
          <path d="M6 3h8l4.5 4.5V19a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z" />
          <path d="M14 3v4.5h4.5" />
          <path d="M8 16.5c1.5-3.5 3-5.5 4-5.5s2 4 4 4" />
          <path d="M7.5 15c2.5-.8 6-.8 9 0" />
        </svg>
      );
    case 'ai':
      return (
        <svg {...baseProps}>
          <path d="M9.5 4.5a3 3 0 0 0-5 2.3A3.5 3.5 0 0 0 4 13a3 3 0 0 0 2 4.8A2.8 2.8 0 0 0 11 19V5a2.5 2.5 0 0 0-1.5-.5Z" />
          <path d="M14 6h4.5" />
          <path d="M14 12h5.5" />
          <path d="M14 18h4" />
          <circle cx="19" cy="6" r="1.2" fill="currentColor" stroke="none" />
          <circle cx="20" cy="12" r="1.2" fill="currentColor" stroke="none" />
          <circle cx="18.5" cy="18" r="1.2" fill="currentColor" stroke="none" />
        </svg>
      );
    case 'research':
      return (
        <svg {...baseProps}>
          <path d="M3 8.5 12 4l9 4.5-9 4.5-9-4.5Z" />
          <path d="M6.5 10.5v5.2c0 1.4 2.5 2.8 5.5 2.8s5.5-1.4 5.5-2.8v-5.2" />
          <path d="M20 9.5v5" />
        </svg>
      );
    case 'analytics':
      return (
        <svg {...baseProps}>
          <path d="M4 20h16" />
          <path d="M6.5 17v-4" />
          <path d="M11 17v-6.5" />
          <path d="M15.5 17v-8.5" />
          <path d="M5 10.5 10 6l3.5 2.5L19 4" />
          <path d="M15.5 4H19v3.5" />
        </svg>
      );
    case 'econometrics':
      return (
        <svg {...baseProps}>
          <path d="M4 4v15.5H20" />
          <path d="M6 16 18.5 6.5" />
          <circle cx="8" cy="12.5" r="1.1" fill="currentColor" stroke="none" />
          <circle cx="11.5" cy="14" r="1.1" fill="currentColor" stroke="none" />
          <circle cx="14" cy="8.5" r="1.1" fill="currentColor" stroke="none" />
          <circle cx="17.5" cy="10" r="1.1" fill="currentColor" stroke="none" />
        </svg>
      );
    case 'gis':
      return (
        <svg {...baseProps}>
          <path d="M3.5 6.5 9 4l6 2.5L20.5 4v13.5L15 20l-6-2.5L3.5 20V6.5Z" />
          <path d="M9 4v13.5" />
          <path d="M15 6.5V20" />
        </svg>
      );
    case 'database':
      return (
        <svg {...baseProps}>
          <ellipse cx="12" cy="6" rx="7" ry="2.8" />
          <path d="M5 6v6c0 1.55 3.13 2.8 7 2.8s7-1.25 7-2.8V6" />
          <path d="M5 12v6c0 1.55 3.13 2.8 7 2.8s7-1.25 7-2.8v-6" />
        </svg>
      );
    case 'automation':
      return (
        <svg {...baseProps}>
          <rect x="4" y="4" width="5.5" height="5.5" rx="1.4" />
          <rect x="14.5" y="14.5" width="5.5" height="5.5" rx="1.4" />
          <path d="M9.5 6.8H14a2 2 0 0 1 2 2V12" />
          <path d="M6.8 9.5V15a2 2 0 0 0 2 2h5.7" />
        </svg>
      );
    case 'fileIntelligence':
      return (
        <svg {...baseProps}>
          <path d="M6 3h7.5L18 7.5V19a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z" />
          <path d="M13.5 3v4.5H18" />
          <path d="M11 10.5 11.7 12.6 13.8 13.3 11.7 14 11 16.1 10.3 14 8.2 13.3 10.3 12.6Z" />
        </svg>
      );
    case 'cloud':
      return (
        <svg {...baseProps}>
          <path d="M7.5 18.5h9.2a3.8 3.8 0 0 0 .5-7.55A5.2 5.2 0 0 0 7 9.6a4.2 4.2 0 0 0 .5 8.9Z" />
        </svg>
      );
    case 'collaboration':
      return (
        <svg {...baseProps}>
          <circle cx="9" cy="8.5" r="2.7" />
          <path d="M3.5 19a5.5 5.5 0 0 1 11 0" />
          <circle cx="16.5" cy="9.5" r="2.1" />
          <path d="M15.8 14.3a4.5 4.5 0 0 1 4.7 4.7" />
        </svg>
      );
    case 'security':
      return (
        <svg {...baseProps}>
          <path d="M12 3.2 5 6.2v5.4c0 4.6 3 8.4 7 9.6 4-1.2 7-5 7-9.6V6.2L12 3.2Z" />
          <path d="m9.2 12 2 2 3.8-4" />
        </svg>
      );
    case 'plugins':
      return (
        <svg {...baseProps}>
          <path d="M10.5 4.5a2 2 0 1 1 3 0H17a1.5 1.5 0 0 1 1.5 1.5v3.5a2 2 0 1 1 0 3V16a1.5 1.5 0 0 1-1.5 1.5h-3.5a2 2 0 1 0-3 0H7A1.5 1.5 0 0 1 5.5 16v-3.5a2 2 0 1 1 0-3V6A1.5 1.5 0 0 1 7 4.5h3.5Z" />
        </svg>
      );
    case 'settings':
      return (
        <svg {...baseProps}>
          <circle cx="12" cy="12" r="3" />
          <path d="M12 3.5v2M12 18.5v2M4.6 7.8l1.7 1M17.7 15.2l1.7 1M4.6 16.2l1.7-1M17.7 8.8l1.7-1" />
        </svg>
      );
    case 'search':
      return (
        <svg {...baseProps}>
          <circle cx="10.8" cy="10.8" r="6.3" />
          <path d="m15.5 15.5 4.5 4.5" />
        </svg>
      );
    case 'importExport':
      return (
        <svg {...baseProps}>
          <path d="M7.5 15V5.5" />
          <path d="m4.5 8.5 3-3 3 3" />
          <path d="M16.5 9v9.5" />
          <path d="m13.5 15.5 3 3 3-3" />
        </svg>
      );
    case 'translation':
      return (
        <svg {...baseProps}>
          <path d="M4.5 6.5h7" />
          <path d="M8 4.5v2" />
          <path d="M10.5 6.5c-.5 3-2.5 5.2-5 6.5" />
          <path d="M6.5 9.2c1 1.6 2.5 3 4.2 3.8" />
          <path d="M13 19.5 16.2 11l3.3 8.5" />
          <path d="M14 17h4.4" />
        </svg>
      );
    case 'review':
      return (
        <svg {...baseProps}>
          <rect x="4" y="3.5" width="14" height="17" rx="2.5" />
          <path d="M8 8.5h6" />
          <path d="M8 12h4" />
          <path d="m8.5 16 1.8 1.8L14 14" />
        </svg>
      );
    case 'presentationDesign':
      return (
        <svg {...baseProps}>
          <rect x="3.5" y="4.5" width="17" height="12.5" rx="2.5" />
          <path d="M8.5 4.5v12.5" />
          <path d="M11.5 9h6" />
          <path d="M11.5 12.5h4" />
          <path d="M9 20h6" />
        </svg>
      );
    case 'dataViz':
      return (
        <svg {...baseProps}>
          <path d="M12 4.2A7.8 7.8 0 1 0 19.8 12H12V4.2Z" />
          <path d="M14.5 3.8A7.5 7.5 0 0 1 20.2 9.5H14.5V3.8Z" />
        </svg>
      );
  }
};

export const SmartModuleBadge: React.FC<{
  name: SmartIconName;
  size?: 'sm' | 'md' | 'lg';
}> = ({ name, size = 'md' }) => {
  const meta = SMART_ICON_CATALOG.find((m) => m.name === name);
  const bg = meta?.badgeBg || 'bg-[#1677FF]';
  const dim = size === 'sm' ? 'w-7 h-7 rounded-md' : size === 'lg' ? 'w-12 h-12 rounded-xl' : 'w-9 h-9 rounded-lg';
  const iconSize = size === 'sm' ? 'w-3.5 h-3.5' : size === 'lg' ? 'w-6 h-6' : 'w-4.5 h-4.5';

  return (
    <div className={`${dim} ${bg} text-white flex items-center justify-center shrink-0 shadow-xs`}>
      <SmartIcon name={name} className={iconSize} />
    </div>
  );
};
