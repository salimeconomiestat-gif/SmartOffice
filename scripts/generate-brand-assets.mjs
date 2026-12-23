import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';

const outDir = path.join(process.cwd(), 'public', 'brand');
fs.mkdirSync(outDir, { recursive: true });

/**
 * Core geometric SmartOffice+ S-mark primitives (0..120 coordinate space)
 * Combines:
 *  - Upper Cyan -> Electric Blue sweeping S-ribbon (#16C8F4 -> #1677FF)
 *  - Lower Electric Blue -> Royal Purple S-ribbon (#1677FF -> #773BFF)
 *  - Premium Gold orbital connectivity arc + 4-point "+" intelligence spark (#F5B942)
 */
function sMarkGroup({ mono = null, idPrefix = 'sm' } = {}) {
  const topFill = mono ? mono : `url(#${idPrefix}-grad-top)`;
  const botFill = mono ? mono : `url(#${idPrefix}-grad-bot)`;
  const goldFill = mono ? mono : `url(#${idPrefix}-grad-gold)`;
  const hiStroke = mono ? 'none' : 'rgba(255,255,255,0.28)';

  return `
    ${
      mono
        ? ''
        : `<defs>
      <linearGradient id="${idPrefix}-grad-top" x1="18%" y1="8%" x2="84%" y2="62%">
        <stop offset="0%" stop-color="#16C8F4" />
        <stop offset="55%" stop-color="#1677FF" />
        <stop offset="100%" stop-color="#1E4FD6" />
      </linearGradient>
      <linearGradient id="${idPrefix}-grad-bot" x1="20%" y1="38%" x2="86%" y2="96%">
        <stop offset="0%" stop-color="#1677FF" />
        <stop offset="52%" stop-color="#5B4DFF" />
        <stop offset="100%" stop-color="#773BFF" />
      </linearGradient>
      <linearGradient id="${idPrefix}-grad-gold" x1="0%" y1="85%" x2="100%" y2="10%">
        <stop offset="0%" stop-color="#E59A1A" />
        <stop offset="55%" stop-color="#F5B942" />
        <stop offset="100%" stop-color="#FFE08A" />
      </linearGradient>
    </defs>`
    }
    <!-- Orbital Connectivity & AI Plus-Spark Crescent -->
    <path d="M 19 75 C 7 56, 17 27, 52 16 C 69 11, 84 12, 96 17 C 83 17, 68 19, 54 24 C 24 35, 16 57, 25 71 C 27 74, 21 78, 19 75 Z" fill="${goldFill}" opacity="0.95" />
    <!-- Upper Geometric S Ribbon -->
    <path d="M 79 26 C 58 18, 30 23, 27 42 C 25 56, 42 61, 61 65 C 72 67, 81 71, 83 78 C 85 65, 76 54, 57 50 C 44 47, 41 42, 43 37 C 46 31, 61 30, 75 35 C 80 37, 84 30, 79 26 Z" fill="${topFill}" stroke="${hiStroke}" stroke-width="0.8" />
    <!-- Lower Geometric S Ribbon -->
    <path d="M 38 94 C 59 102, 88 97, 92 77 C 94 63, 77 58, 58 54 C 46 52, 37 47, 36 40 C 33 53, 42 64, 61 68 C 75 71, 78 76, 75 82 C 71 88, 56 89, 42 84 C 37 82, 33 89, 38 94 Z" fill="${botFill}" stroke="${hiStroke}" stroke-width="0.8" />
    <!-- Intelligent Plus-Spark Node -->
    <path d="M 97 7 L 99.8 15.2 L 108 18 L 99.8 20.8 L 97 29 L 94.2 20.8 L 86 18 L 94.2 15.2 Z" fill="${goldFill}" />
    <circle cx="22" cy="73" r="3.4" fill="${goldFill}" />
  `;
}

function writeSvg(filename, svg) {
  const filePath = path.join(outDir, filename);
  fs.writeFileSync(filePath, svg.trim() + '\n', 'utf8');
  return filePath;
}

// 1. Compact Symbol-Only Logo (Transparent)
const symbolSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120" width="512" height="512" role="img" aria-label="SmartOffice+ Symbol">
  ${sMarkGroup({ idPrefix: 'sym' })}
</svg>`;
const symbolPath = writeSvg('logo-symbol.svg', symbolSvg);

// 2. Monochrome Logo (Deep Navy single-ink SVG)
const monoSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120" width="512" height="512" role="img" aria-label="SmartOffice+ Monochrome Mark">
  ${sMarkGroup({ mono: '#07152F', idPrefix: 'mono' })}
</svg>`;
const monoPath = writeSvg('logo-monochrome.svg', monoSvg);

// 3. Light-Background Horizontal Logo
const horizLightSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 540 120" width="1080" height="240" role="img" aria-label="SmartOffice+ Logo Light">
  <rect width="540" height="120" rx="16" fill="#FFFFFF" />
  <g transform="translate(14, 6) scale(0.9)">
    ${sMarkGroup({ idPrefix: 'hl' })}
  </g>
  <text x="134" y="68" font-family="'Plus Jakarta Sans', 'Segoe UI', Arial, sans-serif" font-size="48" font-weight="700" letter-spacing="-1">
    <tspan fill="#07152F">Smart</tspan><tspan fill="#E59A1A">Office+</tspan>
  </text>
  <text x="136" y="95" font-family="'Plus Jakarta Sans', 'Segoe UI', Arial, sans-serif" font-size="14" font-weight="600" letter-spacing="0.4" fill="#475569">
    Work Smarter. Create More. Achieve Greater.
  </text>
</svg>`;
const horizLightPath = writeSvg('logo-horizontal-light.svg', horizLightSvg);

// 4. Dark-Background Horizontal Logo (Official Primary)
const horizDarkSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 540 120" width="1080" height="240" role="img" aria-label="SmartOffice+ Primary Logo">
  <rect width="540" height="120" rx="16" fill="#07152F" />
  <g transform="translate(14, 6) scale(0.9)">
    ${sMarkGroup({ idPrefix: 'hd' })}
  </g>
  <text x="134" y="68" font-family="'Plus Jakarta Sans', 'Segoe UI', Arial, sans-serif" font-size="48" font-weight="700" letter-spacing="-1">
    <tspan fill="#FFFFFF">Smart</tspan><tspan fill="#F5B942">Office+</tspan>
  </text>
  <text x="136" y="95" font-family="'Plus Jakarta Sans', 'Segoe UI', Arial, sans-serif" font-size="14" font-weight="500" letter-spacing="0.4" fill="#CBD5E1">
    Work Smarter. Create More. Achieve Greater.
  </text>
</svg>`;
const horizDarkPath = writeSvg('logo-horizontal-dark.svg', horizDarkSvg);

// 5. Website Header Logo (Transparent background wordmark for light/dark themes, dark text default + crisp SVG)
const webHeaderSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 380 84" width="380" height="84" role="img" aria-label="SmartOffice+ Header Logo">
  <g transform="translate(2, 4) scale(0.64)">
    ${sMarkGroup({ idPrefix: 'wh' })}
  </g>
  <text x="86" y="54" font-family="'Plus Jakarta Sans', 'Segoe UI', Arial, sans-serif" font-size="38" font-weight="700" letter-spacing="-0.8">
    <tspan fill="#1677FF">Smart</tspan><tspan fill="#F5B942">Office+</tspan>
  </text>
</svg>`;
writeSvg('website-header-logo.svg', webHeaderSvg);

// 6. Application Icon (Rounded Tile #07152F + subtle navy radial depth + geometric S)
const appIconSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 512 512" width="512" height="512" role="img" aria-label="SmartOffice+ Application Icon">
  <defs>
    <radialGradient id="app-bg" cx="30%" cy="22%" r="82%">
      <stop offset="0%" stop-color="#112B5E" />
      <stop offset="65%" stop-color="#07152F" />
      <stop offset="100%" stop-color="#040D1F" />
    </radialGradient>
  </defs>
  <rect x="20" y="20" width="472" height="472" rx="108" fill="url(#app-bg)" stroke="#1677FF" stroke-opacity="0.35" stroke-width="6" />
  <g transform="translate(56, 56) scale(3.333)">
    ${sMarkGroup({ idPrefix: 'app' })}
  </g>
</svg>`;
const appIconPath = writeSvg('app-icon.svg', appIconSvg);

// 7. Windows Application Icon SVG (sharp modern Win11 square-rounded badge)
const winIconSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 512 512" width="512" height="512" role="img" aria-label="SmartOffice+ Windows Icon">
  <defs>
    <linearGradient id="win-bg" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#0E2552" />
      <stop offset="100%" stop-color="#07152F" />
    </linearGradient>
  </defs>
  <rect x="24" y="24" width="464" height="464" rx="76" fill="url(#win-bg)" stroke="#16C8F4" stroke-opacity="0.35" stroke-width="6" />
  <g transform="translate(64, 64) scale(3.2)">
    ${sMarkGroup({ idPrefix: 'win' })}
  </g>
</svg>`;
const winIconPath = writeSvg('windows-icon.svg', winIconSvg);

// 8. macOS Application Icon SVG (Apple HIG squircle with drop shadow safe area)
const macIconSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1024 1024" width="1024" height="1024" role="img" aria-label="SmartOffice+ macOS Icon">
  <defs>
    <linearGradient id="mac-bg" x1="15%" y1="0%" x2="85%" y2="100%">
      <stop offset="0%" stop-color="#132F66" />
      <stop offset="55%" stop-color="#07152F" />
      <stop offset="100%" stop-color="#050F24" />
    </linearGradient>
  </defs>
  <rect x="100" y="100" width="824" height="824" rx="185" fill="url(#mac-bg)" stroke="#FFFFFF" stroke-opacity="0.16" stroke-width="8" />
  <g transform="translate(172, 172) scale(5.66)">
    ${sMarkGroup({ idPrefix: 'mac' })}
  </g>
</svg>`;
const macIconPath = writeSvg('macos-icon.svg', macIconSvg);

// 9. Linux Application Icon SVG (Freedesktop circular dark navy emblem)
const linuxIconSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 512 512" width="512" height="512" role="img" aria-label="SmartOffice+ Linux Icon">
  <defs>
    <linearGradient id="lin-ring" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#16C8F4" />
      <stop offset="50%" stop-color="#1677FF" />
      <stop offset="100%" stop-color="#773BFF" />
    </linearGradient>
  </defs>
  <circle cx="256" cy="256" r="236" fill="#07152F" stroke="url(#lin-ring)" stroke-width="14" />
  <g transform="translate(66, 66) scale(3.16)">
    ${sMarkGroup({ idPrefix: 'lin' })}
  </g>
</svg>`;
const linuxIconPath = writeSvg('linux-icon.svg', linuxIconSvg);

// 10. Favicon SVG
const faviconSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" width="64" height="64">
  <rect width="64" height="64" rx="14" fill="#07152F" />
  <g transform="translate(6, 6) scale(0.433)">
    ${sMarkGroup({ idPrefix: 'fav' })}
  </g>
</svg>`;
const faviconPath = writeSvg('favicon.svg', faviconSvg);

// 11. Installer Branding SVG (600x400 desktop setup wizard banner)
const installerSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 640 400" width="640" height="400" role="img" aria-label="SmartOffice+ Installer Branding">
  <defs>
    <linearGradient id="inst-bg" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#07152F" />
      <stop offset="60%" stop-color="#0D224D" />
      <stop offset="100%" stop-color="#1A124A" />
    </linearGradient>
  </defs>
  <rect width="640" height="400" fill="url(#inst-bg)" />
  <rect x="0" y="0" width="210" height="400" fill="#050F23" />
  <line x1="210" y1="0" x2="210" y2="400" stroke="#1677FF" stroke-opacity="0.35" stroke-width="2" />
  <g transform="translate(38, 118) scale(1.1)">
    ${sMarkGroup({ idPrefix: 'inst' })}
  </g>
  <text x="246" y="138" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="38" font-weight="700">
    <tspan fill="#FFFFFF">Smart</tspan><tspan fill="#F5B942">Office+</tspan>
  </text>
  <text x="246" y="170" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="15" font-weight="600" fill="#16C8F4">
    The Next-Generation Intelligent Office Suite
  </text>
  <text x="246" y="218" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="13" fill="#CBD5E1">
    Work Smarter. Create More. Achieve Greater.
  </text>
  <rect x="246" y="256" width="340" height="10" rx="5" fill="#1E293B" />
  <rect x="246" y="256" width="236" height="10" rx="5" fill="#1677FF" />
  <text x="246" y="290" font-family="'JetBrains Mono', monospace" font-size="11" fill="#94A3B8">
    Installing Smart Writer, Sheets, Slides, PDF, Analytics &amp; GIS...
  </text>
  <text x="246" y="362" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="11" fill="#64748B">
    Windows · macOS · Linux · Local-First SQLite Engine
  </text>
</svg>`;
const installerPath = writeSvg('installer-banner.svg', installerSvg);

// 12. Splash Screen SVG (1280x720)
const splashSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720" width="1280" height="720" role="img" aria-label="SmartOffice+ Splash Screen">
  <defs>
    <radialGradient id="sp-bg" cx="50%" cy="40%" r="72%">
      <stop offset="0%" stop-color="#122C61" />
      <stop offset="55%" stop-color="#07152F" />
      <stop offset="100%" stop-color="#030A18" />
    </radialGradient>
  </defs>
  <rect width="1280" height="720" fill="url(#sp-bg)" />
  <g opacity="0.14" stroke="#16C8F4" stroke-width="1">
    <line x1="0" y1="180" x2="1280" y2="180" />
    <line x1="0" y1="540" x2="1280" y2="540" />
    <line x1="320" y1="0" x2="320" y2="720" />
    <line x1="960" y1="0" x2="960" y2="720" />
  </g>
  <g transform="translate(520, 148) scale(2.0)">
    ${sMarkGroup({ idPrefix: 'spl' })}
  </g>
  <text x="640" y="468" text-anchor="middle" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="76" font-weight="700" letter-spacing="-1.5">
    <tspan fill="#FFFFFF">Smart</tspan><tspan fill="#F5B942">Office+</tspan>
  </text>
  <text x="640" y="518" text-anchor="middle" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="24" font-weight="500" fill="#E2E8F0">
    Work Smarter. Create More. Achieve Greater.
  </text>
  <text x="640" y="562" text-anchor="middle" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="18" font-weight="600" fill="#16C8F4">
    The Next-Generation Intelligent Office Suite
  </text>
  <rect x="440" y="618" width="400" height="6" rx="3" fill="#1E293B" />
  <rect x="440" y="618" width="260" height="6" rx="3" fill="#1677FF" />
</svg>`;
const splashPath = writeSvg('splash-screen.svg', splashSvg);

// 13. Documentation Header Branding SVG
const docsSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 180" width="960" height="180" role="img" aria-label="SmartOffice+ Documentation Branding">
  <rect width="960" height="180" rx="16" fill="#07152F" />
  <g transform="translate(36, 30) scale(1.0)">
    ${sMarkGroup({ idPrefix: 'doc' })}
  </g>
  <text x="176" y="84" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="44" font-weight="700">
    <tspan fill="#FFFFFF">Smart</tspan><tspan fill="#F5B942">Office+</tspan><tspan fill="#16C8F4" font-size="26" font-weight="600">  Documentation</tspan>
  </text>
  <text x="178" y="118" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="16" fill="#CBD5E1">
    The Next-Generation Intelligent Office Suite · Architecture, Brand System &amp; API Reference
  </text>
  <line x1="178" y1="138" x2="910" y2="138" stroke="#1677FF" stroke-opacity="0.4" stroke-width="2" />
</svg>`;
writeSvg('docs-header-banner.svg', docsSvg);

// 14. Presentation & Report Branding SVG (16:9 Title Master)
const presSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720" width="1280" height="720" role="img" aria-label="SmartOffice+ Presentation Master Branding">
  <rect width="1280" height="720" fill="#07152F" />
  <rect x="0" y="0" width="18" height="720" fill="#1677FF" />
  <rect x="18" y="0" width="6" height="720" fill="#F5B942" />
  <g transform="translate(76, 62) scale(0.7)">
    ${sMarkGroup({ idPrefix: 'prs' })}
  </g>
  <text x="174" y="116" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="32" font-weight="700">
    <tspan fill="#FFFFFF">Smart</tspan><tspan fill="#F5B942">Office+</tspan>
  </text>
  <text x="76" y="340" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="54" font-weight="700" fill="#FFFFFF">
    Executive Report &amp; Presentation Master
  </text>
  <text x="76" y="398" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="24" fill="#16C8F4">
    Work Smarter. Create More. Achieve Greater.
  </text>
  <text x="76" y="654" font-family="'Plus Jakarta Sans', Arial, sans-serif" font-size="16" fill="#94A3B8">
    SmartOffice+ — The Next-Generation Intelligent Office Suite
  </text>
</svg>`;
writeSvg('presentation-master-bg.svg', presSvg);

// Rasterize PNGs & Multi-Size Windows/Favicon ICO using ImageMagick MVG + Pango/Freetype
const PATH_S_ARC =
  'M 19 75 C 7 56, 17 27, 52 16 C 69 11, 84 12, 96 17 C 83 17, 68 19, 54 24 C 24 35, 16 57, 25 71 C 27 74, 21 78, 19 75 Z';
const PATH_S_TOP =
  'M 79 26 C 58 18, 30 23, 27 42 C 25 56, 42 61, 61 65 C 72 67, 81 71, 83 78 C 85 65, 76 54, 57 50 C 44 47, 41 42, 43 37 C 46 31, 61 30, 75 35 C 80 37, 84 30, 79 26 Z';
const PATH_S_BOT =
  'M 38 94 C 59 102, 88 97, 92 77 C 94 63, 77 58, 58 54 C 46 52, 37 47, 36 40 C 33 53, 42 64, 61 68 C 75 71, 78 76, 75 82 C 71 88, 56 89, 42 84 C 37 82, 33 89, 38 94 Z';
const PATH_SPARK = 'M 97 7 L 99.8 15.2 L 108 18 L 99.8 20.8 L 97 29 L 94.2 20.8 L 86 18 L 94.2 15.2 Z';

function sMarkMvg({ mono = null, tx = 0, ty = 0, scale = 1 } = {}) {
  const arcColor = mono || '#F5B942';
  const topColor = mono || '#1677FF';
  const topHighlight = mono || '#16C8F4';
  const botColor = mono || '#773BFF';
  const sparkColor = mono || '#F5B942';

  return [
    'push graphic-context',
    `translate ${tx},${ty}`,
    `scale ${scale},${scale}`,
    `stroke none`,
    `fill "${arcColor}"`,
    `path "${PATH_S_ARC}"`,
    `fill "${topColor}"`,
    `path "${PATH_S_TOP}"`,
    ...(mono
      ? []
      : [
          `fill "${topHighlight}"`,
          `fill-opacity 0.45`,
          `path "M 79 26 C 58 18, 30 23, 27 42 C 26 48, 30 53, 38 56 C 35 45, 40 34, 58 32 C 66 31, 74 33, 79 26 Z"`,
          `fill-opacity 1`,
        ]),
    `fill "${botColor}"`,
    `path "${PATH_S_BOT}"`,
    `fill "${sparkColor}"`,
    `path "${PATH_SPARK}"`,
    `circle 22,73 25.4,73`,
    'pop graphic-context',
  ].join('\n');
}

function renderMvgPng(mvgBody, width, height, pngName, bg = 'none') {
  const mvgFile = path.join('/tmp', `${pngName}.mvg`);
  const outPng = path.join(outDir, pngName);
  fs.writeFileSync(mvgFile, `viewbox 0 0 ${width} ${height}\n${mvgBody}\n`, 'utf8');
  execFileSync('convert', ['-background', bg, '-size', `${width}x${height}`, `mvg:${mvgFile}`, outPng]);
  fs.unlinkSync(mvgFile);
  return outPng;
}

function resizePng(srcPng, size, dstName) {
  const outPng = path.join(outDir, dstName);
  execFileSync('convert', [srcPng, '-resize', `${size}x${size}`, outPng]);
  return outPng;
}

// Rasterize symbol & monochrome PNGs
const sym512 = renderMvgPng(sMarkMvg({ scale: 512 / 120 }), 512, 512, 'logo-symbol.png');
renderMvgPng(sMarkMvg({ mono: '#07152F', scale: 512 / 120 }), 512, 512, 'logo-monochrome.png');

const FONT_BOLD = '/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf';
const FONT_REG = '/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf';

// Rasterize horizontal dark & light banners
function horizontalBannerMvg(dark) {
  const bg = dark ? '#07152F' : '#FFFFFF';
  const smartColor = dark ? '#FFFFFF' : '#07152F';
  const officeColor = dark ? '#F5B942' : '#E59A1A';
  const tagColor = dark ? '#CBD5E1' : '#475569';
  return [
    `fill "${bg}"`,
    `roundrectangle 0,0 1080,240 32,32`,
    sMarkMvg({ tx: 28, ty: 12, scale: 1.8 }),
    `font "${FONT_BOLD}"`,
    `font-size 94`,
    `fill "${smartColor}"`,
    `text 268,136 "Smart"`,
    `fill "${officeColor}"`,
    `text 558,136 "Office+"`,
    `font "${FONT_REG}"`,
    `font-size 28`,
    `fill "${tagColor}"`,
    `text 272,188 "Work Smarter. Create More. Achieve Greater."`,
  ].join('\n');
}

renderMvgPng(horizontalBannerMvg(true), 1080, 240, 'logo-horizontal-dark.png');
renderMvgPng(horizontalBannerMvg(false), 1080, 240, 'logo-horizontal-light.png');

// App Icon PNGs (512, 256, 128)
const app512 = renderMvgPng(
  [
    `fill "#07152F"`,
    `stroke "#1677FF"`,
    `stroke-width 6`,
    `roundrectangle 20,20 492,492 108,108`,
    sMarkMvg({ tx: 56, ty: 56, scale: 3.333 }),
  ].join('\n'),
  512,
  512,
  'app-icon-512.png'
);
resizePng(app512, 256, 'app-icon-256.png');
resizePng(app512, 128, 'app-icon-128.png');

// Windows Icon PNGs + Multi-resolution .ico
const win256 = renderMvgPng(
  [
    `fill "#07152F"`,
    `stroke "#16C8F4"`,
    `stroke-width 4`,
    `roundrectangle 12,12 244,244 40,40`,
    sMarkMvg({ tx: 32, ty: 32, scale: 1.6 }),
  ].join('\n'),
  256,
  256,
  'windows-icon-256.png'
);
const win48 = resizePng(win256, 48, 'windows-icon-48.png');
const win32 = resizePng(win256, 32, 'windows-icon-32.png');
const win16 = resizePng(win256, 16, 'windows-icon-16.png');
execFileSync('convert', [win16, win32, win48, win256, path.join(outDir, 'windows-icon.ico')]);

// macOS Icon PNGs (1024, 512)
const mac1024 = renderMvgPng(
  [
    `fill "#07152F"`,
    `stroke "#1E3A8A"`,
    `stroke-width 8`,
    `roundrectangle 100,100 924,924 185,185`,
    sMarkMvg({ tx: 172, ty: 172, scale: 5.66 }),
  ].join('\n'),
  1024,
  1024,
  'macos-icon-1024.png'
);
resizePng(mac1024, 512, 'macos-icon-512.png');

// Linux Icon PNGs (512, 256)
const lin512 = renderMvgPng(
  [
    `fill "#07152F"`,
    `stroke "#1677FF"`,
    `stroke-width 14`,
    `circle 256,256 256,20`,
    sMarkMvg({ tx: 66, ty: 66, scale: 3.16 }),
  ].join('\n'),
  512,
  512,
  'linux-icon-512.png'
);
resizePng(lin512, 256, 'linux-icon-256.png');

// Favicon PNGs + ICO
const fav32 = resizePng(app512, 32, 'favicon-32.png');
const fav16 = resizePng(app512, 16, 'favicon-16.png');
execFileSync('convert', [fav16, fav32, path.join(outDir, 'favicon.ico')]);

// Installer & Splash PNGs
renderMvgPng(
  [
    `fill "#07152F"`,
    `rectangle 0,0 640,400`,
    `fill "#050F23"`,
    `rectangle 0,0 210,400`,
    `stroke "#1677FF"`,
    `stroke-width 2`,
    `line 210,0 210,400`,
    sMarkMvg({ tx: 38, ty: 118, scale: 1.1 }),
    `stroke none`,
    `font "${FONT_BOLD}"`,
    `font-size 38`,
    `fill "#FFFFFF"`,
    `text 246,138 "Smart"`,
    `fill "#F5B942"`,
    `text 364,138 "Office+"`,
    `font "${FONT_REG}"`,
    `font-size 15`,
    `fill "#16C8F4"`,
    `text 246,170 "The Next-Generation Intelligent Office Suite"`,
    `font-size 13`,
    `fill "#CBD5E1"`,
    `text 246,218 "Work Smarter. Create More. Achieve Greater."`,
    `fill "#1E293B"`,
    `roundrectangle 246,256 586,266 5,5`,
    `fill "#1677FF"`,
    `roundrectangle 246,256 482,266 5,5`,
  ].join('\n'),
  640,
  400,
  'installer-banner.png'
);

renderMvgPng(
  [
    `fill "#07152F"`,
    `rectangle 0,0 1280,720`,
    sMarkMvg({ tx: 520, ty: 148, scale: 2.0 }),
    `gravity North`,
    `font "${FONT_BOLD}"`,
    `font-size 76`,
    `fill "#FFFFFF"`,
    `text -134,406 "Smart"`,
    `fill "#F5B942"`,
    `text 118,406 "Office+"`,
    `font "${FONT_REG}"`,
    `font-size 24`,
    `fill "#E2E8F0"`,
    `text 0,498 "Work Smarter. Create More. Achieve Greater."`,
    `font-size 18`,
    `fill "#16C8F4"`,
    `text 0,544 "The Next-Generation Intelligent Office Suite"`,
    `gravity Forget`,
    `fill "#1E293B"`,
    `roundrectangle 440,618 840,624 3,3`,
    `fill "#1677FF"`,
    `roundrectangle 440,618 700,624 3,3`,
  ].join('\n'),
  1280,
  720,
  'splash-screen.png'
);

console.log('Generated brand files:', fs.readdirSync(outDir).sort().join(', '));

