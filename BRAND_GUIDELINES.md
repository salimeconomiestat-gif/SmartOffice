# SmartOffice+ — Official Brand Guidelines & Design System

> **"Work Smarter. Create More. Achieve Greater."**
>
> *The Next-Generation Intelligent Office Suite.*

---

## 1. Brand Identity & Geometric Symbol

The **SmartOffice+** emblem is an original geometric ribbon **S** composed of interlocking cyan-blue and royal-purple arcs paired with a sweeping golden orbital node and four-point star spark:

- **Artificial Intelligence**: The luminous gold orbital arc and four-point AI spark signal autonomous, verifiable intelligence.
- **Connectivity**: Interlocking dual ribbons unite documents, spreadsheets, presentations, PDFs, spatial GIS, and relational databases.
- **Productivity & Workflows**: Flowing S-curve geometry conveys speed, precision, and cross-module automation.
- **Creativity**: Vibrant blue-to-purple gradients harmonize editorial craft with analytical rigor.

### Brand Mark Variants (`/public/brand/`)

| Asset | File(s) | Intended Usage |
| :--- | :--- | :--- |
| **Primary Horizontal (Dark)** | `logo-horizontal-dark.svg`, `logo-horizontal-dark.png` | Dark hero surfaces, app splash headers, presentation masters |
| **Primary Horizontal (Light)** | `logo-horizontal-light.svg`, `logo-horizontal-light.png` | Light navigation bars, printable PDFs, Word cover pages |
| **Compact Symbol-Only** | `logo-symbol.svg`, `logo-symbol.png` | Navigation rails, compact toolbars, square profile avatars |
| **Monochrome Mark** | `logo-monochrome.svg`, `logo-monochrome.png` | Single-color print stamps, watermarks, engraved hardware |
| **Application Icon** | `app-icon.svg`, `app-icon-512.png`, `app-icon-256.png`, `app-icon-128.png` | Desktop launchers and dock shortcuts |
| **Windows Icon** | `windows-icon.svg`, `windows-icon.ico` (16/32/48/256), `windows-icon-*.png` | Windows taskbar, `.exe` & installer resource bundle |
| **macOS Icon** | `macos-icon.svg`, `macos-icon-1024.png`, `macos-icon-512.png` | macOS Dock squircle & `.icns` source assets |
| **Linux Icon** | `linux-icon.svg`, `linux-icon-512.png`, `linux-icon-256.png` | FreeDesktop / `.AppImage` / `.desktop` icon bundle |
| **Website Favicon & Header** | `favicon.svg`, `favicon.ico` (16/32), `favicon-16.png`, `favicon-32.png`, `website-header-logo.svg` | Browser tabs, bookmarks, web portal top navigation |
| **Installer & Splash** | `installer-banner.svg`, `installer-banner.png`, `splash-screen.svg`, `splash-screen.png` | Desktop setup wizard & animated launch experience |
| **Docs & Slide Masters** | `docs-header-banner.svg`, `presentation-master-bg.svg` | Official documentation headers & Slide Studio theme covers |

---

## 2. Official Color Palette

| Token | CSS Variable | Hex | Role |
| :--- | :--- | :--- | :--- |
| **Deep Navy** | `--brand-navy` | `#07152F` | Primary dark shell, splash backdrop, high-contrast brand ink |
| **Electric Blue** | `--brand-blue` | `#1677FF` | Primary actions, Smart Writer badge, active workspace accents |
| **Cyan** | `--brand-cyan` | `#16C8F4` | Gradient highlight, Smart Analytics accent, data telemetry |
| **Royal Purple** | `--brand-purple` | `#773BFF` | Smart AI, Database Studio, intelligent workflow highlights |
| **Premium Gold** | `--brand-gold` | `#F5B942` | Orbital spark, `+` brand accent, high-priority badges |
| **Pure White** | `--brand-white` | `#FFFFFF` | Light canvas surface, dark-mode primary typography |

### Light & Dark Mode Contrast Rules

- **Light Mode**: Surfaces use `#FFFFFF` and crisp slate neutrals (`#F8FAFC`, `#E2E8F0`) with `#07152F` primary text and `#1677FF` interactive focus rings.
- **Dark Mode**: Primary navigation rail and splash screens anchor on `#07152F` Deep Navy with elevated slate workspace panels (`#0F172A`, `#1E293B`), `#FFFFFF` headings, and glowing `#16C8F4` / `#1677FF` accents.
- **Clear Space**: Maintain at least `0.25 × symbol height` clear padding around the horizontal lockup and symbol mark. Do not distort aspect ratio or substitute unapproved neon colors.

---

## 3. Typography System

| Role | Font Family | Weights & Usage |
| :--- | :--- | :--- |
| **UI & Display Sans** | `Plus Jakarta Sans` (fallback: `Inter`, `system-ui`) | Headings (`600–800`), ribbon controls (`500–600`), body UI (`400–500`) |
| **Editorial / Document Serif** | `Source Serif 4` | Long-form Word prose, scientific reports, executive print layouts |
| **Technical & Formula Mono** | `JetBrains Mono` | Formula bar (`=XLOOKUP`, `=SUM`), SQL queries, MCP JSON-RPC, provenance hashes |
| **Arabic RTL Support** | `Noto Sans Arabic` | Native right-to-left typography across Arabic UI, reports, and slides |

---

## 4. Custom 23-Icon SVG System (`src/components/SmartIcons.tsx`)

All 23 module and action icons share strict geometric rules for visual consistency across both light and dark themes:

- **ViewBox Grid**: `24 × 24` (`viewBox="0 0 24 24"`)
- **Stroke Weight**: Uniform `1.8px` (`strokeWidth={1.8}`)
- **Caps & Joins**: `strokeLinecap="round"`, `strokeLinejoin="round"`, `fill="none"`
- **Color Inheritance**: `stroke="currentColor"` so icons adapt cleanly on light cards, `#07152F` dark sidebars, and solid module badges.

### Complete Icon Family

1. **Core Suite**: `writer` (Smart Writer), `sheets` (Smart Sheets), `slides` (Smart Slides), `pdf` (Smart PDF)
2. **Intelligence & Science**: `ai` (Smart AI), `research` (AI Research Studio), `analytics` (Smart Analytics), `econometrics` (Econometrics Lab), `gis` (GIS Studio), `database` (Database Studio), `automation` (Workflow Automation), `fileIntelligence` (File Intelligence)
3. **Platform & Actions**: `cloud` (Cloud Workspace), `collaboration` (Collaboration), `security` (Security Center), `plugins` (Plugin Marketplace), `settings` (Settings), `search` (Search), `importExport` (Import & Export), `translation` (Translation), `review` (Document Review), `presentationDesign` (Presentation Design), `dataViz` (Data Visualization)

---

## 5. Interactive Brand UI Surfaces

- **Startup Splash (`StartupSplash.tsx`)**: GPU-composited launch sequence (`opacity`, `transform`, `scaleX`) with Skip button, `prefers-reduced-motion` support, and one-click replay from **About** or **Brand Studio**.
- **About SmartOffice+ (`AboutModal.tsx`)**: Accessible from the top-left brand lockup or `Ctrl+K` Command Palette (`About SmartOffice+`).
- **Brand & Design Studio (`BrandStudioView.tsx`)**: Live interactive palette copier, 23-icon surface switcher (`Module Badges` / `Light Surface` / `Dark Surface`), and direct download hub for all 35 files in `/public/brand/`.
