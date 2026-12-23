import type { PptxContent, SlideItem } from '../types/office';
import { resolveSlideTokens } from '../data/slideTemplates';

export interface SlideQualityIssue {
  id: string;
  slideIndex: number; // -1 for deck-level
  severity: 'warning' | 'info' | 'pass';
  dimension:
    | 'Text Density'
    | 'Visual Balance'
    | 'Typography Consistency'
    | 'Color Contrast'
    | 'Alignment'
    | 'Image Quality'
    | 'Chart Readability'
    | 'Spelling & Clarity'
    | 'Slide Sequence'
    | 'Content Repetition'
    | 'Accessibility'
    | 'Source Attribution'
    | 'Presentation Consistency';
  message: string;
  suggestion: string;
  fixKind?: 'auto_split' | 'trim_bullets' | 'add_notes' | 'apply_alt_attribution' | 'unify_transitions';
}

export interface SlideQualityReport {
  checkedAt: string;
  slideCount: number;
  estimatedMinutes: number;
  totalWords: number;
  summaryNote: string;
  issues: SlideQualityIssue[];
}

function hexToRgb(hex: string): [number, number, number] {
  const clean = hex.replace('#', '').trim();
  if (clean.length === 3) {
    return [
      parseInt(clean[0] + clean[0], 16),
      parseInt(clean[1] + clean[1], 16),
      parseInt(clean[2] + clean[2], 16),
    ];
  }
  const n = parseInt(clean.padEnd(6, '0').slice(0, 6), 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
}

function relativeLuminance([r, g, b]: [number, number, number]): number {
  const map = [r, g, b].map((c) => {
    const s = c / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  });
  return 0.2126 * map[0] + 0.7152 * map[1] + 0.0722 * map[2];
}

export function computeContrastRatio(hexA: string, hexB: string): number {
  const l1 = relativeLuminance(hexToRgb(hexA));
  const l2 = relativeLuminance(hexToRgb(hexB));
  const hi = Math.max(l1, l2);
  const lo = Math.min(l1, l2);
  return Number(((hi + 0.05) / (lo + 0.05)).toFixed(2));
}

export function evaluatePresentationQuality(content: PptxContent): SlideQualityReport {
  const issues: SlideQualityIssue[] = [];
  const slides = content.slides || [];
  let totalWords = 0;

  // Deck sequence check
  if (slides.length > 0 && slides[0].layout !== 'title') {
    issues.push({
      id: 'seq-start',
      slideIndex: 0,
      severity: 'info',
      dimension: 'Slide Sequence',
      message: 'Slide 1 does not use a cover ("title") layout.',
      suggestion: 'Set Slide 1 to Title Hero or Full-Bleed cover to establish presentation context cleanly.',
    });
  }

  const seenTitles = new Map<string, number>();
  const transitionsSet = new Set<string>();

  slides.forEach((s: SlideItem, idx: number) => {
    const words = [
      s.title,
      s.subtitle || '',
      ...(s.bullets || []),
      ...(s.rightBullets || []),
      s.quote || '',
    ]
      .join(' ')
      .trim()
      .split(/\s+/)
      .filter(Boolean).length;
    totalWords += words + (s.notes || '').trim().split(/\s+/).filter(Boolean).length;

    // 1. Text density
    if (words > 70) {
      issues.push({
        id: `density-${idx}`,
        slideIndex: idx,
        severity: 'warning',
        dimension: 'Text Density',
        message: `Slide ${idx + 1} ("${s.title}") has ${words} words, which can crowd live viewers.`,
        suggestion: 'Split bullets across two slides or convert dense points into a Process / Two-Column layout.',
        fixKind: 'auto_split',
      });
    }

    // 2. Content repetition
    const normTitle = s.title.trim().toLowerCase();
    if (normTitle && seenTitles.has(normTitle)) {
      issues.push({
        id: `repeat-${idx}`,
        slideIndex: idx,
        severity: 'warning',
        dimension: 'Content Repetition',
        message: `Slide ${idx + 1} shares the exact title "${s.title}" with Slide ${seenTitles.get(normTitle)! + 1}.`,
        suggestion: 'Differentiate section headings so navigation and handouts remain unambiguous.',
      });
    } else if (normTitle) {
      seenTitles.set(normTitle, idx);
    }

    // 3. Contrast & Accessibility
    const tokens = resolveSlideTokens(content, s);
    const ratio = computeContrastRatio(tokens.fgHex, tokens.bgHex);
    if (ratio < 4.5) {
      issues.push({
        id: `contrast-${idx}`,
        slideIndex: idx,
        severity: 'warning',
        dimension: 'Color Contrast',
        message: `Slide ${idx + 1} foreground/background contrast is ${ratio}:1 (below WCAG AA 4.5:1).`,
        suggestion: 'Switch to a calibrated preset in Design > 15 Presets for verified contrast.',
      });
    }

    // 4. Alignment / bounds check on custom elements
    for (const el of s.elements || []) {
      if (el.x + el.w > 98 || el.y + el.h > 96) {
        issues.push({
          id: `align-${idx}-${el.id}`,
          slideIndex: idx,
          severity: 'warning',
          dimension: 'Alignment',
          message: `Slide ${idx + 1} has an element extending close to or past slide safe margins.`,
          suggestion: 'Reduce element width/position or enable View > Snap Grid Guides.',
        });
      }
      if (el.kind === 'image' && el.w < 12) {
        issues.push({
          id: `img-${idx}-${el.id}`,
          slideIndex: idx,
          severity: 'info',
          dimension: 'Image Quality',
          message: `Slide ${idx + 1} contains a very small image element (${el.w}% width).`,
          suggestion: 'Increase visual footprint or switch to a Split-Screen Media layout.',
        });
      }
    }

    // 5. Chart readability
    if (s.layout === 'chart' && s.chartData) {
      if (s.chartData.labels.length > 10) {
        issues.push({
          id: `chart-${idx}`,
          slideIndex: idx,
          severity: 'info',
          dimension: 'Chart Readability',
          message: `Slide ${idx + 1} chart displays ${s.chartData.labels.length} categories; axis labels may overlap.`,
          suggestion: 'Group minor categories or use a horizontal bar chart for cleaner label legibility.',
        });
      }
      if (!s.attribution && !s.notes) {
        issues.push({
          id: `attr-${idx}`,
          slideIndex: idx,
          severity: 'info',
          dimension: 'Source Attribution',
          message: `Slide ${idx + 1} presents quantitative data without an explicit source attribution note.`,
          suggestion: 'Add source provenance in Speaker Notes or slide attribution line.',
          fixKind: 'apply_alt_attribution',
        });
      }
    }

    // 6. Visual balance / empty speaker notes
    if (!s.notes?.trim() && s.layout !== 'closing') {
      issues.push({
        id: `notes-${idx}`,
        slideIndex: idx,
        severity: 'info',
        dimension: 'Accessibility',
        message: `Slide ${idx + 1} is missing presenter speaker notes.`,
        suggestion: 'Add concise speaking notes for accessibility transcripts and rehearsal timing.',
        fixKind: 'add_notes',
      });
    }

    // 7. Spelling / quick double-space or placeholder text check
    if (/\b(lorem ipsum|todo|tbd|placeholder)\b/i.test(`${s.title} ${s.subtitle || ''} ${(s.bullets || []).join(' ')}`)) {
      issues.push({
        id: `spell-${idx}`,
        slideIndex: idx,
        severity: 'warning',
        dimension: 'Spelling & Clarity',
        message: `Slide ${idx + 1} contains unfinished placeholder phrasing (e.g., TBD/Lorem/Placeholder).`,
        suggestion: 'Replace placeholder copy before client or academic presentation.',
      });
    }

    transitionsSet.add(s.transition || 'none');
  });

  if (transitionsSet.size > 3) {
    issues.push({
      id: 'consistency-transitions',
      slideIndex: -1,
      severity: 'info',
      dimension: 'Presentation Consistency',
      message: `Deck mixes ${transitionsSet.size} different slide transitions.`,
      suggestion: 'Standardize on one cohesive transition (e.g., Fade or Slide) across the presentation.',
      fixKind: 'unify_transitions',
    });
  }

  if (issues.length === 0) {
    issues.push({
      id: 'all-clear',
      slideIndex: -1,
      severity: 'pass',
      dimension: 'Visual Balance',
      message: 'No text density, contrast, sequence, or duplication issues detected by heuristic checks.',
      suggestion: 'Run Presenter Rehearsal mode to validate live spoken timing.',
    });
  }

  return {
    checkedAt: new Date().toISOString(),
    slideCount: slides.length,
    estimatedMinutes: Math.max(1, Math.round(totalWords / 130)),
    totalWords,
    summaryNote:
      'Automated checks measure layout density, WCAG contrast ratios, margin bounds, transitions, and attribution heuristics. These heuristics assist editorial review and do not guarantee presentation quality.',
    issues,
  };
}
