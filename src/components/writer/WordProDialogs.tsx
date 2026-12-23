import React, { useEffect, useState } from 'react';
import {
  X,
  BookMarked,
  FileText,
  Plus,
  Trash2,
  Download,
  Library,
  CheckCircle2,
  Sparkles,
} from 'lucide-react';
import type { DocxCitation, DocxContent, ResearchReference } from '../../types/office';
import { exportBibtexFile, exportRisFile } from '../../engines/officeExport';

interface WordStatsModalProps {
  open: boolean;
  onClose: () => void;
  title: string;
  content: DocxContent;
  fleschScore: number;
}

export const WordStatsModal: React.FC<WordStatsModalProps> = ({
  open,
  onClose,
  title,
  content,
  fleschScore,
}) => {
  if (!open) return null;
  const plainText = content.html.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
  const words = plainText ? plainText.split(/\s+/).length : 0;
  const charsWithSpaces = plainText.length;
  const charsNoSpaces = plainText.replace(/\s+/g, '').length;
  const parser = new DOMParser();
  const doc = parser.parseFromString(`<div>${content.html}</div>`, 'text/html');
  const paragraphs = doc.querySelectorAll('p, li, blockquote').length;
  const headings = doc.querySelectorAll('h1, h2, h3, h4').length;
  const tables = doc.querySelectorAll('table').length;
  const images = doc.querySelectorAll('img').length;
  const sentences = Math.max(0, (plainText.match(/[.!?؟]+/g) || []).length);
  const estPages = Math.max(1, Math.ceil(words / 420));
  const readingMin = Math.max(1, Math.ceil(words / 220));
  const speakingMin = Math.max(1, Math.ceil(words / 135));

  const rows = [
    ['Words', words.toLocaleString()],
    ['Characters (no spaces)', charsNoSpaces.toLocaleString()],
    ['Characters (with spaces)', charsWithSpaces.toLocaleString()],
    ['Paragraphs & List Items', paragraphs.toLocaleString()],
    ['Sentences', sentences.toLocaleString()],
    ['Headings (H1–H4)', headings.toLocaleString()],
    ['Tables / Images', `${tables} tables · ${images} images`],
    ['Estimated Print Pages', `${estPages} page(s)`],
    ['Reading / Speaking Time', `${readingMin} min read · ${speakingMin} min speak`],
    ['Flesch Readability Index', `${fleschScore} / 100`],
    ['Citations / Footnotes', `${content.citations?.length || 0} refs · ${content.footnotes?.length || 0} notes`],
  ];

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/45 flex items-center justify-center p-4">
      <div className="w-full max-w-md rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
          <div className="flex items-center gap-2 text-sm font-semibold">
            <FileText className="w-4 h-4 text-blue-600" />
            <span>Document Statistics — {title}</span>
          </div>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="p-4 divide-y divide-slate-100 dark:divide-slate-800 text-xs">
          {rows.map(([label, value]) => (
            <div key={label} className="py-2 flex items-center justify-between">
              <span className="text-slate-500 dark:text-slate-400">{label}</span>
              <span className="font-semibold tabular-nums text-slate-900 dark:text-slate-100">{value}</span>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};

interface CitationLibraryModalProps {
  open: boolean;
  onClose: () => void;
  title: string;
  citations: DocxCitation[];
  citationStyle: string;
  onChangeCitations: (next: DocxCitation[]) => void;
  onInsertInline: (text: string) => void;
  onInsertBibliography: () => void;
}

export const CitationLibraryModal: React.FC<CitationLibraryModalProps> = ({
  open,
  onClose,
  title,
  citations,
  citationStyle,
  onChangeCitations,
  onInsertInline,
  onInsertBibliography,
}) => {
  const [form, setForm] = useState({
    authors: '',
    title: '',
    year: '2026',
    source: '',
    doi: '',
    volume: '',
    issue: '',
    pages: '',
    indexedIn: 'Scopus',
  });
  const [libraryRefs, setLibraryRefs] = useState<ResearchReference[]>([]);
  const [loadingLib, setLoadingLib] = useState(false);

  useEffect(() => {
    if (!open) return;
    setLoadingLib(true);
    fetch('/api/research/references')
      .then((r) => (r.ok ? r.json() : { references: [] }))
      .then((d) => setLibraryRefs(Array.isArray(d.references) ? d.references : []))
      .catch(() => setLibraryRefs([]))
      .finally(() => setLoadingLib(false));
  }, [open]);

  if (!open) return null;

  const handleAdd = (e: React.FormEvent) => {
    e.preventDefault();
    if (!form.title.trim()) return;
    const surname = (form.authors.split(/[,&]/)[0] || 'Author').trim().split(' ').pop() || 'Ref';
    const next: DocxCitation = {
      id: `cit-${Date.now()}`,
      key: `${surname}${form.year || '2026'}`,
      authors: form.authors.trim() || 'Unknown Author',
      title: form.title.trim(),
      year: form.year.trim() || '2026',
      source: form.source.trim() || 'Peer-Reviewed Journal',
      doi: form.doi.trim() || undefined,
      volume: form.volume.trim() || undefined,
      issue: form.issue.trim() || undefined,
      pages: form.pages.trim() || undefined,
      indexedIn: form.indexedIn,
    };
    onChangeCitations([...citations, next]);
    onInsertInline(
      citationStyle === 'IEEE' || citationStyle === 'Vancouver'
        ? ` [${citations.length + 1}]`
        : ` (${surname}, ${next.year})`
    );
    setForm({
      authors: '',
      title: '',
      year: '2026',
      source: '',
      doi: '',
      volume: '',
      issue: '',
      pages: '',
      indexedIn: 'Scopus',
    });
  };

  const importFromWorkspaceRef = (ref: ResearchReference) => {
    if (citations.some((c) => c.title.toLowerCase() === ref.title.toLowerCase())) return;
    const next: DocxCitation = {
      id: `cit-lib-${ref.id}`,
      key: ref.citationKey || `Ref${ref.year}`,
      authors: ref.authors,
      title: ref.title,
      year: ref.year,
      source: ref.journal || 'Workspace Library',
      doi: ref.doi || undefined,
      indexedIn: 'Workspace Library',
    };
    onChangeCitations([...citations, next]);
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/50 flex items-center justify-center p-4">
      <div className="w-full max-w-3xl max-h-[88vh] flex flex-col rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
          <div className="flex items-center gap-2 text-sm font-semibold">
            <BookMarked className="w-4 h-4 text-blue-600" />
            <span>Citation &amp; Indexed Bibliography Manager ({citations.length})</span>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => exportBibtexFile(title, citations)}
              className="px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1"
            >
              <Download className="w-3.5 h-3.5" />
              BibTeX (.bib)
            </button>
            <button
              type="button"
              onClick={() => exportRisFile(title, citations)}
              className="px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1"
            >
              <Download className="w-3.5 h-3.5" />
              RIS (.ris)
            </button>
            <button
              type="button"
              onClick={() => {
                onInsertBibliography();
                onClose();
              }}
              className="px-3 py-1 rounded bg-blue-600 text-white font-medium"
            >
              Insert Bibliography ({citationStyle})
            </button>
            <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="flex-1 overflow-y-auto p-4 space-y-4">
          <form onSubmit={handleAdd} className="p-3 rounded-md border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/40 space-y-2.5">
            <div className="font-semibold text-slate-700 dark:text-slate-200 flex items-center gap-1.5">
              <Plus className="w-3.5 h-3.5 text-blue-600" />
              Add New Scholarly Citation
            </div>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-2">
              <input
                type="text"
                value={form.authors}
                onChange={(e) => setForm({ ...form, authors: e.target.value })}
                placeholder="Authors (e.g., Benali, S., & Mansour, K.)"
                className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
              />
              <input
                type="text"
                value={form.title}
                onChange={(e) => setForm({ ...form, title: e.target.value })}
                placeholder="Article / Book / Dataset Title *"
                required
                className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 md:col-span-2"
              />
              <input
                type="text"
                value={form.source}
                onChange={(e) => setForm({ ...form, source: e.target.value })}
                placeholder="Journal / Conference / Publisher"
                className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
              />
              <input
                type="text"
                value={form.year}
                onChange={(e) => setForm({ ...form, year: e.target.value })}
                placeholder="Year"
                className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
              />
              <input
                type="text"
                value={form.doi}
                onChange={(e) => setForm({ ...form, doi: e.target.value })}
                placeholder="DOI (e.g. 10.1016/j...)"
                className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
              />
              <input
                type="text"
                value={form.volume}
                onChange={(e) => setForm({ ...form, volume: e.target.value })}
                placeholder="Vol."
                className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
              />
              <input
                type="text"
                value={form.issue}
                onChange={(e) => setForm({ ...form, issue: e.target.value })}
                placeholder="Issue"
                className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
              />
              <div className="flex gap-2">
                <input
                  type="text"
                  value={form.pages}
                  onChange={(e) => setForm({ ...form, pages: e.target.value })}
                  placeholder="Pages (e.g. 12-28)"
                  className="h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 flex-1"
                />
                <select
                  value={form.indexedIn}
                  onChange={(e) => setForm({ ...form, indexedIn: e.target.value })}
                  className="h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
                >
                  <option value="Scopus">Scopus</option>
                  <option value="WoS">WoS</option>
                  <option value="PubMed">PubMed</option>
                  <option value="IEEE">IEEE</option>
                  <option value="ARCIF">ARCIF</option>
                </select>
              </div>
            </div>
            <div className="flex justify-end">
              <button type="submit" className="h-8 px-4 rounded bg-slate-900 dark:bg-blue-600 text-white font-medium">
                Add &amp; Cite in Text
              </button>
            </div>
          </form>

          {/* Active Document Citations */}
          <div className="space-y-2">
            <div className="font-semibold text-slate-700 dark:text-slate-200">
              Citations in This Document ({citations.length})
            </div>
            {citations.length === 0 ? (
              <p className="text-slate-400 py-2">No citations attached yet. Add manually above, import from your Research Library below, or generate via Academic AI Agents.</p>
            ) : (
              <div className="space-y-1.5">
                {citations.map((c, idx) => (
                  <div key={c.id} className="p-2.5 rounded border border-slate-200 dark:border-slate-800 flex items-start justify-between gap-3">
                    <div className="min-w-0">
                      <div className="font-medium text-slate-900 dark:text-slate-100">
                        [{idx + 1}] {c.authors} ({c.year}). {c.title}
                      </div>
                      <div className="text-[11px] text-slate-500">
                        <em>{c.source}</em>
                        {c.volume ? `, Vol. ${c.volume}` : ''}
                        {c.issue ? `(${c.issue})` : ''}
                        {c.pages ? `, pp. ${c.pages}` : ''}
                        {c.doi ? ` · DOI: ${c.doi}` : ''}
                        {c.indexedIn ? ` · ${c.indexedIn}` : ''}
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <button
                        type="button"
                        onClick={() =>
                          onInsertInline(
                            citationStyle === 'IEEE' || citationStyle === 'Vancouver'
                              ? ` [${idx + 1}]`
                              : ` (${c.authors.split(/[,&]/)[0].trim()}, ${c.year})`
                          )
                        }
                        className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
                      >
                        Cite Inline
                      </button>
                      <button
                        type="button"
                        onClick={() => onChangeCitations(citations.filter((x) => x.id !== c.id))}
                        className="p-1 text-slate-400 hover:text-red-600"
                        title="Remove"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Workspace Research Library Quick Import */}
          <div className="space-y-2 pt-2 border-t border-slate-200 dark:border-slate-800">
            <div className="font-semibold text-slate-700 dark:text-slate-200 flex items-center gap-1.5">
              <Library className="w-3.5 h-3.5 text-emerald-600" />
              Workspace Research Reference Library ({loadingLib ? 'Loading...' : libraryRefs.length})
            </div>
            {libraryRefs.length > 0 && (
              <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                {libraryRefs.map((ref) => {
                  const already = citations.some((c) => c.title.toLowerCase() === ref.title.toLowerCase());
                  return (
                    <div key={ref.id} className="p-2 rounded border border-slate-200 dark:border-slate-800 flex items-center justify-between gap-2">
                      <div className="min-w-0">
                        <div className="font-medium truncate">{ref.title}</div>
                        <div className="text-[11px] text-slate-500 truncate">{ref.authors} ({ref.year}) · {ref.journal}</div>
                      </div>
                      <button
                        type="button"
                        disabled={already}
                        onClick={() => importFromWorkspaceRef(ref)}
                        className={`px-2 py-1 rounded shrink-0 flex items-center gap-1 ${
                          already
                            ? 'bg-emerald-50 text-emerald-700 dark:bg-emerald-950/40 dark:text-emerald-300'
                            : 'bg-slate-900 dark:bg-blue-600 text-white'
                        }`}
                      >
                        {already ? <CheckCircle2 className="w-3 h-3" /> : <Plus className="w-3 h-3" />}
                        {already ? 'Added' : 'Import'}
                      </button>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

interface CoverAndBlocksModalProps {
  open: boolean;
  onClose: () => void;
  direction: 'ltr' | 'rtl';
  onInsertHtml: (html: string) => void;
}

export const CoverAndBlocksModal: React.FC<CoverAndBlocksModalProps> = ({
  open,
  onClose,
  direction,
  onInsertHtml,
}) => {
  if (!open) return null;
  const isRtl = direction === 'rtl';

  const blocks = [
    {
      title: isRtl ? 'صفحة غلاف بحث علمي محكم (Q1 Cover Page)' : 'Indexed Peer-Reviewed Manuscript Cover Page',
      desc: isRtl ? 'عنوان، المؤلفون، الانتماء المؤسسي، ORCID، والملخص الهيكلي + فاصل صفحة' : 'Title, Affiliations, Corresponding Author, Structured Abstract & Page Break',
      html: isRtl
        ? `<div class="callout-box" style="padding:28px;border:1px solid #cbd5e1;background:#f8fafc;text-align:center;margin-bottom:24px;"><p style="text-transform:uppercase;letter-spacing:1.5px;color:#1e3a8a;font-size:12px;"><strong>مخطوطة علمية محكمة — قيد التقديم</strong></p><h1>عنوان البحث العلمي الرئيسي باللغة العربية / الإنجليزية</h1><p><strong>الباحث الأول¹*، الباحث الثاني²</strong></p><p style="font-size:13px;color:#475569;">¹ قسم العلوم الاقتصادية / الهندسية، الجامعة | ² مخبر البحث العلمي | ORCID: 0000-0000-0000-0000</p><hr/><p style="text-align:start;"><strong>الملخص الهيكلي:</strong> الهدف — المنهجية — النتائج الرئيسية — القيمة العلمية المضافة.</p><p style="text-align:start;"><strong>الكلمات المفتاحية:</strong> كلمة مفتاحية 1؛ كلمة مفتاحية 2؛ كلمة مفتاحية 3؛ كلمة مفتاحية 4؛ كلمة مفتاحية 5.</p></div><hr data-page-break="true" style="border:none;border-top:2px dashed #94a3b8;margin:24px 0;" /><p></p>`
        : `<div class="callout-box" style="padding:28px;border:1px solid #cbd5e1;background:#f8fafc;text-align:center;margin-bottom:24px;"><p style="text-transform:uppercase;letter-spacing:1.5px;color:#1e3a8a;font-size:12px;"><strong>ORIGINAL RESEARCH MANUSCRIPT</strong></p><h1>Full Informative Title of the Peer-Reviewed Study</h1><p><strong>First Author¹*, Second Author²</strong></p><p style="font-size:13px;color:#475569;">¹ Faculty / Research Laboratory, University | ORCID: 0000-0000-0000-0000 | *Corresponding Author</p><hr/><p style="text-align:start;"><strong>Structured Abstract:</strong> <em>Purpose:</em> ... <em>Design/Methodology:</em> ... <em>Findings:</em> ... <em>Originality/Value:</em> ...</p><p style="text-align:start;"><strong>Keywords:</strong> Keyword 1; Keyword 2; Keyword 3; Keyword 4; Keyword 5</p></div><hr data-page-break="true" style="border:none;border-top:2px dashed #94a3b8;margin:24px 0;" /><p></p>`,
    },
    {
      title: isRtl ? 'صفحة غلاف مقرر جامعي معتمد (LMD Syllabus)' : 'Accredited University Syllabus Cover (LMD / ABET)',
      desc: isRtl ? 'بطاقة تعريف المقرر، المعامل، الأرصدة، الساعات، والمتطلبات القبلية' : 'Course code, ECTS credits, instructor metadata, CLOs & prerequisite grid',
      html: `<div class="callout-box" style="padding:22px;border:2px solid #1e3a8a;background:#f8fafc;margin-bottom:20px;"><h2>${isRtl ? 'بطاقة تعريف المقرر الدراسي الجامعي (Course Syllabus)' : 'Accredited University Course Descriptor'}</h2><table><tbody><tr><th>${isRtl ? 'اسم المقرر والرمز' : 'Course Title & Code'}</th><td>[Course Name — CODE-501]</td><th>${isRtl ? 'الرصيد والمعامل' : 'Credits / ECTS'}</th><td>6 ECTS · Coef 3</td></tr><tr><th>${isRtl ? 'المستوى والتخصص' : 'Level & Program'}</th><td>Master / Graduate</td><th>${isRtl ? 'الحجم الساعي' : 'Weekly Hours'}</th><td>1.5h Lecture + 1.5h TD/Lab</td></tr><tr><th>${isRtl ? 'أستاذ المقرر' : 'Instructor'}</th><td>Prof. [Name]</td><th>${isRtl ? 'اللغة' : 'Language'}</th><td>${isRtl ? 'العربية / الإنجليزية' : 'English'}</td></tr></tbody></table></div><p></p>`,
    },
    {
      title: isRtl ? 'صندوق تعريف / نظرية / تنبيه علمي (Callout Box)' : 'Formal Theorem / Definition / Methodology Callout Box',
      desc: isRtl ? 'صندوق مميز بإطار جانبي للفرضيات أو القوانين أو الملاحظات المنهجية' : 'Highlighted academic callout for hypotheses, theorems, or methodology notes',
      html: `<div class="callout-box" style="padding:14px 18px;border-inline-start:4px solid #1e3a8a;background:#f1f5f9;margin:14px 0;"><strong>${isRtl ? 'الفرضية / التعريف العلمي (Hypothesis / Definition):' : 'Proposition / Formal Definition:'}</strong><br/>${isRtl ? 'اكتب نص الفرضية العلمية أو المعادلة القياسية هنا...' : 'State formal proposition, econometric specification, or theoretical theorem here...'}</div><p></p>`,
    },
    {
      title: isRtl ? 'جدول مصفوفة الدراسات السابقة (Literature Matrix)' : 'Comparative Literature Review Matrix Table',
      desc: isRtl ? 'جدول جاهز لمقارنة الباحثين، السنة، العينة، المنهجية، وأبرز النتائج' : 'Pre-formatted table: Author/Year, Country/Sample, Methodology, Key Findings',
      html: `<table><thead><tr><th>${isRtl ? 'الدراسة (السنة)' : 'Study (Year)'}</th><th>${isRtl ? 'العينة / الفترة' : 'Sample / Context'}</th><th>${isRtl ? 'المنهجية' : 'Methodology'}</th><th>${isRtl ? 'النتائج الرئيسية' : 'Principal Findings'}</th></tr></thead><tbody><tr><td>Author A (2024)</td><td>N = 120, 2015–2023</td><td>Panel GMM</td><td>Significant positive effect (p &lt; 0.01)</td></tr><tr><td>Author B (2025)</td><td>Cross-section</td><td>SEM / PLS</td><td>Mediation pathway confirmed</td></tr></tbody></table><p></p>`,
    },
    {
      title: isRtl ? 'تصريحات أخلاقيات النشر وتضارب المصالح (Scopus/COPE)' : 'Journal Ethics, CRediT & Conflict of Interest Declarations',
      desc: isRtl ? 'الفقرات الإلزامية في مجلات Elsevier وSpringer وPubMed' : 'Mandatory COPE, CRediT authorship, funding, and data availability block',
      html: `<h2>Declarations</h2><ul><li><strong>Author Contributions (CRediT):</strong> Conceptualization, Methodology, Formal Analysis, Writing – Original Draft, Review &amp; Editing.</li><li><strong>Conflict of Interest:</strong> The authors declare no competing financial or personal interests.</li><li><strong>Funding Statement:</strong> Specify grant code or state "This research received no external funding."</li><li><strong>Data Availability &amp; Ethics:</strong> Specify repository link or IRB approval protocol ID.</li></ul><p></p>`,
    },
  ];

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/50 flex items-center justify-center p-4">
      <div className="w-full max-w-2xl rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
          <div className="flex items-center gap-2 text-sm font-semibold">
            <Sparkles className="w-4 h-4 text-blue-600" />
            <span>Building Blocks, Cover Pages &amp; Scholarly Tables</span>
          </div>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="p-4 grid grid-cols-1 gap-2.5 max-h-[75vh] overflow-y-auto">
          {blocks.map((b) => (
            <div key={b.title} className="p-3 rounded-md border border-slate-200 dark:border-slate-800 hover:border-blue-400 flex items-center justify-between gap-3">
              <div>
                <div className="font-semibold text-slate-900 dark:text-slate-100">{b.title}</div>
                <div className="text-[11px] text-slate-500 mt-0.5">{b.desc}</div>
              </div>
              <button
                type="button"
                onClick={() => {
                  onInsertHtml(b.html);
                  onClose();
                }}
                className="px-3 py-1.5 rounded bg-blue-600 text-white font-medium shrink-0"
              >
                Insert
              </button>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};
