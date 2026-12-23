import { GoogleGenAI } from '@google/genai';
import { logAiUsage } from './db.ts';
import { runWithFreeModelFallback, type AiTaskKey } from './aiModelRegistry.ts';

export interface IndexedDatabaseProfile {
  id: string;
  name: string;
  arabicName: string;
  indexingTier: string;
  standards: string[];
  recommendedCitationStyle: 'APA' | 'IEEE' | 'Vancouver' | 'Chicago' | 'Harvard' | 'Springer';
  wordTargetRange: string;
  abstractStructure: string;
  description: string;
}

export type AcademicAgentCategory = 'Scientific Articles' | 'Courses & Textbooks' | 'Compliance & Review';

export interface AcademicWriterAgentDef {
  id: string;
  name: string;
  arabicName: string;
  category: AcademicAgentCategory;
  badge: string;
  description: string;
  arabicDescription: string;
  outputProduct: string;
  defaultStructure: string[];
  samplePrompt: string;
}

export interface AcademicWriterRunResult {
  agentId: string;
  agentName: string;
  databaseId: string;
  databaseName: string;
  title: string;
  summary: string;
  direction: 'ltr' | 'rtl';
  html: string;
  keywords: string[];
  complianceChecklist: Array<{
    rule: string;
    status: 'met' | 'template_placeholder' | 'requires_author_input';
    note: string;
  }>;
  citations: Array<{
    key: string;
    authors: string;
    title: string;
    year: string;
    source: string;
    doi?: string;
    indexedIn?: string;
  }>;
  warnings: string[];
  agentSteps: string[];
  modelUsed: string;
  generatedAt: string;
}

export interface AcademicAuditResult {
  databaseId: string;
  databaseName: string;
  overallScore: number;
  imradScore: number;
  methodologyScore: number;
  abstractScore: number;
  citationScore: number;
  verdict: 'Ready for Submission' | 'Minor Revision' | 'Major Revision' | 'High Desk-Reject Risk';
  summary: string;
  strengths: string[];
  findings: Array<{
    severity: 'critical' | 'major' | 'minor';
    section: string;
    issue: string;
    recommendation: string;
    fixPrompt: string;
  }>;
  modelUsed: string;
  auditedAt: string;
}

export const INDEXED_DATABASES: IndexedDatabaseProfile[] = [
  {
    id: 'scopus',
    name: 'Scopus (Elsevier Q1–Q4)',
    arabicName: 'سكوبس العالمية (Scopus Q1–Q4)',
    indexingTier: 'International Peer-Reviewed',
    standards: ['IMRAD Architecture', 'Structured Abstract (200-250w)', '5-6 Author Keywords', 'JEL/Subject Codes', 'Explicit Research Gap', 'CRediT & COI Declarations'],
    recommendedCitationStyle: 'APA',
    wordTargetRange: '4,500 – 8,000 words',
    abstractStructure: 'Purpose, Design/Methodology, Findings, Originality/Value',
    description: 'Strict IMRAD peer-reviewed structure with explicit research gap, methodology replicability, and Scopus author disclosures.',
  },
  {
    id: 'wos',
    name: 'Web of Science / Clarivate (SCIE / SSCI)',
    arabicName: 'ويب أوف ساينس (Clarivate SCIE/SSCI)',
    indexingTier: 'Impact Factor Core Collection',
    standards: ['High Novelty & Hypothesis Testing', 'Empirical Robustness Checks', 'Theoretical Contribution', 'Strict Literature Positioning', 'Ethical Clearance & Data Availability'],
    recommendedCitationStyle: 'APA',
    wordTargetRange: '5,000 – 9,000 words',
    abstractStructure: 'Background, Hypothesis, Empirical Strategy, Main Results, Theoretical Contribution',
    description: 'Calibrated for Clarivate Core Collection journals emphasizing clear falsifiable hypotheses and robustness diagnostics.',
  },
  {
    id: 'pubmed',
    name: 'PubMed / MEDLINE (ICMJE / PRISMA / CONSORT)',
    arabicName: 'باب ميد الطبية والصحية (PubMed / MEDLINE)',
    indexingTier: 'Biomedical & Life Sciences',
    standards: ['ICMJE Compliance', 'Structured Medical Abstract', 'MeSH Keywords', 'PRISMA / CONSORT Checklist', 'IRB / Ethics Statement', 'Sample Power & P-value Reporting'],
    recommendedCitationStyle: 'Vancouver',
    wordTargetRange: '3,500 – 6,000 words',
    abstractStructure: 'Background, Methods, Results, Conclusions (with Trial/Protocol ID placeholder)',
    description: 'Follows ICMJE, PRISMA 2020, and MeSH indexing conventions for biomedical, clinical, and public-health manuscripts.',
  },
  {
    id: 'ieee',
    name: 'IEEE Xplore (Transactions & Conferences)',
    arabicName: 'آي تربل إي للهندسة والحوسبة (IEEE Xplore)',
    indexingTier: 'Engineering, AI & Computer Science',
    standards: ['Two-Column Style Ready', 'IEEE Index Terms', 'Mathematical Problem Formulation', 'Algorithm / Architecture Specification', 'Ablation & Complexity Analysis', 'Bracketed [1] References'],
    recommendedCitationStyle: 'IEEE',
    wordTargetRange: '4,000 – 8,000 words',
    abstractStructure: 'Concise 150-250 word single paragraph with Index Terms',
    description: 'Structured for IEEE Transactions and conferences with formal notation, system architecture, and benchmark tables.',
  },
  {
    id: 'springer',
    name: 'Springer Nature / LNCS / Book Chapters',
    arabicName: 'سبرينغر نيتشر والكتب المحكمة (Springer Nature)',
    indexingTier: 'Monographs, Proceedings & Journals',
    standards: [' Springer Abstract & Keywords', 'Clear Theorems / Lemmas / Definitions', 'Cross-Referenced Figures & Tables', 'Springer Ethics & Funding Declarations'],
    recommendedCitationStyle: 'Springer',
    wordTargetRange: '4,000 – 7,500 words',
    abstractStructure: 'Concise 150-250 word summary + 4-6 Keywords',
    description: 'Tailored to Springer Nature journals, Lecture Notes series (LNCS), and edited peer-reviewed monographs.',
  },
  {
    id: 'doaj',
    name: 'DOAJ / Open Access Peer-Reviewed',
    arabicName: 'دليل الدوريات مفتوحة الوصول (DOAJ)',
    indexingTier: 'Open Science & COPE Standards',
    standards: ['COPE Publication Ethics', 'Open Data & Reproducibility Note', 'CC-BY Licensing Metadata', 'Clear Conflict of Interest'],
    recommendedCitationStyle: 'APA',
    wordTargetRange: '3,500 – 7,000 words',
    abstractStructure: 'Structured Objectives, Methods, Results, Implications',
    description: 'Open-access scholarly compliance aligned with COPE principles, reproducible workflows, and transparent metadata.',
  },
  {
    id: 'bologna_lmd',
    name: 'LMD / Bologna / AACSB / ABET Curriculum Standard',
    arabicName: 'معايير المقررات الجامعية (LMD / Bologna / ABET)',
    indexingTier: 'Accredited Higher Education',
    standards: ['ECTS / Credit Mapping', 'Bloom Taxonomy Learning Outcomes', 'Weekly Lecture + TD/TP Breakdown', 'Assessment Matrix & Rubrics', 'Accredited Core Textbook Mapping'],
    recommendedCitationStyle: 'APA',
    wordTargetRange: '2,000 – 5,500 words',
    abstractStructure: 'Course Overview, Prerequisites, Learning Outcomes, Assessment Policy',
    description: 'Formats university courses, syllabi, and academic handbooks to LMD, Bologna Process, AACSB, and ABET quality assurance.',
  },
  {
    id: 'arcif',
    name: 'ARCIF / ASJP / Regional Arab Indexed Journals',
    arabicName: 'معامل التأثير العربي والمجلات المحكمة (ARCIF / ASJP)',
    indexingTier: 'Arab & Bilingual Indexed Research',
    standards: ['Bilingual Title & Abstract (AR/EN)', 'Strict Arabic Academic Style', 'Research Problem & Hypotheses', 'Methodology & Sample Frame', 'APA Arabic/Foreign Reference Split'],
    recommendedCitationStyle: 'APA',
    wordTargetRange: '3,500 – 7,000 words',
    abstractStructure: 'ملخص عربي + Abstract بالإنجليزية + الكلمات المفتاحية',
    description: 'Designed for ARCIF, ASJP, and Arab-world peer-reviewed university journals requiring bilingual abstracts and strict methodological rigor.',
  },
];

export const ACADEMIC_WRITER_AGENTS: AcademicWriterAgentDef[] = [
  {
    id: 'imrad-article',
    name: 'IMRAD Peer-Reviewed Article Agent',
    arabicName: 'وكيل كتابة المقال العلمي المحكم (IMRAD)',
    category: 'Scientific Articles',
    badge: 'Scopus / WoS',
    description: 'Produces a full Q1/Q2 journal manuscript following IMRAD with structured abstract, literature matrix, empirical methodology, results tables, and ethics statements.',
    arabicDescription: 'ينشئ مقالاً علمياً محكماً متكاملاً وفق بنية IMRAD مع ملخص هيكلي، إشكالية البحث، المنهجية، جداول النتائج، والمناقشة.',
    outputProduct: 'Full Indexed Manuscript',
    defaultStructure: ['Title Page & Metadata', 'Structured Abstract & Keywords', 'Introduction & Gap', 'Literature Review Matrix', 'Methodology', 'Results & Tables', 'Discussion & Declarations'],
    samplePrompt: 'أثر التحول الرقمي والتمويل الأخضر على النمو الاقتصادي المستدام في الاقتصادات الناشئة: دراسة قياسية مقارنة',
  },
  {
    id: 'prisma-review',
    name: 'PRISMA 2020 Systematic Review Agent',
    arabicName: 'وكيل المراجعة المنهجية والتحليل البعدي (PRISMA)',
    category: 'Scientific Articles',
    badge: 'PRISMA 2020',
    description: 'Builds a PRISMA 2020 compliant systematic review protocol & manuscript with PICO/SPIDER framing, Scopus/WoS/PubMed search queries, screening table, and synthesis matrix.',
    arabicDescription: 'يصمم دراسة مراجعة منهجية متوافقة مع معيار PRISMA 2020 شاملة معادلات البحث في Scopus وWoS ومعايير الإدراج والاستبعاد.',
    outputProduct: 'Systematic Review Paper',
    defaultStructure: ['PRISMA Abstract', 'PICO Protocol', 'Search Strategy & Boolean Strings', 'Inclusion/Exclusion Criteria Table', 'Synthesis & Risk of Bias Framework'],
    samplePrompt: 'Systematic review of explainable AI in clinical diagnostic imaging workflows (2020–2026)',
  },
  {
    id: 'course-syllabus',
    name: 'University Course & Syllabus Architect',
    arabicName: 'وكيل بناء المقررات والمناهج الجامعية (LMD / ABET)',
    category: 'Courses & Textbooks',
    badge: 'LMD / Bologna',
    description: 'Creates an accredited semester course package: ECTS descriptor, Bloom Taxonomy Learning Outcomes, 14-week syllabus table, lab/TD guide, and grading rubric.',
    arabicDescription: 'يُعدّ بطاقة مقرر جامعي متكاملة (Syllabus): الأهداف التعليمية وفق تصنيف بلوم، برنامج 14 أسبوعاً، الأعمال الموجهة، وشبكة التقييم.',
    outputProduct: 'Accredited Course Syllabus',
    defaultStructure: ['Course Descriptor & Credits', 'CLOs & Bloom Alignment Matrix', '14-Week Lecture & Lab Plan', 'Assessment & Grading Rubric', 'Core & Supplementary Readings'],
    samplePrompt: 'مقرر دراسي جامعي متقدم في الاقتصاد القياسي التطبيقي وتحليل سلاسل البيانات الزمنية (ماستر 1 - 14 أسبوعاً)',
  },
  {
    id: 'textbook-chapter',
    name: 'Academic Monograph & Textbook Chapter Agent',
    arabicName: 'وكيل تأليف فصول الكتب والمطبوعات العلمية',
    category: 'Courses & Textbooks',
    badge: 'Springer / Univ Press',
    description: 'Authors a rigorous academic textbook chapter or monograph section with learning objectives, formal definitions/theorems, worked examples, case studies, and end-of-chapter problems.',
    arabicDescription: 'يؤلف فصلاً أكاديمياً لكتاب أو مطبوعة جامعية محكمة يتضمن المفاهيم الرسمية، البراهين، الأمثلة التطبيقية، وتمارين نهاية الفصل.',
    outputProduct: 'Textbook Chapter',
    defaultStructure: ['Learning Objectives', 'Core Theoretical Exposition', 'Formal Definitions & Theorems Box', 'Worked Numerical Case Study', 'Review Questions & Exercises'],
    samplePrompt: 'Chapter 4: Panel Data Econometrics — Fixed Effects, Random Effects, and Hausman Specification Tests with Applied Exercises',
  },
  {
    id: 'research-protocol',
    name: 'Empirical Study & IRB Protocol Agent',
    arabicName: 'وكيل تصميم بروتوكول البحث والدراسات الميدانية',
    category: 'Scientific Articles',
    badge: 'Methodology',
    description: 'Designs a rigorous methodological study plan: hypotheses, econometric/statistical equations, sampling power strategy, validity/reliability metrics, and IRB ethics declaration.',
    arabicDescription: 'يصمم البروتوكول المنهجي للدراسة: الفرضيات، النموذج الإحصائي أو القياسي، استراتيجية العينة، اختبارات الصدق والثبات، وأخلاقيات البحث.',
    outputProduct: 'Research Design Protocol',
    defaultStructure: ['Research Questions & Hypotheses', 'Model Specification & Variables Table', 'Sampling & Data Collection', 'Robustness & Diagnostics Plan', 'Ethics & Data Governance'],
    samplePrompt: 'تصميم دراسة ميدانية ومنهجية استبيان محكم لقياس جاهزية المؤسسات الصغيرة والمتوسطة لتبني الحوسبة السحابية',
  },
  {
    id: 'policy-brief',
    name: 'Indexed Policy Brief & Technical Working Paper',
    arabicName: 'وكيل الأوراق السياساتية والتقارير الفنية الدولية',
    category: 'Scientific Articles',
    badge: 'OECD / WB Style',
    description: 'Creates an evidence-based policy working paper aligned with OECD, UNDP, and World Bank analytical briefs with executive recommendations and impact matrix.',
    arabicDescription: 'ينتج ورقة عمل علمية وتوصيات سياسات عامة وفق معايير منظمة التعاون الاقتصادي والبنك الدولي مع مصفوفة أثر وتوصيات.',
    outputProduct: 'Policy Working Paper',
    defaultStructure: ['Executive Summary & Key Takeaways', 'Diagnostic Evidence', 'Empirical Policy Options Matrix', 'Implementation Roadmap & KPIs'],
    samplePrompt: 'National policy brief on decarbonizing industrial logistics corridors through smart rail and port digitalization',
  },
  {
    id: 'structured-abstract',
    name: 'Structured Abstract + JEL/MeSH Keywords Agent',
    arabicName: 'وكيل الملخص الهيكلي والكلمات المفتاحية المفهرسة',
    category: 'Compliance & Review',
    badge: 'Indexing Boost',
    description: 'Transforms the open manuscript or topic into a Scopus/PubMed/ARCIF bilingual structured abstract, high-impact title alternatives, and indexed JEL/MeSH/IEEE keywords.',
    arabicDescription: 'يحول البحث إلى ملخص هيكلي محكم (الهدف، المنهجية، النتائج، الأصالة) مع كلمات مفتاحية مصنفة وفق JEL أو MeSH أو IEEE وتصنيف ثنائي اللغة.',
    outputProduct: 'Title & Abstract Package',
    defaultStructure: ['3 Optimized Academic Titles', 'Structured Abstract (EN)', 'الملخص الهيكلي (AR)', 'Indexed Keywords & Subject Codes'],
    samplePrompt: 'Generate a bilingual Arabic/English Scopus structured abstract and JEL classification codes from the current manuscript.',
  },
  {
    id: 'literature-synthesis',
    name: 'Literature Synthesis Matrix & Citation Agent',
    arabicName: 'وكيل مصفوفة الدراسات السابقة والتوثيق العلمي',
    category: 'Compliance & Review',
    badge: 'APA / IEEE / RIS',
    description: 'Synthesizes workspace references and notes into a critical thematic review, comparative literature table, and clean bibliography templates.',
    arabicDescription: 'يدمج الدراسات السابقة في مراجعة نقدية مقارنة مع جدول مقارنة للمنهجيات والنتائج وتجهيز قائمة المراجع القابلة للتصدير.',
    outputProduct: 'Literature Matrix',
    defaultStructure: ['Thematic Synthesis Narrative', 'Comparative Literature Table', 'Identified Empirical Gaps', 'Structured Reference Templates'],
    samplePrompt: 'Synthesize prior empirical studies in my workspace library into a critical comparative literature review table.',
  },
  {
    id: 'grant-proposal',
    name: 'Research Grant & Funding Proposal Agent',
    arabicName: 'وكيل مشاريع البحث والمنح الدولية (Horizon / PRFU)',
    category: 'Courses & Textbooks',
    badge: 'Horizon / NSF',
    description: 'Drafts a competitive international research grant proposal with Excellence, Impact, Work Packages (WP1–WP4) Gantt table, KPIs, and budget justification.',
    arabicDescription: 'يصيغ مقترح مشروع بحث ممول وفق معايير Horizon Europe وPRFU شاملة حزم العمل والجدول الزمني ومؤشرات الأداء.',
    outputProduct: 'Research Grant Dossier',
    defaultStructure: ['Scientific Excellence & State of Art', 'Work Packages Table', 'Expected Impact & Dissemination', 'Risk Mitigation & Budget Justification'],
    samplePrompt: 'مشروع بحث علمي حول تطوير أنظمة ري ذكية مدعومة بالاستشعار عن بعد لتعزيز الأمن المائي في المناطق شبه الجافة',
  },
  {
    id: 'thesis-architect',
    name: 'PhD / Master Thesis Chapter Architect',
    arabicName: 'وكيل هندسة فصول رسائل الدكتوراه والماستر',
    category: 'Courses & Textbooks',
    badge: 'PhD / Master',
    description: 'Builds deep dissertation chapters with problematization, conceptual framework, theoretical grounding, and alignment to university defense standards.',
    arabicDescription: 'يهندس فصول أطروحات الدكتوراه ورسائل الماستر بأسلوب أكاديمي رصين مع الإشكالية والإطار المفاهيمي والفرضيات.',
    outputProduct: 'Dissertation Chapter',
    defaultStructure: ['Chapter Introduction', 'Epistemological & Theoretical Anchor', 'Conceptual Model & Propositions', 'Chapter Synthesis & Transition'],
    samplePrompt: 'الفصل الأول من أطروحة دكتوراه: الإطار النظري والمفاهيمي لحوكمة البيانات والذكاء الاصطناعي في القطاع المالي',
  },
  {
    id: 'scientific-product',
    name: 'Lab Technical Whitepaper & Patent Disclosure Agent',
    arabicName: 'وكيل المنتجات العلمية وبراءات الاختراع والتقارير المخبرية',
    category: 'Courses & Textbooks',
    badge: 'R&D / Patent',
    description: 'Produces structured scientific product documentation, experimental validation reports, TRL readiness briefs, and technical invention disclosures.',
    arabicDescription: 'ينتج وثائق المنتجات العلمية والنماذج المخبرية ومذكرات الإفصاح التقني وبراءات الاختراع وفق مستويات الجاهزية TRL.',
    outputProduct: 'Scientific Product Spec',
    defaultStructure: ['Technical Abstract & Innovation Claim', 'Prior Art Comparison', 'Architecture & Experimental Validation', 'TRL Readiness & Deployment Plan'],
    samplePrompt: 'توثيق منتج علمي وتقني: منصة استشعار ذكية لمراقبة جودة المياه الجوفية باستخدام إنترنت الأشياء والتعلم الآلي',
  },
  {
    id: 'bilingual-localization',
    name: 'Scholarly Localization & Academic Polish Agent',
    arabicName: 'وكيل التعريب والترجمة الأكاديمية والتحرير المحكم',
    category: 'Compliance & Review',
    badge: 'AR ↔ EN ↔ FR',
    description: 'Rewrites or translates manuscripts between Arabic, English, and French preserving discipline-specific terminology, passive/active scientific register, and RTL integrity.',
    arabicDescription: 'يعيد صياغة وترجمة الأبحاث بين العربية والإنجليزية والفرنسية مع الحفاظ الدقيق على المصطلحات العلمية والأسلوب الأكاديمي المحكم.',
    outputProduct: 'Refined Manuscript Section',
    defaultStructure: ['Terminology-Preserved Academic Prose', 'Tone & Precision Enhancement', 'Terminology Glossary Note'],
    samplePrompt: 'أعد صياغة النص العلمي المرفق بلغة أكاديمية رصينة قابلة للنشر في مجلات Q1 مع تدقيق المصطلحات العلمية.',
  },
];

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error('GEMINI_API_KEY is not configured in server environment secrets.');
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

function extractJsonObject(raw: string): Record<string, unknown> {
  const fenced = raw.match(/```(?:json)?\s*([\s\S]*?)```/i);
  const candidate = fenced ? fenced[1].trim() : raw.trim();
  const objMatch = candidate.match(/\{[\s\S]*\}/);
  if (!objMatch) {
    throw new Error('Model response did not contain valid JSON.');
  }
  return JSON.parse(objMatch[0]) as Record<string, unknown>;
}

function detectRtl(text: string): boolean {
  return /[\u0600-\u06FF]/.test(text);
}

function buildOfflineAcademicDraft(params: {
  agent: AcademicWriterAgentDef;
  db: IndexedDatabaseProfile;
  topic: string;
  language: string;
  discipline: string;
  citationStyle: string;
}): AcademicWriterRunResult {
  const isRtl = params.language === 'Arabic' || (params.language === 'Auto' && detectRtl(params.topic));
  const title = params.topic.trim() || `${params.agent.name} — ${params.db.name}`;
  const html = isRtl
    ? `<h1>${title}</h1>
<p><strong>معيار الفهرسة المستهدف:</strong> ${params.db.name} &nbsp;|&nbsp; <strong>التخصص:</strong> ${params.discipline || 'الدراسات الأكاديمية'} &nbsp;|&nbsp; <strong>نمط التوثيق:</strong> ${params.citationStyle}</p>
<div class="callout-box" style="padding:12px 16px;border-inline-start:4px solid #1e3a8a;background:#f8fafc;margin:14px 0;">
  <strong>الملخص الهيكلي (Structured Abstract):</strong><br/>
  <strong>الهدف:</strong> معالجة موضوع "${title}" وفق متطلبات النشر المحكم في ${params.db.arabicName}.<br/>
  <strong>المنهجية:</strong> اعتماد إطار تحليلي/تجريبي قابل للتكرار وفق بنية (${params.agent.defaultStructure.join(' ← ')}).<br/>
  <strong>النتائج المتوقعة:</strong> تقديم دلالات علمية وعملية قابلة للقياس.<br/>
  <strong>الأصالة والقيمة العلمية:</strong> سد فجوة بحثية موثقة في الأدبيات العالمية.
</div>
<p><strong>الكلمات المفتاحية:</strong> البحث المحكم؛ ${params.discipline || 'العلوم التطبيقية'}؛ المنهجية العلمية؛ ${params.db.id.toUpperCase()}.</p>
${params.agent.defaultStructure
  .map(
    (sec, idx) =>
      `<h2>${idx + 1}. ${sec}</h2><p>[أدخل البيانات التجريبية، أو الجداول الإحصائية، أو التحليل التفصيلي الخاص بقسم "${sec}" هنا — استخدم وكيل التدقيق لضمان جاهزية المخطوطة للتحكيم.]</p>`
  )
  .join('\n')}
<h2>جدول مصفوفة المعايير والتوثيق (${params.db.id.toUpperCase()})</h2>
<table><thead><tr><th>المعيار</th><th>الحالة</th><th>ملاحظة الباحث</th></tr></thead><tbody>
${params.db.standards.map((s) => `<tr><td>${s}</td><td>قيد الإعداد</td><td>يُستكمل قبل الإرسال للمجلة</td></tr>`).join('')}
</tbody></table>`
    : `<h1>${title}</h1>
<p><strong>Target Indexing Standard:</strong> ${params.db.name} &nbsp;|&nbsp; <strong>Discipline:</strong> ${params.discipline || 'Interdisciplinary Research'} &nbsp;|&nbsp; <strong>Citation Style:</strong> ${params.citationStyle}</p>
<div class="callout-box" style="padding:12px 16px;border-inline-start:4px solid #1e3a8a;background:#f8fafc;margin:14px 0;">
  <strong>Structured Abstract (${params.db.abstractStructure}):</strong><br/>
  <strong>Purpose:</strong> Address "${title}" in alignment with peer-review expectations for ${params.db.name}.<br/>
  <strong>Methodology:</strong> Structured protocol covering ${params.agent.defaultStructure.join(', ')}.<br/>
  <strong>Originality/Value:</strong> Establishes a verifiable scholarly template ready for empirical dataset integration.
</div>
<p><strong>Keywords:</strong> Peer-Reviewed Research; ${params.discipline || 'Methodology'}; ${params.db.name}.</p>
${params.agent.defaultStructure
  .map(
    (sec, idx) =>
      `<h2>${idx + 1}. ${sec}</h2><p>[Insert verified empirical metrics, statistical tables, or theoretical analysis for "${sec}". Run Reviewer #2 Audit prior to journal submission.]</p>`
  )
  .join('\n')}
<h2>Compliance Matrix (${params.db.name})</h2>
<table><thead><tr><th>Indexing Requirement</th><th>Status</th><th>Author Action</th></tr></thead><tbody>
${params.db.standards.map((s) => `<tr><td>${s}</td><td>Template Ready</td><td>Populate with verified study data</td></tr>`).join('')}
</tbody></table>`;

  return {
    agentId: params.agent.id,
    agentName: params.agent.name,
    databaseId: params.db.id,
    databaseName: params.db.name,
    title,
    summary: `Offline structured ${params.agent.outputProduct} blueprint tailored to ${params.db.name}.`,
    direction: isRtl ? 'rtl' : 'ltr',
    html,
    keywords: ['Peer-Reviewed Research', params.discipline || 'Academic Study', params.db.id.toUpperCase()],
    complianceChecklist: params.db.standards.map((rule) => ({
      rule,
      status: 'template_placeholder',
      note: 'Included as structured manuscript section; supply verified study data before submission.',
    })),
    citations: [],
    warnings: [
      'Generated in offline scaffold mode because Gemini API is unavailable or offline mode was requested. Replace placeholders with your actual empirical results and verified DOIs.',
    ],
    agentSteps: [
      `Selected ${params.agent.name}`,
      `Applied ${params.db.name} structural rubric`,
      'Built compliant HTML manuscript sections and checklist table',
    ],
    modelUsed: 'offline-academic-blueprint',
    generatedAt: new Date().toISOString(),
  };
}

export async function runAcademicWriterAgent(params: {
  agentId: string;
  databaseId?: string;
  prompt: string;
  language?: 'Auto' | 'Arabic' | 'English' | 'French';
  citationStyle?: 'APA' | 'IEEE' | 'Vancouver' | 'Chicago' | 'Harvard' | 'Springer';
  depth?: 'concise' | 'standard' | 'comprehensive';
  discipline?: string;
  activeDocTitle?: string;
  activeDocText?: string;
  workspaceRefsText?: string;
  model?: string;
  offlineOnly?: boolean;
}): Promise<AcademicWriterRunResult> {
  const agent = ACADEMIC_WRITER_AGENTS.find((a) => a.id === params.agentId) || ACADEMIC_WRITER_AGENTS[0];
  const db = INDEXED_DATABASES.find((d) => d.id === params.databaseId) || INDEXED_DATABASES[0];
  const citationStyle = params.citationStyle || db.recommendedCitationStyle;
  const language = params.language || 'Auto';
  const depth = params.depth || 'standard';
  const discipline = (params.discipline || '').trim();
  const topic = (params.prompt || agent.samplePrompt).trim();

  if (params.offlineOnly || !process.env.GEMINI_API_KEY) {
    return buildOfflineAcademicDraft({ agent, db, topic, language, discipline, citationStyle });
  }

  const ai = getGeminiClient();
  const lengthHint =
    depth === 'concise'
      ? 'Target ~900-1,300 words with crisp tables and complete structure.'
      : depth === 'comprehensive'
      ? 'Target ~2,800-4,200 words with thorough sections, analytical tables, formulas/equations, and explicit declarations.'
      : 'Target ~1,600-2,400 words with complete sections and publication tables.';

  const langDirective =
    language === 'Auto'
      ? 'Write in the SAME language as the user prompt (Arabic if Arabic, French if French, English if English). Set direction="rtl" if Arabic, else "ltr".'
      : `Write strictly in ${language}. Set direction="${language === 'Arabic' ? 'rtl' : 'ltr'}".`;

  const systemInstruction = `You are "${agent.name}" (${agent.arabicName}) inside Smart Writer.
Target Indexing Database / Standard: ${db.name} (${db.indexingTier})
Required Database Standards: ${db.standards.join('; ')}
Abstract Requirement: ${db.abstractStructure}
Citation Style: ${citationStyle}
${lengthHint}
${langDirective}

STRICT ACADEMIC INTEGRITY RULES:
1. Return clean, rich publication semantic HTML inside "html" using: <h1>, <h2>, <h3>, <p>, <strong>, <em>, <ul>, <ol>, <li>, <table><thead><tr><th>...</th></tr></thead><tbody>...</tbody></table>, <blockquote>, and callout <div class="callout-box" style="padding:12px 16px;border-inline-start:4px solid #1e3a8a;background:#f8fafc;margin:14px 0;">...</div>.
2. NEVER invent fake DOIs, PMIDs, page numbers, or fabricated lab/econometric statistics. If citing example literature or data placeholders that were not provided in the user's Workspace References, mark the citation doi cleanly as "[VERIFY-DOI]" and mark numeric data tables clearly as "[Empirical Placeholder — Insert Study Values]".
3. When Workspace References are provided, ground citations directly in those supplied references using ${citationStyle} format.
4. For university courses/syllabi (LMD/Bologna/AACSB/ABET), include ECTS/credits, Bloom's Taxonomy CLOs matrix, a multi-week plan table, and an assessment rubric table.
5. Return ONLY valid JSON matching the exact requested schema.`;

  const input = `Agent Role: ${agent.outputProduct} — ${agent.description}
Discipline / Field: ${discipline || 'Not specified (infer from topic)'}
Target Database: ${db.name}
Research Topic / Course / Product Brief:
${topic}

${params.activeDocTitle ? `Current Open Manuscript ("${params.activeDocTitle}") excerpt:\n"""\n${(params.activeDocText || '').slice(0, 7000)}\n"""\n` : ''}
${params.workspaceRefsText ? `Verified Workspace Reference Library (ground citations in these where relevant):\n"""\n${params.workspaceRefsText.slice(0, 6000)}\n"""\n` : ''}

Return ONLY JSON with:
{
  "title": "string",
  "summary": "string (1-2 sentence overview of what was generated & compliance alignment)",
  "direction": "ltr" | "rtl",
  "html": "string (complete publication HTML)",
  "keywords": ["string", "..."],
  "complianceChecklist": [
    { "rule": "string", "status": "met" | "template_placeholder" | "requires_author_input", "note": "string" }
  ],
  "citations": [
    { "key": "Author2025", "authors": "string", "title": "string", "year": "string", "source": "string", "doi": "string or [VERIFY-DOI]", "indexedIn": "string" }
  ],
  "warnings": ["string"],
  "agentSteps": ["string"]
}`;

  const schema = {
    type: 'object',
    properties: {
      title: { type: 'string' },
      summary: { type: 'string' },
      direction: { type: 'string' },
      html: { type: 'string' },
      keywords: { type: 'array', items: { type: 'string' } },
      complianceChecklist: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            rule: { type: 'string' },
            status: { type: 'string' },
            note: { type: 'string' },
          },
          required: ['rule', 'status', 'note'],
        },
      },
      citations: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            key: { type: 'string' },
            authors: { type: 'string' },
            title: { type: 'string' },
            year: { type: 'string' },
            source: { type: 'string' },
            doi: { type: 'string' },
            indexedIn: { type: 'string' },
          },
          required: ['key', 'authors', 'title', 'year', 'source'],
        },
      },
      warnings: { type: 'array', items: { type: 'string' } },
      agentSteps: { type: 'array', items: { type: 'string' } },
    },
    required: ['title', 'summary', 'direction', 'html', 'keywords', 'complianceChecklist', 'citations'],
  };

  const task: AiTaskKey = 'writer_academic';
  const { result, usedModel } = await runWithFreeModelFallback(
    params.model,
    task,
    async (candidateModel) => {
      const interaction = await ai.interactions.create({
        model: candidateModel,
        system_instruction: systemInstruction,
        input,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema,
        },
      });
      const text = (interaction.output_text || '').trim();
      if (!text) throw new Error('AI returned an empty academic draft.');
      return extractJsonObject(text);
    },
    { timeoutMs: 55000 }
  );

  logAiUsage({ model: usedModel, task: `academic_${agent.id}`, inputTokens: 0, outputTokens: 0 });

  const parsedChecklist = Array.isArray(result.complianceChecklist)
    ? result.complianceChecklist.map((c) => {
        const item = c as Record<string, unknown>;
        const st = item.status === 'met' || item.status === 'requires_author_input' ? item.status : 'template_placeholder';
        return {
          rule: String(item.rule || 'Standard Compliance'),
          status: st as 'met' | 'template_placeholder' | 'requires_author_input',
          note: String(item.note || ''),
        };
      })
    : [];

  const parsedCitations = Array.isArray(result.citations)
    ? result.citations.map((c, idx) => {
        const item = c as Record<string, unknown>;
        return {
          key: String(item.key || `Ref${idx + 1}`),
          authors: String(item.authors || 'Author'),
          title: String(item.title || 'Reference Title'),
          year: String(item.year || '2025'),
          source: String(item.source || db.name),
          doi: item.doi ? String(item.doi) : '[VERIFY-DOI]',
          indexedIn: item.indexedIn ? String(item.indexedIn) : db.id.toUpperCase(),
        };
      })
    : [];

  const html = String(result.html || '<p></p>');
  const dir = result.direction === 'rtl' || (language === 'Auto' && detectRtl(html)) ? 'rtl' : 'ltr';

  return {
    agentId: agent.id,
    agentName: agent.name,
    databaseId: db.id,
    databaseName: db.name,
    title: String(result.title || topic),
    summary: String(result.summary || `${agent.outputProduct} generated for ${db.name}.`),
    direction: dir,
    html,
    keywords: Array.isArray(result.keywords) ? result.keywords.map((k) => String(k)) : [],
    complianceChecklist: parsedChecklist,
    citations: parsedCitations,
    warnings: Array.isArray(result.warnings) ? result.warnings.map((w) => String(w)) : [],
    agentSteps: Array.isArray(result.agentSteps) && result.agentSteps.length
      ? result.agentSteps.map((s) => String(s))
      : [`Aligned prompt to ${db.name} standards`, `Executed ${agent.name}`, 'Generated HTML manuscript & compliance matrix'],
    modelUsed: usedModel,
    generatedAt: new Date().toISOString(),
  };
}

export async function auditManuscriptForIndexedDb(params: {
  title: string;
  html: string;
  databaseId?: string;
  language?: 'Auto' | 'Arabic' | 'English' | 'French';
  model?: string;
  offlineOnly?: boolean;
}): Promise<AcademicAuditResult> {
  const db = INDEXED_DATABASES.find((d) => d.id === params.databaseId) || INDEXED_DATABASES[0];
  const plainText = params.html.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
  const wordCount = plainText ? plainText.split(/\s+/).length : 0;

  if (params.offlineOnly || !process.env.GEMINI_API_KEY) {
    const hasAbstract = /abstract|ملخص|résumé/i.test(plainText);
    const hasMethods = /method|econometric|sample|منهج|عينة/i.test(plainText);
    const hasRefs = /references|bibliography|المراجع/i.test(plainText);
    const score = Math.min(92, 35 + (wordCount > 500 ? 20 : 8) + (hasAbstract ? 15 : 0) + (hasMethods ? 15 : 0) + (hasRefs ? 10 : 0));
    return {
      databaseId: db.id,
      databaseName: db.name,
      overallScore: score,
      imradScore: hasMethods ? 75 : 48,
      methodologyScore: hasMethods ? 72 : 45,
      abstractScore: hasAbstract ? 80 : 40,
      citationScore: hasRefs ? 74 : 35,
      verdict: score >= 80 ? 'Minor Revision' : score >= 60 ? 'Major Revision' : 'High Desk-Reject Risk',
      summary: `Heuristic pre-submission check against ${db.name} (${wordCount} words detected).`,
      strengths: [
        hasAbstract ? 'Abstract section detected.' : 'Document title and initial body present.',
        `Word count currently at ${wordCount} words.`,
      ],
      findings: [
        ...(!hasAbstract
          ? [{
              severity: 'critical' as const,
              section: 'Abstract',
              issue: `Missing structured abstract (${db.abstractStructure}).`,
              recommendation: 'Add a 200-250 word structured abstract + 5 keywords.',
              fixPrompt: `Add a structured abstract following ${db.abstractStructure} plus 5 indexed keywords at the top of this manuscript.`,
            }]
          : []),
        ...(!hasMethods
          ? [{
              severity: 'major' as const,
              section: 'Methodology',
              issue: 'Insufficient explicit methodology / empirical design specification.',
              recommendation: 'Detail data sources, variables, sample size, and model specification.',
              fixPrompt: `Expand the Methodology section to comply with ${db.name} replicability criteria.`,
            }]
          : []),
        ...(!hasRefs
          ? [{
              severity: 'major' as const,
              section: 'References',
              issue: `No formal bibliography section formatted in ${db.recommendedCitationStyle}.`,
              recommendation: `Insert formatted ${db.recommendedCitationStyle} bibliography and ethics disclosures.`,
              fixPrompt: `Add ethics, conflict-of-interest, data-availability declarations and reference placeholders in ${db.recommendedCitationStyle} style.`,
            }]
          : []),
      ],
      modelUsed: 'offline-rubric-auditor',
      auditedAt: new Date().toISOString(),
    };
  }

  const ai = getGeminiClient();
  const isRtl = params.language === 'Arabic' || (params.language !== 'English' && params.language !== 'French' && detectRtl(plainText + params.title));
  const auditLang = params.language && params.language !== 'Auto' ? params.language : isRtl ? 'Arabic' : 'English';

  const systemInstruction = `You are a Senior Associate Editor and Reviewer #2 for ${db.name} (${db.indexingTier}).
Evaluate the manuscript strictly against ${db.name} indexing criteria: ${db.standards.join('; ')}.
Abstract standard: ${db.abstractStructure}. Target range: ${db.wordTargetRange}.
Write all feedback, summary, strengths, issues, recommendations, and fixPrompt in ${auditLang}.
Be honest, constructive, and specific to the actual manuscript text. Never praise absent sections. Return ONLY valid JSON matching the schema.`;

  const input = `Manuscript Title: ${params.title}
Current Word Count: ${wordCount}
Manuscript Text:
"""
${plainText.slice(0, 18000) || '[Empty manuscript]'}
"""`;

  const schema = {
    type: 'object',
    properties: {
      overallScore: { type: 'integer' },
      imradScore: { type: 'integer' },
      methodologyScore: { type: 'integer' },
      abstractScore: { type: 'integer' },
      citationScore: { type: 'integer' },
      verdict: { type: 'string' },
      summary: { type: 'string' },
      strengths: { type: 'array', items: { type: 'string' } },
      findings: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            severity: { type: 'string' },
            section: { type: 'string' },
            issue: { type: 'string' },
            recommendation: { type: 'string' },
            fixPrompt: { type: 'string' },
          },
          required: ['severity', 'section', 'issue', 'recommendation', 'fixPrompt'],
        },
      },
    },
    required: ['overallScore', 'imradScore', 'methodologyScore', 'abstractScore', 'citationScore', 'verdict', 'summary', 'strengths', 'findings'],
  };

  const { result, usedModel } = await runWithFreeModelFallback(
    params.model,
    'writer_academic_audit',
    async (candidateModel) => {
      const interaction = await ai.interactions.create({
        model: candidateModel,
        system_instruction: systemInstruction,
        input,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema,
        },
      });
      const text = (interaction.output_text || '').trim();
      if (!text) throw new Error('Reviewer #2 audit returned empty response.');
      return extractJsonObject(text);
    },
    { timeoutMs: 45000 }
  );

  logAiUsage({ model: usedModel, task: 'writer_academic_audit', inputTokens: 0, outputTokens: 0 });

  const clamp = (v: unknown) => Math.max(0, Math.min(100, Math.round(Number(v) || 0)));
  const rawVerdict = String(result.verdict || '');
  const verdict: AcademicAuditResult['verdict'] =
    rawVerdict === 'Ready for Submission' ||
    rawVerdict === 'Minor Revision' ||
    rawVerdict === 'Major Revision' ||
    rawVerdict === 'High Desk-Reject Risk'
      ? rawVerdict
      : clamp(result.overallScore) >= 82
      ? 'Minor Revision'
      : clamp(result.overallScore) >= 60
      ? 'Major Revision'
      : 'High Desk-Reject Risk';

  return {
    databaseId: db.id,
    databaseName: db.name,
    overallScore: clamp(result.overallScore),
    imradScore: clamp(result.imradScore),
    methodologyScore: clamp(result.methodologyScore),
    abstractScore: clamp(result.abstractScore),
    citationScore: clamp(result.citationScore),
    verdict,
    summary: String(result.summary || ''),
    strengths: Array.isArray(result.strengths) ? result.strengths.map((s) => String(s)) : [],
    findings: Array.isArray(result.findings)
      ? result.findings.map((f) => {
          const item = f as Record<string, unknown>;
          const sev = item.severity === 'critical' || item.severity === 'minor' ? item.severity : 'major';
          return {
            severity: sev as 'critical' | 'major' | 'minor',
            section: String(item.section || 'General'),
            issue: String(item.issue || ''),
            recommendation: String(item.recommendation || ''),
            fixPrompt: String(item.fixPrompt || item.recommendation || ''),
          };
        })
      : [],
    modelUsed: usedModel,
    auditedAt: new Date().toISOString(),
  };
}
