import React, { useMemo, useState } from 'react';
import {
  Check,
  ChevronDown,
  BookOpen,
  ListChecks,
  Volume2,
  VolumeX,
  Accessibility,
  Globe,
  MessageSquarePlus,
  MessageSquareX,
  MessageSquare,
  ArrowLeft,
  ArrowRight,
  PenLine,
  Eraser,
  FileDiff,
  PanelRight,
  GitCompare,
  Lock,
  Unlock,
  PenTool,
  X,
  Sparkles,
  AlertTriangle,
  CheckCircle2,
  Trash2,
  Pin,
  PinOff,
} from 'lucide-react';
import type { DocxContent, DocumentSummary } from '../../types/office';

export type MarkupDisplayMode = 'simple' | 'all' | 'none' | 'original';
export type ReviewingPaneOrientation = 'off' | 'vertical' | 'horizontal';

export interface ShowMarkupFlags {
  comments: boolean;
  insertionsDeletions: boolean;
  formatting: boolean;
  ink: boolean;
}

interface WordReviewRibbonProps {
  content: DocxContent;
  otherDocs: DocumentSummary[];
  compareDocId: string;
  aiBusy: string | null;
  readMode: boolean;
  showComments: boolean;
  activeCommentIndex: number;
  isReadingAloud: boolean;
  markupDisplay: MarkupDisplayMode;
  showMarkup: ShowMarkupFlags;
  reviewingPane: ReviewingPaneOrientation;
  hideInk: boolean;
  proofingLanguage: string;
  onChange: (next: DocxContent) => void;
  onOpenSpellingGrammar: () => void;
  onOpenThesaurus: () => void;
  onOpenWordCount: () => void;
  onToggleReadAloud: () => void;
  onOpenAccessibilityChecker: () => void;
  onAiTransform: (mode: 'proofread' | 'translate_en' | 'translate_fr' | 'translate_ar') => void;
  onChangeProofingLanguage: (lang: string) => void;
  onNewComment: () => void;
  onDeleteSelectedComment: () => void;
  onDeleteAllComments: () => void;
  onNavigateComment: (dir: 'prev' | 'next') => void;
  onToggleShowComments: () => void;
  onResolveActiveComment: () => void;
  onChangeMarkupDisplay: (mode: MarkupDisplayMode) => void;
  onToggleShowMarkupFlag: (key: keyof ShowMarkupFlags) => void;
  onChangeReviewingPane: (mode: ReviewingPaneOrientation) => void;
  onOpenTrackOptions: () => void;
  onWrapTracked: (kind: 'ins' | 'del') => void;
  onAcceptAll: () => void;
  onRejectAll: () => void;
  onSelectCompareDoc: (id: string) => void;
  onRunCompare: () => void;
  onToggleReadMode: () => void;
  onToggleHideInk: () => void;
  onDeleteAllInk: () => void;
  onOpenInkModal: () => void;
  onStatusNote: (msg: string) => void;
}

type ReviewMenuKey =
  | null
  | 'accessibility'
  | 'language'
  | 'deleteComment'
  | 'showMarkup'
  | 'reviewingPane'
  | 'tracking'
  | 'compare'
  | 'protect'
  | 'ink';

export const WordReviewRibbon: React.FC<WordReviewRibbonProps> = ({
  content,
  otherDocs,
  compareDocId,
  aiBusy,
  readMode,
  showComments,
  activeCommentIndex,
  isReadingAloud,
  markupDisplay,
  showMarkup,
  reviewingPane,
  hideInk,
  proofingLanguage,
  onChange,
  onOpenSpellingGrammar,
  onOpenThesaurus,
  onOpenWordCount,
  onToggleReadAloud,
  onOpenAccessibilityChecker,
  onAiTransform,
  onChangeProofingLanguage,
  onNewComment,
  onDeleteSelectedComment,
  onDeleteAllComments,
  onNavigateComment,
  onToggleShowComments,
  onResolveActiveComment,
  onChangeMarkupDisplay,
  onToggleShowMarkupFlag,
  onChangeReviewingPane,
  onOpenTrackOptions,
  onWrapTracked,
  onAcceptAll,
  onRejectAll,
  onSelectCompareDoc,
  onRunCompare,
  onToggleReadMode,
  onToggleHideInk,
  onDeleteAllInk,
  onOpenInkModal,
  onStatusNote,
}) => {
  const [openMenu, setOpenMenu] = useState<ReviewMenuKey>(null);

  const toggleMenu = (k: ReviewMenuKey) => setOpenMenu((prev) => (prev === k ? null : k));
  const closeMenus = () => setOpenMenu(null);
  const commentsCount = content.comments?.length || 0;

  return (
    <div className="w-full">
      <div className="flex flex-wrap items-stretch gap-0.5 text-[11px]">
        {/* 1. PROOFING GROUP */}
        <div className="flex flex-col justify-between pe-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <button
              type="button"
              onClick={onOpenSpellingGrammar}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Check Spelling & Grammar"
            >
              <div className="flex flex-col items-center leading-none">
                <span className="text-[10.5px] font-serif-doc tracking-tight text-slate-700 dark:text-slate-200">abc</span>
                <Check className="w-3 h-3 text-emerald-600 stroke-[2.5]" />
              </div>
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                Spelling &amp;
                <br />
                Grammar
              </span>
            </button>

            <div className="flex flex-col justify-center gap-0.5">
              <button
                type="button"
                onClick={onOpenThesaurus}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                title="Thesaurus & Synonyms"
              >
                <BookOpen className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300 shrink-0" />
                <span className="text-[10.5px] whitespace-nowrap">Thesaurus</span>
              </button>
              <button
                type="button"
                onClick={onOpenWordCount}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                title="Word Count & Readability Statistics"
              >
                <ListChecks className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                <span className="text-[10.5px] whitespace-nowrap">Word Count</span>
              </button>
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Proofing</div>
        </div>

        {/* 2. SPEECH GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch flex-1">
            <button
              type="button"
              onClick={onToggleReadAloud}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                isReadingAloud
                  ? 'bg-blue-100 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300'
                  : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title="Read document aloud using Speech Synthesis"
            >
              <div className="flex items-center gap-0.5">
                <span className="text-xs font-serif-doc font-semibold leading-none">A</span>
                {isReadingAloud ? (
                  <VolumeX className="w-3.5 h-3.5 text-red-600" />
                ) : (
                  <Volume2 className="w-3.5 h-3.5 text-blue-600" />
                )}
              </div>
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                {isReadingAloud ? 'Stop' : 'Read'}
                <br />
                Aloud
              </span>
            </button>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Speech</div>
        </div>

        {/* 3. ACCESSIBILITY GROUP */}
        <div className="relative flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch flex-1">
            <button
              type="button"
              onClick={() => toggleMenu('accessibility')}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Accessibility Checker & Alt Text"
            >
              <Accessibility className="w-4 h-4 text-blue-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                Check
                <br />
                Access <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </span>
            </button>
          </div>
          {openMenu === 'accessibility' && (
            <div className="absolute top-14 start-0 z-40 w-52 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
              <button
                type="button"
                onClick={() => {
                  onOpenAccessibilityChecker();
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 font-medium"
              >
                Check Accessibility
              </button>
              <button
                type="button"
                onClick={() => {
                  onStatusNote('Accessibility tip: Use Heading 1–3 hierarchy and descriptive image alt attributes.');
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
              >
                Ease of Access Guidelines
              </button>
            </div>
          )}
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Accessibility</div>
        </div>

        {/* 4. LANGUAGE GROUP */}
        <div className="relative flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch flex-1">
            <button
              type="button"
              onClick={() => toggleMenu('language')}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title={`Language (${proofingLanguage})`}
            >
              <Globe className="w-4 h-4 text-blue-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                Language <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </span>
            </button>
          </div>
          {openMenu === 'language' && (
            <div className="absolute top-14 start-0 z-40 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
              <div className="px-3 py-1 text-[10px] font-semibold uppercase text-slate-400">
                Translate Document
              </div>
              <button
                type="button"
                disabled={Boolean(aiBusy)}
                onClick={() => {
                  onAiTransform('translate_en');
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-50"
              >
                Translate to English (EN)
              </button>
              <button
                type="button"
                disabled={Boolean(aiBusy)}
                onClick={() => {
                  onAiTransform('translate_fr');
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-50"
              >
                Translate to French (FR)
              </button>
              <button
                type="button"
                disabled={Boolean(aiBusy)}
                onClick={() => {
                  onAiTransform('translate_ar');
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-50"
              >
                Translate to Arabic (AR)
              </button>
              <div className="my-1 border-t border-slate-100 dark:border-slate-800" />
              <div className="px-3 py-1 text-[10px] font-semibold uppercase text-slate-400">
                Set Proofing Language
              </div>
              {['English (US)', 'Français', 'العربية'].map((lang) => (
                <button
                  key={lang}
                  type="button"
                  onClick={() => {
                    onChangeProofingLanguage(lang);
                    closeMenus();
                  }}
                  className="w-full text-start px-3 py-1 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between"
                >
                  <span>{lang}</span>
                  {proofingLanguage === lang && <Check className="w-3 h-3 text-blue-600" />}
                </button>
              ))}
            </div>
          )}
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Language</div>
        </div>

        {/* 5. COMMENTS GROUP */}
        <div className="flex flex-col justify-between px-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            {/* Col 1: New Comment / Delete / Previous */}
            <div className="flex flex-col justify-center gap-0.5">
              <button
                type="button"
                onClick={onNewComment}
                className="flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                title="Add a New Comment"
              >
                <MessageSquarePlus className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                <span className="text-[11px] whitespace-nowrap">New Comment</span>
              </button>

              <div className="relative">
                <button
                  type="button"
                  disabled={commentsCount === 0}
                  onClick={() => toggleMenu('deleteComment')}
                  className="w-full flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-45 text-start"
                  title="Delete Comment(s)"
                >
                  <MessageSquareX className="w-3.5 h-3.5 text-red-500 shrink-0" />
                  <span className="text-[11px] flex items-center gap-1">
                    Delete <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                  </span>
                </button>
                {openMenu === 'deleteComment' && (
                  <div className="absolute top-6 start-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button
                      type="button"
                      onClick={() => {
                        onDeleteSelectedComment();
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Delete Selected Comment
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onDeleteAllComments();
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-red-600"
                    >
                      Delete All Comments ({commentsCount})
                    </button>
                  </div>
                )}
              </div>

              <button
                type="button"
                disabled={commentsCount === 0}
                onClick={() => onNavigateComment('prev')}
                className="flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-45 text-start"
                title="Jump to Previous Comment"
              >
                <ArrowLeft className="w-3.5 h-3.5 text-slate-500 shrink-0" />
                <span className="text-[11px]">Previous</span>
              </button>
            </div>

            {/* Col 2: Next / Show Comments / Resolve */}
            <div className="flex flex-col justify-center gap-0.5">
              <button
                type="button"
                disabled={commentsCount === 0}
                onClick={() => onNavigateComment('next')}
                className="flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-45 text-start"
                title="Jump to Next Comment"
              >
                <ArrowRight className="w-3.5 h-3.5 text-slate-500 shrink-0" />
                <span className="text-[11px]">Next</span>
              </button>

              <button
                type="button"
                onClick={onToggleShowComments}
                className={`flex items-center gap-1.5 px-1.5 py-0.5 rounded text-start ${
                  showComments
                    ? 'bg-blue-100 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300'
                    : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
                title="Show or Hide Comments Pane"
              >
                <MessageSquare className="w-3.5 h-3.5 shrink-0" />
                <span className="text-[11px] whitespace-nowrap">
                  Show Comments{commentsCount > 0 ? ` (${commentsCount})` : ''}
                </span>
              </button>

              <button
                type="button"
                disabled={commentsCount === 0}
                onClick={onResolveActiveComment}
                className="flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-45 text-start"
                title={
                  commentsCount > 0
                    ? `Toggle Resolve Comment #${activeCommentIndex + 1}`
                    : 'Resolve Comment'
                }
              >
                <PenLine className="w-3.5 h-3.5 text-red-600 shrink-0" />
                <span className="text-[11px] text-slate-500">Resolve</span>
              </button>
            </div>

            {/* Col 3: Micro Ink Comment / Eraser buttons */}
            <div className="flex flex-col justify-center gap-1 ps-0.5">
              <button
                type="button"
                onClick={onNewComment}
                className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500"
                title="Quick Ink / Note Comment"
              >
                <PenLine className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                disabled={commentsCount === 0}
                onClick={onDeleteSelectedComment}
                className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500 disabled:opacity-40"
                title="Clear Active Comment"
              >
                <Eraser className="w-3.5 h-3.5" />
              </button>
            </div>
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Comments</div>
        </div>

        {/* 6. MARKUP GROUP */}
        <div className="flex flex-col justify-between px-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex flex-col justify-center gap-0.5">
            {/* Display for Review */}
            <div className="flex items-center gap-1">
              <FileDiff className="w-3.5 h-3.5 text-blue-600 shrink-0" />
              <select
                aria-label="Display for Review"
                value={markupDisplay}
                onChange={(e) => onChangeMarkupDisplay(e.target.value as MarkupDisplayMode)}
                className="h-5 px-1 w-28 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-[10.5px]"
              >
                <option value="simple">Simple Markup</option>
                <option value="all">All Markup</option>
                <option value="none">No Markup</option>
                <option value="original">Original</option>
              </select>
            </div>

            {/* Show Markup */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('showMarkup')}
                className="w-full flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
              >
                <FileDiff className="w-3.5 h-3.5 text-red-500 shrink-0" />
                <span className="text-[11px] flex items-center gap-1">
                  Show Markup <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'showMarkup' && (
                <div className="absolute top-6 start-0 z-40 w-52 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {(
                    [
                      ['comments', 'Comments'],
                      ['insertionsDeletions', 'Insertions and Deletions'],
                      ['formatting', 'Formatting'],
                      ['ink', 'Ink'],
                    ] as const
                  ).map(([key, label]) => (
                    <button
                      key={key}
                      type="button"
                      onClick={() => onToggleShowMarkupFlag(key)}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
                    >
                      <span className="w-3.5 inline-flex justify-center">
                        {showMarkup[key] && <Check className="w-3.5 h-3.5 text-blue-600" />}
                      </span>
                      <span>{label}</span>
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Reviewing Pane */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('reviewingPane')}
                className={`w-full flex items-center gap-1.5 px-1.5 py-0.5 rounded text-start ${
                  reviewingPane !== 'off'
                    ? 'bg-blue-100 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300'
                    : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <PanelRight className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                <span className="text-[11px] flex items-center gap-1">
                  Reviewing Pane <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'reviewingPane' && (
                <div className="absolute top-6 start-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button
                    type="button"
                    onClick={() => {
                      onChangeReviewingPane(reviewingPane === 'vertical' ? 'off' : 'vertical');
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between"
                  >
                    <span>Reviewing Pane Vertical</span>
                    {reviewingPane === 'vertical' && <Check className="w-3 h-3 text-blue-600" />}
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onChangeReviewingPane(reviewingPane === 'horizontal' ? 'off' : 'horizontal');
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between"
                  >
                    <span>Reviewing Pane Horizontal</span>
                    {reviewingPane === 'horizontal' && <Check className="w-3 h-3 text-blue-600" />}
                  </button>
                </div>
              )}
            </div>
          </div>

          <div className="flex items-center justify-between pt-0.5">
            <span className="w-4" />
            <span className="text-[10px] text-slate-400">Markup</span>
            <button
              type="button"
              onClick={onOpenTrackOptions}
              title="Track Changes Options..."
              className="w-4 h-4 flex items-center justify-center rounded-xs text-[10px] text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-blue-600 border border-slate-300/70 dark:border-slate-700"
            >
              ↘
            </button>
          </div>
        </div>

        {/* 7. TRACKING GROUP */}
        <div className="relative flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch flex-1">
            <button
              type="button"
              onClick={() => toggleMenu('tracking')}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                content.trackChanges
                  ? 'bg-amber-50 text-amber-800 border border-amber-300 dark:bg-amber-950/40 dark:text-amber-300 dark:border-amber-800'
                  : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title="Track Changes & Accept/Reject Controls"
            >
              <PenLine className="w-4 h-4 text-blue-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                Tracking <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </span>
            </button>
          </div>
          {openMenu === 'tracking' && (
            <div className="absolute top-14 start-0 z-40 w-52 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
              <button
                type="button"
                onClick={() => {
                  onChange({ ...content, trackChanges: !content.trackChanges });
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between font-medium"
              >
                <span>Track Changes</span>
                <span className={`text-[10px] px-1.5 py-0.5 rounded ${content.trackChanges ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-100 text-slate-500'}`}>
                  {content.trackChanges ? 'ON' : 'OFF'}
                </span>
              </button>
              <div className="my-1 border-t border-slate-100 dark:border-slate-800" />
              <button
                type="button"
                onClick={() => {
                  onWrapTracked('ins');
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-emerald-700 dark:text-emerald-300"
              >
                + Mark Selection as Insertion
              </button>
              <button
                type="button"
                onClick={() => {
                  onWrapTracked('del');
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-red-600 dark:text-red-300"
              >
                − Mark Selection as Deletion
              </button>
              <div className="my-1 border-t border-slate-100 dark:border-slate-800" />
              <button
                type="button"
                onClick={() => {
                  onAcceptAll();
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-emerald-700 font-medium"
              >
                Accept All Changes
              </button>
              <button
                type="button"
                onClick={() => {
                  onRejectAll();
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-red-600 font-medium"
              >
                Reject All Changes
              </button>
            </div>
          )}
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Tracking</div>
        </div>

        {/* 8. COMPARE GROUP */}
        <div className="relative flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch flex-1">
            <button
              type="button"
              onClick={() => toggleMenu('compare')}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Compare two versions of a document"
            >
              <GitCompare className="w-4 h-4 text-blue-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                Compare <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </span>
            </button>
          </div>
          {openMenu === 'compare' && (
            <div className="absolute top-14 end-0 z-40 w-64 p-2.5 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl space-y-2">
              <div className="text-[11px] font-semibold">Compare Document Against:</div>
              <select
                aria-label="Select document to compare"
                value={compareDocId}
                onChange={(e) => onSelectCompareDoc(e.target.value)}
                className="w-full h-7 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-xs"
              >
                <option value="">Select document...</option>
                {otherDocs.map((d) => (
                  <option key={d.id} value={d.id}>
                    {d.title}
                  </option>
                ))}
              </select>
              <button
                type="button"
                disabled={!compareDocId || Boolean(aiBusy)}
                onClick={() => {
                  onRunCompare();
                  closeMenus();
                }}
                className="w-full py-1.5 rounded bg-blue-600 text-white font-medium disabled:opacity-45"
              >
                {aiBusy === 'compare' ? 'Comparing...' : 'Run Document Comparison'}
              </button>
            </div>
          )}
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Compare</div>
        </div>

        {/* 9. PROTECT GROUP */}
        <div className="relative flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch flex-1">
            <button
              type="button"
              onClick={() => toggleMenu('protect')}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                content.isProtected
                  ? 'bg-amber-50 text-amber-800 border border-amber-300 dark:bg-amber-950/40 dark:text-amber-300 dark:border-amber-800'
                  : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title="Restrict Editing & Protect Document"
            >
              {content.isProtected ? (
                <Lock className="w-4 h-4 text-amber-600" />
              ) : (
                <Unlock className="w-4 h-4 text-amber-600" />
              )}
              <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                Protect <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </span>
            </button>
          </div>
          {openMenu === 'protect' && (
            <div className="absolute top-14 end-0 z-40 w-52 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
              <button
                type="button"
                onClick={() => {
                  onChange({ ...content, isProtected: !content.isProtected });
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between"
              >
                <span>{content.isProtected ? 'Unprotect Document' : 'Restrict Editing (Lock)'}</span>
                {content.isProtected && <Check className="w-3.5 h-3.5 text-amber-600" />}
              </button>
              <button
                type="button"
                onClick={() => {
                  onToggleReadMode();
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between"
              >
                <span>Read-Only Preview</span>
                {readMode && <Check className="w-3.5 h-3.5 text-blue-600" />}
              </button>
            </div>
          )}
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Protect</div>
        </div>

        {/* 10. INK GROUP */}
        <div className="relative flex flex-col justify-between ps-1">
          <div className="flex items-stretch flex-1">
            <button
              type="button"
              onClick={() => toggleMenu('ink')}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded ${
                hideInk
                  ? 'bg-blue-100 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300'
                  : 'hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title="Ink Visibility & Management"
            >
              <PenTool className="w-4 h-4 text-red-500" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                {hideInk ? 'Show' : 'Hide'}
                <br />
                Ink <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
              </span>
            </button>
          </div>
          {openMenu === 'ink' && (
            <div className="absolute top-14 end-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
              <button
                type="button"
                onClick={() => {
                  onToggleHideInk();
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                {hideInk ? 'Show Ink Annotations' : 'Hide Ink Annotations'}
              </button>
              <button
                type="button"
                onClick={() => {
                  onOpenInkModal();
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                Open Ink Sketch / Equation
              </button>
              <button
                type="button"
                onClick={() => {
                  onDeleteAllInk();
                  closeMenus();
                }}
                className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-red-600"
              >
                Delete All Ink on Document
              </button>
            </div>
          )}
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Ink</div>
        </div>
      </div>
    </div>
  );
};

/* ---------- SPELLING & GRAMMAR MODAL ---------- */
interface SpellingGrammarModalProps {
  open: boolean;
  html: string;
  aiBusy: boolean;
  onFixHtml: (nextHtml: string) => void;
  onRunAiProofread: () => void;
  onClose: () => void;
}

export const SpellingGrammarModal: React.FC<SpellingGrammarModalProps> = ({
  open,
  html,
  aiBusy,
  onFixHtml,
  onRunAiProofread,
  onClose,
}) => {
  const issues = useMemo(() => {
    const text = html.replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ');
    const found: { id: string; kind: string; snippet: string; fixLabel: string; apply: (h: string) => string }[] = [];
    const dupMatch = text.match(/\b([A-Za-z]+)\s+\1\b/gi);
    if (dupMatch) {
      dupMatch.slice(0, 6).forEach((m, idx) => {
        const single = m.split(/\s+/)[0];
        found.push({
          id: `dup-${idx}`,
          kind: 'Repeated Word',
          snippet: m,
          fixLabel: `Replace with "${single}"`,
          apply: (h) => h.replace(new RegExp(`\\b${single}\\s+${single}\\b`, 'i'), single),
        });
      });
    }
    if (/\s{2,}/.test(text)) {
      found.push({
        id: 'dbl-space',
        kind: 'Extra Whitespace',
        snippet: 'Multiple consecutive spaces detected',
        fixLabel: 'Collapse extra spaces',
        apply: (h) => h.replace(/ {2,}/g, ' '),
      });
    }
    if (/[a-z][.!?][A-Z]/.test(text)) {
      found.push({
        id: 'missing-space-punct',
        kind: 'Punctuation Spacing',
        snippet: 'Missing space after sentence punctuation',
        fixLabel: 'Insert space after punctuation',
        apply: (h) => h.replace(/([a-z])([.!?])([A-Z])/g, '$1$2 $3'),
      });
    }
    return found;
  }, [html]);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="w-full max-w-lg bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-2xl overflow-hidden text-xs">
        <div className="flex items-center justify-between px-4 py-2.5 bg-slate-50 dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800">
          <span className="font-semibold text-sm">Spelling &amp; Grammar Proofing</span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3 max-h-[65vh] overflow-y-auto">
          {issues.length === 0 ? (
            <div className="flex items-center gap-2 p-3 rounded bg-emerald-50 dark:bg-emerald-950/30 border border-emerald-200 dark:border-emerald-900 text-emerald-700 dark:text-emerald-300">
              <CheckCircle2 className="w-4 h-4 shrink-0" />
              <span>No obvious spelling, repeated-word, or spacing issues detected locally.</span>
            </div>
          ) : (
            <div className="space-y-2">
              {issues.map((item) => (
                <div key={item.id} className="p-2.5 rounded border border-slate-200 dark:border-slate-700 flex items-center justify-between gap-2">
                  <div>
                    <div className="font-semibold text-amber-700 dark:text-amber-400">{item.kind}</div>
                    <div className="text-slate-500">&ldquo;{item.snippet}&rdquo;</div>
                  </div>
                  <button
                    type="button"
                    onClick={() => onFixHtml(item.apply(html))}
                    className="px-2.5 py-1 rounded bg-blue-600 text-white hover:bg-blue-700 shrink-0"
                  >
                    {item.fixLabel}
                  </button>
                </div>
              ))}
            </div>
          )}

          <div className="pt-2 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between gap-2">
            <span className="text-slate-500">Run deep AI grammar, academic clarity &amp; style proofread:</span>
            <button
              type="button"
              disabled={aiBusy}
              onClick={() => {
                onRunAiProofread();
                onClose();
              }}
              className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-blue-600 text-white font-medium disabled:opacity-50"
            >
              <Sparkles className="w-3.5 h-3.5" />
              {aiBusy ? 'Proofreading...' : 'AI Full Proofread'}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

/* ---------- THESAURUS MODAL ---------- */
const THESAURUS_MAP: Record<string, string[]> = {
  important: ['significant', 'crucial', 'essential', 'pivotal', 'notable', 'paramount'],
  significant: ['substantial', 'notable', 'meaningful', 'marked', 'considerable'],
  good: ['beneficial', 'effective', 'favorable', 'advantageous', 'commendable'],
  show: ['demonstrate', 'illustrate', 'reveal', 'indicate', 'exhibit', 'depict'],
  increase: ['elevate', 'augment', 'amplify', 'expand', 'escalate', 'enhance'],
  decrease: ['diminish', 'reduce', 'decline', 'attenuate', 'curtail', 'lessen'],
  result: ['outcome', 'finding', 'consequence', 'effect', 'output'],
  method: ['methodology', 'approach', 'procedure', 'technique', 'framework'],
  analysis: ['examination', 'evaluation', 'assessment', 'investigation', 'scrutiny'],
  create: ['generate', 'formulate', 'construct', 'establish', 'develop'],
  change: ['modify', 'alter', 'transform', 'revise', 'adjust'],
  clear: ['explicit', 'evident', 'transparent', 'lucid', 'unambiguous'],
  strong: ['robust', 'compelling', 'resilient', 'potent', 'substantial'],
  large: ['extensive', 'considerable', 'substantial', 'expansive', 'major'],
  small: ['minimal', 'modest', 'marginal', 'negligible', 'compact'],
  problem: ['challenge', 'issue', 'obstacle', 'dilemma', 'constraint'],
  solution: ['remedy', 'resolution', 'mitigation', 'approach', 'answer'],
  study: ['investigation', 'examination', 'research', 'inquiry', 'survey'],
  improve: ['enhance', 'refine', 'optimize', 'strengthen', 'elevate'],
  use: ['utilize', 'employ', 'apply', 'leverage', 'implement'],
  write: ['compose', 'draft', 'author', 'formulate', 'articulate'],
  مهم: ['أساسي', 'جوهري', 'حيوي', 'بالغ الأهمية', 'رئيسي'],
  جيد: ['ممتاز', 'ملائم', 'فعال', 'إيجابي', 'مناسب'],
  دراسة: ['بحث', 'تحليل', 'استقصاء', 'معاينة', 'فحص'],
  نتيجة: ['حصيلة', 'مخرج', 'أثر', 'استنتاج', 'خلاصة'],
};

interface ThesaurusModalProps {
  open: boolean;
  initialWord: string;
  onReplaceWord: (replacement: string) => void;
  onClose: () => void;
}

export const ThesaurusModal: React.FC<ThesaurusModalProps> = ({
  open,
  initialWord,
  onReplaceWord,
  onClose,
}) => {
  const [query, setQuery] = useState(initialWord);

  React.useEffect(() => {
    if (open) setQuery(initialWord);
  }, [open, initialWord]);

  if (!open) return null;

  const clean = query.trim().toLowerCase();
  const synonyms = THESAURUS_MAP[clean] ||
    Object.entries(THESAURUS_MAP).find(([, list]) => list.includes(clean))?.[1] || [
      'relevant',
      'appropriate',
      'effective',
      'notable',
      'specific',
      'consistent',
    ];

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="w-full max-w-sm bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-2xl overflow-hidden text-xs">
        <div className="flex items-center justify-between px-4 py-2.5 bg-slate-50 dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800">
          <span className="font-semibold text-sm">Thesaurus</span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div className="flex gap-1.5">
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Lookup word (e.g. important, show, دراسة)..."
              className="flex-1 h-8 px-2.5 rounded border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            />
          </div>

          <div className="space-y-1">
            <div className="text-[11px] font-medium text-slate-500">
              Synonyms for &ldquo;{query.trim() || 'selected word'}&rdquo; (click to insert/replace):
            </div>
            <div className="max-h-48 overflow-y-auto border border-slate-200 dark:border-slate-700 rounded divide-y divide-slate-100 dark:divide-slate-800">
              {synonyms.map((syn) => (
                <button
                  key={syn}
                  type="button"
                  onClick={() => {
                    onReplaceWord(syn);
                    onClose();
                  }}
                  className="w-full text-start px-3 py-1.5 hover:bg-blue-50 dark:hover:bg-blue-950/40 flex items-center justify-between"
                >
                  <span className="font-medium">{syn}</span>
                  <span className="text-[10px] text-blue-600">Insert</span>
                </button>
              ))}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

/* ---------- ACCESSIBILITY CHECKER MODAL ---------- */
interface AccessibilityCheckerModalProps {
  open: boolean;
  html: string;
  onApplyAutoFix: (nextHtml: string) => void;
  onClose: () => void;
}

export const AccessibilityCheckerModal: React.FC<AccessibilityCheckerModalProps> = ({
  open,
  html,
  onApplyAutoFix,
  onClose,
}) => {
  const report = useMemo(() => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div>${html}</div>`, 'text/html');
    const imgsMissingAlt = Array.from(doc.querySelectorAll('img')).filter((img) => !(img.getAttribute('alt') || '').trim());
    const tablesWithoutTh = Array.from(doc.querySelectorAll('table')).filter((t) => !t.querySelector('th'));
    const headings = Array.from(doc.querySelectorAll('h1, h2, h3, h4')).map((h) => Number(h.tagName.slice(1)));
    let skippedHeading = false;
    for (let i = 1; i < headings.length; i++) {
      if (headings[i] - headings[i - 1] > 1) skippedHeading = true;
    }
    return {
      imgsMissingAlt: imgsMissingAlt.length,
      tablesWithoutTh: tablesWithoutTh.length,
      skippedHeading,
      totalHeadings: headings.length,
    };
  }, [html]);

  if (!open) return null;

  const autoAddAltText = () => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div id="root-acc">${html}</div>`, 'text/html');
    doc.querySelectorAll('img').forEach((img, idx) => {
      if (!(img.getAttribute('alt') || '').trim()) {
        img.setAttribute('alt', `Document figure ${idx + 1}`);
      }
    });
    const root = doc.getElementById('root-acc');
    if (root) onApplyAutoFix(root.innerHTML);
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="w-full max-w-md bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-2xl overflow-hidden text-xs">
        <div className="flex items-center justify-between px-4 py-2.5 bg-slate-50 dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800">
          <span className="font-semibold text-sm flex items-center gap-1.5">
            <Accessibility className="w-4 h-4 text-blue-600" />
            Accessibility Checker
          </span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-2.5">
          {report.imgsMissingAlt === 0 && report.tablesWithoutTh === 0 && !report.skippedHeading ? (
            <div className="flex items-center gap-2 p-3 rounded bg-emerald-50 dark:bg-emerald-950/30 border border-emerald-200 dark:border-emerald-900 text-emerald-700 dark:text-emerald-300">
              <CheckCircle2 className="w-4 h-4 shrink-0" />
              <span>No accessibility issues found. Images, headings, and tables meet compliance checks.</span>
            </div>
          ) : (
            <>
              {report.imgsMissingAlt > 0 && (
                <div className="p-2.5 rounded border border-amber-200 bg-amber-50/70 dark:bg-amber-950/20 dark:border-amber-900 flex items-center justify-between gap-2">
                  <div className="flex items-center gap-2">
                    <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                    <span>{report.imgsMissingAlt} image(s) missing alternative text (alt).</span>
                  </div>
                  <button
                    type="button"
                    onClick={autoAddAltText}
                    className="px-2 py-1 rounded bg-blue-600 text-white shrink-0"
                  >
                    Auto-Fill Alt
                  </button>
                </div>
              )}
              {report.tablesWithoutTh > 0 && (
                <div className="p-2.5 rounded border border-amber-200 bg-amber-50/70 dark:bg-amber-950/20 dark:border-amber-900 flex items-center gap-2">
                  <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                  <span>{report.tablesWithoutTh} table(s) do not specify header (&lt;th&gt;) cells.</span>
                </div>
              )}
              {report.skippedHeading && (
                <div className="p-2.5 rounded border border-amber-200 bg-amber-50/70 dark:bg-amber-950/20 dark:border-amber-900 flex items-center gap-2">
                  <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                  <span>Heading hierarchy skips a level (e.g. H1 directly to H3).</span>
                </div>
              )}
            </>
          )}
          <div className="text-[11px] text-slate-500 pt-1">
            Headings scanned: {report.totalHeadings} · WCAG 2.1 document structure check.
          </div>
        </div>
      </div>
    </div>
  );
};

/* ---------- TRACK CHANGES OPTIONS MODAL ---------- */
interface TrackChangesOptionsModalProps {
  open: boolean;
  markupDisplay: MarkupDisplayMode;
  showMarkup: ShowMarkupFlags;
  onChangeMarkupDisplay: (mode: MarkupDisplayMode) => void;
  onToggleFlag: (key: keyof ShowMarkupFlags) => void;
  onClose: () => void;
}

export const TrackChangesOptionsModal: React.FC<TrackChangesOptionsModalProps> = ({
  open,
  markupDisplay,
  showMarkup,
  onChangeMarkupDisplay,
  onToggleFlag,
  onClose,
}) => {
  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="w-full max-w-sm bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-2xl overflow-hidden text-xs">
        <div className="flex items-center justify-between px-4 py-2.5 bg-slate-50 dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800">
          <span className="font-semibold text-sm">Track Changes Options</span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div>
            <label className="block font-medium mb-1">Display for Review Mode:</label>
            <select
              value={markupDisplay}
              onChange={(e) => onChangeMarkupDisplay(e.target.value as MarkupDisplayMode)}
              className="w-full h-7 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
            >
              <option value="simple">Simple Markup</option>
              <option value="all">All Markup</option>
              <option value="none">No Markup</option>
              <option value="original">Original</option>
            </select>
          </div>

          <div className="space-y-1.5">
            <div className="font-medium">Visible Markup Elements:</div>
            {(
              [
                ['comments', 'Comments'],
                ['insertionsDeletions', 'Insertions & Deletions'],
                ['formatting', 'Formatting Changes'],
                ['ink', 'Ink Annotations'],
              ] as const
            ).map(([k, lbl]) => (
              <label key={k} className="flex items-center gap-2 cursor-pointer">
                <input type="checkbox" checked={showMarkup[k]} onChange={() => onToggleFlag(k)} />
                <span>{lbl}</span>
              </label>
            ))}
          </div>

          <div className="flex justify-end pt-2 border-t border-slate-200 dark:border-slate-800">
            <button type="button" onClick={onClose} className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium">
              OK
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

/* ---------- REVIEWING PANE ---------- */
interface ReviewingPaneProps {
  orientation: ReviewingPaneOrientation;
  content: DocxContent;
  onAcceptAll: () => void;
  onRejectAll: () => void;
  onDeleteComment: (id: string) => void;
  onClose: () => void;
  pinned?: boolean;
  onTogglePin?: () => void;
}

export const ReviewingPane: React.FC<ReviewingPaneProps> = ({
  orientation,
  content,
  onAcceptAll,
  onRejectAll,
  onDeleteComment,
  onClose,
  pinned = false,
  onTogglePin,
}) => {
  const revisions = useMemo(() => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div>${content.html}</div>`, 'text/html');
    const ins = Array.from(doc.querySelectorAll('ins')).map((el, i) => ({
      id: `ins-${i}`,
      kind: 'Insertion' as const,
      text: el.textContent?.trim() || '(empty)',
    }));
    const del = Array.from(doc.querySelectorAll('del')).map((el, i) => ({
      id: `del-${i}`,
      kind: 'Deletion' as const,
      text: el.textContent?.trim() || '(empty)',
    }));
    return [...ins, ...del];
  }, [content.html]);

  if (orientation === 'off') return null;

  const comments = content.comments || [];
  const totalCount = revisions.length + comments.length;

  return (
    <div
      className={`${
        orientation === 'vertical'
          ? 'w-56 border-e border-slate-200 dark:border-slate-800 h-full'
          : 'h-44 border-b border-slate-200 dark:border-slate-800 w-full'
      } bg-white dark:bg-slate-900 p-3 flex flex-col gap-2 overflow-y-auto shrink-0 text-xs`}
    >
      <div className="flex items-center justify-between font-semibold pb-1 border-b border-slate-100 dark:border-slate-800">
        <span>Revisions ({totalCount})</span>
        <div className="flex items-center gap-0.5">
          {onTogglePin && (
            <button
              type="button"
              onClick={onTogglePin}
              className={`p-1 rounded ${
                pinned
                  ? 'bg-blue-50 dark:bg-blue-950/50 text-blue-600 dark:text-blue-400'
                  : 'text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
              title={pinned ? 'Unpin Reviewing Pane (float over paper)' : 'Pin Reviewing Pane docked'}
            >
              {pinned ? <Pin className="w-3 h-3" /> : <PinOff className="w-3 h-3" />}
            </button>
          )}
          <button type="button" onClick={onClose} className="p-1 text-slate-400 hover:text-slate-700" title="Hide Reviewing Pane">
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      {revisions.length > 0 && (
        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={onAcceptAll}
            className="flex-1 py-1 rounded bg-emerald-50 text-emerald-700 border border-emerald-200 hover:bg-emerald-100 font-medium"
          >
            Accept All
          </button>
          <button
            type="button"
            onClick={onRejectAll}
            className="flex-1 py-1 rounded bg-red-50 text-red-700 border border-red-200 hover:bg-red-100 font-medium"
          >
            Reject All
          </button>
        </div>
      )}

      {totalCount === 0 ? (
        <div className="text-slate-400 py-4 text-center">No tracked revisions or comments yet.</div>
      ) : (
        <div className="space-y-1.5">
          {revisions.map((r) => (
            <div
              key={r.id}
              className={`p-2 rounded border ${
                r.kind === 'Insertion'
                  ? 'border-emerald-200 bg-emerald-50/60 dark:bg-emerald-950/20 dark:border-emerald-900'
                  : 'border-red-200 bg-red-50/60 dark:bg-red-950/20 dark:border-red-900'
              }`}
            >
              <div className="font-semibold text-[10.5px] uppercase opacity-80">{r.kind}</div>
              <div className="truncate">{r.text}</div>
            </div>
          ))}
          {comments.map((c) => (
            <div
              key={c.id}
              className="p-2 rounded border border-amber-200 bg-amber-50/60 dark:bg-amber-950/20 dark:border-amber-900 flex items-start justify-between gap-1.5"
            >
              <div className="min-w-0">
                <div className="font-semibold text-[10.5px]">{c.author} (Comment)</div>
                <div className="truncate">{c.text}</div>
              </div>
              <button
                type="button"
                onClick={() => onDeleteComment(c.id)}
                className="text-slate-400 hover:text-red-600 shrink-0"
                title="Delete comment"
              >
                <Trash2 className="w-3 h-3" />
              </button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};
