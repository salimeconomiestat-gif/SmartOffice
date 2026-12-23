import React, { useMemo, useState } from 'react';
import {
  ChevronDown,
  FileText,
  FilePlus2,
  RefreshCw,
  BookMarked,
  SlidersHorizontal,
  ArrowLeftRight,
  ImagePlus,
  ListOrdered,
  Link2,
  BookmarkPlus,
  Scale,
  X,
  Plus,
  Search,
  Check,
  Download,
} from 'lucide-react';
import type { DocxCitation, DocxContent } from '../../types/office';
import { exportBibtexFile, exportRisFile } from '../../engines/officeExport';

export type CitationStyleName = 'APA' | 'MLA' | 'Chicago' | 'Harvard' | 'IEEE' | 'Vancouver' | 'Springer';
export type CitationProviderName = 'Word Built-in' | 'Mendeley Cite' | 'Zotero' | 'EndNote';

interface WordReferencesRibbonProps {
  title: string;
  content: DocxContent;
  citationStyle: CitationStyleName;
  citationProvider: CitationProviderName;
  onChangeCitationStyle: (style: CitationStyleName) => void;
  onChangeCitationProvider: (provider: CitationProviderName) => void;
  onInsertToc: (preset: 'auto1' | 'auto2' | 'manual') => void;
  onUpdateToc: () => void;
  onRemoveToc: () => void;
  onSetOutlineLevel: (level: 'p' | 'h1' | 'h2' | 'h3') => void;
  onInsertFootnoteQuick: () => void;
  onInsertEndnoteQuick: () => void;
  onNavigateFootnote: (dir: 'next-fn' | 'prev-fn' | 'next-en' | 'prev-en') => void;
  onShowNotes: () => void;
  onOpenFootnoteDialog: () => void;
  onInsertInlineCitation: (cit: DocxCitation) => void;
  onOpenManageSources: () => void;
  onInsertBibliographySection: (headingLabel: 'Bibliography' | 'References' | 'Works Cited') => void;
  onOpenCaptionDialog: () => void;
  onInsertTableOfFigures: () => void;
  onUpdateTableOfFigures: () => void;
  onOpenCrossReference: () => void;
  onOpenMarkIndexEntry: () => void;
  onInsertIndex: () => void;
  onUpdateIndex: () => void;
  onOpenMarkAuthority: () => void;
  onInsertTableOfAuthorities: () => void;
  onUpdateTableOfAuthorities: () => void;
  onOpenMendeleyCite: () => void;
  onStatusNote: (msg: string) => void;
}

type RefMenuKey =
  | null
  | 'toc'
  | 'addText'
  | 'nextFootnote'
  | 'insertCitation'
  | 'bibliography'
  | 'provider';

export const WordReferencesRibbon: React.FC<WordReferencesRibbonProps> = ({
  title,
  content,
  citationStyle,
  citationProvider,
  onChangeCitationStyle,
  onChangeCitationProvider,
  onInsertToc,
  onUpdateToc,
  onRemoveToc,
  onSetOutlineLevel,
  onInsertFootnoteQuick,
  onInsertEndnoteQuick,
  onNavigateFootnote,
  onShowNotes,
  onOpenFootnoteDialog,
  onInsertInlineCitation,
  onOpenManageSources,
  onInsertBibliographySection,
  onOpenCaptionDialog,
  onInsertTableOfFigures,
  onUpdateTableOfFigures,
  onOpenCrossReference,
  onOpenMarkIndexEntry,
  onInsertIndex,
  onUpdateIndex,
  onOpenMarkAuthority,
  onInsertTableOfAuthorities,
  onUpdateTableOfAuthorities,
  onOpenMendeleyCite,
  onStatusNote,
}) => {
  const [openMenu, setOpenMenu] = useState<RefMenuKey>(null);

  const toggleMenu = (k: RefMenuKey) => setOpenMenu((prev) => (prev === k ? null : k));
  const closeMenus = () => setOpenMenu(null);
  const footnotesCount = content.footnotes?.length || 0;
  const citations = content.citations || [];

  return (
    <div className="w-full">
      <div className="flex flex-wrap items-stretch gap-0.5 text-[11px]">
        {/* 1. TABLE OF CONTENTS GROUP */}
        <div className="flex flex-col justify-between pe-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('toc')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Table of Contents"
              >
                <FileText className="w-4 h-4 text-blue-600" />
                <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                  Table of
                  <br />
                  Contents <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'toc' && (
                <div className="absolute top-14 start-0 z-40 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button
                    type="button"
                    onClick={() => {
                      onInsertToc('auto1');
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    <div className="font-medium">Automatic Table 1</div>
                    <div className="text-[10px] text-slate-400">Contents from Headings 1–4</div>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onInsertToc('auto2');
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    <div className="font-medium">Automatic Table 2</div>
                    <div className="text-[10px] text-slate-400">Table of Contents (Dotted Leaders)</div>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onInsertToc('manual');
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    <div className="font-medium">Manual Table</div>
                    <div className="text-[10px] text-slate-400">Editable chapter outline block</div>
                  </button>
                  <div className="my-1 border-t border-slate-100 dark:border-slate-800" />
                  <button
                    type="button"
                    onClick={() => {
                      onRemoveToc();
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-red-600"
                  >
                    Remove Table of Contents
                  </button>
                </div>
              )}
            </div>

            <div className="flex flex-col justify-center gap-0.5">
              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('addText')}
                  className="flex items-center gap-1.5 px-1.5 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                  title="Include current paragraph in Table of Contents"
                >
                  <FilePlus2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                  <span className="text-[11px] flex items-center gap-0.5 whitespace-nowrap">
                    Add Text <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                  </span>
                </button>
                {openMenu === 'addText' && (
                  <div className="absolute top-6 start-0 z-40 w-52 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button type="button" onClick={() => { onSetOutlineLevel('p'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Do Not Show in Table of Contents</button>
                    <button type="button" onClick={() => { onSetOutlineLevel('h1'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 font-semibold">Level 1 (Heading 1)</button>
                    <button type="button" onClick={() => { onSetOutlineLevel('h2'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ps-5">Level 2 (Heading 2)</button>
                    <button type="button" onClick={() => { onSetOutlineLevel('h3'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 ps-7">Level 3 (Heading 3)</button>
                  </div>
                )}
              </div>

              <button
                type="button"
                onClick={onUpdateToc}
                className="flex items-center gap-1.5 px-1.5 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                title="Refresh Table of Contents from document headings"
              >
                <RefreshCw className="w-3.5 h-3.5 text-red-500 shrink-0" />
                <span className="text-[11px] whitespace-nowrap">Update Table</span>
              </button>
            </div>
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Table of Contents</div>
        </div>

        {/* 2. FOOTNOTES GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <button
              type="button"
              onClick={onInsertFootnoteQuick}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Insert Footnote at cursor"
            >
              <span className="font-serif-doc text-sm font-medium leading-none text-slate-700 dark:text-slate-200">
                ab<sup className="text-[9px] text-red-600 font-bold">1</sup>
              </span>
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                Insert
                <br />
                Footnote
              </span>
            </button>

            <div className="flex flex-col justify-center gap-0.5">
              <button
                type="button"
                onClick={onInsertEndnoteQuick}
                className="flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                title="Insert Endnote at document end"
              >
                <span className="text-[10px] font-mono font-bold text-blue-600 shrink-0">[i]</span>
                <span className="text-[11px] whitespace-nowrap">Insert Endnote</span>
              </button>

              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('nextFootnote')}
                  className="w-full flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                  title="Jump to Footnote / Endnote"
                >
                  <span className="text-[10px] font-serif-doc text-blue-600 shrink-0">ab¹</span>
                  <span className="text-[11px] flex items-center gap-1 whitespace-nowrap">
                    Next Footnote <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                  </span>
                </button>
                {openMenu === 'nextFootnote' && (
                  <div className="absolute top-6 start-0 z-40 w-44 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button type="button" onClick={() => { onNavigateFootnote('next-fn'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Next Footnote</button>
                    <button type="button" onClick={() => { onNavigateFootnote('prev-fn'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Previous Footnote</button>
                    <button type="button" onClick={() => { onNavigateFootnote('next-en'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Next Endnote</button>
                    <button type="button" onClick={() => { onNavigateFootnote('prev-en'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Previous Endnote</button>
                  </div>
                )}
              </div>

              <button
                type="button"
                disabled={footnotesCount === 0}
                onClick={onShowNotes}
                className="flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-45 text-start"
                title="Scroll to Footnotes & Endnotes"
              >
                <FileText className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                <span className="text-[11px] whitespace-nowrap">Show Notes{footnotesCount > 0 ? ` (${footnotesCount})` : ''}</span>
              </button>
            </div>
          </div>

          <div className="flex items-center justify-between pt-0.5">
            <span className="w-4" />
            <span className="text-[10px] text-slate-400">Footnotes</span>
            <button
              type="button"
              onClick={onOpenFootnoteDialog}
              title="Footnote and Endnote Options..."
              className="w-4 h-4 flex items-center justify-center rounded-xs text-[10px] text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-blue-600 border border-slate-300/70 dark:border-slate-700"
            >
              ↘
            </button>
          </div>
        </div>

        {/* 3. CITATIONS & BIBLIOGRAPHY GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            {/* Insert Citation */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('insertCitation')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Insert Citation"
              >
                <BookMarked className="w-4 h-4 text-emerald-600" />
                <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                  Insert
                  <br />
                  Citation <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'insertCitation' && (
                <div className="absolute top-14 start-0 z-40 w-64 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {citations.length === 0 ? (
                    <div className="px-3 py-2 text-[11px] text-slate-400">No sources saved in this document yet.</div>
                  ) : (
                    <div className="max-h-48 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
                      {citations.map((cit) => (
                        <button
                          key={cit.id}
                          type="button"
                          onClick={() => {
                            onInsertInlineCitation(cit);
                            closeMenus();
                          }}
                          className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                        >
                          <div className="font-medium truncate">{cit.authors} ({cit.year})</div>
                          <div className="text-[10px] text-slate-400 truncate">{cit.title}</div>
                        </button>
                      ))}
                    </div>
                  )}
                  <div className="my-1 border-t border-slate-100 dark:border-slate-800" />
                  <button
                    type="button"
                    onClick={() => {
                      onOpenManageSources();
                      closeMenus();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-blue-600 font-medium"
                  >
                    + Add New Source...
                  </button>
                </div>
              )}
            </div>

            {/* Manage Sources / Style / Bibliography */}
            <div className="flex flex-col justify-center gap-0.5">
              <button
                type="button"
                onClick={onOpenManageSources}
                className="flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                title="Manage Citation Sources"
              >
                <SlidersHorizontal className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                <span className="text-[11px] whitespace-nowrap">Manage Sources ({citations.length})</span>
              </button>

              <label className="flex items-center gap-1 px-1.5 py-0.5">
                <span className="text-[11px] text-slate-600 dark:text-slate-300">Style:</span>
                <select
                  aria-label="Citation Style"
                  value={citationStyle}
                  onChange={(e) => onChangeCitationStyle(e.target.value as CitationStyleName)}
                  className="h-5 px-1 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-[11px]"
                >
                  <option value="APA">APA</option>
                  <option value="IEEE">IEEE</option>
                  <option value="Vancouver">Vancouver</option>
                  <option value="Springer">Springer</option>
                  <option value="MLA">MLA</option>
                  <option value="Chicago">Chicago</option>
                  <option value="Harvard">Harvard</option>
                </select>
              </label>

              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('bibliography')}
                  className="w-full flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                >
                  <BookMarked className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                  <span className="text-[11px] flex items-center gap-1 whitespace-nowrap">
                    Bibliography <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                  </span>
                </button>
                {openMenu === 'bibliography' && (
                  <div className="absolute top-6 start-0 z-40 w-48 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button type="button" onClick={() => { onInsertBibliographySection('Bibliography'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Insert Bibliography</button>
                    <button type="button" onClick={() => { onInsertBibliographySection('References'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Insert References</button>
                    <button type="button" onClick={() => { onInsertBibliographySection('Works Cited'); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800">Insert Works Cited</button>
                    <div className="my-1 border-t border-slate-100 dark:border-slate-800" />
                    <button type="button" onClick={() => { exportBibtexFile(title, citations); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-1.5"><Download className="w-3 h-3" /> Export BibTeX (.bib)</button>
                    <button type="button" onClick={() => { exportRisFile(title, citations); closeMenus(); }} className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-1.5"><Download className="w-3 h-3" /> Export RIS (.ris)</button>
                  </div>
                )}
              </div>
            </div>

            {/* Change Provider */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('provider')}
                className="h-full flex flex-col items-center justify-center px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title={`Active Provider: ${citationProvider}`}
              >
                <ArrowLeftRight className="w-4 h-4 text-blue-600" />
                <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                  Change
                  <br />
                  Provider <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'provider' && (
                <div className="absolute top-14 end-0 z-40 w-44 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {(['Word Built-in', 'Mendeley Cite', 'Zotero', 'EndNote'] as CitationProviderName[]).map((p) => (
                    <button
                      key={p}
                      type="button"
                      onClick={() => {
                        onChangeCitationProvider(p);
                        onStatusNote(`Switched citation provider to ${p}.`);
                        if (p === 'Mendeley Cite') onOpenMendeleyCite();
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between"
                    >
                      <span>{p}</span>
                      {citationProvider === p && <Check className="w-3 h-3 text-blue-600" />}
                    </button>
                  ))}
                </div>
              )}
            </div>
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Citations &amp; Bibliography</div>
        </div>

        {/* 4. CAPTIONS GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <button
              type="button"
              onClick={onOpenCaptionDialog}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Insert Figure / Table / Equation Caption"
            >
              <ImagePlus className="w-4 h-4 text-blue-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                Insert
                <br />
                Caption
              </span>
            </button>

            <div className="flex flex-col justify-center gap-0.5">
              <button
                type="button"
                onClick={onInsertTableOfFigures}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                title="Insert Table of Figures & Tables"
              >
                <ListOrdered className="w-3 h-3 text-slate-600 dark:text-slate-300 shrink-0" />
                <span className="text-[10.5px] whitespace-nowrap">Table of Figures</span>
              </button>
              <button
                type="button"
                onClick={onUpdateTableOfFigures}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                title="Update Table of Figures"
              >
                <RefreshCw className="w-3 h-3 text-slate-400 shrink-0" />
                <span className="text-[10.5px] whitespace-nowrap">Update Table</span>
              </button>
              <button
                type="button"
                onClick={onOpenCrossReference}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                title="Insert Cross-reference link"
              >
                <Link2 className="w-3 h-3 text-red-500 shrink-0" />
                <span className="text-[10.5px] whitespace-nowrap">Cross-ref</span>
              </button>
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Captions</div>
        </div>

        {/* 5. INDEX GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <button
              type="button"
              onClick={onOpenMarkIndexEntry}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Mark selected term as an Index entry"
            >
              <BookmarkPlus className="w-4 h-4 text-emerald-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                Mark
                <br />
                Entry
              </span>
            </button>

            <div className="flex flex-col justify-center gap-0.5">
              <button
                type="button"
                onClick={onInsertIndex}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                title="Insert alphabetical Index block"
              >
                <FileText className="w-3 h-3 text-slate-600 dark:text-slate-300 shrink-0" />
                <span className="text-[10.5px] whitespace-nowrap">Insert Index</span>
              </button>
              <button
                type="button"
                onClick={onUpdateIndex}
                className="flex items-center gap-1 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start"
                title="Update existing Index"
              >
                <RefreshCw className="w-3 h-3 text-slate-400 shrink-0" />
                <span className="text-[10.5px] whitespace-nowrap">Update Index</span>
              </button>
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Index</div>
        </div>

        {/* 6. TABLE OF AUTHORITIES GROUP */}
        <div className="flex flex-col justify-between px-1 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <button
              type="button"
              onClick={onOpenMarkAuthority}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Mark legal/authoritative citation"
            >
              <Scale className="w-4 h-4 text-emerald-600" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                Mark
                <br />
                Citation
              </span>
            </button>

            <div className="flex flex-col justify-center gap-1">
              <button
                type="button"
                onClick={onInsertTableOfAuthorities}
                className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Insert Table of Authorities"
              >
                <FileText className="w-3.5 h-3.5 text-red-600" />
              </button>
              <button
                type="button"
                onClick={onUpdateTableOfAuthorities}
                className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Update Table of Authorities"
              >
                <RefreshCw className="w-3.5 h-3.5 text-slate-400" />
              </button>
            </div>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Authorities</div>
        </div>

        {/* 7. CITE WITH MENDELEY GROUP */}
        <div className="flex flex-col justify-between ps-1">
          <div className="flex items-stretch flex-1">
            <button
              type="button"
              onClick={onOpenMendeleyCite}
              className="flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Open Mendeley / Reference Library Cite Panel"
            >
              <div className="w-5 h-5 rounded-full bg-[#b91c1c] text-white flex items-center justify-center font-bold text-[10px] shadow-xs">
                M
              </div>
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                Mendeley
                <br />
                Cite
              </span>
            </button>
          </div>
          <div className="text-[9.5px] text-slate-400 text-center pt-0.5">Mendeley</div>
        </div>
      </div>
    </div>
  );
};

/* ---------- FOOTNOTE & ENDNOTE OPTIONS MODAL ---------- */
interface FootnoteOptionsModalProps {
  open: boolean;
  onInsertNote: (kind: 'footnote' | 'endnote', format: '1,2,3' | 'i,ii,iii' | 'a,b,c', text: string) => void;
  onClose: () => void;
}

export const FootnoteOptionsModal: React.FC<FootnoteOptionsModalProps> = ({
  open,
  onInsertNote,
  onClose,
}) => {
  const [kind, setKind] = useState<'footnote' | 'endnote'>('footnote');
  const [format, setFormat] = useState<'1,2,3' | 'i,ii,iii' | 'a,b,c'>('1,2,3');
  const [noteText, setNoteText] = useState('');

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="w-full max-w-sm bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-2xl overflow-hidden text-xs">
        <div className="flex items-center justify-between px-4 py-2.5 bg-slate-50 dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800">
          <span className="font-semibold text-sm">Footnote and Endnote</span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div className="space-y-1.5">
            <div className="font-medium text-slate-600 dark:text-slate-300">Location</div>
            <div className="flex items-center gap-6">
              <label className="flex items-center gap-1.5 cursor-pointer">
                <input type="radio" checked={kind === 'footnote'} onChange={() => setKind('footnote')} />
                <span>Footnotes (Bottom of page)</span>
              </label>
              <label className="flex items-center gap-1.5 cursor-pointer">
                <input type="radio" checked={kind === 'endnote'} onChange={() => setKind('endnote')} />
                <span>Endnotes (End of document)</span>
              </label>
            </div>
          </div>

          <div className="space-y-1">
            <label className="block font-medium text-slate-600 dark:text-slate-300">Number format:</label>
            <select
              value={format}
              onChange={(e) => setFormat(e.target.value as '1,2,3' | 'i,ii,iii' | 'a,b,c')}
              className="w-full h-7 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
            >
              <option value="1,2,3">1, 2, 3, ...</option>
              <option value="i,ii,iii">i, ii, iii, ...</option>
              <option value="a,b,c">a, b, c, ...</option>
            </select>
          </div>

          <div className="space-y-1">
            <label className="block font-medium text-slate-600 dark:text-slate-300">Note text:</label>
            <textarea
              rows={2}
              value={noteText}
              onChange={(e) => setNoteText(e.target.value)}
              placeholder="Enter note explanation or archival source..."
              className="w-full p-2 rounded border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            />
          </div>

          <div className="flex justify-end gap-2 pt-2 border-t border-slate-200 dark:border-slate-800">
            <button type="button" onClick={onClose} className="px-3.5 py-1.5 rounded border border-slate-300 dark:border-slate-700">
              Cancel
            </button>
            <button
              type="button"
              onClick={() => {
                onInsertNote(kind, format, noteText.trim() || 'Explanatory note.');
                setNoteText('');
                onClose();
              }}
              className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium"
            >
              Insert
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

/* ---------- INSERT CAPTION MODAL ---------- */
interface InsertCaptionModalProps {
  open: boolean;
  html: string;
  onInsertCaption: (captionHtml: string) => void;
  onClose: () => void;
}

export const InsertCaptionModal: React.FC<InsertCaptionModalProps> = ({
  open,
  html,
  onInsertCaption,
  onClose,
}) => {
  const [label, setLabel] = useState<'Figure' | 'Table' | 'Equation'>('Figure');
  const [captionText, setCaptionText] = useState('');

  const nextNum = useMemo(() => {
    const matches = html.match(new RegExp(`${label}\\s+\\d+`, 'gi')) || [];
    return matches.length + 1;
  }, [html, label]);

  if (!open) return null;

  const preview = `${label} ${nextNum}${captionText.trim() ? `: ${captionText.trim()}` : ''}`;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="w-full max-w-sm bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-2xl overflow-hidden text-xs">
        <div className="flex items-center justify-between px-4 py-2.5 bg-slate-50 dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800">
          <span className="font-semibold text-sm">Caption</span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div>
            <label className="block font-medium mb-1">Caption preview:</label>
            <div className="px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-semibold">
              {preview}
            </div>
          </div>

          <div>
            <label className="block font-medium mb-1">Description (optional):</label>
            <input
              type="text"
              value={captionText}
              onChange={(e) => setCaptionText(e.target.value)}
              placeholder="e.g. Empirical model convergence across iterations"
              className="w-full h-8 px-2.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
            />
          </div>

          <div>
            <label className="block font-medium mb-1">Label:</label>
            <select
              value={label}
              onChange={(e) => setLabel(e.target.value as 'Figure' | 'Table' | 'Equation')}
              className="w-full h-7 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
            >
              <option value="Figure">Figure</option>
              <option value="Table">Table</option>
              <option value="Equation">Equation</option>
            </select>
          </div>

          <div className="flex justify-end gap-2 pt-2 border-t border-slate-200 dark:border-slate-800">
            <button type="button" onClick={onClose} className="px-3.5 py-1.5 rounded border border-slate-300 dark:border-slate-700">
              Cancel
            </button>
            <button
              type="button"
              onClick={() => {
                onInsertCaption(
                  `<p class="doc-caption" data-caption-label="${label}" style="font-size:0.85em;font-style:italic;color:#475569;text-align:center;margin:6px 0 12px;"><strong>${label} ${nextNum}</strong>${
                    captionText.trim() ? `: ${captionText.trim()}` : ''
                  }</p><p></p>`
                );
                setCaptionText('');
                onClose();
              }}
              className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium"
            >
              OK
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

/* ---------- CROSS-REFERENCE MODAL ---------- */
interface CrossReferenceModalProps {
  open: boolean;
  html: string;
  footnotesCount: number;
  onInsertReference: (refHtml: string) => void;
  onClose: () => void;
}

export const CrossReferenceModal: React.FC<CrossReferenceModalProps> = ({
  open,
  html,
  footnotesCount,
  onInsertReference,
  onClose,
}) => {
  const [refType, setRefType] = useState<'Heading' | 'Bookmark' | 'Figure' | 'Table' | 'Footnote'>('Heading');

  const items = useMemo(() => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<div>${html}</div>`, 'text/html');
    if (refType === 'Heading') {
      return Array.from(doc.querySelectorAll('h1, h2, h3, h4')).map((el, i) => ({
        id: `heading-${i}`,
        label: el.textContent?.trim() || `Heading ${i + 1}`,
        insertText: `See Section "${el.textContent?.trim() || `Heading ${i + 1}`}"`,
      }));
    }
    if (refType === 'Bookmark') {
      return Array.from(doc.querySelectorAll('[data-bookmark]')).map((el, i) => ({
        id: el.getAttribute('id') || `bm-${i}`,
        label: el.getAttribute('data-bookmark') || el.textContent?.trim() || `Bookmark ${i + 1}`,
        insertText: `[Bookmark: ${el.getAttribute('data-bookmark') || el.textContent?.trim()}]`,
      }));
    }
    if (refType === 'Figure' || refType === 'Table') {
      return Array.from(doc.querySelectorAll('.doc-caption, figcaption, p'))
        .map((n) => n.textContent?.trim() || '')
        .filter((t) => new RegExp(`^${refType}\\s+\\d+`, 'i').test(t))
        .map((t, i) => ({
          id: `cap-${i}`,
          label: t,
          insertText: `(${t.split(':')[0]})`,
        }));
    }
    return Array.from({ length: footnotesCount }, (_, i) => ({
      id: `fn-${i + 1}`,
      label: `Footnote [${i + 1}]`,
      insertText: `(see Footnote ${i + 1})`,
    }));
  }, [html, refType, footnotesCount]);

  const [selectedIdx, setSelectedIdx] = useState(0);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="w-full max-w-md bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-2xl overflow-hidden text-xs">
        <div className="flex items-center justify-between px-4 py-2.5 bg-slate-50 dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800">
          <span className="font-semibold text-sm">Cross-reference</span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div>
            <label className="block font-medium mb-1">Reference type:</label>
            <select
              value={refType}
              onChange={(e) => {
                setRefType(e.target.value as typeof refType);
                setSelectedIdx(0);
              }}
              className="w-full h-7 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
            >
              <option value="Heading">Heading</option>
              <option value="Bookmark">Bookmark</option>
              <option value="Footnote">Footnote</option>
              <option value="Figure">Figure</option>
              <option value="Table">Table</option>
            </select>
          </div>

          <div>
            <div className="font-medium mb-1">For which {refType.toLowerCase()}:</div>
            <div className="h-36 overflow-y-auto border border-slate-300 dark:border-slate-700 rounded p-1 space-y-0.5">
              {items.length === 0 ? (
                <div className="text-slate-400 p-3 text-center">No {refType.toLowerCase()} items found in document.</div>
              ) : (
                items.map((item, idx) => (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => setSelectedIdx(idx)}
                    className={`w-full text-start px-2.5 py-1 rounded truncate ${
                      selectedIdx === idx ? 'bg-blue-600 text-white' : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                    }`}
                  >
                    {item.label}
                  </button>
                ))
              )}
            </div>
          </div>

          <div className="flex justify-end gap-2 pt-2 border-t border-slate-200 dark:border-slate-800">
            <button type="button" onClick={onClose} className="px-3.5 py-1.5 rounded border border-slate-300 dark:border-slate-700">
              Close
            </button>
            <button
              type="button"
              disabled={!items[selectedIdx]}
              onClick={() => {
                const chosen = items[selectedIdx];
                if (!chosen) return;
                onInsertReference(`<span style="color:#1d4ed8;text-decoration:underline;">${chosen.insertText}</span> `);
                onClose();
              }}
              className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium disabled:opacity-45"
            >
              Insert
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

/* ---------- MARK INDEX ENTRY MODAL ---------- */
interface MarkIndexEntryModalProps {
  open: boolean;
  initialEntry: string;
  onMarkEntry: (mainEntry: string, subEntry: string) => void;
  onClose: () => void;
}

export const MarkIndexEntryModal: React.FC<MarkIndexEntryModalProps> = ({
  open,
  initialEntry,
  onMarkEntry,
  onClose,
}) => {
  const [mainEntry, setMainEntry] = useState(initialEntry);
  const [subEntry, setSubEntry] = useState('');

  React.useEffect(() => {
    if (open) setMainEntry(initialEntry);
  }, [open, initialEntry]);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="w-full max-w-sm bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-2xl overflow-hidden text-xs">
        <div className="flex items-center justify-between px-4 py-2.5 bg-slate-50 dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800">
          <span className="font-semibold text-sm">Mark Index Entry</span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div>
            <label className="block font-medium mb-1">Main entry:</label>
            <input
              type="text"
              value={mainEntry}
              onChange={(e) => setMainEntry(e.target.value)}
              placeholder="e.g. Econometrics"
              className="w-full h-8 px-2.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
            />
          </div>
          <div>
            <label className="block font-medium mb-1">Subentry (optional):</label>
            <input
              type="text"
              value={subEntry}
              onChange={(e) => setSubEntry(e.target.value)}
              placeholder="e.g. Panel regression"
              className="w-full h-8 px-2.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
            />
          </div>
          <div className="flex justify-end gap-2 pt-2 border-t border-slate-200 dark:border-slate-800">
            <button type="button" onClick={onClose} className="px-3.5 py-1.5 rounded border border-slate-300 dark:border-slate-700">
              Cancel
            </button>
            <button
              type="button"
              disabled={!mainEntry.trim()}
              onClick={() => {
                onMarkEntry(mainEntry.trim(), subEntry.trim());
                setSubEntry('');
                onClose();
              }}
              className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium disabled:opacity-45"
            >
              Mark
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

/* ---------- MARK TABLE OF AUTHORITIES CITATION MODAL ---------- */
interface MarkAuthorityModalProps {
  open: boolean;
  initialText: string;
  onMarkAuthority: (text: string, category: string) => void;
  onClose: () => void;
}

export const MarkAuthorityModal: React.FC<MarkAuthorityModalProps> = ({
  open,
  initialText,
  onMarkAuthority,
  onClose,
}) => {
  const [citeText, setCiteText] = useState(initialText);
  const [category, setCategory] = useState('Cases');

  React.useEffect(() => {
    if (open) setCiteText(initialText);
  }, [open, initialText]);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="w-full max-w-sm bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-2xl overflow-hidden text-xs">
        <div className="flex items-center justify-between px-4 py-2.5 bg-slate-50 dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800">
          <span className="font-semibold text-sm">Mark Citation (Table of Authorities)</span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div>
            <label className="block font-medium mb-1">Selected / Authority citation:</label>
            <input
              type="text"
              value={citeText}
              onChange={(e) => setCiteText(e.target.value)}
              placeholder="e.g. Article 14, OECD Model Convention (2024)"
              className="w-full h-8 px-2.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
            />
          </div>
          <div>
            <label className="block font-medium mb-1">Category:</label>
            <select
              value={category}
              onChange={(e) => setCategory(e.target.value)}
              className="w-full h-7 px-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
            >
              <option value="Cases">Cases</option>
              <option value="Statutes">Statutes</option>
              <option value="Other Authorities">Other Authorities</option>
              <option value="Rules">Rules</option>
              <option value="Treatises">Treatises</option>
              <option value="Regulations">Regulations</option>
            </select>
          </div>
          <div className="flex justify-end gap-2 pt-2 border-t border-slate-200 dark:border-slate-800">
            <button type="button" onClick={onClose} className="px-3.5 py-1.5 rounded border border-slate-300 dark:border-slate-700">
              Cancel
            </button>
            <button
              type="button"
              disabled={!citeText.trim()}
              onClick={() => {
                onMarkAuthority(citeText.trim(), category);
                onClose();
              }}
              className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium disabled:opacity-45"
            >
              Mark
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

/* ---------- MENDELEY CITE MODAL ---------- */
interface MendeleyCiteModalProps {
  open: boolean;
  citations: DocxCitation[];
  citationStyle: CitationStyleName;
  onInsertCitation: (cit: DocxCitation) => void;
  onOpenManageSources: () => void;
  onInsertBibliography: () => void;
  onClose: () => void;
}

export const MendeleyCiteModal: React.FC<MendeleyCiteModalProps> = ({
  open,
  citations,
  citationStyle,
  onInsertCitation,
  onOpenManageSources,
  onInsertBibliography,
  onClose,
}) => {
  const [search, setSearch] = useState('');

  if (!open) return null;

  const filtered = citations.filter(
    (c) =>
      !search.trim() ||
      c.title.toLowerCase().includes(search.toLowerCase()) ||
      c.authors.toLowerCase().includes(search.toLowerCase()) ||
      c.year.includes(search)
  );

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/45 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="w-full max-w-md bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-md shadow-2xl overflow-hidden text-xs">
        <div className="flex items-center justify-between px-4 py-2.5 bg-[#b91c1c] text-white">
          <div className="flex items-center gap-2 font-semibold text-sm">
            <span className="w-5 h-5 rounded-full bg-white text-[#b91c1c] flex items-center justify-center font-bold text-xs">
              M
            </span>
            <span>Mendeley Cite ({citationStyle})</span>
          </div>
          <button type="button" onClick={onClose} className="text-white/80 hover:text-white">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute start-2.5 top-2.5" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search your reference library..."
              className="w-full h-8 ps-8 pe-3 rounded border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            />
          </div>

          <div className="max-h-60 overflow-y-auto border border-slate-200 dark:border-slate-700 rounded divide-y divide-slate-100 dark:divide-slate-800">
            {filtered.length === 0 ? (
              <div className="p-4 text-center text-slate-400">
                No matching references. Add sources via Manage Sources.
              </div>
            ) : (
              filtered.map((c) => (
                <div key={c.id} className="p-2.5 flex items-center justify-between gap-2 hover:bg-slate-50 dark:hover:bg-slate-800/60">
                  <div className="min-w-0">
                    <div className="font-semibold truncate">{c.title}</div>
                    <div className="text-[11px] text-slate-500 truncate">
                      {c.authors} · {c.year} {c.source ? `· ${c.source}` : ''}
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => onInsertCitation(c)}
                    className="px-2.5 py-1 rounded bg-[#b91c1c] text-white font-medium shrink-0"
                  >
                    Insert
                  </button>
                </div>
              ))
            )}
          </div>

          <div className="flex items-center justify-between pt-2 border-t border-slate-200 dark:border-slate-800">
            <button
              type="button"
              onClick={() => {
                onClose();
                onOpenManageSources();
              }}
              className="flex items-center gap-1 px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700"
            >
              <Plus className="w-3.5 h-3.5" />
              Add Source
            </button>
            <button
              type="button"
              onClick={() => {
                onInsertBibliography();
                onClose();
              }}
              className="px-3 py-1.5 rounded bg-slate-900 dark:bg-blue-600 text-white font-medium"
            >
              Insert Bibliography
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
