import React, { useMemo, useState } from 'react';
import {
  Mail,
  Tag,
  FileSpreadsheet,
  Users,
  UserCheck,
  Highlighter,
  Contact,
  MessageSquareQuote,
  TableProperties,
  ChevronDown,
  GitBranch,
  ArrowLeftRight,
  RefreshCw,
  ChevronsLeft,
  ChevronLeft,
  ChevronRight,
  ChevronsRight,
  Search,
  CheckCircle2,
  Send,
  X,
  Plus,
  Trash2,
  Printer,
  Download,
  FileText,
  Sparkles,
  AlertTriangle,
} from 'lucide-react';
import type { DocumentSummary } from '../../types/office';

export type MailMergeDocType =
  | 'Letters'
  | 'E-mail Messages'
  | 'Envelopes'
  | 'Labels'
  | 'Directory'
  | 'Normal Word Document';

export interface RecipientRecord {
  id: string;
  included: boolean;
  values: Record<string, string>;
}

export interface FieldMapping {
  title: string;
  firstName: string;
  lastName: string;
  organization: string;
  address: string;
  city: string;
  country: string;
  email: string;
}

export const DEFAULT_FIELD_MAPPING: FieldMapping = {
  title: 'Title',
  firstName: 'First_Name',
  lastName: 'Last_Name',
  organization: 'Organization',
  address: 'Address',
  city: 'City',
  country: 'Country',
  email: 'Email',
};

export const SAMPLE_RECIPIENT_COLS = [
  'Title',
  'First_Name',
  'Last_Name',
  'Organization',
  'Address',
  'City',
  'Country',
  'Email',
];

export const SAMPLE_RECIPIENTS: RecipientRecord[] = [
  {
    id: 'rec-1',
    included: true,
    values: {
      Title: 'Dr.',
      First_Name: 'Amina',
      Last_Name: 'Benali',
      Organization: 'Algiers Institute of Economics',
      Address: '14 Rue Didouche Mourad',
      City: 'Algiers',
      Country: 'Algeria',
      Email: 'a.benali@aie-research.dz',
    },
  },
  {
    id: 'rec-2',
    included: true,
    values: {
      Title: 'Prof.',
      First_Name: 'Karim',
      Last_Name: 'Mansouri',
      Organization: 'Oran Digital Policy Lab',
      Address: '88 Boulevard Millenium',
      City: 'Oran',
      Country: 'Algeria',
      Email: 'k.mansouri@odpl.org',
    },
  },
  {
    id: 'rec-3',
    included: true,
    values: {
      Title: 'Ms.',
      First_Name: 'Lina',
      Last_Name: 'Haddad',
      Organization: 'Constantine Tech Forum',
      Address: '27 Avenue Aouati Mostefa',
      City: 'Constantine',
      Country: 'Algeria',
      Email: 'lina.haddad@ctf.io',
    },
  },
];

interface WordMailingsRibbonProps {
  mergeType: MailMergeDocType;
  xlsxDocs: DocumentSummary[];
  mergeSheetId: string;
  recipients: RecipientRecord[];
  recipientCols: string[];
  highlightMergeFields: boolean;
  previewMergeMode: boolean;
  activeRecordIdx: number;
  onChangeMergeType: (type: MailMergeDocType) => void;
  onSelectExcelSource: (docId: string) => void;
  onOpenEnvelopes: () => void;
  onOpenLabels: () => void;
  onNewRecipientList: () => void;
  onLoadSampleRecipients: () => void;
  onOpenEditRecipients: () => void;
  onOpenWizard: () => void;
  onToggleHighlightFields: () => void;
  onInsertAddressBlock: () => void;
  onInsertGreetingLine: () => void;
  onInsertMergeField: (fieldName: string) => void;
  onOpenRuleModal: (ruleKind: 'if' | 'next' | 'ask' | 'bookmark') => void;
  onOpenMatchFields: () => void;
  onUpdateLabels: () => void;
  onTogglePreviewResults: () => void;
  onChangeRecordIdx: (idx: number) => void;
  onOpenFindRecipient: () => void;
  onCheckForErrors: () => void;
  onFinishEditIndividual: () => void;
  onFinishPrint: () => void;
  onFinishExportDocx: () => void;
  onFinishPreviewAll: () => void;
  onStatusNote: (msg: string) => void;
}

type MailingsMenuKey =
  | null
  | 'startMerge'
  | 'selectRecipients'
  | 'insertField'
  | 'rules'
  | 'finish';

export const WordMailingsRibbon: React.FC<WordMailingsRibbonProps> = ({
  mergeType,
  xlsxDocs,
  mergeSheetId,
  recipients,
  recipientCols,
  highlightMergeFields,
  previewMergeMode,
  activeRecordIdx,
  onChangeMergeType,
  onSelectExcelSource,
  onOpenEnvelopes,
  onOpenLabels,
  onNewRecipientList,
  onLoadSampleRecipients,
  onOpenEditRecipients,
  onOpenWizard,
  onToggleHighlightFields,
  onInsertAddressBlock,
  onInsertGreetingLine,
  onInsertMergeField,
  onOpenRuleModal,
  onOpenMatchFields,
  onUpdateLabels,
  onTogglePreviewResults,
  onChangeRecordIdx,
  onOpenFindRecipient,
  onCheckForErrors,
  onFinishEditIndividual,
  onFinishPrint,
  onFinishExportDocx,
  onFinishPreviewAll,
  onStatusNote,
}) => {
  const [openMenu, setOpenMenu] = useState<MailingsMenuKey>(null);

  const toggleMenu = (k: MailingsMenuKey) => setOpenMenu((prev) => (prev === k ? null : k));
  const closeMenus = () => setOpenMenu(null);

  const includedRecipients = useMemo(
    () => recipients.filter((r) => r.included),
    [recipients]
  );
  const totalRecords = includedRecipients.length;
  const hasRecipients = totalRecords > 0;
  const clampedRecordDisplay = hasRecipients
    ? Math.min(Math.max(1, activeRecordIdx + 1), totalRecords)
    : 0;

  const availableFields = recipientCols.length > 0 ? recipientCols : SAMPLE_RECIPIENT_COLS;

  const requireRecipientsOr = (action: () => void) => {
    if (!hasRecipients) {
      onStatusNote('Select or create recipients first (Start Mail Merge → Select Recipients).');
      return;
    }
    action();
  };

  return (
    <div className="w-full">
      <div className="flex flex-wrap items-stretch gap-0.5 text-[11px]">
        {/* 1. CREATE GROUP */}
        <div className="flex flex-col justify-between pe-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            <button
              type="button"
              onClick={() => {
                closeMenus();
                onOpenEnvelopes();
              }}
              className="flex flex-col items-center justify-center px-2 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Create and insert a formatted Envelope"
            >
              <Mail className="w-4 h-4 text-slate-700 dark:text-slate-200" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">Envelopes</span>
            </button>

            <button
              type="button"
              onClick={() => {
                closeMenus();
                onOpenLabels();
              }}
              className="flex flex-col items-center justify-center px-2 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
              title="Create and insert a sheet of Mailing Labels"
            >
              <Tag className="w-4 h-4 text-sky-600 dark:text-sky-400" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">Labels</span>
            </button>
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Create</div>
        </div>

        {/* 2. START MAIL MERGE GROUP */}
        <div className="flex flex-col justify-between px-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            {/* Start Mail Merge */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('startMerge')}
                className="h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                title={`Current merge type: ${mergeType}`}
              >
                <FileText className="w-4 h-4 text-sky-600 dark:text-sky-400" />
                <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                  Start Mail
                  <br />
                  Merge <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'startMerge' && (
                <div className="absolute top-13 start-0 z-40 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  {(
                    [
                      'Letters',
                      'E-mail Messages',
                      'Envelopes',
                      'Labels',
                      'Directory',
                      'Normal Word Document',
                    ] as MailMergeDocType[]
                  ).map((kind) => (
                    <button
                      key={kind}
                      type="button"
                      onClick={() => {
                        onChangeMergeType(kind);
                        if (kind === 'Envelopes') onOpenEnvelopes();
                        if (kind === 'Labels') onOpenLabels();
                        closeMenus();
                      }}
                      className={`w-full text-start px-3 py-1.5 flex items-center justify-between hover:bg-slate-100 dark:hover:bg-slate-800 ${
                        mergeType === kind ? 'bg-blue-50 dark:bg-blue-950/40 text-blue-700 dark:text-blue-300 font-semibold' : ''
                      }`}
                    >
                      <span>{kind}</span>
                      {mergeType === kind && <span className="text-[10px]">✓</span>}
                    </button>
                  ))}
                  <div className="my-1 border-t border-slate-100 dark:border-slate-800" />
                  <button
                    type="button"
                    onClick={() => {
                      closeMenus();
                      onOpenWizard();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 text-blue-600 dark:text-blue-400 font-medium"
                  >
                    Step-by-Step Mail Merge Wizard...
                  </button>
                </div>
              )}
            </div>

            {/* Select Recipients */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('selectRecipients')}
                className={`h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${
                  hasRecipients ? 'bg-blue-50/70 dark:bg-blue-950/30' : ''
                }`}
                title="Select recipient list or Excel data source"
              >
                <Users className="w-4 h-4 text-sky-600 dark:text-sky-400" />
                <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                  Select
                  <br />
                  Recipients <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'selectRecipients' && (
                <div className="absolute top-13 start-0 z-40 w-64 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button
                    type="button"
                    onClick={() => {
                      closeMenus();
                      onNewRecipientList();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
                  >
                    <Plus className="w-3.5 h-3.5 text-blue-600" />
                    <div>
                      <div className="font-medium">Type a New List...</div>
                      <div className="text-[10px] text-slate-400">Create recipients table directly</div>
                    </div>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      closeMenus();
                      onLoadSampleRecipients();
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
                  >
                    <Sparkles className="w-3.5 h-3.5 text-emerald-600" />
                    <div>
                      <div className="font-medium">Load Sample Contact List</div>
                      <div className="text-[10px] text-slate-400">3 sample contacts ready to merge</div>
                    </div>
                  </button>
                  <div className="my-1 border-t border-slate-100 dark:border-slate-800" />
                  <div className="px-3 py-1 text-[10px] uppercase tracking-wide text-slate-400 font-semibold">
                    Use Workspace Excel Sheet
                  </div>
                  {xlsxDocs.length === 0 ? (
                    <div className="px-3 py-1.5 text-[10.5px] text-slate-400 italic">
                      No spreadsheets found in workspace
                    </div>
                  ) : (
                    xlsxDocs.map((sheetDoc) => (
                      <button
                        key={sheetDoc.id}
                        type="button"
                        onClick={() => {
                          onSelectExcelSource(sheetDoc.id);
                          closeMenus();
                        }}
                        className={`w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between gap-2 ${
                          mergeSheetId === sheetDoc.id ? 'bg-blue-50 dark:bg-blue-950/40 text-blue-700 font-medium' : ''
                        }`}
                      >
                        <span className="flex items-center gap-1.5 truncate">
                          <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                          <span className="truncate">{sheetDoc.title}</span>
                        </span>
                        {mergeSheetId === sheetDoc.id && <span className="text-[10px]">✓</span>}
                      </button>
                    ))
                  )}
                </div>
              )}
            </div>

            {/* Edit Recipient List */}
            <button
              type="button"
              onClick={() => {
                closeMenus();
                onOpenEditRecipients();
              }}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${
                !hasRecipients ? 'opacity-55' : ''
              }`}
              title={
                hasRecipients
                  ? `Edit Recipient List (${totalRecords} selected)`
                  : 'Open Recipient List manager'
              }
            >
              <UserCheck className="w-4 h-4 text-slate-600 dark:text-slate-300" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                Edit
                <br />
                Recipient List
              </span>
            </button>
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Start Mail Merge</div>
        </div>

        {/* 3. WRITE & INSERT FIELDS GROUP */}
        <div className="flex flex-col justify-between px-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-0.5">
            {/* Highlight Merge Fields */}
            <button
              type="button"
              onClick={() => {
                closeMenus();
                onToggleHighlightFields();
              }}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${
                highlightMergeFields
                  ? 'bg-blue-100 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300'
                  : !hasRecipients
                  ? 'opacity-55'
                  : ''
              }`}
              title="Highlight all merge fields in the document"
            >
              <Highlighter className="w-4 h-4 text-slate-600 dark:text-slate-300" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                Highlight
                <br />
                Merge Fields
              </span>
            </button>

            {/* Address Block */}
            <button
              type="button"
              onClick={() => {
                closeMenus();
                onInsertAddressBlock();
              }}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${
                !hasRecipients ? 'opacity-55' : ''
              }`}
              title="Insert recipient Address Block placeholders"
            >
              <Contact className="w-4 h-4 text-slate-600 dark:text-slate-300" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                Address
                <br />
                Block
              </span>
            </button>

            {/* Greeting Line */}
            <button
              type="button"
              onClick={() => {
                closeMenus();
                onInsertGreetingLine();
              }}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${
                !hasRecipients ? 'opacity-55' : ''
              }`}
              title="Insert Greeting Line placeholder (e.g. Dear Title Last_Name,)"
            >
              <MessageSquareQuote className="w-4 h-4 text-slate-600 dark:text-slate-300" />
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                Greeting
                <br />
                Line
              </span>
            </button>

            {/* Insert Merge Field */}
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('insertField')}
                className={`h-full flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${
                  !hasRecipients ? 'opacity-55' : ''
                }`}
                title="Insert Merge Field at cursor"
              >
                <TableProperties className="w-4 h-4 text-slate-600 dark:text-slate-300" />
                <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                  Insert Merge
                  <br />
                  Field <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'insertField' && (
                <div className="absolute top-13 start-0 z-40 w-48 max-h-64 overflow-y-auto py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <div className="px-3 py-1 text-[10px] font-semibold uppercase tracking-wide text-slate-400">
                    Available Fields
                  </div>
                  {availableFields.map((col) => (
                    <button
                      key={col}
                      type="button"
                      onClick={() => {
                        onInsertMergeField(col);
                        closeMenus();
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between"
                    >
                      <span>{col}</span>
                      <span className="text-[10px] font-mono text-slate-400">{`{{${col}}}`}</span>
                    </button>
                  ))}
                </div>
              )}
            </div>

            {/* Stacked column: Rules, Match Fields, Update Labels */}
            <div className="flex flex-col justify-center gap-0.5 ps-0.5">
              <div className="relative">
                <button
                  type="button"
                  onClick={() => toggleMenu('rules')}
                  className={`w-full flex items-center gap-1 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start ${
                    !hasRecipients ? 'opacity-55' : ''
                  }`}
                  title="Insert Mail Merge conditional or flow rule"
                >
                  <GitBranch className="w-3 h-3 text-slate-500 shrink-0" />
                  <span className="text-[10.5px] whitespace-nowrap flex items-center gap-0.5">
                    Rules <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                  </span>
                </button>
                {openMenu === 'rules' && (
                  <div className="absolute top-6 start-0 z-40 w-44 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                    <button
                      type="button"
                      onClick={() => {
                        closeMenus();
                        onOpenRuleModal('if');
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      If...Then...Else...
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        closeMenus();
                        onOpenRuleModal('next');
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Next Record
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        closeMenus();
                        onOpenRuleModal('ask');
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Fill-in / Ask...
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        closeMenus();
                        onOpenRuleModal('bookmark');
                      }}
                      className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      Set Bookmark...
                    </button>
                  </div>
                )}
              </div>

              <button
                type="button"
                onClick={() => {
                  closeMenus();
                  onOpenMatchFields();
                }}
                className={`flex items-center gap-1 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start ${
                  !hasRecipients ? 'opacity-55' : ''
                }`}
                title="Match standard address/greeting fields to your data columns"
              >
                <ArrowLeftRight className="w-3 h-3 text-slate-500 shrink-0" />
                <span className="text-[10.5px] whitespace-nowrap">Match Fields</span>
              </button>

              <button
                type="button"
                onClick={() => {
                  closeMenus();
                  onUpdateLabels();
                }}
                className={`flex items-center gap-1 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start ${
                  !hasRecipients ? 'opacity-55' : ''
                }`}
                title="Propagate the first label cell layout across all cells in label sheet"
              >
                <RefreshCw className="w-3 h-3 text-slate-500 shrink-0" />
                <span className="text-[10.5px] whitespace-nowrap">Update Labels</span>
              </button>
            </div>
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Write &amp; Insert Fields</div>
        </div>

        {/* 4. PREVIEW RESULTS GROUP */}
        <div className="flex flex-col justify-between px-1.5 border-e border-slate-200 dark:border-slate-700">
          <div className="flex items-stretch gap-1">
            {/* Preview Results */}
            <button
              type="button"
              onClick={() => {
                closeMenus();
                requireRecipientsOr(onTogglePreviewResults);
              }}
              className={`flex flex-col items-center justify-center px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${
                previewMergeMode
                  ? 'bg-blue-100 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300'
                  : !hasRecipients
                  ? 'opacity-55'
                  : ''
              }`}
              title="Toggle live merged preview for current recipient"
            >
              <div className="flex flex-col items-center leading-none text-slate-600 dark:text-slate-300">
                <span className="text-[9px] font-mono font-bold tracking-tighter">&laquo; &raquo;</span>
                <span className="text-[10px] font-semibold tracking-tight">ABC</span>
              </div>
              <span className="text-[9.5px] leading-tight text-center mt-0.5">
                Preview
                <br />
                Results
              </span>
            </button>

            {/* Stepper + Find Recipient + Check for Errors */}
            <div className="flex flex-col justify-center gap-0.5">
              <div className="flex items-center gap-0.5">
                <button
                  type="button"
                  disabled={!hasRecipients || clampedRecordDisplay <= 1}
                  onClick={() => onChangeRecordIdx(0)}
                  className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-40"
                  title="First Record"
                >
                  <ChevronsLeft className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300" />
                </button>
                <button
                  type="button"
                  disabled={!hasRecipients || clampedRecordDisplay <= 1}
                  onClick={() => onChangeRecordIdx(Math.max(0, activeRecordIdx - 1))}
                  className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-40"
                  title="Previous Record"
                >
                  <ChevronLeft className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300" />
                </button>
                <input
                  type="number"
                  min={hasRecipients ? 1 : 0}
                  max={totalRecords}
                  disabled={!hasRecipients}
                  value={hasRecipients ? clampedRecordDisplay : ''}
                  placeholder=""
                  onChange={(e) => {
                    const n = parseInt(e.target.value, 10);
                    if (!Number.isNaN(n) && n >= 1 && n <= totalRecords) {
                      onChangeRecordIdx(n - 1);
                    }
                  }}
                  className="w-10 h-5 px-1 text-center text-[10.5px] font-mono rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 disabled:opacity-50"
                  title={hasRecipients ? `Record ${clampedRecordDisplay} of ${totalRecords}` : 'No recipients loaded'}
                />
                <button
                  type="button"
                  disabled={!hasRecipients || clampedRecordDisplay >= totalRecords}
                  onClick={() => onChangeRecordIdx(Math.min(totalRecords - 1, activeRecordIdx + 1))}
                  className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-40"
                  title="Next Record"
                >
                  <ChevronRight className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300" />
                </button>
                <button
                  type="button"
                  disabled={!hasRecipients || clampedRecordDisplay >= totalRecords}
                  onClick={() => onChangeRecordIdx(Math.max(0, totalRecords - 1))}
                  className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-40"
                  title="Last Record"
                >
                  <ChevronsRight className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300" />
                </button>
              </div>

              <button
                type="button"
                onClick={() => {
                  closeMenus();
                  requireRecipientsOr(onOpenFindRecipient);
                }}
                className={`flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start ${
                  !hasRecipients ? 'opacity-55' : ''
                }`}
                title="Search for a specific recipient record"
              >
                <Search className="w-3 h-3 text-slate-500 shrink-0" />
                <span className="text-[10.5px] whitespace-nowrap">Find Recipient</span>
              </button>

              <button
                type="button"
                onClick={() => {
                  closeMenus();
                  onCheckForErrors();
                }}
                className={`flex items-center gap-1.5 px-1.5 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-start ${
                  !hasRecipients ? 'opacity-55' : ''
                }`}
                title="Simulate merge and validate placeholders"
              >
                <CheckCircle2 className="w-3 h-3 text-slate-500 shrink-0" />
                <span className="text-[10.5px] whitespace-nowrap">Check for Errors</span>
              </button>
            </div>
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Preview Results</div>
        </div>

        {/* 5. FINISH GROUP */}
        <div className="flex flex-col justify-between ps-1.5">
          <div className="flex items-stretch">
            <div className="relative">
              <button
                type="button"
                onClick={() => toggleMenu('finish')}
                className={`h-full flex flex-col items-center justify-center px-2 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${
                  !hasRecipients ? 'opacity-55' : ''
                }`}
                title="Complete Mail Merge and generate documents"
              >
                <Send className="w-4 h-4 text-sky-600 dark:text-sky-400" />
                <span className="text-[9.5px] leading-tight text-center mt-0.5 flex items-center gap-0.5">
                  Finish &amp;
                  <br />
                  Merge <ChevronDown className="w-2.5 h-2.5 text-slate-400" />
                </span>
              </button>
              {openMenu === 'finish' && (
                <div className="absolute top-13 end-0 z-40 w-56 py-1 rounded-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
                  <button
                    type="button"
                    onClick={() => {
                      closeMenus();
                      requireRecipientsOr(onFinishEditIndividual);
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
                  >
                    <FileText className="w-3.5 h-3.5 text-blue-600" />
                    <div>
                      <div className="font-medium">Edit Individual Documents...</div>
                      <div className="text-[10px] text-slate-400">Merge all {totalRecords} records into document</div>
                    </div>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      closeMenus();
                      requireRecipientsOr(onFinishPrint);
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
                  >
                    <Printer className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300" />
                    <span>Print Documents...</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      closeMenus();
                      requireRecipientsOr(onFinishExportDocx);
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
                  >
                    <Download className="w-3.5 h-3.5 text-emerald-600" />
                    <span>Export Merged DOCX</span>
                  </button>
                  <div className="my-1 border-t border-slate-100 dark:border-slate-800" />
                  <button
                    type="button"
                    onClick={() => {
                      closeMenus();
                      requireRecipientsOr(onFinishPreviewAll);
                    }}
                    className="w-full text-start px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
                  >
                    <Users className="w-3.5 h-3.5 text-indigo-600" />
                    <span>Summary Merge Report</span>
                  </button>
                </div>
              )}
            </div>
          </div>
          <div className="text-[10px] text-slate-400 text-center pt-0.5">Finish</div>
        </div>
      </div>
    </div>
  );
};

/* ---------------- ENVELOPES MODAL ---------------- */
export const EnvelopesModal: React.FC<{
  open: boolean;
  onInsertEnvelopeHtml: (html: string) => void;
  onClose: () => void;
}> = ({ open, onInsertEnvelopeHtml, onClose }) => {
  const [deliveryAddress, setDeliveryAddress] = useState(
    '{{Title}} {{First_Name}} {{Last_Name}}\n{{Organization}}\n{{Address}}\n{{City}}, {{Country}}'
  );
  const [returnAddress, setReturnAddress] = useState(
    'Executive Office\n100 Innovation Avenue\nAlgiers 16000'
  );
  const [size, setSize] = useState('Size 10 (4 1/8 x 9 1/2 in)');

  if (!open) return null;

  const formatLines = (raw: string) =>
    raw
      .split('\n')
      .map((line) => line.trim())
      .filter(Boolean)
      .map((line) =>
        line.replace(
          /\{\{\s*([A-Za-z0-9_]+)\s*\}\}/g,
          (_, col) => `<span data-merge-field="${col}">{{${col}}}</span>`
        )
      )
      .join('<br/>');

  const handleInsert = () => {
    const html = `<div data-merge-envelope="true" style="border:1.5px solid #94a3b8;padding:24px 28px;margin:12px 0 20px 0;background:#ffffff;border-radius:4px;">
      <div style="font-size:10.5pt;color:#334155;margin-bottom:28px;">${formatLines(returnAddress)}</div>
      <div style="margin-inline-start:35%;font-size:12pt;font-weight:500;color:#0f172a;line-height:1.55;">${formatLines(deliveryAddress)}</div>
      <div style="margin-top:18px;text-align:end;font-size:8.5pt;color:#94a3b8;">Envelope (${size})</div>
    </div><p></p>`;
    onInsertEnvelopeHtml(html);
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
      <div className="w-full max-w-lg rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between font-semibold text-sm">
          <span className="flex items-center gap-2">
            <Mail className="w-4 h-4 text-blue-600" />
            Envelopes and Labels — Envelope Setup
          </span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="p-4 space-y-3">
          <div>
            <label className="block font-medium mb-1">Delivery address (supports {'{{Field}}'} merge tags)</label>
            <textarea
              rows={4}
              value={deliveryAddress}
              onChange={(e) => setDeliveryAddress(e.target.value)}
              className="w-full p-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-mono text-[11px]"
            />
          </div>
          <div>
            <label className="block font-medium mb-1">Return address</label>
            <textarea
              rows={3}
              value={returnAddress}
              onChange={(e) => setReturnAddress(e.target.value)}
              className="w-full p-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-[11px]"
            />
          </div>
          <div>
            <label className="block font-medium mb-1">Envelope size</label>
            <select
              value={size}
              onChange={(e) => setSize(e.target.value)}
              className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            >
              <option>Size 10 (4 1/8 x 9 1/2 in)</option>
              <option>DL (110 x 220 mm)</option>
              <option>C5 (162 x 229 mm)</option>
              <option>Monarch (3 7/8 x 7 1/2 in)</option>
            </select>
          </div>
        </div>
        <div className="px-4 py-3 border-t border-slate-200 dark:border-slate-800 flex justify-end gap-2">
          <button type="button" onClick={onClose} className="px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700">
            Cancel
          </button>
          <button type="button" onClick={handleInsert} className="px-3.5 py-1.5 rounded bg-blue-600 text-white font-medium">
            Add to Document
          </button>
        </div>
      </div>
    </div>
  );
};

/* ---------------- LABELS MODAL ---------------- */
export const LabelsModal: React.FC<{
  open: boolean;
  onInsertLabelsHtml: (html: string) => void;
  onClose: () => void;
}> = ({ open, onInsertLabelsHtml, onClose }) => {
  const [labelBody, setLabelBody] = useState(
    '{{Title}} {{First_Name}} {{Last_Name}}\n{{Organization}}\n{{Address}}\n{{City}}, {{Country}}'
  );
  const [gridPreset, setGridPreset] = useState<'2x4' | '3x4' | '2x2'>('2x4');

  if (!open) return null;

  const handleInsert = () => {
    const [cols, rows] = gridPreset === '3x4' ? [3, 4] : gridPreset === '2x2' ? [2, 2] : [2, 4];
    const formatted = labelBody
      .split('\n')
      .map((l) => l.trim())
      .filter(Boolean)
      .map((l) =>
        l.replace(
          /\{\{\s*([A-Za-z0-9_]+)\s*\}\}/g,
          (_, col) => `<span data-merge-field="${col}">{{${col}}}</span>`
        )
      )
      .join('<br/>');

    const rowHtml = Array.from({ length: rows })
      .map(
        () =>
          `<tr>${Array.from({ length: cols })
            .map(
              () =>
                `<td style="border:1px dashed #94a3b8;padding:12px 14px;vertical-align:top;font-size:10.5pt;width:${Math.floor(
                  100 / cols
                )}%;">${formatted}</td>`
            )
            .join('')}</tr>`
      )
      .join('');

    onInsertLabelsHtml(`<table data-merge-labels="true" style="width:100%;border-collapse:collapse;margin:12px 0;"><tbody>${rowHtml}</tbody></table><p></p>`);
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
      <div className="w-full max-w-lg rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between font-semibold text-sm">
          <span className="flex items-center gap-2">
            <Tag className="w-4 h-4 text-sky-600" />
            Labels — Mailing Label Grid
          </span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="p-4 space-y-3">
          <div>
            <label className="block font-medium mb-1">Address / Label template</label>
            <textarea
              rows={4}
              value={labelBody}
              onChange={(e) => setLabelBody(e.target.value)}
              className="w-full p-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-mono text-[11px]"
            />
          </div>
          <div>
            <label className="block font-medium mb-1">Label layout (Full page of the same/merged label)</label>
            <select
              value={gridPreset}
              onChange={(e) => setGridPreset(e.target.value as '2x4' | '3x4' | '2x2')}
              className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            >
              <option value="2x4">Avery Standard 2 × 4 (8 labels per sheet)</option>
              <option value="3x4">Address Grid 3 × 4 (12 labels per sheet)</option>
              <option value="2x2">Shipping Labels 2 × 2 (4 large labels)</option>
            </select>
          </div>
          <p className="text-[11px] text-slate-500">
            Tip: Edit the first label cell and click <strong>Update Labels</strong> in the ribbon to replicate your layout to every cell.
          </p>
        </div>
        <div className="px-4 py-3 border-t border-slate-200 dark:border-slate-800 flex justify-end gap-2">
          <button type="button" onClick={onClose} className="px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700">
            Cancel
          </button>
          <button type="button" onClick={handleInsert} className="px-3.5 py-1.5 rounded bg-blue-600 text-white font-medium">
            New Label Sheet
          </button>
        </div>
      </div>
    </div>
  );
};

/* ---------------- EDIT / NEW RECIPIENT LIST MODAL ---------------- */
export const RecipientListModal: React.FC<{
  open: boolean;
  recipients: RecipientRecord[];
  columns: string[];
  xlsxDocs: DocumentSummary[];
  mergeSheetId: string;
  onSelectExcelSource: (docId: string) => void;
  onSaveRecipients: (nextCols: string[], nextRows: RecipientRecord[]) => void;
  onClose: () => void;
}> = ({
  open,
  recipients,
  columns,
  xlsxDocs,
  mergeSheetId,
  onSelectExcelSource,
  onSaveRecipients,
  onClose,
}) => {
  const [cols, setCols] = useState<string[]>(columns.length ? columns : SAMPLE_RECIPIENT_COLS);
  const [rows, setRows] = useState<RecipientRecord[]>(recipients);
  const [newColName, setNewColName] = useState('');

  React.useEffect(() => {
    if (open) {
      setCols(columns.length ? columns : SAMPLE_RECIPIENT_COLS);
      setRows(recipients);
    }
  }, [open, columns, recipients]);

  if (!open) return null;

  const addEntry = () => {
    const emptyValues: Record<string, string> = {};
    cols.forEach((c) => {
      emptyValues[c] = '';
    });
    setRows((prev) => [...prev, { id: `rec-${Date.now()}`, included: true, values: emptyValues }]);
  };

  const addColumn = () => {
    const clean = newColName.trim().replace(/\s+/g, '_');
    if (!clean || cols.includes(clean)) return;
    setCols((prev) => [...prev, clean]);
    setRows((prev) => prev.map((r) => ({ ...r, values: { ...r.values, [clean]: '' } })));
    setNewColName('');
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/45 flex items-center justify-center p-4">
      <div className="w-full max-w-4xl max-h-[85vh] flex flex-col rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between font-semibold text-sm">
          <span className="flex items-center gap-2">
            <Users className="w-4 h-4 text-blue-600" />
            Mail Merge Recipients ({rows.filter((r) => r.included).length} of {rows.length} selected)
          </span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="px-4 py-2.5 bg-slate-50 dark:bg-slate-950/60 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <span className="text-slate-500">Excel Data Source:</span>
            <select
              value={mergeSheetId}
              onChange={(e) => onSelectExcelSource(e.target.value)}
              className="h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
            >
              <option value="">Manual / Custom List</option>
              {xlsxDocs.map((d) => (
                <option key={d.id} value={d.id}>
                  {d.title}
                </option>
              ))}
            </select>
          </div>
          <div className="flex items-center gap-1.5">
            <input
              type="text"
              value={newColName}
              onChange={(e) => setNewColName(e.target.value)}
              placeholder="New column name..."
              className="h-7 px-2 w-36 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
            />
            <button
              type="button"
              onClick={addColumn}
              className="h-7 px-2.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
            >
              + Column
            </button>
            <button
              type="button"
              onClick={addEntry}
              className="h-7 px-2.5 rounded bg-blue-600 text-white font-medium flex items-center gap-1"
            >
              <Plus className="w-3.5 h-3.5" /> New Entry
            </button>
          </div>
        </div>

        <div className="flex-1 overflow-auto p-3">
          {rows.length === 0 ? (
            <div className="py-12 text-center text-slate-400 space-y-2">
              <p>No recipient entries yet.</p>
              <button
                type="button"
                onClick={addEntry}
                className="px-3 py-1.5 rounded bg-blue-600 text-white font-medium"
              >
                Add First Recipient
              </button>
            </div>
          ) : (
            <table className="w-full border-collapse text-[11px]">
              <thead>
                <tr className="bg-slate-100 dark:bg-slate-800">
                  <th className="p-1.5 border border-slate-200 dark:border-slate-700 w-8 text-center">
                    <input
                      type="checkbox"
                      checked={rows.every((r) => r.included)}
                      onChange={(e) =>
                        setRows((prev) => prev.map((r) => ({ ...r, included: e.target.checked })))
                      }
                    />
                  </th>
                  {cols.map((col) => (
                    <th key={col} className="p-1.5 border border-slate-200 dark:border-slate-700 text-start font-semibold whitespace-nowrap">
                      {col}
                    </th>
                  ))}
                  <th className="p-1.5 border border-slate-200 dark:border-slate-700 w-8" />
                </tr>
              </thead>
              <tbody>
                {rows.map((row) => (
                  <tr key={row.id} className={row.included ? '' : 'opacity-45'}>
                    <td className="p-1 border border-slate-200 dark:border-slate-700 text-center">
                      <input
                        type="checkbox"
                        checked={row.included}
                        onChange={(e) =>
                          setRows((prev) =>
                            prev.map((r) => (r.id === row.id ? { ...r, included: e.target.checked } : r))
                          )
                        }
                      />
                    </td>
                    {cols.map((col) => (
                      <td key={col} className="p-0.5 border border-slate-200 dark:border-slate-700">
                        <input
                          type="text"
                          value={row.values[col] || ''}
                          onChange={(e) =>
                            setRows((prev) =>
                              prev.map((r) =>
                                r.id === row.id
                                  ? { ...r, values: { ...r.values, [col]: e.target.value } }
                                  : r
                              )
                            )
                          }
                          className="w-full min-w-[90px] px-1.5 py-1 bg-transparent outline-none focus:bg-blue-50/40 dark:focus:bg-blue-950/30"
                        />
                      </td>
                    ))}
                    <td className="p-1 border border-slate-200 dark:border-slate-700 text-center">
                      <button
                        type="button"
                        onClick={() => setRows((prev) => prev.filter((r) => r.id !== row.id))}
                        className="text-slate-400 hover:text-red-600"
                        title="Delete row"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>

        <div className="px-4 py-3 border-t border-slate-200 dark:border-slate-800 flex justify-end gap-2">
          <button type="button" onClick={onClose} className="px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700">
            Cancel
          </button>
          <button
            type="button"
            onClick={() => {
              onSaveRecipients(cols, rows);
              onClose();
            }}
            className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium"
          >
            OK ({rows.filter((r) => r.included).length} Active)
          </button>
        </div>
      </div>
    </div>
  );
};

/* ---------------- MATCH FIELDS MODAL ---------------- */
export const MatchFieldsModal: React.FC<{
  open: boolean;
  mapping: FieldMapping;
  columns: string[];
  onSaveMapping: (next: FieldMapping) => void;
  onClose: () => void;
}> = ({ open, mapping, columns, onSaveMapping, onClose }) => {
  const [draft, setDraft] = useState<FieldMapping>(mapping);

  React.useEffect(() => {
    if (open) setDraft(mapping);
  }, [open, mapping]);

  if (!open) return null;

  const colOptions = columns.length ? columns : SAMPLE_RECIPIENT_COLS;
  const rows: { key: keyof FieldMapping; label: string }[] = [
    { key: 'title', label: 'Courtesy Title' },
    { key: 'firstName', label: 'First Name' },
    { key: 'lastName', label: 'Last Name' },
    { key: 'organization', label: 'Company / Organization' },
    { key: 'address', label: 'Address Line 1' },
    { key: 'city', label: 'City' },
    { key: 'country', label: 'Country / Region' },
    { key: 'email', label: 'E-mail Address' },
  ];

  return (
    <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
      <div className="w-full max-w-md rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between font-semibold text-sm">
          <span className="flex items-center gap-2">
            <ArrowLeftRight className="w-4 h-4 text-blue-600" />
            Match Fields
          </span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="p-4 space-y-2.5 max-h-[60vh] overflow-y-auto">
          <p className="text-[11px] text-slate-500 mb-2">
            Map Word Address Block and Greeting Line fields to columns in your data source.
          </p>
          {rows.map((r) => (
            <div key={r.key} className="flex items-center justify-between gap-3">
              <span className="font-medium w-40">{r.label}:</span>
              <select
                value={draft[r.key]}
                onChange={(e) => setDraft((prev) => ({ ...prev, [r.key]: e.target.value }))}
                className="flex-1 h-7 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
              >
                <option value="">(not matched)</option>
                {colOptions.map((c) => (
                  <option key={c} value={c}>
                    {c}
                  </option>
                ))}
              </select>
            </div>
          ))}
        </div>
        <div className="px-4 py-3 border-t border-slate-200 dark:border-slate-800 flex justify-end gap-2">
          <button type="button" onClick={onClose} className="px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700">
            Cancel
          </button>
          <button
            type="button"
            onClick={() => {
              onSaveMapping(draft);
              onClose();
            }}
            className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium"
          >
            OK
          </button>
        </div>
      </div>
    </div>
  );
};

/* ---------------- RULES MODAL ---------------- */
export const MailMergeRuleModal: React.FC<{
  open: boolean;
  ruleKind: 'if' | 'next' | 'ask' | 'bookmark';
  columns: string[];
  onInsertRuleHtml: (html: string, description: string) => void;
  onClose: () => void;
}> = ({ open, ruleKind, columns, onInsertRuleHtml, onClose }) => {
  const colList = columns.length ? columns : SAMPLE_RECIPIENT_COLS;
  const [field, setField] = useState(colList[0] || 'Country');
  const [compareVal, setCompareVal] = useState('Algeria');
  const [trueText, setTrueText] = useState('Domestic Delivery');
  const [falseText, setFalseText] = useState('International Air Mail');
  const [bookmarkOrPrompt, setBookmarkOrPrompt] = useState('ContractRef');

  if (!open) return null;

  const handleApply = () => {
    if (ruleKind === 'if') {
      const encodedTrue = trueText.replace(/"/g, '&quot;');
      const encodedFalse = falseText.replace(/"/g, '&quot;');
      const encodedVal = compareVal.replace(/"/g, '&quot;');
      onInsertRuleHtml(
        `<span data-merge-field="IF_${field}" data-merge-rule="if" data-rule-field="${field}" data-rule-eq="${encodedVal}" data-rule-true="${encodedTrue}" data-rule-false="${encodedFalse}">[IF ${field}="${compareVal}" → "${trueText}" ELSE "${falseText}"]</span> `,
        `Inserted If...Then...Else rule on ${field}.`
      );
    } else if (ruleKind === 'next') {
      onInsertRuleHtml(
        `<span data-merge-field="NEXT" data-merge-rule="next">[Next Record]</span> `,
        'Inserted Next Record marker.'
      );
    } else if (ruleKind === 'ask') {
      onInsertRuleHtml(
        `<span data-merge-field="${bookmarkOrPrompt || 'Prompt'}" data-merge-rule="ask">{{${bookmarkOrPrompt || 'Prompt'}}}</span> `,
        `Inserted Fill-in placeholder {{${bookmarkOrPrompt || 'Prompt'}}}.`
      );
    } else {
      onInsertRuleHtml(
        `<span data-bookmark="${bookmarkOrPrompt || 'Ref1'}" data-merge-rule="bookmark">[Bookmark: ${bookmarkOrPrompt || 'Ref1'}]</span> `,
        `Inserted Set Bookmark (${bookmarkOrPrompt || 'Ref1'}).`
      );
    }
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
      <div className="w-full max-w-md rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between font-semibold text-sm">
          <span className="flex items-center gap-2">
            <GitBranch className="w-4 h-4 text-blue-600" />
            Insert Word Field Rule — {ruleKind === 'if' ? 'If...Then...Else' : ruleKind === 'next' ? 'Next Record' : ruleKind === 'ask' ? 'Fill-in / Ask' : 'Set Bookmark'}
          </span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="p-4 space-y-3">
          {ruleKind === 'if' ? (
            <>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block font-medium mb-1">Field name</label>
                  <select
                    value={field}
                    onChange={(e) => setField(e.target.value)}
                    className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  >
                    {colList.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block font-medium mb-1">Equal to</label>
                  <input
                    type="text"
                    value={compareVal}
                    onChange={(e) => setCompareVal(e.target.value)}
                    className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                </div>
              </div>
              <div>
                <label className="block font-medium mb-1">Insert this text (When true)</label>
                <input
                  type="text"
                  value={trueText}
                  onChange={(e) => setTrueText(e.target.value)}
                  className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                />
              </div>
              <div>
                <label className="block font-medium mb-1">Otherwise insert this text (Else)</label>
                <input
                  type="text"
                  value={falseText}
                  onChange={(e) => setFalseText(e.target.value)}
                  className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                />
              </div>
            </>
          ) : ruleKind === 'next' ? (
            <p className="text-slate-600 dark:text-slate-300">
              Inserts a <strong>Next Record</strong> field marker to advance to the following recipient within multi-label or directory layouts.
            </p>
          ) : (
            <div>
              <label className="block font-medium mb-1">
                {ruleKind === 'ask' ? 'Prompt / Field placeholder key' : 'Bookmark name'}
              </label>
              <input
                type="text"
                value={bookmarkOrPrompt}
                onChange={(e) => setBookmarkOrPrompt(e.target.value)}
                className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
              />
            </div>
          )}
        </div>
        <div className="px-4 py-3 border-t border-slate-200 dark:border-slate-800 flex justify-end gap-2">
          <button type="button" onClick={onClose} className="px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700">
            Cancel
          </button>
          <button type="button" onClick={handleApply} className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium">
            Insert Rule
          </button>
        </div>
      </div>
    </div>
  );
};

/* ---------------- FIND RECIPIENT MODAL ---------------- */
export const FindRecipientModal: React.FC<{
  open: boolean;
  recipients: RecipientRecord[];
  columns: string[];
  onJumpToRecord: (includedIdx: number) => void;
  onClose: () => void;
}> = ({ open, recipients, columns, onJumpToRecord, onClose }) => {
  const [query, setQuery] = useState('');
  const [searchField, setSearchField] = useState('__all__');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  if (!open) return null;

  const included = recipients.filter((r) => r.included);

  const handleFind = (e: React.FormEvent) => {
    e.preventDefault();
    const q = query.trim().toLowerCase();
    if (!q) return;
    const matchIdx = included.findIndex((rec) => {
      if (searchField !== '__all__') {
        return String(rec.values[searchField] || '').toLowerCase().includes(q);
      }
      return Object.values(rec.values).some((v) => String(v || '').toLowerCase().includes(q));
    });
    if (matchIdx === -1) {
      setErrorMsg(`No recipient matching "${query}" was found.`);
      return;
    }
    setErrorMsg(null);
    onJumpToRecord(matchIdx);
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4">
      <div className="w-full max-w-sm rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl overflow-hidden text-xs">
        <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between font-semibold text-sm">
          <span className="flex items-center gap-2">
            <Search className="w-4 h-4 text-blue-600" />
            Find Entry
          </span>
          <button type="button" onClick={onClose} className="text-slate-400 hover:text-slate-700">
            <X className="w-4 h-4" />
          </button>
        </div>
        <form onSubmit={handleFind} className="p-4 space-y-3">
          <div>
            <label className="block font-medium mb-1">Find what:</label>
            <input
              type="text"
              autoFocus
              value={query}
              onChange={(e) => {
                setQuery(e.target.value);
                setErrorMsg(null);
              }}
              placeholder="Name, city, email..."
              className="w-full h-8 px-2.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            />
          </div>
          <div>
            <label className="block font-medium mb-1">Look in:</label>
            <select
              value={searchField}
              onChange={(e) => setSearchField(e.target.value)}
              className="w-full h-8 px-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            >
              <option value="__all__">All fields</option>
              {columns.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
            </select>
          </div>
          {errorMsg && (
            <div className="flex items-center gap-1.5 text-amber-600 text-[11px]">
              <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
              <span>{errorMsg}</span>
            </div>
          )}
          <div className="pt-1 flex justify-end gap-2">
            <button type="button" onClick={onClose} className="px-3 py-1.5 rounded border border-slate-200 dark:border-slate-700">
              Cancel
            </button>
            <button type="submit" className="px-4 py-1.5 rounded bg-blue-600 text-white font-medium">
              Find Next
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
