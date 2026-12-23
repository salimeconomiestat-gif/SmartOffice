import React, { useMemo } from 'react';
import { marked } from 'marked';
import DOMPurify from 'dompurify';
import { Download, FileText, Code2, Eye, FileOutput } from 'lucide-react';
import type { MdContent, DocModuleType, DocumentContent } from '../types/office';
import { exportTextPdfFile } from '../engines/officeExport';

interface MarkdownStudioProps {
  title: string;
  content: MdContent;
  onChange: (next: MdContent) => void;
  onConvertToDocx: (title: string, type: DocModuleType, content: DocumentContent) => Promise<void>;
}

export const MarkdownStudio: React.FC<MarkdownStudioProps> = ({
  title,
  content,
  onChange,
  onConvertToDocx,
}) => {
  const renderedHtml = useMemo(() => {
    if (content.mode === 'html') {
      return DOMPurify.sanitize(content.source);
    }
    const rawHtml = marked.parse(content.source || '', { async: false }) as string;
    return DOMPurify.sanitize(rawHtml);
  }, [content.mode, content.source]);

  const downloadFile = (ext: 'md' | 'html') => {
    const body = ext === 'html' ? `<!doctype html><html><head><meta charset="utf-8"><title>${title}</title></head><body>${renderedHtml}</body></html>` : content.source;
    const blob = new Blob([body], { type: ext === 'html' ? 'text/html;charset=utf-8' : 'text/markdown;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${title.replace(/\.(md|html)$/i, '')}.${ext}`;
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="flex flex-col h-full bg-white dark:bg-slate-950">
      <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800">
        <div className="flex items-center gap-1 p-0.5 bg-slate-100 dark:bg-slate-800 rounded-md">
          <button
            type="button"
            onClick={() => onChange({ ...content, mode: 'markdown' })}
            className={`px-3 py-1 text-xs font-medium rounded flex items-center gap-1.5 ${
              content.mode === 'markdown'
                ? 'bg-white dark:bg-slate-700 text-slate-900 dark:text-white shadow-xs'
                : 'text-slate-600 dark:text-slate-400'
            }`}
          >
            <FileText className="w-3.5 h-3.5" />
            Markdown
          </button>
          <button
            type="button"
            onClick={() => onChange({ ...content, mode: 'html' })}
            className={`px-3 py-1 text-xs font-medium rounded flex items-center gap-1.5 ${
              content.mode === 'html'
                ? 'bg-white dark:bg-slate-700 text-slate-900 dark:text-white shadow-xs'
                : 'text-slate-600 dark:text-slate-400'
            }`}
          >
            <Code2 className="w-3.5 h-3.5" />
            HTML
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={() =>
              onConvertToDocx(`${title.replace(/\.(md|html)$/i, '')} (DOCX)`, 'docx', {
                html: renderedHtml,
                headerText: 'Exported from Markdown Studio',
                footerText: title,
                showPageNumbers: true,
                margins: 'normal',
                direction: 'ltr',
              })
            }
            className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
          >
            <FileOutput className="w-3.5 h-3.5" />
            Convert to DOCX
          </button>
          <button
            type="button"
            onClick={() => downloadFile('html')}
            className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            Export HTML
          </button>
          <button
            type="button"
            onClick={() => exportTextPdfFile(title, content.source.replace(/<[^>]+>/g, ' '))}
            className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded bg-slate-900 dark:bg-blue-600 text-white hover:bg-slate-800 dark:hover:bg-blue-500 whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            Export PDF
          </button>
        </div>
      </div>

      <div className="flex-1 grid grid-cols-1 lg:grid-cols-2 min-h-0 overflow-hidden">
        <div className="flex flex-col border-b lg:border-b-0 lg:border-e border-slate-200 dark:border-slate-800 min-h-0">
          <div className="px-4 py-1.5 text-[11px] font-medium text-slate-400 bg-slate-50 dark:bg-slate-900/50 border-b border-slate-200 dark:border-slate-800">
            Source ({content.mode.toUpperCase()})
          </div>
          <textarea
            value={content.source}
            onChange={(e) => onChange({ ...content, source: e.target.value })}
            spellCheck={false}
            className="flex-1 w-full p-5 font-mono-tabular text-[13px] leading-relaxed bg-white dark:bg-slate-950 text-slate-800 dark:text-slate-100 outline-none resize-none"
          />
        </div>

        <div className="flex flex-col min-h-0 bg-slate-50/40 dark:bg-slate-900/30">
          <div className="px-4 py-1.5 text-[11px] font-medium text-slate-400 bg-slate-50 dark:bg-slate-900/50 border-b border-slate-200 dark:border-slate-800 flex items-center gap-1.5">
            <Eye className="w-3.5 h-3.5" />
            Live Preview
          </div>
          <div
            className="flex-1 overflow-y-auto p-6 doc-editor-prose text-slate-800 dark:text-slate-100"
            dangerouslySetInnerHTML={{ __html: renderedHtml }}
          />
        </div>
      </div>

      <div className="h-6 px-4 border-t border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900 flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400 shrink-0">
        <span>Markdown &amp; HTML Studio</span>
        <span className="font-medium">Developed by Slimani Salim</span>
      </div>
    </div>
  );
};
