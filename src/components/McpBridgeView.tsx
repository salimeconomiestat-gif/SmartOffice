import React, { useState } from 'react';
import { Terminal, Play, Copy, Check } from 'lucide-react';

export const McpBridgeView: React.FC = () => {
  const [toolName, setToolName] = useState<'list_documents' | 'search_documents' | 'read_document'>('list_documents');
  const [argText, setArgText] = useState('{}');
  const [rpcOutput, setRpcOutput] = useState<string>('');
  const [loading, setLoading] = useState(false);
  const [copied, setCopied] = useState(false);

  const runRpc = async () => {
    setLoading(true);
    try {
      let parsedArgs: Record<string, unknown> = {};
      try {
        parsedArgs = JSON.parse(argText || '{}');
      } catch {
        parsedArgs = {};
      }
      const res = await fetch('/api/mcp', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          jsonrpc: '2.0',
          id: Date.now(),
          method: 'tools/call',
          params: {
            name: toolName,
            arguments: parsedArgs,
          },
        }),
      });
      const json = await res.json();
      setRpcOutput(JSON.stringify(json, null, 2));
    } finally {
      setLoading(false);
    }
  };

  const mcpSnippet = JSON.stringify(
    {
      mcpServers: {
        smartoffice: {
          transport: 'http',
          url: `${window.location.origin}/api/mcp`,
        },
      },
    },
    null,
    2
  );

  const copySnippet = () => {
    navigator.clipboard.writeText(mcpSnippet);
    setCopied(true);
    setTimeout(() => setCopied(false), 1800);
  };

  return (
    <div className="flex-1 overflow-y-auto p-6 md:p-10 bg-slate-50/70 dark:bg-slate-950">
      <div className="max-w-4xl mx-auto space-y-8">
        <div className="space-y-2 border-b border-slate-200 dark:border-slate-800 pb-6">
          <div className="flex items-center gap-2">
            <Terminal className="w-5 h-5 text-slate-700 dark:text-slate-200" />
            <h1 className="text-2xl font-bold text-slate-900 dark:text-white">MCP Server &amp; CLI Bridge</h1>
          </div>
          <p className="text-sm text-slate-600 dark:text-slate-400">
            Live JSON-RPC 2.0 Model Context Protocol endpoint exposing workspace tools (`list_documents`, `search_documents`, `read_document`, `create_document`) at <code className="font-mono-tabular">POST /api/mcp</code>.
          </p>
        </div>

        <div className="rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-5 space-y-4">
          <div className="flex items-center justify-between">
            <h2 className="text-sm font-semibold text-slate-900 dark:text-white">Client Configuration</h2>
            <button
              type="button"
              onClick={copySnippet}
              className="px-2.5 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 flex items-center gap-1"
            >
              {copied ? <Check className="w-3.5 h-3.5 text-emerald-600" /> : <Copy className="w-3.5 h-3.5" />}
              {copied ? 'Copied' : 'Copy JSON'}
            </button>
          </div>
          <pre className="p-4 rounded bg-slate-950 text-slate-100 text-xs font-mono-tabular overflow-x-auto">
            {mcpSnippet}
          </pre>
        </div>

        <div className="rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-5 space-y-4">
          <h2 className="text-sm font-semibold text-slate-900 dark:text-white">Interactive JSON-RPC Tool Tester</h2>
          <div className="flex flex-wrap items-center gap-2">
            <select
              value={toolName}
              onChange={(e) => {
                const next = e.target.value as typeof toolName;
                setToolName(next);
                if (next === 'search_documents') setArgText('{"query": "Algeria"}');
                else if (next === 'read_document') setArgText('{"id": "doc-algeria-report"}');
                else setArgText('{}');
              }}
              className="h-8 px-2.5 text-xs rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            >
              <option value="list_documents">list_documents</option>
              <option value="search_documents">search_documents</option>
              <option value="read_document">read_document</option>
            </select>

            <input
              type="text"
              value={argText}
              onChange={(e) => setArgText(e.target.value)}
              className="flex-1 min-w-[200px] h-8 px-3 text-xs font-mono-tabular rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
              placeholder='JSON arguments e.g. {"query": "Algeria"}'
            />

            <button
              type="button"
              onClick={runRpc}
              disabled={loading}
              className="h-8 px-4 text-xs font-medium rounded bg-slate-900 dark:bg-blue-600 text-white hover:bg-slate-800 dark:hover:bg-blue-500 flex items-center gap-1.5"
            >
              <Play className="w-3.5 h-3.5" />
              {loading ? 'Executing...' : 'Invoke Tool'}
            </button>
          </div>

          {rpcOutput && (
            <pre className="p-4 rounded bg-slate-950 text-emerald-300 text-xs font-mono-tabular max-h-80 overflow-auto">
              {rpcOutput}
            </pre>
          )}
        </div>
      </div>

      <div className="max-w-4xl mx-auto mt-8 pt-4 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400">
        <span>MCP Server &amp; CLI Bridge</span>
        <span className="font-medium">Developed by Slimani Salim</span>
      </div>
    </div>
  );
};
