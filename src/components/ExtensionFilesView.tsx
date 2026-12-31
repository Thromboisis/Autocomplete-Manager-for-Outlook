import React, { useMemo, useState } from 'react';
import { Check, Copy, Download, FileCode2, ShieldCheck } from 'lucide-react';
import { getExtensionIconFiles } from '../extension/icons';
import type { ExtensionFileSpec } from '../extension/templates';

interface ExtensionFilesViewProps {
  files: ExtensionFileSpec[];
  onDownloadZip: () => void;
}

export function ExtensionFilesView({ files, onDownloadZip }: ExtensionFilesViewProps) {
  const [selectedName, setSelectedName] = useState<string>(files[0]?.filename ?? 'manifest.json');
  const [copiedFile, setCopiedFile] = useState<string | null>(null);

  const activeFile = files.find((f) => f.filename === selectedName) ?? files[0];

  const handleCopy = async () => {
    if (!activeFile) return;
    try {
      await navigator.clipboard.writeText(activeFile.content);
      setCopiedFile(activeFile.filename);
      window.setTimeout(() => setCopiedFile(null), 2000);
    } catch {
      // Fallback copy via textarea if clipboard permission is unavailable
      const ta = document.createElement('textarea');
      ta.value = activeFile.content;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      ta.remove();
      setCopiedFile(activeFile.filename);
      window.setTimeout(() => setCopiedFile(null), 2000);
    }
  };

  const handleDownloadSingle = () => {
    if (!activeFile) return;
    const blob = new Blob([activeFile.content], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = activeFile.filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  const iconFiles = useMemo(() => getExtensionIconFiles(), []);

  const totalBytes =
    files.reduce((sum, f) => sum + new TextEncoder().encode(f.content).length, 0) +
    iconFiles.reduce((sum, icon) => sum + icon.bytes.length, 0);

  return (
    <div className="flex flex-col gap-6">
      {/* Privacy & Permissions Summary Strip */}
      <div className="flex flex-col justify-between gap-4 rounded-lg border border-slate-200 bg-white p-5 sm:flex-row sm:items-center dark:border-slate-800 dark:bg-slate-900">
        <div className="flex items-start gap-3">
          <ShieldCheck className="mt-0.5 h-5 w-5 shrink-0 text-emerald-600 dark:text-emerald-400" />
          <div>
            <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
              Minimal Manifest V3 Permissions Audit
            </h2>
            <p className="mt-1 text-xs text-slate-600 dark:text-slate-400">
              Requests only <code className="font-mono text-slate-800 dark:text-slate-200">storage</code>{' '}
              for local persistence · Zero external network calls · Zero Microsoft Graph scopes · Never reads email bodies.
            </p>
          </div>
        </div>
        <div className="flex items-center gap-4 text-xs text-slate-500 tabular-nums shrink-0 dark:text-slate-400">
          <span>{files.length + iconFiles.length} files</span>
          <span aria-hidden="true">·</span>
          <span>{(totalBytes / 1024).toFixed(1)} KB total</span>
        </div>
      </div>

      {/* File Explorer + Source Viewer */}
      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        <div className="flex flex-col gap-1.5 lg:col-span-4">
          <div className="mb-1 flex items-center justify-between px-1">
            <span className="text-xs font-semibold text-slate-500 dark:text-slate-400">
              autocomplete-manager-for-outlook/
            </span>
            <button
              type="button"
              onClick={onDownloadZip}
              className="text-xs font-semibold text-[#0f6cbd] hover:underline dark:text-[#479ef5]"
            >
              Download all (.zip)
            </button>
          </div>

          <div
            role="tablist"
            aria-label="Extension source files"
            className="divide-y divide-slate-200 overflow-hidden rounded-lg border border-slate-200 bg-white dark:divide-slate-800 dark:border-slate-800 dark:bg-slate-900"
          >
            {files.map((file) => {
              const isSelected = file.filename === activeFile?.filename;
              const sizeKb = (new TextEncoder().encode(file.content).length / 1024).toFixed(1);
              return (
                <button
                  key={file.filename}
                  type="button"
                  role="tab"
                  aria-selected={isSelected}
                  onClick={() => setSelectedName(file.filename)}
                  className={`flex w-full items-start justify-between gap-3 px-3.5 py-3 text-left transition-colors ${
                    isSelected
                      ? 'bg-[#eff6fc] text-[#0f6cbd] dark:bg-[#0f6cbd]/15 dark:text-[#7ec0ff]'
                      : 'text-slate-800 hover:bg-slate-50 dark:text-slate-200 dark:hover:bg-slate-800/60'
                  }`}
                >
                  <div className="min-w-0">
                    <div className="flex items-center gap-2 font-mono text-xs font-semibold">
                      <FileCode2 className="h-3.5 w-3.5 shrink-0 opacity-75" />
                      <span className="truncate">{file.filename}</span>
                    </div>
                    <p
                      className={`mt-1 text-xs leading-snug ${
                        isSelected
                          ? 'text-slate-700 dark:text-slate-300'
                          : 'text-slate-500 dark:text-slate-400'
                      }`}
                    >
                      {file.role}
                    </p>
                  </div>
                  <span className="shrink-0 font-mono text-[11px] tabular-nums opacity-70">
                    {sizeKb} KB
                  </span>
                </button>
              );
            })}
          </div>

          <div className="mt-3 rounded-lg border border-slate-200 bg-white p-3.5 dark:border-slate-800 dark:bg-slate-900">
            <div className="flex items-center justify-between text-xs">
              <span className="font-mono font-semibold text-slate-700 dark:text-slate-200">
                icons/
              </span>
              <span className="text-[11px] text-slate-500 dark:text-slate-400">
                Chrome Web Store PNGs
              </span>
            </div>
            <div className="mt-3 flex items-end justify-between gap-2">
              {iconFiles.map((icon) => (
                <div key={icon.filename} className="flex flex-col items-center gap-1.5">
                  <div className="flex h-12 w-12 items-center justify-center rounded-md border border-slate-200 bg-slate-50 dark:border-slate-700 dark:bg-slate-800/70">
                    <img
                      src={icon.dataUrl}
                      alt={`${icon.size}x${icon.size} extension icon`}
                      width={Math.min(icon.size, 36)}
                      height={Math.min(icon.size, 36)}
                      className="object-contain"
                    />
                  </div>
                  <span className="font-mono text-[10px] text-slate-500 tabular-nums dark:text-slate-400">
                    {icon.size}px
                  </span>
                </div>
              ))}
            </div>
          </div>
        </div>

        {/* Code Pane */}
        {activeFile && (
          <div className="flex flex-col overflow-hidden rounded-lg border border-slate-200 bg-white lg:col-span-8 dark:border-slate-800 dark:bg-slate-900">
            <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 px-4 py-3 dark:border-slate-800">
              <div className="min-w-0">
                <h3 className="font-mono text-sm font-semibold text-slate-900 dark:text-slate-100">
                  {activeFile.filename}
                </h3>
                <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
                  {activeFile.role}
                </p>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={handleCopy}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  {copiedFile === activeFile.filename ? (
                    <>
                      <Check className="h-3.5 w-3.5 text-emerald-600 dark:text-emerald-400" />
                      <span>Copied</span>
                    </>
                  ) : (
                    <>
                      <Copy className="h-3.5 w-3.5" />
                      <span>Copy</span>
                    </>
                  )}
                </button>
                <button
                  type="button"
                  onClick={handleDownloadSingle}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  <Download className="h-3.5 w-3.5" />
                  <span>Save File</span>
                </button>
              </div>
            </div>

            <pre className="max-h-[560px] overflow-auto bg-slate-950 p-4 font-mono text-xs leading-relaxed text-slate-100">
              <code>{activeFile.content}</code>
            </pre>
          </div>
        )}
      </div>
    </div>
  );
}
