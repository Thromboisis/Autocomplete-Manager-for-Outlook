import React, { useEffect, useMemo, useState } from 'react';
import {
  BookOpen,
  Code2,
  Download,
  Mail,
  Menu,
  Moon,
  SlidersHorizontal,
  Sun,
  X,
} from 'lucide-react';
import { INITIAL_BLACKLIST } from './data/mockDirectory';
import { getExtensionIconFiles } from './extension/icons';
import { generateExtensionFiles } from './extension/templates';
import {
  DEFAULT_ADAPTER_CONFIG,
  addEmailToList,
  normalizeList,
  removeEmailFromList,
  type OutlookAdapterConfig,
} from './utils/blacklist';
import { downloadZipBundle } from './utils/zip';
import { OutlookSimulator } from './components/OutlookSimulator';
import { PopupSimulator } from './components/PopupSimulator';
import { ExtensionFilesView } from './components/ExtensionFilesView';
import { DomInspectorView } from './components/DomInspectorView';
import { GuideView } from './components/GuideView';

type ActiveView = 'sandbox' | 'files' | 'inspector' | 'guide';

const STORAGE_KEYS = {
  BLACKLIST: 'oam_workbench_blacklist_v1',
  DEBUG: 'oam_workbench_debug_v1',
  ADAPTER: 'oam_workbench_adapter_v1',
  CHECKLIST: 'oam_workbench_checklist_v1',
  THEME: 'oam_workbench_theme_v1',
};

function readStoredJson<T>(key: string, fallback: T): T {
  try {
    const raw = window.localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

const NAV_ITEMS: { id: ActiveView; label: string; breadcrumb: string; icon: React.ComponentType<{ className?: string }> }[] = [
  { id: 'sandbox', label: 'Live Sandbox', breadcrumb: 'Live Outlook & Popup Sandbox', icon: Mail },
  { id: 'files', label: 'Extension Files', breadcrumb: 'Manifest V3 Source Files', icon: Code2 },
  { id: 'inspector', label: 'DOM Inspector', breadcrumb: 'DOM Inspector & Adapter', icon: SlidersHorizontal },
  { id: 'guide', label: 'Install & Test Guide', breadcrumb: 'Chrome / Edge Install & Debugging', icon: BookOpen },
];

export default function App() {
  const [activeView, setActiveView] = useState<ActiveView>('sandbox');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  const [darkMode, setDarkMode] = useState<boolean>(() =>
    readStoredJson<boolean>(STORAGE_KEYS.THEME, false)
  );

  const [blacklist, setBlacklist] = useState<string[]>(() => {
    const saved = readStoredJson<string[] | null>(STORAGE_KEYS.BLACKLIST, null);
    return saved ? normalizeList(saved) : normalizeList(INITIAL_BLACKLIST);
  });

  const [debugMode, setDebugMode] = useState<boolean>(() =>
    readStoredJson<boolean>(STORAGE_KEYS.DEBUG, false)
  );

  const [adapterConfig, setAdapterConfig] = useState<OutlookAdapterConfig>(() => ({
    ...DEFAULT_ADAPTER_CONFIG,
    ...readStoredJson<Partial<OutlookAdapterConfig>>(STORAGE_KEYS.ADAPTER, {}),
  }));

  const [checkedIds, setCheckedIds] = useState<string[]>(() =>
    readStoredJson<string[]>(STORAGE_KEYS.CHECKLIST, [])
  );

  const [debugLogs, setDebugLogs] = useState<string[]>([]);
  const [downloadNotice, setDownloadNotice] = useState<string | null>(null);

  useEffect(() => {
    document.documentElement.classList.toggle('dark', darkMode);
    try {
      window.localStorage.setItem(STORAGE_KEYS.THEME, JSON.stringify(darkMode));
    } catch {
      // Ignore storage quota errors
    }
  }, [darkMode]);

  useEffect(() => {
    try {
      window.localStorage.setItem(STORAGE_KEYS.BLACKLIST, JSON.stringify(blacklist));
    } catch {
      // Ignore storage errors
    }
  }, [blacklist]);

  useEffect(() => {
    try {
      window.localStorage.setItem(STORAGE_KEYS.DEBUG, JSON.stringify(debugMode));
    } catch {
      // Ignore storage errors
    }
  }, [debugMode]);

  useEffect(() => {
    try {
      window.localStorage.setItem(STORAGE_KEYS.ADAPTER, JSON.stringify(adapterConfig));
    } catch {
      // Ignore storage errors
    }
  }, [adapterConfig]);

  useEffect(() => {
    try {
      window.localStorage.setItem(STORAGE_KEYS.CHECKLIST, JSON.stringify(checkedIds));
    } catch {
      // Ignore storage errors
    }
  }, [checkedIds]);

  const extensionFiles = useMemo(
    () => generateExtensionFiles(adapterConfig),
    [adapterConfig]
  );

  const handleBlacklistEmail = (email: string) => {
    setBlacklist((prev) => addEmailToList(prev, email).list);
  };

  const handleUnblacklistEmail = (email: string) => {
    setBlacklist((prev) => removeEmailFromList(prev, email));
  };

  const handleDebugEvent = (message: string) => {
    if (!debugMode) return;
    const stamp = new Date().toLocaleTimeString([], {
      hour12: false,
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
    });
    setDebugLogs((prev) => [`[${stamp}] ${message}`, ...prev].slice(0, 25));
  };

  const handleDownloadExtensionZip = () => {
    const iconFiles = getExtensionIconFiles();
    const entries = [
      ...extensionFiles.map((file) => ({
        name: `autocomplete-manager-for-outlook/${file.filename}`,
        content: file.content,
      })),
      ...iconFiles.map((icon) => ({
        name: `autocomplete-manager-for-outlook/${icon.filename}`,
        content: icon.bytes,
      })),
    ];
    downloadZipBundle(entries, 'autocomplete-manager-for-outlook-mv3.zip');
    setDownloadNotice(
      `Downloaded autocomplete-manager-for-outlook-mv3.zip (${extensionFiles.length} code files + ${iconFiles.length} PNG icons)`
    );
    window.setTimeout(() => setDownloadNotice(null), 3500);
  };

  const handleToggleChecklistItem = (id: string) => {
    setCheckedIds((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]
    );
  };

  const currentNav = NAV_ITEMS.find((item) => item.id === activeView) ?? NAV_ITEMS[0];

  return (
    <div className="flex min-h-screen bg-slate-50 text-slate-900 dark:bg-slate-950 dark:text-slate-100">
      {/* Mobile Sidebar Backdrop */}
      {mobileMenuOpen && (
        <div
          className="fixed inset-0 z-40 bg-slate-950/40 lg:hidden"
          onClick={() => setMobileMenuOpen(false)}
          aria-hidden="true"
        />
      )}

      {/* Left Sidebar Navigation */}
      <aside
        aria-label="Primary workspace navigation"
        className={`fixed inset-y-0 left-0 z-50 flex w-64 flex-col border-r border-slate-200 bg-white transition-transform duration-200 lg:static lg:translate-x-0 dark:border-slate-800 dark:bg-slate-900 ${
          mobileMenuOpen ? 'translate-x-0' : '-translate-x-full'
        }`}
      >
        <div className="flex h-16 items-center justify-between border-b border-slate-200 px-5 dark:border-slate-800">
          <span className="font-display text-sm font-bold tracking-tight text-slate-900 dark:text-slate-100 whitespace-nowrap">
            Autocomplete Manager
          </span>
          <button
            type="button"
            onClick={() => setMobileMenuOpen(false)}
            aria-label="Close navigation menu"
            className="rounded-md p-1.5 text-slate-500 hover:bg-slate-100 lg:hidden dark:text-slate-400 dark:hover:bg-slate-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <nav className="flex-1 space-y-1 p-3">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const isActive = activeView === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => {
                  setActiveView(item.id);
                  setMobileMenuOpen(false);
                }}
                aria-current={isActive ? 'page' : undefined}
                className={`flex w-full items-center gap-2.5 rounded-md px-3 py-2 text-sm font-medium transition-colors whitespace-nowrap ${
                  isActive
                    ? 'bg-[#eff6fc] text-[#0f6cbd] dark:bg-[#0f6cbd]/15 dark:text-[#7ec0ff]'
                    : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900 dark:text-slate-400 dark:hover:bg-slate-800/70 dark:hover:text-slate-100'
                }`}
              >
                <Icon className="h-4 w-4 shrink-0" />
                <span>{item.label}</span>
              </button>
            );
          })}
        </nav>

        <div className="space-y-3 border-t border-slate-200 p-4 dark:border-slate-800">
          <div className="flex items-center justify-between text-xs text-slate-500 dark:text-slate-400">
            <span>Manifest V3 · Chrome &amp; Edge</span>
          </div>

          <button
            type="button"
            onClick={() => setDarkMode((prev) => !prev)}
            className="flex w-full items-center justify-between rounded-md border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
          >
            <span>{darkMode ? 'Light workspace' : 'Dark workspace'}</span>
            {darkMode ? <Sun className="h-3.5 w-3.5" /> : <Moon className="h-3.5 w-3.5" />}
          </button>
        </div>
      </aside>

      {/* Main Viewport */}
      <div className="flex min-w-0 flex-1 flex-col">
        {/* Top Bar Contract: Breadcrumb Left — Primary Action Right */}
        <header className="sticky top-0 z-30 flex h-16 items-center justify-between gap-4 border-b border-slate-200 bg-white/95 px-4 backdrop-blur sm:px-6 dark:border-slate-800 dark:bg-slate-900/95">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              aria-label="Open navigation menu"
              className="rounded-md p-2 text-slate-600 hover:bg-slate-100 lg:hidden dark:text-slate-300 dark:hover:bg-slate-800"
            >
              <Menu className="h-5 w-5" />
            </button>
            <div className="flex items-center gap-2 text-sm min-w-0">
              <span className="hidden text-slate-400 sm:inline whitespace-nowrap">
                Autocomplete Manager for Outlook
              </span>
              <span className="hidden text-slate-300 sm:inline dark:text-slate-700" aria-hidden="true">
                /
              </span>
              <h1 className="truncate font-display text-sm font-semibold text-slate-900 sm:text-base dark:text-slate-100">
                <span className="sm:hidden">{currentNav.label}</span>
                <span className="hidden sm:inline">{currentNav.breadcrumb}</span>
              </h1>
            </div>
          </div>

          <div className="flex items-center gap-3 shrink-0">
            <button
              type="button"
              onClick={handleDownloadExtensionZip}
              className="inline-flex items-center gap-2 rounded-md bg-[#0f6cbd] px-3 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#115ea3] sm:px-4 whitespace-nowrap shrink-0"
            >
              <Download className="h-4 w-4" />
              <span className="sm:hidden">Download .zip</span>
              <span className="hidden sm:inline">Download Extension (.zip)</span>
            </button>
          </div>
        </header>

        {downloadNotice && (
          <div
            role="status"
            aria-live="polite"
            className="border-b border-emerald-200 bg-emerald-50 px-6 py-2 text-xs font-medium text-emerald-800 dark:border-emerald-900/50 dark:bg-emerald-950/50 dark:text-emerald-300"
          >
            {downloadNotice}
          </div>
        )}

        {/* Main Content Area */}
        <main className="mx-auto w-full max-w-[1280px] flex-1 px-4 py-6 sm:px-6 lg:px-8">
          {activeView === 'sandbox' && (
            <div className="flex flex-col gap-6">
              <div className="flex flex-col justify-between gap-2 sm:flex-row sm:items-end">
                <div>
                  <h2 className="font-display text-xl font-semibold tracking-tight text-slate-900 dark:text-slate-100">
                    Test Autocomplete Filtering &amp; Blacklist Sync
                  </h2>
                  <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">
                    Type in the simulated Outlook To, Cc, or Bcc fields to inspect how × buttons, shared display names, and name-only entries behave alongside the extension popup.
                  </p>
                </div>
                <div className="flex items-center gap-2 text-xs text-slate-500 tabular-nums shrink-0 dark:text-slate-400">
                  <span>{blacklist.length} blocked</span>
                  <span aria-hidden="true">·</span>
                  <span>{adapterConfig.includeCloudMicrosoft ? '3 host scopes' : '2 host scopes'}</span>
                  <span aria-hidden="true">·</span>
                  <span>Local only</span>
                </div>
              </div>

              <div className="grid grid-cols-1 items-start gap-6 xl:grid-cols-12">
                <div className="xl:col-span-8">
                  <OutlookSimulator
                    blacklist={blacklist}
                    debugMode={debugMode}
                    workspaceDark={darkMode}
                    onBlacklistEmail={handleBlacklistEmail}
                    onUnblacklistEmail={handleUnblacklistEmail}
                    onDebugEvent={handleDebugEvent}
                    debugLogs={debugLogs}
                    onClearDebugLogs={() => setDebugLogs([])}
                  />
                </div>
                <div className="xl:col-span-4">
                  <PopupSimulator
                    blacklist={blacklist}
                    debugMode={debugMode}
                    onUpdateBlacklist={setBlacklist}
                    onToggleDebugMode={(enabled) => {
                      setDebugMode(enabled);
                      if (enabled) {
                        setDebugLogs((prev) => [
                          `[${new Date().toLocaleTimeString([], { hour12: false })}] Diagnostic logging enabled.`,
                          ...prev,
                        ]);
                      }
                    }}
                  />
                </div>
              </div>
            </div>
          )}

          {activeView === 'files' && (
            <ExtensionFilesView
              files={extensionFiles}
              onDownloadZip={handleDownloadExtensionZip}
            />
          )}

          {activeView === 'inspector' && (
            <DomInspectorView
              adapterConfig={adapterConfig}
              onUpdateAdapterConfig={setAdapterConfig}
            />
          )}

          {activeView === 'guide' && (
            <GuideView
              checkedIds={checkedIds}
              onToggleChecklistItem={handleToggleChecklistItem}
              onResetChecklist={() => setCheckedIds([])}
            />
          )}
        </main>
      </div>
    </div>
  );
}
