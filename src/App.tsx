import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { App as CapApp } from '@capacitor/app';
import { Capacitor } from '@capacitor/core';
import {
  ArrowLeft,
  Check,
  CheckCircle2,
  Crown,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  MessageSquare,
  Presentation,
  Save,
  Share2,
  Sparkles,
  Trash2,
  X,
} from 'lucide-react';
import {
  detectDocKind,
  DOC_META,
  formatBytes,
  type DocKind,
  type EditorHandle,
  type OpenedDocument,
  type RecentDocumentMeta,
} from './types/document';
import {
  createTranslator,
  detectInitialLanguage,
  formatRelativeTimeLocalized,
  persistLanguage,
  SUPPORTED_LANGUAGES,
  type LangCode,
} from './i18n/translations';
import {
  deleteDocumentFromDb,
  listRecentDocuments,
  loadDocumentFromDb,
  saveDocumentToDb,
} from './services/storageService';
import {
  ensureExtension,
  exportOrShareFile,
  saveBytesToDevice,
} from './services/fileService';
import {
  base64ToUint8,
  consumePendingExternalFile,
  listenExternalFiles,
  type IncomingExternalFile,
} from './services/nativeFileIntent';
import {
  getBillingStatus,
  listenBillingStatusChanged,
  notifyAdAction,
  openManageSubscription,
  openNativeBugReport,
  purchaseAdFree,
  restoreAdFreePurchases,
  showPreUseAd,
  SUPPORT_EMAIL,
  type BillingStatus,
} from './services/nativeAds';
import {
  createBlankDocument,
  createNewDocxBytes,
  createNewPptxBytes,
  createNewXlsxBytes,
  createSamplePdfBytes,
} from './services/sampleGenerator';
import { WordEditor } from './editors/WordEditor';
import { ExcelEditor } from './editors/ExcelEditor';
import { PptEditor } from './editors/PptEditor';
import { PdfViewer } from './editors/PdfViewer';

function DocIcon({ kind, className = 'h-5 w-5' }: { kind: DocKind; className?: string }) {
  if (kind === 'docx') return <FileText className={className} />;
  if (kind === 'xlsx') return <FileSpreadsheet className={className} />;
  if (kind === 'pptx') return <Presentation className={className} />;
  return <FileText className={className} />;
}

export default function App() {
  const [lang, setLang] = useState<LangCode>(() => detectInitialLanguage());
  const [showLangModal, setShowLangModal] = useState(false);
  const [recentFiles, setRecentFiles] = useState<RecentDocumentMeta[]>([]);
  const [filterKind, setFilterKind] = useState<DocKind | 'all'>('all');
  const [activeDoc, setActiveDoc] = useState<OpenedDocument | null>(null);
  const [isDirty, setIsDirty] = useState(false);
  const [saving, setSaving] = useState(false);
  const [toast, setToast] = useState<string | null>(null);
  const [showExitModal, setShowExitModal] = useState(false);
  const [showProModal, setShowProModal] = useState(false);
  const [billingStatus, setBillingStatus] = useState<BillingStatus>({
    isAdFree: false,
    productId: 'allpick_ad_free',
    monthlyPriceRaw: '',
    yearlyPriceRaw: '',
    monthlyPrice: '',
    yearlyPrice: '',
  });
  const [billingBusy, setBillingBusy] = useState(false);

  const t = useMemo(() => createTranslator(lang), [lang]);

  const localizedMonthlyPrice = useMemo(() => {
    const raw = billingStatus.monthlyPriceRaw?.trim();
    return raw ? t('proPriceMonthlyFmt', { price: raw }) : t('proPriceMonthlyFallback');
  }, [billingStatus.monthlyPriceRaw, t]);

  const localizedYearlyPrice = useMemo(() => {
    const raw = billingStatus.yearlyPriceRaw?.trim();
    return raw ? t('proPriceYearlyFmt', { price: raw }) : t('proPriceYearlyFallback');
  }, [billingStatus.yearlyPriceRaw, t]);

  useEffect(() => {
    if (typeof document !== 'undefined') {
      document.documentElement.lang = lang;
    }
  }, [lang]);

  const handleSelectLanguage = useCallback((nextLang: LangCode) => {
    setLang(nextLang);
    persistLanguage(nextLang);
    setShowLangModal(false);
  }, []);

  const editorRef = useRef<EditorHandle>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const toastTimerRef = useRef<number | null>(null);
  const lastBackPressRef = useRef<number>(0);

  // Refs for Capacitor native backButton listener so it always sees latest state
  const activeDocRef = useRef<OpenedDocument | null>(null);
  const isDirtyRef = useRef<boolean>(false);
  const showExitModalRef = useRef<boolean>(false);
  const showProModalRef = useRef<boolean>(false);
  const showLangModalRef = useRef<boolean>(false);
  const tRef = useRef(t);
  activeDocRef.current = activeDoc;
  isDirtyRef.current = isDirty;
  showExitModalRef.current = showExitModal;
  showProModalRef.current = showProModal;
  showLangModalRef.current = showLangModal;
  tRef.current = t;

  const showToast = useCallback((msg: string) => {
    setToast(msg);
    if (toastTimerRef.current) window.clearTimeout(toastTimerRef.current);
    toastTimerRef.current = window.setTimeout(() => setToast(null), 3200);
  }, []);

  const refreshRecent = useCallback(async () => {
    try {
      const list = await listRecentDocuments();
      setRecentFiles(list);
    } catch {
      // IndexedDB unavailable in private contexts
    }
  }, []);

  const openDocumentRecord = useCallback(
    async (doc: OpenedDocument) => {
      setShowExitModal(false);
      setActiveDoc(doc);
      setIsDirty(false);
      try {
        await saveDocumentToDb(doc);
        await refreshRecent();
      } catch {
        // Continue even if local cache fails
      }
    },
    [refreshRecent],
  );

  const openIncomingExternalFile = useCallback(
    async (incoming: IncomingExternalFile) => {
      if (!incoming.base64) return;
      const filename = incoming.name || tRef.current('defaultDocName');
      let kind = detectDocKind(filename);
      if (!kind && incoming.mimeType) {
        const m = incoming.mimeType.toLowerCase();
        if (m.includes('spreadsheet') || m.includes('excel')) kind = 'xlsx';
        else if (m.includes('wordprocessing') || m.includes('msword')) kind = 'docx';
        else if (m.includes('presentation') || m.includes('powerpoint')) kind = 'pptx';
        else if (m.includes('pdf')) kind = 'pdf';
      }
      if (!kind) {
        showToast(tRef.current('toastUnsupportedFormat'));
        return;
      }
      const bytes = base64ToUint8(incoming.base64);
      await openDocumentRecord({
        id: `ext-${Date.now()}`,
        name: ensureExtension(filename, kind),
        kind,
        data: bytes,
        updatedAt: Date.now(),
        size: bytes.byteLength,
        sourceUri: incoming.uri,
      });
    },
    [openDocumentRecord, showToast],
  );

  const refreshBilling = useCallback(async () => {
    const status = await getBillingStatus();
    setBillingStatus(status);
  }, []);

  useEffect(() => {
    refreshRecent();
    refreshBilling();
  }, [refreshRecent, refreshBilling]);

  // Real-time Java -> React Play Billing sync (purchase completion, pending, price updates, expiry)
  useEffect(() => {
    let unsubBilling: (() => void) | null = null;
    let unsubAppState: (() => void) | null = null;
    let active = true;

    (async () => {
      const unsub = await listenBillingStatusChanged((status) => {
        if (!active) return;
        setBillingStatus((prev) => {
          if (!prev.isAdFree && status.isAdFree && status.eventCode === 'purchased') {
            setShowProModal(false);
            showToast(tRef.current('toastBillingSuccess'));
          } else if (status.eventCode === 'purchased' && status.isAdFree) {
            setShowProModal(false);
            showToast(tRef.current('toastBillingSuccess'));
          } else if (status.eventCode === 'pending') {
            showToast(tRef.current('toastBillingPending'));
          } else if (status.eventCode === 'already_owned') {
            if (status.isAdFree) setShowProModal(false);
            showToast(tRef.current('toastBillingAlreadyOwned'));
          } else if (status.eventCode === 'failed') {
            showToast(tRef.current('toastBillingFailed'));
          }
          return status;
        });
      });
      if (active) {
        unsubBilling = unsub;
      } else {
        unsub?.();
      }

      if (Capacitor.isNativePlatform()) {
        try {
          const handle = await CapApp.addListener('appStateChange', ({ isActive }) => {
            if (active && isActive) {
              refreshBilling();
            }
          });
          if (active) {
            unsubAppState = () => {
              handle.remove().catch(() => {});
            };
          } else {
            handle.remove().catch(() => {});
          }
        } catch {
          // Ignore outside Capacitor runtime
        }
      }
    })();

    return () => {
      active = false;
      unsubBilling?.();
      unsubAppState?.();
    };
  }, [refreshBilling, showToast]);

  // Listen for files opened via Android "Open With" / Share Intent
  useEffect(() => {
    let cleanup: (() => void) | null = null;
    let active = true;

    (async () => {
      const pending = await consumePendingExternalFile();
      if (active && pending) {
        await openIncomingExternalFile(pending);
      }
      const unsub = await listenExternalFiles((file) => {
        if (active) openIncomingExternalFile(file);
      });
      if (active) {
        cleanup = unsub;
      } else {
        unsub?.();
      }
    })();

    return () => {
      active = false;
      cleanup?.();
    };
  }, [openIncomingExternalFile]);

  const closeToHome = useCallback((recordSuccess = false) => {
    setShowExitModal(false);
    setActiveDoc(null);
    setIsDirty(false);
    refreshRecent();
    notifyAdAction(recordSuccess);
  }, [refreshRecent]);

  const requestBackToHome = useCallback(() => {
    const doc = activeDocRef.current;
    if (!doc) return;
    if (isDirtyRef.current && DOC_META[doc.kind].editable) {
      setShowExitModal(true);
    } else {
      closeToHome();
    }
  }, [closeToHome]);

  // Handle Android hardware / gesture Back button cleanly (never exit like Home when a document is open!)
  useEffect(() => {
    if (!Capacitor.isNativePlatform()) return;
    const listenerPromise = CapApp.addListener('backButton', () => {
      if (showLangModalRef.current) {
        setShowLangModal(false);
        return;
      }
      if (showProModalRef.current) {
        setShowProModal(false);
        return;
      }
      if (showExitModalRef.current) {
        setShowExitModal(false);
        return;
      }
      if (activeDocRef.current) {
        requestBackToHome();
        return;
      }
      // On Home screen: double-tap Back within 2 seconds to exit
      const now = Date.now();
      if (now - lastBackPressRef.current < 2000) {
        CapApp.exitApp();
      } else {
        lastBackPressRef.current = now;
        showToast(tRef.current('toastBackToExit'));
      }
    });

    return () => {
      listenerPromise.then((h) => h.remove()).catch(() => {});
    };
  }, [requestBackToHome, showToast]);

  const handleOpenFileClick = async () => {
    await showPreUseAd();
    const win = window as unknown as {
      showOpenFilePicker?: (opts: unknown) => Promise<FileSystemFileHandle[]>;
    };
    if (!Capacitor.isNativePlatform() && typeof win.showOpenFilePicker === 'function') {
      try {
        const [handle] = await win.showOpenFilePicker({
          multiple: false,
          types: [
            {
              description: t('filePickerDesc'),
              accept: {
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx'],
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
                'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx'],
                'application/pdf': ['.pdf'],
              },
            },
          ],
        });
        const file = await handle.getFile();
        const kind = detectDocKind(file.name);
        if (!kind) {
          showToast(t('toastUnsupportedFormat'));
          return;
        }
        const bytes = new Uint8Array(await file.arrayBuffer());
        await openDocumentRecord({
          id: `doc-${Date.now()}`,
          name: file.name,
          kind,
          data: bytes,
          updatedAt: Date.now(),
          size: bytes.byteLength,
          fileHandle: handle,
        });
        return;
      } catch (err) {
        if ((err as DOMException)?.name === 'AbortError') return;
      }
    }
    fileInputRef.current?.click();
  };

  const handleFileInputChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const kind = detectDocKind(file.name);
    if (!kind) {
      showToast(t('toastSupportedFormats'));
      return;
    }
    const bytes = new Uint8Array(await file.arrayBuffer());
    await openDocumentRecord({
      id: `doc-${Date.now()}`,
      name: file.name,
      kind,
      data: bytes,
      updatedAt: Date.now(),
      size: bytes.byteLength,
    });
  };

  const handleCreateBlank = async (kind: Exclude<DocKind, 'pdf'>) => {
    try {
      await showPreUseAd();
      const bytes = await createBlankDocument(kind);
      const defaultNames: Record<Exclude<DocKind, 'pdf'>, string> = {
        docx: t('newDocFilename'),
        xlsx: t('newSheetFilename'),
        pptx: t('newSlideFilename'),
      };
      await openDocumentRecord({
        id: `doc-${Date.now()}`,
        name: defaultNames[kind],
        kind,
        data: bytes,
        updatedAt: Date.now(),
        size: bytes.byteLength,
      });
    } catch (err) {
      showToast(err instanceof Error ? err.message : t('toastCreateFailed'));
    }
  };

  const handleOpenSample = async (kind: DocKind) => {
    try {
      await showPreUseAd();
      let bytes: Uint8Array;
      let name: string;
      if (kind === 'docx') {
        bytes = await createNewDocxBytes(true);
        name = t('sampleDocFilename');
      } else if (kind === 'xlsx') {
        bytes = await createNewXlsxBytes(true);
        name = t('sampleSheetFilename');
      } else if (kind === 'pptx') {
        bytes = await createNewPptxBytes(true);
        name = t('sampleSlideFilename');
      } else {
        bytes = await createSamplePdfBytes();
        name = t('samplePdfFilename');
      }
      await openDocumentRecord({
        id: `sample-${kind}-${Date.now()}`,
        name,
        kind,
        data: bytes,
        updatedAt: Date.now(),
        size: bytes.byteLength,
      });
    } catch (err) {
      showToast(err instanceof Error ? err.message : t('toastSampleFailed'));
    }
  };

  const handleOpenRecent = async (id: string) => {
    await showPreUseAd();
    const loaded = await loadDocumentFromDb(id);
    if (!loaded) {
      showToast(t('toastFileNotFound'));
      await refreshRecent();
      return;
    }
    setShowExitModal(false);
    setActiveDoc(loaded);
    setIsDirty(false);
  };

  const handleDeleteRecent = async (e: React.MouseEvent, id: string) => {
    e.stopPropagation();
    await deleteDocumentFromDb(id);
    await refreshRecent();
    showToast(t('toastDeletedRecent'));
  };

  const handleSaveDocument = async (closeAfterSave = false): Promise<boolean> => {
    if (!activeDoc) return false;
    setSaving(true);
    try {
      const bytes =
        activeDoc.kind === 'pdf'
          ? activeDoc.data
          : await editorRef.current?.exportBytes();
      if (!bytes) throw new Error(t('toastSaveGenFailed'));

      const normalizedName = ensureExtension(activeDoc.name, activeDoc.kind);
      const updatedDoc: OpenedDocument = {
        ...activeDoc,
        name: normalizedName,
        data: bytes,
        updatedAt: Date.now(),
        size: bytes.byteLength,
      };

      await saveDocumentToDb(updatedDoc);
      const res = await saveBytesToDevice(
        normalizedName,
        activeDoc.kind,
        bytes,
        activeDoc.fileHandle,
        activeDoc.sourceUri,
      );
      setActiveDoc((prev) =>
        prev
          ? {
              ...prev,
              name: normalizedName,
              updatedAt: updatedDoc.updatedAt,
              size: updatedDoc.size,
            }
          : null,
      );
      setIsDirty(false);
      await refreshRecent();
      showToast(res.message);
      if (closeAfterSave) {
        closeToHome(true);
      } else {
        notifyAdAction(true);
      }
      return true;
    } catch (err) {
      showToast(err instanceof Error ? err.message : t('toastSaveError'));
      return false;
    } finally {
      setSaving(false);
    }
  };

  const handleExportOrShare = async () => {
    if (!activeDoc) return;
    setSaving(true);
    try {
      const bytes =
        activeDoc.kind === 'pdf'
          ? activeDoc.data
          : await editorRef.current?.exportBytes();
      if (!bytes) throw new Error(t('toastExportGenFailed'));

      const normalizedName = ensureExtension(activeDoc.name, activeDoc.kind);
      const res = await exportOrShareFile(normalizedName, activeDoc.kind, bytes);
      showToast(res.message);
      notifyAdAction(true);
    } catch (err) {
      showToast(err instanceof Error ? err.message : t('toastExportError'));
    } finally {
      setSaving(false);
    }
  };

  const handleSubscribe = async (plan: 'monthly' | 'yearly') => {
    if (billingBusy) return;
    setBillingBusy(true);
    try {
      const res = await purchaseAdFree(plan);
      const localizedMsg =
        res.code === 'android_only'
          ? t('toastBillingAndroidOnly')
          : res.code === 'connecting'
            ? t('toastBillingConnecting')
            : res.code === 'not_ready'
              ? t('toastBillingNotReady')
              : res.code === 'opened'
                ? t('toastBillingOpened')
                : res.code === 'already_owned'
                  ? t('toastBillingAlreadyOwned')
                  : res.code === 'canceled'
                    ? ''
                    : res.code === 'launch_failed'
                      ? t('toastBillingFailed')
                      : res.message;
      if (localizedMsg) showToast(localizedMsg);
      await refreshBilling();
      if (res.isAdFree) setShowProModal(false);
    } finally {
      setBillingBusy(false);
    }
  };

  const handleRestorePurchases = async () => {
    if (billingBusy) return;
    setBillingBusy(true);
    try {
      const isAdFree = await restoreAdFreePurchases();
      await refreshBilling();
      showToast(isAdFree ? t('toastRestoreSuccess') : t('toastRestoreNone'));
      if (isAdFree) setShowProModal(false);
    } finally {
      setBillingBusy(false);
    }
  };

  const filteredRecents =
    filterKind === 'all' ? recentFiles : recentFiles.filter((f) => f.kind === filterKind);

  // Workspace View
  if (activeDoc) {
    const meta = DOC_META[activeDoc.kind];
    return (
      <div className="flex h-full flex-col bg-slate-100">
        {/* Top Editor Header */}
        <header className="safe-top z-30 flex items-center gap-2 border-b border-slate-200 bg-white px-2.5 py-2 shadow-2xs">
          <button
            type="button"
            title={t('backToHome')}
            onClick={requestBackToHome}
            className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg text-slate-700 hover:bg-slate-100"
          >
            <ArrowLeft className="h-5 w-5" />
          </button>

          <span
            className={`shrink-0 rounded px-1.5 py-0.5 text-[10px] font-bold text-white ${meta.badgeBg}`}
          >
            {meta.shortLabel}
          </span>

          <div className="flex min-w-0 flex-1 items-center gap-1.5">
            <input
              type="text"
              value={activeDoc.name}
              onChange={(e) => {
                setActiveDoc({ ...activeDoc, name: e.target.value });
                if (meta.editable) setIsDirty(true);
              }}
              aria-label={t('fileNameAria')}
              className="min-w-0 flex-1 truncate rounded px-1.5 py-1 text-sm font-semibold text-slate-900 outline-none focus:bg-slate-100"
            />
            {isDirty && (
              <span className="shrink-0 rounded-full bg-amber-100 px-2 py-0.5 text-[10px] font-semibold text-amber-700">
                {t('modifiedBadge')}
              </span>
            )}
          </div>

          {meta.editable && (
            <button
              type="button"
              disabled={saving}
              onClick={() => handleSaveDocument(false)}
              className="flex h-9 shrink-0 items-center gap-1 rounded-lg bg-blue-600 px-3 text-xs font-semibold text-white shadow-xs hover:bg-blue-700 disabled:opacity-50"
            >
              <Save className="h-4 w-4" />
              <span>{saving ? t('saving') : t('save')}</span>
            </button>
          )}

          <button
            type="button"
            disabled={saving}
            title={t('saveAsOrShare')}
            onClick={handleExportOrShare}
            className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-700 hover:bg-slate-50"
          >
            <Share2 className="h-4 w-4" />
          </button>
        </header>

        {/* Format-specific Editor / Viewer */}
        <main className="min-h-0 flex-1">
          {activeDoc.kind === 'docx' && (
            <WordEditor ref={editorRef} data={activeDoc.data} onDirtyChange={setIsDirty} />
          )}
          {activeDoc.kind === 'xlsx' && (
            <ExcelEditor ref={editorRef} data={activeDoc.data} onDirtyChange={setIsDirty} />
          )}
          {activeDoc.kind === 'pptx' && (
            <PptEditor ref={editorRef} data={activeDoc.data} onDirtyChange={setIsDirty} />
          )}
          {activeDoc.kind === 'pdf' && <PdfViewer data={activeDoc.data} />}
        </main>

        {/* Native-friendly Unsaved Changes Dialog */}
        {showExitModal && (
          <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-xs">
            <div className="w-full max-w-sm rounded-2xl bg-white p-5 shadow-2xl">
              <h3 className="text-base font-extrabold text-slate-900">{t('exitModalTitle')}</h3>
              <p className="mt-1.5 text-xs leading-relaxed text-slate-600">
                {(() => {
                  const parts = t('exitModalBody').split('{name}');
                  return (
                    <>
                      {parts[0]}
                      <b>{activeDoc.name}</b>
                      {parts[1] ?? ''}
                    </>
                  );
                })()}
              </p>
              <div className="mt-5 flex flex-col gap-2">
                <button
                  type="button"
                  disabled={saving}
                  onClick={() => handleSaveDocument(true)}
                  className="flex w-full items-center justify-center gap-1.5 rounded-xl bg-blue-600 py-3 text-sm font-bold text-white shadow-xs hover:bg-blue-700 disabled:opacity-50"
                >
                  <Save className="h-4 w-4" />
                  {saving ? t('savingDots') : t('exitSaveAndClose')}
                </button>
                <button
                  type="button"
                  disabled={saving}
                  onClick={() => closeToHome(false)}
                  className="w-full rounded-xl bg-rose-50 py-2.5 text-sm font-semibold text-rose-600 hover:bg-rose-100"
                >
                  {t('exitDiscard')}
                </button>
                <button
                  type="button"
                  disabled={saving}
                  onClick={() => setShowExitModal(false)}
                  className="w-full rounded-xl bg-slate-100 py-2.5 text-sm font-semibold text-slate-700 hover:bg-slate-200"
                >
                  {t('exitContinue')}
                </button>
              </div>
            </div>
          </div>
        )}

        {toast && (
          <div className="fixed right-4 bottom-5 left-4 z-50 mx-auto flex max-w-md items-center gap-2 rounded-xl bg-slate-900 px-4 py-3 text-xs font-medium text-white shadow-lg">
            <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-400" />
            <span>{toast}</span>
          </div>
        )}
      </div>
    );
  }

  // Home Hub View
  return (
    <div className="flex h-full flex-col bg-slate-50">
      <input
        ref={fileInputRef}
        type="file"
        accept=".docx,.xlsx,.pptx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.openxmlformats-officedocument.presentationml.presentation"
        className="hidden"
        onChange={handleFileInputChange}
      />

      {/* App Header */}
      <header className="safe-top bg-gradient-to-br from-blue-700 via-blue-800 to-indigo-900 px-5 pt-5 pb-7 text-white shadow-md">
        <div className="mx-auto max-w-2xl">
          <div className="flex items-center justify-between gap-2">
            <h1 className="shrink-0 text-xl font-extrabold tracking-tight">AllPick Office</h1>
            <div className="flex flex-wrap items-center justify-end gap-1.5">
              <button
                type="button"
                onClick={() => setShowLangModal(true)}
                aria-label={t('languagePickerTitle')}
                title={t('languagePickerTitle')}
                className="flex items-center gap-1 rounded-full bg-white/15 px-2 py-1 text-[11px] font-semibold text-white backdrop-blur-xs transition hover:bg-white/25 active:scale-95"
              >
                <span aria-hidden="true">🌐</span>
                <span className="uppercase">{lang}</span>
              </button>
              <button
                type="button"
                onClick={async () => {
                  await refreshBilling();
                  setShowProModal(true);
                }}
                className={`flex items-center gap-1 whitespace-nowrap rounded-full px-2.5 py-1 text-[11px] font-bold shadow-xs transition active:scale-95 ${
                  billingStatus.isAdFree
                    ? 'bg-emerald-400/25 text-emerald-100 ring-1 ring-emerald-300/50'
                    : 'bg-amber-400 text-slate-950 hover:bg-amber-300'
                }`}
              >
                <Crown className="h-3.5 w-3.5" />
                <span>{billingStatus.isAdFree ? t('proActive') : t('removeAds')}</span>
              </button>
              <span className="whitespace-nowrap rounded-full bg-white/15 px-2.5 py-1 text-[11px] font-semibold backdrop-blur-xs">
                {t('offlineBadge')}
              </span>
            </div>
          </div>
          <p className="mt-1 text-xs text-blue-100">{t('headerSubtitle')}</p>

          {/* Primary Open File CTA */}
          <button
            type="button"
            onClick={handleOpenFileClick}
            className="mt-5 flex w-full items-center justify-center gap-2.5 rounded-2xl bg-white px-5 py-3.5 text-sm font-bold text-blue-800 shadow-lg transition hover:bg-blue-50 active:scale-[0.99]"
          >
            <FolderOpen className="h-5 w-5 text-blue-600" />
            <span>{t('openFileCta')}</span>
          </button>
          <p className="mt-2 text-center text-[11px] text-blue-200">{t('openFileHint')}</p>
        </div>
      </header>

      {/* Scrollable Body */}
      <main className="safe-bottom flex-1 overflow-y-auto px-4 py-5">
        <div className="mx-auto max-w-2xl space-y-6">
          {/* Create New Document Cards */}
          <section>
            <h2 className="mb-2.5 text-xs font-bold tracking-wide text-slate-500">
              {t('createNewSection')}
            </h2>
            <div className="grid grid-cols-3 gap-2.5">
              {(
                [
                  { kind: 'docx', title: 'Word', sub: t('wordSub'), bg: 'bg-blue-50 text-blue-700 border-blue-200' },
                  { kind: 'xlsx', title: 'Excel', sub: t('excelSub'), bg: 'bg-emerald-50 text-emerald-700 border-emerald-200' },
                  { kind: 'pptx', title: 'PowerPoint', sub: t('pptSub'), bg: 'bg-orange-50 text-orange-700 border-orange-200' },
                ] as const
              ).map((item) => (
                <button
                  key={item.kind}
                  type="button"
                  onClick={() => handleCreateBlank(item.kind)}
                  className={`flex flex-col items-center rounded-2xl border p-3.5 text-center transition hover:shadow-sm active:scale-[0.98] ${item.bg}`}
                >
                  <DocIcon kind={item.kind} className="h-6 w-6" />
                  <span className="mt-2 text-xs font-bold">{item.title}</span>
                  <span className="mt-0.5 text-[10px] opacity-75">{item.sub}</span>
                </button>
              ))}
            </div>
          </section>

          {/* Sample Files Quick Try */}
          <section className="rounded-2xl border border-slate-200 bg-white p-3.5 shadow-2xs">
            <div className="mb-2.5 flex items-center gap-1.5 text-xs font-bold text-slate-700">
              <Sparkles className="h-4 w-4 text-amber-500" />
              <span>{t('sampleSectionTitle')}</span>
            </div>
            <div className="grid grid-cols-2 gap-2 sm:grid-cols-4">
              {(
                [
                  { kind: 'docx', label: t('sampleWord') },
                  { kind: 'xlsx', label: t('sampleExcel') },
                  { kind: 'pptx', label: t('samplePpt') },
                  { kind: 'pdf', label: t('samplePdf') },
                ] as const
              ).map((s) => (
                <button
                  key={s.kind}
                  type="button"
                  onClick={() => handleOpenSample(s.kind)}
                  className="flex items-center justify-center gap-1.5 rounded-xl bg-slate-100 px-3 py-2 text-xs font-semibold text-slate-700 transition hover:bg-slate-200"
                >
                  <span className={`h-2 w-2 rounded-full ${DOC_META[s.kind].badgeBg}`} />
                  {s.label}
                </button>
              ))}
            </div>
          </section>

          {/* Recent Documents */}
          <section>
            <div className="mb-2.5 flex items-center justify-between gap-2">
              <h2 className="text-xs font-bold tracking-wide text-slate-500">
                {t('recentFilesTitle', { count: filteredRecents.length })}
              </h2>
              <div className="flex items-center gap-1">
                {(['all', 'docx', 'xlsx', 'pptx', 'pdf'] as const).map((k) => (
                  <button
                    key={k}
                    type="button"
                    onClick={() => setFilterKind(k)}
                    className={`rounded-full px-2.5 py-0.5 text-[11px] font-semibold transition ${
                      filterKind === k
                        ? 'bg-slate-800 text-white'
                        : 'bg-slate-200/70 text-slate-600 hover:bg-slate-200'
                    }`}
                  >
                    {k === 'all' ? t('filterAll') : k.toUpperCase()}
                  </button>
                ))}
              </div>
            </div>

            {filteredRecents.length === 0 ? (
              <div className="rounded-2xl border border-dashed border-slate-300 bg-white px-4 py-10 text-center">
                <p className="text-sm font-semibold text-slate-600">{t('emptyRecentTitle')}</p>
                <p className="mt-1 text-xs text-slate-400">{t('emptyRecentSubtitle')}</p>
              </div>
            ) : (
              <div className="space-y-2">
                {filteredRecents.map((item) => {
                  const meta = DOC_META[item.kind];
                  return (
                    <div
                      key={item.id}
                      onClick={() => handleOpenRecent(item.id)}
                      className="flex cursor-pointer items-center gap-3 rounded-2xl border border-slate-200 bg-white p-3 shadow-2xs transition hover:border-blue-300 hover:shadow-xs"
                    >
                      <div
                        className={`flex h-10 w-10 shrink-0 items-center justify-center rounded-xl text-white ${meta.badgeBg}`}
                      >
                        <DocIcon kind={item.kind} className="h-5 w-5" />
                      </div>
                      <div className="min-w-0 flex-1">
                        <p className="truncate text-sm font-semibold text-slate-900">{item.name}</p>
                        <p className="mt-0.5 text-[11px] text-slate-500">
                          {meta.shortLabel} · {formatBytes(item.size)} ·{' '}
                          {formatRelativeTimeLocalized(item.updatedAt, lang)}
                        </p>
                      </div>
                      <button
                        type="button"
                        title={t('deleteFromList')}
                        onClick={(e) => handleDeleteRecent(e, item.id)}
                        className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-400 hover:bg-rose-50 hover:text-rose-600"
                      >
                        <Trash2 className="h-4 w-4" />
                      </button>
                    </div>
                  );
                })}
              </div>
            )}
          </section>
          {/* Bug Report / Feedback Footer */}
          <footer className="border-t border-slate-200 pt-4 pb-2 text-center">
            <button
              type="button"
              onClick={async () => {
                const noEmailMsg = t('bugReportNoEmailApp', { email: SUPPORT_EMAIL });
                const result = await openNativeBugReport({
                  subjectSuffix: t('bugReportEmailSubject'),
                  bodyHint: t('bugReportEmailBodyHint'),
                  chooserTitle: t('bugReportBtn'),
                  noEmailMsg,
                });
                if (result.webCopied) {
                  showToast(noEmailMsg);
                }
              }}
              className="inline-flex min-h-10 items-center justify-center gap-1.5 rounded-lg px-3 py-2 text-xs font-semibold text-slate-500 transition hover:bg-slate-100 hover:text-slate-800 active:scale-95"
            >
              <MessageSquare className="h-3.5 w-3.5" />
              <span>{t('bugReportBtn')}</span>
            </button>
          </footer>
        </div>
      </main>

      {showLangModal && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs"
          onClick={() => setShowLangModal(false)}
        >
          <div
            className="w-full max-w-sm rounded-2xl bg-white p-5 shadow-2xl"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start justify-between gap-2">
              <div className="flex items-center gap-2">
                <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-blue-50 text-lg">
                  🌐
                </div>
                <div>
                  <h3 className="text-base font-extrabold text-slate-900">
                    {t('languagePickerTitle')}
                  </h3>
                  <p className="text-[11px] text-slate-500">{t('languagePickerSubtitle')}</p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowLangModal(false)}
                className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
              >
                <X className="h-5 w-5" />
              </button>
            </div>

            <div className="mt-4 grid grid-cols-2 gap-2">
              {SUPPORTED_LANGUAGES.map((opt) => {
                const selected = opt.code === lang;
                return (
                  <button
                    key={opt.code}
                    type="button"
                    onClick={() => handleSelectLanguage(opt.code)}
                    className={`flex items-center justify-between rounded-xl border px-3 py-2.5 text-left transition ${
                      selected
                        ? 'border-blue-600 bg-blue-50 text-blue-800 shadow-2xs'
                        : 'border-slate-200 bg-white text-slate-700 hover:border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <div className="min-w-0">
                      <p className="truncate text-xs font-bold">{opt.nativeName}</p>
                      <p className="truncate text-[10px] opacity-70">{opt.englishName}</p>
                    </div>
                    {selected && <Check className="h-4 w-4 shrink-0 text-blue-600" />}
                  </button>
                );
              })}
            </div>

            <div className="mt-4 flex justify-end border-t border-slate-100 pt-3">
              <button
                type="button"
                onClick={() => setShowLangModal(false)}
                className="rounded-lg bg-slate-100 px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-200"
              >
                {t('close')}
              </button>
            </div>
          </div>
        </div>
      )}

      {showProModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs">
          <div className="w-full max-w-sm rounded-2xl bg-white p-5 shadow-2xl">
            <div className="flex items-start justify-between gap-2">
              <div className="flex items-center gap-2">
                <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-amber-100 text-amber-600">
                  <Crown className="h-5 w-5" />
                </div>
                <div>
                  <h3 className="text-base font-extrabold text-slate-900">{t('proModalTitle')}</h3>
                  <p className="text-[11px] text-slate-500">{t('proModalSubtitle')}</p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowProModal(false)}
                className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
              >
                <X className="h-5 w-5" />
              </button>
            </div>

            {billingStatus.isAdFree ? (
              <div className="mt-4 rounded-xl border border-emerald-200 bg-emerald-50 p-4 text-center">
                <p className="text-sm font-bold text-emerald-700">{t('proActiveTitle')}</p>
                <p className="mt-1 text-xs text-emerald-600">{t('proActiveBody')}</p>
                <button
                  type="button"
                  onClick={() => openManageSubscription()}
                  className="mt-3 inline-flex items-center justify-center rounded-lg border border-emerald-300 bg-white px-3.5 py-2 text-xs font-bold text-emerald-700 hover:bg-emerald-50"
                >
                  {t('proManageSubscription')}
                </button>
              </div>
            ) : (
              <div className="mt-4 space-y-2.5">
                <button
                  type="button"
                  disabled={billingBusy}
                  onClick={() => handleSubscribe('yearly')}
                  className="relative flex w-full items-center justify-between gap-2 rounded-2xl border-2 border-blue-600 bg-blue-50/70 p-3.5 text-left transition hover:bg-blue-50 disabled:opacity-60"
                >
                  <div className="min-w-0">
                    <div className="flex flex-wrap items-center gap-1.5">
                      <span className="text-sm font-extrabold text-slate-900">
                        {t('proYearlyTitle')}
                      </span>
                      <span className="rounded-full bg-blue-600 px-2 py-0.5 text-[10px] font-bold text-white">
                        {t('proYearlyBadge')}
                      </span>
                    </div>
                    <p className="mt-0.5 text-[11px] text-slate-600">{t('proYearlySub')}</p>
                  </div>
                  <span className="shrink-0 text-sm font-extrabold text-blue-700">
                    {localizedYearlyPrice}
                  </span>
                </button>

                <button
                  type="button"
                  disabled={billingBusy}
                  onClick={() => handleSubscribe('monthly')}
                  className="flex w-full items-center justify-between gap-2 rounded-2xl border border-slate-200 bg-white p-3.5 text-left transition hover:border-slate-300 hover:bg-slate-50 disabled:opacity-60"
                >
                  <div className="min-w-0">
                    <span className="text-sm font-bold text-slate-900">
                      {t('proMonthlyTitle')}
                    </span>
                    <p className="mt-0.5 text-[11px] text-slate-500">{t('proMonthlySub')}</p>
                  </div>
                  <span className="shrink-0 text-sm font-bold text-slate-800">
                    {localizedMonthlyPrice}
                  </span>
                </button>
                <p className="pt-1 text-center text-[11px] text-slate-400">
                  {t('proAutoRenewNote')}
                </p>
              </div>
            )}

            <div className="mt-4 flex items-center justify-between gap-2 border-t border-slate-100 pt-3">
              <button
                type="button"
                disabled={billingBusy}
                onClick={handleRestorePurchases}
                className="rounded-lg px-3 py-2 text-xs font-semibold text-blue-600 hover:bg-blue-50 disabled:opacity-50"
              >
                {t('proRestore')}
              </button>
              <button
                type="button"
                onClick={() => setShowProModal(false)}
                className="rounded-lg bg-slate-100 px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-200"
              >
                {t('close')}
              </button>
            </div>
          </div>
        </div>
      )}

      {toast && (
        <div className="fixed right-4 bottom-5 left-4 z-50 mx-auto flex max-w-md items-center gap-2 rounded-xl bg-slate-900 px-4 py-3 text-xs font-medium text-white shadow-lg">
          <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-400" />
          <span>{toast}</span>
        </div>
      )}
    </div>
  );
}
