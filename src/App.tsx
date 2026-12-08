import { useCallback, useEffect, useRef, useState } from 'react';
import { App as CapApp } from '@capacitor/app';
import { Capacitor } from '@capacitor/core';
import {
  ArrowLeft,
  CheckCircle2,
  Crown,
  FileSpreadsheet,
  FileText,
  FolderOpen,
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
  formatRelativeTime,
  type DocKind,
  type EditorHandle,
  type OpenedDocument,
  type RecentDocumentMeta,
} from './types/document';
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
  notifyAdAction,
  purchaseAdFree,
  restoreAdFreePurchases,
  showPreUseAd,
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
    monthlyPrice: '₩5,000 / 월',
    yearlyPrice: '₩30,000 / 년',
  });
  const [billingBusy, setBillingBusy] = useState(false);

  const editorRef = useRef<EditorHandle>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const toastTimerRef = useRef<number | null>(null);
  const lastBackPressRef = useRef<number>(0);

  // Refs for Capacitor native backButton listener so it always sees latest state
  const activeDocRef = useRef<OpenedDocument | null>(null);
  const isDirtyRef = useRef<boolean>(false);
  const showExitModalRef = useRef<boolean>(false);
  const showProModalRef = useRef<boolean>(false);
  activeDocRef.current = activeDoc;
  isDirtyRef.current = isDirty;
  showExitModalRef.current = showExitModal;
  showProModalRef.current = showProModal;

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
      const filename = incoming.name || '문서';
      let kind = detectDocKind(filename);
      if (!kind && incoming.mimeType) {
        const m = incoming.mimeType.toLowerCase();
        if (m.includes('spreadsheet') || m.includes('excel')) kind = 'xlsx';
        else if (m.includes('wordprocessing') || m.includes('msword')) kind = 'docx';
        else if (m.includes('presentation') || m.includes('powerpoint')) kind = 'pptx';
        else if (m.includes('pdf')) kind = 'pdf';
      }
      if (!kind) {
        showToast('지원하지 않는 파일 형식입니다. (.docx, .xlsx, .pptx, .pdf)');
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

  const closeToHome = useCallback(() => {
    setShowExitModal(false);
    setActiveDoc(null);
    setIsDirty(false);
    refreshRecent();
    notifyAdAction();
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
        showToast('한 번 더 뒤로가기를 누르면 앱이 종료됩니다.');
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
              description: 'Office & PDF 파일',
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
          showToast('지원하지 않는 파일 형식입니다. (.docx, .xlsx, .pptx, .pdf)');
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
      showToast('지원 형식: .docx, .xlsx, .pptx, .pdf');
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
        docx: '새_문서.docx',
        xlsx: '새_스프레드시트.xlsx',
        pptx: '새_프레젠테이션.pptx',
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
      showToast(err instanceof Error ? err.message : '새 문서를 생성하지 못했습니다.');
    }
  };

  const handleOpenSample = async (kind: DocKind) => {
    try {
      await showPreUseAd();
      let bytes: Uint8Array;
      let name: string;
      if (kind === 'docx') {
        bytes = await createNewDocxBytes(true);
        name = '샘플_회의록.docx';
      } else if (kind === 'xlsx') {
        bytes = await createNewXlsxBytes(true);
        name = '샘플_지출내역.xlsx';
      } else if (kind === 'pptx') {
        bytes = await createNewPptxBytes(true);
        name = '샘플_발표자료.pptx';
      } else {
        bytes = await createSamplePdfBytes();
        name = '샘플_안내문서.pdf';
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
      showToast(err instanceof Error ? err.message : '샘플 생성 중 오류가 발생했습니다.');
    }
  };

  const handleOpenRecent = async (id: string) => {
    await showPreUseAd();
    const loaded = await loadDocumentFromDb(id);
    if (!loaded) {
      showToast('파일을 찾을 수 없습니다.');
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
    showToast('최근 목록에서 삭제했습니다.');
  };

  const handleSaveDocument = async (closeAfterSave = false): Promise<boolean> => {
    if (!activeDoc) return false;
    setSaving(true);
    try {
      const bytes =
        activeDoc.kind === 'pdf'
          ? activeDoc.data
          : await editorRef.current?.exportBytes();
      if (!bytes) throw new Error('저장할 데이터를 생성하지 못했습니다.');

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
        closeToHome();
      } else {
        notifyAdAction();
      }
      return true;
    } catch (err) {
      showToast(err instanceof Error ? err.message : '저장 중 오류가 발생했습니다.');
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
      if (!bytes) throw new Error('내보낼 데이터를 생성하지 못했습니다.');

      const normalizedName = ensureExtension(activeDoc.name, activeDoc.kind);
      const res = await exportOrShareFile(normalizedName, activeDoc.kind, bytes);
      showToast(res.message);
      notifyAdAction();
    } catch (err) {
      showToast(err instanceof Error ? err.message : '내보내기 중 오류가 발생했습니다.');
    } finally {
      setSaving(false);
    }
  };

  const handleSubscribe = async (plan: 'monthly' | 'yearly') => {
    setBillingBusy(true);
    try {
      const res = await purchaseAdFree(plan);
      if (res.message) showToast(res.message);
      await refreshBilling();
      if (res.isAdFree) setShowProModal(false);
    } finally {
      setBillingBusy(false);
    }
  };

  const handleRestorePurchases = async () => {
    setBillingBusy(true);
    try {
      const isAdFree = await restoreAdFreePurchases();
      await refreshBilling();
      showToast(isAdFree ? '광고 제거 구독이 복원되었습니다!' : '복원할 활성 구독이 없습니다.');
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
            title="홈으로"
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
              aria-label="파일 이름"
              className="min-w-0 flex-1 truncate rounded px-1.5 py-1 text-sm font-semibold text-slate-900 outline-none focus:bg-slate-100"
            />
            {isDirty && (
              <span className="shrink-0 rounded-full bg-amber-100 px-2 py-0.5 text-[10px] font-semibold text-amber-700">
                수정됨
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
              <span>{saving ? '저장 중' : '저장'}</span>
            </button>
          )}

          <button
            type="button"
            disabled={saving}
            title="다른 이름으로 저장 / 공유"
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
              <h3 className="text-base font-extrabold text-slate-900">변경사항을 저장할까요?</h3>
              <p className="mt-1.5 text-xs leading-relaxed text-slate-600">
                <b>{activeDoc.name}</b>에 저장하지 않은 수정 내용이 있습니다. 저장한 뒤 앱 홈으로 돌아갈 수 있습니다.
              </p>
              <div className="mt-5 flex flex-col gap-2">
                <button
                  type="button"
                  disabled={saving}
                  onClick={() => handleSaveDocument(true)}
                  className="flex w-full items-center justify-center gap-1.5 rounded-xl bg-blue-600 py-3 text-sm font-bold text-white shadow-xs hover:bg-blue-700 disabled:opacity-50"
                >
                  <Save className="h-4 w-4" />
                  {saving ? '저장 중...' : '저장 후 닫기'}
                </button>
                <button
                  type="button"
                  disabled={saving}
                  onClick={closeToHome}
                  className="w-full rounded-xl bg-rose-50 py-2.5 text-sm font-semibold text-rose-600 hover:bg-rose-100"
                >
                  저장 안 함 (그냥 닫기)
                </button>
                <button
                  type="button"
                  disabled={saving}
                  onClick={() => setShowExitModal(false)}
                  className="w-full rounded-xl bg-slate-100 py-2.5 text-sm font-semibold text-slate-700 hover:bg-slate-200"
                >
                  계속 편집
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
          <div className="flex items-center justify-between">
            <div>
              <h1 className="text-xl font-extrabold tracking-tight">AllPick Office</h1>
              <p className="mt-0.5 text-xs text-blue-100">
                Word · Excel · PowerPoint 편집 & PDF 뷰어
              </p>
            </div>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={async () => {
                  await refreshBilling();
                  setShowProModal(true);
                }}
                className={`flex items-center gap-1 rounded-full px-2.5 py-1 text-[11px] font-bold shadow-xs transition active:scale-95 ${
                  billingStatus.isAdFree
                    ? 'bg-emerald-400/25 text-emerald-100 ring-1 ring-emerald-300/50'
                    : 'bg-amber-400 text-slate-950 hover:bg-amber-300'
                }`}
              >
                <Crown className="h-3.5 w-3.5" />
                <span>{billingStatus.isAdFree ? 'PRO 적용중' : '광고 없애기'}</span>
              </button>
              <span className="rounded-full bg-white/15 px-2.5 py-1 text-[11px] font-semibold backdrop-blur-xs">
                100% 오프라인
              </span>
            </div>
          </div>

          {/* Primary Open File CTA */}
          <button
            type="button"
            onClick={handleOpenFileClick}
            className="mt-5 flex w-full items-center justify-center gap-2.5 rounded-2xl bg-white px-5 py-3.5 text-sm font-bold text-blue-800 shadow-lg transition hover:bg-blue-50 active:scale-[0.99]"
          >
            <FolderOpen className="h-5 w-5 text-blue-600" />
            <span>오피스 / PDF 파일 열기</span>
          </button>
          <p className="mt-2 text-center text-[11px] text-blue-200">
            .docx · .xlsx · .pptx 열기/수정/다시 저장 · .pdf 뷰어 지원
          </p>
        </div>
      </header>

      {/* Scrollable Body */}
      <main className="safe-bottom flex-1 overflow-y-auto px-4 py-5">
        <div className="mx-auto max-w-2xl space-y-6">
          {/* Create New Document Cards */}
          <section>
            <h2 className="mb-2.5 text-xs font-bold tracking-wide text-slate-500">
              새 오피스 파일 만들기
            </h2>
            <div className="grid grid-cols-3 gap-2.5">
              {(
                [
                  { kind: 'docx', title: 'Word', sub: '문서 작성', bg: 'bg-blue-50 text-blue-700 border-blue-200' },
                  { kind: 'xlsx', title: 'Excel', sub: '표·수식', bg: 'bg-emerald-50 text-emerald-700 border-emerald-200' },
                  { kind: 'pptx', title: 'PowerPoint', sub: '슬라이드', bg: 'bg-orange-50 text-orange-700 border-orange-200' },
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
              <span>샘플 파일로 바로 테스트하기</span>
            </div>
            <div className="grid grid-cols-2 gap-2 sm:grid-cols-4">
              {(
                [
                  { kind: 'docx', label: '샘플 Word' },
                  { kind: 'xlsx', label: '샘플 Excel' },
                  { kind: 'pptx', label: '샘플 PPT' },
                  { kind: 'pdf', label: '샘플 PDF' },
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
                최근 파일 ({filteredRecents.length})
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
                    {k === 'all' ? '전체' : k.toUpperCase()}
                  </button>
                ))}
              </div>
            </div>

            {filteredRecents.length === 0 ? (
              <div className="rounded-2xl border border-dashed border-slate-300 bg-white px-4 py-10 text-center">
                <p className="text-sm font-semibold text-slate-600">최근 열어본 파일이 없습니다</p>
                <p className="mt-1 text-xs text-slate-400">
                  위에서 기기 파일을 열거나 샘플 파일로 바로 체험해 보세요.
                </p>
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
                          {formatRelativeTime(item.updatedAt)}
                        </p>
                      </div>
                      <button
                        type="button"
                        title="목록에서 삭제"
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
        </div>
      </main>

      {showProModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-xs">
          <div className="w-full max-w-sm rounded-2xl bg-white p-5 shadow-2xl">
            <div className="flex items-start justify-between gap-2">
              <div className="flex items-center gap-2">
                <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-amber-100 text-amber-600">
                  <Crown className="h-5 w-5" />
                </div>
                <div>
                  <h3 className="text-base font-extrabold text-slate-900">광고 없애기 (Allpick PRO)</h3>
                  <p className="text-[11px] text-slate-500">배너 · 사용 전/후 전면 광고 완전 제거</p>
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
                <p className="text-sm font-bold text-emerald-700">✅ 광고 제거 구독이 적용 중입니다</p>
                <p className="mt-1 text-xs text-emerald-600">모든 광고 없이 쾌적하게 이용하실 수 있습니다.</p>
              </div>
            ) : (
              <div className="mt-4 space-y-2.5">
                <button
                  type="button"
                  disabled={billingBusy}
                  onClick={() => handleSubscribe('yearly')}
                  className="relative flex w-full items-center justify-between rounded-2xl border-2 border-blue-600 bg-blue-50/70 p-3.5 text-left transition hover:bg-blue-50 disabled:opacity-60"
                >
                  <div>
                    <div className="flex items-center gap-1.5">
                      <span className="text-sm font-extrabold text-slate-900">1년 구독</span>
                      <span className="rounded-full bg-blue-600 px-2 py-0.5 text-[10px] font-bold text-white">
                        50% 할인 · BEST
                      </span>
                    </div>
                    <p className="mt-0.5 text-[11px] text-slate-600">월 ₩2,500 수준 · 언제든 해지 가능</p>
                  </div>
                  <span className="shrink-0 text-sm font-extrabold text-blue-700">
                    {billingStatus.yearlyPrice}
                  </span>
                </button>

                <button
                  type="button"
                  disabled={billingBusy}
                  onClick={() => handleSubscribe('monthly')}
                  className="flex w-full items-center justify-between rounded-2xl border border-slate-200 bg-white p-3.5 text-left transition hover:border-slate-300 hover:bg-slate-50 disabled:opacity-60"
                >
                  <div>
                    <span className="text-sm font-bold text-slate-900">월간 구독</span>
                    <p className="mt-0.5 text-[11px] text-slate-500">매월 자동 갱신 · 언제든 해지 가능</p>
                  </div>
                  <span className="shrink-0 text-sm font-bold text-slate-800">
                    {billingStatus.monthlyPrice}
                  </span>
                </button>
              </div>
            )}

            <div className="mt-4 flex items-center justify-between gap-2 border-t border-slate-100 pt-3">
              <button
                type="button"
                disabled={billingBusy}
                onClick={handleRestorePurchases}
                className="rounded-lg px-3 py-2 text-xs font-semibold text-blue-600 hover:bg-blue-50 disabled:opacity-50"
              >
                구독 복원
              </button>
              <button
                type="button"
                onClick={() => setShowProModal(false)}
                className="rounded-lg bg-slate-100 px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-200"
              >
                닫기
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
