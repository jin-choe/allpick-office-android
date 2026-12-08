export type DocKind = 'docx' | 'xlsx' | 'pptx' | 'pdf';

export interface OpenedDocument {
  id: string;
  name: string;
  kind: DocKind;
  data: Uint8Array;
  updatedAt: number;
  size: number;
  /** Desktop Chromium File System Access handle for direct overwrite when available */
  fileHandle?: FileSystemFileHandle;
  /** Android content:// URI when opened from external file manager / KakaoTalk */
  sourceUri?: string;
}

export interface RecentDocumentMeta {
  id: string;
  name: string;
  kind: DocKind;
  updatedAt: number;
  size: number;
}

export interface EditorHandle {
  exportBytes: () => Promise<Uint8Array>;
}

export const DOC_META: Record<
  DocKind,
  {
    label: string;
    shortLabel: string;
    ext: string;
    mime: string;
    colorClass: string;
    badgeBg: string;
    editable: boolean;
  }
> = {
  docx: {
    label: 'Word 문서',
    shortLabel: 'DOCX',
    ext: '.docx',
    mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    colorClass: 'text-blue-600',
    badgeBg: 'bg-blue-600',
    editable: true,
  },
  xlsx: {
    label: 'Excel 시트',
    shortLabel: 'XLSX',
    ext: '.xlsx',
    mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    colorClass: 'text-emerald-600',
    badgeBg: 'bg-emerald-600',
    editable: true,
  },
  pptx: {
    label: 'PowerPoint',
    shortLabel: 'PPTX',
    ext: '.pptx',
    mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    colorClass: 'text-orange-600',
    badgeBg: 'bg-orange-600',
    editable: true,
  },
  pdf: {
    label: 'PDF 뷰어',
    shortLabel: 'PDF',
    ext: '.pdf',
    mime: 'application/pdf',
    colorClass: 'text-rose-600',
    badgeBg: 'bg-rose-600',
    editable: false,
  },
};

export function detectDocKind(filename: string): DocKind | null {
  const lower = filename.toLowerCase().trim();
  if (lower.endsWith('.docx')) return 'docx';
  if (lower.endsWith('.xlsx')) return 'xlsx';
  if (lower.endsWith('.pptx')) return 'pptx';
  if (lower.endsWith('.pdf')) return 'pdf';
  return null;
}

export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function formatRelativeTime(timestamp: number): string {
  const diff = Date.now() - timestamp;
  const min = Math.floor(diff / 60000);
  if (min < 1) return '방금 전';
  if (min < 60) return `${min}분 전`;
  const hr = Math.floor(min / 60);
  if (hr < 24) return `${hr}시간 전`;
  const days = Math.floor(hr / 24);
  if (days < 7) return `${days}일 전`;
  return new Date(timestamp).toLocaleDateString('ko-KR');
}
