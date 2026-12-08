import { Capacitor } from '@capacitor/core';
import { Directory, Filesystem } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';
import { DOC_META, type DocKind } from '../types/document';
import { tryWriteDirectToAndroidUri } from './nativeFileIntent';

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

export function ensureExtension(name: string, kind: DocKind): string {
  const ext = DOC_META[kind].ext;
  const trimmed = name.trim() || `문서${ext}`;
  return trimmed.toLowerCase().endsWith(ext) ? trimmed : `${trimmed}${ext}`;
}

function triggerBrowserDownload(filename: string, kind: DocKind, bytes: Uint8Array): void {
  const blob = new Blob([new Uint8Array(bytes)], { type: DOC_META[kind].mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export async function saveBytesToDevice(
  name: string,
  kind: DocKind,
  bytes: Uint8Array,
  fileHandle?: FileSystemFileHandle,
  sourceUri?: string,
): Promise<{ message: string }> {
  const filename = ensureExtension(name, kind);

  if (Capacitor.isNativePlatform()) {
    const b64 = uint8ToBase64(bytes);
    if (sourceUri) {
      const overwritten = await tryWriteDirectToAndroidUri(sourceUri, b64);
      if (overwritten) {
        return { message: `원본 파일(${filename})에 바로 저장되었습니다.` };
      }
    }
    const safeName = filename.replace(/[<>:"/\\|?*]/g, '_');
    const relPath = `AllPickOffice/${safeName}`;
    await Filesystem.writeFile({
      path: relPath,
      data: b64,
      directory: Directory.Documents,
      recursive: true,
    });
    return { message: `Documents/${relPath}에 저장되었습니다.` };
  }

  // Desktop browser direct overwrite when opened via File System Access API
  if (fileHandle && 'createWritable' in fileHandle) {
    try {
      const writable = await fileHandle.createWritable();
      await writable.write(new Uint8Array(bytes));
      await writable.close();
      return { message: `원본 파일(${filename})에 저장되었습니다.` };
    } catch {
      // Fallback to standard download if permission denied
    }
  }

  triggerBrowserDownload(filename, kind, bytes);
  return { message: `${filename} 파일로 저장(다운로드)되었습니다.` };
}

export async function exportOrShareFile(
  name: string,
  kind: DocKind,
  bytes: Uint8Array,
): Promise<{ message: string }> {
  const filename = ensureExtension(name, kind);

  if (Capacitor.isNativePlatform()) {
    const safeName = filename.replace(/[<>:"/\\|?*]/g, '_');
    const cachePath = `share/${safeName}`;
    const result = await Filesystem.writeFile({
      path: cachePath,
      data: uint8ToBase64(bytes),
      directory: Directory.Cache,
      recursive: true,
    });
    await Share.share({
      title: filename,
      url: result.uri,
      dialogTitle: '오피스 파일 공유 / 저장',
    });
    return { message: `${filename} 공유 창을 열었습니다.` };
  }

  const win = window as unknown as {
    showSaveFilePicker?: (opts: unknown) => Promise<FileSystemFileHandle>;
  };
  if (typeof win.showSaveFilePicker === 'function') {
    try {
      const handle = await win.showSaveFilePicker({
        suggestedName: filename,
        types: [
          {
            description: DOC_META[kind].label,
            accept: { [DOC_META[kind].mime]: [DOC_META[kind].ext] },
          },
        ],
      });
      const writable = await handle.createWritable();
      await writable.write(new Uint8Array(bytes));
      await writable.close();
      return { message: `${handle.name}으로 저장되었습니다.` };
    } catch (err) {
      if ((err as DOMException)?.name === 'AbortError') {
        return { message: '저장이 취소되었습니다.' };
      }
    }
  }

  triggerBrowserDownload(filename, kind, bytes);
  return { message: `${filename} 파일로 내보냈습니다.` };
}
