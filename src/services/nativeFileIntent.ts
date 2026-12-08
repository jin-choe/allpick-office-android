import { Capacitor, registerPlugin, type PluginListenerHandle } from '@capacitor/core';

export interface IncomingExternalFile {
  empty?: boolean;
  name?: string;
  uri?: string;
  mimeType?: string;
  base64?: string;
}

interface FileIntentPluginInterface {
  getPendingFile(): Promise<IncomingExternalFile>;
  writeToUri(options: { uri: string; base64: string }): Promise<{ ok: boolean }>;
  addListener(
    eventName: 'externalFileOpened',
    listenerFunc: (file: IncomingExternalFile) => void,
  ): Promise<PluginListenerHandle>;
}

const FileIntent = registerPlugin<FileIntentPluginInterface>('FileIntent');

export function base64ToUint8(base64: string): Uint8Array {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export async function consumePendingExternalFile(): Promise<IncomingExternalFile | null> {
  if (!Capacitor.isNativePlatform()) return null;
  try {
    const res = await FileIntent.getPendingFile();
    if (!res || res.empty || !res.base64) return null;
    return res;
  } catch {
    return null;
  }
}

export async function listenExternalFiles(
  onFile: (file: IncomingExternalFile) => void,
): Promise<(() => void) | null> {
  if (!Capacitor.isNativePlatform()) return null;
  try {
    const handle = await FileIntent.addListener('externalFileOpened', (file) => {
      if (file && file.base64) onFile(file);
    });
    return () => {
      handle.remove().catch(() => {});
    };
  } catch {
    return null;
  }
}

export async function tryWriteDirectToAndroidUri(
  uri: string | undefined,
  base64: string,
): Promise<boolean> {
  if (!uri || !Capacitor.isNativePlatform()) return false;
  try {
    const res = await FileIntent.writeToUri({ uri, base64 });
    return Boolean(res?.ok);
  } catch {
    return false;
  }
}
