import { useEffect, useRef } from 'react';
import type { RefObject } from 'react';

interface UsePinchZoomOptions {
  min: number;
  max: number;
  zoom: number;
  setZoom: (next: number) => void;
  step?: number;
}

/**
 * Smooth non-passive two-finger pinch-to-zoom handler for mobile WebView & touch screens.
 * Prevents browser overscroll/scroll jitter during active 2-finger gestures.
 */
export function usePinchZoom(
  containerRef: RefObject<HTMLElement | null>,
  { min, max, zoom, setZoom, step = 0.02 }: UsePinchZoomOptions,
) {
  const zoomRef = useRef(zoom);
  zoomRef.current = zoom;
  const setZoomRef = useRef(setZoom);
  setZoomRef.current = setZoom;

  useEffect(() => {
    const el = containerRef.current;
    if (!el) return;

    let startDist = 0;
    let startZoom = 1;

    const getDist = (t1: Touch, t2: Touch) =>
      Math.hypot(t1.clientX - t2.clientX, t1.clientY - t2.clientY);

    const onTouchStart = (e: TouchEvent) => {
      if (e.touches.length === 2) {
        startDist = getDist(e.touches[0], e.touches[1]);
        startZoom = zoomRef.current;
      }
    };

    const onTouchMove = (e: TouchEvent) => {
      if (e.touches.length === 2 && startDist > 10) {
        e.preventDefault();
        const dist = getDist(e.touches[0], e.touches[1]);
        const ratio = dist / startDist;
        const raw = startZoom * ratio;
        const clamped = Math.max(min, Math.min(max, raw));
        const snapped = Math.round(clamped / step) * step;
        const rounded = Math.round(snapped * 100) / 100;
        setZoomRef.current(rounded);
      }
    };

    const onTouchEnd = (e: TouchEvent) => {
      if (e.touches.length < 2) {
        startDist = 0;
      }
    };

    el.addEventListener('touchstart', onTouchStart, { passive: true });
    el.addEventListener('touchmove', onTouchMove, { passive: false });
    el.addEventListener('touchend', onTouchEnd, { passive: true });
    el.addEventListener('touchcancel', onTouchEnd, { passive: true });

    return () => {
      el.removeEventListener('touchstart', onTouchStart);
      el.removeEventListener('touchmove', onTouchMove);
      el.removeEventListener('touchend', onTouchEnd);
      el.removeEventListener('touchcancel', onTouchEnd);
    };
  }, [containerRef, min, max, step]);
}
