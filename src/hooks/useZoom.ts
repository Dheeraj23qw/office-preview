import { useCallback, useState } from 'react';
import { ZOOM } from '../config.ts';

const clamp = (z: number) => Math.min(ZOOM.max, Math.max(ZOOM.min, Math.round(z * 100) / 100));

export interface ZoomApi {
  zoom: number;
  zoomIn: () => void;
  zoomOut: () => void;
  reset: () => void;
  setZoom: (z: number) => void;
}

export function useZoom(initial: number = ZOOM.default): ZoomApi {
  const [zoom, set] = useState(clamp(initial));
  return {
    zoom,
    zoomIn: useCallback(() => set((z) => clamp(z + (z >= 2 ? 0.25 : ZOOM.step))), []),
    zoomOut: useCallback(() => set((z) => clamp(z - (z > 2 ? 0.25 : ZOOM.step))), []),
    reset: useCallback(() => set(ZOOM.default), []),
    setZoom: useCallback((z: number) => set(clamp(z)), []),
  };
}
