import { useCallback, useEffect, useState, type RefObject } from 'react';

/** Fullscreen API wrapper; `supported` is false on browsers/iframes that disallow it (e.g. iOS Safari). */
export function useFullscreen(ref: RefObject<HTMLElement | null>) {
  const [active, setActive] = useState(false);
  useEffect(() => {
    const onChange = () => setActive(document.fullscreenElement === ref.current && !!ref.current);
    document.addEventListener('fullscreenchange', onChange);
    return () => document.removeEventListener('fullscreenchange', onChange);
  }, [ref]);
  const toggle = useCallback(async () => {
    try {
      if (document.fullscreenElement) await document.exitFullscreen();
      else await ref.current?.requestFullscreen();
    } catch {
      /* user agent refused: stay in normal mode */
    }
  }, [ref]);
  return { active, toggle, supported: typeof document !== 'undefined' && !!document.fullscreenEnabled };
}
