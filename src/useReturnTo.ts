import { useCallback, useLayoutEffect, useRef } from 'react';
import { useLocation, useNavigate } from 'react-router-dom';

export function useReturnTo(fallback: string) {
  const { key, state } = useLocation();
  const navigate = useNavigate();
  const hasOrigin = typeof state?.flowOrigin === 'string';
  // An async save can finish after the user has already left this entry.
  const currentKey = useRef<string | null>(null);

  useLayoutEffect(() => {
    currentKey.current = key;
    return () => { currentKey.current = null; };
  }, [key]);

  const returnTo = useCallback(() => {
    if (currentKey.current !== key) return;
    if (hasOrigin) void navigate(-1);
    else void navigate(fallback, { replace: true });
  }, [fallback, hasOrigin, key, navigate]);

  const replaceWith = useCallback((destination: string) => {
    if (currentKey.current === key) void navigate(destination, { replace: true });
  }, [key, navigate]);

  return { returnTo, replaceWith };
}
