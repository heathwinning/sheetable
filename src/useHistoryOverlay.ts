import { useLocation, useNavigate } from 'react-router-dom';

export function useHistoryOverlay<T>(name: string) {
  const { pathname, search, hash, state } = useLocation();
  const navigate = useNavigate();
  const value = state?.[name] as T | undefined;

  return {
    value,
    open: (next: T) => {
      void navigate({ pathname, search, hash }, { state: { ...state, [name]: next } });
    },
    close: () => {
      if (value !== undefined) void navigate(-1);
    },
  };
}
