import { useCallback, useEffect, useState } from 'react';
import {
  cycleTheme as cycleTokenTheme,
  getTheme,
  setTheme as setTokenTheme,
  subscribeTheme,
  type ThemeMode,
} from '@agentbuff/tokens';

/**
 * Reactive React hook bound to `@agentbuff/tokens` global theme runtime.
 */
export function useAgentBuffTheme(): {
  theme: ThemeMode;
  setTheme: (next: ThemeMode) => void;
  cycleTheme: () => void;
} {
  const [theme, setLocalTheme] = useState<ThemeMode>(() => getTheme('light'));

  useEffect(() => {
    setLocalTheme(getTheme('light'));
    return subscribeTheme((next) => setLocalTheme(next));
  }, []);

  const setTheme = useCallback((next: ThemeMode) => {
    setTokenTheme(next);
  }, []);

  const cycleTheme = useCallback(() => {
    cycleTokenTheme();
  }, []);

  return { theme, setTheme, cycleTheme };
}
