'use client';
import { useEffect, useState } from "react";

export type Theme = "light" | "dark";
const KEY = "caretrack-theme";

/** Light/dark theme stored in localStorage and applied as <html data-theme="…">. */
export function useTheme() {
  const [theme, setTheme] = useState<Theme>("light");
  useEffect(() => {
    const saved = (document.documentElement.dataset.theme as Theme) || "light";
    setTheme(saved);
  }, []);
  const apply = (t: Theme) => {
    setTheme(t);
    document.documentElement.dataset.theme = t;
    try { localStorage.setItem(KEY, t); } catch {}
  };
  return { theme, toggle: () => apply(theme === "dark" ? "light" : "dark") };
}

/** Inline script for <head>: applies the saved/system theme before first paint (no flash). */
export const themeInitScript = `(function(){try{var t=localStorage.getItem('${KEY}');if(!t){t=window.matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light'}document.documentElement.dataset.theme=t}catch(e){}})();`;
