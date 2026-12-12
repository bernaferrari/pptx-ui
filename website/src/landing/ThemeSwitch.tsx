import "./theme-switch.css";
import { Moon, Sun } from "lucide-react";
import { useEffect, useState } from "react";

export const themeKey = "pptx-ui:appearance";
type Theme = "system" | "light" | "dark";

function readTheme(): Theme {
  try {
    const value = localStorage.getItem(themeKey);
    if (value === "light" || value === "dark") return value;
  } catch {
    // A blocked storage API still permits switching for the current page.
  }
  return "system";
}

export function useAppearance() {
  const [preference, setPreference] = useState(readTheme);
  const [dark, setDark] = useState(() => matchMedia("(prefers-color-scheme: dark)").matches);
  useEffect(() => {
    const query = matchMedia("(prefers-color-scheme: dark)");
    const syncSystem = () => setDark(query.matches);
    const syncTabs = (event: StorageEvent) => {
      if (event.key === themeKey || event.key === null) setPreference(readTheme());
    };
    query.addEventListener("change", syncSystem);
    window.addEventListener("storage", syncTabs);
    return () => {
      query.removeEventListener("change", syncSystem);
      window.removeEventListener("storage", syncTabs);
    };
  }, []);
  const system = dark ? "dark" : "light";
  const appearance = preference === "system" ? system : preference;
  function choose(theme: Theme) {
    setPreference(theme);
    try {
      localStorage.setItem(themeKey, theme);
    } catch {
      // Keep the in-memory choice.
    }
  }
  return { appearance, system, choose };
}

export function ThemeSwitch({
  appearance,
  system,
  choose,
}: {
  appearance: string | undefined;
  system: string | undefined;
  choose: (theme: Theme) => void;
}) {
  const next = appearance === "dark" ? "light" : "dark";
  const Icon = next === "dark" ? Moon : Sun;
  const label = "Switch to " + next + " mode";
  return (
    <button
      type="button"
      className="appearance"
      title={label}
      aria-label={label}
      onClick={() => choose(next === system ? "system" : next)}
    >
      <Icon aria-hidden="true" size={18} strokeWidth={1.8} />
    </button>
  );
}
