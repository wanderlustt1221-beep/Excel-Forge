import { useEffect, useState } from "react";
type Store = {
  done: string[];
  saved: string[];
  recent: string[];
  notes: Record<string, string>;
  dark: boolean;
  last: string;
};
const initial: Store = {
  done: [],
  saved: [],
  recent: [],
  notes: {},
  dark: false,
  last: "",
};
export function useLibrary() {
  const [s, set] = useState(initial),
    [ready, start] = useState(false),
    [error, warn] = useState(false);
  useEffect(() => {
    try {
      const raw = localStorage.getItem("forge1");
      if (raw) {
        const v = JSON.parse(raw);
        if (
          !["done", "saved", "recent"].every(
            (k) =>
              Array.isArray(v[k]) &&
              v[k].every((n: unknown) => typeof n === "string"),
          ) ||
          !v.notes ||
          typeof v.notes !== "object" ||
          !Object.values(v.notes).every((n) => typeof n === "string")
        )
          throw Error();
        set({ ...initial, ...v });
      }
    } catch {
      warn(true);
    }
    start(true);
  }, []);
  useEffect(() => {
    if (ready && !error)
      try {
        localStorage.setItem("forge1", JSON.stringify(s));
      } catch {
        warn(true);
      }
  }, [s, ready, error]);
  const toggle = (k: "done" | "saved", id: string) =>
    set((v) => ({
      ...v,
      [k]: v[k].includes(id) ? v[k].filter((n) => n !== id) : [id, ...v[k]],
    }));
  return { s, set, toggle, ready, error };
}
export type Library = ReturnType<typeof useLibrary>;
