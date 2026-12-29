"use client";
import { useEffect, useState, useRef } from "react";
import {
  Menu,
  Sun,
  Moon,
  Search,
  ChevronRight,
  ArrowRight,
  Bookmark,
  PanelLeft,
} from "lucide-react";
import { Tab, tabs, match, byId } from "./catalog";
import { useLibrary } from "./state";
import { Detail } from "./detail";
import { Home, Listing, Badge } from "./views";
export default function Page() {
  const lib = useLibrary(),
    { s, set, ready, error } = lib;
  const [path, go] = useState("home"),
    [menu, show] = useState(false),
    [query, find] = useState(""),
    [focus, suggest] = useState(false),
    [collapsed, shrink] = useState(false);
  const input = useRef<HTMLInputElement>(null);
  useEffect(() => {
    if (!ready) return;
    function route() {
      const p = location.hash.slice(1) || "home",
        x = byId.get(p);
      document.title =
        (x?.title ||
          (Object.hasOwn(tabs, p) ? tabs[p as Tab][0] : "Excel learning")) +
        " · ExcelForge";
      go(p);
      show(false);
      find("");
      suggest(false);
      input.current?.blur();
      window.scrollTo(0, 0);
      if (x)
        set((v) => ({
          ...v,
          last: x.m === "lessons" ? p : v.last,
          recent: [p, ...v.recent.filter((n) => n !== p)].slice(0, 40),
        }));
    }
    function key(e: KeyboardEvent) {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {
        e.preventDefault();
        input.current?.focus();
      }
      if (e.key === "Escape") {
        show(false);
        suggest(false);
        input.current?.blur();
      }
    }
    route();
    window.addEventListener("hashchange", route);
    window.addEventListener("keydown", key);
    return () => {
      window.removeEventListener("hashchange", route);
      window.removeEventListener("keydown", key);
    };
  }, [ready, set]);
  const [base, params] = path.split("?"),
    tab = base.split("/")[0] as Tab,
    x = byId.get(path);
  if (!ready) return <div className="loading">Loading ExcelForge…</div>;
  const groups: [string, Tab[]][] = [
    ["Workspace", ["home", "progress"]],
    [
      "Learning",
      [
        "lessons",
        "vba",
        "formulas",
        "shortcuts",
        "advanced",
        "ai",
        "projects",
        "practice",
        "career",
      ],
    ],
    ["Personal", ["saved", "notes", "recent"]],
  ];
  const valid = Object.hasOwn(tabs, tab) && (!base.includes("/") || x);
  return (
    <div
      className={
        "shell " +
        (s.dark ? "dark " : "") +
        (menu ? "open " : "") +
        (collapsed ? "compact" : "")
      }
    >
      {menu && (
        <button
          className="overlay"
          aria-label="Close navigation"
          onClick={() => show(false)}
        />
      )}
      <aside>
        <a href="#home" className="brand" onClick={() => show(false)}>
          Excel<span>Forge</span>
        </a>
        <nav>
          {groups.map(([label, group]) => (
            <div key={label}>
              <div className="group">{label}</div>
              {group.map((t) => {
                const [name, I] = tabs[t];
                return (
                  <a
                    key={t}
                    href={"#" + t}
                    onClick={() => show(false)}
                    className={tab === t ? "active" : ""}
                  >
                    <I />
                    {name}
                  </a>
                );
              })}
            </div>
          ))}
        </nav>
        <a href="#progress" className="account">
          <b>EF</b>
          <div>
            Personal workspace<small>Local profile</small>
          </div>
          <ChevronRight />
        </a>
      </aside>
      <main>
        <header>
          <button
            className="mobile"
            aria-label="Menu"
            onClick={() => show(true)}
          >
            <Menu />
          </button>
          <button
            className="desktop"
            aria-label="Toggle sidebar"
            onClick={() => shrink(!collapsed)}
          >
            <PanelLeft />
          </button>
          <div className="crumb">
            <a href="#home">Home</a>
            <ChevronRight />
            <a href={"#" + tab}>{valid ? tabs[tab][0] : "Missing page"}</a>
            {x && (
              <>
                <ChevronRight />
                <span>{x.title}</span>
              </>
            )}
          </div>
          <div
            className="global"
            onBlur={(e) => {
              if (!e.currentTarget.contains(e.relatedTarget)) suggest(false);
            }}
          >
            <Search />
            <input
              ref={input}
              type="search"
              aria-label="Global search"
              placeholder="Search ExcelForge…"
              value={query}
              onFocus={() => suggest(true)}
              onChange={(e) => {
                find(e.target.value);
                suggest(true);
              }}
              onKeyDown={(e) => {
                if (e.key === "Enter") {
                  location.hash = "search?q=" + encodeURIComponent(query);
                  suggest(false);
                  input.current?.blur();
                }
              }}
            />
            {!query && <kbd>Ctrl K</kbd>}
            {focus && (
              <div className="panel suggestions">
                <small>{query ? "Suggested results" : "Quick access"}</small>
                {(query
                  ? match(query, "search").slice(0, 6)
                  : ["lessons/1", "vba/1", "formulas/1", "practice/1"].map(
                      (id) => byId.get(id)!,
                    )
                ).map((y) => (
                  <a
                    href={"#" + y.id}
                    key={y.id}
                    onClick={() => suggest(false)}
                  >
                    <Badge m={y.m} />
                    {y.title}
                  </a>
                ))}
                <a
                  className="link"
                  href={"#search?q=" + encodeURIComponent(query)}
                  onClick={() => suggest(false)}
                >
                  Search all modules <ArrowRight />
                </a>
              </div>
            )}
          </div>
          <button
            aria-label="Toggle theme"
            onClick={() => set({ ...s, dark: !s.dark })}
          >
            {s.dark ? <Sun /> : <Moon />}
          </button>
          <a className="topmark" href="#saved" aria-label="Bookmarks">
            <Bookmark />
          </a>
        </header>
        <div className="content">
          {error && (
            <p role="alert">
              Local storage unavailable. Changes will only last this session.
            </p>
          )}
          {!valid ? (
            <a href="#home">Page unavailable. Return to dashboard.</a>
          ) : x ? (
            <Detail key={x.id} x={x} lib={lib} />
          ) : tab === "home" ? (
            <Home lib={lib} />
          ) : (
            <Listing
              key={path}
              lib={lib}
              tab={tab}
              query={new URLSearchParams(params).get("q") || ""}
            />
          )}
        </div>
      </main>
    </div>
  );
}
