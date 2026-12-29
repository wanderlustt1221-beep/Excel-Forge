"use client";
import { useState } from "react";
import {
  ChevronRight,
  ArrowRight,
  ArrowUpRight,
  Bookmark,
  Play,
  CalendarDays,
  CircleCheck,
  Clock3,
  Printer,
  GraduationCap,
  BookOpen,
} from "lucide-react";
import {
  mods,
  modules,
  Tab,
  Mod,
  tabs,
  match,
  items,
  byId,
  levels,
  Item,
} from "./catalog";
import { Library } from "./state";

export function Badge({ m }: { m: Mod }) {
  const [, Icon, color] = modules[m];
  return (
    <span className={"badge " + color}>
      <Icon />
    </span>
  );
}
function Card({ m }: { m: Mod }) {
  const [name, , , unit, rows] = modules[m];
  return (
    <a className="panel card" href={"#" + m}>
      <Badge m={m} />
      <ArrowUpRight className="up" />
      <h3>{name}</h3>
      <span>
        {rows.length} {unit}
      </span>
    </a>
  );
}
function Row({ x, lib }: { x: Item; lib: Library }) {
  const { s, toggle } = lib;
  return (
    <div className="item">
      <a href={"#" + x.id}>
        <Badge m={x.m} />
        <div>
          <strong>
            {x.title}{" "}
            {s.done.includes(x.id) && <CircleCheck className="tick" />}
          </strong>
          <small>
            {x.m === "lessons"
              ? x.d[0] + " · "
              : x.m === "shortcuts"
                ? x.d[1] + " · "
                : ""}
            {x.cat} · {x.level}
          </small>
        </div>
      </a>
      <button
        aria-label={"Bookmark " + x.title}
        aria-pressed={s.saved.includes(x.id)}
        onClick={() => toggle("saved", x.id)}
      >
        <Bookmark fill={s.saved.includes(x.id) ? "currentColor" : "none"} />
      </button>
    </div>
  );
}
function Progress({ lib }: { lib: Library }) {
  const { s } = lib;
  const total = modules.lessons[4].length,
    done = s.done.filter((n) => n.startsWith("lessons/")).length,
    p = Math.round((done / total) * 100);
  return (
    <a href="#progress" className="panel progress">
      <div className="row">
        <h2>My progress</h2>
        <ChevronRight />
      </div>
      <div className="stats">
        <div
          className="ring"
          style={{
            background:
              "conic-gradient(var(--green) " + p + "%,var(--track) 0)",
          }}
        >
          <div>
            <b>{p}%</b>
            <small>Masterclass</small>
          </div>
        </div>
        <div className="counts">
          {(
            [
              [GraduationCap, "Lessons", done + " / " + total],
              [
                CircleCheck,
                "Challenges",
                s.done.filter((k) => k.startsWith("practice/")).length +
                  " / 12",
              ],
              [
                Bookmark,
                "VBA saved",
                s.saved.filter((k) => k.startsWith("vba/")).length,
              ],
            ] as const
          ).map(([I, label, val]) => (
            <div key={String(label)}>
              <I />
              {String(label)}
              <b>{String(val)}</b>
            </div>
          ))}
        </div>
      </div>
    </a>
  );
}
export function Home({ lib }: { lib: Library }) {
  const { s } = lib;
  const lesson = byId.get(s.last),
    next =
      (lesson && !s.done.includes(lesson.id)
        ? lesson
        : items.find((x) => x.m === "lessons" && !s.done.includes(x.id))) ||
      items[0];
  const now = new Date(),
    day = Math.floor(
      Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) / 86400000,
    );
  const recent = s.recent.map((n) => byId.get(n)).filter((x): x is Item => !!x);
  return (
    <>
      <div className="row welcome">
        <div>
          <h1>
            {s.recent.length ? "Welcome back" : "Welcome to ExcelForge"}
            <em>.</em>
          </h1>
          <p>Your personal Excel learning and automation hub.</p>
        </div>
        <span className="date">
          <CalendarDays />
          {now.toLocaleDateString("en-US", {
            weekday: "long",
            month: "short",
            day: "numeric",
            year: "numeric",
          })}
        </span>
      </div>
      <div className="duo">
        <a className="hero" href={"#" + next.id}>
          <span className="eyebrow">
            <GraduationCap />
            Excel Masterclass
          </span>
          <h2>{next.title}</h2>
          <div className="meta">
            <BookOpen />
            Lesson {String(next.i + 1).padStart(2, "0")} of 19 <i /> <Clock3 />
            {next.d[0]}
          </div>
          <span className="start">
            <Play fill="currentColor" />
            {lesson ? "Continue learning" : "Start learning"}
          </span>
        </a>
        <Progress lib={lib} />
      </div>
      <div className="row heading">
        <h2>Explore modules</h2>
        <a className="link" href="#search">
          View all <ArrowRight />
        </a>
      </div>
      <div className="grid">
        {mods.slice(0, 8).map((m) => (
          <Card m={m} key={m} />
        ))}
      </div>
      <div className="duo lower">
        <section className="panel">
          <div className="row">
            <h2>Popular VBA tools</h2>
            <a className="link" href="#vba">
              View all <ArrowRight />
            </a>
          </div>
          {["1", "3", "4", "9"].map((k) => (
            <Row key={k} x={byId.get("vba/" + k)!} lib={lib} />
          ))}
        </section>
        <section className="panel">
          <h2>Daily picks</h2>
          {(["shortcuts", "formulas"] as const).map((m) => {
            const x = byId.get(m + "/" + ((day % modules[m][4].length) + 1))!;
            return (
              <a className="pick" key={m} href={"#" + x.id}>
                <span className="eyebrow">
                  {m === "shortcuts" ? "Shortcut" : "Formula"} of the day
                </span>
                <strong>{m === "shortcuts" ? x.d[1] : x.title}</strong>
                <small>{m === "shortcuts" ? x.title : x.desc}</small>
              </a>
            );
          })}
        </section>
      </div>
      <div className="duo lower">
        <section className="panel">
          <div className="row">
            <h2>Recently viewed</h2>
            <a className="link" href="#recent">
              History <ArrowRight />
            </a>
          </div>
          {recent.length ? (
            recent.slice(0, 4).map((x) => <Row key={x.id} x={x} lib={lib} />)
          ) : (
            <p>Open a lesson, tool or guide to find it here later.</p>
          )}
        </section>
        <section className="panel">
          <h2>Recommended path</h2>
          {(
            ["lessons", "formulas", "practice", "projects", "career"] as Mod[]
          ).map((m, i) => (
            <a key={m} className="path" href={"#" + m}>
              {i + 1}. {modules[m][0]}
              <ChevronRight />
            </a>
          ))}
        </section>
      </div>
    </>
  );
}
export function Listing({
  tab,
  lib,
  query,
}: {
  tab: Tab;
  lib: Library;
  query: string;
}) {
  const { s } = lib;
  const [q, find] = useState(query),
    [cat, filter] = useState(""),
    [level, setLevel] = useState(""),
    [module, pick] = useState(""),
    [mac, setMac] = useState(false);
  const custom =
    tab === "recent"
      ? s.recent
      : tab === "saved"
        ? s.saved
        : tab === "notes"
          ? Object.keys(s.notes).filter((n) => s.notes[n].trim())
          : null;
  const source = (module as Mod) || tab;
  const cats = Array.from(new Set(match("", source).map((x) => x.cat))).sort();
  let rows = match(q, source, cat, level).filter((x) => !mac || x.d[4]);
  if (custom)
    rows = rows
      .filter((x) => custom.includes(x.id))
      .sort((a, b) => custom.indexOf(a.id) - custom.indexOf(b.id));
  const reset = () => {
    find("");
    filter("");
    setLevel("");
    pick("");
    setMac(false);
  };
  if (tab === "progress")
    return (
      <>
        <h1>My progress</h1>
        <p>
          {s.done.length} items completed ·{" "}
          {s.saved.filter((k) => k.startsWith("vba/")).length} bookmarked
          programs · Saved in this browser
        </p>
        <div className="panel list">
          {mods.map((m) => {
            const n = s.done.filter((k) => k.startsWith(m + "/")).length,
              t = modules[m][4].length;
            return (
              <a className="meter" href={"#" + m} key={m}>
                <Badge m={m} />
                <div>
                  <div className="row">
                    <strong>{modules[m][0]}</strong>
                    {n} / {t}
                  </div>
                  <progress value={n} max={t} />
                </div>
              </a>
            );
          })}
        </div>
        {s.done.map(
          (id) => byId.get(id) && <Row key={id} x={byId.get(id)!} lib={lib} />,
        )}
      </>
    );
  return (
    <>
      <div className="row">
        <h1>{tabs[tab][0]}</h1>
        {tab === "shortcuts" && (
          <button className="btn" onClick={() => window.print()}>
            <Printer />
            Print cheat sheet
          </button>
        )}
      </div>
      {tab === "shortcuts" && (
        <p>
          English desktop Excel · US keyboard · Commas indicate a sequence. Some
          keys require Fn. Filter before printing.
        </p>
      )}
      {tab === "ai" && (
        <p>
          Offline prompts and practical workflows. Use synthetic data with an
          approved AI service.
        </p>
      )}
      {tab === "lessons" && (
        <p>
          19 timestamped chapters with independent practice guides. Video
          playback requires YouTube access.
        </p>
      )}
      <div className="filters flex">
        <input
          type="search"
          aria-label="Filter results"
          placeholder="Search this collection…"
          value={q}
          onChange={(e) => find(e.target.value)}
        />
        {!mods.includes(tab as Mod) && (
          <select
            aria-label="Module"
            value={module}
            onChange={(e) => {
              pick(e.target.value);
              filter("");
            }}
          >
            <option value="">All modules</option>
            {mods.map((m) => (
              <option key={m} value={m}>
                {modules[m][0]}
              </option>
            ))}
          </select>
        )}
        <select
          aria-label="Category"
          value={cat}
          onChange={(e) => filter(e.target.value)}
        >
          <option value="">All categories</option>
          {cats.map((c) => (
            <option key={c}>{c}</option>
          ))}
        </select>
        <select
          aria-label="Difficulty"
          value={level}
          onChange={(e) => setLevel(e.target.value)}
        >
          <option value="">All levels</option>
          {levels.map((c) => (
            <option key={c}>{c}</option>
          ))}
        </select>
        {tab === "shortcuts" && (
          <select
            aria-label="Platform"
            value={mac ? "Mac" : "Windows"}
            onChange={(e) => setMac(e.target.value === "Mac")}
          >
            <option>Windows</option>
            <option>Mac</option>
          </select>
        )}
        <button className="btn" onClick={reset}>
          Clear
        </button>
      </div>
      <p>
        {rows.length} {rows.length === 1 ? "result" : "results"}{" "}
        {tab === "shortcuts" && (mac ? "· Mac" : "· Windows")}
      </p>
      <section className="panel list">
        {rows.length ? (
          rows.map((x) => (
            <div key={x.id}>
              {tab === "shortcuts" ? (
                <a className="keyrow" href={"#" + x.id}>
                  <kbd>{x.d[mac ? 4 : 1]}</kbd>
                  <strong>{x.title}</strong>
                  <small>{x.cat}</small>
                </a>
              ) : (
                <Row x={x} lib={lib} />
              )}
              {tab === "notes" && <p>{s.notes[x.id]}</p>}
            </div>
          ))
        ) : (
          <p>
            {custom && !custom.length
              ? "Open any guide to add notes, bookmark it or return to it later."
              : "No matches. Clear filters or try a shorter search."}
          </p>
        )}
      </section>
    </>
  );
}
