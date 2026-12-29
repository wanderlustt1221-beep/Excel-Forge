import {
  GraduationCap,
  SquareTerminal,
  SquareFunction,
  Keyboard,
  ChartNoAxesCombined,
  Sparkles,
  BriefcaseBusiness,
  FlaskConical,
  Layers,
  LayoutDashboard,
  Bookmark,
  NotebookPen,
  History,
  ChartPie,
  Search,
} from "lucide-react";
import { course } from "../data/course";
import { formulas } from "../data/formulas";
import { keys } from "../data/keys";
import { macros } from "../data/macros";
import { projects, practice } from "../data/projects";
import { advanced, career, ai } from "../data/guides";
export const modules = {
  lessons: [
    "Excel Masterclass",
    GraduationCap,
    "green",
    "video lessons",
    course,
  ],
  vba: ["VBA Automations", SquareTerminal, "blue", "programs", macros],
  formulas: ["Formula Library", SquareFunction, "violet", "formulas", formulas],
  shortcuts: ["Keyboard Shortcuts", Keyboard, "orange", "shortcuts", keys],
  advanced: ["Advanced Excel", Layers, "teal", "modules", advanced],
  ai: ["AI + Excel Lab", Sparkles, "purple", "AI prompts", ai],
  projects: [
    "Business Projects",
    BriefcaseBusiness,
    "amber",
    "projects",
    projects,
  ],
  practice: ["Practice Lab", FlaskConical, "sky", "challenges", practice],
  career: ["Freelancing", ChartNoAxesCombined, "green", "guides", career],
} as const;
export const extras = {
  home: ["Dashboard", LayoutDashboard],
  progress: ["My Progress", ChartPie],
  saved: ["Bookmarks", Bookmark],
  notes: ["My Notes", NotebookPen],
  recent: ["Recently Viewed", History],
  search: ["Search", Search],
} as const;
export const tabs = { ...modules, ...extras };
export type Mod = keyof typeof modules;
export type Tab = keyof typeof tabs;
export const mods = Object.keys(modules) as Mod[];
export const levels = ["Beginner", "Intermediate", "Advanced"];
export const items = mods.flatMap((m) =>
  modules[m][4].map((d, i) => {
    const title = m === "shortcuts" ? d[2] : m === "practice" ? d[2] : d[1];
    const cat =
      m === "lessons"
        ? i < 8
          ? "Foundations"
          : i < 14
            ? "Analysis"
            : "Professional"
        : m === "projects"
          ? i === 3 || i === 7
            ? "Operations"
            : i === 4 || i === 5
              ? "People"
              : "Accounting"
          : m === "practice"
            ? d[1]
            : d[0];
    const level =
      m === "vba"
        ? d[2]
        : m === "practice"
          ? d[0]
          : levels[
              m === "lessons"
                ? i < 8
                  ? 0
                  : i < 14
                    ? 1
                    : 2
                : m === "advanced"
                  ? 2
                  : m === "formulas"
                    ? /Advanced|Dynamic Array/.test(cat)
                      ? 2
                      : /Basic|Information/.test(cat)
                        ? 0
                        : 1
                    : m === "shortcuts"
                      ? /VBA|Pivot/.test(cat)
                        ? 2
                        : /Data manipulation|Formula editing/.test(cat)
                          ? 1
                          : 0
                      : m === "projects" || m === "ai"
                        ? 1
                        : 0
            ];
    const desc = {
      lessons: d[2],
      shortcuts: d[1],
      projects: d[1],
      practice: d[4],
      formulas: d[3],
      vba: d[4],
      advanced: d[2],
      ai: d[2],
      career: d[2],
    }[m];
    return {
      m,
      i,
      id: m + "/" + (i + 1),
      d,
      title,
      cat,
      level,
      desc,
      search: [
        title,
        modules[m][0],
        cat,
        ...d.filter((_, k) => m !== "vba" || k !== 6),
      ]
        .join(" ")
        .toLowerCase(),
    };
  }),
);
export type Item = (typeof items)[number];
export const byId = new Map(items.map((x) => [x.id, x]));
export function seek(time: string) {
  return time.split(":").reduce((v, n) => 60 * v + Number(n), 0);
}
export function match(term: string, tab: Tab, category = "", level = "") {
  const q = term.trim().toLowerCase();
  const result = items.filter(
    (x) =>
      (!mods.includes(tab as Mod) || x.m === tab) &&
      (!category || x.cat === category) &&
      (!level || x.level === level) &&
      q
        .split(/\s+/)
        .every(
          (w) =>
            x.search.includes(w) || x.search.replaceAll(" ", "").includes(w),
        ),
  );
  const score = (x: Item) =>
    x.title.toLowerCase() === q
      ? 0
      : x.title.toLowerCase().startsWith(q) ||
          x.desc.toLowerCase().startsWith(q)
        ? 1
        : 2;
  return q ? result.sort((a, b) => score(a) - score(b)) : result;
}
