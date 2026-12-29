import { useState } from "react";
import {
  ArrowLeft,
  ArrowRight,
  Bookmark,
  Check,
  Copy,
  Download,
  ExternalLink,
  NotebookPen,
  ChevronDown,
  ChevronUp,
} from "lucide-react";
import { course } from "../data/course";
import { projects } from "../data/projects";
import { byId, Item, modules, seek } from "./catalog";
import type { Library } from "./state";
export function Clip({
  value,
  label = "Copy",
}: {
  value: string;
  label?: string;
}) {
  const [msg, set] = useState("");
  async function copy() {
    try {
      await navigator.clipboard.writeText(value);
      set("Copied!");
    } catch {
      const tmp = document.createElement("textarea");
      tmp.value = value;
      document.body.append(tmp);
      tmp.select();
      try {
        set(
          document.execCommand("copy") ? "Copied!" : "Select and copy manually",
        );
      } catch {
        set("Select and copy manually");
      }
      tmp.remove();
    }
    setTimeout(() => set(""), 2400);
  }
  return (
    <button className="btn" onClick={copy}>
      {msg === "Copied!" ? <Check /> : <Copy />}
      <span aria-live="polite">{msg || label}</span>
    </button>
  );
}
function Code({ code }: { code: string }) {
  const [open, expand] = useState(false),
    [q, find] = useState(""),
    [n, select] = useState(0);
  const [proc, choose] = useState(0);
  const procedures = Array.from(
    code.matchAll(
      /^(?:Public|Private) (?:Function|Sub) (\w+)[\s\S]*?^End (?:Sub|Function)/gm,
    ),
  );
  const lines = code.split("\n");
  const hits = lines.flatMap((l, i) =>
    q && l.toLowerCase().includes(q.toLowerCase()) ? [i] : [],
  );
  function jump() {
    if (!hits.length) return;
    expand(true);
    const row = hits[n % hits.length];
    select(n + 1);
    requestAnimationFrame(() =>
      document
        .getElementById("line" + row)
        ?.scrollIntoView({ block: "center" }),
    );
  }
  return (
    <div className="editor">
      <div className="flex">
        <input
          aria-label="Search code"
          placeholder="Find in code"
          value={q}
          onChange={(e) => {
            find(e.target.value);
            select(0);
          }}
          onKeyDown={(e) => {
            if (e.key === "Enter") jump();
          }}
        />
        {q && <button onClick={jump}>{hits.length} matches ↓</button>}
        <button className="btn" onClick={() => expand(!open)}>
          {open ? <ChevronUp /> : <ChevronDown />}
          {open ? "Collapse" : "Expand"}
        </button>
        <Clip value={code} label="Copy Complete Code" />
      </div>
      <details>
        <summary>Copy one procedure</summary>
        <p>
          For edits to an installed module only. Use the complete code for a new
          installation so all helpers are included.
        </p>
        <div className="flex">
          <select
            aria-label="Procedure"
            value={proc}
            onChange={(e) => choose(+e.target.value)}
          >
            {procedures.map((a, i) => (
              <option value={i} key={a[1]}>
                {a[1]}
              </option>
            ))}
          </select>
          <Clip value={procedures[proc]?.[0] || code} label="Copy procedure" />
        </div>
      </details>
      <pre className={open ? "full" : ""}>
        {lines.map((line, i) => (
          <div
            key={i}
            id={"line" + i}
            className={hits.includes(i) ? "hit" : ""}
          >
            <small>{i + 1}</small>
            {line
              .split(
                /("[^"]*"|'.*$|\b(?:Sub|Function|Option|Explicit|Public|Private|Dim|As|Long|String|Variant|If|Then|Else|End|Set|For|Each|In|Next|With|On|Error|GoTo|Exit|True|False|Nothing|ByVal|ByRef|Do|Loop|While|Resume|Select|Case|Const)\b)/gi,
              )
              .map((t, k) =>
                k % 2 ? (
                  <span
                    key={k}
                    className={
                      t.startsWith("'")
                        ? "comment"
                        : t.startsWith('"')
                          ? "string"
                          : "keyword"
                    }
                  >
                    {t}
                  </span>
                ) : (
                  t
                ),
              )}
          </div>
        ))}
      </pre>
    </div>
  );
}
function Block({
  label,
  value,
  copy = false,
}: {
  label: string;
  value: string;
  copy?: boolean;
}) {
  return (
    <section>
      <h3>{label}</h3>
      {copy ? (
        <div className="snippet">
          <code>{value}</code>
          <Clip value={value} />
        </div>
      ) : (
        <p>{value}</p>
      )}
    </section>
  );
}
function Steps({ value }: { value: string }) {
  return (
    <ol>
      {value.split(/(?<=\.) (?=[A-Z])/).map((t, i) => (
        <li key={i}>{t}</li>
      ))}
    </ol>
  );
}
function Video({ x }: { x: Item }) {
  const [time, , goal, concept, example, task, key] = x.d;
  const seconds = seek(time);
  return (
    <>
      <div className="video">
        <iframe
          key={seconds}
          title={x.title}
          allowFullScreen
          allow="autoplay; encrypted-media; picture-in-picture"
          src={
            "https://www.youtube-nocookie.com/embed/wGBKI6B945w?start=" +
            seconds +
            "&autoplay=1&rel=0"
          }
        />
        <div className="playlist">
          <h3>Masterclass · 19 lessons</h3>
          {course.map(([t, title], i) => (
            <a
              className={x.i === i ? "current" : ""}
              key={t}
              href={"#lessons/" + (i + 1)}
            >
              <b>{i + 1}</b>
              {title}
              <small>{t}</small>
            </a>
          ))}
        </div>
      </div>
      <a
        className="link"
        href={"https://www.youtube.com/watch?v=wGBKI6B945w&t=" + seconds + "s"}
        target="_blank"
        rel="noreferrer"
      >
        Open on YouTube at {time} <ExternalLink />
      </a>
      <p>
        Original ExcelForge study guide · Independent of the video transcript
      </p>
      <Block label="Learning objective" value={goal} />
      <Block label="Key concepts" value={concept} />
      <Block label="Worked example" value={example} />
      <Block label="Practice assignment" value={task} />
      <Block label="Takeaway" value={key} />
    </>
  );
}
function Dataset({ index }: { index: number }) {
  const [name, , data] = projects[index],
    rows = data.split(";");
  return (
    <section>
      <div className="row">
        <h3>Sample data</h3>
        <a
          className="btn"
          download={name + ".csv"}
          href={
            "data:text/csv;charset=utf-8," +
            encodeURIComponent(rows.join("\r\n"))
          }
        >
          <Download />
          Download CSV
        </a>
      </div>
      <div className="scroll">
        <table>
          <tbody>
            {rows.map((r, i) => (
              <tr key={i}>
                {r
                  .split(",")
                  .map((c, j) =>
                    i ? <td key={j}>{c}</td> : <th key={j}>{c}</th>,
                  )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <p>
        Import via Data → From Text/CSV. Preserve IDs as text, dates as dates
        and amounts as numbers.
      </p>
    </section>
  );
}
function Quiz({ x }: { x: Item }) {
  const [value, set] = useState(""),
    [answer, show] = useState(false),
    [result, check] = useState("");
  const norm = (v: string) => v.toLowerCase().replace(/\s+/g, "");
  return (
    <>
      <Block label="Your challenge" value={x.d[4]} />
      <Dataset index={+x.d[3] - 1} />
      <form
        className="flex"
        onSubmit={(e) => {
          e.preventDefault();
          check(
            norm(value) === norm(x.d[5])
              ? "Correct!"
              : "No exact match. Check the example solution for equivalent approaches.",
          );
        }}
      >
        <input
          required
          aria-label="Answer"
          placeholder="Type your answer"
          value={value}
          onChange={(e) => {
            set(e.target.value);
            check("");
          }}
        />
        <button className="primary">Check answer</button>
        <button className="btn" type="button" onClick={() => show(!answer)}>
          {answer ? "Hide" : "Show"} solution
        </button>
      </form>
      <p role="status">{result}</p>
      {(answer || result === "Correct!") && (
        <>
          <Block label="Expected answer" value={x.d[5]} copy />
          <p>{x.d[6]}</p>
        </>
      )}
      <a className="link" href={"#projects/" + x.d[3]}>
        Related business project <ArrowRight />
      </a>
    </>
  );
}
function Body({ x }: { x: Item }) {
  const { m, d, i } = x;
  switch (m) {
    case "lessons":
      return <Video x={x} />;
    case "practice":
      return <Quiz x={x} />;
    case "vba":
      return (
        <>
          <p>{d[4]}</p>
          <Block
            label={"When to use it · Estimated runtime " + d[3]}
            value={d[5]}
          />
          <Block label="Compatibility & dependencies" value={d[11]} />
          <Code code={d[6]} />
          <h3>Install and run Forge{String(i + 1).padStart(2, "0")}</h3>
          <ol>
            <li>
              Back up your data. Open desktop Excel and work with a disposable
              copy first. Recalculate formulas, review hidden rows and clear
              unwanted filters.
            </li>
            <li>
              Open a blank workbook. Press Alt + F11 on Windows to open the VBA
              Editor. Choose Insert → Module in that workbook and paste the
              entire program into the standard module. Use a separate module for
              each tool.
            </li>
            <li>
              Save as Excel Macro-Enabled Workbook (.xlsm). Inspect the source,
              paths and permissions. Enable macros only for this trusted file if
              your organization allows it. Keep global protections enabled.
            </li>
            <li>
              Prepare the input below and activate the intended source workbook
              and sheet. Place the cursor inside the public Forge procedure and
              press F5, or choose Developer → Macros → Forge
              {String(i + 1).padStart(2, "0")} → Run.
            </li>
            <li>
              For repeat runs, choose Developer → Insert → Button (Form
              Control), draw it on the intended worksheet and assign that
              procedure. Verify the active workbook before every run.
            </li>
          </ol>
          <h3>Input requirements & procedure</h3>
          <Steps value={d[7]} />
          <Block label="Sample input" value={d[8]} />
          <Block label="Expected output" value={d[9]} />
          <Block label="Troubleshooting" value={d[10]} />
          <p>
            Reviewed as source only. These macros have not been executed in
            Excel. Compare record counts and totals before saving output. Excel
            for the web cannot run VBA.
          </p>
        </>
      );
    case "projects":
      return (
        <>
          <Block label="Business requirement" value={d[1]} />
          <Dataset index={i} />
          <h3>Implementation</h3>
          <Steps value={d[3]} />
          <Block label="Worksheet formula" value={d[4]} copy />
          <Block label="Expected result" value={d[5]} />
          <h3>Related automation</h3>
          <a className="link" href={"#vba/" + d[6]}>
            {byId.get("vba/" + d[6])?.title} <ArrowRight />
          </a>
          <p>
            Map the sample fields to the program’s input requirements before
            running.
          </p>
        </>
      );
    case "shortcuts":
      return (
        <>
          <Block label="Windows" value={d[1]} copy />
          <Block label="Mac" value={d[4] || "No Mac equivalent listed."} />
          <Block label="Try it" value={d[3]} />
        </>
      );
    case "formulas":
      return (
        <>
          <p>{d[3]}</p>
          {[
            "Syntax",
            "Arguments",
            "Example dataset",
            "Example formula",
            "Expected result",
            "Business application",
            "Common errors & tips",
            "Compatibility",
          ].map((label, k) => (
            <Block
              key={label}
              label={label}
              value={d[[2, 4, 6, 5, 7, 8, 9, 10][k]]}
              copy={k === 0 || k === 3}
            />
          ))}
        </>
      );
    case "ai":
      return (
        <>
          <Block label="Workflow" value={d[2]} />
          <Block label="Offline prompt" value={d[3]} copy />
          <p>
            Copy into your approved AI tool. No AI service is connected. Remove
            confidential information and verify results in a test workbook.
          </p>
        </>
      );
    default:
      return (
        <>
          <Block
            label={m === "advanced" ? "How it works" : "Approach"}
            value={d[2]}
          />
          <Block label="Practical example" value={d[3]} />
          {d[4] && <Block label="Exercise" value={d[4]} />}
        </>
      );
  }
}
export function Detail({ x, lib }: { x: Item; lib: Library }) {
  const { s, set, toggle } = lib,
    { m, id, i } = x;
  return (
    <article className="panel detail">
      <div className="row">
        <span className="eyebrow">
          {x.cat} · {x.level}
        </span>
        <button className="btn" onClick={() => toggle("saved", id)}>
          <Bookmark fill={s.saved.includes(id) ? "currentColor" : "none"} />
          {s.saved.includes(id) ? "Bookmarked" : "Bookmark"}
        </button>
      </div>
      <h1>{x.title}</h1>
      <Body x={x} />
      <h3>
        <NotebookPen />
        Personal notes
      </h3>
      <textarea
        aria-label="Personal notes"
        placeholder="Write a note… Saved automatically in this browser."
        value={s.notes[id] || ""}
        onChange={(e) =>
          set({ ...s, notes: { ...s.notes, [id]: e.target.value } })
        }
      />
      <div className="row">
        <button className="primary" onClick={() => toggle("done", id)}>
          <Check />
          {s.done.includes(id) ? "Completed · Undo" : "Mark as completed"}
        </button>
        <div className="flex">
          {i > 0 && (
            <a className="btn" href={"#" + m + "/" + i}>
              <ArrowLeft /> Previous
            </a>
          )}
          {i + 1 < modules[m][4].length && (
            <a className="btn" href={"#" + m + "/" + (i + 2)}>
              Next <ArrowRight />
            </a>
          )}
        </div>
      </div>
    </article>
  );
}
