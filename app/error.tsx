"use client";

export default function ErrorPage({ reset }: { reset: () => void }) {
  return (
    <main className="loading">
      <section>
        <h1>ExcelForge couldn’t open this view.</h1>
        <p>
          Try again or return to your dashboard. Your saved data will stay in
          this browser.
        </p>
        <button className="primary" onClick={reset}>
          Try again
        </button>{" "}
        <button onClick={() => { location.hash = "home"; reset(); }} className="btn">
          Dashboard
        </button>
      </section>
    </main>
  );
}
