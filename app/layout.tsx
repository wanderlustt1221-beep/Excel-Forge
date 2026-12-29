import "@fontsource-variable/inter/index.css";
import "./style.css";
export const metadata = {
  title: "ExcelForge — Ultimate Excel Learning & Automation Hub",
  description:
    "Practice Excel, explore VBA programs, learn formulas and build working business projects.",
  icons: { icon: "/icon.svg" },
};
export default function Layout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}
