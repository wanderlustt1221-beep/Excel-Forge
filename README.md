# ExcelForge

Extract the ZIP. Open a terminal in the folder containing package.json and vercel.json.
With Node.js 24 and npm installed, run `npx vercel --prod` and follow the prompts.
Alternatively, push this folder to a Git repository and import it in Vercel.

This Next.js project exports a static site. The included vercel.json configures
the build command and output directory (out). No environment variables are required.
Review deployment access before sharing. The original ChatGPT access controls
do not transfer. Progress, notes and bookmarks are local to each browser and origin.

For local development, run `npm ci` then `npm run start:dev`.
Run `npm test` for content checks and `npm run build` for the production export.
