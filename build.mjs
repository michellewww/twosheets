// Builds everything into dist: the web page, the command-line tool and the library.
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { chmod, copyFile, mkdir, readFile, rm, writeFile } from "node:fs/promises";
import { createServer } from "node:http";
import { build } from "esbuild";

const pkg = JSON.parse(await readFile("package.json", "utf8"));
const source = `https://github.com/${(pkg.repository ?? "").replace("github:", "")}`;
const home = pkg.homepage ?? "";
const shared = { bundle: true, write: false, target: ["es2022"], charset: "utf8", legalComments: "none", logLevel: "warning" };

const hash = (text) => `'sha256-${createHash("sha256").update(text).digest("base64")}'`;

async function buildPage() {
  const [html, css, js] = await Promise.all([
    readFile("src/web/index.html", "utf8"),
    build({ ...shared, entryPoints: ["src/web/style.css"], minify: true }),
    build({ ...shared, entryPoints: ["src/web/app.ts"], format: "iife", minify: true }),
  ]);
  const style = css.outputFiles[0].text.trim();
  const script = js.outputFiles[0].text.trim().replaceAll("</script", "<\\/script");
  const icon =
    "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke-width='2.5'><path fill='#dccff6' d='M9 9h6v6H9z'/><rect x='2' y='2' width='13' height='13' rx='2' stroke='#c23a30'/><rect x='9' y='9' width='13' height='13' rx='2' stroke='#2f6fd6'/></svg>";
  // The page may run its own script and nothing else. It cannot load or send anything.
  const policy = [
    "default-src 'none'",
    "connect-src 'none'",
    `script-src ${hash(script)}`,
    `style-src ${hash(style)}`,
    "worker-src blob:",
    "img-src data:",
    "base-uri 'none'",
    "form-action 'none'",
  ].join("; ");
  const links = home
    ? [
        `<link rel="canonical" href="${home}">`,
        `<meta property="og:title" content="Twosheets">`,
        `<meta property="og:description" content="See what really changed between two spreadsheets. In your browser, nothing is uploaded.">`,
        `<meta property="og:image" content="${home}preview.png">`,
        `<meta property="og:url" content="${home}">`,
        `<meta name="twitter:card" content="summary_large_image">`,
      ].join("\n")
    : "";
  const values = { policy, links, icon: `data:image/svg+xml,${encodeURIComponent(icon)}`, style, script, source, home: home || "./" };
  return html.replace(/\{\{(\w+)\}\}/g, (_, name) => values[name]);
}

async function buildAll() {
  await rm("dist", { recursive: true, force: true });
  await mkdir("dist/web", { recursive: true });
  const node = { ...shared, write: true, format: "esm", platform: "node", target: "node22" };
  const page = await buildPage();
  await Promise.all([
    writeFile("dist/web/index.html", page),
    copyFile("docs/preview.png", "dist/web/preview.png"),
    build({ ...node, entryPoints: ["src/cli/main.ts"], outfile: "dist/cli.js", minifySyntax: true, banner: { js: "#!/usr/bin/env node" }, define: { VERSION: JSON.stringify(pkg.version) } }),
    build({ ...node, entryPoints: ["src/index.ts"], outfile: "dist/index.js", platform: "neutral" }),
  ]);
  await chmod("dist/cli.js", 0o755);
  execFileSync("node", ["node_modules/typescript/bin/tsc", "-p", "tsconfig.types.json"], { stdio: "inherit" });
  console.log(`dist/web/index.html  ${Math.round(Buffer.byteLength(page) / 1024)} KB`);
}

if (process.argv.includes("--serve")) {
  const port = Number(process.env.PORT ?? 4173);
  const server = createServer(async (request, response) => {
    if (request.url !== "/") return response.writeHead(404).end();
    try {
      const page = await buildPage();
      response.writeHead(200, { "content-type": "text/html; charset=utf-8", "cache-control": "no-store" }).end(page);
    } catch (e) {
      response.writeHead(500, { "content-type": "text/plain" }).end(String(e));
    }
  });
  server.on("error", (e) => {
    console.error(e.code === "EADDRINUSE" ? `Port ${port} is already in use. Choose another one: PORT=${port + 1} npm run dev` : e.message);
    process.exitCode = 1;
  });
  server.listen(port, "127.0.0.1", () => console.log(`http://localhost:${port}`));
} else {
  await buildAll();
}
