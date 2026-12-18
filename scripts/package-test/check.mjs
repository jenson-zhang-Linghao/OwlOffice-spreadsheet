// Install the actual tarball outside the source tree to catch undeclared imports.
import { execFileSync, spawn } from "node:child_process";
import { once } from "node:events";
import { copyFileSync, mkdirSync, mkdtempSync, realpathSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { build, preview } from "vite";

const root = mkdtempSync(join(realpathSync(tmpdir()), "owl-package-"));
const npm = (cwd, ...args) => execFileSync(process.execPath, [process.env.npm_execpath, ...args],
  { cwd, stdio: "inherit" });
try {
  npm(process.cwd(), "pack", "--loglevel=error", "--pack-destination", root);
  const archive = readdirSync(root).find(file => file.endsWith(".tgz"));
  writeFileSync(join(root, "package.json"), '{"private":true,"type":"module"}');
  npm(root, "install", "--ignore-scripts", "--offline", "--no-audit", "--no-fund", "./" + archive);
  writeFileSync(join(root, "index.html"), '<!doctype html><meta charset="utf-8"><main style="height:680px"></main><script type="module" src="/main.ts"></script>');
  copyFileSync(new URL("main.ts", import.meta.url), join(root, "main.ts"));
  mkdirSync(join(root, "public"));
  for (const name of ["legacy-workbook.xls", "legacy-extended-charts.xls", "import-sample.xlsx"]) {
    copyFileSync(join("tests/fixtures", name), join(root, "public", name));
  }
  execFileSync(process.execPath, [resolve("node_modules/typescript/bin/tsc"), "--strict", "--noEmit",
    "--noUncheckedSideEffectImports", "--target", "ES2022", "--module", "NodeNext", "main.ts"],
    { cwd: root, stdio: "inherit" });
  await build({ root, configFile: false, logLevel: "warn" });
  if (process.env.CHROME_BIN) await checkBrowser(process.env.CHROME_BIN);
  else console.log("Package builds. Set CHROME_BIN to also run the browser tests.");
} finally {
  rmSync(root, { force: true, recursive: true });
}

async function checkBrowser(executable) {
  let done;
  const result = new Promise(resolve => { done = resolve; });
  const server = await preview({ root, configFile: false, preview: { host: "127.0.0.1", port: 0 },
    plugins: [{ name: "test-result", configurePreviewServer({ middlewares }) {
      middlewares.use("/__result", (req, res) => {
        let body = "";
        req.on("data", data => { body += data; });
        req.on("end", () => { res.end(); done(body); });
      });
    } }],
  });
  const chrome = spawn(executable, ["--headless", "--no-first-run", "--disable-gpu",
    "--user-data-dir=" + join(root, "profile"), server.resolvedUrls.local[0]], { stdio: "ignore" });
  const exit = once(chrome, "exit");
  const timeout = setTimeout(() => done("Browser timed out"), 45000);
  try {
    const message = await Promise.race([result, exit.then(() => "Browser exited early")]);
    if (message !== "ok") throw new Error(message);
    console.log("Browser tests passed for installed npm package.");
  } finally {
    clearTimeout(timeout);
    chrome.kill();
    await server.close();
    await exit.catch(() => {});
  }
}
