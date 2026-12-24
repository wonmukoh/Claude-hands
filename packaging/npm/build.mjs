// Turn the bundle build.ps1 baked (dist\claude-hands) into the npm package
// @wmxe/claude-hands, packed but not published.
//
//   powershell -ExecutionPolicy Bypass -File build.ps1     (first)
//   node packaging/npm/build.mjs
//   → dist\npm\package\              the staged package
//     dist\wmxe-claude-hands-<판>.tgz
//   then: python packaging\smoke.py --npm dist\wmxe-claude-hands-<판>.tgz
//
// Publishing is the owner's step (npm login + OTP): npm publish <tgz>.
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "..", "..");
const bundle = path.join(root, "dist", "claude-hands");
const stage = path.join(root, "dist", "npm", "package");

const version = /^version\s*=\s*"([^"]+)"/m.exec(fs.readFileSync(path.join(root, "pyproject.toml"), "utf8"))[1];
const python = path.join(bundle, "python", "python.exe");
if (!fs.existsSync(python)) throw new Error(`${bundle} 이 없습니다. build.ps1 을 먼저 돌리세요.`);
const baked = execFileSync(python, ["-c", "import claude_hands; print(claude_hands.__version__)"], { encoding: "utf8" }).trim();
if (baked !== version) throw new Error(`묶음은 ${baked}, pyproject 는 ${version} 입니다. build.ps1 을 다시 돌리세요.`);

fs.rmSync(path.dirname(stage), { recursive: true, force: true });
fs.mkdirSync(path.join(stage, "bin"), { recursive: true });
fs.cpSync(path.join(bundle, "python"), path.join(stage, "python"), { recursive: true });

// npm writes every file into the tarball with one fixed old mtime. A .pyc
// checked by timestamp then no longer matches its .py, and Python rebuilds it
// into the package folder on first start. Hash-checked .pyc do not look at
// mtimes; "unchecked" because nobody edits files in a published package.
execFileSync(path.join(stage, "python", "python.exe"),
  ["-m", "compileall", "-q", "-f", "-j", "0", "--invalidation-mode", "unchecked-hash",
    "-s", stage, // keep this PC's folder (and user name) out of the .pyc
    path.join(stage, "python", "Lib", "site-packages")], { stdio: "inherit" });

fs.copyFileSync(path.join(here, "bin", "claude-hands.cjs"), path.join(stage, "bin", "claude-hands.cjs"));
fs.writeFileSync(path.join(stage, "README.md"),
  fs.readFileSync(path.join(here, "README.md"), "utf8").replaceAll("VERSION", version));
const pkg = {
  name: "@wmxe/claude-hands",
  version,
  description: "Background-safe Windows application control for Claude (MCP): one window at a time, works minimized or occluded, never moves the cursor",
  license: "MIT",
  repository: { type: "git", url: "git+https://github.com/wonmukoh/Claude-hands.git" },
  bin: { "claude-hands": "bin/claude-hands.cjs" },
  files: ["bin/", "python/", "README.md"],
  os: ["win32"],
  cpu: ["x64"],
  engines: { node: ">=18" },
  publishConfig: { access: "public" },
};
fs.writeFileSync(path.join(stage, "package.json"), JSON.stringify(pkg, null, 2) + "\n");

// npm's own script beside this node.exe, so no shell is needed to run npm.cmd.
const npmCli = path.join(path.dirname(process.execPath), "node_modules", "npm", "bin", "npm-cli.js");
const out = execFileSync(process.execPath, [npmCli, "pack", "--json", "--pack-destination", path.join(root, "dist")],
  { cwd: stage, encoding: "utf8" });
const [info] = JSON.parse(out.slice(out.indexOf("[")));
const staged = fs.readdirSync(stage, { recursive: true, withFileTypes: true }).filter((e) => e.isFile()).length;
console.log(`${info.filename}: ${info.entryCount} files (staged ${staged}), `
  + `${(info.size / 2 ** 20).toFixed(1)} MB packed, ${(info.unpackedSize / 2 ** 20).toFixed(1)} MB unpacked`);
if (info.entryCount !== staged) throw new Error("npm pack 이 일부 파일을 뺐습니다. files·무시 규칙을 보세요.");
