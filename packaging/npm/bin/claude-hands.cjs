#!/usr/bin/env node
// Launcher for the npm package @wmxe/claude-hands.
//
// The tool is Python; this package carries the same registry-free bundle that
// build.ps1 bakes (python.org's signed embedded Python + site-packages) and only
// starts it. Nothing is downloaded at run time and nothing is written into the
// package folder: the .pyc files were compiled hash-checked, because npm's
// tarball resets every file's mtime and timestamp-checked .pyc would be rebuilt.
//
//   claude-hands [--read-only]   MCP server over stdio (what Claude registers)
//   claude-hands --version       this package's version
//   claude-hands python <args>   the bundled python.exe (skills' scripts)
//   claude-hands <command> ...   the CLI: doctor, windows, snapshot, ...
"use strict";

const { spawn } = require("node:child_process");
const fs = require("node:fs");
const path = require("node:path");

const root = path.resolve(__dirname, "..");
const python = path.join(root, "python", "python.exe");
const args = process.argv.slice(2);

if (args[0] === "--version" || args[0] === "-v") {
  process.stdout.write(require(path.join(root, "package.json")).version + "\n");
  process.exit(0);
}
if (process.platform !== "win32" || process.arch !== "x64") {
  process.stderr.write("claude-hands 는 64비트 Windows 에서만 동작합니다.\n");
  process.exit(1);
}
if (!fs.existsSync(python)) {
  process.stderr.write(`claude-hands: 묶음 Python 이 없습니다 (${python}). 꾸러미를 다시 받으세요.\n`);
  process.exit(1);
}

let pyArgs;
if (args[0] === "python") pyArgs = args.slice(1);
else if (args.length === 0 || args.every((a) => a.startsWith("-"))) pyArgs = ["-m", "claude_hands.server", ...args];
else pyArgs = ["-m", "claude_hands.cli", ...args];

// stdio is handed straight through: the MCP client talks to python.exe itself.
const child = spawn(python, pyArgs, { stdio: "inherit", windowsHide: true });
for (const signal of ["SIGINT", "SIGTERM", "SIGBREAK", "SIGHUP"]) {
  process.on(signal, () => child.kill());
}
child.on("error", (err) => {
  process.stderr.write(`claude-hands: Python 을 띄우지 못했습니다: ${err.message}\n`);
  process.exit(1);
});
child.on("exit", (code, signal) => process.exit(code ?? (signal ? 1 : 0)));
