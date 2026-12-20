"use strict";
/** Drives tools/StubHost (EWS stub + Graph stub on fresh copies of the same seeded mailbox) over stdin/stdout. */
const { spawn, execFileSync } = require("child_process");
const path = require("path");
const fs = require("fs");
const readline = require("readline");

const ROOT = path.resolve(__dirname, "../../..");
const PROJ = path.join(ROOT, "tools/StubHost/StubHost.csproj");
const DLL = path.join(ROOT, "tools/StubHost/bin/Release/net8.0/StubHost.dll");

class StubHost {
  static async start() {
    if (!fs.existsSync(DLL) || process.env.STUBHOST_REBUILD) execFileSync("dotnet", ["build", PROJ, "-c", "Release", "--nologo", "-v", "q"], { stdio: "inherit" });
    const h = new StubHost(spawn("dotnet", [DLL], { stdio: ["pipe", "pipe", "inherit"] }));
    await h.next();
    return h;
  }
  constructor(proc) {
    this.proc = proc;
    this.lines = readline.createInterface({ input: proc.stdout })[Symbol.asyncIterator]();
  }
  async next() {
    const r = await this.lines.next();
    if (r.done) throw new Error("StubHost exited");
    const o = JSON.parse(r.value);
    if (o.error) throw new Error("StubHost: " + o.error);
    return o;
  }
  async cmd(c) { this.proc.stdin.write(c + "\n"); return this.next(); }
  fresh(throttleEvery, retryAfter) { return this.cmd(["fresh", throttleEvery, retryAfter].filter((v) => v !== undefined).join(" ")); }
  calls() { return this.cmd("calls"); }
  async stop() { this.proc.stdin.write("quit\n"); await new Promise((r) => this.proc.once("exit", r)); }
}

module.exports = { StubHost };
