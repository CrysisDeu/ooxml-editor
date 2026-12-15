#!/usr/bin/env node
// Refuse any Office or PDF file in the repo index unless it is a vetted public
// fixture listed in packages/opc-patch/test/fixtures/NOTICE.md. .gitignore
// already blocks these; this catches `git add -f`.
import { execFileSync } from "node:child_process";
import fs from "node:fs";

const FIX = "packages/opc-patch/test/fixtures/";
const notice = fs.readFileSync(FIX + "NOTICE.md", "utf-8");
const tracked = execFileSync("git", ["ls-files", "-z"], { encoding: "utf-8" }).split("\0").filter(Boolean);
const bad = tracked.filter((f) => /\.(pptx|pptm|ppt|docx|docm|doc|xlsx|xlsm|xls|pdf)$/i.test(f) && !(f.startsWith(FIX) && notice.includes("- " + f.slice(FIX.length))));
if (bad.length) {
  console.error("Office/PDF files outside the vetted fixture list:\n  " + bad.join("\n  "));
  process.exit(1);
}
console.log(`check-no-private: ${tracked.length} tracked files, no private samples`);
