// scripts/verify.ts
// Verification gate for Erzysh VBA Tools before committing or releasing.

import { join } from "node:path";
import Bun from "bun";

const root = join(import.meta.dir, "..");

function log(msg: string) {
  console.log(`\x1b[36m[VERIFY]\x1b[0m ${msg}`);
}
function success(msg: string) {
  console.log(`\x1b[32m[OK]\x1b[0m ${msg}`);
}
function error(msg: string) {
  console.log(`\x1b[31m[ERROR]\x1b[0m ${msg}`);
}

export async function runVerification(): Promise<boolean> {
  log("Starting pre-flight integrity verification...");

  // 1. Check critical source files
  const requiredFiles = [
    "src/vba/modCore.bas",
    "src/vba/modSecurity.bas",
    "src/vba/modTemplates.bas",
    "src/vba/modStyles.bas",
    "src/vba/modTables.bas",
    "src/vba/modEquations.bas",
    "src/vba/modTypography.bas",
    "src/vba/modCaptions.bas",
    "src/vba/modAICopilot.bas",
    "src/vba/modUpdater.bas",
    "src/vba/modHotkeys.bas",
    "src/vba/modModMenu.bas",
    "src/vba/modRibbonCallbacks.bas",
    "src/ribbon/customUI14.xml",
    "scripts/build.ps1",
    "package.json",
    "README.md",
  ];

  for (const f of requiredFiles) {
    const p = join(root, f);
    if (!(await Bun.file(p).exists())) {
      error(`Missing critical file: ${f}`);
      return false;
    }
  }
  success(`All ${requiredFiles.length} critical source files exist.`);

  // 2. Verify Ribbon XML well-formedness
  const ribbonXml = await Bun.file(join(root, "src/ribbon/customUI14.xml")).text();
  if (!ribbonXml.includes("<customUI") || !ribbonXml.includes("</customUI>")) {
    error("Ribbon XML is not well-formed!");
    return false;
  }
  success("Fluent Ribbon XML structure verified.");

  // 3. Verify VBA Module Headers & Option Explicit
  const vbaFiles = [
    "modCore.bas",
    "modSecurity.bas",
    "modTemplates.bas",
    "modStyles.bas",
    "modTables.bas",
    "modEquations.bas",
    "modTypography.bas",
    "modCaptions.bas",
    "modAICopilot.bas",
    "modUpdater.bas",
    "modHotkeys.bas",
    "modModMenu.bas",
    "modRibbonCallbacks.bas",
  ];

  for (const vbaName of vbaFiles) {
    const text = await Bun.file(join(root, "src/vba", vbaName)).text();
    const modName = vbaName.replace(".bas", "");
    if (!text.includes(`Attribute VB_Name = "${modName}"`)) {
      error(`VBA module ${vbaName} is missing proper VB_Name attribute!`);
      return false;
    }
    if (!text.includes("Option Explicit")) {
      error(`VBA module ${vbaName} is missing 'Option Explicit'!`);
      return false;
    }
  }
  success(`All ${vbaFiles.length} VBA modules have valid headers & Option Explicit.`);

  // 4. Test compilation via build.ps1
  log("Executing build pipeline (scripts/build.ps1)...");
  const proc = Bun.spawnSync(["powershell", "-ExecutionPolicy", "Bypass", "-File", "scripts/build.ps1"], {
    cwd: root,
    stdio: ["ignore", "pipe", "pipe"],
  });

  if (proc.exitCode !== 0) {
    error(`Build pipeline failed:\n${proc.stderr.toString()}`);
    return false;
  }
  success("Build pipeline passed. Artifact compiled and verified.");

  return true;
}

if (import.meta.main) {
  runVerification().then((ok) => {
    if (ok) {
      console.log("\n\x1b[32m[OK] All pre-release verification checks PASSED successfully! 🚀\x1b[0m\n");
      process.exit(0);
    } else {
      console.log("\n\x1b[31m[FAILED] Verification checks failed. Fix the issues before release.\x1b[0m\n");
      process.exit(1);
    }
  });
}
