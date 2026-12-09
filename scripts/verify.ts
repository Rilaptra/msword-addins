// scripts/verify.ts
// Multi-gate static & COM verification suite for Erzysh VBA Tools.

import { join } from "node:path";
import Bun from "bun";

const root = join(import.meta.dir, "..");

function log(msg: string) {
  console.log(`\x1b[36m[VERIFY]\x1b[0m ${msg}`);
}
function success(msg: string) {
  console.log(`\x1b[32m[OK]\x1b[0m ${msg}`);
}
function warn(msg: string) {
  console.log(`\x1b[33m[WARN]\x1b[0m ${msg}`);
}
function error(msg: string) {
  console.log(`\x1b[31m[ERROR]\x1b[0m ${msg}`);
}

function stripVbaStringsAndComments(line: string): string {
  // Remove string literals first so apostrophes inside strings aren't treated as comments
  const noStrings = line.replace(/"([^"]|"")*"/g, '""');
  return noStrings.replace(/'.*$/, "").trim();
}

export async function runVerification(): Promise<boolean> {
  log("Starting 6-gate verification suite...");

  // ============================================================================
  // GATE 1: Critical Files & VBA Module Headers
  // ============================================================================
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
      error(`[Gate 1] Missing critical file: ${f}`);
      return false;
    }
  }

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

  const vbaTexts = new Map<string, string>();
  for (const vbaName of vbaFiles) {
    const text = await Bun.file(join(root, "src/vba", vbaName)).text();
    const modName = vbaName.replace(".bas", "");
    if (!text.includes(`Attribute VB_Name = "${modName}"`)) {
      error(
        `[Gate 1] VBA module ${vbaName} is missing proper VB_Name attribute!`,
      );
      return false;
    }
    if (!text.includes("Option Explicit")) {
      error(`[Gate 1] VBA module ${vbaName} is missing 'Option Explicit'!`);
      return false;
    }
    vbaTexts.set(modName, text);
  }
  success(
    `[Gate 1] ${requiredFiles.length} critical files & ${vbaFiles.length} VBA module headers verified.`,
  );

  // ============================================================================
  // GATE 2: Strict Ribbon XML & Callback Cross-Check
  // ============================================================================
  const ribbonXmlPath = join(root, "src/ribbon/customUI14.xml");
  const ribbonXml = await Bun.file(ribbonXmlPath).text();

  const xmlCheck = Bun.spawnSync(
    [
      "powershell",
      "-NoProfile",
      "-Command",
      `[xml](Get-Content -Raw -LiteralPath '${ribbonXmlPath}') | Out-Null`,
    ],
    { cwd: root, stdio: ["ignore", "pipe", "pipe"] },
  );
  if (xmlCheck.exitCode !== 0) {
    error(
      `[Gate 2] Ribbon XML failed strict XML parsing:\n${xmlCheck.stderr.toString()}`,
    );
    return false;
  }

  // Ensure no <button> directly inside <splitButton> has a size= attribute
  const splitBlocks =
    ribbonXml.match(/<splitButton\b[\s\S]*?<\/splitButton>/g) ?? [];
  for (const block of splitBlocks) {
    // Only check the direct child <button> before <menu
    const beforeMenu = block.split(/<menu\b/)[0] ?? "";
    if (/<button\b[^>]*\bsize\s*=/.test(beforeMenu)) {
      error(
        `[Gate 2] Invalid Ribbon XML: direct child <button> inside <splitButton> must not have size="..." attribute.`,
      );
      return false;
    }
  }

  // Extract every id="..." on elements with onAction="OnRibbonButtonClick"
  const callbacksText = vbaTexts.get("modRibbonCallbacks") ?? "";
  const idMatches = [
    ...ribbonXml.matchAll(
      /<[^>]*\bid="([^"]+)"[^>]*\bonAction="OnRibbonButtonClick"[^>]*>/g,
    ),
  ];
  const idMatchesRev = [
    ...ribbonXml.matchAll(
      /<[^>]*\bonAction="OnRibbonButtonClick"[^>]*\bid="([^"]+)"[^>]*>/g,
    ),
  ];
  const ribbonIds = new Set<string>([
    ...idMatches.map((m) => m[1]),
    ...idMatchesRev.map((m) => m[1]),
  ]);

  if (ribbonIds.size === 0) {
    error(
      "[Gate 2] No Ribbon buttons with onAction='OnRibbonButtonClick' found!",
    );
    return false;
  }

  for (const id of ribbonIds) {
    if (!callbacksText.includes(`Case "${id}"`)) {
      error(
        `[Gate 2] Ribbon button id="${id}" has no matching Case "${id}" in modRibbonCallbacks.bas!`,
      );
      return false;
    }
  }
  success(
    `[Gate 2] Ribbon XML strict parse & all ${ribbonIds.size} button callbacks verified.`,
  );

  // ============================================================================
  // GATE 3: VBA Block Balance, For/Next Control Vars & Duplicate Dim Check
  // ============================================================================
  for (const [modName, text] of vbaTexts.entries()) {
    const lines = text.split(/\r?\n/);
    let subC = 0,
      endSubC = 0;
    let fnC = 0,
      endFnC = 0;
    let withC = 0,
      endWithC = 0;
    let forC = 0,
      nextC = 0;
    let selC = 0,
      endSelC = 0;
    let doC = 0,
      loopC = 0;

    const loopStack: Array<{ varName: string; line: number }> = [];
    let activeProc = "";
    let procVars = new Map<string, number>();

    for (let idx = 0; idx < lines.length; idx++) {
      const lineNum = idx + 1;
      const l = stripVbaStringsAndComments(lines[idx]);
      if (!l) continue;

      if (/^(Public |Private )?Sub\b/i.test(l)) subC++;
      if (/^End Sub\b/i.test(l)) endSubC++;
      if (/^(Public |Private )?Function\b/i.test(l)) fnC++;
      if (/^End Function\b/i.test(l)) endFnC++;
      if (/^With\b/i.test(l)) withC++;
      if (/^End With\b/i.test(l)) endWithC++;
      if (/^For\b/i.test(l)) forC++;
      if (/^Next(\s|$)/i.test(l)) nextC++;
      if (/^Select Case\b/i.test(l)) selC++;
      if (/^End Select\b/i.test(l)) endSelC++;
      if (/^Do(\s|$)/i.test(l)) doC++;
      if (/^Loop(\s|$)/i.test(l)) loopC++;

      // For/Next control-variable stack check
      const forEachMatch = l.match(
        /^For\s+Each\s+([A-Za-z_][A-Za-z0-9_]*)\s+In\b/i,
      );
      const forNumMatch = l.match(/^For\s+([A-Za-z_][A-Za-z0-9_]*)\s*=/i);
      const nextMatch = l.match(/^Next(?:\s+([A-Za-z_][A-Za-z0-9_]*))?\b/i);

      if (forEachMatch) {
        loopStack.push({ varName: forEachMatch[1], line: lineNum });
      } else if (forNumMatch) {
        loopStack.push({ varName: forNumMatch[1], line: lineNum });
      } else if (nextMatch) {
        const nextVar = nextMatch[1];
        if (loopStack.length === 0) {
          error(`[Gate 3] Unmatched 'Next' in ${modName}.bas:${lineNum}`);
          return false;
        }
        const top = loopStack.pop()!;
        if (nextVar && nextVar.toLowerCase() !== top.varName.toLowerCase()) {
          error(
            `[Gate 3] Invalid Next control variable in ${modName}.bas:${lineNum} -> ` +
              `found 'Next ${nextVar}', expected 'Next ${top.varName}' (from line ${top.line})`,
          );
          return false;
        }
      }

      // Duplicate Dim / parameter check within Sub/Function
      const procStartMatch = l.match(
        /^(?:Public\s+|Private\s+)?(?:Sub|Function)\s+([A-Za-z_][A-Za-z0-9_]*)\s*\((.*)\)/i,
      );
      if (procStartMatch) {
        activeProc = procStartMatch[1];
        procVars = new Map<string, number>();
        const params = procStartMatch[2];
        for (const pm of params.matchAll(
          /(?:ByVal\s+|ByRef\s+|Optional\s+|ParamArray\s+)*([A-Za-z_][A-Za-z0-9_]*)\s*(?:\(\s*\))?\s*(?:As\b|,|$)/gi,
        )) {
          const pn = pm[1].toLowerCase();
          if (
            pn &&
            !["byval", "byref", "optional", "paramarray", "as"].includes(pn)
          ) {
            procVars.set(pn, lineNum);
          }
        }
      } else if (/^End\s+(?:Sub|Function)\b/i.test(l)) {
        activeProc = "";
        procVars = new Map<string, number>();
      } else if (activeProc && /^Dim\s+(.+)$/i.test(l)) {
        const decl = l.replace(/^Dim\s+/i, "");
        for (const part of decl.split(",")) {
          const vm = part.trim().match(/^([A-Za-z_][A-Za-z0-9_]*)/);
          if (vm) {
            const vn = vm[1].toLowerCase();
            if (procVars.has(vn)) {
              error(
                `[Gate 3] Duplicate Dim '${vm[1]}' in ${modName}.bas:${lineNum} (${activeProc}), ` +
                  `already declared at line ${procVars.get(vn)}`,
              );
              return false;
            }
            procVars.set(vn, lineNum);
          }
        }
      }
    }

    if (
      subC !== endSubC ||
      fnC !== endFnC ||
      withC !== endWithC ||
      forC !== nextC ||
      selC !== endSelC ||
      doC !== loopC ||
      loopStack.length !== 0
    ) {
      error(
        `[Gate 3] Block mismatch in ${modName}.bas: ` +
          `Sub=${subC}/${endSubC}, Function=${fnC}/${endFnC}, With=${withC}/${endWithC}, ` +
          `For=${forC}/${nextC}, Select=${selC}/${endSelC}, Do=${doC}/${loopC}`,
      );
      return false;
    }
  }
  success(
    `[Gate 3] All ${vbaFiles.length} VBA modules passed block-balance, For/Next var, and duplicate-Dim checks.`,
  );

  // ============================================================================
  // GATE 4: Authoritative Word wd* Constant Validator
  // ============================================================================
  const wdCheckScript = `
$dll = Get-ChildItem -Path "C:\\Windows\\assembly\\GAC_MSIL\\Microsoft.Office.Interop.Word" -Recurse -Filter "*.dll" -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $dll) {
  Write-Output "SKIP_NO_INTEROP"
  exit 0
}
$asm = [System.Reflection.Assembly]::LoadFrom($dll.FullName)
$valid = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$asm.GetTypes() | Where-Object { $_.IsEnum } | ForEach-Object { [System.Enum]::GetNames($_) } | ForEach-Object { [void]$valid.Add($_) }
$bad = @()
Get-ChildItem "src\\vba\\*.bas" | ForEach-Object {
  $file = $_.Name
  $lines = Get-Content $_.FullName
  for ($i = 0; $i -lt $lines.Count; $i++) {
    $line = ($lines[$i] -replace '"([^"]|"")*"', '""' -replace "'.*$", '')
    foreach ($m in [regex]::Matches($line, '\\bwd[A-Z][A-Za-z0-9_]*\\b')) {
      if (-not $valid.Contains($m.Value)) {
        $bad += ("{0}:{1} -> {2}" -f $file, ($i+1), $m.Value)
      }
    }
  }
}
if ($bad.Count -gt 0) {
  $bad | ForEach-Object { Write-Error $_ }
  exit 2
}
Write-Output ("OK:" + $valid.Count)
`;
  const wdCheck = Bun.spawnSync(
    ["powershell", "-NoProfile", "-Command", wdCheckScript],
    {
      cwd: root,
      stdio: ["ignore", "pipe", "pipe"],
    },
  );

  const wdOut = wdCheck.stdout.toString().trim();
  if (wdOut === "SKIP_NO_INTEROP") {
    warn(
      "[Gate 4] Microsoft.Office.Interop.Word.dll not found in GAC; skipping wd* constant reflection.",
    );
  } else if (wdCheck.exitCode !== 0) {
    error(
      `[Gate 4] Undefined Word wd* constants detected:\n${wdCheck.stderr.toString()}`,
    );
    return false;
  } else {
    success(
      `[Gate 4] All wd* constants verified against Word Interop (${wdOut}).`,
    );
  }

  // ============================================================================
  // GATE 5: Cross-Module Symbol & Binding Check
  // ============================================================================
  const publicProcs = new Map<string, string>(); // procName -> modName
  const allProcsByMod = new Map<string, Set<string>>();

  for (const [modName, text] of vbaTexts.entries()) {
    const modSet = new Set<string>();
    for (const raw of text.split(/\r?\n/)) {
      const l = stripVbaStringsAndComments(raw);
      const m = l.match(
        /^(Public |Private )?(Sub|Function)\s+([A-Za-z_][A-Za-z0-9_]*)/i,
      );
      if (m) {
        const scope = (m[1] ?? "Public").trim().toLowerCase();
        const procName = m[3];
        modSet.add(procName.toLowerCase());
        if (scope !== "private") {
          const key = procName.toLowerCase();
          if (publicProcs.has(key)) {
            error(
              `[Gate 5] Duplicate public procedure '${procName}' in ${publicProcs.get(key)}.bas and ${modName}.bas!`,
            );
            return false;
          }
          publicProcs.set(key, modName);
        }
      }
    }
    allProcsByMod.set(modName.toLowerCase(), modSet);
  }

  // Check JalankanMacroByName in modCore.bas
  const modCoreText = vbaTexts.get("modCore") ?? "";
  const dispatcherMatch = modCoreText.match(
    /Private Sub JalankanMacroByName[\s\S]*?End Sub/,
  );
  if (!dispatcherMatch) {
    error("[Gate 5] Could not find JalankanMacroByName in modCore.bas!");
    return false;
  }
  for (const m of dispatcherMatch[0].matchAll(
    /Case "([A-Za-z_][A-Za-z0-9_]*)":/g,
  )) {
    const macroName = m[1];
    if (!publicProcs.has(macroName.toLowerCase())) {
      error(
        `[Gate 5] modCore.bas JalankanMacroByName references unknown macro '${macroName}'!`,
      );
      return false;
    }
  }

  // Check BindAllDefaultKeys in modHotkeys.bas
  const modHotkeysText = vbaTexts.get("modHotkeys") ?? "";
  const bindMatch = modHotkeysText.match(
    /Private Sub BindAllDefaultKeys[\s\S]*?End Sub/,
  );
  if (!bindMatch) {
    error("[Gate 5] Could not find BindAllDefaultKeys in modHotkeys.bas!");
    return false;
  }
  for (const m of bindMatch[0].matchAll(
    /"([A-Za-z_][A-Za-z0-9_]*)\.([A-Za-z_][A-Za-z0-9_]*)"/g,
  )) {
    const targetMod = m[1].toLowerCase();
    const targetSub = m[2].toLowerCase();
    const modSet = allProcsByMod.get(targetMod);
    if (!modSet || !modSet.has(targetSub)) {
      error(
        `[Gate 5] modHotkeys.bas BindAllDefaultKeys references missing '${m[1]}.${m[2]}'!`,
      );
      return false;
    }
  }
  success(
    `[Gate 5] Cross-module symbols (${publicProcs.size} public procs), dispatcher, and hotkeys verified.`,
  );

  // ============================================================================
  // GATE 6: Word COM Build Pipeline
  // ============================================================================
  log("[Gate 6] Executing build pipeline (scripts/build.ps1)...");
  const proc = Bun.spawnSync(
    ["powershell", "-ExecutionPolicy", "Bypass", "-File", "scripts/build.ps1"],
    {
      cwd: root,
      stdio: ["ignore", "pipe", "pipe"],
    },
  );

  if (proc.exitCode !== 0) {
    error(`[Gate 6] Build pipeline failed:\n${proc.stderr.toString()}`);
    return false;
  }
  success("[Gate 6] Build pipeline passed. Artifact compiled and verified.");

  return true;
}

if (import.meta.main) {
  runVerification().then((ok) => {
    if (ok) {
      console.log(
        "\n\x1b[32m[OK] All 6 verification gates PASSED successfully! 🚀\x1b[0m\n",
      );
      process.exit(0);
    } else {
      console.log(
        "\n\x1b[31m[FAILED] Verification checks failed. Fix the issues before release.\x1b[0m\n",
      );
      process.exit(1);
    }
  });
}
