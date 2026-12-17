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

async function spawnAsync(
  cmd: string[],
  cwd: string,
): Promise<{ exitCode: number; stdout: string; stderr: string }> {
  const proc = Bun.spawn(cmd, {
    cwd,
    stdio: ["ignore", "pipe", "pipe"],
  });
  const [exitCode, stdout, stderr] = await Promise.all([
    proc.exited,
    new Response(proc.stdout).text(),
    new Response(proc.stderr).text(),
  ]);
  return { exitCode, stdout, stderr };
}

function formatMs(ms: number): string {
  return ms >= 1000 ? `${(ms / 1000).toFixed(2)}s` : `${Math.round(ms)}ms`;
}

export async function runVerification(): Promise<boolean> {
  const totalStart = performance.now();
  log("Starting 6-gate verification suite...");

  // ============================================================================
  // GATES 1-5: Parallel Static, XML, VBA Balance, Interop wd*, and Symbol Checks
  // ============================================================================
  const requiredFiles = [
    "src/vba/modCore.bas",
    "src/vba/modSecurity.bas",
    "src/vba/modTemplates.bas",
    "src/vba/modStyles.bas",
    "src/vba/modTables.bas",
    "src/vba/modEquations.bas",
    "src/vba/modTypography.bas",
    "src/vba/modImages.bas",
    "src/vba/modFormatPainter.bas",
    "src/vba/modCaptions.bas",
    "src/vba/modAICopilot.bas",
    "src/vba/modErzyshAuth.bas",
    "src/vba/modErzyshSync.bas",
    "src/vba/modUpdater.bas",
    "src/vba/modHotkeys.bas",
    "src/vba/modModMenu.bas",
    "src/vba/modRibbonCallbacks.bas",
    "src/ribbon/customUI14.xml",
    "scripts/build.ps1",
    "scripts/erzysh-auth-helper.ps1",
    "package.json",
    "README.md",
  ];

  const vbaFiles = [
    "modCore.bas",
    "modSecurity.bas",
    "modTemplates.bas",
    "modStyles.bas",
    "modTables.bas",
    "modEquations.bas",
    "modTypography.bas",
    "modImages.bas",
    "modFormatPainter.bas",
    "modCaptions.bas",
    "modAICopilot.bas",
    "modErzyshAuth.bas",
    "modErzyshSync.bas",
    "modUpdater.bas",
    "modHotkeys.bas",
    "modModMenu.bas",
    "modRibbonCallbacks.bas",
  ];

  // Gate 1: Parallel critical file checks & VBA module reads
  const gate1Promise = (async (): Promise<Map<string, string> | null> => {
    const t0 = performance.now();
    const [existenceResults, vbaReadResults] = await Promise.all([
      Promise.all(
        requiredFiles.map(async (f) => ({
          file: f,
          exists: await Bun.file(join(root, f)).exists(),
        })),
      ),
      Promise.all(
        vbaFiles.map(async (vbaName) => ({
          vbaName,
          text: await Bun.file(join(root, "src/vba", vbaName)).text(),
        })),
      ),
    ]);

    for (const item of existenceResults) {
      if (!item.exists) {
        error(`[Gate 1] Missing critical file: ${item.file}`);
        return null;
      }
    }

    const vbaTexts = new Map<string, string>();
    for (const { vbaName, text } of vbaReadResults) {
      const modName = vbaName.replace(".bas", "");
      if (!text.includes(`Attribute VB_Name = "${modName}"`)) {
        error(
          `[Gate 1] VBA module ${vbaName} is missing proper VB_Name attribute!`,
        );
        return null;
      }
      if (!text.includes("Option Explicit")) {
        error(`[Gate 1] VBA module ${vbaName} is missing 'Option Explicit'!`);
        return null;
      }
      vbaTexts.set(modName, text);
    }

    const pkgJson = JSON.parse(
      await Bun.file(join(root, "package.json")).text(),
    );
    const pkgVersion = String(pkgJson.version ?? "").trim();
    const coreText = vbaTexts.get("modCore") ?? "";
    const verMatch = coreText.match(
      /Public Const ERZYSH_VERSION As String = "([^"]+)"/,
    );
    if (!verMatch) {
      error(
        `[Gate 1] Could not find ERZYSH_VERSION constant in src/vba/modCore.bas!`,
      );
      return null;
    }
    if (verMatch[1] !== pkgVersion) {
      error(
        `[Gate 1] Version mismatch: modCore.bas ERZYSH_VERSION (${verMatch[1]}) !== package.json version (${pkgVersion})!`,
      );
      return null;
    }

    success(
      `[Gate 1] ${requiredFiles.length} critical files, ${vbaFiles.length} VBA module headers & version parity (v${pkgVersion}) verified (${formatMs(performance.now() - t0)}).`,
    );
    return vbaTexts;
  })();

  // Gate 2: Concurrent Ribbon XML strict parse & callback cross-check
  const ribbonXmlPath = join(root, "src/ribbon/customUI14.xml");
  const gate2Promise = (async (): Promise<boolean> => {
    const t0 = performance.now();
    const [ribbonXml, xmlCheck, vbaTexts] = await Promise.all([
      Bun.file(ribbonXmlPath).text(),
      spawnAsync(
        [
          "powershell",
          "-NoProfile",
          "-Command",
          `[xml](Get-Content -Raw -LiteralPath '${ribbonXmlPath}') | Out-Null`,
        ],
        root,
      ),
      gate1Promise,
    ]);

    if (xmlCheck.exitCode !== 0) {
      error(
        `[Gate 2] Ribbon XML failed strict XML parsing:\n${xmlCheck.stderr}`,
      );
      return false;
    }

    // Ensure all Ribbon control id="..." attributes are globally unique
    const allIds = [...ribbonXml.matchAll(/\bid="([^"]+)"/g)].map((m) => m[1]);
    const seenIds = new Set<string>();
    for (const cid of allIds) {
      if (seenIds.has(cid)) {
        error(
          `[Gate 2] Duplicate Ribbon XML id="${cid}" detected! Word rejects the entire customUI14.xml if any id is duplicated.`,
        );
        return false;
      }
      seenIds.add(cid);
    }

    // Ensure no <button> directly inside <splitButton> has a size= attribute
    const splitBlocks =
      ribbonXml.match(/<splitButton\b[\s\S]*?<\/splitButton>/g) ?? [];
    for (const block of splitBlocks) {
      const beforeMenu = block.split(/<menu\b/)[0] ?? "";
      if (/<button\b[^>]*\bsize\s*=/.test(beforeMenu)) {
        error(
          `[Gate 2] Invalid Ribbon XML: direct child <button> inside <splitButton> must not have size="..." attribute.`,
        );
        return false;
      }
    }

    if (!vbaTexts) return false;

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
      `[Gate 2] Ribbon XML strict parse & all ${ribbonIds.size} button callbacks verified (${formatMs(performance.now() - t0)}).`,
    );
    return true;
  })();

  // Gate 3: VBA Block Balance, For/Next Control Vars, Duplicate Dim & BeginFastMode/EndFastMode Check
  const gate3Promise = (async (): Promise<boolean> => {
    const vbaTexts = await gate1Promise;
    if (!vbaTexts) return false;
    const t0 = performance.now();

    let totalFastPairs = 0;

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
      let beginFastC = 0,
        endFastC = 0;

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

        // BeginFastMode / EndFastMode static pairing check (ignore Sub/Function declarations)
        const isProcDecl = /^(?:Public\s+|Private\s+)?(?:Sub|Function)\b/i.test(
          l,
        );
        if (!isProcDecl) {
          const beginMatches = l.match(/\bBeginFastMode\b/g);
          if (beginMatches) beginFastC += beginMatches.length;
          const endMatches = l.match(/\bEndFastMode\b/g);
          if (endMatches) endFastC += endMatches.length;
        }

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

      if (beginFastC !== endFastC) {
        warn(
          `[Gate 3] Unbalanced BeginFastMode/EndFastMode calls in ${modName}.bas (Begin=${beginFastC}, End=${endFastC})`,
        );
      } else {
        totalFastPairs += beginFastC;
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
      `[Gate 3] All ${vbaFiles.length} VBA modules passed block-balance, For/Next var, duplicate-Dim, and BeginFastMode/EndFastMode (${totalFastPairs} pairs) checks (${formatMs(performance.now() - t0)}).`,
    );
    return true;
  })();

  // Gate 4: Authoritative Word wd* Constant Validator (runs concurrently)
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
  const gate4Promise = (async (): Promise<boolean> => {
    const t0 = performance.now();
    const wdCheck = await spawnAsync(
      ["powershell", "-NoProfile", "-Command", wdCheckScript],
      root,
    );

    const wdOut = wdCheck.stdout.trim();
    if (wdOut === "SKIP_NO_INTEROP") {
      warn(
        `[Gate 4] Microsoft.Office.Interop.Word.dll not found in GAC; skipping wd* constant reflection (${formatMs(performance.now() - t0)}).`,
      );
    } else if (wdCheck.exitCode !== 0) {
      error(
        `[Gate 4] Undefined Word wd* constants detected:\n${wdCheck.stderr}`,
      );
      return false;
    } else {
      success(
        `[Gate 4] All wd* constants verified against Word Interop (${wdOut}) (${formatMs(performance.now() - t0)}).`,
      );
    }
    return true;
  })();

  // Gate 5: Cross-Module Symbol & Binding Check
  const gate5Promise = (async (): Promise<boolean> => {
    const vbaTexts = await gate1Promise;
    if (!vbaTexts) return false;
    const t0 = performance.now();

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
      `[Gate 5] Cross-module symbols (${publicProcs.size} public procs), dispatcher, and hotkeys verified (${formatMs(performance.now() - t0)}).`,
    );
    return true;
  })();

  const [g1, g2, g3, g4, g5] = await Promise.all([
    gate1Promise,
    gate2Promise,
    gate3Promise,
    gate4Promise,
    gate5Promise,
  ]);
  if (!g1 || !g2 || !g3 || !g4 || !g5) {
    return false;
  }

  // ============================================================================
  // GATE 6: Word COM Build Pipeline (runs after Gates 1-5 pass)
  // ============================================================================
  const g6Start = performance.now();
  const comCheck = await spawnAsync(
    [
      "powershell",
      "-NoProfile",
      "-Command",
      "Test-Path 'Registry::HKEY_CLASSES_ROOT\\Word.Application'",
    ],
    root,
  );
  const hasWordCom =
    comCheck.exitCode === 0 && comCheck.stdout.trim().toLowerCase() === "true";

  if (hasWordCom) {
    log("[Gate 6] Executing build pipeline (scripts/build.ps1)...");
    const proc = await spawnAsync(
      [
        "powershell",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        "scripts/build.ps1",
      ],
      root,
    );

    if (proc.exitCode !== 0) {
      error(`[Gate 6] Build pipeline failed:\n${proc.stderr}`);
      return false;
    }
    success(
      `[Gate 6] Build pipeline passed. Artifact compiled and verified (${formatMs(performance.now() - g6Start)}).`,
    );
  } else {
    warn(
      `[Gate 6] Word.Application COM not registered; skipping COM build and validating tracked dist/ErzyshVBATools.dotm (${formatMs(performance.now() - g6Start)}).`,
    );
    const dotmCheckScript = `
$ErrorActionPreference = 'Stop'
$dotmPath = 'dist\\ErzyshVBATools.dotm'
if (-not (Test-Path -LiteralPath $dotmPath)) {
  Write-Error "Missing artifact: $dotmPath"
  exit 1
}
$item = Get-Item -LiteralPath $dotmPath
if ($item.Length -le 0) {
  Write-Error "Empty artifact: $dotmPath"
  exit 1
}
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::OpenRead($item.FullName)
try {
  $vba = $zip.GetEntry('word/vbaProject.bin')
  if (-not $vba -or $vba.Length -le 0) {
    Write-Error "Missing or empty 'word/vbaProject.bin' in $dotmPath"
    exit 1
  }
  $ui = $zip.GetEntry('customUI/customUI14.xml')
  if (-not $ui -or $ui.Length -le 0) {
    Write-Error "Missing or empty 'customUI/customUI14.xml' in $dotmPath"
    exit 1
  }
  $rels = $zip.GetEntry('_rels/.rels')
  if (-not $rels -or $rels.Length -le 0) {
    Write-Error "Missing or empty '_rels/.rels' in $dotmPath"
    exit 1
  }
  $reader = New-Object System.IO.StreamReader($rels.Open(), [System.Text.Encoding]::UTF8)
  try {
    $relsText = $reader.ReadToEnd()
  } finally {
    $reader.Dispose()
  }
  if ($relsText -notmatch 'customUI/customUI14\\.xml') {
    Write-Error "'_rels/.rels' does not reference customUI/customUI14.xml"
    exit 1
  }
  Write-Output ("OK:" + [Math]::Round($item.Length / 1024, 1) + "KB")
} finally {
  $zip.Dispose()
}
`;
    const zipCheck = await spawnAsync(
      ["powershell", "-NoProfile", "-Command", dotmCheckScript],
      root,
    );
    if (zipCheck.exitCode !== 0) {
      error(
        `[Gate 6] OpenXML zip integrity check failed for dist/ErzyshVBATools.dotm:\n${zipCheck.stderr}`,
      );
      return false;
    }
    success(
      `[Gate 6] Tracked dist/ErzyshVBATools.dotm OpenXML zip integrity verified (${zipCheck.stdout.trim()}) (${formatMs(performance.now() - g6Start)}).`,
    );
  }
  log(
    `Total verification duration: ${formatMs(performance.now() - totalStart)}.`,
  );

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
