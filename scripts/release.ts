// scripts/release.ts
// Automated AI Copilot Release Pipeline for Erzysh VBA Tools
// Powered by Bun and Google Gemini 3.5 Flash Lite

import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import Bun from "bun";
import { runVerification } from "./verify";

const root = join(import.meta.dir, "..");

const Shell = {
  exec(cmd: string | string[], opts: { cwd?: string } = {}) {
    const cmdArr = Array.isArray(cmd) ? cmd : cmd.split(" ");
    const proc = Bun.spawnSync(cmdArr, {
      cwd: opts.cwd || root,
      stdio: ["ignore", "pipe", "pipe"],
    });

    return {
      success: proc.exitCode === 0,
      code: proc.exitCode,
      output: proc.stdout.toString().trim(),
      error: proc.stderr.toString().trim(),
    };
  },

  run(cmd: string | string[], opts: { cwd?: string } = {}) {
    const res = this.exec(cmd, opts);
    if (!res.success) {
      throw new Error(
        `Command failed: ${Array.isArray(cmd) ? cmd.join(" ") : cmd}\n${res.error}`,
      );
    }
    return res.output;
  },
};

const ui = {
  step(num: number, total: number, title: string) {
    console.log(`\n\x1b[36m▶ [STEP ${num}/${total}] ${title}\x1b[0m`);
    console.log(`\x1b[90m  ${"─".repeat(50)}\x1b[0m`);
  },
  info(msg: string) {
    console.log(`\x1b[36m  ℹ ${msg}\x1b[0m`);
  },
  success(msg: string) {
    console.log(`\x1b[32m  ✓ ${msg}\x1b[0m`);
  },
  warn(msg: string) {
    console.log(`\x1b[33m  ⚠ ${msg}\x1b[0m`);
  },
  error(msg: string) {
    console.log(`\x1b[31m  ✗ ${msg}\x1b[0m`);
  },
};

// --- 🤖 AI RELEASE COPILOT ---
function resolveApiKey(): string {
  if (process.env.GEMINI_API_KEY) return process.env.GEMINI_API_KEY;
  if (process.env.NEXT_PUBLIC_GEMINI_API_KEY)
    return process.env.NEXT_PUBLIC_GEMINI_API_KEY;

  // Auto-discover from user's primary repo at C:\SHEVA\Project\erzysh\.env.local
  const envPath = "C:\\SHEVA\\Project\\erzysh\\.env.local";
  try {
    if (existsSync(envPath)) {
      const text = readFileSync(envPath, "utf8");
      const match = text.match(/GEMINI_API_KEY=["']?([^"'\r\n]+)/);
      if (match && match[1]) {
        return match[1].trim();
      }
    }
  } catch {}

  return "";
}

const AIManager = {
  MODEL: "gemini-3.5-flash-lite",

  async generateReleaseData(oldVersion: string, diff: string) {
    const apiKey = resolveApiKey();
    if (!apiKey) {
      ui.warn(
        "No GEMINI_API_KEY found in environment or C:\\SHEVA\\Project\\erzysh\\.env.local. Using automated semantic fallback.",
      );
      const parts = oldVersion.split(".").map(Number);
      parts[2] = (parts[2] || 0) + 1;
      const nextVer = parts.join(".");
      return {
        version: nextVer,
        commitMessage: `chore(release): bump version to v${nextVer}`,
        changelog: `## [${nextVer}] - ${new Date().toISOString().split("T")[0]}\n\n### 🚀 Updated\n- Maintenance update and routine enhancements.\n\n`,
      };
    }

    ui.info(`Generating release metadata with Gemini (${this.MODEL})...`);
    const cleanDiff =
      diff.length > 25000
        ? `${diff.substring(0, 25000)}\n... (truncated)`
        : diff;

    const prompt = `
      You are the DevOps Lead and AI Copilot for "Erzysh VBA Tools" (Microsoft Word Add-in).
      Current version: ${oldVersion}.
      Analyze the following git diff / staged changes and generate:
      1. Next Semantic Version (e.g. 1.0.1 for bug fixes, 1.1.0 for features, 2.0.0 for breaking).
      2. Expressive git commit message following Conventional Commits (e.g. "feat(tables): add APA 7th style", "fix(latex): resolve matrix parsing").
      3. Concise, professional CHANGELOG entry formatted in "Keep a Changelog" style with emojis.

      Respond ONLY with valid JSON:
      {"version": "x.y.z", "commitMessage": "commit msg here", "changelog": "## [x.y.z] - YYYY-MM-DD\\n\\n### ✨ Added\\n- ...\\n"}

      Diff:
      ${cleanDiff || "Full feature update for Erzysh VBA Tools."}
    `;

    try {
      const res = await fetch(
        `https://generativelanguage.googleapis.com/v1beta/models/${this.MODEL}:generateContent?key=${apiKey}`,
        {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] }),
          signal: AbortSignal.timeout(15000),
        },
      );

      if (!res.ok) {
        throw new Error(`HTTP ${res.status} ${res.statusText}`);
      }

      const data: any = await res.json();
      if (data.error) throw new Error(data.error.message);

      const text = data.candidates?.[0]?.content?.parts?.[0]?.text || "";
      const match = text.match(/\{[\s\S]*\}/);
      if (!match) throw new Error("AI did not return valid JSON object");

      const parsed = JSON.parse(match[0]);
      if (!parsed.version || !parsed.commitMessage || !parsed.changelog) {
        throw new Error("AI JSON missing required fields");
      }
      return {
        version: String(parsed.version).replace(/^v/, ""),
        commitMessage: String(parsed.commitMessage),
        changelog: `${String(parsed.changelog).trim()}\n\n`,
      };
    } catch (e: any) {
      ui.warn(
        `Gemini AI Copilot failed: ${e.message}. Falling back to patch bump.`,
      );
      const parts = oldVersion.split(".").map(Number);
      parts[2] = (parts[2] || 0) + 1;
      const nextVer = parts.join(".");
      return {
        version: nextVer,
        commitMessage: `chore(release): bump version to v${nextVer}`,
        changelog: `## [${nextVer}] - ${new Date().toISOString().split("T")[0]}\n\n### 🚀 Updated\n- Continuous improvements and maintenance.\n\n`,
      };
    }
  },
};

// --- 🚀 RELEASE PIPELINE RUNNER ---
async function main() {
  console.log(
    "\x1b[36m=====================================================\x1b[0m",
  );
  console.log(
    "\x1b[36m  ⚡ ERZYSH VBA TOOLS - AI COPILOT RELEASE PIPELINE ⚡ \x1b[0m",
  );
  console.log(
    "\x1b[36m=====================================================\x1b[0m",
  );

  const paths = {
    pkg: join(root, "package.json"),
    coreBas: join(root, "src/vba/modCore.bas"),
    changelog: join(root, "CHANGELOG.md"),
    buildPs1: join(root, "scripts/build.ps1"),
  };

  // STEP 1: Code Verification Gate
  ui.step(1, 5, "Pre-flight Verification");
  const verified = await runVerification();
  if (!verified) {
    ui.error("Verification failed. Aborting release.");
    process.exit(1);
  }

  // STEP 2: Read Current Version & Git Diff
  ui.step(2, 5, "Analyze Git Changes");
  const pkgData = JSON.parse(await Bun.file(paths.pkg).text());
  const currentVersion = pkgData.version || "1.0.0";
  ui.info(`Current Version: v${currentVersion}`);

  const diffHead = Shell.exec("git diff HEAD", { cwd: root });
  let diff = diffHead.success ? diffHead.output : "";
  if (!diff) {
    const diffStaged = Shell.exec("git diff --staged", { cwd: root });
    diff = diffStaged.success ? diffStaged.output : "";
  }

  // STEP 3: AI Copilot Generates Version & Changelog
  ui.step(3, 5, "AI Copilot Analysis & Versioning");
  const releaseData = await AIManager.generateReleaseData(currentVersion, diff);
  ui.success(`Target Version: v${releaseData.version}`);
  ui.success(`Commit Message: ${releaseData.commitMessage}`);

  // STEP 4: Update Version Files & Compile .dotm
  ui.step(4, 5, "Synchronize Version & Build Artifacts");

  // 1-3. Read modCore.bas & CHANGELOG.md in parallel, then write updates in parallel
  pkgData.version = releaseData.version;
  const [rawCoreText, rawChangelogText] = await Promise.all([
    Bun.file(paths.coreBas).text(),
    Bun.file(paths.changelog).text(),
  ]);

  const versionPattern = /Public Const ERZYSH_VERSION As String = "[^"]+"/;
  if (!versionPattern.test(rawCoreText)) {
    throw new Error(
      "Could not find ERZYSH_VERSION constant in src/vba/modCore.bas",
    );
  }
  const coreText = rawCoreText.replace(
    versionPattern,
    `Public Const ERZYSH_VERSION As String = "${releaseData.version}"`,
  );

  const writeTasks: Array<Promise<unknown>> = [
    Bun.write(paths.pkg, `${JSON.stringify(pkgData, null, 2)}\n`),
    Bun.write(paths.coreBas, coreText),
  ];

  let changelogUpdated = false;
  if (!rawChangelogText.includes(`## [${releaseData.version}]`)) {
    const headerIndex = rawChangelogText.indexOf("## [");
    const changelogText =
      headerIndex !== -1
        ? `${rawChangelogText.substring(0, headerIndex)}${releaseData.changelog}${rawChangelogText.substring(headerIndex)}`
        : `${rawChangelogText}\n${releaseData.changelog}`;
    writeTasks.push(Bun.write(paths.changelog, changelogText));
    changelogUpdated = true;
  }

  await Promise.all(writeTasks);
  ui.success("package.json updated.");
  ui.success("src/vba/modCore.bas updated.");
  if (changelogUpdated) {
    ui.success("CHANGELOG.md updated.");
  }

  // 4. Rebuild the .dotm template
  ui.info("Compiling final release DOTM artifact...");
  Shell.run([
    "powershell",
    "-ExecutionPolicy",
    "Bypass",
    "-File",
    paths.buildPs1,
  ]);
  ui.success("dist/ErzyshVBATools.dotm compiled with updated version.");

  // STEP 5: Git Commit & Tagging
  ui.step(5, 5, "Git Commit & Tag Creation");
  Shell.run("git add .", { cwd: root });

  const commitStatus = Shell.exec(
    ["git", "commit", "-m", releaseData.commitMessage],
    { cwd: root },
  );
  if (commitStatus.success) {
    ui.success(`Committed changes: ${releaseData.commitMessage}`);
  } else {
    ui.info("No unstaged changes to commit or already committed.");
  }

  const tagName = `v${releaseData.version}`;
  const tagStatus = Shell.exec(
    ["git", "tag", "-a", tagName, "-m", `Release ${tagName}`],
    { cwd: root },
  );
  if (tagStatus.success) {
    ui.success(`Created git tag: ${tagName}`);
  } else {
    ui.warn(`Git tag ${tagName} may already exist.`);
  }

  console.log(
    "\n\x1b[32m=====================================================\x1b[0m",
  );
  console.log(
    `\x1b[32m  🎉 RELEASE v${releaseData.version} PREPARED SUCCESSFULLY!\x1b[0m`,
  );
  console.log(
    "\x1b[32m=====================================================\x1b[0m",
  );
  console.log(
    "\x1b[36mTo push this release and trigger GitHub Actions CI/CD:\x1b[0m",
  );
  console.log(
    `  \x1b[33mgit push origin main && git push origin ${tagName}\x1b[0m\n`,
  );
}

main().catch((err) => {
  ui.error(`Pipeline error: ${err.message}`);
  process.exit(1);
});
