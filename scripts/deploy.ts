#!/usr/bin/env tsx
/**
 * Office4AI 部署脚本
 *
 * 用法:
 *   pnpm deploy:word              # 部署 Word Add-in
 *   pnpm deploy:rollback:word     # 回滚 Word Add-in 到上一版本
 *
 * 直接执行:
 *   tsx scripts/deploy.ts word [--rollback]
 */

import * as path from "path";
import { getDeployConfig, getProjectConfig } from "./deploy/config";
import { connect, uploadDirectory, exec, disconnect } from "./deploy/ssh";
import { build } from "./deploy/build";
import {
  generateReleaseId,
  updateSymlink,
  cleanOldReleases,
  rollback,
} from "./deploy/release";

const rootDir = path.resolve(__dirname, "..");

async function deploy(project: string): Promise<void> {
  const config = getDeployConfig();
  const projectConfig = getProjectConfig(project);
  const projectDir = `${config.deployPath}/${projectConfig.remotePath}`;
  const releasesDir = `${projectDir}/releases`;
  const manifestsDir = `${config.deployPath}/manifests`;

  console.log(`\n🚀 Deploying ${projectConfig.name}\n`);

  // Step 1: Build
  console.log("[1/5] Building...");
  const distPath = build(projectConfig, rootDir);

  // Step 2: Connect
  console.log("[2/5] Connecting to server...");
  const ssh = await connect(config);

  try {
    // Step 3: Upload
    const releaseId = generateReleaseId();
    const releaseDir = `${releasesDir}/${releaseId}`;
    console.log(`[3/5] Uploading to ${releaseDir}...`);
    await uploadDirectory(ssh, distPath, releaseDir);

    // Step 4: Switch symlink
    console.log("[4/5] Switching to new release...");
    await updateSymlink(ssh, projectDir, releaseId);

    // Copy manifest to manifests directory for distribution
    await exec(
      ssh,
      `cp ${releaseDir}/manifest.xml ${manifestsDir}/${projectConfig.manifestName}`
    );
    console.log(`  Manifest copied to ${manifestsDir}/${projectConfig.manifestName}`);

    // Step 5: Cleanup
    console.log("[5/5] Cleaning old releases...");
    await cleanOldReleases(ssh, releasesDir, config.maxReleases);

    console.log(`\n✅ Deploy complete!`);
    console.log(`   URL: https://office4ai.turingfocus.cn/${projectConfig.remotePath}/taskpane.html`);
    console.log(`   Manifest: https://office4ai.turingfocus.cn/manifests/${projectConfig.manifestName}`);
    console.log(`   Release: ${releaseId}\n`);
  } finally {
    disconnect();
  }
}

async function rollbackProject(project: string): Promise<void> {
  const config = getDeployConfig();
  const projectConfig = getProjectConfig(project);
  const projectDir = `${config.deployPath}/${projectConfig.remotePath}`;

  console.log(`\n⏪ Rolling back ${projectConfig.name}\n`);

  const ssh = await connect(config);
  try {
    await rollback(ssh, projectDir);

    // Update manifest from the rolled-back version
    const manifestsDir = `${config.deployPath}/manifests`;
    await exec(
      ssh,
      `cp ${projectDir}/current/manifest.xml ${manifestsDir}/${projectConfig.manifestName}`
    );

    console.log(`\n✅ Rollback complete!\n`);
  } finally {
    disconnect();
  }
}

// --- Main ---

const args = process.argv.slice(2);
const project = args.find((a) => !a.startsWith("-"));
const isRollback = args.includes("--rollback");

if (!project) {
  console.error("Usage: tsx scripts/deploy.ts <word|excel|ppt> [--rollback]");
  process.exit(1);
}

const action = isRollback ? rollbackProject(project) : deploy(project);
action.catch((err) => {
  console.error(`\n❌ ${isRollback ? "Rollback" : "Deploy"} failed:`, err.message);
  disconnect();
  process.exit(1);
});
