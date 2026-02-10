#!/usr/bin/env tsx
/**
 * Office4AI 部署脚本 - 多版本共存
 *
 * 用法:
 *   pnpm deploy:word                    # 部署 Word Add-in (读取 package.json 版本)
 *   pnpm deploy:word -- --force         # 强制覆盖已有版本
 *   pnpm deploy:word -- --set-latest 0.0.2  # 切换 latest 指向
 *   pnpm deploy:word -- --list          # 列出已部署版本
 *   pnpm deploy:rollback:word           # 回滚到上一版本
 *
 * 直接执行:
 *   tsx scripts/deploy.ts word [--rollback] [--force] [--set-latest <ver>] [--list]
 */

import * as path from "path";
import { getDeployConfig, getProjectConfig } from "./deploy/config";
import { connect, uploadDirectory, exec, disconnect } from "./deploy/ssh";
import { build } from "./deploy/build";
import {
  versionExists,
  listVersions,
  getCurrentVersion,
  updateSymlink,
  deployManifests,
  generateVersionsPage,
  cleanOldVersions,
  rollback,
} from "./deploy/release";

const rootDir = path.resolve(__dirname, "..");

const ALL_PROJECTS = [
  { remotePath: "word", manifestName: "word-manifest.xml" },
  { remotePath: "excel", manifestName: "excel-manifest.xml" },
  { remotePath: "ppt", manifestName: "ppt-manifest.xml" },
];

async function deploy(project: string, force: boolean): Promise<void> {
  const config = getDeployConfig();
  const projectConfig = getProjectConfig(project, rootDir);
  const projectDir = `${config.deployPath}/${projectConfig.remotePath}`;
  const manifestsDir = `${config.deployPath}/manifests`;
  const version = projectConfig.version;

  console.log(`\n🚀 Deploying ${projectConfig.name} v${version}\n`);

  // Step 1: Build with versioned paths
  console.log("[1/7] Building...");
  const distPath = build(projectConfig, rootDir);

  // Step 2: Connect
  console.log("[2/7] Connecting to server...");
  const ssh = await connect(config);

  try {
    // Step 3: Check if version exists
    console.log("[3/7] Checking version...");
    const exists = await versionExists(ssh, projectDir, version);
    if (exists && !force) {
      throw new Error(
        `Version v${version} already deployed. Use --force to overwrite.`
      );
    }
    if (exists) {
      console.log(`  Version v${version} exists, overwriting (--force)...`);
      await exec(ssh, `rm -rf ${projectDir}/v${version}`);
    }

    // Step 4: Upload
    const versionDir = `${projectDir}/v${version}`;
    console.log(`[4/7] Uploading to ${versionDir}...`);
    await exec(ssh, `mkdir -p ${manifestsDir}`);
    await uploadDirectory(ssh, distPath, versionDir);

    // Step 5: Switch symlink
    console.log("[5/7] Switching latest to new version...");
    await updateSymlink(ssh, projectDir, version);

    // Step 6: Deploy manifests
    console.log("[6/7] Deploying manifests...");
    await deployManifests(ssh, projectDir, manifestsDir, projectConfig.manifestName, version);

    // Step 7: Generate versions page + cleanup
    console.log("[7/7] Generating versions page & cleanup...");
    await generateVersionsPage(ssh, config.deployPath, ALL_PROJECTS);
    await cleanOldVersions(ssh, projectDir, manifestsDir, projectConfig.manifestName, config.maxVersions);

    console.log(`\n✅ Deploy complete!`);
    console.log(`   Version:  v${version}`);
    console.log(`   URL:      https://office4ai.turingfocus.cn/${projectConfig.remotePath}/v${version}/taskpane.html`);
    console.log(`   Latest:   https://office4ai.turingfocus.cn/${projectConfig.remotePath}/taskpane.html`);
    console.log(`   Manifest: https://office4ai.turingfocus.cn/manifests/${projectConfig.manifestName}`);
    console.log(`   Versioned Manifest: https://office4ai.turingfocus.cn/manifests/${projectConfig.manifestName.replace(".xml", "")}-v${version}.xml\n`);
  } finally {
    disconnect();
  }
}

async function rollbackProject(project: string): Promise<void> {
  const config = getDeployConfig();
  const projectConfig = getProjectConfig(project, rootDir);
  const projectDir = `${config.deployPath}/${projectConfig.remotePath}`;
  const manifestsDir = `${config.deployPath}/manifests`;

  console.log(`\n⏪ Rolling back ${projectConfig.name}\n`);

  const ssh = await connect(config);
  try {
    const previousVersion = await rollback(ssh, projectDir);

    // Update latest manifest
    await deployManifests(ssh, projectDir, manifestsDir, projectConfig.manifestName, previousVersion);
    await generateVersionsPage(ssh, config.deployPath, ALL_PROJECTS);

    console.log(`\n✅ Rollback complete! Now at v${previousVersion}\n`);
  } finally {
    disconnect();
  }
}

async function setLatest(project: string, version: string): Promise<void> {
  const config = getDeployConfig();
  const projectConfig = getProjectConfig(project, rootDir);
  const projectDir = `${config.deployPath}/${projectConfig.remotePath}`;
  const manifestsDir = `${config.deployPath}/manifests`;

  console.log(`\n🔄 Setting ${projectConfig.name} latest to v${version}\n`);

  const ssh = await connect(config);
  try {
    const exists = await versionExists(ssh, projectDir, version);
    if (!exists) {
      const versions = await listVersions(ssh, projectDir);
      throw new Error(
        `Version v${version} not found. Available: ${versions.map((v) => `v${v}`).join(", ") || "none"}`
      );
    }

    await updateSymlink(ssh, projectDir, version);
    await deployManifests(ssh, projectDir, manifestsDir, projectConfig.manifestName, version);
    await generateVersionsPage(ssh, config.deployPath, ALL_PROJECTS);

    console.log(`\n✅ Latest updated to v${version}\n`);
  } finally {
    disconnect();
  }
}

async function listDeployedVersions(project: string): Promise<void> {
  const config = getDeployConfig();
  const projectConfig = getProjectConfig(project, rootDir);
  const projectDir = `${config.deployPath}/${projectConfig.remotePath}`;

  console.log(`\n📋 ${projectConfig.name} deployed versions\n`);

  const ssh = await connect(config);
  try {
    const versions = await listVersions(ssh, projectDir);
    const current = await getCurrentVersion(ssh, projectDir);

    if (versions.length === 0) {
      console.log("  No versions deployed.");
    } else {
      for (const v of versions) {
        const marker = v === current ? " ← latest" : "";
        console.log(`  v${v}${marker}`);
      }
    }
    console.log("");
  } finally {
    disconnect();
  }
}

// --- Main ---

const args = process.argv.slice(2);
const project = args.find((a) => !a.startsWith("-"));
const isRollback = args.includes("--rollback");
const isForce = args.includes("--force");
const isList = args.includes("--list");

const setLatestIdx = args.indexOf("--set-latest");
const setLatestVersion = setLatestIdx >= 0 ? args[setLatestIdx + 1] : undefined;

if (!project) {
  console.error(
    "Usage: tsx scripts/deploy.ts <word|excel|ppt> [--rollback] [--force] [--set-latest <ver>] [--list]"
  );
  process.exit(1);
}

let action: Promise<void>;
if (isList) {
  action = listDeployedVersions(project);
} else if (setLatestVersion) {
  action = setLatest(project, setLatestVersion);
} else if (isRollback) {
  action = rollbackProject(project);
} else {
  action = deploy(project, isForce);
}

action.catch((err) => {
  console.error(`\n❌ Failed:`, err.message);
  disconnect();
  process.exit(1);
});
