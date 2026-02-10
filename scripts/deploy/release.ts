/**
 * 版本管理 - SemVer 多版本共存
 */

import * as fs from "fs";
import * as path from "path";
import type { NodeSSH } from "node-ssh";
import { exec } from "./ssh";

/**
 * SemVer 比较：返回 -1, 0, 1
 */
function compareSemVer(a: string, b: string): number {
  const pa = a.split(".").map(Number);
  const pb = b.split(".").map(Number);
  for (let i = 0; i < 3; i++) {
    if (pa[i] > pb[i]) return 1;
    if (pa[i] < pb[i]) return -1;
  }
  return 0;
}

/**
 * 检查版本是否已存在
 */
export async function versionExists(
  ssh: NodeSSH,
  projectDir: string,
  version: string
): Promise<boolean> {
  const output = await exec(
    ssh,
    `test -d ${projectDir}/v${version} && echo "exists" || echo "not_found"`
  );
  return output.trim() === "exists";
}

/**
 * 获取所有已部署版本（SemVer 排序，最新在前）
 */
export async function listVersions(
  ssh: NodeSSH,
  projectDir: string
): Promise<string[]> {
  const output = await exec(
    ssh,
    `ls -1d ${projectDir}/v[0-9]* 2>/dev/null | xargs -I{} basename {} | sed 's/^v//' || true`
  );
  return output
    .split("\n")
    .map((s) => s.trim())
    .filter((s) => /^\d+\.\d+\.\d+$/.test(s))
    .sort(compareSemVer)
    .reverse();
}

/**
 * 获取当前 latest 指向的版本
 */
export async function getCurrentVersion(
  ssh: NodeSSH,
  projectDir: string
): Promise<string | null> {
  const output = await exec(
    ssh,
    `readlink ${projectDir}/current 2>/dev/null || echo ""`
  );
  const target = output.trim();
  if (!target) return null;

  // current -> v0.0.1 (relative) or /full/path/v0.0.1 (absolute)
  const basename = target.split("/").pop() || "";
  const match = basename.match(/^v(\d+\.\d+\.\d+)$/);
  return match ? match[1] : null;
}

/**
 * 更新 current 软链接（使用相对路径）
 */
export async function updateSymlink(
  ssh: NodeSSH,
  projectDir: string,
  version: string
): Promise<void> {
  const currentLink = `${projectDir}/current`;
  // 使用相对路径：current -> v0.0.1
  await exec(ssh, `ln -sfn v${version} ${currentLink}`);
  console.log(`  Symlink updated: current -> v${version}`);
}

/**
 * 部署 manifests：版本化 + latest
 */
export async function deployManifests(
  ssh: NodeSSH,
  projectDir: string,
  manifestsDir: string,
  manifestName: string,
  version: string
): Promise<void> {
  const versionDir = `${projectDir}/v${version}`;
  const baseName = manifestName.replace(".xml", "");

  // 版本化 manifest: word-manifest-v0.0.1.xml
  await exec(
    ssh,
    `cp ${versionDir}/manifest.xml ${manifestsDir}/${baseName}-v${version}.xml`
  );
  console.log(`  Manifest: ${manifestsDir}/${baseName}-v${version}.xml`);

  // latest manifest: word-manifest.xml (用 sed 替换版本化路径为 latest 路径)
  // 将 /word/v0.0.1/ 替换为 /word/ (latest 通过 current 符号链接访问)
  const remotePath = projectDir.split("/").pop();
  await exec(
    ssh,
    `sed 's|/${remotePath}/v${version}/|/${remotePath}/|g' ${versionDir}/manifest.xml > ${manifestsDir}/${manifestName}`
  );
  console.log(`  Manifest (latest): ${manifestsDir}/${manifestName}`);
}

/**
 * 生成版本落地页 HTML
 */
export async function generateVersionsPage(
  ssh: NodeSSH,
  deployPath: string,
  projects: Array<{ remotePath: string; manifestName: string }>
): Promise<void> {
  const manifestsDir = `${deployPath}/manifests`;

  // 收集每个项目的版本信息
  const sections: string[] = [];
  for (const proj of projects) {
    const projectDir = `${deployPath}/${proj.remotePath}`;
    const versions = await listVersions(ssh, projectDir);
    const current = await getCurrentVersion(ssh, projectDir);

    if (versions.length === 0) continue;

    const baseName = proj.manifestName.replace(".xml", "");
    const rows = versions
      .map((v) => {
        const isCurrent = v === current;
        const badge = isCurrent ? ' <span style="color:green;font-weight:bold">[latest]</span>' : "";
        return `<tr>
          <td>v${v}${badge}</td>
          <td><a href="/${proj.remotePath}/v${v}/taskpane.html">Open</a></td>
          <td><a href="/manifests/${baseName}-v${v}.xml">Download</a></td>
        </tr>`;
      })
      .join("\n");

    sections.push(`
      <h2>${proj.remotePath.charAt(0).toUpperCase() + proj.remotePath.slice(1)}</h2>
      <p>Latest manifest: <a href="/manifests/${proj.manifestName}">${proj.manifestName}</a></p>
      <table border="1" cellpadding="8" cellspacing="0">
        <tr><th>Version</th><th>App</th><th>Manifest</th></tr>
        ${rows}
      </table>
    `);
  }

  const html = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Office4AI - Deployed Versions</title>
  <style>
    body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif; max-width: 800px; margin: 40px auto; padding: 0 20px; }
    h1 { color: #333; }
    h2 { color: #555; margin-top: 30px; }
    table { border-collapse: collapse; width: 100%; }
    th { background: #f5f5f5; }
    td, th { text-align: left; }
    a { color: #0066cc; }
  </style>
</head>
<body>
  <h1>Office4AI - Deployed Versions</h1>
  <p>Generated at: ${new Date().toISOString()}</p>
  ${sections.join("\n")}
</body>
</html>`;

  // Write via heredoc
  await exec(
    ssh,
    `cat > ${deployPath}/versions.html << 'VERSIONS_EOF'
${html}
VERSIONS_EOF`
  );
  console.log(`  Versions page: ${deployPath}/versions.html`);
}

/**
 * 清理旧版本，保留最近 N 个
 */
export async function cleanOldVersions(
  ssh: NodeSSH,
  projectDir: string,
  manifestsDir: string,
  manifestName: string,
  maxVersions: number
): Promise<void> {
  const versions = await listVersions(ssh, projectDir);

  if (versions.length <= maxVersions) {
    console.log(
      `  No cleanup needed (${versions.length}/${maxVersions} versions)`
    );
    return;
  }

  const baseName = manifestName.replace(".xml", "");
  const toDelete = versions.slice(maxVersions);
  for (const version of toDelete) {
    await exec(ssh, `rm -rf ${projectDir}/v${version}`);
    await exec(ssh, `rm -f ${manifestsDir}/${baseName}-v${version}.xml`);
    console.log(`  Deleted old version: v${version}`);
  }
}

/**
 * 回滚到上一个版本
 */
export async function rollback(
  ssh: NodeSSH,
  projectDir: string
): Promise<string> {
  const versions = await listVersions(ssh, projectDir);

  if (versions.length < 2) {
    throw new Error("No previous version to rollback to");
  }

  const current = await getCurrentVersion(ssh, projectDir);
  if (!current) {
    throw new Error("No current version found (symlink missing)");
  }

  // 找到上一个版本
  const currentIndex = versions.indexOf(current);
  const previousVersion =
    currentIndex >= 0 && currentIndex < versions.length - 1
      ? versions[currentIndex + 1]
      : versions[1];

  console.log(`  Rolling back: v${current} -> v${previousVersion}`);
  await updateSymlink(ssh, projectDir, previousVersion);

  return previousVersion;
}
