/**
 * 版本管理 - 创建、清理、回滚
 */

import type { NodeSSH } from "node-ssh";
import { exec } from "./ssh";

/**
 * 生成时间戳版本号
 */
export function generateReleaseId(): string {
  const now = new Date();
  const pad = (n: number) => String(n).padStart(2, "0");
  return [
    now.getFullYear(),
    pad(now.getMonth() + 1),
    pad(now.getDate()),
    "-",
    pad(now.getHours()),
    pad(now.getMinutes()),
    pad(now.getSeconds()),
  ].join("");
}

/**
 * 获取所有发布版本（按时间排序，最新在前）
 */
export async function listReleases(
  ssh: NodeSSH,
  releasesDir: string
): Promise<string[]> {
  const output = await exec(ssh, `ls -1 ${releasesDir} 2>/dev/null || true`);
  return output
    .split("\n")
    .map((s) => s.trim())
    .filter((s) => s.length > 0)
    .sort()
    .reverse();
}

/**
 * 更新 current 软链接
 */
export async function updateSymlink(
  ssh: NodeSSH,
  projectDir: string,
  releaseId: string
): Promise<void> {
  const currentLink = `${projectDir}/current`;
  const targetDir = `${projectDir}/releases/${releaseId}`;

  // 原子替换：ln -sfn 创建或更新软链接
  await exec(ssh, `ln -sfn ${targetDir} ${currentLink}`);
  console.log(`  Symlink updated: current -> releases/${releaseId}`);
}

/**
 * 清理旧版本，保留最近 N 个
 */
export async function cleanOldReleases(
  ssh: NodeSSH,
  releasesDir: string,
  maxReleases: number
): Promise<void> {
  const releases = await listReleases(ssh, releasesDir);

  if (releases.length <= maxReleases) {
    console.log(
      `  No cleanup needed (${releases.length}/${maxReleases} releases)`
    );
    return;
  }

  const toDelete = releases.slice(maxReleases);
  for (const release of toDelete) {
    await exec(ssh, `rm -rf ${releasesDir}/${release}`);
    console.log(`  Deleted old release: ${release}`);
  }
}

/**
 * 回滚到上一个版本
 */
export async function rollback(
  ssh: NodeSSH,
  projectDir: string
): Promise<void> {
  const releasesDir = `${projectDir}/releases`;
  const releases = await listReleases(ssh, releasesDir);

  if (releases.length < 2) {
    throw new Error("No previous version to rollback to");
  }

  // 获取当前版本
  const currentTarget = await exec(
    ssh,
    `readlink ${projectDir}/current 2>/dev/null || echo ""`
  );
  const currentRelease = currentTarget.trim().split("/").pop();

  // 找到上一个版本
  const currentIndex = releases.indexOf(currentRelease || "");
  const previousRelease =
    currentIndex >= 0 && currentIndex < releases.length - 1
      ? releases[currentIndex + 1]
      : releases[1];

  console.log(`  Rolling back: ${currentRelease} -> ${previousRelease}`);
  await updateSymlink(ssh, projectDir, previousRelease);
}
