/**
 * 构建逻辑 - 支持版本化路径注入
 */

import { execSync } from "child_process";
import * as fs from "fs";
import * as path from "path";
import type { ProjectConfig } from "./config";

export function build(project: ProjectConfig, rootDir: string): string {
  const distPath = path.resolve(rootDir, project.distPath);
  const version = project.version;

  // 版本化路径
  const publicPath = `/${project.remotePath}/v${version}/`;
  const deployUrl = `https://office4ai.turingfocus.cn/${project.remotePath}/v${version}/`;

  console.log(`  Building ${project.name} v${version} (production)...`);
  console.log(`  PUBLIC_PATH=${publicPath}`);
  console.log(`  DEPLOY_URL=${deployUrl}`);

  execSync(`pnpm --filter ${project.name} build`, {
    cwd: rootDir,
    stdio: "inherit",
    env: {
      ...process.env,
      NODE_ENV: "production",
      PUBLIC_PATH: publicPath,
      DEPLOY_URL: deployUrl,
    },
  });

  // Verify dist directory exists and has content
  if (!fs.existsSync(distPath)) {
    throw new Error(`Build output not found: ${distPath}`);
  }

  const files = fs.readdirSync(distPath);
  if (files.length === 0) {
    throw new Error(`Build output is empty: ${distPath}`);
  }

  // Verify key files exist
  const required = ["taskpane.html", "manifest.xml"];
  for (const file of required) {
    if (!files.includes(file)) {
      throw new Error(`Missing required file in dist: ${file}`);
    }
  }

  console.log(`  Build complete: ${files.length} files in ${distPath}`);
  return distPath;
}
