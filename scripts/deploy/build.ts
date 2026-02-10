/**
 * 构建逻辑
 */

import { execSync } from "child_process";
import * as fs from "fs";
import * as path from "path";
import type { ProjectConfig } from "./config";

export function build(project: ProjectConfig, rootDir: string): string {
  const distPath = path.resolve(rootDir, project.distPath);

  console.log(`  Building ${project.name} (production)...`);
  execSync(`pnpm --filter ${project.name} build`, {
    cwd: rootDir,
    stdio: "inherit",
    env: { ...process.env, NODE_ENV: "production" },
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
