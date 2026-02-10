/**
 * 部署配置 - 从环境变量读取
 */

import * as fs from "fs";
import * as path from "path";

export interface DeployConfig {
  server: {
    host: string;
    port: number;
    username: string;
    password?: string;
    privateKeyPath?: string;
  };
  deployPath: string;
  maxVersions: number;
}

export interface ProjectConfig {
  name: string;
  distPath: string;
  remotePath: string;
  manifestName: string;
  version: string;
  packageJsonPath: string;
}

const PROJECTS: Record<string, Omit<ProjectConfig, "version" | "packageJsonPath">> = {
  word: {
    name: "word-editor4ai",
    distPath: "word-editor4ai/dist",
    remotePath: "word",
    manifestName: "word-manifest.xml",
  },
  excel: {
    name: "excel-editor4ai",
    distPath: "excel-editor4ai/dist",
    remotePath: "excel",
    manifestName: "excel-manifest.xml",
  },
  ppt: {
    name: "ppt-editor4ai",
    distPath: "ppt-editor4ai/dist",
    remotePath: "ppt",
    manifestName: "ppt-manifest.xml",
  },
};

/**
 * 从 package.json 读取并校验 SemVer 版本号
 */
export function getProjectVersion(projectDir: string): string {
  const pkgPath = path.resolve(projectDir, "package.json");
  if (!fs.existsSync(pkgPath)) {
    throw new Error(`package.json not found: ${pkgPath}`);
  }

  const pkg = JSON.parse(fs.readFileSync(pkgPath, "utf-8"));
  const version = pkg.version;
  if (!version) {
    throw new Error(`No version field in ${pkgPath}`);
  }

  // 校验 SemVer 格式
  const semverRegex = /^\d+\.\d+\.\d+$/;
  if (!semverRegex.test(version)) {
    throw new Error(
      `Invalid SemVer version "${version}" in ${pkgPath}. Expected format: X.Y.Z`
    );
  }

  return version;
}

export function getDeployConfig(): DeployConfig {
  const host = process.env.DOCS_SERVER_HOST;
  if (!host) {
    throw new Error("DOCS_SERVER_HOST is required. Set it in your shell profile.");
  }

  const password = process.env.DOCS_SERVER_PASSWORD;
  const privateKeyPath = process.env.DOCS_SERVER_KEY_FILE;
  if (!password && !privateKeyPath) {
    throw new Error(
      "Either DOCS_SERVER_PASSWORD or DOCS_SERVER_KEY_FILE must be set."
    );
  }

  return {
    server: {
      host,
      port: parseInt(process.env.DOCS_SERVER_PORT || "22", 10),
      username: process.env.DOCS_SERVER_USER || "root",
      password,
      privateKeyPath,
    },
    deployPath: process.env.DOCS_DEPLOY_PATH || "/var/www/office4ai",
    maxVersions: 3,
  };
}

export function getProjectConfig(project: string, rootDir: string): ProjectConfig {
  const base = PROJECTS[project];
  if (!base) {
    const valid = Object.keys(PROJECTS).join(", ");
    throw new Error(`Unknown project: ${project}. Valid options: ${valid}`);
  }

  const projectDir = path.resolve(rootDir, base.name);
  const version = getProjectVersion(projectDir);

  return {
    ...base,
    version,
    packageJsonPath: path.resolve(projectDir, "package.json"),
  };
}
