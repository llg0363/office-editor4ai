/**
 * 部署配置 - 从环境变量读取
 */

export interface DeployConfig {
  server: {
    host: string;
    port: number;
    username: string;
    password?: string;
    privateKeyPath?: string;
  };
  deployPath: string;
  maxReleases: number;
}

export interface ProjectConfig {
  name: string;
  distPath: string;
  remotePath: string;
  manifestName: string;
}

const PROJECTS: Record<string, ProjectConfig> = {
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
    maxReleases: 3,
  };
}

export function getProjectConfig(project: string): ProjectConfig {
  const config = PROJECTS[project];
  if (!config) {
    const valid = Object.keys(PROJECTS).join(", ");
    throw new Error(`Unknown project: ${project}. Valid options: ${valid}`);
  }
  return config;
}
