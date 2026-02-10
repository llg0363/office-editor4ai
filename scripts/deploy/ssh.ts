/**
 * SSH 连接和文件操作封装
 */

import { NodeSSH } from "node-ssh";
import * as fs from "fs";
import * as path from "path";
import type { DeployConfig } from "./config";

let sshInstance: NodeSSH | null = null;

export async function connect(config: DeployConfig): Promise<NodeSSH> {
  const ssh = new NodeSSH();

  const connectOptions: Parameters<NodeSSH["connect"]>[0] = {
    host: config.server.host,
    port: config.server.port,
    username: config.server.username,
  };

  if (config.server.password) {
    connectOptions.password = config.server.password;
  } else if (config.server.privateKeyPath) {
    connectOptions.privateKeyPath = config.server.privateKeyPath;
  }

  await ssh.connect(connectOptions);
  sshInstance = ssh;
  console.log(`  Connected to ${config.server.host}:${config.server.port}`);
  return ssh;
}

export async function exec(ssh: NodeSSH, command: string): Promise<string> {
  const result = await ssh.execCommand(command);
  if (result.code !== 0 && result.code !== null) {
    throw new Error(`Command failed: ${command}\nstderr: ${result.stderr}`);
  }
  return result.stdout;
}

export async function uploadDirectory(
  ssh: NodeSSH,
  localDir: string,
  remoteDir: string
): Promise<void> {
  // Ensure remote directory exists
  await exec(ssh, `mkdir -p ${remoteDir}`);

  // Collect all files to upload
  const files = collectFiles(localDir);
  console.log(`  Uploading ${files.length} files...`);

  // Create remote subdirectories first
  const remoteDirs = new Set<string>();
  for (const file of files) {
    const relPath = path.relative(localDir, file);
    const remoteFilePath = path.posix.join(remoteDir, relPath);
    const dir = path.posix.dirname(remoteFilePath);
    remoteDirs.add(dir);
  }

  // Create all directories in one command
  if (remoteDirs.size > 0) {
    const dirs = Array.from(remoteDirs).join(" ");
    await exec(ssh, `mkdir -p ${dirs}`);
  }

  // Upload files with putFiles for efficiency
  const filePairs = files.map((localFile) => {
    const relPath = path.relative(localDir, localFile);
    const remoteFile = path.posix.join(remoteDir, relPath);
    return { local: localFile, remote: remoteFile };
  });

  await ssh.putFiles(filePairs, {
    concurrency: 10,
  });
}

function collectFiles(dir: string): string[] {
  const files: string[] = [];
  const entries = fs.readdirSync(dir, { withFileTypes: true });

  for (const entry of entries) {
    const fullPath = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      files.push(...collectFiles(fullPath));
    } else if (entry.isFile()) {
      files.push(fullPath);
    }
  }

  return files;
}

export function disconnect(): void {
  if (sshInstance) {
    sshInstance.dispose();
    sshInstance = null;
    console.log("  Disconnected from server");
  }
}
