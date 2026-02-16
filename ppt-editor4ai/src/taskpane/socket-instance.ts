/**
 * Socket.IO 客户端实例管理模块
 *
 * 用于打破循环依赖，提供全局 Socket.IO 客户端实例访问。
 *
 * @module taskpane/socket-instance
 */

import { PptSocketClient } from "../socketio/client";

/**
 * Simple logger for Socket.IO client
 */
export const socketLogger = {
  debug: (...args: unknown[]) => console.log("[Socket.IO Debug]", ...args),
  info: (...args: unknown[]) => console.info("[Socket.IO Info]", ...args),
  warn: (...args: unknown[]) => console.warn("[Socket.IO Warn]", ...args),
  error: (...args: unknown[]) => console.error("[Socket.IO Error]", ...args),
};

/**
 * Global Socket.IO client instance
 */
export let socketClient: PptSocketClient | null = null;

/**
 * Set the socket client instance
 */
export function setSocketClient(client: PptSocketClient | null): void {
  socketClient = client;
}

/**
 * Get the socket client instance
 */
export function getSocketClient(): PptSocketClient | null {
  return socketClient;
}
