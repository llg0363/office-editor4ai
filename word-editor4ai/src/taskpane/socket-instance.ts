/**
 * 文件名: socket-instance.ts
 * 作者: JQQ
 * 创建日期: 2025/1/7
 * 最后修改日期: 2025/1/7
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: ../socketio/client
 * 描述: Socket.IO 客户端实例管理模块，用于打破循环依赖
 *       Socket.IO client instance management module to break circular dependency
 */

import { WordSocketClient } from "../socketio/client";

/**
 * Simple logger for Socket.IO client
 * Socket.IO 客户端的简单日志记录器
 */
export const socketLogger = {
  debug: (...args: unknown[]) => console.log('[Socket.IO Debug]', ...args),
  info: (...args: unknown[]) => console.info('[Socket.IO Info]', ...args),
  warn: (...args: unknown[]) => console.warn('[Socket.IO Warn]', ...args),
  error: (...args: unknown[]) => console.error('[Socket.IO Error]', ...args),
};

/**
 * Global Socket.IO client instance
 * Export for access from other modules
 * 全局 Socket.IO 客户端实例，供其他模块访问
 */
export let socketClient: WordSocketClient | null = null;

/**
 * Set the socket client instance
 * 设置 Socket.IO 客户端实例
 */
export function setSocketClient(client: WordSocketClient | null): void {
  socketClient = client;
}

/**
 * Get the socket client instance
 * 获取 Socket.IO 客户端实例
 */
export function getSocketClient(): WordSocketClient | null {
  return socketClient;
}
