/**
 * 环境变量类型定义
 *
 * 在此文件中定义环境变量的类型，TypeScript 会自动识别
 */

declare global {
  namespace NodeJS {
    interface ProcessEnv {
      /** Node 环境 */
      readonly NODE_ENV: "development" | "production" | "test";
      /** Socket.IO 服务器地址 */
      readonly SOCKET_IO_URL?: string;
      /** 是否启用 Socket.IO 调试日志 */
      readonly DEBUG_SOCKET_IO?: string;
    }
  }
}

// ✅ 浏览器环境中的 process.env 支持
interface Process {
  env: {
    NODE_ENV: "development" | "production" | "test";
    SOCKET_IO_URL?: string;
    DEBUG_SOCKET_IO?: string;
  };
}

// eslint-disable-next-line @typescript-eslint/no-unused-vars
declare const process: Process;

export {};
