/**
 * 环境变量类型定义
 */

declare global {
  namespace NodeJS {
    interface ProcessEnv {
      readonly NODE_ENV: "development" | "production" | "test";
      readonly SOCKET_IO_URL?: string;
      readonly DEBUG_SOCKET_IO?: string;
    }
  }
}

export {};
