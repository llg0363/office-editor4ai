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
