import * as React from "react";
import { createRoot } from "react-dom/client";
import App from "./components/App";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { WordSocketClient } from "@/socketio/client";
import { socketLogger, setSocketClient, getSocketClient } from "./socket-instance";
import { SocketProvider } from "./SocketContext";
import { getStableDocumentUri } from "@/socketio/utils";

// DOM type definitions for event handlers
type DOMEvent = {
  stopImmediatePropagation(): void;
  stopPropagation(): void;
  preventDefault(): void;
};

type DOMErrorEvent = DOMEvent & {
  message?: string;
};

type DOMPromiseRejectionEvent = DOMEvent & {
  reason?: { message?: string };
};

// 抑制 ResizeObserver 循环错误（FluentUI Dropdown 已知问题 - GitHub Issue #33220）
// Suppress ResizeObserver loop errors (known FluentUI Dropdown issue - GitHub Issue #33220)
// 这个错误不影响功能，只是浏览器的性能保护机制
// This error doesn't affect functionality, it's just a browser performance protection mechanism
const suppressResizeObserverError = () => {
  const resizeObserverErr = (e: DOMEvent) => {
    const errorEvent = e as DOMErrorEvent;
    if (errorEvent.message?.includes("ResizeObserver loop")) {
      e.stopImmediatePropagation();
      e.stopPropagation();
      e.preventDefault();
    }
  };
  window.addEventListener("error", resizeObserverErr);

  // 同时处理 unhandledrejection 事件（某些情况下错误可能以 Promise rejection 形式出现）
  // Also handle unhandledrejection event (in some cases the error may appear as Promise rejection)
  const resizeObserverRejection = (e: DOMEvent) => {
    const rejectionEvent = e as DOMPromiseRejectionEvent;
    if (rejectionEvent.reason?.message?.includes("ResizeObserver loop")) {
      e.preventDefault();
    }
  };
  window.addEventListener("unhandledrejection", resizeObserverRejection);
};

// 在应用启动前立即执行
// Execute immediately before app starts
suppressResizeObserverError();

// Webpack HMR 类型定义 / Webpack HMR type definitions
interface WebpackHotModule {
  hot?: {
    accept(path: string, callback: () => void): void;
  };
}

declare const module: WebpackHotModule;

const rootElement: HTMLElement | null = document.getElementById("container");
const root = rootElement ? createRoot(rootElement) : undefined;

/**
 * Initialize Socket.IO client
 */
async function initializeSocketClient(): Promise<void> {
  try {
    // Get stable document URI
    // 使用新的稳定 URI 生成策略 / Use new stable URI generation strategy
    //
    // 算法原理 / Algorithm Principles:
    // 1. 优先从 Word API 获取文件路径 (file:/// 格式)
    // 2. 失败则从 sessionStorage 读取缓存
    // 3. 仍然失败则生成新的会话级 URI (word:session- 格式)
    //
    // 优势 / Advantages:
    // - 已保存文档：fullName 稳定，刷新后不变
    // - 未保存文档：sessionStorage 持久化，刷新后保持一致
    // - 自动降级：任何环节失败都有备用方案
    const documentUri = await getStableDocumentUri();
    console.log("[Socket.IO] Document URI:", documentUri);

    // Create Socket.IO client instance (static import - no dynamic import needed!)
    const client = new WordSocketClient(
      {
        enableLogging: typeof process !== "undefined" && process.env.NODE_ENV === "development",
      },
      socketLogger
    );

    // Connect to server with document URI
    await client.connect(documentUri);

    // Store in shared instance
    setSocketClient(client);

    console.log("[Socket.IO] ✅ Connected successfully to office4ai workspace");
    console.log("[Socket.IO] Client ID:", client.getClientId());
    console.log("[Socket.IO] Connection status:", client.getConnectionStatus());
  } catch (error) {
    // Graceful degradation: log error but don't block React initialization
    console.error("[Socket.IO] ❌ Failed to connect to office4ai workspace:", error);
    console.warn(
      "[Socket.IO] Continuing without Socket.IO connection. Some features may be limited."
    );
    setSocketClient(null);
  }
}

/**
 * Cleanup Socket.IO client
 */
async function cleanupSocketClient(): Promise<void> {
  const client = getSocketClient();
  if (client) {
    try {
      await client.disconnect();
      console.log("[Socket.IO] Disconnected gracefully");
    } catch (error) {
      console.error("[Socket.IO] Error during disconnect:", error);
    }
    setSocketClient(null);
  }
}

// Setup cleanup on window unload
window.addEventListener("beforeunload", () => {
  cleanupSocketClient();
});

/* Render application after Office initializes */
Office.onReady(async () => {
  // Tag document for auto-show task pane on next open
  try {
    Office.context.document.settings.set("Office.AutoShowTaskpaneWithDocument", true);
    Office.context.document.settings.saveAsync();
  } catch (e) {
    console.warn("[AutoShow] Failed to set auto-show tag:", e);
  }

  // Initialize Socket.IO client BEFORE React (non-blocking)
  // Use fire-and-forget pattern - don't await to avoid blocking UI
  initializeSocketClient().catch((error) => {
    console.error("[Socket.IO] Initialization failed:", error);
  });

  // Render React app immediately (don't wait for Socket.IO)
  root?.render(
    <FluentProvider theme={webLightTheme} style={{ height: "100%" }}>
      <SocketProvider>
        <App />
      </SocketProvider>
    </FluentProvider>
  );
});

// Webpack 热模块替换 (HMR) 配置 / Webpack Hot Module Replacement (HMR) configuration
if (module.hot) {
  module.hot.accept("./components/App", () => {
    // 动态导入更新后的组件 / Dynamically import updated component
    import("./components/App").then((module) => {
      const NextApp = module.default;
      root?.render(
        <FluentProvider theme={webLightTheme} style={{ height: "100%" }}>
          <NextApp />
        </FluentProvider>
      );
    });
  });
}
