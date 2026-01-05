import * as React from "react";
import { createRoot } from "react-dom/client";
import App from "./components/App";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { WordSocketClient } from "../socketio/client";

/* global document, Office, HTMLElement, window */

// Webpack HMR 类型定义 / Webpack HMR type definitions
interface WebpackHotModule {
  hot?: {
    accept(path: string, callback: () => void): void;
  };
}

declare const module: WebpackHotModule;

const rootElement: HTMLElement | null = document.getElementById("container");
const root = rootElement ? createRoot(rootElement) : undefined;

// ============================================================================
// Socket.IO Client Initialization
// ============================================================================

/**
 * Simple logger for Socket.IO client
 */
const socketLogger = {
  debug: (...args: unknown[]) => console.log('[Socket.IO Debug]', ...args),
  info: (...args: unknown[]) => console.info('[Socket.IO Info]', ...args),
  warn: (...args: unknown[]) => console.warn('[Socket.IO Warn]', ...args),
  error: (...args: unknown[]) => console.error('[Socket.IO Error]', ...args),
};

/**
 * Global Socket.IO client instance
 * Export for access from other modules
 */
export let socketClient: WordSocketClient | null = null;

/**
 * Get document URI from Word API
 */
async function getDocumentUri(): Promise<string> {
  try {
    return await Word.run(async (context) => {
      const document = context.document;
      context.load(document, 'url');

      await context.sync();

      // Use document URL as URI
      // In production, you might want to use a more stable identifier
      return document.url || `word:${Date.now()}`;
    });
  } catch (error) {
    console.warn('[Socket.IO] Could not get document URI, using fallback:', error);
    return `word:${Date.now()}`;
  }
}

/**
 * Initialize Socket.IO client
 */
async function initializeSocketClient(): Promise<void> {
  try {
    // Get document URI first
    const documentUri = await getDocumentUri();
    console.log('[Socket.IO] Document URI:', documentUri);

    // Create Socket.IO client instance
    socketClient = new WordSocketClient(
      {
        enableLogging: process.env.NODE_ENV === 'development',
      },
      socketLogger
    );

    // Connect to server with document URI
    await socketClient.connect(documentUri);

    console.log('[Socket.IO] ✅ Connected successfully to office4ai workspace');
    console.log('[Socket.IO] Client ID:', socketClient.getClientId());
    console.log('[Socket.IO] Connection status:', socketClient.getConnectionStatus());
  } catch (error) {
    // Graceful degradation: log error but don't block React initialization
    console.error('[Socket.IO] ❌ Failed to connect to office4ai workspace:', error);
    console.warn('[Socket.IO] Continuing without Socket.IO connection. Some features may be limited.');
    socketClient = null;
  }
}

/**
 * Cleanup Socket.IO client
 */
async function cleanupSocketClient(): Promise<void> {
  if (socketClient) {
    try {
      await socketClient.disconnect();
      console.log('[Socket.IO] Disconnected gracefully');
    } catch (error) {
      console.error('[Socket.IO] Error during disconnect:', error);
    }
    socketClient = null;
  }
}

// Setup cleanup on window unload
window.addEventListener('beforeunload', () => {
  cleanupSocketClient();
});

/* Render application after Office initializes */
Office.onReady(async () => {
  // Initialize Socket.IO client BEFORE React (non-blocking)
  // Use fire-and-forget pattern - don't await to avoid blocking UI
  initializeSocketClient().catch((error) => {
    console.error('[Socket.IO] Initialization failed:', error);
  });

  // Render React app immediately (don't wait for Socket.IO)
  root?.render(
    <FluentProvider theme={webLightTheme}>
      <App />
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
        <FluentProvider theme={webLightTheme}>
          <NextApp />
        </FluentProvider>
      );
    });
  });
}
