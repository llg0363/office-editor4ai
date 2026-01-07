import * as React from "react";
import { createRoot } from "react-dom/client";
import App from "./components/App";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { WordSocketClient } from "../socketio/client";
import { socketLogger, setSocketClient, getSocketClient } from "./socket-instance";
import { SocketProvider } from "./SocketContext";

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

/**
 * Get document URI from Word API
 */
async function getDocumentUri(): Promise<string> {
  try {
    let documentUri: string = '';

    await Word.run(async (context) => {
      const document = context.document;
      // Note: Word.js Document doesn't have a 'url' property in the type definition
      // We'll use a generated URI based on timestamp and a random ID
      documentUri = `word:doc-${Date.now()}-${Math.random().toString(36).substring(7)}`;
      // CRITICAL: Must sync context to complete Word.run() properly
      await context.sync();
    });

    return documentUri;
  } catch (error) {
    console.warn('[Socket.IO] Could not get document URI, using fallback:', error);
    return `word:doc-${Date.now()}`;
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

    // Create Socket.IO client instance (static import - no dynamic import needed!)
    const client = new WordSocketClient(
      {
        enableLogging: typeof process !== 'undefined' && process.env.NODE_ENV === 'development',
      },
      socketLogger
    );

    // Connect to server with document URI
    await client.connect(documentUri);

    // Store in shared instance
    setSocketClient(client);

    console.log('[Socket.IO] ✅ Connected successfully to office4ai workspace');
    console.log('[Socket.IO] Client ID:', client.getClientId());
    console.log('[Socket.IO] Connection status:', client.getConnectionStatus());
  } catch (error) {
    // Graceful degradation: log error but don't block React initialization
    console.error('[Socket.IO] ❌ Failed to connect to office4ai workspace:', error);
    console.warn('[Socket.IO] Continuing without Socket.IO connection. Some features may be limited.');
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
      console.log('[Socket.IO] Disconnected gracefully');
    } catch (error) {
      console.error('[Socket.IO] Error during disconnect:', error);
    }
    setSocketClient(null);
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
        <FluentProvider theme={webLightTheme}>
          <NextApp />
        </FluentProvider>
      );
    });
  });
}
