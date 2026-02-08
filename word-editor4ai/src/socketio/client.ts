/**
 * Word Socket.IO Client
 *
 * Main Socket.IO client for Word Add-In.
 * Manages connection, handlers, and event reporting.
 *
 * @module socketio/client
 */

import { io, Socket } from "socket.io-client";
import type {
  SocketIOConfig,
  ConnectionState,
  ConnectionStatus,
  RequestHandler,
  Logger,
  StatusChangeListener,
} from "./types";
import { mergeConfig } from "./config";
import { HandlerRegistry } from "./handlers";
import { WordHandlers } from "./handlers";
import { generateClientId } from "./utils";
import { RequestQueue, RequestPriority } from "./queue";
import { TimeoutManager } from "./timeout";
import { DiagnosticLogger } from "./diagnostic";
import { EnhancedErrorHandler } from "./error";
import type { BaseRequest, BaseResponse } from "@office4ai/shared";

/**
 * Word Socket.IO Client
 */
export class WordSocketClient {
  private config: SocketIOConfig;
  public socket: Socket | null = null; // Changed to public for testing
  private state: ConnectionState;
  private registry: HandlerRegistry;
  private logger?: Logger;
  private clientId: string;
  private documentUri: string | null = null;
  private reconnectTimer: NodeJS.Timeout | null = null;
  private statusListeners: Set<StatusChangeListener> = new Set();

  // New components for request queue, timeout, diagnostic logging, and error handling
  private requestQueue: RequestQueue;
  private timeoutManager: TimeoutManager;
  private diagnosticLogger: DiagnosticLogger;
  private errorHandler: EnhancedErrorHandler;

  constructor(config?: Partial<SocketIOConfig>, logger?: Logger) {
    this.config = mergeConfig(config);
    this.logger = logger;
    this.clientId = this.config.clientId || generateClientId();

    // Initial state
    this.state = {
      status: "disconnected",
    };

    // Initialize handler registry
    this.registry = new HandlerRegistry(logger);

    // 🔴 Initialize new components
    this.diagnosticLogger = new DiagnosticLogger(this.config.diagnosticConfig, logger);
    this.timeoutManager = new TimeoutManager(logger);
    this.errorHandler = new EnhancedErrorHandler(logger, this.diagnosticLogger);
    this.requestQueue = new RequestQueue(
      {
        maxSize: this.config.queueConfig?.maxSize ?? 50,
        concurrency: this.config.queueConfig?.concurrency ?? 1,
        defaultTimeout: this.config.queueConfig?.defaultTimeout ?? 30000,
        queueFullStrategy: this.config.queueConfig?.queueFullStrategy ?? "reject",
      },
      logger,
      {
        onProcessingStarted: (request) => {
          this.diagnosticLogger.logProcessingStarted(request.id);
        },
        onProcessingCompleted: (requestId, success, error) => {
          this.diagnosticLogger.logCompleted(requestId, success, error);
        },
      }
    );

    // Register Word handlers
    this.registerWordHandlers();

    this.log("info", `WordSocketClient initialized (clientId: ${this.clientId})`);
  }

  /**
   * Connect to Socket.IO server
   *
   * @param documentUri - Document URI for handshake
   * @returns Promise that resolves when connected
   */
  async connect(documentUri?: string): Promise<void> {
    if (this.state.status === "connected" || this.state.status === "connecting") {
      this.log("warn", "Already connected or connecting");
      return;
    }

    this.documentUri = documentUri || null;

    this.log("info", `Connecting to ${this.config.serverUrl}${this.config.namespace}...`);

    this.updateState("connecting");

    try {
      // Create Socket.IO client
      // 通过auth参数传递握手数据，服务端在on_connect时可以获取
      // Pass handshake data via auth parameter, server can access it in on_connect
      const socketUrl = `${this.config.serverUrl}${this.config.namespace}`;
      this.socket = io(socketUrl, {
        reconnection: this.config.autoReconnect,
        reconnectionAttempts: this.config.reconnectionAttempts,
        reconnectionDelay: this.config.reconnectionDelay,
        reconnectionDelayMax: this.config.reconnectionDelayMax,
        timeout: this.config.connectionTimeout,
        // HTTPS options for development (self-signed certificates)
        transports: ["websocket", "polling"],
        rejectUnauthorized: false,
        // 握手数据：clientId和documentUri
        // Handshake data: clientId and documentUri
        auth: {
          clientId: this.clientId,
          documentUri: this.documentUri || "unknown",
        },
      });

      // Wait for connection (must be called before setupSocketListeners to catch connection:established)
      // 必须先设置waitForConnection的监听器，再设置其他监听器，否则会错过connection:established事件
      const connectionPromise = this.waitForConnection();

      // Setup event listeners
      this.setupSocketListeners();

      // Wait for connection to complete
      await connectionPromise;

      this.log("info", "Connected successfully");
    } catch (error) {
      this.log("error", "Connection failed", error);
      this.updateState("failed", error as Error);
      throw error;
    }
  }

  /**
   * Disconnect from server
   */
  async disconnect(): Promise<void> {
    this.log("info", "Disconnecting...");

    if (this.reconnectTimer) {
      clearTimeout(this.reconnectTimer);
      this.reconnectTimer = null;
    }

    if (this.socket) {
      this.socket.disconnect();
      this.socket = null;
    }

    this.updateState("disconnected");
  }

  /**
   * Register a handler for an event
   *
   * @param event - Event name
   * @param handler - Handler function
   */
  registerHandler(event: string, handler: RequestHandler): void {
    this.registry.register(event, handler);

    // Listen for event if socket is connected
    if (this.socket && this.state.status === "connected") {
      this.socket.on(event, (data, callback) => {
        handler(data, callback);
      });
    }

    this.log("debug", `Registered handler for event: ${event}`);
  }

  /**
   * Report event to server (fire-and-forget)
   *
   * @param eventData - Event data to emit
   */
  reportEvent(eventData: Record<string, unknown>): void {
    if (!this.socket || this.state.status !== "connected") {
      this.log("warn", "Cannot report event: not connected");
      return;
    }

    const eventType = eventData.eventType as string;
    const eventName = `word:event:${eventType}`;

    this.log("debug", `Reporting event: ${eventName}`);

    this.socket.emit(eventName, eventData);
  }

  /**
   * Get connection state
   *
   * @returns Current connection state
   */
  getConnectionState(): ConnectionState {
    return { ...this.state };
  }

  /**
   * Get connection status
   *
   * @returns Current connection status
   */
  getConnectionStatus(): ConnectionStatus {
    return this.state.status;
  }

  /**
   * Check if connected
   *
   * @returns True if connected
   */
  isConnected(): boolean {
    return this.state.status === "connected";
  }

  /**
   * Get client ID
   *
   * @returns Client ID
   */
  getClientId(): string {
    return this.clientId;
  }

  /**
   * Get document URI
   *
   * @returns Document URI or null
   */
  getDocumentUri(): string | null {
    return this.documentUri;
  }

  /**
   * Register a status change listener
   *
   * @param callback - Callback function to be called on status changes
   * @returns Unsubscribe function
   */
  onStatusChange(callback: StatusChangeListener): () => void {
    this.statusListeners.add(callback);

    // Immediately call with current state
    callback(this.getConnectionState());

    // Return unsubscribe function
    return () => {
      this.statusListeners.delete(callback);
    };
  }

  /**
   * Remove a status change listener
   *
   * @param callback - Callback function to remove
   */
  offStatusChange(callback: StatusChangeListener): void {
    this.statusListeners.delete(callback);
  }

  /**
   * Get diagnostic information (for debugging)
   *
   * @returns Diagnostic information including queue status, metrics, and recent lifecycles
   */
  getDiagnostics() {
    return {
      queueStatus: this.requestQueue.getStatus(),
      performanceMetrics: this.diagnosticLogger.getMetrics(),
      recentLifecycles: this.diagnosticLogger.getRecentLifecycles(10),
      report: this.diagnosticLogger.generateReport(),
    };
  }

  /**
   * Get all lifecycle records (for call records page)
   *
   * @returns All lifecycle history records
   */
  getAllLifecycles() {
    return this.diagnosticLogger.getRecentLifecycles();
  }

  /**
   * Clear all diagnostic/call record data
   */
  clearCallRecords(): void {
    this.diagnosticLogger.clear();
  }

  /**
   * Export all call records as JSON string
   *
   * @returns JSON string of all records
   */
  exportCallRecords(): string {
    return this.diagnosticLogger.exportRecords();
  }

  // ==========================================================================
  // Private Methods
  // ==========================================================================

  /**
   * Register Word event handlers
   */
  private registerWordHandlers(): void {
    const wordHandlers = new WordHandlers(this.logger);
    const handlers = wordHandlers.getHandlers();

    handlers.forEach((handler, event) => {
      this.registry.register(event, handler.handle.bind(handler), true);
    });

    this.log("debug", `Registered ${handlers.size} Word handlers`);
  }

  /**
   * Get priority for an event
   *
   * @param event - Event name
   * @returns Request priority
   */
  private getEventPriority(event: string): RequestPriority {
    // User interaction operations (high priority)
    if (
      event.startsWith("word:insert") ||
      event.startsWith("word:replace") ||
      event.startsWith("word:delete")
    ) {
      return RequestPriority.HIGH;
    }

    // Content retrieval operations (medium priority)
    if (event.startsWith("word:get")) {
      return RequestPriority.MEDIUM;
    }

    // Background tasks (low priority)
    return RequestPriority.LOW;
  }

  /**
   * Setup Socket.IO event listeners
   */
  private setupSocketListeners(): void {
    if (!this.socket) {
      return;
    }

    // Connection established
    this.socket.on("connect", () => {
      this.log("info", `Socket connected (socketId: ${this.socket!.id})`);
      this.state.socketId = this.socket!.id;
    });

    // Connection confirmation from server
    this.socket.on(
      "connection:established",
      (data: { sessionId: string; status: string; serverTime: number }) => {
        this.log("info", `Connection established (sessionId: ${data.sessionId})`);
        this.state.sessionId = data.sessionId;
        this.state.connectedAt = Date.now();
        this.state.lastError = undefined;
        this.state.reconnectAttempts = 0;

        // Register event handlers
        this.registerEventHandlers();

        // Report connection status
        this.reportConnectionStatus("connected");

        this.updateState("connected");
      }
    );

    // Disconnected
    this.socket.on("disconnect", (reason) => {
      this.log("warn", `Disconnected: ${reason}`);

      if (reason === "io server disconnect") {
        // Server initiated disconnect, don't auto reconnect
        this.updateState("disconnected");
      } else {
        // Will attempt to reconnect
        this.updateState("reconnecting");
      }
    });

    // Connection error
    this.socket.on("connect_error", (error) => {
      this.log("error", "Connection error", error);
      this.updateState("failed", error);
    });

    // Reconnection attempt
    this.socket.on("reconnect_attempt", (attemptNumber) => {
      this.log("info", `Reconnection attempt ${attemptNumber}...`);
      this.state.reconnectAttempts = attemptNumber;
      this.updateState("reconnecting");
    });

    // Reconnected
    this.socket.on("reconnect", (attemptNumber) => {
      this.log("info", `Reconnected after ${attemptNumber} attempts`);
      this.state.lastError = undefined;
      this.state.reconnectAttempts = 0;
      this.reportConnectionStatus("connected");
      this.updateState("connected");
    });

    // Reconnection failed
    this.socket.on("reconnect_failed", () => {
      this.log("error", "Reconnection failed");
      this.updateState("failed");
    });
  }

  /**
   * Register event handlers with socket
   */
  private registerEventHandlers(): void {
    if (!this.socket) {
      return;
    }

    const events = this.registry.getEvents();

    this.log("debug", `Registering ${events.length} event handlers...`);

    events.forEach((event) => {
      // 🔴 Critical: Remove old listeners before registering new ones to prevent accumulation
      // This prevents duplicate handlers from being registered on reconnect
      this.socket!.off(event);

      this.socket!.on(
        event,
        async (data: BaseRequest, callback: (response: BaseResponse) => void) => {
          const requestId = data.requestId;

          try {
            // 1. Log event received
            this.diagnosticLogger.logEventReceived(requestId, event, data);

            // 2. Set timeout
            const timeout = this.config.requestTimeout;
            this.timeoutManager.setTimeout(requestId, event, timeout, callback);

            // 3. Execute handler (with try-catch to ensure callback is always called)
            try {
              await this.registry.handle(event, data, (response: BaseResponse) => {
                // Clear timeout
                this.timeoutManager.clearTimeout(requestId);

                // Log completion (with response payload)
                const success = response.success;
                this.diagnosticLogger.logCompleted(
                  requestId,
                  success,
                  success ? undefined : new Error(response.error?.message ?? "Unknown error"),
                  response
                );

                // Call original callback
                callback(response);
              });
            } catch (handlerError) {
              // Handler threw an error
              this.timeoutManager.clearTimeout(requestId);

              this.log("error", `Handler execution failed for ${requestId}:`, handlerError);

              // Handle error with enhanced error handler
              this.errorHandler.handleError(
                {
                  requestId,
                  event,
                  error: handlerError,
                  stack: handlerError instanceof Error ? handlerError.stack : undefined,
                },
                callback
              );
            }
          } catch (error) {
            // 🔴 Outer error (e.g., logging failed)
            this.log("error", `Unexpected error handling ${requestId}:`, error);

            // Clear timeout if set
            this.timeoutManager.clearTimeout(requestId);

            // Handle error with enhanced error handler
            this.errorHandler.handleError(
              {
                requestId,
                event,
                error,
                stack: error instanceof Error ? error.stack : undefined,
              },
              callback
            );
          }
        }
      );
    });

    this.log("debug", "Event handlers registered");
  }

  /**
   * Wait for connection to be established
   * 等待Socket.IO连接和服务端握手确认
   * Wait for Socket.IO connection and server handshake confirmation
   *
   * @returns Promise that resolves when connected and handshake confirmed
   */
  private waitForConnection(): Promise<void> {
    return new Promise((resolve, reject) => {
      if (!this.socket) {
        reject(new Error("Socket not initialized"));
        return;
      }

      this.log("info", "Waiting for connection and handshake confirmation...");

      // 设置超时
      // Set timeout for entire connection process
      const connectionTimeout = setTimeout(() => {
        this.log("error", "Connection timeout - no handshake confirmation from server");
        reject(new Error("Connection timeout"));
      }, this.config.connectionTimeout);

      // 监听连接错误
      // Listen for connection error
      const onConnectError = (error: Error) => {
        clearTimeout(connectionTimeout);
        this.log("error", "Socket.IO connection failed", error);
        reject(new Error(`Socket.IO connection error: ${error.message}`));
      };
      this.socket.once("connect_error", onConnectError);

      // 监听服务端握手确认（这是连接成功的最终标志）
      // Listen for server handshake confirmation (this is the final success signal)
      // 注意：必须在connect事件之前设置监听器，因为服务端可能在on_connect中立即发送
      // Note: Must set listener before connect event, as server may send immediately in on_connect
      this.socket.once("connection:established", (data: unknown) => {
        clearTimeout(connectionTimeout);
        this.socket?.off("connect_error", onConnectError);

        const response = data as {
          sessionId?: string;
          status?: string;
          serverTime?: number;
        };

        this.log("info", "Handshake confirmed", {
          sessionId: response.sessionId,
          status: response.status,
          serverTime: response.serverTime,
        });

        resolve();
      });

      // 监听握手错误
      // Listen for handshake error
      this.socket.once("connection:error", (error: unknown) => {
        clearTimeout(connectionTimeout);
        this.socket?.off("connect_error", onConnectError);
        this.log("error", "Server rejected handshake:", error);
        reject(new Error(`Server rejected handshake: ${JSON.stringify(error)}`));
      });
    });
  }

  /**
   * Report connection status to server
   *
   * @param status - Connection status
   */
  private reportConnectionStatus(status: "connected" | "disconnected" | "reconnecting"): void {
    if (!this.socket || !this.documentUri) {
      return;
    }

    this.socket.emit("common:event:connectionStatus", {
      eventType: "connectionStatus",
      clientId: this.clientId,
      documentUri: this.documentUri,
      status,
      timestamp: Date.now(),
    });
  }

  /**
   * Update connection state
   *
   * @param status - New status
   * @param error - Optional error
   */
  private updateState(status: ConnectionStatus, error?: Error): void {
    this.state.status = status;
    this.state.lastError = error;

    this.log("debug", `State updated: ${status}`);

    // Notify all listeners
    this.notifyStatusChange();
  }

  /**
   * Notify all status change listeners
   */
  private notifyStatusChange(): void {
    const stateSnapshot = this.getConnectionState();

    this.statusListeners.forEach((listener) => {
      try {
        listener(stateSnapshot);
      } catch (error) {
        this.log("error", "Status listener error:", error);
      }
    });
  }

  /**
   * Log message
   *
   * @param level - Log level
   * @param message - Message
   * @param args - Additional arguments
   */
  private log(
    level: "debug" | "info" | "warn" | "error",
    message: string,
    ...args: unknown[]
  ): void {
    if (!this.logger || !this.config.enableLogging) {
      return;
    }

    this.logger[level](`[WordSocketClient] ${message}`, ...args);
  }
}
