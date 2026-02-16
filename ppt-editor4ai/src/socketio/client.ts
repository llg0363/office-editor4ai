/**
 * PPT Socket.IO Client
 *
 * Main Socket.IO client for PowerPoint Add-In.
 * Manages connection, handlers, and event reporting.
 *
 * @module socketio/client
 */

import { io, Socket } from "socket.io-client";
import {
  HandlerRegistry,
  RequestQueue,
  RequestPriority,
  TimeoutManager,
  DiagnosticLogger,
  EnhancedErrorHandler,
  generateClientId,
} from "@office4ai/shared/socketio";
import type {
  SocketIOConfig,
  ConnectionState,
  ConnectionStatus,
  RequestHandler,
  Logger,
  StatusChangeListener,
} from "@office4ai/shared/socketio";
import type { BaseRequest, BaseResponse } from "@office4ai/shared";
import { PptHandlers } from "./handlers";
import { mergePptConfig } from "./config";

/**
 * PPT Socket.IO Client
 */
export class PptSocketClient {
  private config: SocketIOConfig;
  public socket: Socket | null = null;
  private state: ConnectionState;
  private registry: HandlerRegistry;
  private logger?: Logger;
  private clientId: string;
  private documentUri: string | null = null;
  private reconnectTimer: NodeJS.Timeout | null = null;
  private statusListeners: Set<StatusChangeListener> = new Set();

  private requestQueue: RequestQueue;
  private timeoutManager: TimeoutManager;
  private diagnosticLogger: DiagnosticLogger;
  private errorHandler: EnhancedErrorHandler;

  constructor(config?: Partial<SocketIOConfig>, logger?: Logger) {
    this.config = mergePptConfig(config);
    this.logger = logger;
    this.clientId = this.config.clientId || generateClientId();

    // Initial state
    this.state = {
      status: "disconnected",
    };

    // Initialize handler registry
    this.registry = new HandlerRegistry(logger);

    // Initialize components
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
      logger
    );

    // Set lifecycle hooks
    this.requestQueue.onProcessingStarted = (requestId) => {
      this.diagnosticLogger.logProcessingStarted(requestId);
    };
    this.requestQueue.onProcessingCompleted = (requestId, success, error) => {
      this.diagnosticLogger.logCompleted(requestId, success, error);
    };

    // Register PPT handlers
    this.registerPptHandlers();

    this.log("info", `PptSocketClient initialized (clientId: ${this.clientId})`);
  }

  /**
   * Connect to Socket.IO server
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
      const socketUrl = `${this.config.serverUrl}${this.config.namespace}`;
      this.socket = io(socketUrl, {
        reconnection: this.config.autoReconnect,
        reconnectionAttempts: this.config.reconnectionAttempts,
        reconnectionDelay: this.config.reconnectionDelay,
        reconnectionDelayMax: this.config.reconnectionDelayMax,
        timeout: this.config.connectionTimeout,
        transports: ["websocket", "polling"],
        rejectUnauthorized: false,
        auth: {
          clientId: this.clientId,
          documentUri: this.documentUri || "unknown",
        },
      });

      // Must set waitForConnection listener before other listeners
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
   */
  registerHandler(event: string, handler: RequestHandler): void {
    this.registry.register(event, handler);

    if (this.socket && this.state.status === "connected") {
      this.socket.on(event, (data, callback) => {
        handler(data, callback);
      });
    }

    this.log("debug", `Registered handler for event: ${event}`);
  }

  /**
   * Report event to server (fire-and-forget)
   */
  reportEvent(eventData: Record<string, unknown>): void {
    if (!this.socket || this.state.status !== "connected") {
      this.log("warn", "Cannot report event: not connected");
      return;
    }

    const eventType = eventData.eventType as string;
    const eventName = `ppt:event:${eventType}`;

    this.log("debug", `Reporting event: ${eventName}`);

    this.socket.emit(eventName, eventData);
  }

  /**
   * Get connection state
   */
  getConnectionState(): ConnectionState {
    return { ...this.state };
  }

  /**
   * Get connection status
   */
  getConnectionStatus(): ConnectionStatus {
    return this.state.status;
  }

  /**
   * Check if connected
   */
  isConnected(): boolean {
    return this.state.status === "connected";
  }

  /**
   * Get client ID
   */
  getClientId(): string {
    return this.clientId;
  }

  /**
   * Get document URI
   */
  getDocumentUri(): string | null {
    return this.documentUri;
  }

  /**
   * Register a status change listener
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
   */
  offStatusChange(callback: StatusChangeListener): void {
    this.statusListeners.delete(callback);
  }

  /**
   * Get diagnostic information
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
   */
  exportCallRecords(): string {
    return this.diagnosticLogger.exportRecords();
  }

  // ==========================================================================
  // Private Methods
  // ==========================================================================

  /**
   * Register PPT event handlers
   */
  private registerPptHandlers(): void {
    const pptHandlers = new PptHandlers(this.logger);
    const handlers = pptHandlers.getHandlers();

    handlers.forEach((handler, event) => {
      this.registry.register(event, handler.handle.bind(handler), true);
    });

    this.log("debug", `Registered ${handlers.size} PPT handlers`);
  }

  /**
   * Get priority for an event
   */
  private getEventPriority(event: string): RequestPriority {
    // Modification operations (high priority)
    if (
      event.startsWith("ppt:insert") ||
      event.startsWith("ppt:update") ||
      event.startsWith("ppt:delete") ||
      event.startsWith("ppt:add") ||
      event.startsWith("ppt:move") ||
      event.startsWith("ppt:reorder")
    ) {
      return RequestPriority.HIGH;
    }

    // Content retrieval operations (medium priority)
    if (event.startsWith("ppt:get") || event.startsWith("ppt:goto")) {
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
        this.updateState("disconnected");
      } else {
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
      // Remove old listeners before registering new ones to prevent accumulation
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

            // 3. Execute handler
            try {
              await this.registry.handle(event, data, (response: BaseResponse) => {
                // Clear timeout
                this.timeoutManager.clearTimeout(requestId);

                // Log completion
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
              this.timeoutManager.clearTimeout(requestId);

              this.log("error", `Handler execution failed for ${requestId}:`, handlerError);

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
            this.log("error", `Unexpected error handling ${requestId}:`, error);

            this.timeoutManager.clearTimeout(requestId);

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
   */
  private waitForConnection(): Promise<void> {
    return new Promise((resolve, reject) => {
      if (!this.socket) {
        reject(new Error("Socket not initialized"));
        return;
      }

      this.log("info", "Waiting for connection and handshake confirmation...");

      const connectionTimeout = setTimeout(() => {
        this.log("error", "Connection timeout - no handshake confirmation from server");
        reject(new Error("Connection timeout"));
      }, this.config.connectionTimeout);

      const onConnectError = (error: Error) => {
        clearTimeout(connectionTimeout);
        this.log("error", "Socket.IO connection failed", error);
        reject(new Error(`Socket.IO connection error: ${error.message}`));
      };
      this.socket.once("connect_error", onConnectError);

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
   */
  private updateState(status: ConnectionStatus, error?: Error): void {
    this.state.status = status;
    this.state.lastError = error;

    this.log("debug", `State updated: ${status}`);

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
   */
  private log(
    level: "debug" | "info" | "warn" | "error",
    message: string,
    ...args: unknown[]
  ): void {
    if (!this.logger || !this.config.enableLogging) {
      return;
    }

    this.logger[level](`[PptSocketClient] ${message}`, ...args);
  }
}
