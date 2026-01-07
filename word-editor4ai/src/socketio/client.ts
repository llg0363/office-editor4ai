/**
 * Word Socket.IO Client
 *
 * Main Socket.IO client for Word Add-In.
 * Manages connection, handlers, and event reporting.
 *
 * @module socketio/client
 */

import { io, Socket } from 'socket.io-client';
import type {
  SocketIOConfig,
  ConnectionState,
  ConnectionStatus,
  RequestHandler,
  Logger,
  HandlerRegistration,
} from './types';
import {
  mergeConfig,
  type SocketIOConfig as SocketIOConfigType,
} from './config';
import { HandlerRegistry } from './handlers';
import { WordHandlers } from './handlers';
import { generateClientId } from './utils';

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

  constructor(config?: Partial<SocketIOConfig>, logger?: Logger) {
    this.config = mergeConfig(config);
    this.logger = logger;
    this.clientId = this.config.clientId || generateClientId();

    // Initial state
    this.state = {
      status: 'disconnected',
    };

    // Initialize handler registry
    this.registry = new HandlerRegistry(logger);

    // Register Word handlers
    this.registerWordHandlers();

    this.log('info', `WordSocketClient initialized (clientId: ${this.clientId})`);
  }

  /**
   * Connect to Socket.IO server
   *
   * @param documentUri - Document URI for handshake
   * @returns Promise that resolves when connected
   */
  async connect(documentUri?: string): Promise<void> {
    if (this.state.status === 'connected' || this.state.status === 'connecting') {
      this.log('warn', 'Already connected or connecting');
      return;
    }

    this.documentUri = documentUri || null;

    this.log('info', `Connecting to ${this.config.serverUrl}${this.config.namespace}...`);

    this.updateState('connecting');

    try {
      // Create Socket.IO client
      const socketUrl = `${this.config.serverUrl}${this.config.namespace}`;
      this.socket = io(socketUrl, {
        reconnection: this.config.autoReconnect,
        reconnectionAttempts: this.config.reconnectionAttempts,
        reconnectionDelay: this.config.reconnectionDelay,
        reconnectionDelayMax: this.config.reconnectionDelayMax,
        timeout: this.config.connectionTimeout,
        // HTTPS options for development (self-signed certificates)
        transports: ['websocket', 'polling'],
        rejectUnauthorized: false,
      });

      // Setup event listeners
      this.setupSocketListeners();

      // Wait for connection
      await this.waitForConnection();

      this.log('info', 'Connected successfully');
    } catch (error) {
      this.log('error', 'Connection failed', error);
      this.updateState('failed', error as Error);
      throw error;
    }
  }

  /**
   * Disconnect from server
   */
  async disconnect(): Promise<void> {
    this.log('info', 'Disconnecting...');

    if (this.reconnectTimer) {
      clearTimeout(this.reconnectTimer);
      this.reconnectTimer = null;
    }

    if (this.socket) {
      this.socket.disconnect();
      this.socket = null;
    }

    this.updateState('disconnected');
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
    if (this.socket && this.state.status === 'connected') {
      this.socket.on(event, (data, callback) => {
        handler(data, callback);
      });
    }

    this.log('debug', `Registered handler for event: ${event}`);
  }

  /**
   * Report event to server (fire-and-forget)
   *
   * @param eventData - Event data to emit
   */
  reportEvent(eventData: Record<string, unknown>): void {
    if (!this.socket || this.state.status !== 'connected') {
      this.log('warn', 'Cannot report event: not connected');
      return;
    }

    const eventType = eventData.eventType as string;
    const eventName = `word:event:${eventType}`;

    this.log('debug', `Reporting event: ${eventName}`);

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
    return this.state.status === 'connected';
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

    this.log('debug', `Registered ${handlers.size} Word handlers`);
  }

  /**
   * Setup Socket.IO event listeners
   */
  private setupSocketListeners(): void {
    if (!this.socket) {
      return;
    }

    // Connection established
    this.socket.on('connect', () => {
      this.log('info', `Socket connected (socketId: ${this.socket!.id})`);
      this.state.socketId = this.socket!.id;
    });

    // Connection confirmation from server
    this.socket.on('connection:established', (data: { sessionId: string; status: string; serverTime: number }) => {
      this.log('info', `Connection established (sessionId: ${data.sessionId})`);
      this.state.sessionId = data.sessionId;
      this.state.connectedAt = Date.now();
      this.state.lastError = undefined;
      this.state.reconnectAttempts = 0;

      // Register event handlers
      this.registerEventHandlers();

      // Report connection status
      this.reportConnectionStatus('connected');

      this.updateState('connected');
    });

    // Disconnected
    this.socket.on('disconnect', (reason) => {
      this.log('warn', `Disconnected: ${reason}`);

      if (reason === 'io server disconnect') {
        // Server initiated disconnect, don't auto reconnect
        this.updateState('disconnected');
      } else {
        // Will attempt to reconnect
        this.updateState('reconnecting');
      }
    });

    // Connection error
    this.socket.on('connect_error', (error) => {
      this.log('error', 'Connection error', error);
      this.updateState('failed', error);
    });

    // Reconnection attempt
    this.socket.on('reconnect_attempt', (attemptNumber) => {
      this.log('info', `Reconnection attempt ${attemptNumber}...`);
      this.state.reconnectAttempts = attemptNumber;
      this.updateState('reconnecting');
    });

    // Reconnected
    this.socket.on('reconnect', (attemptNumber) => {
      this.log('info', `Reconnected after ${attemptNumber} attempts`);
      this.state.lastError = undefined;
      this.state.reconnectAttempts = 0;
      this.reportConnectionStatus('connected');
      this.updateState('connected');
    });

    // Reconnection failed
    this.socket.on('reconnect_failed', () => {
      this.log('error', 'Reconnection failed');
      this.updateState('failed');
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

    this.log('debug', `Registering ${events.length} event handlers...`);

    events.forEach((event) => {
      this.socket!.on(event, async (data, callback) => {
        try {
          await this.registry.handle(event, data, callback);
        } catch (error) {
          this.log('error', `Handler failed for event: ${event}`, error);
        }
      });
    });

    this.log('debug', 'Event handlers registered');
  }

  /**
   * Wait for connection to be established
   *
   * @returns Promise that resolves when connected
   */
  private waitForConnection(): Promise<void> {
    return new Promise((resolve, reject) => {
      if (!this.socket) {
        reject(new Error('Socket not initialized'));
        return;
      }

      this.log('info', '[Phase 1] Waiting for Socket.IO connection...');

      // Phase 1: Wait for Socket.IO 'connect' event
      // This ensures the underlying WebSocket/HTTP connection is established
      const connectTimeout = setTimeout(() => {
        reject(new Error('Socket.IO connection timeout'));
      }, this.config.connectionTimeout);

      this.socket.once('connect', () => {
        clearTimeout(connectTimeout);

        const socketId = this.socket!.id;
        this.log('info', `[Phase 1] Socket.IO connected (socketId: ${socketId})`);

        // Phase 2: Send handshake and wait for confirmation
        this.performHandshake()
          .then(() => {
            this.log('info', '[Phase 2] Handshake completed successfully');
            resolve();
          })
          .catch((error) => {
            this.log('error', '[Phase 2] Handshake failed', error);
            reject(error);
          });
      });

      this.socket.once('connect_error', (error) => {
        clearTimeout(connectTimeout);
        this.log('error', '[Phase 1] Socket.IO connection failed', error);
        reject(new Error(`Socket.IO connection error: ${error.message}`));
      });
    });
  }

  /**
   * Perform application-level handshake
   *
   * @returns Promise that resolves when handshake is confirmed
   */
  private performHandshake(): Promise<void> {
    return new Promise((resolve, reject) => {
      if (!this.socket) {
        reject(new Error('Socket not initialized'));
        return;
      }

      const handshakeData = {
        clientId: this.clientId,
        documentUri: this.documentUri || 'unknown',
      };

      this.log('info', '[Phase 2] Sending handshake...', {
        clientId: this.clientId,
        documentUri: this.documentUri || 'unknown',
        socketId: this.socket.id,
      });

      this.log('debug', '[Phase 2] Handshake data:', JSON.stringify(handshakeData, null, 2));

      // Set timeout for handshake confirmation
      const handshakeTimeout = setTimeout(() => {
        this.log('error', '[Phase 2] Handshake timeout - no response from server');
        reject(new Error('Handshake confirmation timeout'));
      }, this.config.connectionTimeout);

      // Listen for handshake confirmation
      this.socket.once('connection:established', (data: unknown) => {
        clearTimeout(handshakeTimeout);

        this.log('info', '[Phase 2] Handshake confirmation received');
        this.log('debug', '[Phase 2] Confirmation data:', JSON.stringify(data, null, 2));

        const response = data as {
          sessionId?: string;
          status?: string;
          serverTime?: number;
        };

        this.log('info', '[Phase 2] Handshake confirmed', {
          sessionId: response.sessionId,
          status: response.status,
          serverTime: response.serverTime,
          clientTime: Date.now(),
        });

        resolve();
      });

      // Listen for handshake error (if server sends error event)
      this.socket.once('connection:error', (error: unknown) => {
        clearTimeout(handshakeTimeout);
        this.log('error', '[Phase 2] Server rejected handshake:', error);
        reject(new Error(`Server rejected handshake: ${JSON.stringify(error)}`));
      });

      // Send handshake
      this.log('debug', `[Phase 2] Emitting 'handshake' event to namespace '${this.config.namespace}'`);
      this.socket.emit('handshake', handshakeData);

      this.log('debug', '[Phase 2] Handshake emitted, waiting for response...');
    });
  }

  /**
   * Report connection status to server
   *
   * @param status - Connection status
   */
  private reportConnectionStatus(status: 'connected' | 'disconnected' | 'reconnecting'): void {
    if (!this.socket || !this.documentUri) {
      return;
    }

    this.socket.emit('common:event:connectionStatus', {
      eventType: 'connectionStatus',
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

    this.log('debug', `State updated: ${status}`);
  }

  /**
   * Log message
   *
   * @param level - Log level
   * @param message - Message
   * @param args - Additional arguments
   */
  private log(
    level: 'debug' | 'info' | 'warn' | 'error',
    message: string,
    ...args: unknown[]
  ): void {
    if (!this.logger || !this.config.enableLogging) {
      return;
    }

    this.logger[level](`[WordSocketClient] ${message}`, ...args);
  }
}
