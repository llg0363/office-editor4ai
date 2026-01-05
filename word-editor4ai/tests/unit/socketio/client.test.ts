/**
 * WordSocketClient unit tests
 *
 * 测试 WordSocketClient 的核心功能。
 */

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { io, Socket } from 'socket.io-client';
import { WordSocketClient } from '@/socketio/client';

// Mock socket.io-client
let mockSocketInstance: any = null;
const mockSocketCallbacks = new Map<string, Function[]>();
const mockOnceCallbacks = new Map<string, Function>();

vi.mock('socket.io-client', () => ({
  io: vi.fn(() => {
    const mockSocket: any = {
      connected: false,
      id: 'mock-socket-id',

      connect: vi.fn(function(this: any) {
        this.connected = true;
        // Trigger connect event
        const callbacks = mockSocketCallbacks.get('connect') || [];
        callbacks.forEach(cb => cb());
        return this;
      }),

      disconnect: vi.fn(function(this: any) {
        this.connected = false;
        // Trigger disconnect event
        const callbacks = mockSocketCallbacks.get('disconnect') || [];
        callbacks.forEach(cb => cb('io client disconnect'));
        return this;
      }),

      on: vi.fn(function(this: any, event: string, callback: Function) {
        if (!mockSocketCallbacks.has(event)) {
          mockSocketCallbacks.set(event, []);
        }
        mockSocketCallbacks.get(event)!.push(callback);
        return this;
      }),

      once: vi.fn(function(this: any, event: string, callback: Function) {
        mockOnceCallbacks.set(event, callback);
        return this;
      }),

      emit: vi.fn(function(this: any, event: string, data: any) {
        // Store emit calls for testing
        if (!this._emits) {
          this._emits = [];
        }
        this._emits.push({ event, data });
        return this;
      }),

      removeAllListeners: vi.fn(),
    };

    mockSocketInstance = mockSocket;
    return mockSocket as Socket;
  }),
}));

describe('WordSocketClient', () => {
  let client: WordSocketClient;

  // Helper function to trigger connection:established event
  const triggerConnectionEstablished = (data = { sessionId: 'test-session', status: 'connected', serverTime: Date.now() }) => {
    // Trigger the 'once' callback (from waitForConnection)
    const onceCallback = mockOnceCallbacks.get('connection:established');
    if (onceCallback) {
      onceCallback(data);
    }

    // Trigger the 'on' callback (from setupSocketListeners) - this updates state
    const onCallbacks = mockSocketCallbacks.get('connection:established') || [];
    onCallbacks.forEach(cb => cb(data));
  };

  // Helper to complete connection
  const completeConnection = async (documentUri = 'file:///test.docx') => {
    const connectPromise = client.connect(documentUri);
    setTimeout(() => triggerConnectionEstablished(), 10);
    await connectPromise;
  };

  beforeEach(() => {
    mockSocketCallbacks.clear();
    mockOnceCallbacks.clear();
    mockSocketInstance = null; // Reset socket instance
    client = new WordSocketClient();
  });

  afterEach(() => {
    vi.clearAllMocks();
  });

  describe('initialization', () => {
    it('should create client with default config', () => {
      expect(client).toBeDefined();
      expect(client.isConnected()).toBe(false);
      expect(client.getConnectionStatus()).toBe('disconnected');
    });

    it('should create client with custom config', () => {
      const customClient = new WordSocketClient({
        serverUrl: 'http://localhost:4000',
        namespace: '/word',
      });

      expect(customClient).toBeDefined();
      expect(customClient.isConnected()).toBe(false);
    });

    it('should have unique client IDs', () => {
      const client1 = new WordSocketClient();
      const client2 = new WordSocketClient();

      expect(client1.getClientId()).toBeDefined();
      expect(client2.getClientId()).toBeDefined();
      expect(client1.getClientId()).not.toBe(client2.getClientId());
    });

    it('should return connection state', () => {
      const state = client.getConnectionState();

      expect(state).toEqual({
        status: 'disconnected',
      });
    });
  });

  describe('connect', () => {
    it('should connect to server and emit handshake', async () => {
      const documentUri = 'file:///tmp/test.docx';

      // Start connection
      const connectPromise = client.connect(documentUri).then(() => {
        // After connection established, trigger the event
        const callbacks = mockSocketCallbacks.get('connection:established') || [];
        callbacks.forEach(cb => {
          cb({ sessionId: 'test-session', status: 'connected', serverTime: Date.now() });
        });
      });

      // Get socket instance
      const socket = mockSocketInstance;

      // Wait for handshake to be sent, then trigger connection:established
      setTimeout(() => {
        // First trigger the handshake callback to complete connection
        const onceCallback = mockOnceCallbacks.get('connection:established');
        if (onceCallback) {
          onceCallback({ sessionId: 'test-session', status: 'connected', serverTime: Date.now() });
        }
      }, 10);

      await connectPromise;

      expect(io).toHaveBeenCalledWith('http://127.0.0.1:3000/word', expect.any(Object));
      expect(socket._emits).toEqual(
        expect.arrayContaining([
          expect.objectContaining({
            event: 'handshake',
            data: expect.objectContaining({
              clientId: client.getClientId(),
              documentUri,
            }),
          }),
        ])
      );
    });

    it('should update connection state after successful connection', async () => {
      const connectPromise = client.connect('file:///test.docx');

      // Simulate connection established - need to trigger both 'once' and 'on' callbacks
      setTimeout(() => {
        const data = { sessionId: 'test-session', status: 'connected', serverTime: Date.now() };

        // Trigger the 'once' callback (from waitForConnection)
        const onceCallback = mockOnceCallbacks.get('connection:established');
        if (onceCallback) {
          onceCallback(data);
        }

        // Trigger the 'on' callback (from setupSocketListeners) - this updates state
        const onCallbacks = mockSocketCallbacks.get('connection:established') || [];
        onCallbacks.forEach(cb => cb(data));
      }, 10);

      await connectPromise;

      expect(client.isConnected()).toBe(true);
      expect(client.getConnectionStatus()).toBe('connected');
    });

    it('should handle connection timeout', async () => {
      vi.useFakeTimers();

      const connectPromise = client.connect('file:///test.docx');

      // Fast forward past timeout
      vi.advanceTimersByTime(30000);

      await expect(connectPromise).rejects.toThrow('Connection timeout');

      vi.useRealTimers();
    });

    it('should not connect if already connected', async () => {
      // First connection
      await completeConnection();

      // Try to connect again
      await client.connect('file:///test.docx');

      // Should not call io() again
      expect(io).toHaveBeenCalledTimes(1);
    });
  });

  describe('disconnect', () => {
    it('should disconnect from server', async () => {
      // Connect first
      await completeConnection();

      // Then disconnect
      await client.disconnect();

      const socket = mockSocketInstance;
      expect(socket.disconnect).toHaveBeenCalled();
      expect(client.isConnected()).toBe(false);
    });

    it('should update state after disconnect', async () => {
      // Connect
      await completeConnection();

      expect(client.isConnected()).toBe(true);

      // Disconnect
      await client.disconnect();

      expect(client.isConnected()).toBe(false);
      expect(client.getConnectionStatus()).toBe('disconnected');
    });
  });

  describe('getConnectionState', () => {
    it('should return initial disconnected state', () => {
      const state = client.getConnectionState();

      expect(state.status).toBe('disconnected');
    });

    it('should return connecting state while connecting', async () => {
      // Don't await, just start connection
      const connectPromise = client.connect('file:///test.docx');

      // Immediately check state (should be connecting)
      expect(client.getConnectionStatus()).toBe('connecting');

      // Complete connection
      setTimeout(() => triggerConnectionEstablished(), 10);

      await connectPromise;
    });

    it('should return connected state after connection', async () => {
      await completeConnection();

      expect(client.getConnectionStatus()).toBe('connected');
    });
  });

  describe('reportEvent', () => {
    it('should emit event when connected', async () => {
      // Connect
      await completeConnection();

      // Clear previous emits (handshake)
      const socket = mockSocketInstance;
      socket._emits = [];

      // Report event
      client.reportEvent({
        eventType: 'selectionChanged',
        clientId: client.getClientId(),
        documentUri: 'file:///test.docx',
        data: { text: 'Selected', length: 8 },
        timestamp: Date.now(),
      });

      expect(socket._emits).toEqual(
        expect.arrayContaining([
          expect.objectContaining({
            event: 'word:event:selectionChanged',
            data: expect.objectContaining({
              eventType: 'selectionChanged',
            }),
          }),
        ])
      );
    });

    it('should not emit event when not connected', () => {
      // Try to report event without connecting
      client.reportEvent({
        eventType: 'selectionChanged',
        clientId: client.getClientId(),
        documentUri: 'file:///test.docx',
        data: { text: 'Selected', length: 8 },
        timestamp: Date.now(),
      });

      // Should not have socket instance (not connected)
      expect(mockSocketInstance).toBeNull();
    });
  });

  describe('getClientId', () => {
    it('should return client ID', () => {
      const clientId = client.getClientId();

      expect(clientId).toBeDefined();
      expect(typeof clientId).toBe('string');
    });

    it('should return same ID for same client', () => {
      const id1 = client.getClientId();
      const id2 = client.getClientId();

      expect(id1).toBe(id2);
    });
  });

  describe('getDocumentUri', () => {
    it('should return null before connection', () => {
      expect(client.getDocumentUri()).toBeNull();
    });

    it('should return document URI after connection', async () => {
      const documentUri = 'file:///test.docx';
      await completeConnection(documentUri);

      expect(client.getDocumentUri()).toBe(documentUri);
    });
  });

  describe('registerHandler', () => {
    it('should register custom handler', () => {
      const handler = vi.fn();

      expect(() => {
        client.registerHandler('custom:event', handler);
      }).not.toThrow();
    });
  });
});
