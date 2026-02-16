/**
 * Socket.IO Context
 *
 * React Context for providing Socket.IO client instance to components.
 *
 * @module taskpane/SocketContext
 */

import React, { createContext, useContext, ReactNode, useEffect, useState, useRef } from "react";
import type { PptSocketClient } from "../socketio/client";
import type { ConnectionState } from "@office4ai/shared/socketio";
import { getSocketClient } from "./socket-instance";

/**
 * Socket Context Type
 */
interface SocketContextType {
  socketClient: PptSocketClient | null;
  connectionState: ConnectionState;
}

/**
 * Default connection state (disconnected)
 */
const defaultConnectionState: ConnectionState = {
  status: "disconnected",
};

/**
 * Socket Context
 */
const SocketContext = createContext<SocketContextType>({
  socketClient: null,
  connectionState: defaultConnectionState,
});

/**
 * Socket Provider Props
 */
interface SocketProviderProps {
  children: ReactNode;
}

/**
 * Socket Provider Component
 *
 * Wraps the application and provides socketClient through context.
 * Manages connection state by subscribing to client status changes.
 */
export function SocketProvider({ children }: SocketProviderProps): JSX.Element {
  const [connectionState, setConnectionState] = useState<ConnectionState>(defaultConnectionState);
  const [socketClient, setSocketClientState] = useState<PptSocketClient | null>(null);
  const unsubscribeRef = useRef<(() => void) | null>(null);

  useEffect(() => {
    // Poll for socket client instance (for initialization timing)
    const checkInterval = setInterval(() => {
      const client = getSocketClient();

      // Update socket client state if changed
      if (client !== socketClient) {
        setSocketClientState(client);
      }

      // If we have a client and haven't subscribed yet, subscribe now
      if (client && client !== socketClient) {
        console.log("[SocketContext] Subscribing to client status changes");

        // Cleanup previous subscription if exists
        if (unsubscribeRef.current) {
          unsubscribeRef.current();
        }

        // Subscribe to status changes
        const unsubscribe = client.onStatusChange((state) => {
          console.log("[SocketContext] Connection state changed:", state);
          setConnectionState(state);
        });

        unsubscribeRef.current = unsubscribe;
      }

      // Fallback: poll connection state from client
      if (client) {
        const currentState = client.getConnectionState();
        if (currentState.status !== connectionState.status) {
          setConnectionState(currentState);
        }
      }
    }, 500);

    return () => {
      clearInterval(checkInterval);
      if (unsubscribeRef.current) {
        unsubscribeRef.current();
        unsubscribeRef.current = null;
      }
    };
  }, [socketClient, connectionState.status]);

  return (
    <SocketContext.Provider value={{ socketClient, connectionState }}>
      {children}
    </SocketContext.Provider>
  );
}

/**
 * Hook to access socketClient from context
 */
export function useSocketClient(): SocketContextType {
  return useContext(SocketContext);
}
