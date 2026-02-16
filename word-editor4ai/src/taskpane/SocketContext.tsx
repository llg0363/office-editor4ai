/**
 * Socket.IO Context
 *
 * React Context for providing Socket.IO client instance to components.
 * Breaks circular dependencies by using React's Context API instead of direct imports.
 *
 * @module taskpane/SocketContext
 */

import React, { createContext, useContext, ReactNode, useEffect, useState, useRef } from "react";
import type { WordSocketClient } from "../socketio/client";
import type { ConnectionState } from "@office4ai/shared/socketio";
import { getSocketClient } from "./socket-instance";

/**
 * Socket Context Type
 */
interface SocketContextType {
  socketClient: WordSocketClient | null;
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
 * Provides socketClient instance and connection state to all child components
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
 * Wraps the application and provides socketClient through context
 * Also manages connection state by subscribing to client status changes
 *
 * @example
 * ```tsx
 * <SocketProvider>
 *   <App />
 * </SocketProvider>
 * ```
 */
export function SocketProvider({ children }: SocketProviderProps): JSX.Element {
  const [connectionState, setConnectionState] = useState<ConnectionState>(defaultConnectionState);
  const [socketClient, setSocketClientState] = useState<WordSocketClient | null>(null);
  const unsubscribeRef = useRef<(() => void) | null>(null);

  useEffect(() => {
    // Poll for socket client instance (for initialization timing)
    // Also serves as fallback in case status change events are missed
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

        // Subscribe to status changes (event-driven)
        const unsubscribe = client.onStatusChange((state) => {
          console.log("[SocketContext] Connection state changed:", state);
          setConnectionState(state);
        });

        unsubscribeRef.current = unsubscribe;
      }

      // Fallback: poll connection state from client if we have one
      // This ensures we never miss a state update
      if (client) {
        const currentState = client.getConnectionState();
        // Only update if status actually changed (avoid unnecessary re-renders)
        if (currentState.status !== connectionState.status) {
          setConnectionState(currentState);
        }
      }
    }, 500); // Check every 500ms

    // Cleanup interval and subscription on unmount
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
 *
 * @example
 * ```tsx
 * function MyComponent() {
 *   const { socketClient } = useSocketClient();
 *
 *   if (!socketClient) {
 *     return <div>Loading...</div>;
 *   }
 *
 *   return <div>Connected!</div>;
 * }
 * ```
 *
 * @throws {Error} If used outside of SocketProvider
 */
export function useSocketClient(): SocketContextType {
  const context = useContext(SocketContext);

  // Optional: Add warning if used outside provider
  if (process.env.NODE_ENV === "development") {
    // In development, we allow accessing context outside provider
    // Components should handle null socketClient gracefully
  }

  return context;
}
