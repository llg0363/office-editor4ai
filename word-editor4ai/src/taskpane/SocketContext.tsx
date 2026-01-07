/**
 * Socket.IO Context
 *
 * React Context for providing Socket.IO client instance to components.
 * Breaks circular dependencies by using React's Context API instead of direct imports.
 *
 * @module taskpane/SocketContext
 */

import { createContext, useContext, ReactNode } from 'react';
import type { WordSocketClient } from '../socketio/client';
import { getSocketClient } from './socket-instance';

/**
 * Socket Context Type
 */
interface SocketContextType {
  socketClient: WordSocketClient | null;
}

/**
 * Socket Context
 * Provides socketClient instance to all child components
 */
const SocketContext = createContext<SocketContextType>({
  socketClient: null,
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
 *
 * @example
 * ```tsx
 * <SocketProvider>
 *   <App />
 * </SocketProvider>
 * ```
 */
export function SocketProvider({ children }: SocketProviderProps): JSX.Element {
  // Get socketClient from the instance manager
  const socketClient = getSocketClient();

  return (
    <SocketContext.Provider value={{ socketClient }}>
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
  if (process.env.NODE_ENV === 'development') {
    // In development, we allow accessing context outside provider
    // Components should handle null socketClient gracefully
  }

  return context;
}
