/* global Word, console */

import { WordSocketClient } from '../socketio';

/**
 * Global Socket.IO client instance
 * Managed as a singleton to maintain single connection
 */
let socketClient: WordSocketClient | null = null;

/**
 * Initialize Socket.IO client and connect to Workspace server
 *
 * This function:
 * 1. Creates a Socket.IO client instance
 * 2. Gets the current document URI
 * 3. Connects to the Workspace server (http://127.0.0.1:3000)
 */
export async function initializeSocketClient(): Promise<void> {
  try {
    console.log('[TaskPane] Initializing Socket.IO client...');

    // Create client instance
    socketClient = new WordSocketClient({
      enableLogging: true,
    }, console);

    // Get document URI from Word API
    const documentUri = await getDocumentUri();

    console.log('[TaskPane] Document URI:', documentUri);

    // Connect to Workspace server
    await socketClient.connect(documentUri);

    console.log('[TaskPane] ✅ Socket.IO client connected successfully');
    console.log('[TaskPane] Client ID:', socketClient.getClientId());
    console.log('[TaskPane] Connection status:', socketClient.getConnectionStatus());

  } catch (error) {
    console.error('[TaskPane] ❌ Failed to initialize Socket.IO client:', error);
    socketClient = null;
  }
}

/**
 * Get the current document URI
 *
 * Uses Word.js API to get the document URL and converts it to a URI format
 */
async function getDocumentUri(): Promise<string> {
  return await Word.run(async (context) => {
    const document = context.document;
    context.load(document, 'url');

    await context.sync();

    // Use document URL as URI
    // In production, you might want to use a more stable identifier
    return document.url || `word:${Date.now()}`;
  });
}

/**
 * Disconnect Socket.IO client
 *
 * Call this when the taskpane is closing or when you want to disconnect
 */
export async function disconnectSocketClient(): Promise<void> {
  if (socketClient) {
    console.log('[TaskPane] Disconnecting Socket.IO client...');
    await socketClient.disconnect();
    socketClient = null;
    console.log('[TaskPane] Socket.IO client disconnected');
  }
}

/**
 * Get the current Socket.IO client instance
 *
 * @returns Socket.IO client instance or null
 */
export function getSocketClient(): WordSocketClient | null {
  return socketClient;
}

/**
 * Legacy function: Insert text into the document
 *
 * @deprecated Use Socket.IO-based operations instead
 */
export async function insertText(text: string) {
  // Write text to the document.
  try {
    await Word.run(async (context) => {
      const body = context.document.body;
      body.insertParagraph(text, Word.InsertLocation.end);
      await context.sync();
    });
  } catch (error) {
    console.log("Error: " + error);
  }
}

/**
 * Initialize on taskpane load
 *
 * Register this function to be called when Office.js initializes
 */
export async function onTaskpaneLoad(): Promise<void> {
  console.log('[TaskPane] Taskpane loaded, initializing Socket.IO client...');

  // Initialize Socket.IO client
  await initializeSocketClient();

  console.log('[TaskPane] Taskpane initialization complete');
}
