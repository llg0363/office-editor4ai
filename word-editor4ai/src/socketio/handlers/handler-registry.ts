/**
 * Handler Registry
 *
 * Registry for managing event handlers and routing events to appropriate handlers.
 *
 * @module socketio/handlers/handler-registry
 */

import type { BaseRequest, BaseResponse } from '@/shared';
import type { RequestHandler, Logger } from '../types';
import { ValidationError } from '../utils/validators';

/**
 * Handler registry entry
 */
interface HandlerEntry {
  event: string;
  handler: RequestHandler;
  required?: boolean;
}

/**
 * Registry for Socket.IO event handlers
 */
export class HandlerRegistry {
  private handlers: Map<string, HandlerEntry>;
  private logger?: Logger;

  constructor(logger?: Logger) {
    this.handlers = new Map();
    this.logger = logger;
  }

  /**
   * Register a handler for an event
   *
   * @param event - Event name
   * @param handler - Handler function
   * @param required - Whether this handler is required (default: false)
   */
  register(
    event: string,
    handler: RequestHandler,
    required: boolean = false
  ): void {
    this.log('debug', `Registering handler for event: ${event}`);

    this.handlers.set(event, {
      event,
      handler,
      required,
    });
  }

  /**
   * Unregister a handler for an event
   *
   * @param event - Event name
   */
  unregister(event: string): void {
    this.log('debug', `Unregistering handler for event: ${event}`);
    this.handlers.delete(event);
  }

  /**
   * Get handler for an event
   *
   * @param event - Event name
   * @returns Handler or undefined if not found
   */
  get(event: string): RequestHandler | undefined {
    const entry = this.handlers.get(event);
    return entry?.handler;
  }

  /**
   * Check if handler exists for an event
   *
   * @param event - Event name
   * @returns True if handler exists
   */
  has(event: string): boolean {
    return this.handlers.has(event);
  }

  /**
   * Handle an event
   *
   * @param event - Event name
   * @param request - Request data
   * @param callback - Callback function
   * @returns True if handler was found and executed, false otherwise
   */
  async handle(
    event: string,
    request: BaseRequest,
    callback: (response: BaseResponse) => void
  ): Promise<boolean> {
    const entry = this.handlers.get(event);

    if (!entry) {
      this.log('warn', `No handler registered for event: ${event}`);
      return false;
    }

    try {
      this.log('debug', `Executing handler for event: ${event} (requestId: ${request.requestId})`);
      await entry.handler(request, callback);
      return true;
    } catch (error) {
      this.log('error', `Handler execution failed for event: ${event}`, error);
      throw error;
    }
  }

  /**
   * Get all registered events
   *
   * @returns Array of event names
   */
  getEvents(): string[] {
    return Array.from(this.handlers.keys());
  }

  /**
   * Get handler entries
   *
   * @returns Array of handler entries
   */
  getEntries(): HandlerEntry[] {
    return Array.from(this.handlers.values());
  }

  /**
   * Validate that all required handlers are registered
   *
   * @param requiredEvents - Array of required event names
   * @throws ValidationError if any required handler is missing
   */
  validateRequired(requiredEvents: string[]): void {
    const missing = requiredEvents.filter((event) => !this.handlers.has(event));

    if (missing.length > 0) {
      throw new ValidationError(
        `Missing required handlers: ${missing.join(', ')}`
      );
    }
  }

  /**
   * Clear all handlers
   */
  clear(): void {
    this.log('debug', 'Clearing all handlers');
    this.handlers.clear();
  }

  /**
   * Get handler count
   *
   * @returns Number of registered handlers
   */
  get size(): number {
    return this.handlers.size;
  }

  /**
   * Log message
   *
   * @param level - Log level
   * @param message - Message to log
   * @param args - Additional arguments
   */
  private log(
    level: 'debug' | 'info' | 'warn' | 'error',
    message: string,
    ...args: unknown[]
  ): void {
    if (this.logger) {
      this.logger[level](`[HandlerRegistry] ${message}`, ...args);
    }
  }
}
