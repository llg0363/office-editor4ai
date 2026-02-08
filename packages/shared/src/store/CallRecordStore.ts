/**
 * Call Record Store
 *
 * Stores and manages Socket.IO call records for UI display.
 * Acts as a consumer/adapter for DiagnosticLogger's EventLifecycle data.
 *
 * @module store/CallRecordStore
 */

import type { CallRecord, CallRecordStoreConfig } from "./types";

/**
 * EventLifecycle interface matching DiagnosticLogger's output.
 * Defined here to avoid circular dependency with word-editor4ai.
 */
interface EventLifecycle {
  requestId: string;
  event: string;
  status: "pending" | "processing" | "completed" | "failed" | "timeout";
  receivedAt: number;
  queuedAt?: number;
  processingStartedAt?: number;
  completedAt?: number;
  duration?: number;
  queueLength?: number;
  queuePosition?: number;
  requestPayload?: unknown;
  responsePayload?: unknown;
  error?: {
    code?: string;
    message: string;
    stack?: string;
    details?: unknown;
  };
}

/**
 * Manages call records for UI display and persistence
 */
export class CallRecordStore {
  private records: CallRecord[] = [];
  private config: CallRecordStoreConfig;

  constructor(config?: Partial<CallRecordStoreConfig>) {
    this.config = {
      maxRecords: config?.maxRecords ?? 100,
      maxPayloadSize: config?.maxPayloadSize ?? 5120,
      storageKey: config?.storageKey ?? "call-records",
    };
  }

  /**
   * Sync records from DiagnosticLogger's EventLifecycle array.
   * Replaces current in-memory records with converted lifecycle data.
   *
   * @param lifecycles - Array of EventLifecycle from DiagnosticLogger
   */
  syncFromLifecycles(lifecycles: EventLifecycle[]): void {
    this.records = lifecycles
      .slice(-this.config.maxRecords)
      .map((lc) => this.lifecycleToRecord(lc));
  }

  /**
   * Get all records (newest first)
   *
   * @returns Array of CallRecord sorted by receivedAt descending
   */
  getRecords(): CallRecord[] {
    return [...this.records].reverse();
  }

  /**
   * Get a single record by requestId
   *
   * @param requestId - The request ID to find
   * @returns CallRecord or undefined
   */
  getRecord(requestId: string): CallRecord | undefined {
    return this.records.find((r) => r.requestId === requestId);
  }

  /**
   * Get the total number of records
   */
  getCount(): number {
    return this.records.length;
  }

  /**
   * Clear all records (both in-memory and localStorage)
   */
  clear(): void {
    this.records = [];
    try {
      localStorage.removeItem(this.config.storageKey);
    } catch {
      // Ignore storage errors
    }
  }

  /**
   * Export all records as a formatted JSON string
   *
   * @returns JSON string of all records
   */
  exportJSON(): string {
    return JSON.stringify(this.records, null, 2);
  }

  /**
   * Load records from localStorage
   */
  loadFromStorage(): void {
    try {
      const data = localStorage.getItem(this.config.storageKey);
      if (data) {
        const parsed: CallRecord[] = JSON.parse(data);
        this.records = parsed.slice(-this.config.maxRecords);
      }
    } catch {
      // Ignore parse errors
    }
  }

  /**
   * Persist current records to localStorage
   */
  persistToStorage(): void {
    try {
      const toStore = this.records.slice(-this.config.maxRecords);
      localStorage.setItem(this.config.storageKey, JSON.stringify(toStore));
    } catch {
      // Ignore storage errors (quota exceeded, etc.)
    }
  }

  /**
   * Convert an EventLifecycle to a CallRecord
   */
  private lifecycleToRecord(lifecycle: EventLifecycle): CallRecord {
    return {
      requestId: lifecycle.requestId,
      event: lifecycle.event,
      status: lifecycle.status,
      receivedAt: lifecycle.receivedAt,
      queuedAt: lifecycle.queuedAt,
      processingStartedAt: lifecycle.processingStartedAt,
      completedAt: lifecycle.completedAt,
      duration: lifecycle.duration,
      queueLength: lifecycle.queueLength,
      queuePosition: lifecycle.queuePosition,
      requestPayload: lifecycle.requestPayload,
      responsePayload: lifecycle.responsePayload,
      error: lifecycle.error,
    };
  }
}
