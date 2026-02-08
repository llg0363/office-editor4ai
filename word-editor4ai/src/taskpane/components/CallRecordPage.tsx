/**
 * CallRecordPage Component
 *
 * Page that displays Socket.IO call records with list and detail views.
 * Connects DiagnosticLogger data to shared CallRecordList and CallRecordDetail components.
 *
 * @module taskpane/components/CallRecordPage
 */

import * as React from "react";
import { useState, useCallback, useMemo } from "react";
import { CallRecordList, CallRecordDetail, CallRecordStore } from "@office4ai/shared";
import type { CallRecord } from "@office4ai/shared";
import { useSocketClient } from "../SocketContext";

/**
 * CallRecordPage - manages list/detail view state and data flow
 */
const CallRecordPage: React.FC = () => {
  const { socketClient } = useSocketClient();
  const [selectedRecord, setSelectedRecord] = useState<CallRecord | null>(null);
  const [refreshKey, setRefreshKey] = useState(0);

  // Create store instance (stable across renders)
  const store = useMemo(() => new CallRecordStore(), []);

  // Sync records from DiagnosticLogger
  const records = useMemo(() => {
    // refreshKey dependency ensures re-computation on refresh
    void refreshKey;
    if (socketClient) {
      const lifecycles = socketClient.getAllLifecycles();
      store.syncFromLifecycles(lifecycles);
    }
    return store.getRecords();
  }, [socketClient, store, refreshKey]);

  // Refresh handler - re-sync from DiagnosticLogger
  const handleRefresh = useCallback(() => {
    setRefreshKey((k) => k + 1);
  }, []);

  // Clear handler - clear all records
  const handleClear = useCallback(() => {
    if (socketClient) {
      socketClient.clearCallRecords();
    }
    store.clear();
    setSelectedRecord(null);
    setRefreshKey((k) => k + 1);
  }, [socketClient, store]);

  // Export handler - download records as JSON
  const handleExport = useCallback(() => {
    if (socketClient) {
      const json = socketClient.exportCallRecords();
      const blob = new Blob([json], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `call-records-${new Date().toISOString().slice(0, 19).replace(/:/g, "-")}.json`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }
  }, [socketClient]);

  // Select a record for detail view
  const handleSelectRecord = useCallback((record: CallRecord) => {
    setSelectedRecord(record);
  }, []);

  // Go back to list view
  const handleBack = useCallback(() => {
    setSelectedRecord(null);
  }, []);

  // Detail view (full screen overlay)
  if (selectedRecord) {
    return <CallRecordDetail record={selectedRecord} onBack={handleBack} />;
  }

  // List view
  return (
    <CallRecordList
      records={records}
      onSelectRecord={handleSelectRecord}
      onRefresh={handleRefresh}
      onClear={handleClear}
      onExport={handleExport}
    />
  );
};

CallRecordPage.displayName = "CallRecordPage";

export default CallRecordPage;
