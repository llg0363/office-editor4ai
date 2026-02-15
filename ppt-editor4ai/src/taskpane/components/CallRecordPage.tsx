/**
 * CallRecordPage Component (PPT version)
 *
 * Simplified call record page without Socket.IO dependency.
 * Uses CallRecordStore for local data management.
 * When Socket.IO is implemented for PPT, this can be upgraded to
 * sync from socketClient like the Word version.
 *
 * @module taskpane/components/CallRecordPage
 */

import * as React from "react";
import { useState, useCallback, useMemo } from "react";
import { CallRecordList, CallRecordDetail, CallRecordStore } from "@office4ai/shared";
import type { CallRecord } from "@office4ai/shared";

/**
 * CallRecordPage - manages list/detail view state and data flow
 */
const CallRecordPage: React.FC = () => {
  const [selectedRecord, setSelectedRecord] = useState<CallRecord | null>(null);
  const [refreshKey, setRefreshKey] = useState(0);

  // Create store instance (stable across renders)
  const store = useMemo(() => new CallRecordStore(), []);

  // Get records from local store
  const records = useMemo(() => {
    void refreshKey;
    return store.getRecords();
  }, [store, refreshKey]);

  // Refresh handler
  const handleRefresh = useCallback(() => {
    setRefreshKey((k) => k + 1);
  }, []);

  // Clear handler
  const handleClear = useCallback(() => {
    store.clear();
    setSelectedRecord(null);
    setRefreshKey((k) => k + 1);
  }, [store]);

  // Export handler - download records as JSON
  const handleExport = useCallback(() => {
    const data = store.getRecords();
    const json = JSON.stringify(data, null, 2);
    const blob = new Blob([json], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `ppt-call-records-${new Date().toISOString().slice(0, 19).replace(/:/g, "-")}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }, [store]);

  // Select a record for detail view
  const handleSelectRecord = useCallback((record: CallRecord) => {
    setSelectedRecord(record);
  }, []);

  // Go back to list view
  const handleBack = useCallback(() => {
    setSelectedRecord(null);
  }, []);

  // Detail view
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
