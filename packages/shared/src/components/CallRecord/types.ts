/**
 * CallRecord UI Component Types
 *
 * @module components/CallRecord/types
 */

import type { CallRecord } from '../../store/types';

/**
 * Props for CallRecordList component
 */
export interface CallRecordListProps {
  /** Array of call records to display */
  records: CallRecord[];
  /** Callback when a record is clicked for detail view */
  onSelectRecord: (record: CallRecord) => void;
  /** Callback to refresh the records list */
  onRefresh: () => void;
  /** Callback to clear all records */
  onClear: () => void;
  /** Callback to export records as JSON */
  onExport: () => void;
}

/**
 * Props for CallRecordDetail component
 */
export interface CallRecordDetailProps {
  /** The record to display in detail */
  record: CallRecord;
  /** Callback to navigate back to the list view */
  onBack: () => void;
}
