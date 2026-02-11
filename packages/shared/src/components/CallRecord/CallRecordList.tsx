/**
 * CallRecordList Component
 *
 * Displays a compact list of Socket.IO call records with status indicators.
 * Supports refresh, clear, and export actions.
 *
 * @module components/CallRecord/CallRecordList
 */

import * as React from 'react';
import {
  makeStyles,
  tokens,
  Button,
  Text,
  Divider,
} from '@fluentui/react-components';
import {
  ArrowSync24Regular,
  Delete24Regular,
  ArrowDownload24Regular,
} from '@fluentui/react-icons';
import type { CallRecordListProps } from './types';
import type { CallRecord } from '../../store/types';

const useStyles = makeStyles({
  root: {
    display: 'flex',
    flexDirection: 'column',
    height: '100%',
    overflow: 'hidden',
  },
  header: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    padding: '12px 16px',
    flexShrink: 0,
    flexGrow: 0,
  },
  divider: {
    flexShrink: 0,
    flexGrow: 0,
  },
  title: {
    fontSize: tokens.fontSizeBase400,
    fontWeight: tokens.fontWeightSemibold,
  },
  actions: {
    display: 'flex',
    gap: '4px',
  },
  actionButton: {
    minWidth: 'unset',
    padding: '4px',
  },
  list: {
    flex: 1,
    overflowY: 'auto',
    overflowX: 'hidden',
    minHeight: 0,
  },
  listItem: {
    display: 'flex',
    alignItems: 'center',
    padding: '8px 16px',
    cursor: 'pointer',
    gap: '8px',
    ':hover': {
      backgroundColor: tokens.colorNeutralBackground1Hover,
    },
    borderBottom: `1px solid ${tokens.colorNeutralStroke3}`,
  },
  statusIndicator: {
    width: '8px',
    height: '8px',
    borderRadius: '50%',
    flexShrink: 0,
  },
  statusSuccess: {
    backgroundColor: tokens.colorPaletteGreenForeground1,
  },
  statusFailed: {
    backgroundColor: tokens.colorPaletteRedForeground1,
  },
  statusTimeout: {
    backgroundColor: tokens.colorPaletteYellowForeground1,
  },
  statusPending: {
    backgroundColor: tokens.colorNeutralForeground4,
  },
  eventName: {
    flex: 1,
    fontSize: tokens.fontSizeBase200,
    fontFamily: 'monospace',
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
  },
  duration: {
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
    flexShrink: 0,
    minWidth: '48px',
    textAlign: 'right',
  },
  emptyState: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    height: '100%',
    color: tokens.colorNeutralForeground4,
    fontSize: tokens.fontSizeBase300,
  },
});

/**
 * Get status indicator class
 */
function getStatusClass(
  status: CallRecord['status'],
  styles: ReturnType<typeof useStyles>
): string {
  switch (status) {
    case 'completed':
      return styles.statusSuccess;
    case 'failed':
      return styles.statusFailed;
    case 'timeout':
      return styles.statusTimeout;
    default:
      return styles.statusPending;
  }
}

/**
 * Format duration for display
 */
function formatDuration(duration?: number): string {
  if (duration === undefined || duration === null) return '--';
  if (duration < 1000) return `${duration}ms`;
  return `${(duration / 1000).toFixed(1)}s`;
}

export const CallRecordList: React.FC<CallRecordListProps> = ({
  records,
  onSelectRecord,
  onRefresh,
  onClear,
  onExport,
}) => {
  const styles = useStyles();

  return (
    <div className={styles.root}>
      {/* Header with actions */}
      <div className={styles.header}>
        <Text className={styles.title}>调用记录</Text>
        <div className={styles.actions}>
          <Button
            appearance="subtle"
            className={styles.actionButton}
            icon={<ArrowSync24Regular />}
            onClick={onRefresh}
            title="刷新"
          />
          <Button
            appearance="subtle"
            className={styles.actionButton}
            icon={<ArrowDownload24Regular />}
            onClick={onExport}
            title="导出 JSON"
          />
          <Button
            appearance="subtle"
            className={styles.actionButton}
            icon={<Delete24Regular />}
            onClick={onClear}
            title="清空记录"
          />
        </div>
      </div>

      <Divider className={styles.divider} />

      {/* Records list */}
      <div className={styles.list}>
        {records.length === 0 ? (
          <div className={styles.emptyState}>暂无调用记录</div>
        ) : (
          records.map((record) => (
            <div
              key={record.requestId}
              className={styles.listItem}
              onClick={() => onSelectRecord(record)}
              role="button"
              tabIndex={0}
              onKeyDown={(e) => {
                if (e.key === 'Enter' || e.key === ' ') {
                  onSelectRecord(record);
                }
              }}
            >
              <span
                className={`${styles.statusIndicator} ${getStatusClass(record.status, styles)}`}
              />
              <span className={styles.eventName}>{record.event}</span>
              <span className={styles.duration}>
                {formatDuration(record.duration)}
              </span>
            </div>
          ))
        )}
      </div>
    </div>
  );
};

CallRecordList.displayName = 'CallRecordList';

export default CallRecordList;
