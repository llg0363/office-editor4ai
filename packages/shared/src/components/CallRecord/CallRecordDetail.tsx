/**
 * CallRecordDetail Component
 *
 * Full-screen detail view for a single call record.
 * Shows timeline, request/response JSON, and error info.
 *
 * @module components/CallRecord/CallRecordDetail
 */

import * as React from 'react';
import {
  makeStyles,
  tokens,
  Button,
  Text,
  Card,
  CardHeader,
  Divider,
} from '@fluentui/react-components';
import { ArrowLeft24Regular } from '@fluentui/react-icons';
import type { CallRecordDetailProps } from './types';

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
    gap: '8px',
    padding: '12px 16px',
    flexShrink: 0,
    flexGrow: 0,
  },
  divider: {
    flexShrink: 0,
    flexGrow: 0,
  },
  backButton: {
    minWidth: 'unset',
    padding: '4px',
  },
  headerTitle: {
    fontSize: tokens.fontSizeBase300,
    fontFamily: 'monospace',
    fontWeight: tokens.fontWeightSemibold,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
  },
  content: {
    flex: 1,
    overflowY: 'auto',
    padding: '12px 16px 16px',
    minHeight: 0,
  },
  card: {
    padding: '12px',
    marginBottom: '12px',
  },
  sectionTitle: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
  },
  infoGrid: {
    display: 'grid',
    gridTemplateColumns: 'auto 1fr',
    gap: '4px 12px',
    fontSize: tokens.fontSizeBase200,
  },
  infoLabel: {
    color: tokens.colorNeutralForeground3,
    whiteSpace: 'nowrap',
  },
  infoValue: {
    fontFamily: 'monospace',
    wordBreak: 'break-all',
  },
  statusSuccess: {
    color: tokens.colorPaletteGreenForeground1,
  },
  statusFailed: {
    color: tokens.colorPaletteRedForeground1,
  },
  statusTimeout: {
    color: tokens.colorPaletteYellowForeground1,
  },
  statusPending: {
    color: tokens.colorNeutralForeground4,
  },
  timeline: {
    display: 'flex',
    flexDirection: 'column',
    gap: '0',
    padding: '4px 0',
  },
  timelineStep: {
    display: 'flex',
    alignItems: 'flex-start',
    gap: '12px',
    position: 'relative' as const,
  },
  timelineDot: {
    width: '10px',
    height: '10px',
    borderRadius: '50%',
    backgroundColor: tokens.colorBrandForeground1,
    flexShrink: 0,
    marginTop: '4px',
    zIndex: 1,
  },
  timelineConnector: {
    position: 'absolute' as const,
    left: '4px',
    top: '14px',
    width: '2px',
    backgroundColor: tokens.colorNeutralStroke2,
  },
  timelineContent: {
    flex: 1,
    paddingBottom: '16px',
  },
  timelineLabel: {
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
  },
  timelineTime: {
    fontSize: tokens.fontSizeBase100,
    color: tokens.colorNeutralForeground3,
    fontFamily: 'monospace',
  },
  timelineDuration: {
    fontSize: tokens.fontSizeBase100,
    color: tokens.colorNeutralForeground4,
    marginTop: '2px',
  },
  jsonContainer: {
    backgroundColor: tokens.colorNeutralBackground3,
    borderRadius: tokens.borderRadiusMedium,
    padding: '12px',
    overflow: 'auto',
    maxHeight: '300px',
  },
  jsonContent: {
    fontSize: tokens.fontSizeBase200,
    fontFamily: 'monospace',
    whiteSpace: 'pre-wrap',
    wordBreak: 'break-all',
    lineHeight: '1.5',
    margin: 0,
  },
  truncatedWarning: {
    display: 'flex',
    alignItems: 'center',
    gap: '4px',
    padding: '8px 12px',
    backgroundColor: tokens.colorPaletteYellowBackground2,
    borderRadius: tokens.borderRadiusMedium,
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorPaletteYellowForeground2,
    marginTop: '4px',
  },
});

/**
 * Format a timestamp to HH:mm:ss.SSS
 */
function formatTime(ts: number): string {
  const date = new Date(ts);
  const h = date.getHours().toString().padStart(2, '0');
  const m = date.getMinutes().toString().padStart(2, '0');
  const s = date.getSeconds().toString().padStart(2, '0');
  const ms = date.getMilliseconds().toString().padStart(3, '0');
  return `${h}:${m}:${s}.${ms}`;
}

/**
 * Get status display text
 */
function getStatusText(status: string): string {
  switch (status) {
    case 'completed': return '成功';
    case 'failed': return '失败';
    case 'timeout': return '超时';
    case 'processing': return '处理中';
    case 'pending': return '等待中';
    default: return status;
  }
}

/**
 * Get status style class
 */
function getStatusStyle(status: string, styles: ReturnType<typeof useStyles>): string {
  switch (status) {
    case 'completed': return styles.statusSuccess;
    case 'failed': return styles.statusFailed;
    case 'timeout': return styles.statusTimeout;
    default: return styles.statusPending;
  }
}

/**
 * Check if a payload is truncated
 */
function isTruncated(payload: unknown): boolean {
  return (
    typeof payload === 'object' &&
    payload !== null &&
    '__truncated' in payload &&
    (payload as Record<string, unknown>).__truncated === true
  );
}

/**
 * Format payload for display
 */
function formatPayload(payload: unknown): string {
  if (payload === undefined || payload === null) return '(无数据)';
  try {
    return JSON.stringify(payload, null, 2);
  } catch {
    return String(payload);
  }
}

export const CallRecordDetail: React.FC<CallRecordDetailProps> = ({
  record,
  onBack,
}) => {
  const styles = useStyles();

  // Build timeline steps
  const timelineSteps: Array<{
    label: string;
    time: number | undefined;
    durationToNext?: number;
    detail?: string;
  }> = [
    {
      label: '接收',
      time: record.receivedAt,
    },
  ];

  if (record.queuedAt) {
    timelineSteps.push({
      label: '入队',
      time: record.queuedAt,
      detail: record.queueLength !== undefined
        ? `队列长度: ${record.queueLength}`
        : undefined,
    });
  }

  if (record.processingStartedAt) {
    timelineSteps.push({
      label: '处理',
      time: record.processingStartedAt,
    });
  }

  if (record.completedAt) {
    timelineSteps.push({
      label: '完成',
      time: record.completedAt,
    });
  }

  // Calculate durations between steps
  for (let i = 0; i < timelineSteps.length - 1; i++) {
    const current = timelineSteps[i].time;
    const next = timelineSteps[i + 1].time;
    if (current !== undefined && next !== undefined) {
      timelineSteps[i].durationToNext = next - current;
    }
  }

  return (
    <div className={styles.root}>
      {/* Header with back button */}
      <div className={styles.header}>
        <Button
          appearance="subtle"
          className={styles.backButton}
          icon={<ArrowLeft24Regular />}
          onClick={onBack}
          title="返回列表"
        />
        <Text className={styles.headerTitle}>{record.event}</Text>
      </div>

      <Divider className={styles.divider} />

      <div className={styles.content}>
        {/* Basic Info */}
        <Card className={styles.card}>
          <CardHeader
            header={<Text className={styles.sectionTitle}>基本信息</Text>}
          />
          <div className={styles.infoGrid}>
            <span className={styles.infoLabel}>Request ID</span>
            <span className={styles.infoValue}>{record.requestId}</span>

            <span className={styles.infoLabel}>状态</span>
            <span className={`${styles.infoValue} ${getStatusStyle(record.status, styles)}`}>
              {getStatusText(record.status)}
            </span>

            <span className={styles.infoLabel}>总耗时</span>
            <span className={styles.infoValue}>
              {record.duration !== undefined ? `${record.duration}ms` : '--'}
            </span>
          </div>
        </Card>

        {/* Timeline */}
        {timelineSteps.length > 0 && (
          <Card className={styles.card}>
            <CardHeader
              header={<Text className={styles.sectionTitle}>时间线</Text>}
            />
            <div className={styles.timeline}>
              {timelineSteps.map((step, index) => (
                <div key={step.label} className={styles.timelineStep}>
                  <span className={styles.timelineDot} />
                  {index < timelineSteps.length - 1 && (
                    <span
                      className={styles.timelineConnector}
                      style={{
                        height: step.detail ? '44px' : '32px',
                      }}
                    />
                  )}
                  <div className={styles.timelineContent}>
                    <div>
                      <span className={styles.timelineLabel}>{step.label}</span>
                      {step.time !== undefined && (
                        <span className={styles.timelineTime}>
                          {' '}{formatTime(step.time)}
                        </span>
                      )}
                    </div>
                    {step.detail && (
                      <div className={styles.timelineDuration}>{step.detail}</div>
                    )}
                    {step.durationToNext !== undefined && (
                      <div className={styles.timelineDuration}>
                        ↓ {step.durationToNext}ms
                      </div>
                    )}
                  </div>
                </div>
              ))}
            </div>
          </Card>
        )}

        {/* Error Info (if failed) */}
        {record.error && (
          <Card className={styles.card}>
            <CardHeader
              header={
                <Text className={`${styles.sectionTitle} ${styles.statusFailed}`}>
                  错误信息
                </Text>
              }
            />
            <div className={styles.jsonContainer}>
              <pre className={styles.jsonContent}>
                {formatPayload(record.error)}
              </pre>
            </div>
          </Card>
        )}

        {/* Request Payload */}
        <Card className={styles.card}>
          <CardHeader
            header={<Text className={styles.sectionTitle}>请求数据 (Request)</Text>}
          />
          <div className={styles.jsonContainer}>
            <pre className={styles.jsonContent}>
              {formatPayload(record.requestPayload)}
            </pre>
          </div>
          {isTruncated(record.requestPayload) && (
            <div className={styles.truncatedWarning}>
              数据已截断，原始大小:{' '}
              {((record.requestPayload as Record<string, unknown>).__originalSize as number).toLocaleString()} 字符
            </div>
          )}
        </Card>

        {/* Response Payload */}
        <Card className={styles.card}>
          <CardHeader
            header={<Text className={styles.sectionTitle}>响应数据 (Response)</Text>}
          />
          <div className={styles.jsonContainer}>
            <pre className={styles.jsonContent}>
              {formatPayload(record.responsePayload)}
            </pre>
          </div>
          {isTruncated(record.responsePayload) && (
            <div className={styles.truncatedWarning}>
              数据已截断，原始大小:{' '}
              {((record.responsePayload as Record<string, unknown>).__originalSize as number).toLocaleString()} 字符
            </div>
          )}
        </Card>
      </div>
    </div>
  );
};

CallRecordDetail.displayName = 'CallRecordDetail';

export default CallRecordDetail;
