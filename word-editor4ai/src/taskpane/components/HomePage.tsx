/**
 * 文件名: HomePage.tsx
 * 作者: JQQ
 * 创建日期: 2025/11/28
 * 最后修改日期: 2025/11/28
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: @fluentui/react-components, @fluentui/react-icons
 * 描述: 首页组件，展示欢迎信息和插件介绍
 */

import * as React from "react";
import { useState, useEffect } from "react";
import {
  Image,
  tokens,
  makeStyles,
  Button,
  Label,
  Text,
  Textarea,
} from "@fluentui/react-components";
import {
  Ribbon24Regular,
  LockOpen24Regular,
  DesignIdeas24Regular,
  Checkmark24Regular,
  Dismiss24Regular,
} from "@fluentui/react-icons";
import { useSocketClient } from "../SocketContext";

const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    padding: "20px 16px",
    minHeight: "100vh",
    minWidth: "280px", // 确保内容区有最小宽度
  },
  header: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    paddingBottom: "16px",
    paddingTop: "20px",
    backgroundColor: tokens.colorNeutralBackground3,
    width: "100%",
  },
  message: {
    fontSize: tokens.fontSizeHero800,
    fontWeight: tokens.fontWeightRegular,
    color: tokens.colorNeutralForeground1,
    marginTop: "10px",
  },
  mainContent: {
    width: "100%",
    maxWidth: "480px",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    marginTop: "24px",
    padding: "0 8px",
  },
  description: {
    fontSize: tokens.fontSizeBase400,
    color: tokens.colorNeutralForeground2,
    fontWeight: tokens.fontWeightRegular,
    textAlign: "center",
    marginBottom: "20px",
    lineHeight: "1.5",
  },
  featureList: {
    width: "100%",
    listStyle: "none",
    padding: 0,
    margin: 0,
  },
  featureItem: {
    display: "flex",
    alignItems: "center",
    padding: "12px 16px",
    marginBottom: "8px",
    backgroundColor: tokens.colorNeutralBackground1,
    borderRadius: tokens.borderRadiusMedium,
    boxShadow: tokens.shadow4,
  },
  icon: {
    marginRight: "12px",
    color: tokens.colorBrandForeground1,
    flexShrink: 0,
  },
  featureText: {
    fontSize: tokens.fontSizeBase300,
    color: tokens.colorNeutralForeground1,
    lineHeight: "1.4",
  },
  connectionStatusBase: {
    width: "100%",
    padding: "12px 16px",
    marginBottom: "16px",
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground1,
    display: "flex",
    alignItems: "center",
    gap: "8px",
  },
  statusIcon: {
    flexShrink: 0,
  },
  statusText: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
  },
  testSection: {
    width: "100%",
    marginTop: "20px",
    padding: "16px",
    backgroundColor: tokens.colorNeutralBackground1,
    borderRadius: tokens.borderRadiusMedium,
    boxShadow: tokens.shadow4,
  },
  testButton: {
    width: "100%",
    marginBottom: "12px",
  },
  resultTextarea: {
    width: "100%",
    minHeight: "80px",
    marginTop: "8px",
    fontFamily: tokens.fontFamilyMonospace,
    fontSize: tokens.fontSizeBase200,
  },
  resultLabel: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightSemibold,
    marginBottom: "8px",
    color: tokens.colorNeutralForeground1,
  },
});

const HomePage: React.FC = () => {
  const styles = useStyles();
  const { socketClient } = useSocketClient();
  const [connectionStatus, setConnectionStatus] = useState<string>('disconnected');
  const [selectedText, setSelectedText] = useState<string>('');
  const [loading, setLoading] = useState<boolean>(false);
  const loadingRef = React.useRef<boolean>(false);

  // Update connection status every second
  useEffect(() => {
    const interval = setInterval(() => {
      if (socketClient) {
        const status = socketClient.getConnectionStatus();
        setConnectionStatus(status);
      } else {
        setConnectionStatus('disconnected');
      }
    }, 1000);

    return () => clearInterval(interval);
  }, [socketClient]);

  // Test get selected content
  const handleTestGetSelectedContent = async () => {
    if (!socketClient || !socketClient.isConnected()) {
      alert('Not connected to workspace');
      return;
    }

    setLoading(true);
    loadingRef.current = true;
    setSelectedText('');

    try {
      // Manual test: send request and listen for response
      const requestId = `test-${Date.now()}`;
      const documentUri = socketClient.getDocumentUri();

      console.log('[Test] Sending request with requestId:', requestId);

      // Listen for response
      if (socketClient.socket) {
        socketClient.socket.once(`word:get:selectedContent:response`, (data: unknown) => {
          console.log('[Test] Response received:', data);

          // Type guard for response
          if (typeof data === 'object' && data !== null) {
            const response = data as { success?: boolean; content?: { text?: string }; error?: string };

            if (response.success && response.content?.text) {
              setSelectedText(response.content.text);
            } else if (response.error) {
              setSelectedText(`Error: ${response.error}`);
            } else {
              setSelectedText('No text selected');
            }
          } else {
            setSelectedText('Invalid response format');
          }

          loadingRef.current = false;
          setLoading(false);
        });

        // Send request
        socketClient.socket.emit('word:get:selectedContent', {
          requestId,
          documentUri,
        });

        // Timeout handling
        setTimeout(() => {
          if (loadingRef.current) {
            loadingRef.current = false;
            setLoading(false);
            setSelectedText('Timeout: No response received');
          }
        }, 10000);
      }
    } catch (error) {
      console.error('[Test] Error:', error);
      setSelectedText(`Error: ${error}`);
      setLoading(false);
      loadingRef.current = false;
    }
  };

  const isConnected = connectionStatus === 'connected';

  return (
    <div className={styles.container}>
      <section className={styles.header}>
        <Image width="60" height="60" src="assets/logo-filled.png" alt="Word Editor for AI" />
        <h1 className={styles.message}>欢迎</h1>
      </section>

      <div className={styles.mainContent}>
        {/* Connection Status */}
        <div
          className={styles.connectionStatusBase}
          style={{
            border: `2px solid ${isConnected ? "#107C10" : "#D13438"}`,
            backgroundColor: isConnected ? "#F6FFF6" : "#FFF9F9",
          }}
        >
          <i className={styles.statusIcon}>
            {isConnected ? <Checkmark24Regular /> : <Dismiss24Regular />}
          </i>
          <Text className={styles.statusText}>
            Socket.IO: {isConnected ? 'Connected' : 'Disconnected'}
          </Text>
        </div>

        {/* Test Section */}
        <div className={styles.testSection}>
          <Label className={styles.resultLabel}>Test Socket.IO Connection</Label>
          <Button
            className={styles.testButton}
            appearance="primary"
            onClick={handleTestGetSelectedContent}
            disabled={loading || !isConnected}
          >
            {loading ? 'Testing...' : 'Test Get Selected Content'}
          </Button>

          {selectedText && (
            <>
              <Label className={styles.resultLabel}>Selected Text:</Label>
              <Textarea
                className={styles.resultTextarea}
                readOnly
                value={selectedText}
                resize="vertical"
              />
            </>
          )}
        </div>

        {/* Original welcome content */}
        <p className={styles.description}>
          欢迎使用 Word Editor for AI！<br />
          这是一个专为 AI Agent 设计的 Word 编辑工具包，提供强大的文档编辑能力。<br />
        </p>

        <ul className={styles.featureList}>
          <li className={styles.featureItem}>
            <i className={styles.icon}>
              <Ribbon24Regular />
            </i>
            <span className={styles.featureText}>
              与 Office 深度集成，实现更多功能
            </span>
          </li>
          <li className={styles.featureItem}>
            <i className={styles.icon}>
              <LockOpen24Regular />
            </i>
            <span className={styles.featureText}>
              解锁强大的编辑功能
            </span>
          </li>
          <li className={styles.featureItem}>
            <i className={styles.icon}>
              <DesignIdeas24Regular />
            </i>
            <span className={styles.featureText}>
              像专业人士一样创建和可视化
            </span>
          </li>
        </ul>
      </div>
    </div>
  );
};

export default HomePage;
