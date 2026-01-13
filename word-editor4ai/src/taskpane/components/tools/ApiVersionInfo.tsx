/**
 * 文件名: ApiVersionInfo.tsx
 * 创建日期: 2025/01/13
 * 描述: 显示 Office.js API 版本信息
 */

import * as React from "react";
import { useEffect, useState } from "react";
import { Card, CardHeader, Text, makeStyles, tokens, Badge } from "@fluentui/react-components";
import { Info24Regular } from "@fluentui/react-icons";

const useStyles = makeStyles({
  container: {
    padding: "12px",
    marginBottom: "16px",
    backgroundColor: tokens.colorNeutralBackground1,
    borderRadius: tokens.borderRadiusMedium,
  },
  infoRow: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "center",
    padding: "8px 0",
    borderBottom: `1px solid ${tokens.colorNeutralStroke1}`,
  },
  label: {
    fontWeight: "600",
  },
  version: {
    fontFamily: "monospace",
    fontSize: "14px",
  },
  supported: {
    color: tokens.colorPaletteGreenForeground1,
  },
  notSupported: {
    color: tokens.colorPaletteRedForeground1,
  },
  warning: {
    color: tokens.colorStatusWarningForeground1,
  },
});

interface ApiVersion {
  wordApi: string;
  wordApi16Supported: boolean;
  wordApi15Supported: boolean;
  baseStyleWritable: boolean;
}

export const ApiVersionInfo: React.FC = () => {
  const styles = useStyles();
  const [apiVersion, setApiVersion] = useState<ApiVersion | null>(null);
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    const checkApiVersion = async () => {
      try {
        // 检查 WordApi 版本支持
        const supports16 = Office.context.requirements.isSetSupported("WordApi", 1.6);
        const supports15 = Office.context.requirements.isSetSupported("WordApi", 1.5);

        // 确定当前版本
        let currentVersion: string;
        if (supports16) {
          currentVersion = "1.6 或更高";
        } else if (supports15) {
          currentVersion = "1.5";
        } else {
          currentVersion = "低于 1.5";
        }

        setApiVersion({
          wordApi: currentVersion,
          wordApi16Supported: supports16,
          wordApi15Supported: supports15,
          baseStyleWritable: supports16,
        });
      } catch (error) {
        console.error("检查 API 版本失败:", error);
        setApiVersion({
          wordApi: "检测失败",
          wordApi16Supported: false,
          wordApi15Supported: false,
          baseStyleWritable: false,
        });
      } finally {
        setLoading(false);
      }
    };

    checkApiVersion();
  }, []);

  if (loading) {
    return (
      <div className={styles.container}>
        <Text>正在检测 API 版本...</Text>
      </div>
    );
  }

  if (!apiVersion) {
    return null;
  }

  return (
    <div className={styles.container}>
      <Card style={{ width: "100%" }}>
        <CardHeader>
          <Text size={400} weight="semibold">
            <Info24Regular style={{ verticalAlign: "middle", marginRight: "8px" }} />
            Office.js API 版本信息
          </Text>
        </CardHeader>

        <div className={styles.infoRow}>
          <span className={styles.label}>WordApi 版本:</span>
          <span className={styles.version}>{apiVersion.wordApi}</span>
        </div>

        <div className={styles.infoRow}>
          <span className={styles.label}>支持 WordApi 1.5:</span>
          <Badge
            appearance={apiVersion.wordApi15Supported ? "filled" : "outline"}
            color={apiVersion.wordApi15Supported ? "success" : "severe"}
            style={{ marginLeft: "8px" }}
          >
            {apiVersion.wordApi15Supported ? "✅ 支持" : "❌ 不支持"}
          </Badge>
        </div>

        <div className={styles.infoRow}>
          <span className={styles.label}>支持 WordApi 1.6:</span>
          <Badge
            appearance={apiVersion.wordApi16Supported ? "filled" : "outline"}
            color={apiVersion.wordApi16Supported ? "success" : "brand"}
            style={{ marginLeft: "8px" }}
          >
            {apiVersion.wordApi16Supported ? "✅ 支持" : "⚠️ 不支持"}
          </Badge>
        </div>

        <div className={styles.infoRow} style={{ borderBottom: "none" }}>
          <span className={styles.label}>baseStyle 可写:</span>
          <Badge
            appearance={apiVersion.baseStyleWritable ? "filled" : "outline"}
            color={apiVersion.baseStyleWritable ? "success" : "brand"}
            style={{ marginLeft: "8px" }}
          >
            {apiVersion.baseStyleWritable ? "✅ 是" : "⚠️ 否 (仅读)"}
          </Badge>
        </div>

        {apiVersion.wordApi16Supported ? (
          <div
            style={{
              marginTop: "12px",
              padding: "8px",
              backgroundColor: tokens.colorPaletteGreenBackground1,
              borderRadius: tokens.borderRadiusSmall,
            }}
          >
            <Text size={200} className={styles.supported}>
              ✅ 您的 Word 版本支持设置 baseStyle 属性！
            </Text>
          </div>
        ) : (
          <div
            style={{
              marginTop: "12px",
              padding: "8px",
              backgroundColor: "#FFF4CE",
              borderRadius: tokens.borderRadiusSmall,
            }}
          >
            <Text size={200} className={styles.warning}>
              ⚠️ 您的 Word 版本可能不支持设置 baseStyle 属性（需要 WordApi 1.6）。
              <br />
              建议升级到最新版本的 Word 或 Microsoft 365。
            </Text>
          </div>
        )}
      </Card>
    </div>
  );
};
