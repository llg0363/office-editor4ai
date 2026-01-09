/**
 * 文件名: Styles.tsx
 * 创建日期: 2025/01/09
 * 依赖: @fluentui/react-components
 * 描述: 获取文档样式的工具组件
 */

import * as React from "react";
import { useState } from "react";
import {
  Button,
  makeStyles,
  tokens,
  Spinner,
  Switch,
  Label,
  Card,
  CardHeader,
  Divider,
  Text,
  Badge,
} from "@fluentui/react-components";
import {
  getDocumentStyles,
  type StyleInfo,
  type GetStylesOptions,
} from "../../../word-tools";

const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    width: "100%",
    gap: "16px",
    padding: "8px",
  },
  optionsContainer: {
    width: "100%",
    display: "flex",
    flexDirection: "column",
    gap: "12px",
    marginBottom: "8px",
    padding: "12px",
    backgroundColor: tokens.colorNeutralBackground2,
    borderRadius: tokens.borderRadiusMedium,
  },
  optionRow: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "center",
  },
  buttonContainer: {
    width: "100%",
    display: "flex",
    gap: "8px",
    justifyContent: "center",
    marginBottom: "8px",
  },
  resultContainer: {
    width: "100%",
    maxHeight: "400px",
    overflowY: "auto",
    padding: "12px",
    backgroundColor: tokens.colorNeutralBackground1,
    borderRadius: tokens.borderRadiusMedium,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
  },
  styleCard: {
    marginBottom: "8px",
    padding: "8px",
    backgroundColor: tokens.colorNeutralBackground2,
    borderRadius: tokens.borderRadiusSmall,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  styleHeader: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "center",
    marginBottom: "4px",
  },
  styleName: {
    fontWeight: "600",
    fontSize: "14px",
  },
  styleMeta: {
    display: "flex",
    gap: "8px",
    flexWrap: "wrap",
    marginTop: "4px",
  },
  badge: {
    fontSize: "12px",
  },
  description: {
    marginTop: "4px",
    fontSize: "12px",
    color: tokens.colorNeutralForeground3,
  },
  emptyState: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    padding: "32px",
    color: tokens.colorNeutralForeground3,
  },
});

export const Styles: React.FC = () => {
  const styles = useStyles();
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [result, setResult] = useState<StyleInfo[] | null>(null);

  // Options state
  const [includeBuiltIn, setIncludeBuiltIn] = useState(true);
  const [includeCustom, setIncludeCustom] = useState(true);
  const [includeUnused, setIncludeUnused] = useState(false);
  const [detailedInfo, setDetailedInfo] = useState(false);

  const handleGetStyles = async () => {
    setLoading(true);
    setError(null);
    setResult(null);

    try {
      const options: GetStylesOptions = {
        includeBuiltIn,
        includeCustom,
        includeUnused,
        detailedInfo,
      };

      const styles = await getDocumentStyles(options);
      setResult(styles);
    } catch (err) {
      const errorMessage = err instanceof Error ? err.message : "获取样式失败";
      setError(errorMessage);
      console.error("获取样式失败:", err);
    } finally {
      setLoading(false);
    }
  };

  const handleClear = () => {
    setResult(null);
    setError(null);
  };

  const getStyleTypeColor = (type: string) => {
    const colorMap: Record<string, string> = {
      Paragraph: tokens.colorBrandBackground2,
      Character: tokens.colorStatusSuccessBackground1,
      Table: tokens.colorStatusWarningBackground1,
      List: tokens.colorStatusDangerBackground1,
    };
    return colorMap[type] || tokens.colorNeutralBackground1;
  };

  return (
    <div className={styles.container}>
      <Card>
        <CardHeader>
          <Text size={400} weight="semibold">
            获取文档样式 / Get Document Styles
          </Text>
        </CardHeader>

        <div className={styles.optionsContainer}>
          <div className={styles.optionRow}>
            <Label htmlFor="include-built-in">
              包含内置样式 / Built-in Styles
            </Label>
            <Switch
              id="include-built-in"
              checked={includeBuiltIn}
              onChange={() => setIncludeBuiltIn(!includeBuiltIn)}
            />
          </div>

          <div className={styles.optionRow}>
            <Label htmlFor="include-custom">
              包含自定义样式 / Custom Styles
            </Label>
            <Switch
              id="include-custom"
              checked={includeCustom}
              onChange={() => setIncludeCustom(!includeCustom)}
            />
          </div>

          <div className={styles.optionRow}>
            <Label htmlFor="include-unused">
              包含未使用的样式 / Unused Styles
            </Label>
            <Switch
              id="include-unused"
              checked={includeUnused}
              onChange={() => setIncludeUnused(!includeUnused)}
            />
          </div>

          <div className={styles.optionRow}>
            <Label htmlFor="detailed-info">
              详细信息 / Detailed Info
            </Label>
            <Switch
              id="detailed-info"
              checked={detailedInfo}
              onChange={() => setDetailedInfo(!detailedInfo)}
            />
          </div>
        </div>

        <div className={styles.buttonContainer}>
          <Button
            appearance="primary"
            disabled={loading}
            onClick={handleGetStyles}
            style={{ minWidth: "120px" }}
          >
            {loading ? <Spinner size="tiny" /> : "获取样式 / Get Styles"}
          </Button>
          <Button
            appearance="secondary"
            disabled={loading || !result}
            onClick={handleClear}
          >
            清除 / Clear
          </Button>
        </div>

        {error && (
          <Text style={{ color: tokens.colorStatusDangerForeground1 }}>
            ❌ {error}
          </Text>
        )}
      </Card>

      {result && (
        <Card style={{ width: "100%" }}>
          <CardHeader>
            <Text size={300} weight="semibold">
              样式列表 / Style List ({result.length})
            </Text>
          </CardHeader>
          <Divider />
          <div className={styles.resultContainer}>
            {result.length === 0 ? (
              <div className={styles.emptyState}>
                <Text>没有找到匹配的样式 / No matching styles found</Text>
              </div>
            ) : (
              result.map((style, index) => (
                <div key={index} className={styles.styleCard}>
                  <div className={styles.styleHeader}>
                    <Text className={styles.styleName}>{style.name}</Text>
                    <Badge
                      style={{ backgroundColor: getStyleTypeColor(style.type) }}
                      className={styles.badge}
                    >
                      {style.type}
                    </Badge>
                  </div>
                  <div className={styles.styleMeta}>
                    <Badge appearance="outline" className={styles.badge}>
                      {style.builtIn ? "内置 / Built-in" : "自定义 / Custom"}
                    </Badge>
                    <Badge
                      appearance={style.inUse ? "filled" : "outline"}
                      className={styles.badge}
                    >
                      {style.inUse ? "使用中 / In Use" : "未使用 / Unused"}
                    </Badge>
                  </div>
                  {detailedInfo && style.description && (
                    <div className={styles.description}>
                      {style.description}
                    </div>
                  )}
                </div>
              ))
            )}
          </div>
        </Card>
      )}
    </div>
  );
};
