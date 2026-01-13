/**
 * 文件名: ApplyStyleDebug.tsx
 * 创建日期: 2025/01/13
 * 依赖: @fluentui/react-components
 * 描述: applyStyle 工具的调试组件
 */

import * as React from "react";
import { useState } from "react";
import {
  Button,
  Input,
  Label,
  makeStyles,
  Spinner,
  tokens,
  Card,
  CardHeader,
  Text,
  RadioGroup,
  Radio,
  MessageBar,
  MessageBarBody,
  Dropdown,
  Option,
} from "@fluentui/react-components";
import { Warning24Regular, Checkmark24Regular } from "@fluentui/react-icons";
import {
  applyStyle,
  type ApplyStyleOptions,
  getDocumentStyles,
  type StyleInfo,
} from "@/word-tools";
import { ApiVersionInfo } from "./ApiVersionInfo";

const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    gap: "16px",
    padding: "16px",
  },
  formRow: {
    display: "flex",
    flexDirection: "column",
    gap: "8px",
  },
  buttonGroup: {
    display: "flex",
    gap: "8px",
    marginTop: "12px",
  },
  resultMessage: {
    padding: "12px",
    borderRadius: tokens.borderRadiusMedium,
    marginTop: "12px",
  },
  success: {
    backgroundColor: tokens.colorPaletteGreenBackground1,
    color: tokens.colorPaletteGreenForeground1,
  },
  error: {
    backgroundColor: tokens.colorPaletteRedBackground1,
    color: tokens.colorPaletteRedForeground1,
  },
  infoCard: {
    backgroundColor: tokens.colorNeutralBackground2,
    padding: "12px",
    borderRadius: tokens.borderRadiusMedium,
    marginTop: "8px",
  },
  radioGroup: {
    display: "flex",
    flexDirection: "column",
    gap: "8px",
  },
  warningBanner: {
    marginTop: "8px",
  },
});

type LocatorType = "none" | "paragraph" | "bookmark" | "heading" | "section" | "contentControl";

export const ApplyStyleDebug: React.FC = () => {
  const styles = useStyles();
  const [styleName, setStyleName] = useState("Heading 1");
  const [target, setTarget] = useState<"selection" | "paragraph">("selection");
  const [locatorType, setLocatorType] = useState<LocatorType>("none");
  const [locatorParams, setLocatorParams] = useState<Record<string, string>>({});
  const [loading, setLoading] = useState(false);
  const [result, setResult] = useState<{
    success: boolean;
    message: string;
    appliedCount?: number;
  } | null>(null);

  // Available styles
  const [availableStyles, setAvailableStyles] = useState<StyleInfo[]>([]);
  const [loadingStyles, setLoadingStyles] = useState(false);
  const [styleWarning, setStyleWarning] = useState<string | null>(null);

  // Load available styles on mount
  React.useEffect(() => {
    loadAvailableStyles();
  }, []);

  const loadAvailableStyles = async () => {
    setLoadingStyles(true);
    try {
      const styles = await getDocumentStyles({
        includeBuiltIn: true,
        includeCustom: true,
        includeUnused: false,
      });
      setAvailableStyles(styles);
    } catch (error) {
      console.error("加载样式列表失败:", error);
    } finally {
      setLoadingStyles(false);
    }
  };

  // Validate style name
  const validateStyle = (value: string) => {
    if (!value.trim()) {
      setStyleWarning(null);
      return;
    }

    const trimmedValue = value.trim();
    const exists = availableStyles.some((style) => style.name === trimmedValue);

    if (!exists) {
      setStyleWarning(
        `警告: 样式 "${trimmedValue}" 不在当前文档的可用样式列表中。如果样式不存在，操作将会失败。`
      );
    } else {
      setStyleWarning(null);
    }
  };

  const handleApplyStyle = async () => {
    setLoading(true);
    setResult(null);

    // Validate style before applying
    validateStyle(styleName);

    try {
      const options: ApplyStyleOptions = {
        styleName: styleName.trim(),
        target,
      };

      // Add locator if specified
      if (locatorType !== "none") {
        switch (locatorType) {
          case "paragraph": {
            const startIdx = parseInt(locatorParams.startIndex || "0");
            const endIdx = locatorParams.endIndex ? parseInt(locatorParams.endIndex) : startIdx;
            options.locator = {
              type: "paragraph",
              startIndex: startIdx,
              endIndex: endIdx,
            };
            break;
          }
          case "bookmark": {
            options.locator = {
              type: "bookmark",
              name: locatorParams.bookmarkName || "",
            };
            break;
          }
          case "heading": {
            options.locator = {
              type: "heading",
              level: parseInt(locatorParams.headingLevel || "1"),
              index: parseInt(locatorParams.headingIndex || "0"),
            };
            break;
          }
          case "section": {
            options.locator = {
              type: "section",
              index: parseInt(locatorParams.sectionIndex || "0"),
            };
            break;
          }
          case "contentControl": {
            const ccLocator: {
              type: "contentControl";
              title?: string;
              tag?: string;
              index?: number;
            } = {
              type: "contentControl",
            };
            if (locatorParams.ccTitle) ccLocator.title = locatorParams.ccTitle;
            if (locatorParams.ccTag) ccLocator.tag = locatorParams.ccTag;
            if (locatorParams.ccIndex) ccLocator.index = parseInt(locatorParams.ccIndex);
            options.locator = ccLocator;
            break;
          }
        }
      }

      const applyResult = await applyStyle(options);

      if (applyResult.success) {
        setResult({
          success: true,
          message: `样式 '${styleName.trim()}' 已成功应用到 ${applyResult.appliedCount} 个对象`,
          appliedCount: applyResult.appliedCount,
        });
      } else {
        setResult({
          success: false,
          message: applyResult.message || "应用样式失败",
        });
      }
    } catch (error) {
      console.error("应用样式失败:", error);
      setResult({
        success: false,
        message: `应用样式失败: ${error instanceof Error ? error.message : String(error)}`,
      });
    } finally {
      setLoading(false);
    }
  };

  const handleReset = () => {
    setStyleName("Heading 1");
    setTarget("selection");
    setLocatorType("none");
    setLocatorParams({});
    setResult(null);
    setStyleWarning(null);
  };

  const renderLocatorParams = () => {
    switch (locatorType) {
      case "paragraph":
        return (
          <>
            <div className={styles.formRow}>
              <Label htmlFor="start-index">起始段落索引 / Start Index (0-based)</Label>
              <Input
                id="start-index"
                type="number"
                min={0}
                value={locatorParams.startIndex || "0"}
                onChange={(e) => setLocatorParams({ ...locatorParams, startIndex: e.target.value })}
              />
            </div>
            <div className={styles.formRow}>
              <Label htmlFor="end-index">结束段落索引 / End Index (可选)</Label>
              <Input
                id="end-index"
                type="number"
                min={0}
                placeholder="留空则只应用到一个段落"
                value={locatorParams.endIndex || ""}
                onChange={(e) => setLocatorParams({ ...locatorParams, endIndex: e.target.value })}
              />
            </div>
          </>
        );
      case "bookmark":
        return (
          <div className={styles.formRow}>
            <Label htmlFor="bookmark-name">书签名称 / Bookmark Name</Label>
            <Input
              id="bookmark-name"
              placeholder="例如: MyBookmark"
              value={locatorParams.bookmarkName || ""}
              onChange={(e) => setLocatorParams({ ...locatorParams, bookmarkName: e.target.value })}
            />
          </div>
        );
      case "heading":
        return (
          <>
            <div className={styles.formRow}>
              <Label htmlFor="heading-level">标题级别 / Heading Level</Label>
              <Dropdown
                placeholder="选择标题级别"
                selectedOptions={locatorParams.headingLevel ? [locatorParams.headingLevel] : []}
                onOptionSelect={(_, data) =>
                  setLocatorParams({
                    ...locatorParams,
                    headingLevel: data.selectedOptions[0] || "",
                  })
                }
              >
                <Option value="1">Heading 1</Option>
                <Option value="2">Heading 2</Option>
                <Option value="3">Heading 3</Option>
                <Option value="4">Heading 4</Option>
                <Option value="5">Heading 5</Option>
                <Option value="6">Heading 6</Option>
                <Option value="7">Heading 7</Option>
                <Option value="8">Heading 8</Option>
                <Option value="9">Heading 9</Option>
              </Dropdown>
            </div>
            <div className={styles.formRow}>
              <Label htmlFor="heading-index">标题索引 / Heading Index (0-based)</Label>
              <Input
                id="heading-index"
                type="number"
                min={0}
                value={locatorParams.headingIndex || "0"}
                onChange={(e) =>
                  setLocatorParams({ ...locatorParams, headingIndex: e.target.value })
                }
              />
            </div>
          </>
        );
      case "section":
        return (
          <div className={styles.formRow}>
            <Label htmlFor="section-index">节索引 / Section Index (0-based)</Label>
            <Input
              id="section-index"
              type="number"
              min={0}
              value={locatorParams.sectionIndex || "0"}
              onChange={(e) => setLocatorParams({ ...locatorParams, sectionIndex: e.target.value })}
            />
          </div>
        );
      case "contentControl":
        return (
          <>
            <div className={styles.formRow}>
              <Label htmlFor="cc-title">内容控件标题 / Title (可选)</Label>
              <Input
                id="cc-title"
                placeholder="例如: MyContentControl"
                value={locatorParams.ccTitle || ""}
                onChange={(e) => setLocatorParams({ ...locatorParams, ccTitle: e.target.value })}
              />
            </div>
            <div className={styles.formRow}>
              <Label htmlFor="cc-tag">内容控件标签 / Tag (可选)</Label>
              <Input
                id="cc-tag"
                placeholder="例如: my-tag"
                value={locatorParams.ccTag || ""}
                onChange={(e) => setLocatorParams({ ...locatorParams, ccTag: e.target.value })}
              />
            </div>
            <div className={styles.formRow}>
              <Label htmlFor="cc-index">内容控件索引 / Index (0-based, 可选)</Label>
              <Input
                id="cc-index"
                type="number"
                min={0}
                placeholder="如果有多个匹配的内容控件"
                value={locatorParams.ccIndex || ""}
                onChange={(e) => setLocatorParams({ ...locatorParams, ccIndex: e.target.value })}
              />
            </div>
          </>
        );
      default:
        return null;
    }
  };

  return (
    <div className={styles.container}>
      {/* API 版本信息 */}
      <ApiVersionInfo />

      <Card>
        <CardHeader>
          <Text size={400} weight="semibold">
            应用样式 / Apply Style
          </Text>
        </CardHeader>

        <div className={styles.formRow}>
          <Label htmlFor="style-name" required>
            样式名称 / Style Name *
          </Label>
          <div style={{ display: "flex", gap: "8px", alignItems: "flex-start" }}>
            <div style={{ flex: 1 }}>
              <Dropdown
                placeholder="从列表选择或手动输入..."
                selectedOptions={styleName ? [styleName] : []}
                onOptionSelect={(_, data) => {
                  const newValue = data.selectedOptions[0] || "";
                  setStyleName(newValue);
                  validateStyle(newValue);
                }}
                style={{ width: "100%" }}
              >
                {availableStyles.map((style) => (
                  <Option
                    key={style.name}
                    value={style.name}
                    text={`${style.name} (${style.type})`}
                  >
                    {style.name} ({style.type})
                  </Option>
                ))}
              </Dropdown>
              <Text size={200} style={{ color: tokens.colorNeutralForeground3, marginTop: "4px" }}>
                {loadingStyles
                  ? "正在加载可用样式..."
                  : `已加载 ${availableStyles.length} 个可用样式`}
              </Text>
            </div>
          </div>
          <div style={{ marginTop: "8px" }}>
            <Text size={200} style={{ color: tokens.colorNeutralForeground3 }}>
              提示：从下拉菜单选择，或直接输入样式名称
            </Text>
          </div>
        </div>

        {styleWarning && (
          <MessageBar intent="warning" className={styles.warningBanner}>
            <Warning24Regular />
            <MessageBarBody>
              <Text size={200}>{styleWarning}</Text>
            </MessageBarBody>
          </MessageBar>
        )}

        <div className={styles.formRow}>
          <Label required>目标类型 / Target Type *</Label>
          <RadioGroup
            value={target}
            onChange={(_, data) => setTarget(data.value as "selection" | "paragraph")}
            className={styles.radioGroup}
            disabled={locatorType !== "none"}
          >
            <Radio value="selection" label="当前选区 (Selection)" />
            <Radio value="paragraph" label="当前段落 (Paragraph)" />
          </RadioGroup>
        </div>

        <div className={styles.formRow}>
          <Label>定位器 / Locator (可选，覆盖目标类型)</Label>
          <Dropdown
            placeholder="选择定位器类型..."
            selectedOptions={locatorType !== "none" ? [locatorType] : []}
            onOptionSelect={(_, data) => {
              const newType = (data.selectedOptions[0] as LocatorType) || "none";
              setLocatorType(newType);
              setLocatorParams({});
            }}
          >
            <Option value="none">不使用定位器</Option>
            <Option value="paragraph">段落索引</Option>
            <Option value="bookmark">书签</Option>
            <Option value="heading">标题</Option>
            <Option value="section">节</Option>
            <Option value="contentControl">内容控件</Option>
          </Dropdown>
        </div>

        {locatorType !== "none" && renderLocatorParams()}

        <div className={styles.infoCard}>
          <Text size={200}>
            <strong>提示 / Tips:</strong>
          </Text>
          <Text size={200}>• 样式必须存在于当前文档中</Text>
          <Text size={200}>• 常见的内置样式：Normal, Heading 1-9, Caption, Quote</Text>
          <Text size={200}>• 使用&ldquo;添加自定义样式&rdquo;工具可创建新样式</Text>
          <Text size={200}>• 使用定位器可以精确指定应用样式的位置</Text>
        </div>

        <div className={styles.buttonGroup}>
          <Button
            appearance="primary"
            onClick={handleApplyStyle}
            disabled={loading || !styleName.trim()}
            icon={loading ? <Spinner size="tiny" /> : undefined}
            style={{ minWidth: "120px" }}
          >
            {loading ? "应用中..." : "应用样式 / Apply Style"}
          </Button>
          <Button appearance="secondary" onClick={handleReset} disabled={loading}>
            重置 / Reset
          </Button>
        </div>
      </Card>

      {result && (
        <div
          className={`${styles.resultMessage} ${result.success ? styles.success : styles.error}`}
        >
          <Text weight="semibold">
            {result.success ? <Checkmark24Regular /> : "❌"} {result.message}
          </Text>
        </div>
      )}

      {result && result.success && (
        <Card>
          <CardHeader>
            <Text size={300} weight="semibold">
              操作结果 / Operation Result
            </Text>
          </CardHeader>
          <Text size={200}>样式已成功应用到 {result.appliedCount} 个对象</Text>
          <Text size={200}>您可以在 Word 文档中查看样式应用效果</Text>
        </Card>
      )}
    </div>
  );
};
