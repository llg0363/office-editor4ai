/**
 * 文件名: AddStyleDebug.tsx
 * 创建日期: 2025/01/13
 * 依赖: @fluentui/react-components
 * 描述: addStyle 工具的调试组件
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
import { Info24Regular, Warning24Regular } from "@fluentui/react-icons";
import { addStyle, type AddStyleOptions, getDocumentStyles, type StyleInfo } from "../../../word-tools";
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
  alertContainer: {
    marginTop: "12px",
  },
  basedOnInputContainer: {
    display: "flex",
    flexDirection: "column",
    gap: "8px",
  },
  warningBanner: {
    marginTop: "8px",
  },
});

export const AddStyleDebug: React.FC = () => {
  const styles = useStyles();
  const [styleName, setStyleName] = useState("MyCustomStyle");
  const [styleType, setStyleType] = useState<"Paragraph" | "Character" | "Table" | "List">("Paragraph");
  const [basedOn, setBasedOn] = useState("");
  const [loading, setLoading] = useState(false);
  const [result, setResult] = useState<{ success: boolean; message: string } | null>(null);

  // Available styles for validation
  const [availableStyles, setAvailableStyles] = useState<StyleInfo[]>([]);
  const [loadingStyles, setLoadingStyles] = useState(false);
  const [basedOnWarning, setBasedOnWarning] = useState<string | null>(null);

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

  // Validate basedOn style
  const validateBasedOn = (value: string) => {
    if (!value.trim()) {
      setBasedOnWarning(null);
      return;
    }

    const trimmedValue = value.trim();
    const exists = availableStyles.some((style) => style.name === trimmedValue);

    if (!exists) {
      setBasedOnWarning(
        `警告: 样式 "${trimmedValue}" 不在当前文档的可用样式列表中。这可能会导致基于样式设置失败，但新样式仍会被创建。`
      );
    } else {
      setBasedOnWarning(null);
    }
  };

  const handleAddStyle = async () => {
    setLoading(true);
    setResult(null);

    // Validate basedOn before adding
    if (basedOn.trim()) {
      validateBasedOn(basedOn);
    }

    try {
      const options: AddStyleOptions = {
        styleName: styleName.trim(),
        styleType,
      };

      if (basedOn.trim()) {
        options.basedOn = basedOn.trim();
      }

      const addResult = await addStyle(options);

      if (addResult.success) {
        setResult({
          success: true,
          message: `样式 '${addResult.styleName}' 已成功添加！${basedOn.trim() ? ` (基于: ${basedOn.trim()})` : ""}`,
        });

        // Reload available styles after adding
        await loadAvailableStyles();
      } else {
        setResult({
          success: false,
          message: addResult.message || "添加样式失败",
        });
      }
    } catch (error) {
      console.error("添加样式失败:", error);
      setResult({
        success: false,
        message: `添加样式失败: ${error instanceof Error ? error.message : String(error)}`,
      });
    } finally {
      setLoading(false);
    }
  };

  const handleBasedOnChange = (value: string) => {
    setBasedOn(value);
    validateBasedOn(value);
  };

  const handleReset = () => {
    setStyleName("MyCustomStyle");
    setStyleType("Paragraph");
    setBasedOn("");
    setResult(null);
    setBasedOnWarning(null);
  };

  const handleClear = () => {
    setResult(null);
    setBasedOnWarning(null);
  };

  return (
    <div className={styles.container}>
      {/* API 版本信息 */}
      <ApiVersionInfo />

      <Card>
        <CardHeader>
          <Text size={400} weight="semibold">
            添加自定义样式 / Add Custom Style
          </Text>
        </CardHeader>

        <div className={styles.formRow}>
          <Label htmlFor="style-name" required>
            样式名称 / Style Name *
          </Label>
          <Input
            id="style-name"
            value={styleName}
            onChange={(e) => setStyleName(e.target.value)}
            placeholder="例如: MyCustomHeading"
          />
        </div>

        <div className={styles.formRow}>
          <Label required>样式类型 / Style Type *</Label>
          <RadioGroup
            value={styleType}
            onChange={(_, data) => setStyleType(data.value as typeof styleType)}
            className={styles.radioGroup}
          >
            <Radio value="Paragraph" label="段落 (Paragraph)" />
            <Radio value="Character" label="字符 (Character)" />
            <Radio value="Table" label="表格 (Table)" />
            <Radio value="List" label="列表 (List)" />
          </RadioGroup>
        </div>

        <div className={styles.basedOnInputContainer}>
          <Label htmlFor="based-on">基础样式 / Based On (可选)</Label>
          <div style={{ display: "flex", gap: "8px", alignItems: "flex-start" }}>
            <div style={{ flex: 1 }}>
              <Dropdown
                placeholder="从列表选择或手动输入..."
                selectedOptions={basedOn ? [basedOn] : []}
                onOptionSelect={(_, data) => handleBasedOnChange(data.selectedOptions[0] || "")}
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

        {basedOnWarning && (
          <MessageBar intent="warning" className={styles.warningBanner}>
            <Warning24Regular />
            <MessageBarBody>
              <Text size={200}>{basedOnWarning}</Text>
            </MessageBarBody>
          </MessageBar>
        )}

        <div className={styles.infoCard}>
          <Text size={200}>
            <strong>提示 / Tips:</strong>
          </Text>
          <Text size={200}>
            • 样式名称在文档中必须唯一
          </Text>
          <Text size={200}>
            • 常见的内置样式：Normal, Heading 1-3, Caption, Quote
          </Text>
          <Text size={200}>
            • 基于"Normal"创建段落样式是最常见的方式
          </Text>
        </div>

        <div className={styles.buttonGroup}>
          <Button
            appearance="primary"
            onClick={handleAddStyle}
            disabled={loading || !styleName.trim()}
            icon={loading ? <Spinner size="tiny" /> : undefined}
            style={{ minWidth: "120px" }}
          >
            {loading ? "添加中..." : "添加样式 / Add Style"}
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
            {result.success ? "✅" : "❌"} {result.message}
          </Text>
        </div>
      )}

      {result && result.success && (
        <Card>
          <CardHeader>
            <Text size={300} weight="semibold">
              下一步 / Next Steps
            </Text>
          </CardHeader>
          <Text size={200}>
            样式已成功添加！您现在可以：
          </Text>
          <Text size={200}>
            1. 在"获取样式"工具中验证新样式
          </Text>
          <Text size={200}>
            2. 使用"应用样式"工具将此样式应用到文档内容
          </Text>
          <Text size={200}>
            3. 在"追加文本"或"插入文本"工具的格式选项中使用此样式
          </Text>
        </Card>
      )}
    </div>
  );
};
