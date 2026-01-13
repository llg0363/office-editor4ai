/**
 * 文件名: TextInsertion.tsx
 * 作者: JQQ
 * 创建日期: 2025-11-28
 * 最后修改日期: 2026-01-13
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: @fluentui/react-components
 * 描述: insertText 工具的调试组件，支持完整的 format 和 location 控制
 */

import * as React from "react";
import { useState } from "react";
import {
  Button,
  Field,
  Textarea,
  tokens,
  makeStyles,
  Input,
  Label,
  Switch,
  Spinner,
  Dropdown,
  Option,
} from "@fluentui/react-components";
import { type InsertTextOptions, getDocumentStyles, type StyleInfo } from "../../word-tools";

interface TextInsertionProps {
  // 插入文本的回调函数 / Callback function to insert text
  insertText?: (options: InsertTextOptions) => Promise<import("../../word-tools").InsertTextResult>;
}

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
  formatContainer: {
    padding: "12px",
    backgroundColor: tokens.colorNeutralBackground2,
    borderRadius: tokens.borderRadiusMedium,
    marginTop: "8px",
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
  locationSwitches: {
    display: "flex",
    gap: "16px",
    flexWrap: "wrap",
  },
  locationSwitch: {
    display: "flex",
    alignItems: "center",
    gap: "8px",
  },
});

const TextInsertion: React.FC<TextInsertionProps> = (props: TextInsertionProps) => {
  const styles = useStyles();
  const [text, setText] = useState<string>("这是要插入的文本");
  const [loading, setLoading] = useState(false);
  const [location, setLocation] = useState<"Cursor" | "Start" | "End">("Cursor");
  const [applyFormat, setApplyFormat] = useState(false);
  const [fontName, setFontName] = useState("Arial");
  const [fontSize, setFontSize] = useState("14");
  const [bold, setBold] = useState(false);
  const [italic, setItalic] = useState(false);
  const [color, setColor] = useState("#000000");
  const [result, setResult] = useState<{ success: boolean; message: string } | null>(null);

  // Word style related state
  const [availableStyles, setAvailableStyles] = useState<StyleInfo[]>([]);
  const [selectedStyle, setSelectedStyle] = useState<string>("");
  const [loadingStyles, setLoadingStyles] = useState(false);

  // Load available styles on mount
  React.useEffect(() => {
    loadStyles();
  }, []);

  const loadStyles = async () => {
    setLoadingStyles(true);
    try {
      const styles = await getDocumentStyles({
        includeBuiltIn: true,
        includeCustom: true,
        includeUnused: false,
      });
      setAvailableStyles(styles);
    } catch (error) {
      console.error("加载样式失败:", error);
    } finally {
      setLoadingStyles(false);
    }
  };

  const handleTextInsertion = async () => {
    if (!props.insertText) {
      setResult({
        success: false,
        message: "insertText 函数未提供",
      });
      return;
    }

    setLoading(true);
    setResult(null);

    try {
      const format = applyFormat
        ? {
            fontName,
            fontSize: parseInt(fontSize),
            bold,
            italic,
            color,
            styleName: selectedStyle || undefined,
          }
        : undefined;

      const insertResult = await props.insertText({
        text,
        location,
        format,
      });

      setResult({
        success: insertResult.inserted,
        message: `文本已成功插入到${location === "Cursor" ? "光标位置" : location === "Start" ? "文档开头" : "文档末尾"}${applyFormat ? "（已应用格式）" : ""}${selectedStyle ? `，样式: ${selectedStyle}` : ""}`,
      });
    } catch (error) {
      console.error("插入文本失败:", error);
      setResult({
        success: false,
        message: `插入文本失败: ${error instanceof Error ? error.message : String(error)}`,
      });
    } finally {
      setLoading(false);
    }
  };

  const handleTextChange = (event: React.ChangeEvent<HTMLTextAreaElement>) => {
    setText(event.target.value);
  };

  return (
    <div className={styles.container}>
      <div className={styles.formRow}>
        <Label htmlFor="text-content-input">要插入的文本内容:</Label>
        <Textarea
          id="text-content-input"
          value={text}
          onChange={handleTextChange}
          resize="vertical"
          rows={3}
        />
      </div>

      <div className={styles.formRow}>
        <Label>插入位置:</Label>
        <div className={styles.locationSwitches}>
          <div className={styles.locationSwitch}>
            <Switch
              checked={location === "Cursor"}
              onChange={(_, data) => data.checked && setLocation("Cursor")}
              label="光标位置"
            />
          </div>
          <div className={styles.locationSwitch}>
            <Switch
              checked={location === "Start"}
              onChange={(_, data) => data.checked && setLocation("Start")}
              label="文档开头"
            />
          </div>
          <div className={styles.locationSwitch}>
            <Switch
              checked={location === "End"}
              onChange={(_, data) => data.checked && setLocation("End")}
              label="文档末尾"
            />
          </div>
        </div>
      </div>

      <Switch
        label="应用文本格式"
        checked={applyFormat}
        onChange={(_, data) => setApplyFormat(data.checked)}
      />

      {applyFormat && (
        <div className={styles.formatContainer}>
          <div className={styles.formRow}>
            <Label htmlFor="font-name-input">字体名称:</Label>
            <Input
              id="font-name-input"
              value={fontName}
              onChange={(e) => setFontName(e.target.value)}
            />
          </div>

          <div className={styles.formRow}>
            <Label>字体大小:</Label>
            <Input
              type="number"
              value={fontSize}
              onChange={(e) => setFontSize(e.target.value)}
              min="1"
              max="72"
            />
          </div>

          <div className={styles.formRow}>
            <Switch label="加粗" checked={bold} onChange={(_, data) => setBold(data.checked)} />
            <Switch label="斜体" checked={italic} onChange={(_, data) => setItalic(data.checked)} />
          </div>

          <div className={styles.formRow}>
            <Label>字体颜色:</Label>
            <input
              type="color"
              value={color}
              onChange={(e) => setColor(e.target.value)}
              style={{ width: "60px", height: "30px", padding: "2px" }}
            />
          </div>

          <div className={styles.formRow}>
            <Label>
              Word 样式（可选，将覆盖直接格式）
              {loadingStyles && <Spinner size="tiny" style={{ marginLeft: "8px" }} />}
            </Label>
            <Dropdown
              placeholder="选择 Word 样式..."
              selectedOptions={selectedStyle ? [selectedStyle] : []}
              onOptionSelect={(_, data) => setSelectedStyle(data.selectedOptions[0] || "")}
            >
              {availableStyles.map((style) => (
                <Option key={style.name} value={style.name} text={`${style.name} (${style.type})`}>
                  {style.name} ({style.type})
                </Option>
              ))}
            </Dropdown>
            <Button appearance="subtle" size="small" onClick={loadStyles} disabled={loadingStyles}>
              刷新样式列表
            </Button>
          </div>
        </div>
      )}

      <div className={styles.buttonGroup}>
        <Button
          appearance="primary"
          onClick={handleTextInsertion}
          disabled={loading || !text || !props.insertText}
          icon={loading ? <Spinner size="tiny" /> : undefined}
        >
          {loading ? "正在插入..." : "插入文本"}
        </Button>
      </div>

      {result && (
        <div
          className={`${styles.resultMessage} ${result.success ? styles.success : styles.error}`}
        >
          {result.message}
        </div>
      )}
    </div>
  );
};

export default TextInsertion;
