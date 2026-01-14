/**
 * 文件名: CursorControlDebug.tsx
 * 作者: JQQ
 * 创建日期: 2025/01/14
 * 最后修改日期: 2025/01/14
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: @fluentui/react-components
 * 描述: 光标控制工具的调试组件
 */

import * as React from "react";
import { useState } from "react";
import {
  Button,
  makeStyles,
  tokens,
  Spinner,
  Input,
  Dropdown,
  Card,
  CardHeader,
  Text,
  Tooltip,
  Option,
} from "@fluentui/react-components";
import {
  getSelection,
  moveCursor,
  expandSelection,
  collapseSelection,
  type SelectionInfo,
  type MoveCursorOptions,
  type ExpandSelectionOptions,
} from "@/word-tools";

const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    width: "100%",
    gap: "16px",
    padding: "8px",
  },
  section: {
    width: "100%",
    display: "flex",
    flexDirection: "column",
    gap: "12px",
    marginBottom: "8px",
    padding: "12px",
    backgroundColor: tokens.colorNeutralBackground2,
    borderRadius: tokens.borderRadiusMedium,
  },
  sectionTitle: {
    fontSize: tokens.fontSizeBase500,
    fontWeight: tokens.fontWeightSemibold,
    marginBottom: "4px",
  },
  buttonContainer: {
    width: "100%",
    display: "flex",
    gap: "8px",
    justifyContent: "center",
    flexWrap: "wrap" as const,
  },
  resultText: {
    fontSize: tokens.fontSizeBase100,
    fontFamily: tokens.fontFamilyMonospace,
    whiteSpace: "pre-wrap" as const,
    wordBreak: "break-word" as const,
  },
  errorText: {
    color: tokens.colorPaletteRedForeground1,
  },
  successText: {
    color: tokens.colorPaletteGreenForeground1,
  },
  inputRow: {
    display: "flex",
    gap: "8px",
    alignItems: "center",
    width: "100%",
    flexWrap: "wrap" as const,
  },
  inputField: {
    flex: 1,
    minWidth: "120px",
  },
  resultContainer: {
    width: "100%",
    marginTop: "12px",
    padding: "8px",
    backgroundColor: tokens.colorNeutralBackground1,
    borderRadius: tokens.borderRadiusSmall,
    borderLeft: `3px solid ${tokens.colorBrandStroke1}`,
  },
  resultTitle: {
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
    marginBottom: "4px",
    color: tokens.colorNeutralForeground1,
  },
});

/**
 * 光标控制调试组件
 * Cursor Control Debug Component
 */
export const CursorControlDebug: React.FC = () => {
  const styles = useStyles();

  // 状态管理 / State management
  const [loading, setLoading] = useState(false);

  // 为每个功能区域创建独立的结果状态
  const [getSelectionResult, setGetSelectionResult] = useState<{
    error?: string;
    success?: string;
    data?: SelectionInfo;
  } | null>(null);

  const [moveDirectionResult, setMoveDirectionResult] = useState<{
    error?: string;
    success?: string;
    data?: SelectionInfo;
  } | null>(null);

  const [moveAbsoluteResult, setMoveAbsoluteResult] = useState<{
    error?: string;
    success?: string;
    data?: SelectionInfo;
  } | null>(null);

  const [moveRelativeResult, setMoveRelativeResult] = useState<{
    error?: string;
    success?: string;
    data?: SelectionInfo;
  } | null>(null);

  const [goToResult, setGoToResult] = useState<{
    error?: string;
    success?: string;
    data?: SelectionInfo;
  } | null>(null);

  const [expandSelectionResult, setExpandSelectionResult] = useState<{
    error?: string;
    success?: string;
    data?: SelectionInfo;
  } | null>(null);

  const [collapseSelectionResult, setCollapseSelectionResult] = useState<{
    error?: string;
    success?: string;
    data?: SelectionInfo;
  } | null>(null);

  // getSelection - 无参数
  const handleGetSelection = async () => {
    setLoading(true);
    setGetSelectionResult(null);

    try {
      const info = await getSelection();
      setGetSelectionResult({ success: "✅ 获取选区信息成功", data: info });
    } catch (err) {
      const errorMessage = err instanceof Error ? err.message : String(err);
      setGetSelectionResult({ error: "❌ 获取失败: " + errorMessage });
    } finally {
      setLoading(false);
    }
  };

  // moveCursor - 模式1: 方向移动
  const [moveDirection, setMoveDirection] = useState<"left" | "right" | "up" | "down">("right");
  const [moveCount, setMoveCount] = useState<string>("1");
  const [moveUnit, setMoveUnit] = useState<"character" | "word" | "sentence" | "paragraph">("character");

  const handleMoveDirection = async () => {
    setLoading(true);
    setMoveDirectionResult(null);

    try {
      const count = parseInt(moveCount) || 1;
      const options: MoveCursorOptions = {
        direction: moveDirection,
        count,
        unit: moveUnit,
      };
      const info = await moveCursor(options);
      setMoveDirectionResult({ success: `✅ 移动光标成功: ${moveDirection} ${count} ${moveUnit}`, data: info });
    } catch (err) {
      const errorMessage = err instanceof Error ? err.message : String(err);
      setMoveDirectionResult({ error: "❌ 移动失败: " + errorMessage });
    } finally {
      setLoading(false);
    }
  };

  // moveCursor - 模式2: 绝对位置
  const [absolutePosition, setAbsolutePosition] = useState<string>("100");

  const handleMoveAbsolute = async () => {
    setLoading(true);
    setMoveAbsoluteResult(null);

    try {
      const pos = parseInt(absolutePosition) || 0;
      const options: MoveCursorOptions = { absolutePosition: pos };
      const info = await moveCursor(options);
      setMoveAbsoluteResult({ success: `✅ 移动到绝对位置成功: ${pos}`, data: info });
    } catch (err) {
      const errorMessage = err instanceof Error ? err.message : String(err);
      setMoveAbsoluteResult({ error: "❌ 移动失败: " + errorMessage });
    } finally {
      setLoading(false);
    }
  };

  // moveCursor - 模式3: 相对偏移
  const [relativeOffset, setRelativeOffset] = useState<string>("10");

  const handleMoveRelative = async () => {
    setLoading(true);
    setMoveRelativeResult(null);

    try {
      const offset = parseInt(relativeOffset) || 0;
      const options: MoveCursorOptions = { relativeOffset: offset };
      const info = await moveCursor(options);
      setMoveRelativeResult({ success: `✅ 相对偏移成功: ${offset > 0 ? "+" : ""}${offset}`, data: info });
    } catch (err) {
      const errorMessage = err instanceof Error ? err.message : String(err);
      setMoveRelativeResult({ error: "❌ 移动失败: " + errorMessage });
    } finally {
      setLoading(false);
    }
  };

  // moveCursor - 模式4: 语义跳转
  const [goToWhat, setGoToWhat] = useState<"Page" | "Table" | "Heading" | "Section">("Page");
  const [goToWhich, setGoToWhich] = useState<"next" | "previous" | "absolute">("next");
  const [goToCount, setGoToCount] = useState<string>("1");

  const handleGoTo = async () => {
    setLoading(true);
    setGoToResult(null);

    try {
      const count = parseInt(goToCount) || 1;
      const options: MoveCursorOptions = {
        goTo: {
          what: goToWhat,
          which: goToWhich,
          count,
        },
      };
      const info = await moveCursor(options);
      setGoToResult({ success: `✅ 跳转成功: ${goToWhich} ${goToWhat} (第${count}个)`, data: info });
    } catch (err) {
      const errorMessage = err instanceof Error ? err.message : String(err);
      setGoToResult({ error: "❌ 跳转失败: " + errorMessage });
    } finally {
      setLoading(false);
    }
  };

  // expandSelection
  const [expandUnit, setExpandUnit] = useState<"Character" | "Word" | "Sentence" | "Paragraph" | "Line" | "Table">("Word");
  const [expandDirection, setExpandDirection] = useState<"forward" | "backward" | "both">("forward");

  const handleExpandSelection = async () => {
    setLoading(true);
    setExpandSelectionResult(null);

    try {
      const options: ExpandSelectionOptions = {
        unit: expandUnit,
        direction: expandDirection,
      };
      const info = await expandSelection(options);
      setExpandSelectionResult({ success: `✅ 扩展选区成功: ${expandDirection} ${expandUnit}`, data: info });
    } catch (err) {
      const errorMessage = err instanceof Error ? err.message : String(err);
      setExpandSelectionResult({ error: "❌ 扩展失败: " + errorMessage });
    } finally {
      setLoading(false);
    }
  };

  // collapseSelection
  const handleCollapseSelection = async () => {
    setLoading(true);
    setCollapseSelectionResult(null);

    try {
      const info = await collapseSelection();
      setCollapseSelectionResult({ success: "✅ 折叠选区成功", data: info });
    } catch (err) {
      const errorMessage = err instanceof Error ? err.message : String(err);
      setCollapseSelectionResult({ error: "❌ 折叠失败: " + errorMessage });
    } finally {
      setLoading(false);
    }
  };

  // 下拉选项 / Dropdown options (FluentUI v9 format)
  const directionOptions = [
    { id: "left", children: "向左" },
    { id: "right", children: "向右" },
    { id: "up", children: "向上" },
    { id: "down", children: "向下" },
  ];

  const moveUnitOptions = [
    { id: "character", children: "字符" },
    { id: "word", children: "单词" },
    { id: "sentence", children: "句子" },
    { id: "paragraph", children: "段落" },
  ];

  const expandUnitOptions = [
    { id: "Character", children: "字符" },
    { id: "Word", children: "单词" },
    { id: "Sentence", children: "句子" },
    { id: "Paragraph", children: "段落" },
    { id: "Line", children: "行" },
    { id: "Table", children: "表格" },
  ];

  const expandDirectionOptions = [
    { id: "forward", children: "向前" },
    { id: "backward", children: "向后" },
    { id: "both", children: "双向" },
  ];

  const goToWhatOptions = [
    { id: "Page", children: "页面" },
    { id: "Table", children: "表格" },
    { id: "Heading", children: "标题" },
    { id: "Section", children: "节" },
    { id: "Line", children: "行" },
    { id: "Comment", children: "批注" },
  ];

  const goToWhichOptions = [
    { id: "next", children: "下一个" },
    { id: "previous", children: "上一个" },
    { id: "absolute", children: "第N个" },
  ];

  // 结果展示组件 / Result display component
  const ResultDisplay = ({
    result,
  }: {
    result: { error?: string; success?: string; data?: SelectionInfo } | null;
  }) => {
    if (!result) return null;

    return (
      <div className={styles.resultContainer}>
        {result.error && (
          <Text className={`${styles.resultTitle} ${styles.errorText}`}>{result.error}</Text>
        )}
        {result.success && !result.error && (
          <Text className={`${styles.resultTitle} ${styles.successText}`}>{result.success}</Text>
        )}
        {result.data && (
          <Text className={styles.resultText}>
            {JSON.stringify(result.data, null, 2)}
          </Text>
        )}
      </div>
    );
  };

  return (
    <div className={styles.container}>
      {loading && <Spinner label="加载中..." />}

      {/* 1. getSelection */}
      <Card className={styles.section}>
        <CardHeader>
          <Text className={styles.sectionTitle}>1. 获取选区信息</Text>
        </CardHeader>
        <div className={styles.buttonContainer}>
          <Tooltip content="获取当前选区或光标的位置和状态信息" relationship="label">
            <Button appearance="primary" onClick={handleGetSelection} disabled={loading}>
              获取选区信息
            </Button>
          </Tooltip>
        </div>
        <ResultDisplay result={getSelectionResult} />
      </Card>

      {/* 2. moveCursor - 方向移动 */}
      <Card className={styles.section}>
        <CardHeader>
          <Text className={styles.sectionTitle}>2. 移动光标 - 方向移动</Text>
        </CardHeader>
        <div className={styles.inputRow}>
          <Dropdown
            selectedOptions={[moveDirection]}
            onOptionSelect={(_, data) => setMoveDirection(data.selectedOptions[0] as typeof moveDirection)}
            className={styles.inputField}
          >
            {directionOptions.map((option) => (
              <Option key={option.id}>{option.children}</Option>
            ))}
          </Dropdown>
          <Input
            type="number"
            value={moveCount}
            onChange={(_, data) => setMoveCount(data.value)}
            placeholder="数量"
            className={styles.inputField}
          />
          <Dropdown
            selectedOptions={[moveUnit]}
            onOptionSelect={(_, data) => setMoveUnit(data.selectedOptions[0] as typeof moveUnit)}
            className={styles.inputField}
          >
            {moveUnitOptions.map((option) => (
              <Option key={option.id}>{option.children}</Option>
            ))}
          </Dropdown>
          <Button appearance="primary" onClick={handleMoveDirection} disabled={loading}>
            移动
          </Button>
        </div>
        <ResultDisplay result={moveDirectionResult} />
      </Card>

      {/* 3. moveCursor - 绝对位置 */}
      <Card className={styles.section}>
        <CardHeader>
          <Text className={styles.sectionTitle}>3. 移动光标 - 绝对位置</Text>
        </CardHeader>
        <div className={styles.inputRow}>
          <Input
            type="number"
            value={absolutePosition}
            onChange={(_, data) => setAbsolutePosition(data.value)}
            placeholder="字符位置"
            className={styles.inputField}
          />
          <Button appearance="primary" onClick={handleMoveAbsolute} disabled={loading}>
            跳转
          </Button>
        </div>
        <ResultDisplay result={moveAbsoluteResult} />
      </Card>

      {/* 4. moveCursor - 相对偏移 */}
      <Card className={styles.section}>
        <CardHeader>
          <Text className={styles.sectionTitle}>4. 移动光标 - 相对偏移</Text>
        </CardHeader>
        <div className={styles.inputRow}>
          <Input
            type="number"
            value={relativeOffset}
            onChange={(_, data) => setRelativeOffset(data.value)}
            placeholder="偏移量"
            className={styles.inputField}
          />
          <Button appearance="primary" onClick={handleMoveRelative} disabled={loading}>
            偏移
          </Button>
        </div>
        <ResultDisplay result={moveRelativeResult} />
      </Card>

      {/* 5. moveCursor - 语义跳转 */}
      <Card className={styles.section}>
        <CardHeader>
          <Text className={styles.sectionTitle}>5. 移动光标 - 语义跳转</Text>
        </CardHeader>
        <div className={styles.inputRow}>
          <Dropdown
            selectedOptions={[goToWhat]}
            onOptionSelect={(_, data) => setGoToWhat(data.selectedOptions[0] as typeof goToWhat)}
            className={styles.inputField}
          >
            {goToWhatOptions.map((option) => (
              <Option key={option.id}>{option.children}</Option>
            ))}
          </Dropdown>
          <Dropdown
            selectedOptions={[goToWhich]}
            onOptionSelect={(_, data) => setGoToWhich(data.selectedOptions[0] as typeof goToWhich)}
            className={styles.inputField}
          >
            {goToWhichOptions.map((option) => (
              <Option key={option.id}>{option.children}</Option>
            ))}
          </Dropdown>
          <Input
            type="number"
            value={goToCount}
            onChange={(_, data) => setGoToCount(data.value)}
            placeholder="数量"
            className={styles.inputField}
          />
          <Button appearance="primary" onClick={handleGoTo} disabled={loading}>
            跳转
          </Button>
        </div>
        <ResultDisplay result={goToResult} />
      </Card>

      {/* 6. expandSelection */}
      <Card className={styles.section}>
        <CardHeader>
          <Text className={styles.sectionTitle}>6. 扩展选区</Text>
        </CardHeader>
        <div className={styles.inputRow}>
          <Dropdown
            selectedOptions={[expandUnit]}
            onOptionSelect={(_, data) => setExpandUnit(data.selectedOptions[0] as typeof expandUnit)}
            className={styles.inputField}
          >
            {expandUnitOptions.map((option) => (
              <Option key={option.id}>{option.children}</Option>
            ))}
          </Dropdown>
          <Dropdown
            selectedOptions={[expandDirection]}
            onOptionSelect={(_, data) => setExpandDirection(data.selectedOptions[0] as typeof expandDirection)}
            className={styles.inputField}
          >
            {expandDirectionOptions.map((option) => (
              <Option key={option.id}>{option.children}</Option>
            ))}
          </Dropdown>
          <Button appearance="primary" onClick={handleExpandSelection} disabled={loading}>
            扩展
          </Button>
        </div>
        <ResultDisplay result={expandSelectionResult} />
      </Card>

      {/* 7. collapseSelection */}
      <Card className={styles.section}>
        <CardHeader>
          <Text className={styles.sectionTitle}>7. 折叠选区</Text>
        </CardHeader>
        <div className={styles.buttonContainer}>
          <Tooltip content="将选区折叠为光标点" relationship="label">
            <Button appearance="primary" onClick={handleCollapseSelection} disabled={loading}>
              折叠选区
            </Button>
          </Tooltip>
        </div>
        <ResultDisplay result={collapseSelectionResult} />
      </Card>
    </div>
  );
};
