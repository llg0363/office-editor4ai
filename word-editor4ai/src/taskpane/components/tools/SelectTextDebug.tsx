/**
 * 文件名: SelectTextDebug.tsx
 * 作者: JQQ
 * 创建日期: 2025/01/15
 * 最后修改日期: 2025/01/15
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: @fluentui/react-components
 * 描述: selectText 工具的调试组件
 */

import * as React from "react";
import { useState } from "react";
import {
  Button,
  Input,
  Label,
  makeStyles,
  Spinner,
  Switch,
  Select,
  Card,
  CardHeader,
  Divider,
  tokens,
} from "@fluentui/react-components";
import { selectText, type SelectTextOptions } from "@/word-tools";

const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    gap: "16px",
    padding: "16px",
  },
  section: {
    display: "flex",
    flexDirection: "column",
    gap: "12px",
    padding: "12px",
    backgroundColor: tokens.colorNeutralBackground2,
    borderRadius: tokens.borderRadiusMedium,
  },
  formRow: {
    display: "flex",
    flexDirection: "column",
    gap: "8px",
  },
  inlineRow: {
    display: "flex",
    gap: "8px",
    alignItems: "flex-end",
  },
  buttonGroup: {
    display: "flex",
    gap: "8px",
    marginTop: "12px",
  },
  resultCard: {
    width: "100%",
  },
  resultMessage: {
    padding: "12px",
    borderRadius: tokens.borderRadiusMedium,
  },
  success: {
    backgroundColor: tokens.colorPaletteGreenBackground2,
    color: tokens.colorPaletteGreenForeground1,
  },
  error: {
    backgroundColor: tokens.colorPaletteRedBackground2,
    color: tokens.colorPaletteRedForeground1,
  },
  infoBox: {
    padding: "12px",
    backgroundColor: tokens.colorNeutralBackground3,
    borderRadius: tokens.borderRadiusMedium,
    marginTop: "8px",
  },
});

export const SelectTextDebug: React.FC = () => {
  const styles = useStyles();

  const [loading, setLoading] = useState(false);
  const [searchText, setSearchText] = useState("文本");
  const [matchCase, setMatchCase] = useState(false);
  const [matchWholeWord, setMatchWholeWord] = useState(false);
  const [matchWildcards, setMatchWildcards] = useState(false);
  const [selectionMode, setSelectionMode] = useState<"select" | "start" | "end">("select");
  const [selectIndex, setSelectIndex] = useState("1");

  const [result, setResult] = useState<{
    success: boolean;
    message: string;
    details?: {
      matchCount: number;
      selectedIndex: number;
      selectedText: string;
      selectionInfo?: {
        type: "Normal" | "NoSelection" | "InsertionPoint";
        start?: number;
        end?: number;
        text?: string;
        isEmpty: boolean;
      };
    };
  } | null>(null);

  const handleSelect = async () => {
    if (!searchText.trim()) {
      setResult({
        success: false,
        message: "请输入搜索文本",
      });
      return;
    }

    setLoading(true);
    setResult(null);

    try {
      const options: SelectTextOptions = {
        searchText: searchText.trim(),
        searchOptions: {
          matchCase,
          matchWholeWord,
          matchWildcards,
        },
        selectionMode,
        selectIndex: parseInt(selectIndex) || 1,
      };

      const selectResult = await selectText(options);

      if (selectResult.success) {
        setResult({
          success: true,
          message: `成功选中文本（第 ${selectResult.selectedIndex}/${selectResult.matchCount} 个匹配项）`,
          details: {
            matchCount: selectResult.matchCount,
            selectedIndex: selectResult.selectedIndex,
            selectedText: selectResult.selectedText,
            selectionInfo: selectResult.selectionInfo,
          },
        });
      } else {
        setResult({
          success: false,
          message: `未找到匹配的文本 "${searchText}"`,
          details: {
            matchCount: selectResult.matchCount,
            selectedIndex: 0,
            selectedText: "",
          },
        });
      }
    } catch (error) {
      console.error("选中文本失败:", error);
      setResult({
        success: false,
        message: `选中文本失败: ${error instanceof Error ? error.message : String(error)}`,
      });
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className={styles.container}>
      <div className={styles.section}>
        <div className={styles.formRow}>
          <Label weight="semibold">搜索文本</Label>
          <Input
            value={searchText}
            onChange={(_, data) => setSearchText(data.value)}
            placeholder="要搜索并选中的文本"
          />
        </div>

        <Divider />

        <div className={styles.formRow}>
          <Switch
            checked={matchCase}
            onChange={(_, data) => setMatchCase(data.checked)}
            label="区分大小写"
          />
        </div>

        <div className={styles.formRow}>
          <Switch
            checked={matchWholeWord}
            onChange={(_, data) => setMatchWholeWord(data.checked)}
            label="全字匹配"
          />
        </div>

        <div className={styles.formRow}>
          <Switch
            checked={matchWildcards}
            onChange={(_, data) => setMatchWildcards(data.checked)}
            label="使用通配符"
          />
        </div>
      </div>

      <Divider />

      <div className={styles.section}>
        <div className={styles.formRow}>
          <Label weight="semibold">选择模式</Label>
          <Select
            value={selectionMode}
            onChange={(_, data) => setSelectionMode(data.value as "select" | "start" | "end")}
          >
            <option value="select">选中整个范围</option>
            <option value="start">定位到起始位置</option>
            <option value="end">定位到结束位置</option>
          </Select>
        </div>

        <div className={styles.formRow}>
          <Label>选择第几个匹配项</Label>
          <Input
            type="number"
            min="1"
            value={selectIndex}
            onChange={(_, data) => setSelectIndex(data.value)}
            placeholder="1"
          />
        </div>
      </div>

      <div className={styles.buttonGroup}>
        <Button appearance="primary" onClick={handleSelect} disabled={loading}>
          {loading ? <Spinner size="tiny" /> : "搜索并选中"}
        </Button>
      </div>

      {result && (
        <Card className={styles.resultCard}>
          <CardHeader header={result.success ? "✅ 成功" : "❌ 失败"} />
          <div
            className={`${styles.resultMessage} ${result.success ? styles.success : styles.error}`}
          >
            {result.message}
          </div>
          {result.details && (
            <div className={styles.infoBox}>
              <div>
                <strong>匹配项总数:</strong> {result.details.matchCount}
              </div>
              <div>
                <strong>选中的索引:</strong> {result.details.selectedIndex}
              </div>
              <div>
                <strong>选中的文本:</strong> &quot;{result.details.selectedText}&quot;
              </div>
              {result.details.selectionInfo && (
                <>
                  <div>
                    <strong>起始位置:</strong> {result.details.selectionInfo.start}
                  </div>
                  <div>
                    <strong>结束位置:</strong> {result.details.selectionInfo.end}
                  </div>
                  <div>
                    <strong>是否为空:</strong> {result.details.selectionInfo.isEmpty ? "是" : "否"}
                  </div>
                </>
              )}
            </div>
          )}
        </Card>
      )}
    </div>
  );
};
