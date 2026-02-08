# Office 工具开发参考文档

本文档包含详细的代码模板和实现参考，仅在需要时加载。

## 1. word-tools 函数模板

### 1.1 完整文件模板

```typescript
/**
 * 文件名: <toolName>.ts
 * 作者: JQQ
 * 创建日期: YYYY/MM/DD
 * 最后修改日期: YYYY/MM/DD
 * 版权: 2023 JQQ. All rights reserved.
 * 描述: <工具功能描述>
 */

import type {
  // 从 types.ts 导入需要的类型
} from "./types";

/**
 * <工具名称>选项 / <Tool Name> Options
 */
export interface <ToolName>Options {
  /** 是否包含文本内容，默认为 true / Include text content, default true */
  includeText?: boolean;
  /** 是否包含详细的元数据，默认为 false / Include detailed metadata, default false */
  detailedMetadata?: boolean;
  /** 文本内容的最大长度，默认不限制 / Max text length, default unlimited */
  maxTextLength?: number;
}

/**
 * <工具名称>结果 / <Tool Name> Result
 */
export interface <ToolName>Result {
  /** 结果字段描述（中文）/ Result field description (English) */
  fieldName: FieldType;
}

/**
 * <功能描述>
 * <Function description in English>
 *
 * @param options - 选项参数 / Options parameter
 * @returns Promise<<ToolName>Result> 返回结果 / Return result
 *
 * @remarks
 * 注意事项说明
 * Note: Important remarks
 *
 * @example
 * ```typescript
 * const result = await <toolName>({
 *   includeText: true,
 *   detailedMetadata: false,
 * });
 * console.log(result.fieldName);
 * ```
 */
export async function <toolName>(
  options: <ToolName>Options = {}
): Promise<<ToolName>Result> {
  const {
    includeText = true,
    detailedMetadata = false,
    maxTextLength,
  } = options;

  try {
    return await Word.run(async (context) => {
      // 1. 获取目标对象 / Get target object
      const document = context.document;
      const body = document.body;
      
      // 2. 批量加载属性（优化性能）/ Batch load properties (optimize performance)
      // eslint-disable-next-line office-addins/no-navigational-load -- 必须预加载导航属性
      body.load("text,paragraphs");
      await context.sync();

      // 3. 加载集合项 / Load collection items
      const paragraphs = body.paragraphs;
      paragraphs.load("items");
      await context.sync();

      // 4. 批量加载详细属性 / Batch load detailed properties
      for (const paragraph of paragraphs.items) {
        paragraph.load("text,style,alignment");
      }
      await context.sync();

      // 5. 处理数据并返回结果 / Process data and return result
      const result: <ToolName>Result = {
        fieldName: processedValue,
      };

      return result;
    });
  } catch (error) {
    console.error("<错误描述> / <Error description>:", error);
    throw error;
  }
}
```

### 1.2 Office.js 最佳实践详解

#### 批量加载属性

```typescript
// ✅ 正确：一次性加载多个属性
paragraph.load("text,style,alignment,firstLineIndent,leftIndent");

// ❌ 错误：多次单独加载
paragraph.load("text");
paragraph.load("style");
paragraph.load("alignment");
```

#### 最小化 sync 调用

```typescript
// ✅ 正确：批量操作后统一 sync
for (const paragraph of paragraphs.items) {
  paragraph.load("text,style");
}
await context.sync(); // 一次 sync

// ❌ 错误：每次操作都 sync
for (const paragraph of paragraphs.items) {
  paragraph.load("text,style");
  await context.sync(); // 多次 sync，性能差
}
```

#### 导航属性加载

```typescript
// 导航属性需要特殊处理，添加 eslint 注释说明原因
// eslint-disable-next-line office-addins/no-navigational-load -- 必须预加载导航属性以访问 pages
bodyRange.load("pages");
await context.sync();
```

---

## 2. 调试组件模板

### 2.1 完整组件模板

```typescript
/**
 * 文件名: <ToolName>Debug.tsx
 * 作者: JQQ
 * 创建日期: YYYY/MM/DD
 * 最后修改日期: YYYY/MM/DD
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: @fluentui/react-components
 * 描述: <工具名称>调试组件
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
  Input,
} from "@fluentui/react-components";
import {
  <toolName>,
  type <ToolName>Options,
  type <ToolName>Result,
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
  errorMessage: {
    color: tokens.colorPaletteRedForeground1,
    fontSize: tokens.fontSizeBase300,
    padding: "16px",
    textAlign: "center",
  },
  successMessage: {
    color: tokens.colorPaletteGreenForeground1,
    fontSize: tokens.fontSizeBase300,
    padding: "16px",
    textAlign: "center",
  },
  resultCard: {
    width: "100%",
  },
  emptyState: {
    textAlign: "center",
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase300,
    padding: "32px 16px",
  },
});

const <ToolName>Debug: React.FC = () => {
  const styles = useStyles();

  // 状态管理 / State management
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [successMessage, setSuccessMessage] = useState<string | null>(null);
  const [result, setResult] = useState<<ToolName>Result | null>(null);

  // 选项状态 / Option states
  const [includeText, setIncludeText] = useState(true);
  const [detailedMetadata, setDetailedMetadata] = useState(false);

  // 执行函数 / Execute function
  const handleExecute = async () => {
    setLoading(true);
    setError(null);
    setSuccessMessage(null);

    try {
      const options: <ToolName>Options = {
        includeText,
        detailedMetadata,
      };

      const data = await <toolName>(options);
      setResult(data);
      setSuccessMessage("操作成功");
    } catch (err) {
      console.error("操作失败:", err);
      setError(err instanceof Error ? err.message : "操作失败");
      setResult(null);
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className={styles.container}>
      {/* 选项配置区 / Options configuration */}
      <div className={styles.optionsContainer}>
        <Label weight="semibold">获取选项</Label>
        <div className={styles.optionRow}>
          <Label>包含文本内容</Label>
          <Switch
            checked={includeText}
            onChange={(_e, data) => setIncludeText(data.checked)}
          />
        </div>
        <div className={styles.optionRow}>
          <Label>详细元数据</Label>
          <Switch
            checked={detailedMetadata}
            onChange={(_e, data) => setDetailedMetadata(data.checked)}
          />
        </div>
      </div>

      {/* 操作按钮区 / Action buttons */}
      <div className={styles.buttonContainer}>
        <Button
          appearance="primary"
          size="large"
          onClick={handleExecute}
          disabled={loading}
        >
          {loading ? <Spinner size="tiny" /> : "执行操作"}
        </Button>
      </div>

      {/* 状态显示区 / Status display */}
      {error && <div className={styles.errorMessage}>❌ {error}</div>}
      {successMessage && (
        <div className={styles.successMessage}>✅ {successMessage}</div>
      )}

      {/* 空状态 / Empty state */}
      {!loading && !error && !result && (
        <div className={styles.emptyState}>
          点击按钮执行操作
        </div>
      )}

      {/* 结果展示区 / Result display */}
      {result && (
        <Card className={styles.resultCard}>
          <CardHeader header={<Label weight="semibold">执行结果</Label>} />
          <Divider />
          {/* 根据结果类型展示内容 */}
          <pre>{JSON.stringify(result, null, 2)}</pre>
        </Card>
      )}
    </div>
  );
};

export default <ToolName>Debug;
```

### 2.2 常用 FluentUI 组件

| 组件 | 用途 | 示例 |
|------|------|------|
| `Button` | 操作按钮 | 执行、取消、重置 |
| `Switch` | 布尔选项 | 开启/关闭功能 |
| `Input` | 文本输入 | 页码、搜索词 |
| `Dropdown` | 下拉选择 | 类型选择 |
| `Spinner` | 加载状态 | 按钮内加载指示 |
| `Card` | 结果容器 | 展示结果数据 |
| `Label` | 标签文本 | 选项说明 |

---

## 3. Handler 模板

### 3.1 完整 Handler 类模板

```typescript
/**
 * Handler for word:<action>:<target> event
 */
export class <ToolName>Handler extends BaseHandler<WordProtocol.<ToolName>Request> {
  constructor(logger?: Logger) {
    super("<ToolName>", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.<ToolName>Request {
    try {
      return <ToolName>RequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  /**
   * Execute handler logic
   */
  protected async execute(
    request: WordProtocol.<ToolName>Request
  ): Promise<<ToolName>Result> {
    this.log("debug", `<操作描述> (requestId: ${request.requestId})`);

    // Call word-tools function
    const result = await <toolName>(request.options || {});

    this.log("debug", `Operation completed successfully`);

    return result;
  }

  /**
   * Map error to error code
   */
  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      // 选区相关错误 / Selection-related errors
      if (message.includes("selection") && message.includes("empty")) {
        return ErrorCodes.SELECTION_EMPTY;
      }

      // 验证错误 / Validation errors
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }

      // 文档未找到 / Document not found
      if (message.includes("document") && message.includes("not found")) {
        return ErrorCodes.DOCUMENT_NOT_FOUND;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}
```

### 3.2 Schema 定义模板

```typescript
// word-editor4ai/src/socketio/schemas/word-schemas.ts

import { z } from "zod";
import { BaseRequestSchema } from "./base-schemas";

/**
 * <ToolName> 请求 Schema
 */
export const <ToolName>RequestSchema = BaseRequestSchema.extend({
  options: z
    .object({
      /** 是否包含文本内容 / Include text content */
      includeText: z.boolean().optional().default(true),
      /** 是否包含详细元数据 / Include detailed metadata */
      detailedMetadata: z.boolean().optional().default(false),
      /** 最大文本长度 / Max text length */
      maxTextLength: z.number().positive().optional(),
    })
    .optional(),
});

export type <ToolName>Request = z.infer<typeof <ToolName>RequestSchema>;
```

### 3.3 注册 Handler 到 WordHandlers

```typescript
// word-editor4ai/src/socketio/handlers/word-handlers.ts

export class WordHandlers {
  // 添加私有属性 / Add private property
  private <toolName>: <ToolName>Handler;

  constructor(logger?: Logger) {
    // 在构造函数中初始化 / Initialize in constructor
    this.<toolName> = new <ToolName>Handler(logger);
  }

  getHandlers(): Map<string, BaseHandler> {
    return new Map<string, BaseHandler>([
      // 添加到 Map / Add to Map
      ["word:<action>:<target>", this.<toolName>],
    ]);
  }
}
```

---

## 4. 单元测试模板

### 4.1 word-tools 函数测试

```typescript
// word-editor4ai/tests/unit/word-tools/<toolName>.test.ts

import { describe, it, expect, vi, beforeEach } from "vitest";
import { <toolName> } from "@/word-tools";

// Mock Word API
vi.mock("office-js", () => ({
  Word: {
    run: vi.fn(),
  },
}));

describe("<toolName>", () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  describe("正常场景 / Normal scenarios", () => {
    it("should return result with default options", async () => {
      // Setup mock
      const mockContext = {
        document: {
          body: {
            load: vi.fn(),
            text: "Test content",
          },
        },
        sync: vi.fn().mockResolvedValue(undefined),
      };

      vi.mocked(Word.run).mockImplementation(async (callback) => {
        return callback(mockContext as any);
      });

      // Execute
      const result = await <toolName>();

      // Assert
      expect(result).toBeDefined();
      expect(result.fieldName).toBeDefined();
    });

    it("should respect options", async () => {
      // 测试选项参数
    });
  });

  describe("错误处理 / Error handling", () => {
    it("should throw error when Office API fails", async () => {
      vi.mocked(Word.run).mockRejectedValue(new Error("Office API error"));

      await expect(<toolName>()).rejects.toThrow("Office API error");
    });
  });
});
```

### 4.2 Handler 测试

```typescript
// word-editor4ai/tests/unit/socketio/handlers/<toolName>-handler.test.ts

import { describe, it, expect, vi, beforeEach } from "vitest";
import { <ToolName>Handler } from "@/socketio/handlers/word-handlers";

describe("<ToolName>Handler", () => {
  let handler: <ToolName>Handler;

  beforeEach(() => {
    vi.clearAllMocks();
    handler = new <ToolName>Handler();
  });

  describe("handle", () => {
    it("should return success response for valid request", async () => {
      const request = {
        requestId: "test-123",
        documentUri: "test-doc",
        options: {},
      };

      const callback = vi.fn();
      await handler.handle(request, callback);

      expect(callback).toHaveBeenCalledWith(
        expect.objectContaining({
          success: true,
          requestId: "test-123",
        })
      );
    });

    it("should return error response for invalid request", async () => {
      const request = {
        // Missing required fields
      };

      const callback = vi.fn();
      await handler.handle(request as any, callback);

      expect(callback).toHaveBeenCalledWith(
        expect.objectContaining({
          success: false,
        })
      );
    });
  });
});
```

---

## 5. 注册组件参考

### 5.1 ToolsDebugPage.tsx 注册

```typescript
// 1. 导入组件
import { <ToolName>Debug } from "./tools/<ToolName>Debug";

// 2. 在 renderTool() 的 switch 中添加 case
case "<tool-key>":
  return (
    <>
      <h1 className={styles.title}><工具标题></h1>
      <p className={styles.subtitle}>
        <工具描述，说明功能和支持的选项>
      </p>
      <div className={styles.toolContainer}>
        <<ToolName>Debug />
      </div>
    </>
  );
```

### 5.2 导航配置注册 (navigation.ts)

Sidebar 使用共享的 `NavigationTree` 组件，工具注册通过配置对象完成。

**位置**: `word-editor4ai/src/taskpane/config/navigation.ts`

```typescript
// 1. 导入图标
import { <IconName>24Regular } from "@fluentui/react-icons";

// 2. 在 wordNavigationConfig.groups 对应类别的 children 中添加
export const wordNavigationConfig: NavigationTreeConfig = {
  // ...
  groups: [
    {
      id: "create",  // 或 "delete" / "update" / "query"
      label: "创建元素类",
      // ...
      children: [
        // ... 已有工具
        {
          id: "<tool-key>",        // 对应 ToolsDebugPage 的 case key
          label: "<菜单显示名称>",
          icon: <IconName>24Regular,
          type: "item",
        },
      ],
    },
  ],
};
```

> **注意**: Sidebar.tsx 本身不需要修改，它通过 `NavigationTree` 组件自动读取 `wordNavigationConfig` 配置。

### 5.3 常用图标

从 `@fluentui/react-icons` 导入：

| 图标 | 用途 |
|------|------|
| `TextGrammarSettings24Regular` | 文本相关 |
| `Image24Regular` | 图片相关 |
| `Table24Regular` | 表格相关 |
| `Textbox24Regular` | 文本框相关 |
| `Shapes24Regular` | 形状相关 |
| `DocumentPageBreak24Regular` | 分页符相关 |
| `DocumentSplitHint24Regular` | 分节符相关 |
| `DocumentTable24Regular` | 目录相关 |
| `MathFormula24Regular` | 公式相关 |
| `DocumentArrowDown24Regular` | 导出相关 |
| `Comment24Regular` | 批注相关 |
| `ArrowSwap24Regular` | 替换相关 |
| `Search24Regular` | 查询相关 |
| `Delete24Regular` | 删除相关 |
