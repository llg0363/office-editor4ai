# Office 工具开发示例

本文档包含实际项目中的工具实现示例，供开发时参考。

## 1. 查询类工具示例：getPageContent

### 1.1 工具函数 (pageContent.ts)

```typescript
/**
 * 获取指定页面的内容
 * Get content of a specific page
 */
export async function getPageContent(
  pageNumber: number,
  options: GetPageContentOptions = {}
): Promise<PageInfo> {
  const {
    includeText = true,
    includeImages = true,
    includeTables = true,
    includeContentControls = true,
    detailedMetadata = false,
    maxTextLength,
  } = options;

  // 验证页面编号
  if (pageNumber < 1) {
    throw new Error("页面编号必须大于等于1");
  }

  try {
    return await Word.run(async (context) => {
      // 获取文档的所有页面
      const bodyRange = context.document.body.getRange();
      bodyRange.load("pages");
      await context.sync();

      const pages = bodyRange.pages;
      pages.load("items");
      await context.sync();

      // 检查页面是否存在
      const pageIndex = pageNumber - 1;
      if (pageIndex >= pages.items.length) {
        throw new Error(`页面 ${pageNumber} 不存在`);
      }

      const page = pages.items[pageIndex];
      page.load("index");

      // 获取页面范围
      const pageRange = page.getRange();
      pageRange.load("text,paragraphs,tables,contentControls");
      await context.sync();

      // 批量加载段落详细信息
      const paragraphs = pageRange.paragraphs;
      paragraphs.load("items");
      await context.sync();

      for (const paragraph of paragraphs.items) {
        paragraph.load("text,style,alignment,firstLineIndent");
        if (includeImages) {
          paragraph.inlinePictures.load("items");
        }
      }
      await context.sync();

      // 构建返回结果
      const pageInfo: PageInfo = {
        index: page.index - 1,
        elements: [],
        text: includeText ? pageRange.text : undefined,
      };

      // 处理段落
      for (const paragraph of paragraphs.items) {
        pageInfo.elements.push({
          id: `para-${pageInfo.elements.length}`,
          type: "Paragraph",
          text: paragraph.text,
          style: paragraph.style,
        });
      }

      return pageInfo;
    });
  } catch (error) {
    console.error("获取页面内容失败:", error);
    throw error;
  }
}
```

### 1.2 调试组件 (PageContent.tsx)

```typescript
const PageContent: React.FC = () => {
  const styles = useStyles();
  const [pageNumber, setPageNumber] = useState<string>("1");
  const [pageInfo, setPageInfo] = useState<PageInfo | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  // 选项状态
  const [includeText, setIncludeText] = useState(true);
  const [includeImages, setIncludeImages] = useState(true);
  const [detailedMetadata, setDetailedMetadata] = useState(false);

  const fetchPageContent = async () => {
    setLoading(true);
    setError(null);

    try {
      const pageNum = parseInt(pageNumber, 10);
      if (isNaN(pageNum) || pageNum < 1) {
        setError("请输入有效的页面编号");
        return;
      }

      const content = await getPageContent(pageNum, {
        includeText,
        includeImages,
        detailedMetadata,
        maxTextLength: 500,
      });
      setPageInfo(content);
    } catch (err) {
      setError(err instanceof Error ? err.message : "获取失败");
      setPageInfo(null);
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className={styles.container}>
      {/* 页码输入 */}
      <div className={styles.inputContainer}>
        <Label weight="semibold">页面编号</Label>
        <Input
          type="number"
          value={pageNumber}
          onChange={(_e, data) => setPageNumber(data.value)}
          min={1}
        />
      </div>

      {/* 选项配置 */}
      <div className={styles.optionsContainer}>
        <div className={styles.optionRow}>
          <Label>包含文本内容</Label>
          <Switch checked={includeText} onChange={(_e, data) => setIncludeText(data.checked)} />
        </div>
      </div>

      {/* 操作按钮 */}
      <Button appearance="primary" onClick={fetchPageContent} disabled={loading}>
        {loading ? <Spinner size="tiny" /> : "获取页面内容"}
      </Button>

      {/* 结果展示 */}
      {error && <div className={styles.errorMessage}>❌ {error}</div>}
      {pageInfo && (
        <Card>
          <CardHeader header={`页面 ${pageInfo.index + 1}`} />
          {/* 展示元素列表 */}
        </Card>
      )}
    </div>
  );
};
```

---

## 2. 创建类工具示例：insertText

### 2.1 工具函数 (insertText.ts)

```typescript
export interface InsertTextOptions {
  /** 要插入的文本 / Text to insert */
  text: string;
  /** 插入位置 / Insert location */
  location?: "Cursor" | "Start" | "End";
  /** 文本格式 / Text format */
  format?: TextFormat;
}

export interface InsertTextResult {
  /** 是否插入成功 / Insert success */
  inserted: boolean;
}

export async function insertText(
  options: InsertTextOptions
): Promise<InsertTextResult> {
  const { text, location = "Cursor", format } = options;

  if (!text) {
    throw new Error("文本内容不能为空");
  }

  try {
    return await Word.run(async (context) => {
      let range: Word.Range;

      switch (location) {
        case "Start":
          range = context.document.body.getRange("Start");
          break;
        case "End":
          range = context.document.body.getRange("End");
          break;
        case "Cursor":
        default:
          range = context.document.getSelection();
          break;
      }

      // 插入文本
      const insertedRange = range.insertText(text, "Replace");

      // 应用格式
      if (format) {
        if (format.bold !== undefined) insertedRange.font.bold = format.bold;
        if (format.italic !== undefined) insertedRange.font.italic = format.italic;
        if (format.fontSize !== undefined) insertedRange.font.size = format.fontSize;
        if (format.fontName !== undefined) insertedRange.font.name = format.fontName;
        if (format.color !== undefined) insertedRange.font.color = format.color;
      }

      await context.sync();

      return { inserted: true };
    });
  } catch (error) {
    console.error("插入文本失败:", error);
    throw error;
  }
}
```

---

## 3. 修改类工具示例：replaceSelection

### 3.1 工具函数 (replaceSelection.ts)

```typescript
export async function replaceSelection(
  options: ReplaceSelectionOptions
): Promise<{ replaced: boolean; characterCount: number }> {
  const { text, format, images, replaceSelection = true } = options;

  try {
    return await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load("text");
      await context.sync();

      // 检查选区是否为空
      if (!selection.text && replaceSelection) {
        throw new Error("选区为空，无法替换");
      }

      let characterCount = 0;

      // 插入文本
      if (text) {
        const insertLocation = replaceSelection ? "Replace" : "End";
        const insertedRange = selection.insertText(text, insertLocation);

        // 应用格式
        if (format) {
          if (format.bold !== undefined) insertedRange.font.bold = format.bold;
          if (format.italic !== undefined) insertedRange.font.italic = format.italic;
        }

        characterCount = text.length;
      }

      // 插入图片
      if (images && images.length > 0) {
        for (const image of images) {
          selection.insertInlinePictureFromBase64(image.base64, "End");
        }
      }

      await context.sync();

      return { replaced: true, characterCount };
    });
  } catch (error) {
    console.error("替换选中内容失败:", error);
    throw error;
  }
}
```

---

## 4. 删除类工具示例：deleteTable

### 4.1 工具函数 (table.ts - deleteTable)

```typescript
export interface DeleteTableOptions {
  /** 表格索引（从0开始）/ Table index (0-based) */
  tableIndex?: number;
  /** 是否删除选中的表格 / Delete selected table */
  deleteSelected?: boolean;
}

export async function deleteTable(
  options: DeleteTableOptions = {}
): Promise<{ deleted: boolean }> {
  const { tableIndex, deleteSelected = false } = options;

  try {
    return await Word.run(async (context) => {
      let tableToDelete: Word.Table;

      if (deleteSelected) {
        // 删除选中的表格
        const selection = context.document.getSelection();
        const tables = selection.tables;
        tables.load("items");
        await context.sync();

        if (tables.items.length === 0) {
          throw new Error("选区中没有表格");
        }

        tableToDelete = tables.items[0];
      } else if (tableIndex !== undefined) {
        // 按索引删除
        const bodyTables = context.document.body.tables;
        bodyTables.load("items");
        await context.sync();

        if (tableIndex < 0 || tableIndex >= bodyTables.items.length) {
          throw new Error(`表格索引 ${tableIndex} 超出范围`);
        }

        tableToDelete = bodyTables.items[tableIndex];
      } else {
        throw new Error("必须指定 tableIndex 或 deleteSelected");
      }

      // 删除表格
      tableToDelete.delete();
      await context.sync();

      return { deleted: true };
    });
  } catch (error) {
    console.error("删除表格失败:", error);
    throw error;
  }
}
```

---

## 5. Handler 示例：GetSelectedContentHandler

```typescript
export class GetSelectedContentHandler extends BaseHandler<WordProtocol.GetSelectedContentRequest> {
  constructor(logger?: Logger) {
    super("GetSelectedContent", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.GetSelectedContentRequest {
    try {
      return GetSelectedContentRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(
    request: WordProtocol.GetSelectedContentRequest
  ): Promise<WordProtocol.ContentInfo> {
    this.log("debug", `Getting selected content (requestId: ${request.requestId})`);

    const result = await getSelectedContent(request.options);

    this.log("debug", `Selected content retrieved: ${result.metadata?.characterCount || 0} chars`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      if (message.includes("selection") && message.includes("empty")) {
        return ErrorCodes.SELECTION_EMPTY;
      }

      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}
```

---

## 6. 文件结构总览

```
word-editor4ai/
├── src/
│   ├── word-tools/
│   │   ├── index.ts              # 导出所有工具
│   │   ├── types.ts              # 公共类型定义
│   │   ├── pageContent.ts        # 查询类示例
│   │   ├── insertText.ts         # 创建类示例
│   │   ├── replaceSelection.ts   # 修改类示例
│   │   └── table.ts              # 包含删除类示例
│   │
│   ├── taskpane/
│   │   ├── config/
│   │   │   └── navigation.ts     # 导航配置（注册菜单项）
│   │   └── components/
│   │       ├── Sidebar.tsx        # 侧边栏（读取 navigation 配置）
│   │       ├── ToolsDebugPage.tsx # 工具调试页面（注册 case）
│   │       └── tools/
│   │           ├── PageContent.tsx       # 查询类调试组件
│   │           ├── InsertTextDebug.tsx   # 创建类调试组件
│   │           ├── ReplaceSelection.tsx  # 修改类调试组件
│   │           └── DeleteTableDebug.tsx  # 删除类调试组件
│   │
│   └── socketio/
│       ├── handlers/
│       │   ├── base-handler.ts   # Handler 基类
│       │   └── word-handlers.ts  # Word Handler 集合
│       └── schemas/
│           └── word-schemas.ts   # Zod Schema 定义
│
└── tests/
    └── unit/
        └── word-tools/
            └── *.test.ts         # 单元测试
```
