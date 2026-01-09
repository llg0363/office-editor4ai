---
name: create-socketio-event
description: 快速创建 Socket.IO 事件的所有必要文件（Schema、word-tools 函数、Handler、测试）
usage: |-
  直接对我说："创建一个 Socket.IO 事件，用于..."
  或者："我要实现 word:insert:text 事件"
  或者说："添加一个新的 word get 事件，用于获取段落格式"
---

# Socket.IO 事件开发 Skill

## 概述

本 Skill 帮助你快速创建完整的 Socket.IO 事件实现，包括：
- Zod Schema 定义
- word-tools 函数
- Handler 实现
- 单元测试
- 自动注册到路由

## 使用流程

### 第 1 步：准备信息

在开始之前，请准备好以下信息：

1. **事件名称**（格式：`<platform>:<action>:<target>`）
   - 平台：`word`, `ppt`, `excel`, `common`
   - 操作：`get`, `insert`, `replace`, `update`, `delete`, `event`
   - 目标：如 `selectedContent`, `text`, `table`

2. **功能描述**：一句话说明这个事件的作用

3. **请求参数**：需要哪些额外参数（除 `requestId` 和 `documentUri` 外）

4. **响应数据**：返回什么数据

5. **可能的错误**：会抛出哪些特定错误

如果用户提供了Confluence或者其它文档，你可以利用MCP工具，或者Web相关工具获取文档，然后从文档中提取上述信息。如果用户未提供有效文档或者发生异常，你可以借助 AskUserQuestionTool 来获取相应内容

### 第 2 步：收集信息

我会向你询问以下信息：

1. **平台**：word/ppt/excel/common
2. **操作类型**：get/insert/replace/update/delete/event
3. **目标名称**：如 selectedContent、text、table
4. **功能描述**：简短描述
5. **请求参数**：JSON 格式定义额外参数
6. **响应数据**：JSON 格式定义返回数据
7. **错误码**：需要哪些特定错误码（可选）

### 第 3 步：生成文件

我会生成以下文件：

```
word-editor4ai/src/socketio/schemas/word-schemas.ts   (更新)
word-editor4ai/src/word-tools/<target>.ts            (新建)
word-editor4ai/src/socketio/handlers/word-handlers.ts (更新)
word-editor4ai/tests/unit/word-tools/<target>.test.ts (新建)
word-editor4ai/tests/unit/socketio/handlers/word-handlers.test.ts (更新)
```

### 第 4 步：验证和测试

生成后，请执行：

```bash
# 运行测试
pnpm test:word

# 检查类型
pnpm --filter word-editor4ai tsc --noEmit

# 启动开发服务器测试
pnpm dev:word
```

## 示例对话

**User**: 我要创建一个获取段落格式的事件

**AI**: 好的！我来帮你创建这个事件。请提供以下信息：

1. **平台**: word/ppt/excel/common?
2. **操作类型**: get/insert/replace/update/delete?
3. **目标名称**: 如 paragraphFormat
4. **功能描述**: 一句话说明
5. **请求参数**: 如包含哪些选项
6. **响应数据**: 返回什么格式

**User**:
- 平台：word
- 操作：get
- 目标：paragraphFormat
- 描述：获取选中段落的格式信息
- 请求：无额外参数
- 响应：{ alignment, lineSpacing, indentation, spacing }

**AI**: 明白了！我将创建 `word:get:paragraphFormat` 事件。生成以下文件：

1. ✏️ Schema: `GetParagraphFormatRequestSchema`
2. 📦 word-tools: `getParagraphFormat()` 函数
3. 🎯 Handler: `GetParagraphFormatHandler` 类
4. 🧪 测试: 单元测试文件
5. 🔗 注册: 自动添加到 WordHandlers

正在生成...

## 生成文件模板

### 1. Schema 模板

```typescript
// src/socketio/schemas/word-schemas.ts
export const GetParagraphFormatRequestSchema = BaseRequestSchema.extend({
  options: z.object({
    // 请求参数
  }).optional(),
});

export type GetParagraphFormatRequest = z.infer<typeof GetParagraphFormatRequestSchema>;
```

### 2. word-tools 模板

```typescript
// src/word-tools/paragraphFormat.ts
export async function getParagraphFormat(
  options: GetParagraphFormatOptions = {}
): Promise<GetParagraphFormatResult> {
  try {
    return await Word.run(async (context) => {
      const selection = context.document.getSelection();
      const paragraph = selection.parentParagraph;
      paragraph.load('alignment,lineSpacing,leftIndent');
      await context.sync();

      return {
        alignment: paragraph.alignment,
        lineSpacing: paragraph.lineSpacing,
        leftIndent: paragraph.leftIndent,
      };
    });
  } catch (error) {
    throw new OfficeError('Failed to get paragraph format', error);
  }
}
```

### 3. Handler 模板

```typescript
// src/socketio/handlers/word-handlers.ts
export class GetParagraphFormatHandler extends BaseHandler<GetParagraphFormatRequest> {
  static readonly eventName = 'word:get:paragraphFormat';

  constructor(logger?: Logger) {
    super('GetParagraphFormat', logger);
  }

  protected validateRequest(request: unknown): GetParagraphFormatRequest {
    return GetParagraphFormatRequestSchema.parse(request);
  }

  protected async execute(request: GetParagraphFormatRequest): Promise<unknown> {
    return await getParagraphFormat(request.options || {});
  }
}
```

### 4. 测试模板

```typescript
// tests/unit/word-tools/paragraphFormat.test.ts
describe('getParagraphFormat', () => {
  it('should return paragraph format', async () => {
    const result = await getParagraphFormat({});
    expect(result).toHaveProperty('alignment');
    expect(result).toHaveProperty('lineSpacing');
  });

  it('should handle errors', async () => {
    await expect(getParagraphFormat({}))
      .rejects.toThrow(OfficeError);
  });
});
```

## 注意事项

⚠️ **重要提醒**：

1. **文档优先**：确保已在 Confluence 上定义了事件协议
2. **类型安全**：使用 `z.infer` 生成类型，不要手动定义
3. **错误处理**：word-tools 抛出特定错误，Handler 映射为错误码
4. **测试覆盖**：至少测试正常路径和错误路径
5. **Office.js 最佳实践**：
   - 批量加载属性：`obj.load('prop1,prop2,prop3')`
   - 避免多次 sync：不要在每次 load 后都 await context.sync()
   - 在 Word.run() 中执行所有 Office API 调用

## 快速开始

直接对我说：

> "创建一个 Socket.IO 事件，用于..."

或者：

> "我要实现 word:insert:text 事件"

我会引导你完成整个流程！
