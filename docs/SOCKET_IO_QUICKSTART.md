# Socket.IO 事件开发快速指南

> **版本**: 1.0.0
> **最后更新**: 2026-01-08

---

## 🎯 核心原则

1. **文档优先**: Confluence 文档是协议定义的唯一来源
2. **Schema First**: 用 Zod 定义结构，通过 `z.infer` 生成类型
3. **无状态**: Handler 保持无状态，每次请求独立处理
4. **测试驱动**: 核心逻辑必须有单元测试

---

## 📋 5 步开发流程

### 1️⃣ 定义 Zod Schema

```typescript
// src/socketio/schemas/word-schemas.ts
import { z } from 'zod';

const BaseRequestSchema = z.object({
  requestId: z.string().uuid(),
  documentUri: z.string().url(),
  timestamp: z.number().optional(),
});

export const MyEventRequestSchema = BaseRequestSchema.extend({
  // 事件特定字段
  options: z.object({
    includeText: z.boolean().optional(),
  }).optional(),
});

export type MyEventRequest = z.infer<typeof MyEventRequestSchema>;
```

### 2️⃣ 实现 word-tools 函数

```typescript
// src/word-tools/myTool.ts
export async function myFunction(
  options: MyFunctionOptions = {}
): Promise<MyFunctionResult> {
  try {
    return await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load('text,isEmpty');
      await context.sync();

      // 业务逻辑

      return { /* result */ };
    });
  } catch (error) {
    throw new SpecificOfficeError('Operation failed', error);
  }
}
```

### 3️⃣ 实现 Handler

```typescript
// src/socketio/handlers/word-handlers.ts
export class MyEventHandler extends BaseHandler<MyEventRequest> {
  static readonly eventName = 'word:action:target';

  constructor(logger?: Logger) {
    super('MyEvent', logger);
  }

  protected validateRequest(request: unknown): MyEventRequest {
    return MyEventRequestSchema.parse(request);
  }

  protected async execute(request: MyEventRequest): Promise<unknown> {
    return await myFunction(request.params);
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof SpecificError) {
      return ErrorCodes.SPECIFIC_ERROR;
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}
```

### 4️⃣ 注册 Handler

```typescript
// src/socketio/handlers/word-handlers.ts
export class WordHandlers {
  constructor(logger?: Logger) {
    this.handlers = new Map([
      [MyEventHandler.eventName, new MyEventHandler(logger)],
      // ...
    ]);
  }
}
```

### 5️⃣ 编写测试

```typescript
// tests/unit/word-tools/myTool.test.ts
describe('myFunction', () => {
  it('should handle normal case', async () => {
    const result = await myFunction({ option: true });
    expect(result).toEqual({ /* expected */ });
  });
});

// tests/unit/socketio/handlers/word-handlers.test.ts
describe('MyEventHandler', () => {
  it('should handle valid request', async () => {
    const response = await handler.handle(request, callback);
    expect(response.success).toBe(true);
  });
});
```

---

## 📝 命名约定

| 类型 | 格式 | 示例 |
|------|------|------|
| 事件名 | `<platform>:<action>:<target>` | `word:get:selectedContent` |
| word-tools 函数 | `camelCase` | `getSelectedContent()` |
| Handler 类 | `<Action>Handler` | `GetSelectedContentHandler` |
| Schema | `<Event>RequestSchema` | `GetSelectedContentRequestSchema` |

---

## 🔑 关键要点

**Office.js 最佳实践**:
- ✅ 批量加载属性: `selection.load('text,isEmpty')`
- ❌ 避免多次 sync: 不要在每次 load 后都 sync

**错误处理**:
- word-tools 抛出特定错误类
- Handler 映射为错误码
- 基础错误码: `OFFICE_API_ERROR` (3000)

**类型安全**:
- Schema 用 Zod 定义
- 类型用 `z.infer` 生成
- 不手动重复定义类型

---

## 📚 参考示例

| 功能 | 文件路径 |
|------|----------|
| word-tools 函数 | `word-editor4ai/src/word-tools/selectedContent.ts` |
| Handler 实现 | `word-editor4ai/src/socketio/handlers/word-handlers.ts` |
| BaseHandler | `word-editor4ai/src/socketio/handlers/base-handler.ts` |
| 单元测试 | `word-editor4ai/tests/unit/word-tools/selectedContent.test.ts` |

---

## 🔗 相关文档

- [完整开发规范](./SOCKET_IO_DEV_STANDARD.md)
- [API 标准](./SOCKET_IO_API_STANDARD.md)
- [开发者指南](./DEVELOPER_GUIDE.md)
