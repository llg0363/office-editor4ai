# Socket.IO 事件开发规范

> **版本**: 1.0.0
> **最后更新**: 2026-01-08
> **适用范围**: Office4AI Socket.IO 事件实现
> **受众**: 前端开发者（TypeScript/Office.js）

---

## 概述

本文档定义了实现 Socket.IO 事件的开发规范，确保所有事件实现的一致性、可维护性和可测试性。

**核心原则**:
- 文档优先：Confluence 文档是协议定义的唯一来源
- Schema First：使用 Zod 定义请求/响应结构，通过 `z.infer` 生成类型
- 无状态：Handler 保持无状态，每次请求独立处理
- 测试驱动：单元测试覆盖核心逻辑，人工审查覆盖率

---

## 1. 命名约定

### 1.1 事件命名

事件名称遵循 `<platform>:<action>:<target>` 格式：

| 部分 | 值 | 说明 |
|------|-----|------|
| platform | `word`, `ppt`, `excel`, `common` | 目标平台 |
| action | `get`, `insert`, `replace`, `update`, `delete`, `event` | 操作类型 |
| target | 具体功能描述 | 如 `selectedContent`, `text`, `table` |

**示例**:
```
word:get:selectedContent    # 获取选中内容
word:insert:text           # 插入文本
ppt:insert:image           # 插入图片
word:event:selectionChanged # 选择变化事件（上报）
```

### 1.2 文件命名

| 类型 | 命名格式 | 位置 | 示例 |
|------|----------|------|------|
| word-tools 函数 | `camelCase.ts` | `src/word-tools/` | `selectedContent.ts` |
| Handler 类 | `*-handlers.ts` | `src/socketio/handlers/` | `word-handlers.ts` |
| 测试文件 | `<name>.test.ts` | `tests/unit/` | `selectedContent.test.ts` |
| Schema 文件 | `*-schemas.ts` | `src/socketio/schemas/` | `word-schemas.ts` |

### 1.3 类和函数命名

```typescript
// word-tools 函数：camelCase
export async function getSelectedContent(...) { }
export async function insertText(...) { }

// Handler 类：<Action>Handler
export class GetSelectedContentHandler extends BaseHandler { }
export class InsertTextHandler extends BaseHandler { }

// Schema：<Event>Schema / <Action>Schema
export const GetSelectedContentRequestSchema = z.object({...});
export const InsertTextRequestSchema = z.object({...});
```

---

## 2. 架构规范

### 2.1 三层架构

```
┌─────────────────────────────────────────────────────────────┐
│                    Socket.IO Client                          │
│                     (client.ts)                              │
└─────────────────────────────────────────────────────────────┘
                              │
                              ▼
┌─────────────────────────────────────────────────────────────┐
│                    Event Handlers                            │
│            (socketio/handlers/*-handlers.ts)                 │
│  - 继承 BaseHandler                                          │
│  - 使用 Zod 验证请求                                         │
│  - 映射错误码                                                │
│  - 调用 word-tools 函数                                      │
└─────────────────────────────────────────────────────────────┘
                              │
                              ▼
┌─────────────────────────────────────────────────────────────┐
│                    word-tools                                │
│                (word-tools/*.ts)                             │
│  - 纯函数封装 Office.js API                                  │
│  - 在 Word.run() 中执行                                      │
│  - 抛出结构化错误                                            │
└─────────────────────────────────────────────────────────────┘
```

### 2.2 职责边界

| 层级 | 职责 | 不负责 |
|------|------|--------|
| Socket.IO Client | 连接管理、事件注册 | 业务逻辑 |
| Handler | 请求验证、响应格式化、错误映射 | Office API 调用 |
| word-tools | Office.js 封装 | Socket.IO 通信 |

### 2.3 数据流向

```typescript
// Server 发送请求
socket.emit('word:get:selectedContent', request)

// Client Handler 接收
Handler.handle(request, callback)
  │
  ├─> validateRequest() // Zod 验证
  │
  ├─> execute() // 调用 word-tools
  │    │
  │    └─> word-tools function
  │         │
  │         └─> Word.run() // Office API
  │
  ├─> createSuccessResponse() / createErrorResponse()
  │
  └─> callback(response) // 返回给 Server
```

---

## 3. 协议规范

### 3.1 请求结构 (BaseRequest)

```typescript
interface BaseRequest {
  requestId: string;      // 必需：UUID
  documentUri: string;    // 必需：file:///...
  timestamp?: number;     // 可选：客户端时间戳
}
```

### 3.2 响应结构 (BaseResponse)

```typescript
interface BaseResponse<T = unknown> {
  requestId: string;      // 匹配请求
  success: boolean;       // true = 有 data，false = 有 error
  data?: T;              // 成功时的响应数据
  error?: ErrorResponse;  // 失败时的错误信息
  timestamp: number;      // 服务器时间戳
  duration?: number;      // 处理耗时（ms）
}

interface ErrorResponse {
  code: string;          // 错误码，如 "3002"
  message: string;       // 人类可读的错误消息
  details?: unknown;     // 额外错误详情
}
```

**严格分离**：`success: true` 时必须有 `data` 且无 `error`，`success: false` 时必须有 `error` 且无 `data`。

### 3.3 Schema First 类型定义

使用 Zod 定义 Schema，通过 `z.infer` 生成 TypeScript 类型：

```typescript
// src/socketio/schemas/word-schemas.ts
import { z } from 'zod';

// 基础 Schema
const BaseRequestSchema = z.object({
  requestId: z.string().uuid(),
  documentUri: z.string().url(),
  timestamp: z.number().optional(),
});

// 事件特定 Schema
export const GetSelectedContentRequestSchema = BaseRequestSchema.extend({
  options: z.object({
    includeText: z.boolean().optional(),
    includeImages: z.boolean().optional(),
    includeTables: z.boolean().optional(),
    maxTextLength: z.number().optional(),
  }).optional(),
});

// 推断类型
export type GetSelectedContentRequest = z.infer<typeof GetSelectedContentRequestSchema>;
```

**优势**：
- 运行时验证 + 编译时类型安全
- 单一数据源，避免类型重复
- Schema 可用于文档生成

### 3.4 错误处理

#### 错误码映射

Handler 按需覆盖 `getErrorCode()` 方法：

```typescript
protected getErrorCode(error: unknown): ErrorCode {
  // 按需映射特殊错误
  if (error instanceof SelectionEmptyError) {
    return ErrorCodes.SELECTION_EMPTY;
  }
  if (error instanceof DocumentNotFoundError) {
    return ErrorCodes.DOCUMENT_NOT_FOUND;
  }
  // 默认错误码
  return ErrorCodes.OFFICE_API_ERROR;
}
```

#### 错误类分层

word-tools 应抛出特定的错误类：

```typescript
// src/word-tools/errors.ts
export class OfficeError extends Error {
  constructor(message: string, public details?: unknown) {
    super(message);
    this.name = 'OfficeError';
  }
}

export class SelectionEmptyError extends OfficeError {
  constructor(details?: unknown) {
    super('Selection is empty', details);
    this.name = 'SelectionEmptyError';
  }
}
```

### 3.5 验证策略

使用 Zod 进行声明式验证：

```typescript
// Handler 中
import { GetSelectedContentRequestSchema } from '../schemas/word-schemas';

protected validateRequest(request: unknown): GetSelectedContentRequest {
  // Zod 解析，抛出 ValidationError
  return GetSelectedContentRequestSchema.parse(request);
}
```

### 3.6 超时处理

Handler 不处理超时，超时由 Socket.IO 客户端（请求发起方）配置。

---

## 4. Handler 实现规范

### 4.1 Handler 类模板

```typescript
import { BaseHandler } from './base-handler';
import type { Logger } from '../types';
import { MyEventRequestSchema } from '../schemas/word-schemas';
import type { MyEventRequest } from '@/shared';
import { myWordTool } from '../../word-tools/myTool';

export class MyEventHandler extends BaseHandler<MyEventRequest> {
  // 声明事件名（用于注册）
  static readonly eventName = 'word:action:target';

  constructor(logger?: Logger) {
    super('MyEvent', logger);
  }

  // 验证请求（Zod）
  protected validateRequest(request: unknown): MyEventRequest {
    return MyEventRequestSchema.parse(request);
  }

  // 执行业务逻辑
  protected async execute(request: MyEventRequest): Promise<unknown> {
    this.log('debug', `Executing ${request.requestId}`);

    // 调用 word-tools
    const result = await myWordTool(request.params);

    this.log('debug', `Completed ${request.requestId}`);
    return result;
  }

  // 映射错误码（按需覆盖）
  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof SpecificError) {
      return ErrorCodes.SPECIFIC_ERROR;
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}
```

### 4.2 无状态设计

- Handler 类不存储请求间共享的状态
- 每次请求调用创建新的处理上下文
- 状态（如加载进度）通过事件上报，不存储在 Handler 中

### 4.3 日志策略

日志级别根据环境分级：

```typescript
protected log(level: 'debug' | 'info' | 'warn' | 'error', ...): void {
  // 开发环境：输出所有级别
  // 生产环境：仅输出 warn 和 error
  if (this.logger && shouldLog(level)) {
    this.logger[level](...);
  }
}
```

**日志点**：
- `debug`: 请求开始、请求完成、中间状态
- `info`: 重要业务事件
- `warn`: 可恢复的异常情况
- `error`: 请求失败、异常抛出

---

## 5. word-tools 实现规范

### 5.1 函数模板

```typescript
/**
 * 功能描述
 *
 * @param options - 选项描述
 * @returns Promise<ResultType> 返回值描述
 *
 * @example
 * ```typescript
 * const result = await myFunction({ option: true });
 * ```
 */
export async function myFunction(
  options: MyFunctionOptions = {}
): Promise<MyFunctionResult> {
  try {
    return await Word.run(async (context) => {
      // 1. 获取 Office 对象
      const target = context.document.getSelection();

      // 2. 批量加载属性
      target.load('text,isEmpty');
      await context.sync();

      // 3. 业务逻辑
      // ...

      // 4. 返回结果
      return { /* ... */ };
    });
  } catch (error) {
    // 包装为特定错误类
    throw new SpecificOfficeError('Operation failed', error);
  }
}
```

### 5.2 Office.js 最佳实践

```typescript
// ✅ 推荐：批量加载
paragraph.load('text,style,alignment');
await context.sync();

// ❌ 避免：多次 sync
paragraph.load('text');
await context.sync();
paragraph.load('style');
await context.sync(); // 不必要的多次 sync
```

### 5.3 工具函数提取

多个 word-tools 函数共用的逻辑应提取为工具函数：

```typescript
// src/word-tools/utils/loaders.ts
export async function loadParagraphProperties(
  paragraph: Word.Paragraph,
  properties: string[]
): Promise<void> {
  paragraph.load(properties.join(','));
  await paragraph.context.sync();
}
```

---

## 6. 测试规范

### 6.1 测试金字塔

```
            ┌─────────────┐
            │   E2E Tests │  少量，真实 Office 环境
            ├─────────────┤
            │ Integration │  中等，Socket.IO + Mock Office API
            ├─────────────┤
            │    Unit     │  大量，独立函数/Handler 测试
            └─────────────┘
```

### 6.2 word-tools 单元测试

```typescript
// tests/unit/word-tools/myTool.test.ts
import { describe, it, expect, beforeEach, vi } from 'vitest';
import { myFunction } from '../../../src/word-tools/myTool';

describe('myFunction', () => {
  beforeEach(() => {
    // Mock Word.run
    global.Word = {
      run: vi.fn(async (callback) => {
        const mockContext = createMockContext();
        return callback(mockContext);
      }),
    } as any;
  });

  it('should handle normal case', async () => {
    const result = await myFunction({ option: true });
    expect(result).toEqual({ /* ... */ });
  });

  it('should handle empty selection', async () => {
    await expect(myFunction({}))
      .rejects.toThrow(SelectionEmptyError);
  });
});
```

### 6.3 Handler 单元测试

```typescript
// tests/unit/socketio/handlers/word-handlers.test.ts
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { MyEventHandler } from '@/socketio/handlers/word-handlers';

vi.mock('@/word-tools/myTool', () => ({
  myFunction: vi.fn(),
}));

describe('MyEventHandler', () => {
  let handler: MyEventHandler;

  beforeEach(() => {
    handler = new MyEventHandler();
    vi.clearAllMocks();
  });

  it('should handle valid request', async () => {
    const mockResult = { data: 'test' };
    vi.mocked(myFunction).mockResolvedValue(mockResult);

    const request = {
      requestId: 'req-123',
      documentUri: 'file:///test.docx',
      params: { },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(response.data).toEqual(mockResult);
  });

  it('should map errors correctly', async () => {
    vi.mocked(myFunction).mockRejectedValue(
      new SpecificError('Failed')
    );

    const request = {
      requestId: 'req-error',
      documentUri: 'file:///test.docx',
      params: { },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.SPECIFIC_ERROR);
  });
});
```

### 6.4 Mock 策略

每个测试文件独立创建 Mock，完全隔离：

```typescript
function createMockContext() {
  return {
    document: {
      getSelection: vi.fn(),
    },
    sync: vi.fn().mockResolvedValue(undefined),
  };
}

function createMockRange(text: string) {
  return {
    text,
    isEmpty: false,
    load: vi.fn(),
  };
}
```

### 6.5 覆盖率要求

- **人工审查**：PR 审查时由 reviewer 判断测试是否充分
- **重点覆盖**：核心业务逻辑、错误分支、边界条件
- **不强制**：不设置硬性的覆盖率百分比目标

---

## 7. 开发工作流

### 7.1 任务驱动流程

```
┌─────────────────────────────────────────────────────────────┐
│ 1. 创建 Jira Task                                            │
│    - 描述事件功能                                            │
│    - 引用 Confluence 文档                                    │
└─────────────────────────────────────────────────────────────┘
                              │
                              ▼
┌─────────────────────────────────────────────────────────────┐
│ 2. 技术评审                                                  │
│    - 确认文档定义合理性                                      │
│    - 如有问题，在 Confluence 评论中提出                      │
└─────────────────────────────────────────────────────────────┘
                              │
                              ▼
┌─────────────────────────────────────────────────────────────┐
│ 3. 开发实现                                                  │
│    a. 在 socketio/schemas/*-schemas.ts 定义 Zod Schema       │
│    b. 通过 z.infer 生成类型，更新 socketio-types.ts          │
│    c. 在 word-tools/*.ts 实现 Office.js 封装                 │
│    d. 在 socketio/handlers/*-handlers.ts 实现 Handler        │
│    e. 编写单元测试                                           │
└─────────────────────────────────────────────────────────────┘
                              │
                              ▼
┌─────────────────────────────────────────────────────────────┐
│ 4. Code Review                                              │
│    - 检查代码符合规范                                        │
│    - 验证文档与实现一致                                      │
└─────────────────────────────────────────────────────────────┘
                              │
                              ▼
┌─────────────────────────────────────────────────────────────┐
│ 5. 合并与文档更新                                            │
│    - 合并代码                                                │
│    - 如有协议变更，更新 Confluence 文档                      │
└─────────────────────────────────────────────────────────────┘
```

### 7.2 文档争议处理

当发现 Confluence 文档定义与实际需求不一致时：

1. 在对应 Confluence 页面添加评论
2. 说明问题及建议的修改
3. 等待文档维护者确认
4. 修改文档后，以新文档为准继续开发

---

## 8. 事件注册

### 8.1 Handler 类内声明

每个 Handler 类声明其事件名：

```typescript
export class GetSelectedContentHandler extends BaseHandler<...> {
  static readonly eventName = 'word:get:selectedContent';
  // ...
}
```

### 8.2 注册到集合

```typescript
// src/socketio/handlers/word-handlers.ts
export class WordHandlers {
  private handlers: Map<string, BaseHandler>;

  constructor(logger?: Logger) {
    this.handlers = new Map([
      [GetSelectedContentHandler.eventName, new GetSelectedContentHandler(logger)],
      [InsertTextHandler.eventName, new InsertTextHandler(logger)],
      // ...
    ]);
  }

  getHandler(event: string): BaseHandler | undefined {
    return this.handlers.get(event);
  }
}
```

---

## 9. 示例参考

**运行中的代码是最好的示例**。参考以下文件：

| 功能 | 文件路径 |
|------|----------|
| word-tools 函数 | `word-editor4ai/src/word-tools/selectedContent.ts` |
| Handler 实现 | `word-editor4ai/src/socketio/handlers/word-handlers.ts` |
| BaseHandler | `word-editor4ai/src/socketio/handlers/base-handler.ts` |
| 类型定义 | `src/shared/socketio-types.ts` |
| 单元测试 | `word-editor4ai/tests/unit/word-tools/selectedContent.test.ts` |
| Handler 测试 | `word-editor4ai/tests/unit/socketio/handlers/word-handlers.test.ts` |

---

## 10. 附录

### 10.1 相关文档

- [Socket.IO API 标准](./SOCKET_IO_API_STANDARD.md) - 完整协议规范
- [开发者指南](./DEVELOPER_GUIDE.md) - 项目开发指南
- Confluence `OFFICE4AI-Workspace-Socket.IO` 空间 - 事件详细定义

### 10.2 错误码参考

| 错误码 | 名称 | 说明 |
|--------|------|------|
| 1000 | UNKNOWN_ERROR | 未知错误 |
| 1001 | INVALID_REQUEST | 无效请求 |
| 3000 | OFFICE_API_ERROR | Office API 错误 |
| 3001 | DOCUMENT_NOT_FOUND | 文档未找到 |
| 3002 | SELECTION_EMPTY | 选择为空 |

完整错误码定义见 `src/shared/error-codes.ts`。
