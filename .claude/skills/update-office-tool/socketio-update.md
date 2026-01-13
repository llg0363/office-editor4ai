# Socket.IO 协议更新指南

本文档详细说明如何更新 Socket.IO 相关代码以支持工具函数的变更。

## 更新影响判断

首先判断是否需要更新 Socket.IO：

| 变更类型 | 是否需要更新 Socket.IO |
|----------|------------------------|
| 新增可选参数（有默认值） | ⚠️ 建议更新 Schema |
| 新增必需参数 | ✅ 必须更新 |
| 修改返回值结构 | ✅ 必须更新 |
| 仅修改内部实现 | ❌ 不需要 |

---

## 更新步骤

### Step 1: 更新 Zod Schema

**位置**: `word-editor4ai/src/socketio/schemas/word-schemas.ts`

```typescript
// 更新前
export const InsertTextRequestSchema = BaseRequestSchema.extend({
  text: z.string().min(1),
  location: z.enum(["Cursor", "Start", "End"]).optional().default("Cursor"),
});

// 更新后 - 添加新字段
export const InsertTextRequestSchema = BaseRequestSchema.extend({
  text: z.string().min(1),
  location: z.enum(["Cursor", "Start", "End"]).optional().default("Cursor"),
  // 新增字段，必须有默认值以保持向后兼容
  // New field, must have default value for backward compatibility
  selectAfterInsert: z.boolean().optional().default(false),
});
```

**关键原则**：
- 新字段必须是 `.optional()` 并提供 `.default()` 值
- 这确保旧版本客户端的请求仍然有效

### Step 2: 更新 Handler

**位置**: `word-editor4ai/src/socketio/handlers/word-handlers.ts`

```typescript
protected async execute(request: WordProtocol.InsertTextRequest): Promise<{
  inserted: boolean;
}> {
  // 解构时包含新字段
  const { text, location = "Cursor", selectAfterInsert = false } = request;

  this.log("debug", `Inserting text at ${location} (requestId: ${request.requestId})`);

  // 传递新选项给 word-tools 函数
  const result = await insertText({
    text,
    location,
    selectAfterInsert,  // 新增
  });

  return result;
}
```

### Step 3: 更新类型定义（如需）

**位置**: `word-editor4ai/src/socketio/types/word-protocol.ts`

如果协议类型定义在单独文件中，需要同步更新：

```typescript
export interface InsertTextRequest extends BaseRequest {
  text: string;
  location?: "Cursor" | "Start" | "End";
  selectAfterInsert?: boolean;  // 新增
}
```

---

## 协议版本管理

### 何时需要通知对端升级

| 变更类型 | 是否需要通知 |
|----------|--------------|
| 新增可选字段（有默认值） | ❌ 不需要 |
| 新增必需字段 | ✅ 需要 |
| 修改字段语义 | ✅ 需要 |
| 删除字段 | ✅ 需要 |
| 修改返回值结构 | ✅ 需要 |

### 通知内容模板

当需要通知对端时，提供以下信息：

```markdown
## 协议变更通知

**事件**: `word:insert:text`
**变更类型**: 新增可选参数
**变更日期**: YYYY-MM-DD

### 变更内容

新增 `selectAfterInsert` 参数：
- 类型: `boolean`
- 默认值: `false`
- 说明: 插入文本后是否选中该文本

### 向后兼容性

✅ 完全向后兼容，旧版本客户端无需修改

### 建议升级时间

建议在 YYYY-MM-DD 前完成升级以使用新功能
```

---

## 错误处理更新

如果新功能可能产生新的错误类型，需要更新 `getErrorCode` 方法：

```typescript
protected getErrorCode(error: unknown): ErrorCode {
  if (error instanceof Error) {
    const message = error.message.toLowerCase();

    // 现有错误处理
    if (message.includes("validation failed")) {
      return ErrorCodes.VALIDATION_ERROR;
    }

    // 新增错误处理
    if (message.includes("selection") && message.includes("failed")) {
      return ErrorCodes.SELECTION_ERROR;  // 新增错误码
    }
  }

  return ErrorCodes.OFFICE_API_ERROR;
}
```

---

## Handler 测试更新

更新 Handler 后，需要同步更新测试：

**位置**: `tests/unit/socketio/handlers/word-handlers.test.ts`

```typescript
describe("InsertTextHandler", () => {
  // 现有测试保持不变
  it("should insert text with default options", async () => {
    // ...
  });

  // 新增测试用例
  it("should handle selectAfterInsert option", async () => {
    const request = {
      requestId: "test-123",
      documentUri: "test-doc",
      text: "Hello",
      selectAfterInsert: true,  // 测试新选项
    };

    const callback = vi.fn();
    await handler.handle(request, callback);

    expect(callback).toHaveBeenCalledWith(
      expect.objectContaining({
        success: true,
      })
    );
  });
});
```

---

## 常见问题

### Q: 如何处理协议版本不匹配？

A: 通过 Schema 的默认值机制处理：
- 新字段设置合理的默认值
- 旧客户端不发送新字段时，使用默认值
- 这样可以实现平滑升级

### Q: 需要同时支持新旧两种参数格式怎么办？

A: 在 Handler 中做兼容处理：

```typescript
protected async execute(request: Request): Promise<Result> {
  // 支持新旧两种参数名
  const searchText = request.searchText || request.oldSearchTextParam;
  
  // 使用统一的变量名继续处理
  // ...
}
```

### Q: 如何测试协议变更？

A: 
1. 单元测试：测试 Handler 的各种输入组合
2. 集成测试：使用真实的 Socket.IO 连接测试
3. 契约测试：验证请求/响应格式符合协议规范
