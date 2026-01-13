# 测试更新指南

本文档详细说明如何更新测试以覆盖工具函数的变更。

## 测试更新原则

1. **新功能需要新测试** - 每个新增功能都需要对应的测试用例
2. **旧功能需要保持** - 确保现有测试仍然通过
3. **废弃功能需要清理** - 移除废弃功能的测试，或标记为跳过

---

## 测试更新清单

### 必须更新的测试

- [ ] **word-tools 单元测试**: `tests/unit/word-tools/<toolName>.test.ts`
- [ ] **调试组件测试**: `tests/unit/components/<ToolName>Debug.test.tsx` (如存在)
- [ ] **Handler 测试**: `tests/unit/socketio/handlers/` (如适用)

### 可选更新的测试

- [ ] **集成测试**: `tests/integration/` (如适用)
- [ ] **契约测试**: `tests/contract/` (如适用)

---

## 测试用例设计

### 新增功能测试

为每个新增的选项/功能添加测试：

```typescript
describe("<toolName>", () => {
  // 现有测试保持不变
  describe("现有功能 / Existing features", () => {
    it("should work with default options", async () => {
      // 现有测试
    });
  });

  // 新增功能测试
  describe("新增功能 / New features", () => {
    it("should handle new option when set to true", async () => {
      const result = await toolName({
        existingOption: "value",
        newOption: true,  // 测试新选项
      });

      expect(result.newField).toBeDefined();
    });

    it("should use default value when new option is not provided", async () => {
      // 验证向后兼容性
      const result = await toolName({
        existingOption: "value",
        // 不传递 newOption
      });

      // 应该使用默认值
      expect(result).toBeDefined();
    });
  });
});
```

### 边界条件测试

```typescript
describe("边界条件 / Edge cases", () => {
  it("should handle empty input for new option", async () => {
    const result = await toolName({
      newStringOption: "",
    });
    // 验证空字符串处理
  });

  it("should handle maximum value for new option", async () => {
    const result = await toolName({
      newNumberOption: Number.MAX_SAFE_INTEGER,
    });
    // 验证大数值处理
  });

  it("should handle undefined for optional new option", async () => {
    const result = await toolName({
      newOption: undefined,
    });
    // 验证 undefined 处理
  });
});
```

### 错误处理测试

```typescript
describe("错误处理 / Error handling", () => {
  it("should throw error for invalid new option value", async () => {
    await expect(
      toolName({
        newNumberOption: -1,  // 无效值
      })
    ).rejects.toThrow("数值不能为负数");
  });
});
```

---

## 回归测试

### 确保现有功能不受影响

```typescript
describe("回归测试 / Regression tests", () => {
  it("should maintain backward compatibility", async () => {
    // 使用旧版本的调用方式
    const result = await toolName({
      existingOption: "value",
      // 不使用任何新选项
    });

    // 验证返回值结构与之前一致
    expect(result).toHaveProperty("existingField");
    expect(typeof result.existingField).toBe("string");
  });

  it("should not change behavior of existing options", async () => {
    // 验证现有选项的行为没有改变
    const result = await toolName({
      existingBoolOption: true,
    });

    expect(result.affectedByBoolOption).toBe(true);
  });
});
```

---

## 废弃功能测试处理

### 方式一：标记为跳过

```typescript
describe.skip("废弃功能 / Deprecated features", () => {
  it("should handle deprecated option", async () => {
    // 这个测试将被跳过
  });
});
```

### 方式二：添加废弃警告测试

```typescript
describe("废弃功能警告 / Deprecation warnings", () => {
  it("should log warning when using deprecated option", async () => {
    const consoleSpy = vi.spyOn(console, "warn");

    await toolName({
      deprecatedOption: true,
    });

    expect(consoleSpy).toHaveBeenCalledWith(
      expect.stringContaining("deprecated")
    );

    consoleSpy.mockRestore();
  });
});
```

---

## Mock 更新

如果工具函数的依赖发生变化，需要更新 Mock：

```typescript
// 更新 Mock 以支持新功能
vi.mock("@/word-tools/<toolName>", () => ({
  toolName: vi.fn().mockImplementation((options) => {
    // 处理新选项
    if (options.newOption) {
      return Promise.resolve({
        existingField: "value",
        newField: "new value",  // 新增返回字段
      });
    }
    return Promise.resolve({
      existingField: "value",
    });
  }),
}));
```

---

## 运行测试命令

```bash
# 运行特定工具的测试
pnpm --filter word-editor4ai test:run tests/unit/word-tools/<toolName>.test.ts

# 运行所有相关测试
pnpm --filter word-editor4ai test:run --grep "<toolName>"

# 运行测试并查看覆盖率
pnpm --filter word-editor4ai test:coverage

# 监听模式运行测试
pnpm --filter word-editor4ai test:watch tests/unit/word-tools/<toolName>.test.ts
```

---

## 测试覆盖率要求

确保更新后的测试覆盖率满足项目要求：

- 行覆盖率: 60%
- 函数覆盖率: 60%
- 分支覆盖率: 60%
- 语句覆盖率: 60%

新增功能应该有更高的覆盖率目标（建议 80%+）。

---

## 常见问题

### Q: 如何测试 Office.js API 调用？

A: 使用 `tests/setup.ts` 中配置的 Mock：

```typescript
it("should call Word API correctly", async () => {
  const mockContext = {
    document: {
      body: {
        load: vi.fn(),
        text: "Test",
      },
    },
    sync: vi.fn().mockResolvedValue(undefined),
  };

  vi.mocked(Word.run).mockImplementation(async (callback) => {
    return callback(mockContext as any);
  });

  await toolName({ option: "value" });

  expect(mockContext.document.body.load).toHaveBeenCalled();
});
```

### Q: 如何测试异步错误？

A: 使用 `rejects` 匹配器：

```typescript
it("should throw error for invalid input", async () => {
  await expect(toolName({ invalid: true })).rejects.toThrow("Invalid input");
});
```

### Q: 测试失败但功能正常怎么办？

A: 
1. 检查 Mock 是否正确更新
2. 检查测试期望是否与新实现匹配
3. 确保测试环境配置正确
