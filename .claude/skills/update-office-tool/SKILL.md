---
name: update-office-tool
description: 更新现有 Office 工具函数的完整开发指南，包含关联组件、协议和测试的同步更新
usage: |-
  对我说："更新 xxx 工具，添加 yyy 功能"
  或者："修改 replaceText 工具的参数结构"
  或者："给 insertText 工具添加新的选项"
---

# Office 工具更新 Skill

## 概述

本 Skill 指导开发者完整地更新 Office 工具函数，确保所有关联组件、协议文档和测试同步更新，避免遗漏。

**更新工具比创建工具更复杂**，因为需要考虑：
1. **向后兼容性** - 新功能通过可选参数添加，避免破坏现有调用
2. **关联组件同步** - 调试组件需要支持新功能
3. **协议同步** - Socket.IO 事件可能需要更新协议文档
4. **测试覆盖** - 新功能需要测试，旧功能需要保持，废弃功能需要清理

---

## 更新影响分析 (Impact Analysis)

在开始更新前，**必须先分析影响范围**：

### 第一步：确定更新类型

| 更新类型 | 影响范围 | 风险等级 |
|----------|----------|----------|
| **新增可选参数** | 低 - 仅需更新调试组件和测试 | 🟢 低 |
| **修改参数结构** | 中 - 需要更新所有调用方 | 🟡 中 |
| **修改返回值** | 高 - 可能影响 Socket.IO 协议 | 🔴 高 |
| **废弃功能** | 高 - 需要迁移计划和通知 | 🔴 高 |

### 第二步：检查关联文件

```bash
# 查找工具的所有引用
grep -r "<toolName>" word-editor4ai/src --include="*.ts" --include="*.tsx"

# 查找 Socket.IO 事件关联
grep -r "word:.*:<toolName>" word-editor4ai/src/socketio
```

---

## 更新清单 (Checklist)

### 核心文件更新

- [ ] **word-tools 函数**: `word-editor4ai/src/word-tools/<toolName>.ts`
  - 更新 Options 接口（新增可选字段）
  - 更新 Result 接口（如需）
  - 更新函数实现
  - 更新 JSDoc 注释
  
- [ ] **类型定义**: 检查 `types.ts` 是否需要更新公共类型

### 调试组件更新

- [ ] **调试组件**: `word-editor4ai/src/taskpane/components/tools/<ToolName>Debug.tsx`
  - 添加新选项的 UI 控件
  - 更新结果展示区域
  - 保持现有功能正常工作

### Socket.IO 更新（如适用）

- [ ] **Schema 更新**: `src/socketio/schemas/word-schemas.ts`
  - 更新 Zod Schema 定义
  - 确保新字段有默认值（向后兼容）
  
- [ ] **Handler 更新**: `src/socketio/handlers/word-handlers.ts`
  - 更新 execute 方法
  - 更新错误处理
  
- [ ] **协议文档通知**: 如果协议变更，需要通知对端升级

### 测试更新

- [ ] **单元测试**: `tests/unit/word-tools/<toolName>.test.ts`
  - 新增功能的测试用例
  - 验证旧功能仍然正常
  - 清理废弃功能的测试

- [ ] **Handler 测试**: `tests/unit/socketio/handlers/` (如适用)

---

## 更新步骤详解

### Step 1: 分析现有实现

```bash
# 1. 阅读现有工具实现
cat word-editor4ai/src/word-tools/<toolName>.ts

# 2. 阅读现有调试组件
cat word-editor4ai/src/taskpane/components/tools/<ToolName>Debug.tsx

# 3. 检查是否有 Socket.IO Handler
grep -l "<toolName>" word-editor4ai/src/socketio/handlers/*.ts
```

### Step 2: 更新工具函数

**关键原则**：
- 新增参数必须是**可选的**，并提供默认值
- 保持现有参数的语义不变
- 更新 JSDoc 注释说明变更

```typescript
// ✅ 正确：新增可选参数
export interface InsertTextOptions {
  text: string;
  location?: "Cursor" | "Start" | "End";
  format?: TextFormat;
  // 新增：是否在插入后选中文本 / Whether to select text after insertion
  selectAfterInsert?: boolean;  // 新增可选参数，默认 false
}

// ❌ 错误：修改必需参数
export interface InsertTextOptions {
  content: string;  // 将 text 改为 content 会破坏现有调用
}
```

### Step 3: 更新调试组件

详见 [debug-component-update.md](debug-component-update.md)

### Step 4: 更新 Socket.IO（如适用）

详见 [socketio-update.md](socketio-update.md)

### Step 5: 更新测试

详见 [test-update.md](test-update.md)

### Step 6: 验证和测试

```bash
# 1. 开发构建 - 编译代码并进行类型检查
pnpm --filter word-editor4ai build:dev

# 2. Lint 检查
pnpm --filter word-editor4ai lint

# 3. 运行相关测试
pnpm --filter word-editor4ai test:run tests/unit/word-tools/<toolName>.test.ts

# 4. 运行所有测试确保无回归
pnpm --filter word-editor4ai test:run
```

---

## 向后兼容性指南

### 参数变更

| 变更类型 | 兼容性 | 处理方式 |
|----------|--------|----------|
| 新增可选参数 | ✅ 兼容 | 直接添加，提供默认值 |
| 新增必需参数 | ❌ 破坏 | 改为可选参数 + 默认值 |
| 删除参数 | ❌ 破坏 | 标记废弃，保留但忽略 |
| 重命名参数 | ❌ 破坏 | 保留旧名，添加新名作为别名 |

### 返回值变更

| 变更类型 | 兼容性 | 处理方式 |
|----------|--------|----------|
| 新增返回字段 | ✅ 兼容 | 直接添加 |
| 删除返回字段 | ⚠️ 可能破坏 | 标记废弃，延迟删除 |
| 修改字段类型 | ❌ 破坏 | 添加新字段，保留旧字段 |

---

## 废弃功能处理

当需要废弃某个功能时：

1. **标记废弃** - 在 JSDoc 中添加 `@deprecated` 标签
2. **添加警告** - 在运行时输出 console.warn
3. **更新文档** - 说明替代方案
4. **设置移除时间** - 给用户迁移时间

```typescript
/**
 * @deprecated 请使用 newOption 替代，将在 v2.0 移除
 * @deprecated Please use newOption instead, will be removed in v2.0
 */
oldOption?: boolean;
```

---

## 参考资料

### 项目内部文档
- 调试组件更新详解，见 [debug-component-update.md](debug-component-update.md)
- Socket.IO 协议更新，见 [socketio-update.md](socketio-update.md)
- 测试更新指南，见 [test-update.md](test-update.md)

### 相关 Skill
- 创建新工具，见 [create-office-tool](../create-office-tool/SKILL.md)

---

## 快速开始

直接对我说：

> "更新 insertText 工具，添加 selectAfterInsert 选项"

或者：

> "修改 replaceText 工具，支持正则表达式替换"

我会引导你完成整个更新流程，确保所有关联组件同步更新！
