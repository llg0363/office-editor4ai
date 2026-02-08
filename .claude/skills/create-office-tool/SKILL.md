---
name: create-office-tool
description: 创建新的 Office 工具函数和调试组件的完整开发指南
usage: |-
  对我说："创建一个新的 Word 工具，用于..."
  或者："我要实现一个获取/插入/替换/删除 xxx 的功能"
  或者说："添加一个新的调试组件来测试 xxx 工具"
---

# Office 工具开发 Skill

## 概述

本 Skill 指导开发者完整地创建 Office 工具函数和对应的调试组件，确保不遗漏任何开发步骤。

## 工具分类

| 类别 | 操作类型 | 示例 |
|------|----------|------|
| **创建元素类** | insert, append, create | insertText, insertImage, createTable |
| **删除元素类** | delete, remove | deleteTable, deleteTableOfContents |
| **修改元素类** | replace, update | replaceSelection, updateTable |
| **查询元素类** | get, query, list | getSelectedContent, queryTable |

---

## 开发清单 (Checklist)

开发新工具时，**必须完成**以下所有步骤：

### 核心文件

- [ ] **word-tools 函数**: `word-editor4ai/src/word-tools/<toolName>.ts`
- [ ] **类型定义**: 在 `types.ts` 或工具文件中定义 Options 和 Result 接口
- [ ] **导出**: 在 `word-tools/index.ts` 中添加 `export * from "./<toolName>"`
- [ ] **调试组件**: `word-editor4ai/src/taskpane/components/tools/<ToolName>Debug.tsx`
- [ ] **注册到 ToolsDebugPage**: 添加 case 分支和组件导入
- [ ] **注册到导航配置**: 在 `src/taskpane/config/navigation.ts` 对应类别中添加菜单项

### 如需 Socket.IO 支持（可选）

- [ ] **Schema 定义**: `src/socketio/schemas/word-schemas.ts`
- [ ] **Handler 类**: `src/socketio/handlers/word-handlers.ts`
- [ ] **Handler 注册**: 在 `WordHandlers` 类的 `getHandlers()` 中添加

### 测试

- [ ] **单元测试**: `tests/unit/word-tools/<toolName>.test.ts`
- [ ] **手动测试**: 通过调试组件在 Word 中验证

---

## 开发步骤概要

### Step 1: word-tools 函数

**位置**: `word-editor4ai/src/word-tools/<toolName>.ts`

**关键要点**:
- 文件头包含作者、日期、描述（参考 reference.md）
- 定义 `<ToolName>Options` 和 `<ToolName>Result` 接口
- 双语注释：中文在前，英文在后
- 在 `Word.run()` 内执行所有 Office API 调用
- 批量加载属性，最小化 `context.sync()` 调用

### Step 2: 调试组件

**位置**: `word-editor4ai/src/taskpane/components/tools/<ToolName>Debug.tsx`

**关键要点**:
- 使用 FluentUI 组件 (`@fluentui/react-components`)
- 使用 `makeStyles` 和 `tokens` 定义样式
- 状态管理：loading, error, successMessage, result
- 选项配置区 + 操作按钮区 + 结果展示区

### Step 3: 注册组件

**ToolsDebugPage.tsx**:
1. 导入组件
2. 在 `renderTool()` 的 switch 中添加 case

**navigation.ts** (`src/taskpane/config/navigation.ts`):
- 在对应类别（create/delete/update/query）的 `children` 数组中添加菜单项配置

### Step 4: Handler（如需 Socket.IO）

**位置**: `word-editor4ai/src/socketio/handlers/word-handlers.ts`

1. 创建 Handler 类继承 `BaseHandler`
2. 实现 `validateRequest()` 和 `execute()` 方法
3. 在 `WordHandlers` 类中注册

### Step 5: 验证和测试

开发完成后，按以下顺序验证实现：

```bash
# 1. 开发构建 - 编译代码并进行类型检查（webpack + ts-loader）
pnpm --filter word-editor4ai build:dev

# 2. Lint 检查 - 确保代码符合规范
pnpm --filter word-editor4ai lint

# 3. 运行测试 - 确保所有测试通过
pnpm --filter word-editor4ai test:run

# 可选：运行特定测试文件
pnpm --filter word-editor4ai test:run tests/unit/word-tools/<toolName>.test.ts
pnpm --filter word-editor4ai test:run tests/unit/socketio/handlers/word-handlers.test.ts
```

> **注意**: 本项目使用 webpack 进行构建，类型检查通过 `ts-loader` 在构建时自动完成。无需单独运行 `tsc --noEmit`。

---

## 命名规范

| 类型 | 规则 | 示例 |
|------|------|------|
| 工具函数 | camelCase | `getPageContent` |
| 工具文件 | camelCase.ts | `pageContent.ts` |
| 类型接口 | PascalCase | `GetPageContentOptions` |
| 调试组件 | PascalCase + Debug | `PageContentDebug` |
| 菜单 key | kebab-case | `page-content` |
| Socket.IO 事件 | `platform:action:target` | `word:get:pageContent` |

---

## Office.js 最佳实践

1. **批量加载**: `obj.load('prop1,prop2,prop3')` 一次加载多个属性
2. **最小化 sync**: 批量操作后统一 `await context.sync()`
3. **Word.run()**: 所有 Office API 调用必须在 `Word.run()` 内
4. **错误处理**: 捕获并记录错误，提供有意义的错误信息

---

## 参考资料

### 官方文档
- **[Office JavaScript API 参考文档（中文）](https://learn.microsoft.com/zh-cn/office/dev/add-ins/reference/javascript-api-for-office)** - Office.js API 完整参考文档
- **[Office JavaScript API reference documentation (English)](https://learn.microsoft.com/en-us/office/dev/add-ins/reference/javascript-api-for-office)** - Office.js API 完整参考文档（英文版）
- **[Office Add-ins 文档中心](https://learn.microsoft.com/zh-cn/office/dev/add-ins/)** - Office 加载项开发文档门户
- **[常见 JavaScript API 对象模型](https://learn.microsoft.com/zh-cn/office/dev/add-ins/develop/office-javascript-api-object-model)** - 了解 Document、Context 等核心对象

> **提示**: 当开发过程中遇到 API 接口不清晰或需要查询具体对象、方法、属性的用法时，请访问上述官方文档进行查询。官方文档包含完整的 API 参考、代码示例和最佳实践。

### 项目内部文档
- 完整代码模板和详细说明，见 [reference.md](reference.md)
- 实际项目中的工具实现示例，见 [examples.md](examples.md)

---

## 快速开始

直接对我说：

> "创建一个新的 Word 工具，用于..."

或者：

> "我要实现一个获取文档书签的功能"

我会引导你完成整个开发流程！
