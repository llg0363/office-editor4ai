# Word Editor - CLAUDE.md

## 项目概述

Word Editor 提供完整的 Word 文档操作能力，通过 Socket.IO 接收 AI 后端指令。

- **端口**: 3002
- **特性**: 31 个操作工具，Socket.IO 客户端
- **架构**: 三层分离（UI → word-tools → Socket.IO handlers）

## 核心架构

```
taskpane/components/tools/  →  word-tools/  →  socketio/handlers/
     UI 组件                    Office.js 封装      事件处理器
```

### 关键设计原则

1. **分离关注点**: UI 组件不直接调用 Office.js，所有 API 交互封装在 `word-tools/`
2. **双向复用**: word-tools 函数可被 UI 组件和 Socket.IO handlers 共用
3. **类型安全**: 工具函数类型在 `word-tools/types.ts`，Socket.IO 类型在 `src/shared/socketio-types.ts`
4. **处理器模式**: 每个 Socket.IO 事件对应一个 Handler 类，继承 BaseHandler

## 添加新工具（6 步）

### 1. 创建 word-tools 函数
- 文件: `src/word-tools/myTool.ts`
- 使用 `Word.run()` 包装，始终 `await context.sync()`
- 返回类型化的结果对象
- 在 `src/word-tools/index.ts` 导出

### 2. 定义类型
- 在 `src/word-tools/types.ts` 添加 Options 和 Result 类型
- 添加完整的 JSDoc 注释

### 3. 创建 UI 组件（可选，用于手动测试）
- 文件: `src/taskpane/components/tools/MyTool.tsx`
- 使用 FluentUI 组件，添加 loading/error 状态
- 调用 word-tools 函数

### 4. 注册到工具列表
- 在 `src/taskpane/components/ToolsDebugPage.tsx` 添加工具配置

### 5. 添加 Socket.IO 类型（可选，用于远程调用）
- 在 `src/shared/socketio-types.ts` 添加事件类型
- 在 `WORD_EVENT_NAMES` 注册事件名

### 6. 创建 Socket.IO Handler（可选）
- 文件: `src/socketio/handlers/word-handlers.ts`
- 继承 BaseHandler，实现 execute() 方法
- 在 `src/socketio/handlers/handler-registry.ts` 注册

**参考实现**: `src/word-tools/selectedContent.ts` + `src/taskpane/components/tools/SelectedContent.tsx`

## 设计模式概要

### word-tools 函数模式
纯函数封装 Office.js API，输入 Options 对象，返回 Promise<Result>。

### Handler 处理器模式
继承 BaseHandler，实现 execute() 和 getErrorCode()，统一错误处理和响应格式。

### UI 组件模式
useState 管理状态（loading/error/result），调用 word-tools 函数，使用 FluentUI 渲染。

### 命名约定
- 文件/函数: camelCase (selectedContent.ts, getSelectedContent)
- 类型/接口: PascalCase (ContentInfo, GetSelectedContentOptions)
- 事件名: word:action:target (word:get:selectedContent)
- Handler 类: ActionHandler (GetSelectedContentHandler)

## 现有工具列表

**内容获取**: visibleContent, selectedContent, pageContent, rangeContent, headerFooterContent, comments
**文档操作**: documentStructure, documentSections, documentStats
**内容编辑**: replaceSelection, replaceText, appendText
**插入操作**: insertImage, insertTextBox, insertShape, insertPageBreak, insertSectionBreak, insertEquation
**表格操作**: table (create/update/delete/query), tableOfContents
**导出**: exportContent

## 快速参考

- **查看示例**: `src/word-tools/selectedContent.ts` (工具函数) + `src/taskpane/components/tools/SelectedContent.tsx` (UI)
- **Socket.IO 示例**: `src/socketio/handlers/word-handlers.ts` (GetSelectedContentHandler)
- **类型定义**: `src/word-tools/types.ts` + `src/shared/socketio-types.ts`
- **完整文档**: `docs/SOCKET_IO_API_STANDARD.md`, `docs/WORD_VISIBLE_CONTENT_TOOL.md`

## 测试和调试

```bash
pnpm dev:word        # 启动开发服务器
pnpm start:word      # 启动 Word 应用
```

使用浏览器 F12 查看控制台日志，Network 标签查看 Socket.IO 消息。
