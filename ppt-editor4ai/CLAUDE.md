# PowerPoint Editor - CLAUDE.md

## 项目概述

PowerPoint Editor 提供 PowerPoint 演示文稿操作能力。

- **端口**: 3003
- **特性**: 17 个操作工具
- **架构**: 两层分离（UI → ppt-tools），Socket.IO 待实现

## 核心架构

```
taskpane/components/tools/  →  ppt-tools/
     UI 组件                    Office.js 封装
```

### 关键设计原则

1. **分离关注点**: UI 组件不直接调用 Office.js，所有 API 交互封装在 `ppt-tools/`
2. **类型安全**: 工具函数类型定义清晰
3. **可扩展性**: 设计为未来支持 Socket.IO（与 Word 架构一致）

## 添加新工具（5 步）

### 1. 创建 ppt-tools 函数
- 文件: `src/ppt-tools/myTool.ts`
- 使用 `PowerPoint.run()` 包装，始终 `await context.sync()`
- 返回类型化的结果对象
- 在 `src/ppt-tools/index.ts` 导出

### 2. 定义类型
- 在 `src/ppt-tools/` 中添加 Options 和 Result 类型
- 添加完整的 JSDoc 注释

### 3. 创建 UI 组件
- 文件: `src/taskpane/components/tools/MyTool.tsx`
- 使用 FluentUI 组件，添加 loading/error 状态
- 调用 ppt-tools 函数

### 4. 注册到工具列表
- 在 `src/taskpane/components/tools/toolsConfig.tsx` 添加工具配置

### 5. 测试工具
- 启动开发服务器和 PowerPoint
- 在任务窗格中手动测试

**参考实现**: `src/ppt-tools/slideLayouts.ts` + `src/taskpane/components/tools/SlideLayoutInfo.tsx`

## 设计模式概要

### ppt-tools 函数模式
纯函数封装 Office.js API，输入 Options 对象，返回 Promise<Result>。

### UI 组件模式
useState 管理状态（loading/error/result），调用 ppt-tools 函数，使用 FluentUI 渲染。

### 命名约定
- 文件/函数: camelCase (slideLayouts.ts, getSlideLayouts)
- 类型/接口: PascalCase (SlideInfo, GetSlideLayoutsOptions)

## 现有工具列表

**内容操作**: elementsList, elementDeletion, textInsertion, textUpdate, imageInsertion, imageReplace, videoInsertion, shapeInsertion
**幻灯片操作**: slideLayouts, slideLayoutInfo, slideMove, slideDeletion, slideScreenshot
**表格操作**: tableInsertion, tableCellUpdate, tableRowColumnUpdate, tableFormatUpdate

## 快速参考

- **查看示例**: `src/ppt-tools/slideLayouts.ts` (工具函数) + `src/taskpane/components/tools/SlideLayoutInfo.tsx` (UI)
- **所有工具**: `src/ppt-tools/` 目录
- **Office.js API**: https://learn.microsoft.com/en-us/javascript/api/powerpoint/powerpoint

## 测试和调试

```bash
pnpm dev:ppt         # 启动开发服务器
pnpm start:ppt       # 启动 PowerPoint 应用
```

使用浏览器 F12 查看控制台日志和 PowerPoint 对象状态。

## Socket.IO 实现路线图

参考 Word 实现：
1. 创建 `src/socketio/` 目录和 `ExcelSocketClient` 类
2. 创建事件处理器（继承 BaseHandler）
3. 添加共享类型到 `src/shared/socketio-types.ts`
4. 在 webpack 配置中添加 socketio 入口点
