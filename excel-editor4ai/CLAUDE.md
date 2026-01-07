# Excel Editor - CLAUDE.md

## 项目概述

Excel Editor 提供 Excel 电子表格操作能力。

- **端口**: 3001
- **特性**: 基础 Excel 操作
- **状态**: 开发中，工具函数库尚未建立
- **Socket.IO**: 待实现

## 当前架构

```
taskpane/components/  →  Office.js API (直接调用)
   UI 组件
```

## 目标架构（待实现）

```
taskpane/components/tools/  →  excel-tools/  →  Socket.IO handlers
     UI 组件                     Office.js 封装      事件处理器
```

## 开发路线图

### 阶段 1: 建立 excel-tools
参考 Word 的 `word-tools/` 实现：
1. 创建 `src/excel-tools/` 目录
2. 创建基础工具函数（使用 `Excel.run()`）
3. 创建类型定义文件
4. 在 index.ts 中导出所有函数

### 阶段 2: 重构现有组件
将组件中的 Office.js 调用迁移到 excel-tools 函数。

### 阶段 3: 添加 Socket.IO
参考 Word 的 `socketio/` 实现。

## 推荐的基础工具

**单元格操作**: getSelectedRange, getCellValue, setCellValue, getRangeFormat, setRangeFormat
**范围操作**: getRange, copyRange, deleteRange, clearRange
**工作表操作**: getWorksheet, addWorksheet, deleteWorksheet
**图表操作**: addChart, updateChart, deleteChart

## 添加新工具（参考 Word）

### 1. 创建 excel-tools 函数
- 文件: `src/excel-tools/myTool.ts`
- 使用 `Excel.run()` 包装，始终 `await context.sync()`
- 返回类型化的结果对象

### 2. 定义类型
- 在 `src/excel-tools/types.ts` 添加 Options 和 Result 类型

### 3. 创建 UI 组件
- 文件: `src/taskpane/components/tools/MyTool.tsx`
- 调用 excel-tools 函数

### 4. 测试工具
- 启动开发服务器和 Excel
- 在任务窗格中手动测试

## 设计模式概要

### Excel.run 模式
纯函数封装 Office.js API，批量操作后一次性 context.sync() 提升性能。

### 错误处理模式
捕获 Office.js 错误，转换为用户友好的错误消息。

## 快速参考

- **Word 参考**: `../word-editor4ai/src/word-tools/` - 完整的工具函数实现
- **PPT 参考**: `../ppt-editor4ai/src/ppt-tools/` - 类似的架构模式
- **Office.js API**: https://learn.microsoft.com/en-us/javascript/api/excel/excel

## 测试和调试

```bash
pnpm dev:excel       # 启动开发服务器
pnpm start:excel     # 启动 Excel 应用
```

使用浏览器 F12 查看控制台日志和 Excel 对象状态。

## 迁移建议

从当前架构迁移到目标架构：
1. 复制 word-tools 的目录结构作为模板
2. 将 Excel.run() 替换 PowerPoint.run() 中的 PowerPoint 为 Excel
3. 调整为 Excel 特定的 API（如 workbook、worksheets、ranges 等）
4. 添加 Excel 相关的类型定义
5. 逐步迁移现有组件中的 Office.js 调用
