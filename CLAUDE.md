# CLAUDE.md

## 项目概述

**office-editor4ai** - pnpm workspace monorepo，包含 3 个 Office 加载项（Word/Excel/PowerPoint），通过 Socket.IO 连接 AI 后端。

- **端口**: Excel(3001), Word(3002), PPT(3003)
- **技术栈**: React 18 + FluentUI + Webpack 5 + Socket.IO
- **共享代码**: `/src/shared/` - 所有项目通过符号链接共享

## 环境管理

```bash
# 必须使用 pnpm（ enforced by preinstall hook）
pnpm install              # 安装所有依赖
node >= 18.0.0, pnpm >= 8.0.0
```

## 常用命令

### 开发调试
```bash
pnpm dev:word | dev:ppt | dev:excel    # 启动开发服务器
pnpm start:word | start:ppt | start:excel  # 启动 Office 应用
pnpm stop:word                          # 停止开发服务器
```

### 构建
```bash
pnpm build                              # 构建所有项目
pnpm --filter word-editor4ai build      # 构建单个项目
pnpm build:dev                          # 开发构建（带 source maps）
```

### 测试和检查
```bash
pnpm test                               # 运行所有测试（已使用 test:run，安全）
pnpm --filter word-editor4ai test:run   # 运行单个项目测试（推荐）
pnpm test:coverage                      # 测试覆盖率
pnpm lint                               # 代码检查
pnpm lint:fix                           # 自动修复
```

> **重要**: 本项目使用 vitest，默认 `vitest` 命令启动 **watch 模式**（交互式），在 CI 或 Claude Code 等非交互终端中会卡死。必须使用 `vitest run` 或 `--run` 参数来单次运行后退出。
> - `pnpm test` (根级) — 安全，已配置为调用 `test:run`
> - `pnpm test:word` / `test:ppt` / `test:excel` — **不安全**，会进入 watch 模式卡死
> - **正确用法**: `pnpm --filter word-editor4ai test:run` 或 `pnpm test`

### 其他
```bash
pnpm validate:all                       # 验证 Office 清单
pnpm clear-cache                        # 清除 Office 缓存
pnpm clean                              # 清理所有 node_modules
pnpm --filter <project> add <pkg>       # 添加依赖到单个项目
```

## 项目结构

```
src/shared/                # 共享 Socket.IO 类型（所有项目通过符号链接共享）
├── socketio-types.ts      # WordEvents, PptEvents, ClientEvents
├── error-codes.ts         # ErrorCode 类型
└── index.ts               # 主导出文件

word-editor4ai/            # Word 加载项（唯一有 Socket.IO 客户端）
├── src/socketio/          # Socket.IO 客户端
│   ├── client.ts          # WordSocketClient
│   └── handlers/          # 事件处理器（31 个工具）
├── src/taskpane/components/tools/  # Word 工具组件
└── webpack.config.js      # 入口点：polyfill, react, socketio, taskpane
```

**导入共享类型**：
```typescript
import { ErrorCodes, WordEvents } from '@/shared';
```

## 核心架构

### 1. Socket.IO 客户端
- **当前状态**: 仅 Word 已实现，PPT 和 Excel 待实现
- **位置**: `word-editor4ai/src/socketio/client.ts`
- **架构**: 基于处理器（Handler），每个事件对应一个 Handler
- **入口点**: 同步加载（`dependOn: ["socketio"]`），不要懒加载

### 2. Webpack 代码分割
- **入口点**: polyfill-modern, react, socketio (仅 Word), taskpane
- **优化**: taskpane.js 954KB → 284KB (-70%)
- **配置**: SplitChunksPlugin 分离 React/FluentUI/Socket.IO

### 3. TypeScript 配置
```json
{
  "target": "es2020",
  "moduleResolution": "bundler",
  "baseUrl": ".",
  "paths": {
    "@/*": ["./src/*"],
    "@/shared": ["./src/shared"]
  }
}
```

## 关键开发规则

1. **共享类型**: 始终使用 `@/shared` 导入，不要用相对路径或重复定义
2. **Socket.IO**: Word 的 Socket.IO 必须同步加载，不能用 React.lazy()
3. **端口配置**: 必须在 package.json/manifest.xml/webpack.config.js 三处一致
4. **Office.js API**: 始终在 `Word.run()` 中调用，并 `await context.sync()`

## 常见问题

**Cannot find module '@/shared'**
→ 检查 tsconfig.json 和 webpack.config.js 的 alias 配置

**Socket.IO 连接失败**
→ 检查后端运行、URL 配置、命名空间（`/word`、`/ppt`）、CORS

**Office 无法加载加载项**
→ `pnpm clear-cache` → 关闭 Office → 重启 dev 服务器 → 重启 Office

**端口占用**
```bash
lsof -ti:3002 | xargs kill -9  # macOS
```

## 项目级文档

各项目的详细开发指南：
- `word-editor4ai/CLAUDE.md` - Word 工具开发最佳实践
- `ppt-editor4ai/CLAUDE.md` - PPT 工具开发指南（待创建）
- `excel-editor4ai/CLAUDE.md` - Excel 工具开发指南（待创建）

**查看共享文档**：
- `docs/SOCKET_IO_API_STANDARD.md` - 完整协议规范
- `docs/DEVELOPER_GUIDE.md` - 开发指南

## Jira & Confluence 集成

### Jira 项目
- **项目名称**: Office4AI
- **项目 Key**: `OF4AI`
- **项目 ID**: 10110
- **项目类型**: Software (Classic)
- **访问地址**: https://turingfocus.atlassian.net/projects/OF4AI
- **问题类型**:
  - 故事 (Story) - 用户功能需求
  - 任务 (Task) - 特殊的小任务
  - 缺陷 (Bug) - 问题或错误
  - 长篇故事 (Epic) - 相关缺陷、故事和任务集
  - 子任务 (Sub-task) - 大任务中的小任务

### OASP 协议文档
- **文档地址**: https://doc.turingfocus.cn/oasp/latest/specification/
- **用途**: Socket.IO API 协议规范（OASP - Office AI Service Protocol）
- **主要章节**:
  - [事件规范](https://doc.turingfocus.cn/oasp/latest/specification/events/)
  - [Word 事件](https://doc.turingfocus.cn/oasp/latest/specification/events-word/)
  - [错误码参考](https://doc.turingfocus.cn/oasp/latest/specification/error-codes/)

### 快速链接
- **Jira 项目**: https://turingfocus.atlassian.net/browse/OF4AI
- **OASP 协议首页**: https://doc.turingfocus.cn/oasp/latest/

### 使用 MCP 工具管理项目
可以通过 MCP 工具直接与 Jira 交互：
- 创建/查询/更新 Jira 问题
- 添加评论和状态流转

