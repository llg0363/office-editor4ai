# CLAUDE.md

本文件为 Claude Code (claude.ai/code) 在此代码库中工作时提供指导。

## 项目概述

**office-editor4ai** 是一个 monorepo，包含三个 Microsoft Office 加载项（Word、PowerPoint、Excel），通过 Socket.IO 连接到 AI 后端。这些加载项使 AI 代理能够通过标准化协议操作 Office 文档。

- **架构**: pnpm workspace monorepo，包含 3 个独立的 Office 加载项项目
- **通信**: Socket.IO 客户端-服务器架构，Python 后端 (office4ai) 向 TypeScript 客户端推送命令
- **构建系统**: Webpack 5，包含自定义代码分割优化
- **UI 框架**: React 18 + FluentUI React Components
- **平台**: Chrome 90+, Edge 90+, Safari 14+, Firefox 88+ (仅现代浏览器)

## 项目结构

```
office-editor4ai/
├── src/shared/              # Socket.IO 协议的共享 TypeScript 类型
│   ├── index.ts             # 所有共享类型的主导出文件
│   ├── socketio-types.ts    # 事件命名空间 (WordEvents, PptEvents 等)
│   ├── protocol.ts          # 协议工具函数
│   └── error-codes.ts       # ErrorCode 类型和 ErrorCodes 值
├── docs/                    # 文档 (API 规范、开发者指南)
├── excel-editor4ai/         # Excel 加载项 (端口 3001)
├── word-editor4ai/          # Word 加载项 (端口 3002)
│   ├── src/
│   │   ├── socketio/        # Socket.IO 客户端实现
│   │   │   ├── client.ts    # 主 WordSocketClient 类
│   │   │   ├── handlers/    # 请求/响应处理器
│   │   │   ├── utils/       # 工具函数 (request-id, error-handler)
│   │   │   └── types.ts     # 本地类型 (Logger, SocketIOConfig)
│   │   ├── taskpane/        # React 任务窗格 UI
│   │   │   └── components/
│   │   │       ├── tools/   # 31 个 Word 操作工具组件
│   │   │       └── ToolsDebugPage.tsx  # 主工具列表页面
│   │   ├── shared/          # 指向 src/shared 的符号链接
│   │   └── commands/        # Office.js 功能区命令
│   └── webpack.config.js    # 使用 SplitChunksPlugin 优化
└── ppt-editor4ai/           # PowerPoint 加载项 (端口 3003)
    └── (结构与 word-editor4ai 类似，无 Socket.IO)
```

### 重要说明：共享代码位置

**不要重复代码** - 所有共享的 Socket.IO 类型都在 `/Users/jqq/WebstormProjects/office-editor4ai/src/shared/`

每个编辑器项目都有一个符号链接：`word-editor4ai/src/shared` → `src/shared`

导入共享类型时：
```typescript
// 在 word-editor4ai 或 ppt-editor4ai 中
import { ErrorCodes, BaseRequest, WordEvents } from '@/shared';
```

`@/shared` 路径别名在 `tsconfig.json` 和 `webpack.config.js` 中都有配置。

## 常用命令

### 开发
```bash
# 安装所有依赖（从根目录）
pnpm install

# 启动开发服务器（单个）
pnpm dev:word     # http://localhost:3002
pnpm dev:ppt      # http://localhost:3003
pnpm dev:excel    # http://localhost:3001

# 启动 Office 进行调试
pnpm start:word   # 打开 Word 并加载清单文件
```

### 构建
```bash
# 生产构建（所有项目）
pnpm build

# 构建单个项目
cd word-editor4ai && pnpm build

# 开发构建（带 source maps）
pnpm build:dev
```

### 测试和代码检查
```bash
# 运行测试
pnpm test                    # 所有项目
pnpm test:word               # 仅 Word
pnpm test:coverage           # 带覆盖率报告

# 代码检查
pnpm lint                    # 检查所有代码
pnpm lint:fix                # 自动修复问题
```

### 验证
```bash
# 验证 Office 清单文件
pnpm validate:all
pnpm validate:word
```

### 清理
```bash
# 清除 Office 缓存（当加载项无法加载时）
pnpm clear-cache

# 清理所有 node_modules
pnpm clean
```

## 核心架构概念

### 1. Socket.IO 客户端架构（仅 Word）

**Word 有自定义的 Socket.IO 客户端**；PPT 和 Excel 没有。

客户端遵循**基于处理器的架构**：

```typescript
// 在 word-editor4ai/src/socketio/client.ts
class WordSocketClient {
  - config: SocketIOConfig
  - socket: Socket
  - registry: HandlerRegistry  // 将事件名映射到处理器
  - connect()
  - registerHandler(event, handler)
  - emit(event, data)
}

// 处理器处理特定的 Socket.IO 事件
class BaseHandler {
  - canHandle(): boolean
  - handle(): Promise<BaseResponse>
}

// handlers/word-handlers.ts 中的具体处理器
class GetContentHandler extends BaseHandler { ... }
```

**关键文件**：
- `word-editor4ai/src/socketio/client.ts:1` - 主客户端类
- `word-editor4ai/src/socketio/handlers/base-handler.ts:1` - 抽象基类处理器
- `word-editor4ai/src/socketio/handlers/word-handlers.ts:1` - Word 特定处理器（31 个工具）
- `word-editor4ai/src/socketio/handlers/handler-registry.ts:1` - 处理器注册

### 2. Webpack 代码分割策略

项目使用**激进的代码分割**来减少 bundle 大小：

**入口点** (word-editor4ai/webpack.config.js:22-38)：
- `polyfill-modern` - 现代浏览器的最小 polyfills（36 KB vs 228 KB）
- `react` - React + ReactDOM（140 KB）
- `socketio` - Socket.IO 客户端（仅 Word，16 KB）
- `taskpane` - 主 React 应用（依赖 react + socketio）
- `commands` - 功能区按钮命令

**SplitChunksPlugin 缓存组** (word-editor4ai/webpack.config.js:42-99)：
- `react-vendor` - React 核心库
- `fluentui-vendor` - FluentUI 组件（不包括图标）
- `socketio-vendor` - Socket.IO 依赖
- `icons-common` - 常用图标（预加载）
- `icons-lazy` - 不常用图标（懒加载）
- `vendor` - 其他第三方库
- `common` - 共享代码

**优化效果**：
- Word: taskpane.js 从 954 KB → 284 KB（减少 70%）
- PPT: taskpane.js 从 642 KB → 212 KB（减少 67%）

### 3. TypeScript 配置

**目标**: ES2020（不是 ES5）- 仅现代浏览器

**重要设置** (word-editor4ai/tsconfig.json:2-37)：
```json
{
  "compilerOptions": {
    "target": "es2020",
    "lib": ["es2020", "dom", "dom.iterable"],
    "module": "ES2020",
    "moduleResolution": "bundler",
    "jsx": "react-jsx",
    "baseUrl": ".",
    "paths": {
      "@/*": ["./src/*"],
      "@/shared": ["./src/shared"]
    }
  },
  "include": ["src/**/*"],
  "exclude": ["node_modules", "dist", "tests/**/*"]
}
```

**注意**: 测试文件当前被排除在构建之外，因为存在 TypeScript 错误。

### 4. 工具组件架构

`src/taskpane/components/tools/` 中的每个工具都是独立的 React 组件，它们：

1. 调用 Office.js API 与文档交互
2. 在 UI 中显示结果
3. 可以手动触发或通过 Socket.IO 事件触发

**工具组件示例**：
```typescript
// word-editor4ai/src/taskpane/components/tools/VisibleContent.tsx
export default function VisibleContent() {
  const [pages, setPages] = useState<PageInfo[]>([]);

  const getVisibleContent = async () => {
    await Word.run(async (context) => {
      // Office.js API 调用
      const body = context.document.body;
      const content = body.getHtml();
      await context.sync();
      setPages(parseContent(content.value));
    });
  };

  return (
    <div>
      <Button onClick={getVisibleContent}>获取内容</Button>
      {/* 显示结果 */}
    </div>
  );
}
```

### 5. 共享 Socket.IO 协议

协议在 `src/shared/socketio-types.ts` 中定义，为每个 Office 应用提供**命名空间**：

```typescript
namespace WordEvents {
  // 服务器 → 客户端命令
  export interface GetSelectedContent { ... }
  export interface ReplaceText { ... }
  // ... 27+ Word 特定事件
}

namespace PptEvents {
  // PowerPoint 特定事件
}

namespace ClientEvents {
  // 客户端 → 服务器事件
  export interface SelectionChanged { ... }
  export interface ErrorOccurred { ... }
}
```

**用法**：
```typescript
import { WordEvents, ClientEvents, ErrorCodes } from '@/shared';

// 类型安全的 Socket.IO 事件
socket.on('word:get:selectedContent', (req: WordEvents.GetSelectedContent) => {
  // 处理请求
});
```

## 开发关键规则

### 1. 正确导入共享类型

**始终**使用 `@/shared` 路径别名导入共享类型：

```typescript
// ✅ 正确
import { ErrorCodes, BaseRequest, WordEvents } from '@/shared';

// ❌ 错误（不要使用相对路径）
import { ErrorCodes } from '../../shared/error-codes';

// ❌ 错误（不要重复类型）
// 不要将类型复制到单个项目的 src/shared 文件夹中
```

### 2. 不要破坏 Word 中的 Socket.IO

Socket.IO 客户端必须保持**同步加载**（不要懒加载）：

- ✅ Socket.IO 在自己的入口点：`socketio: "./src/socketio/client.ts"`
- ✅ taskpane 依赖 socketio：`dependOn: ["react", "socketio"]`
- ❌ 不要用 React.lazy() 懒加载 Socket.IO 客户端

### 3. Webpack 别名配置

更新 webpack.config.js 时，确保两个别名都存在：

```javascript
resolve: {
  alias: {
    '@': path.resolve(__dirname, 'src'),
    '@/shared': path.resolve(__dirname, 'src/shared'),  // @/shared 导入必需
  },
}
```

### 4. 端口配置一致性

端口必须在 3 个地方匹配（以 Word 为例）：

1. `word-editor4ai/package.json` → `config.dev_server_port: 3002`
2. `word-editor4ai/manifest.xml` → 所有 `localhost:3002` URL
3. `word-editor4ai/webpack.config.js` → `urlDev: "https://localhost:3002/"`

**端口分配**：
- Excel: 3001
- Word: 3002
- PowerPoint: 3003

### 5. 测试文件被排除在构建之外

当前状态：`tsconfig.json` 排除了 `tests/**/*` 的编译。

如果需要修复测试错误，测试文件中有 48 个 TypeScript 错误。单独运行测试：
```bash
pnpm test:word  # 测试直接通过 vitest 运行，不通过 webpack
```

### 6. Office.js API 模式

编写 Office.js 交互时：

```typescript
// ✅ 正确模式
await Word.run(async (context) => {
  const body = context.document.body;
  const range = body.getRange();
  await context.sync();  // 始终 sync 以加载值

  // 现在可以使用 range.text
  console.log(range.text);
});

// ❌ 错误 - 忘记 context.sync()
await Word.run(async (context) => {
  const body = context.document.body;
  console.log(body.text);  // undefined!
});
```

## 常见问题和解决方案

### "Cannot find module '@/shared'"

**原因**: TypeScript 路径别名未正确配置
**修复**: 检查 `tsconfig.json` 是否有：
```json
{
  "baseUrl": ".",
  "paths": {
    "@/*": ["./src/*"],
    "@/shared": ["./src/shared"]
  }
}
```
以及 webpack.config.js 中有相应的别名配置。

### "Socket.IO connection fails"

**检查清单**：
1. 后端服务器是否正在运行？
2. Socket.IO URL 是否正确（在 `word-editor4ai/src/socketio/config.ts` 中）？
3. 命名空间是否正确？（`/word`、`/ppt`、`/excel`）
4. 检查浏览器控制台是否有 CORS 错误

### "Port already in use"

```bash
# macOS/Linux
lsof -ti:3002 | xargs kill -9

# Windows
netstat -ano | findstr :3002
taskkill /PID <PID> /F
```

### "Office won't load the add-in"

1. 清除 Office 缓存：`pnpm clear-cache`
2. 关闭所有 Office 应用
3. 重新启动开发服务器：`pnpm dev:word`
4. 再次启动 Office：`pnpm start:word`

### "Build succeeds but tools don't work"

大多数工具组件需要在 Office 内部运行。测试方法：

1. 启动开发服务器：`pnpm dev:word`
2. 启动 Office：`pnpm start:word`
3. 使用浏览器开发工具（F12）检查控制台错误

## 添加新功能

### 添加新的 Word 工具

1. 创建组件：`word-editor4ai/src/taskpane/components/tools/MyNewTool.tsx`
2. 添加到 ToolsDebugPage.tsx 的工具列表
3. 可选：在 `word-editor4ai/src/socketio/handlers/word-handlers.ts` 中添加 Socket.IO 处理器
4. 如果使用 Socket.IO，添加共享类型到 `src/shared/socketio-types.ts`

### 添加共享类型

1. 编辑 `/Users/jqq/WebstormProjects/office-editor4ai/src/shared/socketio-types.ts`
2. 从 `src/shared/index.ts` 导出
3. 在项目中导入：`import { NewType } from '@/shared'`

### 更新依赖

```bash
# 所有项目
pnpm update -r --latest

# 特定项目
pnpm --filter word-editor4ai add <package-name>
pnpm --filter word-editor4ai add -D <dev-package-name>
```

## 文档参考

- **开发者指南**: `docs/DEVELOPER_GUIDE.md` - 详细的工作流程和故障排除
- **Socket.IO API**: `docs/SOCKET_IO_API_STANDARD.md` - 完整的协议规范
- **Word 工具设计**: `word-editor4ai/README.md` - 工具架构规划
- **可见内容工具**: `docs/WORD_VISIBLE_CONTENT_TOOL.md` - 示例工具文档

## 性能优化注意事项

代码库已经针对 bundle 大小进行了优化。在进行更改时：

- **避免**添加大型依赖（使用 `webpack-bundle-analyzer` 检查 bundle 大小）
- **应该**懒加载不常用的工具组件（React.lazy）
- **不要**删除 SplitChunksPlugin 配置
- **保持** polyfills 最小化（仅针对现代浏览器）

分析 bundle 大小：
```bash
cd word-editor4ai
pnpm build
# 构建输出将显示文件大小
```

当前优化后的大小：
- Word: ~476 KB 初始加载（polyfill + react + socketio + taskpane）
- PPT: ~388 KB 初始加载（polyfill + react + taskpane）
