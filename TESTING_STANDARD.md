# Office Editor4AI 测试规范

> 本文档定义了 Office Add-In 项目的测试标准与框架规范，适用于 Word/Excel/PowerPoint 三个模块。

## 1. 测试分层架构

```
┌─────────────────────────────────────────────────────────────────────────────┐
│                           E2E Tests (可选)                                   │
│                    需要真实 Office 环境，参见 E2E_TESTING.md                   │
├─────────────────────────────────────────────────────────────────────────────┤
│                          Contract Tests                                      │
│              验证 AddIn ↔ Python 服务端的 Socket.IO 协议兼容性                │
├─────────────────────────────────────────────────────────────────────────────┤
│                         Integration Tests                                    │
│           Handler + Office Tools 集成测试（mock Office API）                 │
├─────────────────────────────────────────────────────────────────────────────┤
│                            Unit Tests                                        │
│         Handlers / Schemas / Utils / Components / Tools 独立测试             │
└─────────────────────────────────────────────────────────────────────────────┘
```

### 1.1 各层职责

| 测试层级 | 职责 | 运行环境 | 运行频率 |
|---------|------|---------|---------|
| **Unit Tests** | 验证单个函数/类/组件的行为 | CI (Linux) | 每次提交 |
| **Integration Tests** | 验证模块间协作 | CI (Linux) | 每次提交 |
| **Contract Tests** | 验证与 Python 服务端的协议兼容性 | CI (Linux) | 每次提交 |
| **E2E Tests** | 验证真实 Office 环境下的完整流程 | Windows Runner | 发布前 |

---

## 2. 技术栈

### 2.1 核心依赖

| 依赖 | 版本 | 用途 |
|-----|------|-----|
| `vitest` | ^4.0.14 | 测试框架 |
| `@vitest/ui` | ^4.0.14 | 可视化测试界面 |
| `@testing-library/react` | ^16.3.0 | React 组件测试 |
| `@testing-library/user-event` | ^14.6.1 | 用户交互模拟 |
| `@testing-library/jest-dom` | ^6.9.1 | DOM 断言扩展 |
| `jsdom` | ^27.2.0 | 浏览器环境模拟 |
| `office-addin-mock` | ^3.0.6 | Office.js API Mock |
| `zod` | ^4.3.5 | Schema 验证 |
| `@pact-foundation/pact` | ^13.x | Contract Testing |

### 2.2 新增依赖（Contract Testing）

```bash
pnpm add -D @pact-foundation/pact @pact-foundation/pact-core
```

---

## 3. 目录结构规范

```
{word|ppt|excel}-editor4ai/
├── src/
│   ├── socketio/
│   │   ├── handlers/           # Socket.IO 事件处理器
│   │   ├── schemas/            # Zod Schema 定义
│   │   ├── types/              # TypeScript 类型定义
│   │   └── client.ts           # Socket.IO 客户端
│   ├── {word|ppt|excel}-tools/ # Office API 工具函数
│   └── taskpane/
│       └── components/         # UI 组件
├── tests/
│   ├── setup.ts                # 全局测试配置
│   ├── utils/
│   │   └── test-utils.tsx      # 测试工具函数
│   ├── unit/                   # 单元测试
│   │   ├── components/         # UI 组件测试
│   │   ├── {word|ppt|excel}-tools/  # Office 工具函数测试
│   │   └── socketio/           # Socket.IO 相关测试
│   │       ├── handlers/       # Handler 单元测试
│   │       ├── schemas/        # Schema 验证测试
│   │       └── client.test.ts  # Client 测试
│   ├── integration/            # 集成测试
│   │   └── *.integration.test.ts
│   └── contract/               # Contract 测试
│       ├── pacts/              # 生成的 Pact 文件
│       └── *.pact.test.ts      # Pact 测试用例
└── vitest.config.ts
```

### 3.1 文件命名规范

| 类型 | 命名模式 | 示例 |
|-----|---------|-----|
| 单元测试 | `{name}.test.ts(x)` | `word-handlers.test.ts` |
| 集成测试 | `{name}.integration.test.ts(x)` | `text-insertion.integration.test.tsx` |
| Contract 测试 | `{name}.pact.test.ts` | `word-events.pact.test.ts` |
| Schema 测试 | `{name}-schemas.test.ts` | `word-schemas.test.ts` |

---

## 4. 单元测试规范

### 4.1 Socket.IO Handler 测试

每个 Handler 必须测试以下场景：

```typescript
describe('GetSelectedContentHandler', () => {
  // 1. 正常请求处理
  it('should return content info for valid request', async () => {});
  
  // 2. 请求验证失败
  it('should return validation error for invalid request', async () => {});
  
  // 3. Office API 错误处理
  it('should map Office API errors to correct error codes', async () => {});
  
  // 4. 特定业务错误
  it('should return SELECTION_EMPTY when selection is empty', async () => {});
});
```

### 4.2 Zod Schema 测试

每个 Schema 必须测试：

```typescript
describe('InsertTextRequestSchema', () => {
  // 1. 有效数据解析
  it('should parse valid request', () => {
    const result = InsertTextRequestSchema.safeParse({
      requestId: 'req-123',
      documentUri: 'file:///test.docx',
      text: 'Hello',
      location: 'Cursor',
    });
    expect(result.success).toBe(true);
  });
  
  // 2. 必填字段缺失
  it('should reject missing required fields', () => {
    const result = InsertTextRequestSchema.safeParse({});
    expect(result.success).toBe(false);
  });
  
  // 3. 类型错误
  it('should reject invalid types', () => {
    const result = InsertTextRequestSchema.safeParse({
      requestId: 123, // should be string
      documentUri: 'file:///test.docx',
      text: 'Hello',
    });
    expect(result.success).toBe(false);
  });
  
  // 4. 枚举值验证
  it('should reject invalid enum values', () => {
    const result = InsertTextRequestSchema.safeParse({
      requestId: 'req-123',
      documentUri: 'file:///test.docx',
      text: 'Hello',
      location: 'Invalid',
    });
    expect(result.success).toBe(false);
  });
  
  // 5. 可选字段默认值
  it('should apply default values', () => {
    const result = InsertTextRequestSchema.parse({
      requestId: 'req-123',
      documentUri: 'file:///test.docx',
      text: 'Hello',
    });
    expect(result.location).toBe('Cursor');
  });
});
```

### 4.3 Office Tools 测试

```typescript
describe('insertText', () => {
  beforeEach(() => {
    // Mock Word.run
    vi.mocked(Word.run).mockImplementation(async (callback) => {
      const mockContext = createMockWordContext();
      return callback(mockContext);
    });
  });
  
  // 1. 正常插入
  it('should insert text at cursor position', async () => {});
  
  // 2. 格式应用
  it('should apply text formatting', async () => {});
  
  // 3. 不同位置插入
  it('should insert at document start', async () => {});
  it('should insert at document end', async () => {});
  
  // 4. 错误处理
  it('should throw on Office API failure', async () => {});
});
```

### 4.4 UI 组件测试

```typescript
describe('TextInsertion Component', () => {
  // 1. 渲染测试
  it('should render input and button', () => {});
  
  // 2. 用户交互
  it('should call insertText on button click', async () => {});
  
  // 3. 加载状态
  it('should show loading state during operation', async () => {});
  
  // 4. 错误显示
  it('should display error message on failure', async () => {});
  
  // 5. 禁用状态
  it('should disable button when input is empty', () => {});
});
```

---

## 5. 集成测试规范

### 5.1 Handler + Tools 集成

测试 Handler 与 Office Tools 的完整调用链：

```typescript
describe('Word Handler Integration', () => {
  it('should complete get selected content flow', async () => {
    // 1. 创建 handler
    const handler = new GetSelectedContentHandler();
    
    // 2. Mock Office API 返回特定数据
    vi.mocked(Word.run).mockImplementation(async (callback) => {
      const context = createMockWordContext({
        selection: { text: 'Test content' }
      });
      return callback(context);
    });
    
    // 3. 执行 handler
    const response = await new Promise((resolve) => {
      handler.handle({
        requestId: 'req-123',
        documentUri: 'file:///test.docx',
      }, resolve);
    });
    
    // 4. 验证完整响应
    expect(response).toMatchObject({
      success: true,
      data: {
        text: 'Test content',
        elements: expect.any(Array),
        metadata: expect.objectContaining({
          characterCount: expect.any(Number),
        }),
      },
    });
  });
});
```

### 5.2 UI + Handler 集成

```typescript
describe('TextInsertion Integration', () => {
  it('should complete text insertion workflow', async () => {
    const user = userEvent.setup();
    
    // Mock Office API
    const mockInsert = vi.fn();
    vi.mocked(Word.run).mockImplementation(async (callback) => {
      const context = createMockWordContext({ insertText: mockInsert });
      return callback(context);
    });
    
    renderWithProviders(<TextInsertion />);
    
    // 用户输入
    await user.type(screen.getByRole('textbox'), 'Hello World');
    await user.click(screen.getByRole('button', { name: /插入/i }));
    
    // 验证 Office API 被调用
    await waitFor(() => {
      expect(mockInsert).toHaveBeenCalledWith('Hello World', expect.any(String));
    });
    
    // 验证成功提示
    expect(screen.getByText(/成功/i)).toBeInTheDocument();
  });
});
```

---

## 6. Contract Testing 规范

### 6.1 概述

使用 Pact 进行 Consumer-Driven Contract Testing：
- **Consumer**: Office Add-In（TypeScript）
- **Provider**: Python Socket.IO 服务端

### 6.2 Pact 配置

```typescript
// tests/contract/pact-setup.ts
import { PactV4, MatchersV3 } from '@pact-foundation/pact';
import path from 'path';

export const wordPact = new PactV4({
  consumer: 'WordAddIn',
  provider: 'Office4AIServer',
  dir: path.resolve(__dirname, 'pacts'),
  logLevel: 'warn',
});

// 通用匹配器
export const matchers = {
  requestId: MatchersV3.uuid(),
  documentUri: MatchersV3.regex(/^file:\/\/\/.*\.docx$/, 'file:///test.docx'),
  timestamp: MatchersV3.integer(),
};
```

### 6.3 Contract 测试用例

```typescript
// tests/contract/word-events.pact.test.ts
import { wordPact, matchers } from './pact-setup';
import { MatchersV3 } from '@pact-foundation/pact';

describe('Word Socket.IO Contract Tests', () => {
  describe('word:get:selectedContent', () => {
    it('should receive content info response', async () => {
      await wordPact
        .addInteraction()
        .given('document has selected content')
        .uponReceiving('a get selected content request')
        .withRequest('POST', '/word/get/selectedContent', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              options: MatchersV3.like({
                includeText: true,
                includeImages: true,
              }),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              text: MatchersV3.string(),
              elements: MatchersV3.eachLike({
                id: MatchersV3.string(),
                type: MatchersV3.string(),
              }),
              metadata: MatchersV3.like({
                isEmpty: false,
                characterCount: MatchersV3.integer(),
                paragraphCount: MatchersV3.integer(),
              }),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          // 调用被测代码
          const response = await fetch(
            `${mockServer.url}/word/get/selectedContent`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440000',
                documentUri: 'file:///test.docx',
                options: { includeText: true, includeImages: true },
              }),
            }
          );
          
          expect(response.status).toBe(200);
          const data = await response.json();
          expect(data.success).toBe(true);
        });
    });
    
    it('should handle error response', async () => {
      await wordPact
        .addInteraction()
        .given('document has no selection')
        .uponReceiving('a get selected content request with empty selection')
        .withRequest('POST', '/word/get/selectedContent', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: false,
            error: {
              code: '3002', // SELECTION_EMPTY
              message: MatchersV3.string(),
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/get/selectedContent`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440000',
                documentUri: 'file:///test.docx',
              }),
            }
          );
          
          const data = await response.json();
          expect(data.success).toBe(false);
          expect(data.error.code).toBe('3002');
        });
    });
  });
  
  describe('word:insert:text', () => {
    it('should receive success response', async () => {
      await wordPact
        .addInteraction()
        .given('document is ready')
        .uponReceiving('an insert text request')
        .withRequest('POST', '/word/insert/text', (builder) => {
          builder
            .headers({ 'Content-Type': 'application/json' })
            .jsonBody({
              requestId: matchers.requestId,
              documentUri: matchers.documentUri,
              text: MatchersV3.string('Hello World'),
              location: MatchersV3.regex(/^(Cursor|Start|End)$/, 'Cursor'),
            });
        })
        .willRespondWith(200, (builder) => {
          builder.jsonBody({
            requestId: MatchersV3.string(),
            success: true,
            data: {
              inserted: true,
            },
            timestamp: MatchersV3.integer(),
          });
        })
        .executeTest(async (mockServer) => {
          const response = await fetch(
            `${mockServer.url}/word/insert/text`,
            {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({
                requestId: '550e8400-e29b-41d4-a716-446655440000',
                documentUri: 'file:///test.docx',
                text: 'Hello World',
                location: 'Cursor',
              }),
            }
          );
          
          const data = await response.json();
          expect(data.success).toBe(true);
          expect(data.data.inserted).toBe(true);
        });
    });
  });
});
```

### 6.4 Provider 验证（Python 端）

Python 服务端需要运行 Pact Provider 验证：

```python
# tests/contract/test_pact_provider.py
import pytest
from pact import Verifier

@pytest.fixture
def pact_verifier():
    return Verifier(
        provider='Office4AIServer',
        provider_base_url='http://localhost:4443',
    )

def test_word_addin_contract(pact_verifier):
    """验证 Word Add-In 的契约"""
    pact_verifier.verify_pacts(
        pact_urls=[
            'path/to/WordAddIn-Office4AIServer.json'
        ],
        provider_states_setup_url='http://localhost:4443/_pact/provider-states',
    )
```

### 6.5 CI/CD 集成

```yaml
# .github/workflows/test.yml
jobs:
  contract-tests:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
      
      - name: Setup Node.js
        uses: actions/setup-node@v4
        with:
          node-version: '20'
          
      - name: Install dependencies
        run: pnpm install
        
      - name: Run Contract Tests
        run: pnpm test:contract
        
      - name: Upload Pact files
        uses: actions/upload-artifact@v4
        with:
          name: pacts
          path: '**/tests/contract/pacts/*.json'
```

---

## 7. 测试覆盖率要求

### 7.1 覆盖率阈值

| 模块 | Lines | Functions | Branches | Statements |
|-----|-------|-----------|----------|------------|
| `socketio/handlers/` | 80% | 80% | 75% | 80% |
| `socketio/schemas/` | 90% | 90% | 85% | 90% |
| `{word|ppt|excel}-tools/` | 70% | 70% | 65% | 70% |
| `taskpane/components/` | 60% | 60% | 55% | 60% |
| **Overall** | 70% | 70% | 65% | 70% |

### 7.2 Vitest 覆盖率配置

```typescript
// vitest.config.ts
export default defineConfig({
  test: {
    coverage: {
      provider: 'v8',
      reporter: ['text', 'json', 'html', 'lcov'],
      exclude: [
        'node_modules/',
        'tests/',
        'dist/',
        '**/*.config.ts',
        '**/commands.ts',
      ],
      thresholds: {
        lines: 70,
        functions: 70,
        branches: 65,
        statements: 70,
      },
    },
  },
});
```

---

## 8. Mock 策略

### 8.1 Office.js Mock

```typescript
// tests/setup.ts
global.Word = {
  run: vi.fn((callback) => {
    const context = createDefaultMockContext();
    return Promise.resolve(callback(context));
  }),
  Alignment: { left: 'Left', centered: 'Centered', right: 'Right', justified: 'Justified' },
  // ... 其他枚举
} as any;

global.Office = {
  onReady: vi.fn((callback) => {
    callback?.({ host: 'Word', platform: 'PC' });
    return Promise.resolve({ host: 'Word', platform: 'PC' });
  }),
} as any;
```

### 8.2 Socket.IO Client Mock

```typescript
// tests/unit/socketio/client.test.ts
vi.mock('socket.io-client', () => ({
  io: vi.fn(() => createMockSocket()),
}));

function createMockSocket() {
  const callbacks = new Map<string, Function[]>();
  
  return {
    connected: false,
    id: 'mock-socket-id',
    on: vi.fn((event, cb) => {
      if (!callbacks.has(event)) callbacks.set(event, []);
      callbacks.get(event)!.push(cb);
    }),
    emit: vi.fn(),
    disconnect: vi.fn(),
    // 辅助方法：触发事件
    __trigger: (event: string, ...args: any[]) => {
      callbacks.get(event)?.forEach(cb => cb(...args));
    },
  };
}
```

---

## 9. 运行命令

### 9.1 Package.json Scripts

```json
{
  "scripts": {
    "test": "pnpm -r --parallel test:run",
    "test:watch": "vitest",
    "test:ui": "vitest --ui",
    "test:coverage": "vitest run --coverage",
    "test:unit": "vitest run tests/unit",
    "test:integration": "vitest run tests/integration",
    "test:contract": "vitest run tests/contract",
    "test:word": "pnpm --filter word-editor4ai test",
    "test:ppt": "pnpm --filter ppt-editor4ai test",
    "test:excel": "pnpm --filter excel-editor4ai test"
  }
}
```

### 9.2 常用命令

```bash
# 运行所有测试
pnpm test

# 运行特定模块测试
pnpm test:word
pnpm test:ppt
pnpm test:excel

# 运行特定类型测试
pnpm test:unit
pnpm test:integration
pnpm test:contract

# 生成覆盖率报告
pnpm test:coverage

# 可视化测试界面
pnpm test:ui

# 监听模式
pnpm test:watch
```

---

## 10. 新功能开发测试清单

开发新的 Socket.IO 事件时，必须完成以下测试：

### 10.1 Schema 层

- [ ] 定义 Request Schema（`socketio/schemas/{module}-schemas.ts`）
- [ ] 定义 Response Schema
- [ ] 编写 Schema 验证测试（`tests/unit/socketio/schemas/`）
  - [ ] 有效数据解析
  - [ ] 必填字段验证
  - [ ] 类型验证
  - [ ] 枚举值验证
  - [ ] 默认值验证

### 10.2 Handler 层

- [ ] 实现 Handler 类（`socketio/handlers/{module}-handlers.ts`）
- [ ] 编写 Handler 单元测试（`tests/unit/socketio/handlers/`）
  - [ ] 正常请求处理
  - [ ] 请求验证失败
  - [ ] Office API 错误映射
  - [ ] 业务错误处理

### 10.3 Office Tools 层

- [ ] 实现工具函数（`{module}-tools/`）
- [ ] 编写工具函数测试（`tests/unit/{module}-tools/`）
  - [ ] 正常执行
  - [ ] 参数验证
  - [ ] 错误处理

### 10.4 集成测试

- [ ] Handler + Tools 集成测试（`tests/integration/`）
- [ ] UI + Handler 集成测试（如适用）

### 10.5 Contract 测试

- [ ] 添加 Pact 交互定义（`tests/contract/{module}-events.pact.test.ts`）
  - [ ] 成功响应契约
  - [ ] 错误响应契约
- [ ] 更新 Provider States（Python 端）

---

## 11. 错误码测试覆盖

确保所有错误码都有对应的测试用例：

| 错误码 | 描述 | 必须测试场景 |
|-------|------|-------------|
| 1000 | UNKNOWN_ERROR | 未知异常捕获 |
| 1001 | INVALID_REQUEST | 请求格式错误 |
| 1002 | TIMEOUT | 操作超时 |
| 3000 | OFFICE_API_ERROR | Office API 调用失败 |
| 3001 | DOCUMENT_NOT_FOUND | 文档未找到 |
| 3002 | SELECTION_EMPTY | 选区为空 |
| 3003 | OPERATION_FAILED | 操作执行失败 |
| 4000 | VALIDATION_ERROR | 参数验证失败 |
| 4001 | MISSING_PARAM | 缺少必填参数 |
| 4002 | INVALID_PARAM | 参数值无效 |

---

## 12. 附录

### 12.1 测试工具函数参考

```typescript
// tests/utils/test-utils.tsx

// 带 Provider 的渲染
export function renderWithProviders(ui: React.ReactElement) {
  return render(
    <FluentProvider theme={webLightTheme}>
      {ui}
    </FluentProvider>
  );
}

// 创建 Mock Word Context
export function createMockWordContext(overrides?: Partial<MockWordContext>) {
  return {
    document: {
      getSelection: vi.fn(() => ({
        text: overrides?.selection?.text ?? 'Mock text',
        load: vi.fn(),
        insertText: vi.fn(),
      })),
      body: {
        getRange: vi.fn(() => ({
          insertText: vi.fn(),
        })),
      },
    },
    sync: vi.fn().mockResolvedValue(undefined),
    ...overrides,
  };
}

// 等待异步操作
export async function waitForAsync(ms = 0) {
  await new Promise(resolve => setTimeout(resolve, ms));
}
```

### 12.2 相关文档

- [Vitest 官方文档](https://vitest.dev/)
- [Testing Library 文档](https://testing-library.com/)
- [Pact 文档](https://docs.pact.io/)
- [Office Add-In 测试指南](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/testing-and-troubleshooting)
