# Office Editor4AI E2E 测试设计与实现

> 本文档描述 Office Add-In 项目的端到端（E2E）测试方案设计与实现思路。

## 1. E2E 测试的挑战

### 1.1 Office Add-In 的特殊性

Office Add-In 的 E2E 测试面临以下挑战：

| 挑战 | 描述 |
|-----|------|
| **Office 依赖** | Office.js API 只能在真实 Office 应用中运行 |
| **无 Headless 模式** | 没有官方的 headless Office 环境 |
| **平台限制** | Office 桌面版仅支持 Windows/macOS |
| **CI/CD 环境** | Linux CI 环境无法运行 Office 桌面应用 |

### 1.2 可选方案对比

| 方案 | 优点 | 缺点 | 推荐场景 |
|-----|------|------|---------|
| **Windows Self-hosted Runner** | 真实环境，完整测试 | 需要维护 Windows 机器 | 发布前验证 |
| **Office Online + Playwright** | 可在 Linux 运行 | 功能受限，API 差异 | 基础功能验证 |
| **Script Lab 自动化** | 快速验证 | 手动操作多 | 开发调试 |
| **Mock-based Integration** | CI 友好 | 非真实 E2E | 日常开发 |

---

## 2. 推荐方案：Windows Self-hosted Runner

### 2.1 架构概述

```
┌────────────────────────────────────────────────────────────────────────────┐
│                           GitHub Actions Workflow                          │
├────────────────────────────────────────────────────────────────────────────┤
│                                                                            │
│  ┌─────────────────────┐     ┌─────────────────────────────────────────┐   │
│  │   Linux Runner      │     │      Windows Self-hosted Runner         │   │
│  │   (ubuntu-latest)   │     │                                         │   │
│  ├─────────────────────┤     ├─────────────────────────────────────────┤   │
│  │ • Unit Tests        │     │ • Office Desktop (Word/Excel/PPT)       │   │
│  │ • Integration Tests │     │ • Node.js + Playwright                  │   │
│  │ • Contract Tests    │     │ • Python Socket.IO Server               │   │
│  │ • Lint/Build        │     │ • E2E Test Execution                    │   │
│  └─────────────────────┘     └─────────────────────────────────────────┘   │
│                                                                            │
└────────────────────────────────────────────────────────────────────────────┘
```

### 2.2 Windows Runner 环境要求

| 组件 | 版本要求 | 用途 |
|-----|---------|-----|
| Windows | 10/11 或 Server 2019+ | 操作系统 |
| Microsoft 365 | 最新版 | Office 应用 |
| Node.js | 20.x LTS | 运行测试 |
| Python | 3.11+ | Socket.IO 服务端 |
| Playwright | 最新版 | 浏览器自动化 |

### 2.3 Self-hosted Runner 配置

```bash
# 1. 下载 GitHub Actions Runner
mkdir actions-runner && cd actions-runner
curl -o actions-runner-win-x64.zip -L https://github.com/actions/runner/releases/download/v2.xxx/actions-runner-win-x64-2.xxx.zip
Expand-Archive -Path actions-runner-win-x64.zip -DestinationPath .

# 2. 配置 Runner
./config.cmd --url https://github.com/YOUR_ORG/office-editor4ai --token YOUR_TOKEN

# 3. 安装为 Windows 服务
./svc.cmd install
./svc.cmd start
```

---

## 3. E2E 测试框架设计

### 3.1 技术栈

| 工具 | 用途 |
|-----|------|
| **Playwright** | 浏览器自动化，控制 Add-In TaskPane |
| **Vitest** | 测试运行器 |
| **office-addin-debugging** | Office Add-In 调试工具 |
| **Python Socket.IO Server** | 模拟/真实后端服务 |

### 3.2 目录结构

```
tests/
├── e2e/
│   ├── fixtures/
│   │   ├── test-document.docx      # 测试用文档
│   │   ├── test-presentation.pptx  # 测试用演示文稿
│   │   └── test-workbook.xlsx      # 测试用工作簿
│   ├── helpers/
│   │   ├── office-launcher.ts      # Office 应用启动器
│   │   ├── addin-loader.ts         # Add-In 加载器
│   │   └── socket-server.ts        # 测试用 Socket.IO 服务
│   ├── word/
│   │   ├── text-insertion.e2e.test.ts
│   │   ├── content-retrieval.e2e.test.ts
│   │   └── selection-operations.e2e.test.ts
│   ├── ppt/
│   │   └── slide-operations.e2e.test.ts
│   ├── excel/
│   │   └── cell-operations.e2e.test.ts
│   └── playwright.config.ts
└── ...
```

### 3.3 Playwright 配置

```typescript
// tests/e2e/playwright.config.ts
import { defineConfig } from '@playwright/test';

export default defineConfig({
  testDir: './tests/e2e',
  testMatch: '**/*.e2e.test.ts',
  
  // E2E 测试通常需要更长时间
  timeout: 60000,
  
  // 不并行运行（Office 应用资源冲突）
  workers: 1,
  fullyParallel: false,
  
  // 失败时重试
  retries: 2,
  
  // 报告
  reporter: [
    ['html', { outputFolder: 'e2e-report' }],
    ['json', { outputFile: 'e2e-results.json' }],
  ],
  
  use: {
    // 截图和视频用于调试
    screenshot: 'only-on-failure',
    video: 'retain-on-failure',
    trace: 'retain-on-failure',
  },
});
```

---

## 4. 核心实现

### 4.1 Office 应用启动器

```typescript
// tests/e2e/helpers/office-launcher.ts
import { exec, spawn, ChildProcess } from 'child_process';
import { promisify } from 'util';
import path from 'path';

const execAsync = promisify(exec);

export type OfficeApp = 'Word' | 'Excel' | 'PowerPoint';

interface LaunchOptions {
  app: OfficeApp;
  document?: string;
  addinManifest: string;
  serverUrl: string;
}

export class OfficeLauncher {
  private process: ChildProcess | null = null;
  
  /**
   * 启动 Office 应用并加载 Add-In
   */
  async launch(options: LaunchOptions): Promise<void> {
    const { app, document, addinManifest } = options;
    
    // 1. 注册 Add-In（开发模式）
    await this.registerAddin(addinManifest);
    
    // 2. 启动 Office 应用
    const appPath = this.getAppPath(app);
    const args = document ? [document] : [];
    
    this.process = spawn(appPath, args, {
      detached: false,
      stdio: 'ignore',
    });
    
    // 3. 等待应用启动
    await this.waitForAppReady(app);
  }
  
  /**
   * 关闭 Office 应用
   */
  async close(): Promise<void> {
    if (this.process) {
      this.process.kill();
      this.process = null;
    }
  }
  
  /**
   * 注册 Add-In 到 Office
   */
  private async registerAddin(manifestPath: string): Promise<void> {
    // 使用 office-addin-dev-certs 和 office-addin-debugging
    const absolutePath = path.resolve(manifestPath);
    
    // Windows: 使用 npx office-addin-debugging start
    await execAsync(`npx office-addin-debugging start "${absolutePath}" --debug-method direct`);
  }
  
  /**
   * 获取 Office 应用路径
   */
  private getAppPath(app: OfficeApp): string {
    const basePath = 'C:\\Program Files\\Microsoft Office\\root\\Office16';
    
    const appNames: Record<OfficeApp, string> = {
      Word: 'WINWORD.EXE',
      Excel: 'EXCEL.EXE',
      PowerPoint: 'POWERPNT.EXE',
    };
    
    return path.join(basePath, appNames[app]);
  }
  
  /**
   * 等待应用就绪
   */
  private async waitForAppReady(app: OfficeApp, timeout = 30000): Promise<void> {
    const startTime = Date.now();
    
    while (Date.now() - startTime < timeout) {
      try {
        // 检查进程是否存在
        const { stdout } = await execAsync(`tasklist /FI "IMAGENAME eq ${this.getAppPath(app).split('\\').pop()}"`);
        if (stdout.includes(app.toUpperCase())) {
          // 额外等待 UI 加载
          await new Promise(resolve => setTimeout(resolve, 5000));
          return;
        }
      } catch {
        // 继续等待
      }
      await new Promise(resolve => setTimeout(resolve, 1000));
    }
    
    throw new Error(`Timeout waiting for ${app} to start`);
  }
}
```

### 4.2 Add-In TaskPane 控制器

```typescript
// tests/e2e/helpers/addin-controller.ts
import { Page, Browser, chromium } from '@playwright/test';

export class AddinController {
  private browser: Browser | null = null;
  private page: Page | null = null;
  
  /**
   * 连接到 Add-In TaskPane
   * 
   * Office Add-In 的 TaskPane 运行在 WebView2 中，
   * 可以通过 CDP (Chrome DevTools Protocol) 连接
   */
  async connect(debugPort: number = 9222): Promise<Page> {
    // 连接到 WebView2 的调试端口
    this.browser = await chromium.connectOverCDP(`http://localhost:${debugPort}`);
    
    // 获取 Add-In 页面
    const contexts = this.browser.contexts();
    for (const context of contexts) {
      const pages = context.pages();
      for (const page of pages) {
        const url = page.url();
        if (url.includes('localhost') || url.includes('taskpane')) {
          this.page = page;
          return page;
        }
      }
    }
    
    throw new Error('Add-In TaskPane not found');
  }
  
  /**
   * 获取当前页面
   */
  getPage(): Page {
    if (!this.page) {
      throw new Error('Not connected to Add-In');
    }
    return this.page;
  }
  
  /**
   * 断开连接
   */
  async disconnect(): Promise<void> {
    if (this.browser) {
      await this.browser.close();
      this.browser = null;
      this.page = null;
    }
  }
}
```

### 4.3 测试用 Socket.IO 服务

```typescript
// tests/e2e/helpers/socket-server.ts
import { Server } from 'socket.io';
import { createServer } from 'https';
import { readFileSync } from 'fs';

export interface MockServerOptions {
  port: number;
  certPath: string;
  keyPath: string;
}

export class MockSocketServer {
  private io: Server | null = null;
  private httpServer: ReturnType<typeof createServer> | null = null;
  
  // 记录收到的请求
  public receivedRequests: Array<{ event: string; data: unknown }> = [];
  
  // 预设的响应
  private responses: Map<string, unknown> = new Map();
  
  /**
   * 启动 Mock 服务器
   */
  async start(options: MockServerOptions): Promise<void> {
    const { port, certPath, keyPath } = options;
    
    this.httpServer = createServer({
      cert: readFileSync(certPath),
      key: readFileSync(keyPath),
    });
    
    this.io = new Server(this.httpServer, {
      cors: { origin: '*' },
    });
    
    // Word namespace
    const wordNs = this.io.of('/word');
    wordNs.on('connection', (socket) => {
      // 发送连接确认
      socket.emit('connection:established', {
        sessionId: 'test-session',
        status: 'ready',
        serverTime: Date.now(),
      });
      
      // 监听所有事件
      socket.onAny((event, data, callback) => {
        this.receivedRequests.push({ event, data });
        
        // 返回预设响应
        const response = this.responses.get(event) || {
          requestId: data.requestId,
          success: true,
          data: {},
          timestamp: Date.now(),
        };
        
        if (callback) {
          callback(response);
        }
      });
    });
    
    await new Promise<void>((resolve) => {
      this.httpServer!.listen(port, resolve);
    });
  }
  
  /**
   * 设置预期响应
   */
  setResponse(event: string, response: unknown): void {
    this.responses.set(event, response);
  }
  
  /**
   * 清除记录
   */
  clearRequests(): void {
    this.receivedRequests = [];
  }
  
  /**
   * 停止服务器
   */
  async stop(): Promise<void> {
    if (this.io) {
      this.io.close();
      this.io = null;
    }
    if (this.httpServer) {
      this.httpServer.close();
      this.httpServer = null;
    }
  }
}
```

---

## 5. E2E 测试用例示例

### 5.1 Word 文本插入测试

```typescript
// tests/e2e/word/text-insertion.e2e.test.ts
import { test, expect } from '@playwright/test';
import { OfficeLauncher } from '../helpers/office-launcher';
import { AddinController } from '../helpers/addin-controller';
import { MockSocketServer } from '../helpers/socket-server';
import path from 'path';

test.describe('Word Text Insertion E2E', () => {
  let launcher: OfficeLauncher;
  let controller: AddinController;
  let mockServer: MockSocketServer;
  
  test.beforeAll(async () => {
    // 启动 Mock Socket.IO 服务器
    mockServer = new MockSocketServer();
    await mockServer.start({
      port: 4443,
      certPath: path.resolve(__dirname, '../../certs/localhost.crt'),
      keyPath: path.resolve(__dirname, '../../certs/localhost.key'),
    });
    
    // 启动 Word 并加载 Add-In
    launcher = new OfficeLauncher();
    await launcher.launch({
      app: 'Word',
      document: path.resolve(__dirname, '../fixtures/test-document.docx'),
      addinManifest: path.resolve(__dirname, '../../../word-editor4ai/manifest.xml'),
      serverUrl: 'https://localhost:4443',
    });
    
    // 连接到 Add-In TaskPane
    controller = new AddinController();
    await controller.connect();
  });
  
  test.afterAll(async () => {
    await controller.disconnect();
    await launcher.close();
    await mockServer.stop();
  });
  
  test.beforeEach(async () => {
    mockServer.clearRequests();
  });
  
  test('should insert text at cursor position', async () => {
    const page = controller.getPage();
    
    // 1. 导航到文本插入功能
    await page.click('text=文本插入');
    
    // 2. 输入要插入的文本
    await page.fill('input[placeholder*="输入文本"]', 'Hello E2E Test');
    
    // 3. 点击插入按钮
    await page.click('button:has-text("插入")');
    
    // 4. 等待操作完成
    await page.waitForSelector('text=成功');
    
    // 5. 验证成功提示
    await expect(page.locator('text=成功插入')).toBeVisible();
  });
  
  test('should connect to Socket.IO server', async () => {
    const page = controller.getPage();
    
    // 1. 导航到连接页面
    await page.click('text=连接');
    
    // 2. 点击连接按钮
    await page.click('button:has-text("连接服务器")');
    
    // 3. 等待连接成功
    await page.waitForSelector('text=已连接', { timeout: 10000 });
    
    // 4. 验证连接状态
    await expect(page.locator('[data-testid="connection-status"]')).toHaveText('已连接');
  });
  
  test('should handle server request and response', async () => {
    const page = controller.getPage();
    
    // 设置 Mock 响应
    mockServer.setResponse('word:get:selectedContent', {
      requestId: 'test-req',
      success: true,
      data: {
        text: 'Selected text from E2E',
        elements: [],
        metadata: {
          isEmpty: false,
          characterCount: 20,
          paragraphCount: 1,
        },
      },
      timestamp: Date.now(),
    });
    
    // 1. 触发获取选中内容
    await page.click('button:has-text("获取选中内容")');
    
    // 2. 等待响应
    await page.waitForSelector('text=Selected text from E2E');
    
    // 3. 验证服务器收到请求
    expect(mockServer.receivedRequests).toContainEqual(
      expect.objectContaining({
        event: 'word:get:selectedContent',
      })
    );
  });
});
```

### 5.2 PowerPoint 幻灯片操作测试

```typescript
// tests/e2e/ppt/slide-operations.e2e.test.ts
import { test, expect } from '@playwright/test';
import { OfficeLauncher } from '../helpers/office-launcher';
import { AddinController } from '../helpers/addin-controller';
import path from 'path';

test.describe('PowerPoint Slide Operations E2E', () => {
  let launcher: OfficeLauncher;
  let controller: AddinController;
  
  test.beforeAll(async () => {
    launcher = new OfficeLauncher();
    await launcher.launch({
      app: 'PowerPoint',
      document: path.resolve(__dirname, '../fixtures/test-presentation.pptx'),
      addinManifest: path.resolve(__dirname, '../../../ppt-editor4ai/manifest.xml'),
      serverUrl: 'https://localhost:4443',
    });
    
    controller = new AddinController();
    await controller.connect();
  });
  
  test.afterAll(async () => {
    await controller.disconnect();
    await launcher.close();
  });
  
  test('should fetch slide layouts', async () => {
    const page = controller.getPage();
    
    // 1. 导航到布局功能
    await page.click('text=布局模板');
    
    // 2. 点击获取布局
    await page.click('button:has-text("获取布局模板")');
    
    // 3. 等待布局列表加载
    await page.waitForSelector('[data-testid="layout-list"]');
    
    // 4. 验证布局显示
    const layouts = await page.locator('[data-testid="layout-item"]').count();
    expect(layouts).toBeGreaterThan(0);
  });
  
  test('should create new slide with selected layout', async () => {
    const page = controller.getPage();
    
    // 1. 选择一个布局
    await page.click('[data-testid="layout-item"]:first-child');
    
    // 2. 点击创建幻灯片
    await page.click('button:has-text("创建新幻灯片")');
    
    // 3. 等待成功提示
    await page.waitForSelector('text=成功创建');
    
    // 4. 验证成功消息
    await expect(page.locator('text=成功创建新幻灯片')).toBeVisible();
  });
});
```

---

## 6. CI/CD 集成

### 6.1 GitHub Actions Workflow

```yaml
# .github/workflows/e2e-tests.yml
name: E2E Tests

on:
  # 仅在发布前运行
  push:
    branches: [main, release/*]
  pull_request:
    branches: [main]
  # 手动触发
  workflow_dispatch:

jobs:
  # 常规测试（Linux）
  unit-and-integration:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
      
      - name: Setup Node.js
        uses: actions/setup-node@v4
        with:
          node-version: '20'
          
      - name: Install dependencies
        run: pnpm install
        
      - name: Run Unit Tests
        run: pnpm test:unit
        
      - name: Run Integration Tests
        run: pnpm test:integration
        
      - name: Run Contract Tests
        run: pnpm test:contract
  
  # E2E 测试（Windows Self-hosted）
  e2e-tests:
    runs-on: [self-hosted, windows, office]
    needs: unit-and-integration
    
    steps:
      - uses: actions/checkout@v4
      
      - name: Setup Node.js
        uses: actions/setup-node@v4
        with:
          node-version: '20'
          
      - name: Setup Python
        uses: actions/setup-python@v5
        with:
          python-version: '3.11'
          
      - name: Install Node dependencies
        run: pnpm install
        
      - name: Install Python dependencies
        run: pip install -r requirements.txt
        working-directory: ./server
        
      - name: Generate SSL certificates
        run: npx office-addin-dev-certs install
        
      - name: Start Socket.IO Server
        run: |
          Start-Process -FilePath "python" -ArgumentList "server/main.py" -NoNewWindow
          Start-Sleep -Seconds 5
        shell: pwsh
        
      - name: Run E2E Tests
        run: pnpm test:e2e
        env:
          OFFICE_E2E_DEBUG_PORT: 9222
          
      - name: Upload E2E Report
        uses: actions/upload-artifact@v4
        if: always()
        with:
          name: e2e-report
          path: e2e-report/
          
      - name: Upload Screenshots
        uses: actions/upload-artifact@v4
        if: failure()
        with:
          name: e2e-screenshots
          path: test-results/
```

### 6.2 Package.json Scripts

```json
{
  "scripts": {
    "test:e2e": "playwright test --config=tests/e2e/playwright.config.ts",
    "test:e2e:headed": "playwright test --config=tests/e2e/playwright.config.ts --headed",
    "test:e2e:debug": "playwright test --config=tests/e2e/playwright.config.ts --debug",
    "test:e2e:report": "playwright show-report e2e-report"
  }
}
```

---

## 7. 本地开发调试

### 7.1 环境准备

```bash
# 1. 安装 Office Add-In 开发工具
npm install -g office-addin-dev-certs office-addin-debugging

# 2. 生成开发证书
office-addin-dev-certs install

# 3. 安装 Playwright
pnpm add -D @playwright/test
npx playwright install chromium

# 4. 启动 Add-In 开发服务器
pnpm dev:word
```

### 7.2 手动运行 E2E 测试

```bash
# 1. 启动 Socket.IO 服务器（另一个终端）
cd server && python main.py

# 2. 启动 Word 并加载 Add-In
npx office-addin-debugging start word-editor4ai/manifest.xml

# 3. 运行 E2E 测试
pnpm test:e2e

# 4. 查看测试报告
pnpm test:e2e:report
```

### 7.3 调试技巧

```typescript
// 在测试中添加暂停点
test('debug example', async () => {
  const page = controller.getPage();
  
  // 暂停执行，打开 Playwright Inspector
  await page.pause();
  
  // 截图保存
  await page.screenshot({ path: 'debug-screenshot.png' });
  
  // 打印页面内容
  console.log(await page.content());
});
```

---

## 8. 替代方案：Office Online + Playwright

如果无法配置 Windows Self-hosted Runner，可以考虑使用 Office Online：

### 8.1 限制说明

| 功能 | 桌面版 | Online 版 |
|-----|-------|----------|
| 完整 Office.js API | ✅ | ⚠️ 部分支持 |
| 本地文件操作 | ✅ | ❌ |
| 性能 | 高 | 中 |
| CI/CD 友好 | ❌ | ✅ |

### 8.2 Office Online 测试示例

```typescript
// tests/e2e-online/word-online.e2e.test.ts
import { test, expect } from '@playwright/test';

test.describe('Word Online E2E', () => {
  test('should load add-in in Word Online', async ({ page }) => {
    // 1. 登录 Microsoft 365
    await page.goto('https://www.office.com');
    await page.fill('input[type="email"]', process.env.M365_EMAIL!);
    await page.click('input[type="submit"]');
    await page.fill('input[type="password"]', process.env.M365_PASSWORD!);
    await page.click('input[type="submit"]');
    
    // 2. 打开 Word Online
    await page.click('text=Word');
    await page.click('text=New blank document');
    
    // 3. 加载 Add-In（需要预先上传到 AppSource 或使用 Sideload）
    await page.click('[data-automation-id="ribbon-insert-tab"]');
    await page.click('text=Add-ins');
    await page.click('text=My Add-ins');
    await page.click('text=Office Editor4AI');
    
    // 4. 验证 Add-In 加载
    const taskPane = page.frameLocator('[title="Office Editor4AI"]');
    await expect(taskPane.locator('text=连接')).toBeVisible();
  });
});
```

---

## 9. 最佳实践

### 9.1 测试稳定性

1. **充足的等待时间**: Office 应用启动较慢，使用合理的超时
2. **重试机制**: 配置 `retries: 2` 处理偶发失败
3. **独立测试**: 每个测试应该独立，不依赖其他测试的状态
4. **清理资源**: 使用 `afterAll` 确保关闭 Office 应用

### 9.2 测试数据管理

1. **固定测试文档**: 使用预先准备的测试文档
2. **重置状态**: 每次测试前重置文档到初始状态
3. **避免副作用**: 不要修改共享的测试文档

### 9.3 调试友好

1. **截图**: 失败时自动截图
2. **视频录制**: 保留失败测试的视频
3. **详细日志**: 记录关键操作步骤

---

## 10. 总结

| 方案 | 适用场景 | 推荐度 |
|-----|---------|-------|
| **Windows Self-hosted Runner** | 发布前完整验证 | ⭐⭐⭐⭐⭐ |
| **Office Online + Playwright** | 基础功能验证 | ⭐⭐⭐ |
| **Mock-based Integration** | 日常开发 | ⭐⭐⭐⭐ |

对于 Office Add-In 项目，建议：
1. **日常开发**: 依赖 Unit + Integration + Contract Tests（Linux CI）
2. **发布前**: 在 Windows Self-hosted Runner 上运行 E2E Tests
3. **可选**: 使用 Office Online 进行补充验证
