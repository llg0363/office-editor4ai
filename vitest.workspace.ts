/**
 * 文件名: vitest.workspace.ts
 * 作者: JQQ
 * 创建日期: 2025/12/1
 * 最后修改日期: 2025/12/1
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: vitest
 * 描述: Vitest Workspace 配置文件，用于 monorepo 中的测试识别 | Vitest Workspace configuration for monorepo test recognition
 *
 * 注意：此文件仅用于 IDE 识别 monorepo 结构，实际测试执行使用 pnpm -r test:run 顺序执行
 * 原因：Vitest workspace 统一调度会导致不同子项目的 global.Office/Word/PowerPoint 互相污染
 */

import { defineConfig } from 'vitest/config'

export default defineConfig({
  test: {
    projects: [
      './excel-editor4ai/vitest.config.ts',
      './ppt-editor4ai/vitest.config.ts',
      './word-editor4ai/vitest.config.ts',
    ],
  },
})
