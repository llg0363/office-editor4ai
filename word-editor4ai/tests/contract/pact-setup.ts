/**
 * 文件名: pact-setup.ts
 * 作者: JQQ
 * 创建日期: 2025/1/9
 * 最后修改日期: 2025/1/9
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: @pact-foundation/pact
 * 描述: Pact Contract Testing 配置文件 | Pact Contract Testing configuration file
 */

import { PactV4, MatchersV3 } from '@pact-foundation/pact';
import path from 'path';

/**
 * Word Add-In Pact 实例
 * Word Add-In Pact instance
 */
export const wordPact = new PactV4({
  consumer: 'WordAddIn',
  provider: 'Office4AIServer',
  dir: path.resolve(__dirname, 'pacts'),
  logLevel: 'warn',
});

/**
 * 通用匹配器
 * Common matchers
 */
export const matchers = {
  // 请求ID匹配器 | Request ID matcher
  requestId: MatchersV3.uuid(),
  
  // 文档URI匹配器 | Document URI matcher
  documentUri: MatchersV3.regex(/^file:\/\/\/.*\.docx$/, 'file:///test.docx'),
  
  // 时间戳匹配器 | Timestamp matcher
  timestamp: MatchersV3.integer(),
  
  // 持续时间匹配器 | Duration matcher
  duration: MatchersV3.integer(),
};

/**
 * 错误码常量
 * Error code constants
 */
export const ErrorCodeMatchers = {
  SELECTION_EMPTY: '3002',
  OFFICE_API_ERROR: '3000',
  VALIDATION_ERROR: '4000',
};
