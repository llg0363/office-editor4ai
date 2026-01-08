/**
 * 文件名: eslint.config.js
 * 作者: JQQ
 * 创建日期: 2025/11/03
 * 最后修改日期: 2025/11/03
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: eslint, eslint-plugin-office-addins, @typescript-eslint/parser, typescript-eslint
 * 描述: ESLint Flat Config 配置，启用 Office Add-ins 与 TypeScript 推荐规则。
 *
 * Filename: eslint.config.js
 * Author: JQQ
 * Created: 2025/11/03
 * Last Modified: 2025/11/03
 * Copyright: 2023 JQQ. All rights reserved.
 * Dependencies: eslint, eslint-plugin-office-addins, @typescript-eslint/parser, typescript-eslint
 * Description: ESLint flat config enabling Office Add-ins and TypeScript recommended rules.
 */

// 说明(中文): 使用 Flat Config（ESLint 9+）。确保安装 eslint@^9、typescript-eslint@^7、@typescript-eslint/parser@^7。
// Note (EN): Using Flat Config (ESLint 9+). Ensure eslint@^9, typescript-eslint@^7, and @typescript-eslint/parser@^7 are installed.

// 必须的依赖（用户指定） | Required imports (as requested)
const officeAddins = require("eslint-plugin-office-addins");
const tsParser = require("@typescript-eslint/parser");
const tsEsLint = require("typescript-eslint");

// 其他最佳实践设置（可选） | Additional best practices (optional)
const commonIgnores = ["dist/", "node_modules/", "**/*.d.ts"];

module.exports = [
  // 忽略目录 | Ignore patterns
  {
    ignores: commonIgnores,
  },

  // TypeScript 与 Office 插件推荐配置（保留顺序）
  // TS and Office plugin recommended configs (keep order)
  ...tsEsLint.configs.recommended,
  ...officeAddins.configs.recommended,

  // 用户要求的基础块 | The required base block from user
  {
    plugins: {
      "office-addins": officeAddins,
    },
    languageOptions: {
      parser: tsParser,
      ecmaVersion: 2022,
      sourceType: "module",
    },
  },

  // 针对 src 的文件匹配与示例规则 | Files matcher and sample rules for src
  {
    files: ["**/src/**/*.{ts,tsx,js}", "*.ts", "*.js"],
    languageOptions: {
      globals: {
        // Browser globals
        console: "readonly",
        document: "readonly",
        window: "readonly",
        navigator: "readonly",
        setTimeout: "readonly",
        setInterval: "readonly",
        clearTimeout: "readonly",
        clearInterval: "readonly",
        alert: "readonly",
        Blob: "readonly",
        URL: "readonly",
        FileReader: "readonly",
        HTMLElement: "readonly",
        HTMLInputElement: "readonly",
        HTMLTextAreaElement: "readonly",
        Image: "readonly",
        File: "readonly",
        NodeJS: "readonly",
        JSX: "readonly",
        // Office API globals
        Office: "readonly",
        Word: "readonly",
        Excel: "readonly",
        PowerPoint: "readonly",
        // Node.js globals (for polyfill/modern)
        process: "readonly",
      },
    },
    rules: {
      // 允许下划线开头的未使用变量 / Allow unused variables starting with underscore
      "@typescript-eslint/no-unused-vars": [
        "error",
        {
          "argsIgnorePattern": "^_",
          "varsIgnorePattern": "^_"
        }
      ],
      // 禁用 any 相关规则 / Disable any related rules
      "@typescript-eslint/no-explicit-any": "error",
      "@typescript-eslint/no-unsafe-argument": "error",
      "@typescript-eslint/no-unsafe-assignment": "error",
      "@typescript-eslint/no-unsafe-call": "error",
      "@typescript-eslint/no-unsafe-member-access": "error",
      "@typescript-eslint/no-unsafe-return": "error",
      // 严格类型检查 / Strict type checking
      "@typescript-eslint/explicit-function-return-type": "error",
      "@typescript-eslint/explicit-module-boundary-types": "error",
      "@typescript-eslint/no-inferrable-types": "off",
      "@typescript-eslint/typedef": ["error", {
        "arrayDestructuring": false,
        "arrowParameter": true,
        "memberVariableDeclaration": true,
        "objectDestructuring": false,
        "parameter": true,
        "propertyDeclaration": true,
        "variableDeclaration": false,
        "variableDeclarationIgnoreFunction": true
      }],
      // 可在此加入项目级规则 | Put project-level rules here
      // "no-console": "warn",
    },
  },

  // 特定文件的规则覆盖 | File-specific rule overrides
  {
    files: ["**/src/shared/socketio-types.ts"],
    rules: {
      // 允许 namespace 用于类型组织（已标记为 deprecated，保留向后兼容）
      "@typescript-eslint/no-namespace": "off",
    },
  },
];
