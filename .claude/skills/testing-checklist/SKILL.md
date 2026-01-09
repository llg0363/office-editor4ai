---
name: testing-checklist
description: 开发新功能时的测试清单，确保不遗漏任何测试层级
usage: |-
  开发新功能时参考此清单，确保完成所有必要测试。
  如需详细代码示例，请参阅 TESTING_STANDARD.md
---

# 测试行动清单 / Testing Checklist

## 测试分层

```
┌─────────────────────────────────────────┐
│         Contract Tests                  │
│    AddIn ↔ Python 服务端协议兼容性         │
├─────────────────────────────────────────┤
│        Integration Tests                │
│   Handler + Office Tools 集成测试        │
├─────────────────────────────────────────┤
│           Unit Tests                    │
│  Handlers / Schemas / Tools / Components │
└─────────────────────────────────────────┘
```

> ⚠️ E2E 测试环境暂未搭建，当前不做 E2E 测试

---

## 新功能测试清单

### 1. Schema 层
- [ ] 有效数据解析
- [ ] 必填字段缺失
- [ ] 类型错误
- [ ] 枚举值验证
- [ ] 默认值验证

### 2. Handler 层
- [ ] 正常请求处理
- [ ] 请求验证失败
- [ ] Office API 错误映射
- [ ] 业务错误处理

### 3. Office Tools 层
- [ ] 正常执行
- [ ] 参数验证
- [ ] 错误处理

### 4. UI 组件层（如适用）
- [ ] 渲染测试
- [ ] 用户交互
- [ ] 加载/错误状态

### 5. 集成测试
- [ ] Handler + Tools 完整流程
- [ ] UI + Handler 完整流程（如适用）

### 6. Contract 测试
- [ ] 成功响应契约
- [ ] 错误响应契约

---

## 错误码覆盖

确保以下错误码有对应测试：

| 错误码 | 场景 |
|-------|------|
| 1001 | 请求格式错误 |
| 3000 | Office API 调用失败 |
| 3002 | 选区为空 |
| 4000 | 参数验证失败 |

---

## 运行命令

```bash
# 运行所有测试 / Run all tests
pnpm test

# 运行特定模块 / Run specific module
pnpm test:word
pnpm test:ppt
pnpm test:excel

# 生成覆盖率 / Generate coverage
pnpm test:coverage
```

---

## 参考文档

如需详细代码示例和完整规范，请参阅：
- `TESTING_STANDARD.md` - 完整测试规范与代码示例
- [Vitest 文档](https://vitest.dev/)
- [Testing Library 文档](https://testing-library.com/)
