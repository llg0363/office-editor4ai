---
name: socketio-standard
description: 查阅和维护 Socket.IO API 标准协议文档（OASP）
usage: |-
  对我说："查看 Socket.IO 事件协议"
  或者："OASP 协议中 word:get:styles 的定义是什么"
  或者说："帮我理解协议规范"
---

# Socket.IO API 标准文档指南（OASP）

## 概述

本 Skill 用于查阅和理解 Office4AI 项目的 Socket.IO API 标准协议（OASP - Office AI Service Protocol）。

## OASP 协议文档

- **文档首页**: https://doc.turingfocus.cn/oasp/latest/
- **协议规范**: https://doc.turingfocus.cn/oasp/latest/specification/
- **Word 事件**: https://doc.turingfocus.cn/oasp/latest/specification/events-word/
- **错误码参考**: https://doc.turingfocus.cn/oasp/latest/specification/error-codes/

## 文档结构

```
OASP 协议文档
├── 规范概述 (specification/)
├── 事件规范 (events/)
│   ├── 事件命名规范
│   └── 数据结构定义
├── Word 事件 (events-word/)
│   └── 各事件详细定义
├── PowerPoint 事件 (events-ppt/)
├── Excel 事件 (events-excel/)
└── 错误码参考 (error-codes/)
```

## 事件页面模板

创建新事件页面时使用以下模板：

### 模板内容

```markdown
# <事件名称>

> **状态**: Stable | **方向**: S→C | **命名空间**: /word

## 概述
一句话说明这个事件的作用

## 请求结构

### TypeScript
```typescript
interface EventRequest extends BaseRequest {
  // 字段定义
}
```

### Python
```python
class EventRequest(BaseRequest):
    # 字段定义
```

## 响应结构

### TypeScript
```typescript
interface EventResponse extends BaseResponse<{
  // 数据字段
}> {}
```

### Python
```python
class EventResponse(BaseResponse):
    data: Optional[ResultType] = None
```

## 可能的错误

| 错误码 | 说明 |
|--------|------|
| `3001` | DOCUMENT_NOT_FOUND - 文档未找到 |

## 注意事项

- 重要说明点
- 边界条件
- 特殊行为
- 抽象入参与返回时，需要考虑面向人类工程师的易用性，很多时候不能原样把API能力完全照搬暴露，因为参数过多，人们理解起来复杂，因此要考虑实用，易用性来进行设计。

## 标签

`<platform>` `<action>` `<resource>` `stable`
```

### 填写指南

| 部分 | 说明 |
|------|------|
| 状态 | `Stable`, `Deprecated`, `Experimental` |
| 方向 | `S→C` (服务器到客户端) 或 `C→S` (客户端到服务器) |
| 命名空间 | `/word`, `/ppt`, `/excel` |
| 标签 | 平台 + 操作类型 + 资源 + 状态 |

## 命名规范

### 事件命名

格式：`<platform>:<action>[:<resource>]`

示例：
- `word:get:selectedContent` ✅
- `ppt:insert:image` ✅
- `excel:set:cellValue` ✅

### 动词分类

- **查询类**: `get`, `list`, `count`, `check`
- **操作类**: `insert`, `update`, `delete`, `replace`
- **导出类**: `export`, `save`
- **事件类**: `changed`, `created`, `deleted`, `error`

## 标签体系

| 类型 | 标签示例 |
|------|----------|
| 平台 | `word`, `ppt`, `excel`, `common` |
| 操作 | `get`, `insert`, `update`, `delete`, `export` |
| 状态 | `stable`, `deprecated`, `experimental` |

## 错误码

完整错误码参考 [错误码参考](https://doc.turingfocus.cn/oasp/latest/specification/error-codes/)。

| 类别 | 范围 |
|------|------|
| 通用错误 | 1xxx |
| 认证错误 | 2xxx |
| Office API 错误 | 3xxx |
| 验证错误 | 4xxx |

## 版本管理

- 遵循语义化版本 (SemVer)
- Breaking Change 需要升级 major 版本

## 协议维护流程

1. **新增事件**：
   - 联系协议维护者在 OASP 文档中添加事件定义
   - Add-In 实现对应功能

2. **更新事件**：
   - 提出修改建议
   - 协议维护者评审后更新文档

3. **审核要点**：
   - 命名一致性
   - 结构一致性（继承 BaseRequest/BaseResponse）
   - 错误处理完整性

## 如何阅读文档

### 快速查找路径

**场景 1: 查找某个事件的定义**
1. 进入对应平台的事件页面：
   - [Word 事件](https://doc.turingfocus.cn/oasp/latest/specification/events-word/)
   - [PPT 事件](https://doc.turingfocus.cn/oasp/latest/specification/events-ppt/)
   - [Excel 事件](https://doc.turingfocus.cn/oasp/latest/specification/events-excel/)
2. 使用页面内搜索或目录导航找到事件
3. 查看详细定义

**场景 2: 查找错误码**
- 直接访问 [错误码参考](https://doc.turingfocus.cn/oasp/latest/specification/error-codes/)
- 使用 Ctrl+F 搜索错误码或描述

**场景 3: 快速上手/了解概况**
1. 访问 [OASP 首页](https://doc.turingfocus.cn/oasp/latest/)
2. 阅读规范概述
3. 根据需要查看具体事件定义

**场景 4: 处理错误**
1. 参考 [错误码参考](https://doc.turingfocus.cn/oasp/latest/specification/error-codes/)
2. 查看具体事件页面的"可能的错误"部分

### 文档导航结构

```
首次访问？
  ↓
OASP 首页 (了解核心概念)
  ↓
需要知道什么？
  ├─ 事件怎么命名？ → 事件规范
  ├─ 数据结构是什么？ → 事件规范 - 数据结构
  ├─ 遇到错误怎么办？ → 错误码参考
  └─ 使用某个事件？ → 平台事件页面 → 事件详情
```

### 阅读技巧

1. **使用页面搜索**
   - 使用 Ctrl+F 搜索事件名称（如 `word:insert:text`）
   - 使用页面目录快速导航

2. **按平台查找**
   - Word 事件: `events-word/`
   - PPT 事件: `events-ppt/`
   - Excel 事件: `events-excel/`

### 常见问题快速索引

| 问题 | 查看 |
|------|------|
| 事件怎么命名？ | [事件规范](https://doc.turingfocus.cn/oasp/latest/specification/events/) |
| 请求/响应结构是什么？ | [事件规范](https://doc.turingfocus.cn/oasp/latest/specification/events/) |
| 错误码是什么意思？ | [错误码参考](https://doc.turingfocus.cn/oasp/latest/specification/error-codes/) |
| Word 有哪些事件？ | [Word 事件](https://doc.turingfocus.cn/oasp/latest/specification/events-word/) |
| word:get:styles 怎么用？ | [word:get:styles](https://doc.turingfocus.cn/oasp/latest/specification/events-word/#wordgetstyles) |

## 相关文档

- [本地 API 标准参考](../../docs/SOCKET_IO_API_STANDARD.md)
