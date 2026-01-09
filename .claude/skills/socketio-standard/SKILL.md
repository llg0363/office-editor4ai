---
name: socketio-standard
description: 管理 Socket.IO API 标准在 Confluence 上的文档维护
usage: |-
  对我说："帮我在 Confluence 上创建 Socket.IO 事件文档"
  或者："更新 Socket.IO API 标准文档"
  或者说："添加新事件的 Confluence 页面"
---

# Socket.IO API 标准文档维护指南

## 概述

本 Skill 用于维护 Office4AI 项目的 Socket.IO API 标准文档，文档托管在 Confluence 空间 `OFFICE4AI-Workspace-Socket.IO`。

## Confluence 空间信息

- **空间**: OFFICE4AI-Workspace-Socket.IO
- **URL**: https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI
- **Cloud ID**: https://turingfocus.atlassian.net

## 页面结构

```
Socket.IO API 标准 (首页)
├── 01-基础规范
│   ├── 事件命名规范
│   ├── 数据结构定义
│   ├── 错误码参考
│   └── 错误处理最佳实践
├── 02-Word 事件
│   ├── Word 事件索引
│   └── (各事件页面)
├── 03-PowerPoint 事件
├── 04-Excel 事件
├── 05-客户端上报事件
└── 变更日志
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

完整错误码参考 [错误码参考页面](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/29786113)。

| 类别 | 范围 |
|------|------|
| 通用错误 | 1xxx |
| 认证错误 | 2xxx |
| Office API 错误 | 3xxx |
| 验证错误 | 4xxx |

## 版本管理

- 遵循语义化版本 (SemVer)
- Breaking Change 需要升级 major 版本
- 所有变更记录在 [变更日志](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/CHANGELOG) 页面

## 维护流程

1. **新增事件**：
   - 按照事件页面模板创建新页面
   - 添加到对应平台的事件索引
   - 更新首页的快速导航（如需要）

2. **更新事件**：
   - 直接编辑事件页面
   - 记录变更原因

3. **审核要点**：
   - 命名一致性
   - 结构一致性（继承 BaseRequest/BaseResponse）
   - 错误处理完整性

## 如何阅读文档

### 快速查找路径

**场景 1: 查找某个事件的定义**
1. 进入对应平台的事件索引页：
   - [Word 事件索引](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/29851649)
   - [PPT 事件索引](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/PPT事件索引)
   - [Excel 事件索引](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/Excel事件索引)
2. 在索引表格中找到事件
3. 点击链接进入详细定义页面

**场景 2: 查找错误码**
- 直接访问 [错误码参考](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/29786113)
- 使用 Ctrl+F 搜索错误码或描述

**场景 3: 快速上手/了解概况**
1. 访问 [首页](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/overview)
2. 阅读"核心概念（5 分钟了解）"部分
3. 根据需要查看基础规范

**场景 4: 处理错误**
1. 查看 [错误处理最佳实践](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/29818881)
2. 参考 [错误码参考](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/29786113)
3. 查看具体事件页面的"可能的错误"部分

### 文档导航结构

```
首次访问？
  ↓
首页 (5分钟了解核心概念)
  ↓
需要知道什么？
  ├─ 事件怎么命名？ → 事件命名规范
  ├─ 数据结构是什么？ → 数据结构定义
  ├─ 遇到错误怎么办？ → 错误码参考 + 错误处理最佳实践
  └─ 使用某个事件？ → 平台索引 → 事件详情页
```

### 阅读技巧

1. **利用 Confluence 搜索**
   - 使用事件名称搜索（如 `word:insert:text`）
   - 使用标签过滤（如 `word` + `insert`）

2. **使用标签筛选**
   - 按平台筛选: `word`, `ppt`, `excel`
   - 按操作筛选: `get`, `insert`, `update`, `delete`
   - 按状态筛选: `stable`, `deprecated`

3. **收藏常用页面**
   - 首页
   - 对应平台的事件索引
   - 错误码参考

### 常见问题快速索引

| 问题 | 查看 |
|------|------|
| 事件怎么命名？ | [事件命名规范](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/29622539) |
| 请求/响应结构是什么？ | [数据结构定义](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/29491202) |
| 错误码 3002 是什么？ | [错误码参考](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/29786113) |
| 如何处理错误？ | [错误处理最佳实践](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/29818881) |
| Word 有哪些事件？ | [Word 事件索引](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/29851649) |
| word:insert:text 怎么用？ | [word:insert:text 事件页](https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI/pages/29753356) |

## 相关文档

- [方案文档](../../docs/CONFLUENCE_STANDARD_PLAN.md)
- [原 API 标准](../../docs/SOCKET_IO_API_STANDARD.md) (待删除)
