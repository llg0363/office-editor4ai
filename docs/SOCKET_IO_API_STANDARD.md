# Office Editor4AI - Socket.IO API 标准规范

> **版本**: 2.0.0
> **最后更新**: 2026-01-07
> **状态**: 实现阶段

---

## 目录

1. [概述](#1-概述)
2. [架构设计](#2-架构设计)
3. [事件命名规范](#3-事件命名规范)
4. [核心数据结构](#4-核心数据结构)
5. [事件定义](#5-事件定义)
6. [错误处理](#6-错误处理)
7. [类型定义示例](#7-类型定义示例)

---

## 1. 概述

### 1.1 设计目标

- **统一通信**: Word、PPT、Excel 插件使用统一的 Socket.IO 协议
- **集中控制**: office4ai (Python Server) 主动推送指令到 Add-In 客户端
- **双向实时**: 服务器推送指令 (S→C) + 客户端上报事件 (C→S)
- **类型安全**: Python Pydantic + TypeScript 类型定义同步
- **精简高效**: 27 个核心事件覆盖 80% 使用场景

### 1.2 通信模型

```
AI Agent (A2C-Agent Client)
       ↓ A2C-SMCP Protocol
office4ai (Python Server)
       ↓ Socket.IO
Office Add-In Clients (TypeScript)
  - Word Add-In (36 tools)
  - PPT Add-In (28 tools)
  - Excel Add-In (framework)
```

**通信特点**:
- **Server-First**: 服务器主动推送指令 → Add-In 执行 → 返回结果
- **Event Push**: Add-In 主动推送状态变化到服务器
- **双向 ACK**: 服务器指令需要响应，客户端事件不需要

---

## 2. 架构设计

### 2.1 命名空间

```typescript
/word    // Word 插件专用
/ppt     // PowerPoint 插件专用
/excel   // Excel 插件专用
/common  // 通用事件（可选）
```

### 2.2 连接与认证流程

```typescript
// 1. Add-In 客户端连接
const socket = io('http://server:3000/word', {
  auth: { token: 'xxx' },
  reconnection: true
});

// 2. 发送握手
socket.emit('auth:handshake', {
  clientId: 'word-client-001',
  documentUri: 'file:///path/to.docx'
});

// 3. 服务器确认
socket.on('auth:confirmed', (session) => {
  console.log('Session:', session.sessionId);
});

// 4. 准备接收指令
```

**认证策略**: MVP 使用 Token 认证，后续升级为 JWT

### 2.3 通信模式

**S→C (Server to Client)**: 服务器推送指令，等待 ACK
```typescript
const response = await socket.emitWithAck('word:get:selectedContent', {
  requestId: uuid(),
  documentUri: 'file:///path/to.docx',
  options: { includeText: true }
});
```

**C→S (Client to Server)**: 客户端上报事件，fire-and-forget
```typescript
socket.emit('word:event:selectionChanged', {
  eventType: 'selectionChanged',
  clientId: 'word-client-001',
  documentUri: 'file:///path/to.docx',
  data: { text: 'selected content', length: 100 },
  timestamp: Date.now()
});
```

---

## 3. 事件命名规范

### 3.1 命名模式

**格式**: `<platform>:<action>[:<resource>]`

**示例**:
```
✅ 正确:
word:get:selectedContent
word:insert:text
ppt:delete:slide
excel:set:cellValue

❌ 错误:
getWordSelection
wordTextInsert
WORD_INSERT_TEXT
```

### 3.2 动词分类

- **查询类**: get, list, count, check
- **操作类**: insert, update, delete, replace
- **导出类**: export, save
- **事件类**: changed, created, deleted, error

### 3.3 响应事件命名

**格式**: `<request-event>:response`

**示例**:
```
word:get:selectedContent → word:get:selectedContent:response
word:insert:text → word:insert:text:response
```

---

## 4. 核心数据结构

### 4.1 基础结构 (Python Pydantic)

```python
# office4ai/dtos/socketio/common.py
from pydantic import BaseModel
from typing import Any, Optional

class BaseRequest(BaseModel):
    """S→C 请求基础结构"""
    requestId: str
    documentUri: str
    timestamp: Optional[int] = None

class BaseResponse(BaseModel):
    """C→S 响应基础结构"""
    requestId: str
    success: bool
    data: Optional[dict[str, Any]] = None
    error: Optional['ErrorResponse'] = None
    timestamp: int
    duration: Optional[int] = None  # ms

class ErrorResponse(BaseModel):
    """错误信息"""
    code: str
    message: str
    details: Optional[dict[str, Any]] = None

# 错误码
class ErrorCode:
    # 通用错误 (1xxx)
    UNKNOWN_ERROR = "1000"
    INVALID_REQUEST = "1001"
    TIMEOUT = "1002"

    # 认证错误 (2xxx)
    UNAUTHORIZED = "2000"
    TOKEN_EXPIRED = "2001"
    TOKEN_INVALID = "2002"

    # Office API 错误 (3xxx)
    OFFICE_API_ERROR = "3000"
    DOCUMENT_NOT_FOUND = "3001"
    SELECTION_EMPTY = "3002"
    DOCUMENT_READ_ONLY = "3003"
    OPERATION_NOT_SUPPORTED = "3004"
    RESOURCE_LOCKED = "3005"

    # 验证错误 (4xxx)
    VALIDATION_ERROR = "4000"
    MISSING_PARAM = "4001"
    INVALID_PARAM_VALUE = "4002"
    INVALID_PARAM_TYPE = "4003"
```

### 4.2 基础结构 (TypeScript)

```typescript
// src/shared/socketio-types.ts
export interface BaseRequest {
    requestId: string;
    documentUri: string;
    timestamp?: number;
}

export interface BaseResponse<T = unknown> {
    requestId: string;
    success: boolean;
    data?: T;
    error?: ErrorResponse;
    timestamp: number;
    duration?: number;
}

export interface ErrorResponse {
    code: string;
    message: string;
    details?: unknown;
}
```

---

## 5. 事件定义

### 5.1 Word 事件（13 个）

#### 内容获取类（4 个）

**word:get:selectedContent** - 获取选中内容
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  options?: {
    includeText?: boolean;
    includeImages?: boolean;
    includeTables?: boolean;
    maxTextLength?: number;
  }
}

// Response
{
  requestId: string;
  success: boolean;
  data?: {
    text: string;
    elements: AnyContentElement[];
    metadata?: {
      isEmpty: boolean;
      characterCount: number;
    };
  }
}
```

**word:get:visibleContent** - 获取可见内容
```typescript
// 结构同 word:get:selectedContent
```

**word:get:documentStructure** - 获取文档结构
```typescript
// Response
{
  data?: {
    paragraphCount: number;
    tableCount: number;
    imageCount: number;
    sectionCount: number;
  }
}
```

**word:get:documentStats** - 获取统计信息
```typescript
// Response
{
  data?: {
    wordCount: number;
    characterCount: number;
    paragraphCount: number;
  }
}
```

#### 文本操作类（4 个）

**word:insert:text** - 插入文本
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  text: string;
  location?: "Cursor" | "Start" | "End";
  format?: {
    bold?: boolean;
    italic?: boolean;
    fontSize?: number;
    fontName?: string;
    color?: string;
  }
}

// Response
{
  data?: {
    inserted: boolean;
    position: number;
  }
}
```

**word:replace:selection** - 替换选中内容
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  content: {
    text?: string;
    images?: ImageData[];
    format?: TextFormat;
  }
}

// Response
{
  data?: {
    replaced: boolean;
    characterCount: number;
  }
}
```

**word:replace:text** - 查找替换文本
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  searchText: string;
  replaceText: string;
  options?: {
    matchCase?: boolean;
    matchWholeWord?: boolean;
    replaceAll?: boolean;
  }
}

// Response
{
  data?: {
    replaceCount: number;
  }
}
```

**word:append:text** - 追加文本
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  text: string;
  location?: "Start" | "End";
  format?: TextFormat;
}
```

#### 多模态操作类（3 个）

**word:insert:image** - 插入图片
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  image: {
    base64: string;
    width?: number;
    height?: number;
    altText?: string;
  };
  location?: InsertLocation;
}

// Response
{
  data?: {
    inserted: boolean;
    imageId: string;
  }
}
```

**word:insert:table** - 插入表格
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  options: {
    rows: number;
    columns: number;
    data?: string[][];
    style?: string;
  }
}

// Response
{
  data?: {
    tableId: string;
    rowCount: number;
    columnCount: number;
  }
}
```

**word:insert:equation** - 插入公式
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  latex: string;
  options?: {
    inline?: boolean;
  }
}

// Response
{
  data?: {
    equationId: string;
  }
}
```

#### 高级功能类（2 个）

**word:insert:toc** - 插入目录
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  options?: {
    maxLevel?: number;
    styles?: string[];
  }
}
```

**word:export:content** - 导出内容
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  format: "text" | "html" | "markdown";
  options?: {
    includeImages?: boolean;
    includeTables?: boolean;
  }
}

// Response
{
  data?: {
    content: string;
    format: string;
  }
}
```

### 5.2 PowerPoint 事件（10 个）

#### 内容获取类（3 个）

**ppt:get:currentSlideElements** - 获取当前页元素
```typescript
// Response
{
  data?: {
    slideIndex: number;
    elements: SlideElement[];
  }
}
```

**ppt:get:slideElements** - 获取指定页元素
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  slideIndex: number;
  options?: {
    includeText?: boolean;
    includeImages?: boolean;
    includeShapes?: boolean;
  }
}

// Response
{
  data?: {
    slideIndex: number;
    elements: SlideElement[];
  }
}
```

**ppt:get:slideScreenshot** - 获取幻灯片截图
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  slideIndex: number;
  options?: {
    format?: "png" | "jpeg";
    quality?: number;
  }
}

// Response
{
  data?: {
    base64: string;
    format: string;
  }
}
```

#### 内容插入类（4 个）

**ppt:insert:text** - 插入文本
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  text: string;
  options?: {
    slideIndex?: number;
    left?: number;
    top?: number;
    width?: number;
    height?: number;
    fontSize?: number;
    color?: string;
  }
}

// Response
{
  data?: {
    elementId: string;
    slideIndex: number;
  }
}
```

**ppt:insert:image** - 插入图片
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  image: { base64: string };
  options?: {
    slideIndex?: number;
    left?: number;
    top?: number;
    width?: number;
    height?: number;
  }
}
```

**ppt:insert:table** - 插入表格
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  options: {
    rows: number;
    columns: number;
    slideIndex?: number;
    data?: string[][];
  }
}
```

**ppt:insert:shape** - 插入形状
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  shapeType: ShapeType;
  options?: {
    slideIndex?: number;
    left?: number;
    top?: number;
    width?: number;
    height?: number;
    fillColor?: string;
  }
}
```

#### 幻灯片管理类（2 个）

**ppt:delete:slide** - 删除幻灯片
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  slideIndex: number;
}
```

**ppt:move:slide** - 移动幻灯片
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  fromIndex: number;
  toIndex: number;
}
```

#### 更新操作类（1 个）

**ppt:update:textBox** - 更新文本框
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  elementId: string;
  updates: {
    text?: string;
    fontSize?: number;
    color?: string;
  }
}
```

### 5.3 Excel 事件（4 个）

**excel:get:selectedRange** - 获取选中范围
```typescript
// Response
{
  data?: {
    address: string;
    values: any[][];
    rowCount: number;
    columnCount: number;
  }
}
```

**excel:set:cellValue** - 设置单元格值
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  address: string;
  value: any;
}
```

**excel:insert:table** - 插入表格
```typescript
// Request
{
  requestId: string;
  documentUri: string;
  options: {
    rows: number;
    columns: number;
    data?: any[][];
  }
}
```

**excel:get:usedRange** - 获取已使用范围
```typescript
// Response
{
  data?: {
    address: string;
    rowCount: number;
    columnCount: number;
  }
}
```

### 5.4 客户端上报事件（C→S）

**common:event:connectionStatus** - 连接状态
```typescript
{
  eventType: "connectionStatus";
  clientId: string;
  documentUri: string;
  status: "connected" | "disconnected" | "reconnecting";
  timestamp: number;
}
```

**word:event:selectionChanged** - Word 选中变化
```typescript
{
  eventType: "selectionChanged";
  clientId: string;
  documentUri: string;
  data: {
    text: string;
    length: number;
  };
  timestamp: number;
}
```

**ppt:event:slideChanged** - PPT 幻灯片切换
```typescript
{
  eventType: "slideChanged";
  clientId: string;
  documentUri: string;
  data: {
    fromIndex: number;
    toIndex: number;
  };
  timestamp: number;
}
```

**excel:event:selectionChanged** - Excel 选中变化
```typescript
{
  eventType: "selectionChanged";
  clientId: string;
  documentUri: string;
  data: {
    address: string;
    value: any;
  };
  timestamp: number;
}
```

---

## 6. 错误处理

### 6.1 错误响应格式

所有事件响应统一使用以下错误格式：

```typescript
{
  requestId: string;
  success: false;
  error: {
    code: string;        // 错误码
    message: string;     // 错误消息
    details?: unknown;   // 详细信息
  };
  timestamp: number;
}
```

### 6.2 错误处理最佳实践

**服务器端**:
```python
try:
    response = await socket.emitWithAck('word:insert:text', request)
    if not response.success:
        logger.error(f"Error: {response.error.code} - {response.error.message}")
except TimeoutError:
    logger.error("Client timeout")
```

**客户端**:
```typescript
socket.on('word:insert:text', async (request, callback) => {
  try {
    const result = await wordTools.insertText(request.text);
    callback({
      requestId: request.requestId,
      success: true,
      data: result,
      timestamp: Date.now()
    });
  } catch (error) {
    callback({
      requestId: request.requestId,
      success: false,
      error: {
        code: error.code || '3000',
        message: error.message
      },
      timestamp: Date.now()
    });
  }
});
```

---

## 7. 类型定义示例

### 7.1 Word 事件类型（Python）

```python
# office4ai/dtos/socketio/word.py
from pydantic import BaseModel
from typing import Optional, Literal
from .common import BaseRequest

class WordGetSelectedContentRequest(BaseRequest):
    options: Optional['GetContentOptions'] = None

class GetContentOptions(BaseModel):
    includeText: bool = True
    includeImages: bool = True
    includeTables: bool = True
    maxTextLength: Optional[int] = None

class WordInsertTextRequest(BaseRequest):
    text: str
    location: Literal["Cursor", "Start", "End"] = "Cursor"
    format: Optional['TextFormat'] = None

class TextFormat(BaseModel):
    bold: Optional[bool] = None
    italic: Optional[bool] = None
    fontSize: Optional[int] = None
    fontName: Optional[str] = None
    color: Optional[str] = None
```

### 7.2 Word 事件类型（TypeScript）

```typescript
// src/shared/socketio-types.ts
export namespace WordEvents {
  export interface GetSelectedContentRequest extends BaseRequest {
    options?: GetContentOptions;
  }

  export interface GetSelectedContentResponse extends BaseResponse<ContentInfo> {}

  export interface InsertTextRequest extends BaseRequest {
    text: string;
    location?: "Cursor" | "Start" | "End";
    format?: TextFormat;
  }

  export interface InsertTextResponse extends BaseResponse<{
    inserted: boolean;
    position: number;
  }> {}
}

export interface GetContentOptions {
  includeText?: boolean;
  includeImages?: boolean;
  includeTables?: boolean;
  maxTextLength?: number;
}

export interface TextFormat {
  bold?: boolean;
  italic?: boolean;
  fontSize?: number;
  fontName?: string;
  color?: string;
}
```

### 7.3 客户端事件类型（TypeScript）

```typescript
// src/shared/socketio-types.ts
export namespace ClientEvents {
  export interface ConnectionStatusEvent {
    eventType: "connectionStatus";
    clientId: string;
    documentUri: string;
    status: "connected" | "disconnected" | "reconnecting";
    timestamp: number;
  }

  export interface SelectionChangedEvent {
    eventType: "selectionChanged";
    clientId: string;
    documentUri: string;
    data: {
      text: string;
      length: number;
    };
    timestamp: number;
  }
}
```

---

## 事件速查表

### Word 事件

| 事件 | 方向 | 说明 |
|------|------|------|
| `word:get:selectedContent` | S→C | 获取选中内容 |
| `word:get:visibleContent` | S→C | 获取可见内容 |
| `word:get:documentStructure` | S→C | 获取文档结构 |
| `word:get:documentStats` | S→C | 获取统计信息 |
| `word:insert:text` | S→C | 插入文本 |
| `word:replace:selection` | S→C | 替换选中内容 |
| `word:replace:text` | S→C | 查找替换文本 |
| `word:append:text` | S→C | 追加文本 |
| `word:insert:image` | S→C | 插入图片 |
| `word:insert:table` | S→C | 插入表格 |
| `word:insert:equation` | S→C | 插入公式 |
| `word:insert:toc` | S→C | 插入目录 |
| `word:export:content` | S→C | 导出内容 |
| `word:event:selectionChanged` | C→S | 选中变化事件 |

### PowerPoint 事件

| 事件 | 方向 | 说明 |
|------|------|------|
| `ppt:get:currentSlideElements` | S→C | 获取当前页元素 |
| `ppt:get:slideElements` | S→C | 获取指定页元素 |
| `ppt:get:slideScreenshot` | S→C | 获取幻灯片截图 |
| `ppt:insert:text` | S→C | 插入文本 |
| `ppt:insert:image` | S→C | 插入图片 |
| `ppt:insert:table` | S→C | 插入表格 |
| `ppt:insert:shape` | S→C | 插入形状 |
| `ppt:delete:slide` | S→C | 删除幻灯片 |
| `ppt:move:slide` | S→C | 移动幻灯片 |
| `ppt:update:textBox` | S→C | 更新文本框 |
| `ppt:event:slideChanged` | C→S | 幻灯片切换事件 |

### Excel 事件

| 事件 | 方向 | 说明 |
|------|------|------|
| `excel:get:selectedRange` | S→C | 获取选中范围 |
| `excel:set:cellValue` | S→C | 设置单元格值 |
| `excel:insert:table` | S→C | 插入表格 |
| `excel:get:usedRange` | S→C | 获取已使用范围 |
| `excel:event:selectionChanged` | C→S | 选中变化事件 |

---

**文档维护**: 本文档应随着项目进展持续更新，保持与实际实现的一致性。

**变更记录**:
- v2.0.0 (2026-01-04): 重构为精简版，从 1689 行精简到 ~500 行，保留核心 27 个事件
- v1.0.0 (2025-01-02): 初始版本
