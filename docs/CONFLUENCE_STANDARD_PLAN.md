# Socket.IO API 标准 - Confluence 组织方案

> **创建日期**: 2026-01-07
> **最后审核**: 2026-01-07
> **状态**: 实施中（30% 完整性）
> **Confluence 空间**: OFFICE4AI-Workspace-Socket.IO
> **源文档**: docs/SOCKET_IO_API_STANDARD.md (985行)

---

## 一、方案概述

将现有的 `docs/SOCKET_IO_API_STANDARD.md` 迁移到 Confluence，采用**层级分页**结构，建立公司内部标准，约束跨语言（TypeScript/Python）跨项目（Word/PPT/Excel）的开发者按统一规范实现 Socket.IO 通信。

**核心目标**：
- 文档是「唯一来源」，代码实现跟随文档
- 严格向后兼容，遵循语义化版本
- 阅读理解型，多维度查询事件

---

## 二、Confluence 页面结构

```
OFFICE4AI-Workspace-Socket.IO (空间)
│
├── 📄 Socket.IO API 标准 (首页 - 概览)
│   ├── 版本信息
│   ├── 快速导航
│   ├── 核心概念（5 分钟了解）
│   ├── 基础规范导航
│   └── 最近变更
│
├── 📁 01-基础规范
│   ├── 📄 事件命名规范
│   ├── 📄 数据结构定义
│   ├── 📄 错误码参考
│   └── 📄 错误处理最佳实践
│
├── 📁 02-Word 事件 (13 个)
│   ├── 📄 Word 事件索引 (精简表格)
│   ├── 📄 内容获取类 (4 个)
│   ├── 📄 文本操作类 (4 个)
│   ├── 📄 多模态操作类 (3 个)
│   └── 📄 高级功能类 (2 个)
│
├── 📁 03-PowerPoint 事件 (10 个)
│   ├── 📄 PPT 事件索引 (精简表格)
│   └── 📄 按操作分类的事件页面
│
├── 📁 04-Excel 事件 (4 个)
│   ├── 📄 Excel 事件索引 (精简表格)
│   └── 📄 事件页面
│
├── 📁 05-客户端上报事件 (4 个)
│   ├── 📄 客户端事件索引
│   └── 📄 事件页面
│
└── 📄 变更日志 (Changelog)
```

---

## 三、标准模板

### 3.1 事件页面模板

每个事件（如 `word:insert:text`）使用统一模板：

```markdown
# <事件名称>

> **状态**: Stable | **方向**: S→C | **命名空间**: /word

## 概述
一句话说明

## 请求结构
### TypeScript
### Python

## 响应结构
### TypeScript
### Python

## 可能的错误
| 错误码 | 说明 |

## 注意事项
- 要点列表

## 标签
`word` `insert` `stable`
```

### 3.2 事件索引表格（精简）

| 事件 | 方向 | 说明 | 链接 |
|------|------|------|------|
| `word:get:selectedContent` | S→C | 获取选中内容 | 查看 |

---

## 四、标签体系

| 标签类型 | 标签示例 | 用途 |
|----------|----------|------|
| 平台 | `word`, `ppt`, `excel`, `common` | 按平台分类 |
| 操作 | `get`, `insert`, `update`, `delete`, `export` | 按操作分类 |
| 状态 | `stable`, `deprecated`, `experimental` | 按状态分类 |

---

## 五、版本管理

- **严格语义化版本**：遵循 Semantic Versioning (SemVer)
- **Breaking Change**：升级 major 版本，首页显著提示
- **变更记录**：集中式 Changelog 页面

---

## 六、维护流程

| 活动 | 方式 |
|------|------|
| 变更通知 | Confluence 订阅机制 |
| 审核流程 | 维护者负责制 |
| 评审要点 | 命名一致性、结构一致性、错误处理完整性 |
| 扩展机制 | 预留命名空间（考虑 WPS 等） |

---

## 七、需求画像

| 维度 | 决定 |
|------|------|
| 目标受众 | 前后端同等重要（TS + Python） |
| 使用模式 | 阅读理解型 |
| 组织方式 | 层级分页 |
| 版本管理 | 严格的语义化版本 |
| 新手引导 | 概览页包含简短介绍 |
| 事件查询 | 多维度：平台 + 操作类型 + 表格索引 |
| 代码关系 | 文档是唯一来源 |
| 错误处理 | 完整：错误码 + 事件级 + 统一指南 |
| Confluence 空间 | `OFFICE4AI-Workspace-Socket.IO` |
| 变更通知 | Confluence 订阅机制 |
| 示例代码 | 最少示例 |
| 文档迁移 | Confluence 完善后删除 Markdown |
| 事件模板 | 完整结构化模板 |
| 变更记录 | 集中式 Changelog |
| 审核流程 | 维护者负责制 |
| 测试用例 | 不包含 |
| 扩展性 | 预留命名空间（考虑 WPS 等） |
| 兼容性 | 严格向后兼容 |
| 评审要点 | 命名一致性、结构一致性、错误处理完整性 |
| 页面标签 | 按平台 + 按操作类型 |
| 非功能要求 | 独立文档 |
| 维护者信息 | 不列出 |
| 实施优先级 | 先搭框架 |

---

## 八、实施进度

### 8.1 完整性评估（截至 2026-01-07）

```
总体完整性: 42% ⬆️ (+12%)
├─ 基础规范: 100% ✅
├─ Word 事件: 25% (索引100%, 详细页7%)
├─ PPT 事件: 9% (目录页✅, 索引0%, 详细页0%) ⬆️
├─ Excel 事件: 20% (目录页✅, 索引0%, 详细页0%) ⬆️
└─ 客户端事件: 25% (目录页✅, 索引0%, 详细页0%) ⬆️
```

**数据统计**:
- 总计需要: 34 个页面
- 已完成: 13 个页面 (+3)
- 待创建: 21 个页面 (-3)

**今日新增页面**（2026-01-07）:
- ✅ 03-PowerPoint 事件（目录）- Page ID: 29786133
- ✅ 04-Excel 事件（目录）- Page ID: 29851671
- ✅ 05-客户端上报事件（目录）- Page ID: 29884418

### 8.2 已创建的页面

#### 首页（1/1 ✅）
- ✅ Socket.IO API 标准 (首页) - Page ID: 29655312

#### 01-基础规范（5/5 ✅）
- ✅ 01-基础规范 (目录) - Page ID: 29655359
- ✅ 事件命名规范 - Page ID: 29622539
- ✅ 数据结构定义 - Page ID: 29491202
- ✅ 错误码参考 - Page ID: 29786113
- ✅ 错误处理最佳实践 - Page ID: 29818881

#### 02-Word 事件（2/14 ⚠️）
- ✅ 02-Word 事件 (目录) - Page ID: 29491222
- ✅ Word 事件索引 - Page ID: 29851649
- ✅ word:insert:text (详细示例) - Page ID: 29753356

**待补充 - Word 事件详细页（12个）**:
- ❌ word:get:selectedContent
- ❌ word:get:visibleContent
- ❌ word:get:documentStructure
- ❌ word:get:documentStats
- ❌ word:replace:selection
- ❌ word:replace:text
- ❌ word:append:text
- ❌ word:insert:image
- ❌ word:insert:table
- ❌ word:insert:equation
- ❌ word:insert:toc
- ❌ word:export:content
- ❌ word:event:selectionChanged

#### 03-PowerPoint 事件（1/11 ⚠️）
- ✅ 03-PowerPoint 事件 (目录) - Page ID: 29786133
- ❌ PPT 事件索引
- ❌ 10 个事件详细页面

**10 个 PPT 事件**:
- ppt:get:currentSlideElements
- ppt:get:slideElements
- ppt:get:slideScreenshot
- ppt:insert:text
- ppt:insert:image
- ppt:insert:table
- ppt:insert:shape
- ppt:delete:slide
- ppt:move:slide
- ppt:update:textBox
- ppt:event:slideChanged

#### 04-Excel 事件（1/5 ⚠️）
- ✅ 04-Excel 事件 (目录) - Page ID: 29851671
- ❌ Excel 事件索引
- ❌ 4 个事件详细页面

**4 个 Excel 事件**:
- excel:get:selectedRange
- excel:set:cellValue
- excel:insert:table
- excel:get:usedRange
- excel:event:selectionChanged

#### 05-客户端上报事件（1/4 ⚠️）
- ✅ 05-客户端上报事件 (目录) - Page ID: 29884418
- ❌ 客户端事件索引

**4 个客户端事件**:
- common:event:connectionStatus
- word:event:selectionChanged
- ppt:event:slideChanged
- excel:event:selectionChanged

#### 其他（0/1 ❌）
- ❌ 变更日志

### 8.3 发现的问题

#### ✅ 已解决的问题（2026-01-07）
1. ~~**断链风险** - 主页导航指向3个不存在的章节~~ ✅
   - 已修复：将 PPT/Excel/客户端 链接改为 "🚧 施工中"
   - 已创建 3 个占位目录页

2. ~~**错误码不同步** - Confluence 新增 8 个错误码未同步到源文档~~ ✅
   - 已同步到 `docs/SOCKET_IO_API_STANDARD.md`
   - 版本日期已更新为 2026-01-07

---

## 九、行动计划

### 9.1 紧急修复（P0 - ✅ 已完成）

#### 任务 1: 修复主页断链 ✅
**负责人**: 待分配
**预计时间**: 30 分钟
**优先级**: 🔴 紧急

**步骤**:
1. 编辑 Confluence 主页（Page ID: 29655312）
2. 在快速导航表格中，将 PPT/Excel/客户端 的链接改为注释或添加 "(即将推出)" 标记
3. 或者创建占位页面显示"施工中"

**修改前**:
```markdown
| PowerPoint | 10 | [查看 →](03-PowerPoint 事件/PPT 事件索引) |
```

**修改后**:
```markdown
| PowerPoint | 10 | 🚧 施工中 |
```

**实际执行**（2026-01-07）:
- ✅ 已修复主页断链
- ✅ 已将 PPT/Excel/客户端 链接改为 "🚧 施工中"

#### 任务 2: 同步错误码到源文档 ✅
**负责人**: 待分配
**预计时间**: 20 分钟
**优先级**: ⚠️ 高
**状态**: 已完成（2026-01-07）

**步骤**:
1. 编辑 `docs/SOCKET_IO_API_STANDARD.md`
2. 在错误码定义章节（L181-199）添加新增的 8 个错误码
3. 更新版本日期为 2026-01-07

**新增错误码**:
```python
# 认证错误 (2xxx)
TOKEN_INVALID = "2002"  # 新增

# Office API 错误 (3xxx)
DOCUMENT_READ_ONLY = "3003"  # 新增
OPERATION_NOT_SUPPORTED = "3004"  # 新增
RESOURCE_LOCKED = "3005"  # 新增

# 验证错误 (4xxx)
INVALID_PARAM_VALUE = "4002"  # 新增
INVALID_PARAM_TYPE = "4003"  # 新增
```

#### 任务 3: 创建占位页面 ✅
**负责人**: 待分配
**预计时间**: 10 分钟
**优先级**: ⚠️ 高
**状态**: 已完成（2026-01-07）

为 3 个缺失章节创建占位页面，内容模板：
```markdown
# <章节名称>

> 🚧 施工中

本章节正在建设中，请稍后访问。

**计划事件数**: X 个
**预计完成**: YYYY-MM-DD

**临时解决方案**:
请参考本地文档: `docs/SOCKET_IO_API_STANDARD.md`
```

---

### 9.2 内容补全方案（P1 - 可选）

#### 方案 A: 完整迁移（推荐用于长期维护）
**工作量**: 2-3 天
**页面数**: 24 个页面
**适合场景**: 团队需要频繁查阅 Confluence，需要离线文档

**任务清单**:
1. **Word 事件详细页**（12 个）- 预计 1 天
   - 参考 word:insert:text 模板
   - 从源文档 L236-484 提取内容
   - 每个事件 15-20 分钟

2. **PPT 事件章节**（11 个页面）- 预计 1 天
   - 创建 03-PowerPoint 事件目录页
   - 创建 PPT 事件索引页
   - 创建 10 个事件详细页（从源文档 L490-663）

3. **Excel 事件章节**（5 个页面）- 预计 0.5 天
   - 创建 04-Excel 事件目录页
   - 创建 Excel 事件索引页
   - 创建 4 个事件详细页（从源文档 L667-715）

4. **客户端事件章节**（4 个页面）- 预计 0.5 天
   - 创建 05-客户端上报事件目录页
   - 创建客户端事件索引页
   - 创建 4 个事件详细页（从源文档 L719-770）

**批量创建技巧**:
- 使用 Confluence 页面模板功能
- 创建子页面时批量操作
- 复制 word:insert:text 页面作为模板

#### 方案 B: 索引优先（推荐用于快速启动）
**工作量**: 2-3 小时
**页面数**: 3 个页面
**适合场景**: 快速提供导航，详细内容暂时保留在源文档

**任务清单**:
1. 创建 03-PowerPoint 事件目录页（仅索引列表）
2. 创建 04-Excel 事件目录页（仅索引列表）
3. 创建 05-客户端上报事件目录页（仅索引列表）

**索引页面格式**:
```markdown
# <章节名称>

本章节包含 X 个事件。

## 事件列表

| 事件 | 方向 | 说明 | 源文档位置 |
|------|------|------|-----------|
| word:get:selectedContent | S→C | 获取选中内容 | L236-262 |

> 💡 详细定义请参考: `docs/SOCKET_IO_API_STANDARD.md`
```

---

### 9.3 长期维护（P2）

#### 任务 4: 建立同步流程
**负责人**: 技术文档维护者
**频率**: 每周

**检查清单**:
- [ ] 源文档（Markdown）是否更新
- [ ] Confluence 页面是否需要同步
- [ ] 错误码是否一致
- [ ] 版本号是否同步
- [ ] 链接是否有效

#### 任务 5: 创建 Claude Code Skill
**内容**:
- 如何使用 Confluence API 创建新事件页面
- 事件定义模板和最佳实践
- 错误码添加流程
- 版本发布流程

---

### 9.4 执行建议

#### 第一周（本周）
1. ✅ 完成紧急修复（任务 1-3）
2. 选择方案 A 或 B 完成内容补全
3. 同步源文档错误码

#### 第二周
1. 补充 Word 剩余 12 个事件详细页
2. 完成 PPT 章节框架
3. 创建变更日志页面

#### 第三周
1. 完成 Excel 章节框架
2. 完成客户端事件章节
3. 全量审查和测试

#### 持续
1. 每周同步检查
2. 新事件按模板创建
3. 维护变更日志

---

## 十、访问链接与快速参考

### 10.1 Confluence 空间
- **URL**: https://turingfocus.atlassian.net/wiki/spaces/OFFICE4AI
- **空间 Key**: OFFICE4AI
- **Cloud ID**: fa509deb-efea-43e1-bca1-f657cda60cfb

### 10.2 关键页面 ID 速查

| 页面名称 | Page ID | 用途 |
|---------|---------|------|
| Socket.IO API 标准（首页） | 29655312 | 概览、导航 |
| 01-基础规范（目录） | 29655359 | 基础规范入口 |
| 02-Word 事件（目录） | 29491222 | Word 事件入口 |
| Word 事件索引 | 29851649 | Word 事件列表 |
| word:insert:text（示例） | 29753356 | 事件模板参考 |

### 10.3 创建事件页面快速指南

#### 方式 1: Confluence Web UI
1. 访问父页面（如 `02-Word 事件`）
2. 点击 "Create" → "Page"
3. 选择空白页面或复制模板（word:insert:text）
4. 填写事件定义（参考 3.1 事件页面模板）
5. 添加标签: `word` `insert` `stable`
6. 保存并发布

#### 方式 2: 使用 Confluence API
```bash
# 需要 Confluence Admin 权限
curl -X POST \
  'https://turingfocus.atlassian.net/wiki/rest/api/content' \
  -H 'Content-Type: application/json' \
  -H 'Authorization: Bearer <your-token>' \
  -d '{
    "type": "page",
    "title": "word:get:selectedContent",
    "space": {"key": "OFFICE4AI"},
    "ancestors": [{"id": "29491222"}],
    "body": {
      "storage": {
        "value": "<h1>word:get:selectedContent</h1>...",
        "representation": "storage"
      }
    }
  }'
```

### 10.4 模板内容位置

**源文档位置对照**:
| 内容类型 | 源文档行号 | 对应章节 |
|---------|-----------|---------|
| Word 事件定义 | L236-484 | 内容获取、文本操作、多模态、高级功能 |
| PPT 事件定义 | L490-663 | PPT 所有 10 个事件 |
| Excel 事件定义 | L667-715 | Excel 所有 4 个事件 |
| 客户端事件定义 | L719-770 | 客户端上报 4 个事件 |
| 错误码定义 | L181-199 | 完整错误码列表 |
| 事件速查表 | L931-977 | 所有事件汇总表格 |

### 10.5 批量创建脚本参考

**使用 Python + Confluence API**:
```python
from atlassian import Confluence

# 初始化
confluence = Confluence(
    url='https://turingfocus.atlassian.net/wiki',
    username='your-email@example.com',
    password='<your-api-token>'
)

# 读取源文档
with open('docs/SOCKET_IO_API_STANDARD.md', 'r') as f:
    source_doc = f.read()

# 定义要创建的事件列表
events = [
    {'name': 'word:get:selectedContent', 'parent_id': '29491222', 'lines': (236, 262)},
    {'name': 'word:get:visibleContent', 'parent_id': '29491222', 'lines': (264, 267)},
    # ... 更多事件
]

# 批量创建
for event in events:
    # 提取内容并格式化
    content = extract_event_content(source_doc, event['lines'])

    # 创建页面
    confluence.create_page(
        space='OFFICE4AI',
        title=event['name'],
        parent_id=event['parent_id'],
        body=content,
        type='page'
    )
```

---

## 十一、检查清单

### 内容完整性检查
- [ ] 基础规范 5 个页面全部创建
- [ ] Word 事件 14 个页面全部创建（含索引）
- [ ] PPT 事件 11 个页面全部创建（含索引）
- [ ] Excel 事件 5 个页面全部创建（含索引）
- [ ] 客户端事件 4 个页面全部创建（含索引）
- [ ] 变更日志页面创建

### 质量检查
- [ ] 所有链接有效（无 404）
- [ ] 错误码与源文档一致
- [ ] 版本号同步
- [ ] 每个事件页面包含：概述、请求结构、响应结构、可能错误、注意事项
- [ ] 标签正确应用（平台 + 操作 + 状态）

### 维护检查（每周）
- [ ] 源文档更新是否同步到 Confluence
- [ ] 新增事件是否按模板创建
- [ ] 变更日志是否更新
- [ ] 断链是否修复

---

## 附录 A: 完整页面清单

### 按优先级排序的待创建页面

#### 🔴 P0 - 紧急（今天完成）
1. [ ] 修复主页断链（编辑 Page ID: 29655312）
2. [ ] 同步错误码到源文档（编辑 docs/SOCKET_IO_API_STANDARD.md）
3. [ ] 创建 3 个占位页面（03/04/05 章节）

#### ⚠️ P1 - 本周完成（方案 B: 索引优先）
4. [ ] 03-PowerPoint 事件（目录页 + 索引页）
5. [ ] 04-Excel 事件（目录页 + 索引页）
6. [ ] 05-客户端上报事件（目录页 + 索引页）

#### 📋 P2 - 本月完成（方案 A: 完整迁移）

**Word 事件详细页**（12 个）:
7. [ ] word:get:selectedContent
8. [ ] word:get:visibleContent
9. [ ] word:get:documentStructure
10. [ ] word:get:documentStats
11. [ ] word:replace:selection
12. [ ] word:replace:text
13. [ ] word:append:text
14. [ ] word:insert:image
15. [ ] word:insert:table
16. [ ] word:insert:equation
17. [ ] word:insert:toc
18. [ ] word:export:content
19. [ ] word:event:selectionChanged

**PPT 事件详细页**（10 个）:
20. [ ] ppt:get:currentSlideElements
21. [ ] ppt:get:slideElements
22. [ ] ppt:get:slideScreenshot
23. [ ] ppt:insert:text
24. [ ] ppt:insert:image
25. [ ] ppt:insert:table
26. [ ] ppt:insert:shape
27. [ ] ppt:delete:slide
28. [ ] ppt:move:slide
29. [ ] ppt:update:textBox

**Excel 事件详细页**（4 个）:
30. [ ] excel:get:selectedRange
31. [ ] excel:set:cellValue
32. [ ] excel:insert:table
33. [ ] excel:get:usedRange

**客户端事件详细页**（4 个）:
34. [ ] common:event:connectionStatus
35. [ ] word:event:selectionChanged
36. [ ] ppt:event:slideChanged
37. [ ] excel:event:selectionChanged

**其他**:
38. [ ] 变更日志页面

---

## 十二、常见问题（FAQ）

### Q1: 为什么 Confluence 有额外的错误码？
**A**: Confluence 版本是团队协作时扩展的，应该同步回源文档作为权威版本。

### Q2: 应该先创建索引页还是详细页？
**A**: 建议先创建索引页（方案 B），快速建立框架，再逐步补充详细内容。

### Q3: 如何确保源文档和 Confluence 同步？
**A**:
1. 建立每周检查清单（见 9.3）
2. 重要变更同时更新两处
3. 使用变更日志追踪所有修改

### Q4: 能否自动化同步？
**A**: 可以使用 Confluence API 编写脚本，但需要人工审核转换质量。

### Q5: 新事件如何添加？
**A**:
1. 先更新源文档（docs/SOCKET_IO_API_STANDARD.md）
2. 按模板创建 Confluence 页面
3. 更新对应的索引页
4. 在变更日志中记录

---

**文档维护**: 本文档应随着 Confluence 建设进度持续更新。
**问题反馈**: 请在项目 Issue 中标记 `documentation` 标签。

