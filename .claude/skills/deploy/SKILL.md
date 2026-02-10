---
name: deploy
description: Office Add-in 部署、回滚与服务器管理的完整操作指南
usage: |-
  对我说："部署 Word 加载项" 或 "deploy word"
  或者："回滚 Word 到上一版本" 或 "rollback word"
  或者："检查部署状态" 或 "查看服务器上的版本"
  或者："初始化服务器环境"（首次部署前）
---

# Deploy Skill

## 概述

本 Skill 指导完整的 Office Add-in 部署流程，包括构建、上传、版本管理、回滚和服务器运维。

## 部署架构

```
本地开发机                          远程服务器 (118.195.182.52)
┌──────────────────┐               ┌─────────────────────────────────┐
│ pnpm deploy:word │──── SSH ────► │ /var/www/office4ai/             │
│                  │               │   ├── word/                     │
│ 1. build         │               │   │   ├── current → releases/X │
│ 2. upload        │               │   │   └── releases/            │
│ 3. symlink       │               │   │       ├── 20260210-143022/ │
│ 4. cleanup       │               │   │       └── 20260210-161230/ │
└──────────────────┘               │   └── manifests/               │
                                   │       └── word-manifest.xml    │
                                   └─────────────────────────────────┘
                                   Nginx → office4ai.turingfocus.cn
```

---

## 支持的项目

| 项目 | 命令 | 生产 URL | 状态 |
|------|------|----------|------|
| **Word** | `pnpm deploy:word` | `https://office4ai.turingfocus.cn/word/` | 已就绪 |
| **Excel** | `pnpm deploy:excel` | `https://office4ai.turingfocus.cn/excel/` | 待就绪 |
| **PPT** | `pnpm deploy:ppt` | `https://office4ai.turingfocus.cn/ppt/` | 待就绪 |

---

## 部署操作

### 标准部署

```bash
# 部署 Word Add-in（构建 + 上传 + 切换 + 清理）
pnpm deploy:word
```

**脚本自动执行 5 个步骤**:

1. **Build** — `pnpm --filter word-editor4ai build`（production 模式）
2. **Connect** — SSH 连接到服务器
3. **Upload** — 上传 `dist/` 到 `releases/{timestamp}/`
4. **Switch** — 原子切换 `current` 软链接 + 复制 manifest
5. **Cleanup** — 清理旧版本（保留最近 3 个）

### 回滚

```bash
# 回滚到上一版本（不需要重新构建）
pnpm deploy:rollback:word
```

回滚仅切换 `current` 软链接到前一个 release 目录，零停机。

---

## 部署前检查清单

每次部署前，**必须确认**以下事项：

### 环境变量

以下环境变量需在 shell profile 中配置（`~/.zshrc` 或 `~/.bashrc`）：

| 变量 | 必填 | 说明 | 默认值 |
|------|------|------|--------|
| `DOCS_SERVER_HOST` | 是 | 服务器 IP/域名 | — |
| `DOCS_SERVER_PORT` | 否 | SSH 端口 | `22` |
| `DOCS_SERVER_USER` | 否 | SSH 用户名 | `root` |
| `DOCS_SERVER_PASSWORD` | 二选一 | SSH 密码 | — |
| `DOCS_SERVER_KEY_FILE` | 二选一 | SSH 私钥路径 | — |
| `DOCS_DEPLOY_PATH` | 否 | 部署根路径 | `/var/www/office4ai` |

**验证命令**:
```bash
echo "Host: $DOCS_SERVER_HOST"
echo "Auth: ${DOCS_SERVER_KEY_FILE:-${DOCS_SERVER_PASSWORD:+password}}"
```

### 代码检查

```bash
# 1. 确保代码无 lint 错误
pnpm --filter word-editor4ai lint

# 2. 确保测试通过
pnpm --filter word-editor4ai test:run

# 3. 确保 production 构建成功
pnpm --filter word-editor4ai build
```

### 构建产物验证

构建后 `dist/` 目录必须包含：
- `taskpane.html` — 主页面
- `commands.html` — Office 命令页
- `manifest.xml` — URL 已替换为生产地址
- `*.js` — 代码分割后的 JS 文件（polyfill, react-vendor, fluentui-vendor, socketio-vendor, taskpane, commands）
- `assets/` — 图标文件（icon-16/32/64/80.png）

---

## 生产环境配置

### 环境变量文件

**`word-editor4ai/.env.production`**:
```
NODE_ENV=production
SOCKET_IO_URL=https://127.0.0.1:4443
DEBUG_SOCKET_IO=false
DEPLOY_URL=https://office4ai.turingfocus.cn/word/
PUBLIC_PATH=/word/
```

### Webpack URL 替换

构建时 webpack 自动将 manifest.xml 中的 `https://localhost:3002/` 替换为 `DEPLOY_URL`。

### Manifest AppDomains

生产 manifest 必须声明两个域：
```xml
<AppDomains>
    <AppDomain>https://office4ai.turingfocus.cn</AppDomain>
    <AppDomain>https://127.0.0.1:4443</AppDomain>
</AppDomains>
```

---

## 服务器目录结构

```
/var/www/office4ai/
├── word/
│   ├── current -> releases/{latest}/   # 软链接（Nginx alias 指向这里）
│   └── releases/                       # 版本目录（最多保留 3 个）
│       ├── 20260210-143022/
│       └── 20260210-161230/
├── excel/                              # 预留
├── ppt/                                # 预留
└── manifests/                          # Manifest 分发（Trusted Catalog）
    └── word-manifest.xml
```

---

## 部署后验证

```bash
# 1. 验证页面可访问
curl -sI https://office4ai.turingfocus.cn/word/taskpane.html | head -5

# 2. 验证 manifest 可下载
curl -sI https://office4ai.turingfocus.cn/manifests/word-manifest.xml | head -5

# 3. 验证缓存策略
# HTML — 应返回 Cache-Control: no-cache
curl -sI https://office4ai.turingfocus.cn/word/taskpane.html | grep -i cache
# JS — 应返回 Cache-Control: public, immutable
curl -sI https://office4ai.turingfocus.cn/word/taskpane.js | grep -i cache
```

**在 Office 中验证**:
1. 下载最新 manifest: `https://office4ai.turingfocus.cn/manifests/word-manifest.xml`
2. 在 Word 中侧载加载项
3. 验证 TaskPane 正常加载
4. 验证 Socket.IO 连接本地后端正常

---

## 脚本文件结构

```
scripts/
├── deploy.ts                # 入口：解析参数，调度 deploy/rollback
└── deploy/
    ├── config.ts            # 环境变量读取 → DeployConfig, ProjectConfig
    ├── ssh.ts               # SSH 连接、exec、uploadDirectory、disconnect
    ├── build.ts             # pnpm build + 产物验证
    └── release.ts           # 版本号生成、symlink 切换、清理、回滚
```

---

## 版本管理策略

| 机制 | 说明 |
|------|------|
| **版本 ID** | 时间戳格式 `YYYYMMdd-HHmmss`（如 `20260210-143022`） |
| **保留策略** | 最多保留 3 个版本，自动清理最旧的 |
| **切换方式** | `ln -sfn` 原子替换软链接，零停机 |
| **回滚方式** | 将 `current` 指向前一个版本目录 |
| **Manifest 同步** | 每次部署/回滚都会更新 `manifests/` 中的 manifest 副本 |

---

## 参考资料

- 首次部署的服务器初始化步骤，见 [server-setup.md](server-setup.md)
- 常见部署问题排查，见 [troubleshooting.md](troubleshooting.md)
- 完整部署技术方案，见 `docs/DEPLOY_PLAN.md`
