---
name: deploy
description: Office Add-in 部署、回滚与服务器管理的完整操作指南
usage: |-
  对我说："部署 Word 加载项" 或 "deploy word"
  或者："回滚 Word 到上一版本" 或 "rollback word"
  或者："切换 Word 最新版到 0.0.2" 或 "set latest word 0.0.2"
  或者："查看已部署版本" 或 "list deployed versions"
  或者："初始化服务器环境"（首次部署前）
---

# Deploy Skill

## 概述

本 Skill 指导完整的 Office Add-in 多版本共存部署流程，包括构建、上传、版本管理、回滚和服务器运维。

## 部署架构

```
本地开发机                          远程服务器 (118.195.182.52)
┌──────────────────┐               ┌────────────────────────────────────────┐
│ pnpm deploy:word │──── SSH ────► │ /var/www/office4ai/                    │
│                  │               │   ├── word/                            │
│ 读取版本 v0.0.1  │               │   │   ├── current → v0.0.1            │
│ 构建(版本化路径)  │               │   │   ├── v0.0.1/                     │
│ 上传到 v0.0.1/   │               │   │   └── v0.0.2/                     │
│ 切换 current     │               │   ├── excel/                          │
│ 部署 manifests   │               │   │   ├── current → v0.0.1            │
│ 生成落地页       │               │   │   └── v0.0.1/                     │
│ 清理旧版本       │               │   ├── ppt/ (同上)                      │
└──────────────────┘               │   ├── manifests/                       │
                                   │   │   ├── word-manifest.xml (latest)   │
                                   │   │   ├── word-manifest-v0.0.1.xml     │
                                   │   │   └── word-manifest-v0.0.2.xml     │
                                   │   └── versions.html                    │
                                   └────────────────────────────────────────┘
                                   Nginx → office4ai.turingfocus.cn
```

---

## 版本管理策略

| 机制 | 说明 |
|------|------|
| **版本来源** | 读取项目 `package.json` 的 `version` 字段（SemVer: `X.Y.Z`） |
| **版本目录** | `/var/www/office4ai/{project}/v{version}/`（如 `word/v0.0.1/`） |
| **Latest 指向** | `current` 符号链接指向当前活跃版本（相对路径 `v0.0.1`） |
| **保留策略** | 最多保留 3 个版本，自动清理最旧的 |
| **切换方式** | `ln -sfn` 原子替换软链接，零停机 |
| **Manifest 策略** | 每个版本有独立 manifest + 一个 latest manifest（URL 指向 `current`） |
| **版本化路径** | 构建时注入 `PUBLIC_PATH=/word/v0.0.1/`，确保 JS/CSS 路径正确 |

### 多版本 URL 规则

| URL | 说明 |
|-----|------|
| `/word/taskpane.html` | Latest 版本（通过 `current` 符号链接） |
| `/word/v0.0.1/taskpane.html` | 特定版本 |
| `/manifests/word-manifest.xml` | Latest manifest |
| `/manifests/word-manifest-v0.0.1.xml` | 特定版本 manifest |
| `/versions.html` | 版本落地页（所有项目版本列表） |

---

## 支持的项目

| 项目 | 部署命令 | 版本来源 | 生产 URL | 状态 |
|------|---------|---------|----------|------|
| **Word** | `pnpm deploy:word` | `word-editor4ai/package.json` | `office4ai.turingfocus.cn/word/` | 已就绪 |
| **Excel** | `pnpm deploy:excel` | `excel-editor4ai/package.json` | `office4ai.turingfocus.cn/excel/` | 已就绪 |
| **PPT** | `pnpm deploy:ppt` | `ppt-editor4ai/package.json` | `office4ai.turingfocus.cn/ppt/` | 已就绪 |

---

## 重要：部署命令必须由用户执行

部署脚本需要 SSH 密钥连接远程服务器，Claude Code 没有访问权限。**Claude 的职责是完成代码修改和版本号更新，最终的部署命令必须交给用户手动运行。**

工作流程：
1. Claude 完成代码修改（如 manifest 变更、bug 修复等）
2. Claude 更新 `package.json` 中的版本号
3. Claude 告知用户需要运行的部署命令
4. **用户自行执行** `pnpm deploy:word` 等部署命令

## 部署操作

### 标准部署

```bash
# 部署 Word（读取 package.json 版本，构建 + 上传 + 切换）
pnpm deploy:word

# 强制覆盖已有版本
pnpm deploy:word -- --force

# 部署 Excel / PPT
pnpm deploy:excel
pnpm deploy:ppt
```

**脚本自动执行 7 个步骤**:

1. **Read Version** — 从 `package.json` 读取 SemVer 版本
2. **Build** — 构建 production（注入版本化 `PUBLIC_PATH` 和 `DEPLOY_URL`）
3. **Connect** — SSH 连接到服务器
4. **Check/Upload** — 检查版本是否已存在（可 `--force` 覆盖），上传到 `v{version}/`
5. **Switch** — 原子切换 `current` 符号链接到新版本
6. **Deploy Manifests** — 生成版本化 manifest + latest manifest
7. **Cleanup** — 生成版本落地页 + 清理旧版本（保留最近 3 个）

### 回滚

```bash
pnpm deploy:rollback:word
pnpm deploy:rollback:excel
pnpm deploy:rollback:ppt
```

回滚将 `current` 切换到前一个版本，同时更新 latest manifest。不需要重新构建。

### 切换 Latest 版本

```bash
# 将 Word 的 latest 指向指定版本（版本必须已部署）
pnpm deploy:word -- --set-latest 0.0.2
```

### 查看已部署版本

```bash
pnpm deploy:list:word
pnpm deploy:list:excel
pnpm deploy:list:ppt
```

输出示例：
```
📋 word-editor4ai deployed versions

  v0.0.2 ← latest
  v0.0.1
```

---

## 部署前检查清单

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
pnpm lint

# 2. 确保测试通过
pnpm test

# 3. 确保 production 构建成功
pnpm --filter word-editor4ai build
```

### 版本号管理

版本号在各项目的 `package.json` 中维护：
- `word-editor4ai/package.json` → `"version": "0.0.1"`
- `excel-editor4ai/package.json` → `"version": "0.0.1"`
- `ppt-editor4ai/package.json` → `"version": "0.0.1"`

**发布新版本前**，先更新 `package.json` 的 `version` 字段。

### 构建产物验证

构建后 `dist/` 目录必须包含：
- `taskpane.html` — 主页面（JS 引用路径应为 `/word/v0.0.1/xxx.js`）
- `commands.html` — Office 命令页
- `manifest.xml` — URL 已替换为版本化生产地址
- `*.js` — 代码分割后的 JS 文件
- `assets/` — 图标文件

---

## 生产环境配置

### 环境变量文件

各项目的 `.env.production` 包含默认部署路径，构建时会被 deploy 脚本注入的环境变量覆盖：

```
# .env.production (默认值，deploy 脚本会覆盖)
DEPLOY_URL=https://office4ai.turingfocus.cn/word/
PUBLIC_PATH=/word/

# deploy 脚本实际注入的值 (版本化)
# DEPLOY_URL=https://office4ai.turingfocus.cn/word/v0.0.1/
# PUBLIC_PATH=/word/v0.0.1/
```

### Webpack URL 替换

构建时：
1. deploy 脚本通过 `execSync` 的 `env` 注入 `PUBLIC_PATH` 和 `DEPLOY_URL`
2. `dotenv-webpack` 的 `systemvars: true` 确保系统环境变量覆盖 `.env.production`
3. webpack 将 manifest.xml 中的 `localhost` URL 替换为版本化的 `DEPLOY_URL`
4. `output.publicPath` 使用 `PUBLIC_PATH`，确保 JS/CSS 引用路径正确

---

## 服务器目录结构

```
/var/www/office4ai/
├── word/
│   ├── current → v0.0.1              # 符号链接（latest 版本）
│   ├── v0.0.1/                        # 版本目录
│   │   ├── taskpane.html
│   │   ├── manifest.xml
│   │   └── *.js, assets/
│   └── v0.0.2/                        # 多版本共存
├── excel/                             # 同 word 结构
├── ppt/                               # 同 word 结构
├── manifests/                         # Manifest 分发
│   ├── word-manifest.xml              # latest
│   ├── word-manifest-v0.0.1.xml       # 版本化
│   ├── excel-manifest.xml
│   └── ppt-manifest.xml
└── versions.html                      # 版本落地页
```

---

## 部署后验证

```bash
# 1. 验证 latest 可访问
curl -sI https://office4ai.turingfocus.cn/word/taskpane.html | head -5

# 2. 验证版本化路径可访问
curl -sI https://office4ai.turingfocus.cn/word/v0.0.1/taskpane.html | head -5

# 3. 验证 manifest
curl -sI https://office4ai.turingfocus.cn/manifests/word-manifest.xml | head -5
curl -sI https://office4ai.turingfocus.cn/manifests/word-manifest-v0.0.1.xml | head -5

# 4. 验证版本落地页
curl -s https://office4ai.turingfocus.cn/versions.html | head -20

# 5. 验证缓存策略
# HTML — 应返回 Cache-Control: no-cache
curl -sI https://office4ai.turingfocus.cn/word/taskpane.html | grep -i cache
# JS — 应返回 Cache-Control: public, immutable
curl -sI https://office4ai.turingfocus.cn/word/v0.0.1/taskpane.js | grep -i cache
```

**在 Office 中验证**:
1. 下载 manifest: `https://office4ai.turingfocus.cn/manifests/word-manifest.xml`（latest）
2. 或指定版本: `https://office4ai.turingfocus.cn/manifests/word-manifest-v0.0.1.xml`
3. 在 Office 中侧载加载项
4. 验证 TaskPane 正常加载

---

## Nginx 配置要点

每个项目有两个 location 块：

```nginx
# 版本化路径: /word/v0.0.1/ — 使用 root + try_files
location ~ ^/word/(v\d+\.\d+\.\d+)/ {
    root /var/www/office4ai;
    try_files $uri =404;
}

# Latest: /word/ — 使用 alias 指向 current 符号链接
location /word/ {
    alias /var/www/office4ai/word/current/;
}
```

缓存策略：HTML/XML 不缓存，JS/CSS/图片长缓存 30 天。

---

## 脚本文件结构

```
scripts/
├── deploy.ts                # 入口：解析参数，7 步部署 / 回滚 / set-latest / list
└── deploy/
    ├── config.ts            # DeployConfig + ProjectConfig（含 version 读取）
    ├── ssh.ts               # SSH 连接、exec、uploadDirectory、disconnect
    ├── build.ts             # 构建（注入版本化 PUBLIC_PATH / DEPLOY_URL）
    └── release.ts           # SemVer 版本管理：list/check/symlink/manifests/cleanup/rollback
```

---

## 参考资料

- 首次部署的服务器初始化步骤，见 [server-setup.md](server-setup.md)
- 常见部署问题排查，见 [troubleshooting.md](troubleshooting.md)
