# Office4AI 部署技术方案

> **状态**: 待审批
> **日期**: 2026-02-10
> **范围**: Word Add-in 部署到 office4ai.turingfocus.cn

---

## 1. 架构概览

```
┌─────────────────────┐     HTTPS      ┌───────────────────────────────┐
│   用户 Office 客户端  │ ◄──────────── │  office4ai.turingfocus.cn     │
│                     │   静态资源      │  (Nginx on 118.195.182.52)    │
│  ┌─────────────┐    │               │                                │
│  │ Word Add-in │    │               │  /var/www/office4ai/           │
│  │ (TaskPane)  │────┘               │    ├── word/current → releases/│
│  │             │                    │    ├── word/releases/          │
│  │  Socket.IO  │──── localhost ──►  │    │   ├── 20260210-143022/    │
│  │  Client     │   :4443            │    │   ├── 20260210-150100/    │
│  └─────────────┘    本地后端         │    │   └── 20260210-161230/    │
└─────────────────────┘               │    └── manifests/              │
                                      │        └── word-manifest.xml   │
                                      └────────────────────────────────┘
```

**关键决策**:
- 静态资源从远程服务器加载，Socket.IO 连接本地 `127.0.0.1:4443`
- 仅部署 Word Add-in（Excel/PPT 后续就绪后再部署）
- 子路径结构：`/word/` 为 Word 资源路径
- 保留最近 3 个版本，支持快速回滚

---

## 2. 服务器目录结构

```
/var/www/office4ai/                    # 独立站点根目录
├── word/                              # Word Add-in
│   ├── current -> releases/20260210-143022/  # 软链接指向当前版本
│   └── releases/                      # 历史版本目录
│       ├── 20260210-143022/           # 时间戳版本目录
│       │   ├── taskpane.html
│       │   ├── commands.html
│       │   ├── polyfill-modern.js
│       │   ├── react-vendor.js
│       │   ├── fluentui-vendor.js
│       │   ├── socketio-vendor.js
│       │   ├── taskpane.js
│       │   ├── commands.js
│       │   ├── manifest.xml          # 构建替换后的 manifest（内嵌在产物中）
│       │   └── assets/
│       │       ├── icon-16.png
│       │       ├── icon-32.png
│       │       ├── icon-64.png
│       │       └── icon-80.png
│       └── ... (最多保留 3 个)
├── excel/                             # 预留：Excel Add-in（未来）
│   ├── current -> releases/...
│   └── releases/
├── ppt/                               # 预留：PPT Add-in（未来）
│   ├── current -> releases/...
│   └── releases/
└── manifests/                         # 独立 manifest 分发目录
    └── word-manifest.xml              # 供 Trusted Catalog / 下载使用
```

**设计说明**:
- 每个 Add-in 独立 `releases/` + `current` 软链接，互不影响
- `manifests/` 目录集中存放可下载的 manifest 文件
- `current` 软链接实现原子切换和零停机部署

---

## 3. SSL 证书部署

### 3.1 证书文件

- **来源**: 本地 `certs/office4ai.turingfocus.cn_other.zip`
- **服务器路径**: `/etc/ssl/office4ai.turingfocus.cn_other/`
  - `office4ai.turingfocus.cn_bundle.crt`（证书链）
  - `office4ai.turingfocus.cn.key`（私钥）

### 3.2 部署步骤（一次性）

1. 解压本地 zip 文件
2. 通过 SSH MCP 上传到服务器 `/etc/ssl/office4ai.turingfocus.cn_other/`
3. 设置正确权限：`chmod 600 *.key`, `chmod 644 *.crt`

---

## 4. Nginx 配置

### 4.1 新增配置文件

创建 `/etc/nginx/conf.d/office4ai.turingfocus.cn.conf`：

```nginx
# HTTP -> HTTPS 重定向
server {
    listen 80;
    server_name office4ai.turingfocus.cn;
    return 301 https://$server_name$request_uri;
}

# HTTPS 配置
server {
    listen 443 ssl http2;
    server_name office4ai.turingfocus.cn;

    # SSL 证书
    ssl_certificate /etc/ssl/office4ai.turingfocus.cn_other/office4ai.turingfocus.cn_bundle.crt;
    ssl_certificate_key /etc/ssl/office4ai.turingfocus.cn_other/office4ai.turingfocus.cn.key;

    # SSL 优化（复用 doc 站配置）
    ssl_session_timeout 1d;
    ssl_session_cache shared:Office4AISSL:10m;
    ssl_session_tickets off;
    ssl_protocols TLSv1.2 TLSv1.3;
    ssl_ciphers ECDHE-ECDSA-AES128-GCM-SHA256:ECDHE-RSA-AES128-GCM-SHA256:ECDHE-ECDSA-AES256-GCM-SHA384:ECDHE-RSA-AES256-GCM-SHA384:ECDHE-ECDSA-CHACHA20-POLY1305:ECDHE-RSA-CHACHA20-POLY1305:DHE-RSA-AES128-GCM-SHA256:DHE-RSA-AES256-GCM-SHA384;
    ssl_prefer_server_ciphers off;

    # ─── Word Add-in 静态资源 ───
    location /word/ {
        alias /var/www/office4ai/word/current/;
        try_files $uri $uri/ =404;
        index taskpane.html;

        # 静态资源长缓存（JS/CSS 带 hash）
        location ~* \.(js|css|png|jpg|jpeg|gif|ico|svg|woff|woff2|ttf|eot|map)$ {
            expires 30d;
            add_header Cache-Control "public, immutable";
        }

        # HTML 文件不缓存（确保更新即时生效）
        location ~* \.html$ {
            expires -1;
            add_header Cache-Control "no-cache, no-store, must-revalidate";
        }

        # manifest.xml CORS 支持（Trusted Catalog 需要）
        location ~* manifest\.xml$ {
            add_header Access-Control-Allow-Origin "*";
            add_header Content-Type "application/xml";
            expires -1;
            add_header Cache-Control "no-cache, no-store, must-revalidate";
        }
    }

    # ─── Manifest 分发目录 ───
    location /manifests/ {
        alias /var/www/office4ai/manifests/;
        add_header Access-Control-Allow-Origin "*";
        add_header Content-Type "application/xml";
        expires -1;
        add_header Cache-Control "no-cache, no-store, must-revalidate";

        # 允许目录浏览（方便 Trusted Catalog 发现）
        autoindex on;
    }

    # ─── 预留：Excel Add-in ───
    # location /excel/ {
    #     alias /var/www/office4ai/excel/current/;
    #     ...
    # }

    # ─── 预留：PPT Add-in ───
    # location /ppt/ {
    #     alias /var/www/office4ai/ppt/current/;
    #     ...
    # }

    # 根路径 - 简单信息页
    location = / {
        return 200 'Office4AI Add-in Server';
        add_header Content-Type text/plain;
    }

    # 日志
    access_log /var/log/nginx/office4ai.turingfocus.cn-access.log;
    error_log /var/log/nginx/office4ai.turingfocus.cn-error.log;
}
```

### 4.2 与现有 doc 站的隔离

- 完全独立的 `server` 块，通过 `server_name` 区分
- 使用独立的 SSL session cache 名称（`Office4AISSL`）
- 独立的日志文件
- 不影响 doc.turingfocus.cn 的任何配置

---

## 5. Webpack 构建配置修改

### 5.1 环境变量方案

**word-editor4ai/.env.production** 新增：
```
DEPLOY_URL=https://office4ai.turingfocus.cn/word/
PUBLIC_PATH=/word/
```

**word-editor4ai/.env.development** 保持不变：
```
# DEPLOY_URL 和 PUBLIC_PATH 不设置，使用默认值
```

### 5.2 webpack.config.js 修改

```javascript
// 替换硬编码的 URL
const urlDev = "https://localhost:3002/";
const urlProd = process.env.DEPLOY_URL || "https://office4ai.turingfocus.cn/word/";

// output.publicPath 根据环境设置
output: {
  publicPath: dev ? "/" : (process.env.PUBLIC_PATH || "/word/"),
  // ...
}
```

### 5.3 dotenv-webpack 集成

当前项目已使用 `dotenv-webpack`，确保 `.env.production` 在 production build 时被正确加载。`DEPLOY_URL` 和 `PUBLIC_PATH` 作为构建时变量在 webpack config 层面使用（通过 `process.env`），不需要注入到客户端代码。

---

## 6. Manifest.xml 更新

### 6.1 品牌信息更新

| 字段 | 旧值 | 新值 |
|------|------|------|
| ProviderName | Contoso | TuringFocus |
| DisplayName | word-editor4ai | Office4AI for Word |
| Description | A template to get started. | AI-powered document editing assistant for Microsoft Word |
| SupportUrl | https://www.contoso.com/help | https://office4ai.turingfocus.cn/ |

### 6.2 URL 替换（由 webpack 构建时自动完成）

所有 `https://localhost:3002/` → `https://office4ai.turingfocus.cn/word/`

### 6.3 AppDomains 配置

由于 Socket.IO 连接本地 `127.0.0.1:4443`，manifest 中需要同时声明远程域和本地域：

```xml
<AppDomains>
    <AppDomain>https://office4ai.turingfocus.cn</AppDomain>
    <AppDomain>https://127.0.0.1:4443</AppDomain>
</AppDomains>
```

**注意**: Office 加载项需要 AppDomains 中列出所有将被访问的域。`127.0.0.1:4443` 的 HTTPS 证书由本地客户端自行处理（自签名证书 + 系统信任），这是标准的桌面端混合架构模式。

---

## 7. 部署脚本

### 7.1 技术选型

| 组件 | 选择 | 说明 |
|------|------|------|
| SSH 客户端 | node-ssh | 基于 ssh2 的高层封装，API 简洁 |
| TS 执行器 | tsx | 直接运行 TS，无需预编译 |
| 依赖位置 | 根级 devDependencies | monorepo 共享 |

### 7.2 新增依赖

```bash
pnpm add -D -w node-ssh tsx
```

### 7.3 脚本文件结构

```
scripts/
├── deploy.ts                  # 部署入口脚本
├── deploy/
│   ├── config.ts              # 部署配置（读取环境变量）
│   ├── ssh.ts                 # SSH 连接和文件操作封装
│   ├── build.ts               # 构建逻辑
│   └── release.ts             # 版本管理（创建/清理/回滚）
└── clear-office-cache.sh      # 已有
```

### 7.4 环境变量

从 shell profile 读取（已设置）：

| 变量 | 说明 | 默认值 |
|------|------|--------|
| `DOCS_SERVER_HOST` | 服务器地址 | （必填） |
| `DOCS_SERVER_PORT` | SSH 端口 | 22 |
| `DOCS_SERVER_USER` | SSH 用户名 | root |
| `DOCS_SERVER_PASSWORD` | SSH 密码 | （无） |
| `DOCS_SERVER_KEY_FILE` | SSH 私钥路径 | （无） |
| `DOCS_DEPLOY_PATH` | 部署根路径 | /var/www/office4ai |

> `DOCS_DEPLOY_PATH` 默认值将更新为 `/var/www/office4ai`（取代原来的 oasp 路径）

### 7.5 部署流程

执行命令：`pnpm deploy:word`

```
1. 校验环境变量
2. pnpm --filter word-editor4ai build     # production 构建
3. SSH 连接服务器
4. 创建 releases/{timestamp}/ 目录
5. 上传 word-editor4ai/dist/ → releases/{timestamp}/
6. 更新 current 软链接 → releases/{timestamp}/
7. 复制 manifest.xml → /var/www/office4ai/manifests/word-manifest.xml
8. 清理旧版本（保留最近 3 个）
9. 输出部署成功信息和访问 URL
```

### 7.6 pnpm scripts

```json
{
  "scripts": {
    "deploy:word": "tsx scripts/deploy.ts word",
    "deploy:rollback:word": "tsx scripts/deploy.ts word --rollback"
  }
}
```

回滚命令将 `current` 软链接切换到上一个版本。

---

## 8. 一次性基础设施配置清单

以下操作只在首次部署时执行，后续不需要重复：

1. **上传 SSL 证书到服务器**
   - 解压 `certs/office4ai.turingfocus.cn_other.zip`
   - 上传到 `/etc/ssl/office4ai.turingfocus.cn_other/`
   - 设置权限

2. **创建服务器目录结构**
   ```bash
   mkdir -p /var/www/office4ai/{word/releases,excel/releases,ppt/releases,manifests}
   ```

3. **上传 Nginx 配置**
   - 创建 `/etc/nginx/conf.d/office4ai.turingfocus.cn.conf`
   - `nginx -t` 测试配置
   - `systemctl reload nginx` 重载

4. **DNS 验证**
   - 确认 `office4ai.turingfocus.cn` 的 A 记录指向 `118.195.182.52`

---

## 9. 内测用户安装指南

### 方式一：手动上传 Manifest（推荐内测用）

#### Windows
1. 打开 Word → **文件** → **选项** → **信任中心** → **信任中心设置**
2. 点击 **受信任的加载项目录** → **添加目录**
3. 或者：**插入** → **获取加载项** → **上传我的加载项**
4. 选择下载的 `word-manifest.xml` 文件
5. 重启 Word

#### macOS
1. 打开 Word → **插入** → **加载项** → **我的加载项**
2. 点击左下角 **上传我的加载项**
3. 选择下载的 `word-manifest.xml` 文件
4. 重启 Word

**manifest 下载地址**: `https://office4ai.turingfocus.cn/manifests/word-manifest.xml`

### 方式二：Trusted Catalog（适合持续跟踪最新版）

#### Windows
1. 打开 Word → **文件** → **选项** → **信任中心** → **信任中心设置**
2. 选择 **受信任的加载项目录**
3. **目录 URL** 填入：`https://office4ai.turingfocus.cn/manifests/`
4. 勾选 **在菜单中显示**
5. 重启 Word → **插入** → **获取加载项** → **共享文件夹**
6. 找到 Office4AI for Word 并安装

#### macOS
1. 关闭 Word
2. 终端执行：
   ```bash
   defaults write com.microsoft.Word WEF_SHARED_CATALOGS -array \
     '{"CatalogUrl":"https://office4ai.turingfocus.cn/manifests/","CatalogType":1}'
   ```
3. 打开 Word → **插入** → **加载项** → **我的加载项** → **共享文件夹**
4. 安装 Office4AI for Word

### 前置条件

- 本地需运行 Socket.IO 后端服务（`127.0.0.1:4443`）
- 首次连接可能需要信任本地 HTTPS 自签名证书：
  1. 浏览器访问 `https://127.0.0.1:4443`，接受证书警告
  2. 或将本地服务的 CA 证书添加到系统信任存储

---

## 10. 实施步骤总览

### Phase 1：基础设施（一次性）
1. [ ] 上传 SSL 证书到服务器
2. [ ] 创建服务器目录结构
3. [ ] 配置 Nginx 并重载
4. [ ] 验证 DNS 解析和 HTTPS 访问

### Phase 2：项目代码修改
5. [ ] 更新 word-editor4ai/.env.production（DEPLOY_URL, PUBLIC_PATH）
6. [ ] 修改 word-editor4ai/webpack.config.js（读取环境变量）
7. [ ] 更新 word-editor4ai/manifest.xml（品牌信息、AppDomains）
8. [ ] 安装根级 devDependencies（node-ssh, tsx）

### Phase 3：部署脚本开发
9. [ ] 创建 scripts/deploy/ 模块（config, ssh, build, release）
10. [ ] 创建 scripts/deploy.ts 入口
11. [ ] 添加 pnpm scripts（deploy:word, deploy:rollback:word）

### Phase 4：验证
12. [ ] 执行 `pnpm deploy:word` 首次部署
13. [ ] 验证 HTTPS 访问 `https://office4ai.turingfocus.cn/word/taskpane.html`
14. [ ] 测试 manifest 下载和 Trusted Catalog
15. [ ] 在 Office 中侧载加载项并验证功能

---

## 11. 风险与注意事项

| 风险 | 影响 | 缓解措施 |
|------|------|----------|
| Nginx reload 影响 doc 站 | doc 站短暂不可用 | 先 `nginx -t` 验证配置正确性 |
| publicPath 变更影响本地开发 | dev 模式路径错乱 | 通过环境变量隔离，dev 模式使用 `/` |
| Socket.IO 本地证书不受信 | 连接失败 | 安装指南中说明证书信任步骤 |
| 磁盘空间（20GB 剩余） | 空间不足 | 保留 3 版本 + 自动清理策略 |
