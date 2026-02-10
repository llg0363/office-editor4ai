# 部署问题排查

---

## 部署脚本错误

### `DOCS_SERVER_HOST is required`

**原因**: 环境变量未配置。

**解决**:
```bash
# 在 ~/.zshrc 或 ~/.bashrc 中添加
export DOCS_SERVER_HOST=118.195.182.52
export DOCS_SERVER_KEY_FILE=~/.ssh/id_rsa  # 或用 DOCS_SERVER_PASSWORD
```

### `Either DOCS_SERVER_PASSWORD or DOCS_SERVER_KEY_FILE must be set`

**原因**: 未配置 SSH 认证方式。

**解决**: 配置 `DOCS_SERVER_PASSWORD` 或 `DOCS_SERVER_KEY_FILE` 其中之一。

### `Invalid SemVer version`

**原因**: `package.json` 的 `version` 字段不符合 `X.Y.Z` 格式。

**解决**: 确保版本号为纯数字的三段式，如 `0.0.1`、`1.2.3`。不支持 pre-release 后缀。

### `Version v0.0.1 already deployed. Use --force to overwrite.`

**原因**: 该版本已在服务器上存在。

**解决**:
- 如需覆盖: `pnpm deploy:word -- --force`
- 如需新版本: 先更新 `package.json` 的 `version`

### `Build output not found` / `Missing required file in dist`

**原因**: 构建失败或产物不完整。

**解决**:
```bash
# 单独运行构建，查看详细错误
pnpm --filter word-editor4ai build
# 检查 dist 目录
ls word-editor4ai/dist/
```

### SSH 连接超时

**原因**: 网络不通或端口被防火墙拦截。

**解决**:
```bash
# 测试连通性
ssh -p ${DOCS_SERVER_PORT:-22} $DOCS_SERVER_USER@$DOCS_SERVER_HOST "echo ok"
```

---

## 部署后问题

### 页面 404

**可能原因**:
1. `current` 符号链接断裂（指向不存在的版本目录）
2. Nginx 未重载
3. 版本目录不存在

**排查**:
```bash
# 检查符号链接
ssh $DOCS_SERVER_HOST "ls -la /var/www/office4ai/word/current"
# 检查目标目录是否存在
ssh $DOCS_SERVER_HOST "ls /var/www/office4ai/word/current/"
# 查看所有版本
pnpm deploy:list:word
# 重载 Nginx
ssh $DOCS_SERVER_HOST "nginx -t && nginx -s reload"
```

### 版本化路径 404（/word/v0.0.1/ 不工作）

**可能原因**: Nginx 版本化路径 location 块缺失或配置错误。

**排查**:
```bash
# 检查版本目录存在
ssh $DOCS_SERVER_HOST "ls /var/www/office4ai/word/v0.0.1/"
# 检查 Nginx 配置
ssh $DOCS_SERVER_HOST "grep -A5 'v\\\\d' /etc/nginx/conf.d/office4ai.turingfocus.cn.conf"
```

### JS/CSS 加载失败（路径错误）

**可能原因**: `publicPath` 配置不正确。

**排查**:
1. 检查构建产物中 HTML 引用的 JS 路径：
   ```bash
   grep -o 'src="[^"]*"' word-editor4ai/dist/taskpane.html
   ```
2. 路径应为 `/word/v0.0.1/xxx.js`（版本化）
3. 如果路径是 `/word/xxx.js`（非版本化），说明 deploy 脚本未正确注入 `PUBLIC_PATH`

### Manifest URL 未替换

**可能原因**: webpack CopyPlugin 的 transform 未生效。

**排查**:
```bash
# 检查构建后的 manifest 中是否还有 localhost
grep "localhost" word-editor4ai/dist/manifest.xml
# 应无输出。如有，检查 webpack.config.js 中的 CopyWebpackPlugin transform 配置
```

### Socket.IO 连接失败

**可能原因**:
1. 用户本地未运行 Socket.IO 后端
2. 自签名证书未信任

**排查**:
- 确认本地后端运行: `curl -k https://127.0.0.1:4443`
- 浏览器访问 `https://127.0.0.1:4443` 接受证书

---

## 回滚问题

### `No previous version to rollback to`

**原因**: 服务器上只有 1 个或 0 个版本。

**排查**:
```bash
pnpm deploy:list:word
```

### `No current version found (symlink missing)`

**原因**: `current` 符号链接不存在。

**解决**:
```bash
# 手动创建符号链接
ssh $DOCS_SERVER_HOST "cd /var/www/office4ai/word && ln -sfn v0.0.1 current"
```

### 回滚后 manifest 不一致

**说明**: 回滚脚本会自动更新 latest manifest。如果仍不一致：

```bash
# 手动同步（用指定版本的 manifest 替换 latest）
ssh $DOCS_SERVER_HOST \
  "cp /var/www/office4ai/word/v0.0.1/manifest.xml /var/www/office4ai/manifests/word-manifest.xml"
```

---

## 服务器运维

### 查看当前部署版本

```bash
# 通过部署脚本
pnpm deploy:list:word

# 通过 SSH
ssh $DOCS_SERVER_HOST "readlink /var/www/office4ai/word/current"
```

### 查看所有版本

```bash
ssh $DOCS_SERVER_HOST "ls -d /var/www/office4ai/word/v*"
```

### 手动清理旧版本

```bash
# 删除指定版本
ssh $DOCS_SERVER_HOST "rm -rf /var/www/office4ai/word/v0.0.1"
# 同时删除对应 manifest
ssh $DOCS_SERVER_HOST "rm -f /var/www/office4ai/manifests/word-manifest-v0.0.1.xml"
```

### 检查 Nginx 日志

```bash
# 访问日志
ssh $DOCS_SERVER_HOST "tail -50 /var/log/nginx/office4ai.turingfocus.cn-access.log"
# 错误日志
ssh $DOCS_SERVER_HOST "tail -50 /var/log/nginx/office4ai.turingfocus.cn-error.log"
```

### 检查磁盘空间

```bash
ssh $DOCS_SERVER_HOST "df -h /var/www/office4ai/"
```

### 版本落地页

访问 `https://office4ai.turingfocus.cn/versions.html` 查看所有项目的已部署版本列表。该页面在每次部署/回滚/set-latest 操作后自动更新。
