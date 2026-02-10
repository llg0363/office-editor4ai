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
1. Nginx `current` 软链接断裂
2. Nginx 未重载

**排查**:
```bash
# 检查软链接
ssh $DOCS_SERVER_HOST "ls -la /var/www/office4ai/word/current"
# 检查目标目录是否存在
ssh $DOCS_SERVER_HOST "ls /var/www/office4ai/word/current/"
# 重载 Nginx
ssh $DOCS_SERVER_HOST "nginx -t && systemctl reload nginx"
```

### JS/CSS 加载失败（路径错误）

**可能原因**: `publicPath` 配置不正确。

**排查**:
1. 检查 `word-editor4ai/.env.production` 中 `PUBLIC_PATH=/word/`
2. 检查构建产物中 HTML 引用的 JS 路径：
   ```bash
   grep -o 'src="[^"]*"' word-editor4ai/dist/taskpane.html
   ```
3. 路径应以 `/word/` 开头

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

**原因**: 服务器上只有 1 个或 0 个 release 版本。

**排查**:
```bash
ssh $DOCS_SERVER_HOST "ls /var/www/office4ai/word/releases/"
```

### 回滚后 manifest 不一致

**说明**: 回滚脚本会自动从回滚后的版本目录复制 manifest 到 `manifests/`。如果仍不一致：

```bash
# 手动同步 manifest
ssh $DOCS_SERVER_HOST \
  "cp /var/www/office4ai/word/current/manifest.xml /var/www/office4ai/manifests/word-manifest.xml"
```

---

## 服务器运维

### 查看当前部署版本

```bash
ssh $DOCS_SERVER_HOST "readlink /var/www/office4ai/word/current"
```

### 查看所有版本

```bash
ssh $DOCS_SERVER_HOST "ls -lt /var/www/office4ai/word/releases/"
```

### 手动清理旧版本

```bash
# 查看版本列表，手动删除指定版本
ssh $DOCS_SERVER_HOST "rm -rf /var/www/office4ai/word/releases/20260101-120000"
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
