# 服务器初始化指南

> 以下操作仅在**首次部署前**执行一次。

---

## Step 1: 上传 SSL 证书

**本地证书位置**: `certs/office4ai_certs/office4ai.turingfocus.cn_other/`

```bash
# 在服务器上创建目录
ssh $DOCS_SERVER_HOST "mkdir -p /etc/ssl/office4ai.turingfocus.cn_other"

# 上传证书文件
scp certs/office4ai_certs/office4ai.turingfocus.cn_other/office4ai.turingfocus.cn_bundle.crt \
    $DOCS_SERVER_HOST:/etc/ssl/office4ai.turingfocus.cn_other/

scp certs/office4ai_certs/office4ai.turingfocus.cn_other/office4ai.turingfocus.cn.key \
    $DOCS_SERVER_HOST:/etc/ssl/office4ai.turingfocus.cn_other/

# 设置权限
ssh $DOCS_SERVER_HOST "chmod 644 /etc/ssl/office4ai.turingfocus.cn_other/*.crt && \
                       chmod 600 /etc/ssl/office4ai.turingfocus.cn_other/*.key"
```

---

## Step 2: 创建目录结构

```bash
ssh $DOCS_SERVER_HOST "mkdir -p /var/www/office4ai/{word,excel,ppt,manifests}"
```

> 注意：不再需要 `releases/` 子目录。版本目录直接以 `v{version}/` 形式存在于各项目目录下。

---

## Step 3: 配置 Nginx

Nginx 配置文件路径: `/etc/nginx/conf.d/office4ai.turingfocus.cn.conf`

**关键配置要点**:
- 每个项目有两个 location 块：版本化路径（`/word/v0.0.1/`）和 latest 路径（`/word/`）
- 版本化路径使用 `root` + `try_files`，latest 使用 `alias` 指向 `current` 符号链接
- `/manifests/` 目录开启 autoindex + CORS
- `/versions.html` 路由指向版本落地页
- HTML/XML 设置 `no-cache`，静态资源设置 30 天缓存
- 独立 SSL session cache（`Office4AISSL`），不影响其他站点

```bash
# 验证配置
ssh $DOCS_SERVER_HOST "nginx -t"

# 重载 Nginx
ssh $DOCS_SERVER_HOST "nginx -s reload"
```

---

## Step 4: 验证 DNS

```bash
# 确认 A 记录指向正确 IP
dig office4ai.turingfocus.cn +short
# 预期: 118.195.182.52

# 验证 HTTPS 可访问
curl -sI https://office4ai.turingfocus.cn/
# 预期: HTTP/2 200
```

---

## 验证清单

- [ ] SSL 证书已上传且权限正确（key: 600, crt: 644）
- [ ] 目录结构已创建（word/, excel/, ppt/, manifests/）
- [ ] Nginx 配置已部署且 `nginx -t` 通过
- [ ] Nginx 已重载
- [ ] DNS 解析正确
- [ ] HTTPS 访问正常（`curl -sI https://office4ai.turingfocus.cn/`）
