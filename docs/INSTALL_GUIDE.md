# Office4AI for Word - 内测安装指南

## 前置条件

- Microsoft Word（桌面版，Microsoft 365 或 Office 2019+）
- 本地需运行 Office4AI 后端服务（`https://127.0.0.1:4443`）

### 信任本地 HTTPS 证书

首次使用前，需要让系统信任本地后端的自签名证书：

1. 用浏览器打开 `https://127.0.0.1:4443`
2. 浏览器会提示"连接不安全"，点击 **高级** → **继续前往**
3. 或者将本地服务的 CA 证书添加到系统信任存储（一劳永逸）

---

## 方式一：手动上传 Manifest（推荐）

最简单的安装方式，适合快速体验。

### 第 1 步：下载 Manifest 文件

点击下载：[word-manifest.xml](https://office4ai.turingfocus.cn/manifests/word-manifest.xml)

或在终端中执行：
```bash
curl -O https://office4ai.turingfocus.cn/manifests/word-manifest.xml
```

### 第 2 步：安装到 Word

#### macOS

1. 打开 **Word**
2. 点击菜单栏 **插入** → **加载项** → **我的加载项**
3. 点击左下角 **上传我的加载项**
4. 选择刚下载的 `word-manifest.xml` 文件
5. 点击 **上传**

#### Windows

1. 打开 **Word**
2. 点击 **插入** → **获取加载项**（或 **Office 加载项**）
3. 点击左上角 **上传我的加载项**
4. 选择 **浏览**，找到下载的 `word-manifest.xml` 文件
5. 点击 **上传**

### 第 3 步：使用

安装成功后，在 **开始** 选项卡中会出现 **Office4AI** 按钮，点击即可打开侧边栏。

> **注意**：每次 manifest 更新后需要重新下载并上传。

---

## 方式二：Trusted Catalog（推荐长期使用）

配置一次后，Word 会自动加载最新版本的加载项，无需反复下载。

### macOS

#### 第 1 步：配置 Trusted Catalog

关闭 Word，打开 **终端**，执行：

```bash
defaults write com.microsoft.Word SharedCatalogs -array-add '{
  "Url" = "https://office4ai.turingfocus.cn/manifests/";
  "Name" = "Office4AI";
}'
```

> 如果需要移除该 Catalog，执行：
> ```bash
> defaults delete com.microsoft.Word SharedCatalogs
> ```

#### 第 2 步：安装加载项

1. 打开 **Word**
2. 点击 **插入** → **加载项** → **我的加载项**
3. 点击右上角 **共享文件夹** 标签
4. 找到 **Office4AI for Word**，点击 **添加**

### Windows

#### 第 1 步：配置 Trusted Catalog

1. 打开 **Word** → **文件** → **选项**
2. 选择左侧 **信任中心** → 点击 **信任中心设置**
3. 选择左侧 **受信任的加载项目录**
4. 在 **目录 URL** 中输入：
   ```
   https://office4ai.turingfocus.cn/manifests/
   ```
5. 点击 **添加目录**
6. 勾选新添加目录旁边的 **在菜单中显示** 复选框
7. 点击 **确定** → **确定**
8. **关闭并重新打开 Word**

#### 第 2 步：安装加载项

1. 打开 **Word**
2. 点击 **插入** → **获取加载项**（或 **Office 加载项**）
3. 点击 **共享文件夹** 标签
4. 找到 **Office4AI for Word**，点击 **添加**

### 第 3 步：使用

安装成功后，在 **开始** 选项卡中会出现 **Office4AI** 按钮，点击即可打开侧边栏。

> **优势**：后续版本更新后，重启 Word 即可自动加载最新版本，无需手动操作。

---

## 常见问题

### 加载项按钮不显示

- 关闭 Word，清除 Office 缓存后重启：
  - **macOS**：终端执行 `rm -rf ~/Library/Containers/com.microsoft.Word/Data/Library/Application\ Support/Microsoft/Office/16.0/Wef`
  - **Windows**：删除 `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`
- 重新打开 Word

### 侧边栏打开后显示空白

- 确认本地后端服务已启动（`https://127.0.0.1:4443`）
- 检查是否已信任本地 HTTPS 证书（见前置条件）
- 打开 Word 开发者工具（F12 或右键侧边栏 → 检查元素）查看控制台错误

### Trusted Catalog 中看不到加载项

- 确认 Catalog URL 末尾有 `/`：`https://office4ai.turingfocus.cn/manifests/`
- Windows 用户确认已勾选 **在菜单中显示**
- 关闭 Word 并完全重启

### "此加载项不受信任" 提示

- 这是正常的内测提示，点击 **信任此加载项** 继续
- 上架 Office 应用商店后此提示会消失

---

## 相关链接

| 资源 | 地址 |
|------|------|
| Manifest 下载 | https://office4ai.turingfocus.cn/manifests/word-manifest.xml |
| Trusted Catalog URL | https://office4ai.turingfocus.cn/manifests/ |
| Add-in 首页 | https://office4ai.turingfocus.cn/word/taskpane.html |
