# Office4AI - 内测安装指南

## 支持的应用

| 应用 | Latest Manifest | 版本列表 |
|------|----------------|---------|
| **Word** | [word-manifest.xml](https://office4ai.turingfocus.cn/manifests/word-manifest.xml) | [查看](https://office4ai.turingfocus.cn/versions.html) |
| **Excel** | [excel-manifest.xml](https://office4ai.turingfocus.cn/manifests/excel-manifest.xml) | [查看](https://office4ai.turingfocus.cn/versions.html) |
| **PowerPoint** | [ppt-manifest.xml](https://office4ai.turingfocus.cn/manifests/ppt-manifest.xml) | [查看](https://office4ai.turingfocus.cn/versions.html) |

> 以下以 Word 为例说明安装步骤，Excel 和 PowerPoint 操作相同，只需替换对应的 manifest 文件。

## 前置条件

- Microsoft Word / Excel / PowerPoint（桌面版，Microsoft 365 或 Office 2019+）
- 本地需运行 Office4AI 后端服务（`https://127.0.0.1:4443`）

### 信任本地 HTTPS 证书

首次使用前，需要让系统信任本地后端的自签名证书：

1. 用浏览器打开 `https://127.0.0.1:4443`
2. 浏览器会提示"连接不安全"，点击 **高级** → **继续前往**
3. 或者将本地服务的 CA 证书添加到系统信任存储（一劳永逸）

---

## 版本选择

Office4AI 支持多版本共存。每个版本的加载项对应特定的后端 AI 客户端版本，请根据后端要求选择对应版本。

- **Latest（推荐）**：始终指向最新版本，适合大多数用户
- **指定版本**：安装特定版本（如 v0.0.1），适合需要与特定后端版本配合的场景

### 查看可用版本

访问 [版本列表页](https://office4ai.turingfocus.cn/versions.html) 查看所有已部署版本，并下载对应的 manifest 文件。

### 版本化 Manifest 命名规则

| 类型 | URL 格式 | 示例 |
|------|---------|------|
| Latest | `word-manifest.xml` | [下载](https://office4ai.turingfocus.cn/manifests/word-manifest.xml) |
| 指定版本 | `word-manifest-v{版本号}.xml` | [v0.0.1](https://office4ai.turingfocus.cn/manifests/word-manifest-v0.0.1.xml) |

---

## 方式一：手动上传 Manifest（推荐）

最简单的安装方式，适合快速体验。**支持安装指定版本。**

### 第 1 步：下载 Manifest 文件

**安装最新版本：**

点击下载：[word-manifest.xml](https://office4ai.turingfocus.cn/manifests/word-manifest.xml)

**安装指定版本（如 v0.0.1）：**

访问 [版本列表页](https://office4ai.turingfocus.cn/versions.html)，点击对应版本的 Manifest 下载链接。

或在终端中执行：
```bash
# Latest
curl -O https://office4ai.turingfocus.cn/manifests/word-manifest.xml

# 指定版本
curl -O https://office4ai.turingfocus.cn/manifests/word-manifest-v0.0.1.xml
```

### 第 2 步：安装到 Word

#### macOS

1. 打开 **Word**
2. 点击菜单栏 **插入** → **加载项** → **我的加载项**
3. 点击左下角 **上传我的加载项**
4. 选择刚下载的 manifest 文件
5. 点击 **上传**

#### Windows

1. 打开 **Word**
2. 点击 **插入** → **获取加载项**（或 **Office 加载项**）
3. 点击左上角 **上传我的加载项**
4. 选择 **浏览**，找到下载的 manifest 文件
5. 点击 **上传**

### 第 3 步：使用

安装成功后，在 **开始** 选项卡中会出现 **Office4AI** 按钮，点击即可打开侧边栏。

> **切换版本**：下载目标版本的 manifest，重新上传即可覆盖。

---

## 方式二：Trusted Catalog（推荐长期使用）

配置一次后，Word 会自动加载最新版本的加载项，无需反复下载。

> **注意**：Trusted Catalog 始终加载 **latest 版本**。如需安装指定版本，请使用方式一（手动上传）。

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

> **Excel / PowerPoint** 同理，将 `com.microsoft.Word` 替换为：
> - Excel: `com.microsoft.Excel`
> - PowerPoint: `com.microsoft.Powerpoint`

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

> 此 Catalog 同时包含 Word、Excel、PowerPoint 的 manifest，在各应用中都能看到对应的加载项。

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

### 如何确认当前安装的版本

- 打开侧边栏后，查看页面底部或关于信息中的版本号
- 或对比 manifest 中的 URL 路径：`/word/v0.0.1/` 表示 v0.0.1 版本，`/word/` 表示 latest

---

## 相关链接

| 资源 | 地址 |
|------|------|
| 版本列表 | https://office4ai.turingfocus.cn/versions.html |
| Word Manifest (latest) | https://office4ai.turingfocus.cn/manifests/word-manifest.xml |
| Excel Manifest (latest) | https://office4ai.turingfocus.cn/manifests/excel-manifest.xml |
| PPT Manifest (latest) | https://office4ai.turingfocus.cn/manifests/ppt-manifest.xml |
| Trusted Catalog URL | https://office4ai.turingfocus.cn/manifests/ |
