/**
 * PPT Document URI 稳定性管理模块
 *
 * 采用分层降级策略（Priority Fallback Strategy）：
 * 1. 尝试 Office.context.document.url（可能返回 OneDrive URL）
 * 2. 降级到 sessionStorage 缓存
 * 3. 降级到生成新的 session URI
 *
 * @module socketio/utils/document-uri
 */

/**
 * sessionStorage 存储键名
 */
const STORAGE_KEY = "office4ai:ppt:documentUri";

/**
 * Document URI 缓存结构
 */
interface DocumentUriCache {
  uri: string;
  source: "url" | "session";
  createdAt: number;
}

/**
 * 获取稳定的文档 URI
 *
 * @returns 返回稳定的文档 URI
 */
export async function getStableDocumentUri(): Promise<string> {
  // 步骤 1: 尝试从 Office.context.document.url 获取
  const documentUrl = getDocumentUrl();

  if (documentUrl) {
    const uri = filePathToFileUri(documentUrl);
    cacheDocumentUri(uri, "url");
    return uri;
  }

  // 步骤 2: 尝试从 sessionStorage 读取缓存
  const cached = getCachedDocumentUri();
  if (cached) {
    return cached.uri;
  }

  // 步骤 3: 生成新的会话级 URI
  const sessionUri = generateSessionUri();

  // 步骤 4: 缓存并返回
  cacheDocumentUri(sessionUri, "session");
  return sessionUri;
}

/**
 * 从 Office.context.document.url 获取文档 URL
 *
 * PowerPoint Office.js API 没有 fullName 属性，
 * 使用 Office.context.document.url 作为替代。
 *
 * @returns 文档 URL，如果获取失败返回 null
 */
function getDocumentUrl(): string | null {
  try {
    // Office.context.document.url 在 PowerPoint 中可用
    const url = Office?.context?.document?.url;
    if (url && typeof url === "string" && url.trim()) {
      return url.trim();
    }
    return null;
  } catch (error) {
    console.debug("Failed to get document URL from Office.context:", error);
    return null;
  }
}

/**
 * 从 sessionStorage 获取缓存的 URI
 */
function getCachedDocumentUri(): DocumentUriCache | null {
  try {
    const raw = sessionStorage.getItem(STORAGE_KEY);
    if (!raw) {
      return null;
    }

    const cached: DocumentUriCache = JSON.parse(raw);
    if (!cached.uri || !cached.source) {
      sessionStorage.removeItem(STORAGE_KEY);
      return null;
    }

    return cached;
  } catch (error) {
    try {
      sessionStorage.removeItem(STORAGE_KEY);
    } catch {
      // sessionStorage unavailable, ignore
    }
    console.debug("Failed to read from sessionStorage:", error);
    return null;
  }
}

/**
 * 缓存 documentUri 到 sessionStorage
 */
function cacheDocumentUri(uri: string, source: "url" | "session"): void {
  try {
    const cache: DocumentUriCache = {
      uri,
      source,
      createdAt: Date.now(),
    };
    sessionStorage.setItem(STORAGE_KEY, JSON.stringify(cache));
  } catch (error) {
    console.debug("Failed to cache to sessionStorage:", error);
  }
}

/**
 * 将文件路径转换为 file:/// URI
 *
 * 转换规则:
 * - 已经是 file:/// 格式 → 原样返回
 * - 已经是 http(s):// 格式（OneDrive URL）→ 原样返回
 * - Windows: C:\Users\xxx\doc.pptx → file:///C:/Users/xxx/doc.pptx
 * - macOS/Linux: /Users/xxx/doc.pptx → file:///Users/xxx/doc.pptx
 */
function filePathToFileUri(filePath: string): string {
  // 已经是 URI 格式，原样返回
  if (
    filePath.startsWith("file:///") ||
    filePath.startsWith("http://") ||
    filePath.startsWith("https://")
  ) {
    return filePath;
  }

  // 将 Windows 反斜线替换为正斜线
  const normalized = filePath.replace(/\\/g, "/");

  // 绝对路径: /Users/... → file:///Users/...
  if (normalized.startsWith("/")) {
    return `file://${normalized}`;
  }

  // Windows 盘符路径: C:/... → file:///C:/...
  return `file:///${normalized}`;
}

/**
 * 生成会话级 URI
 *
 * 格式: ppt:session-{uuid}
 */
function generateSessionUri(): string {
  const sessionId = crypto.randomUUID();
  return `ppt:session-${sessionId}`;
}
