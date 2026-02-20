/**
 * 文件名: imageConversion.ts
 * 描述: 图片格式转换工具，使用浏览器 Canvas API 实现 PNG→JPEG 转换
 *
 * PowerPoint.js API (slide.getImageAsBase64()) 固定返回 PNG 格式，
 * 本模块提供 PNG→JPEG 转换能力以支持 OASP 协议的 format/quality 选项。
 */

/** 图片格式类型 */
export type ImageFormat = "png" | "jpeg";

/** 图片转换选项 */
export interface ImageConversionOptions {
  /** 目标格式，默认 "png"（不转换） */
  format?: ImageFormat;
  /** JPEG 质量 (0-100)，仅在 format="jpeg" 时生效，默认 85 */
  quality?: number;
}

/**
 * 将 PNG Base64 数据转换为 JPEG 格式
 *
 * 使用浏览器原生 Canvas API 实现转换：
 * 1. 创建 Image 加载 PNG 数据
 * 2. 绘制到 Canvas（填充白色背景，因为 JPEG 不支持透明通道）
 * 3. 导出为 JPEG Base64
 *
 * @param pngBase64 PNG 格式的 Base64 编码数据（不包含 data URL 前缀）
 * @param quality JPEG 质量 (0-100)，默认 85
 * @returns JPEG 格式的 Base64 编码数据（不包含 data URL 前缀）
 */
export function convertPngBase64ToJpeg(pngBase64: string, quality: number = 85): Promise<string> {
  // 钳制 quality 到 0-100 范围
  const clampedQuality = Math.max(0, Math.min(100, quality));
  const canvasQuality = clampedQuality / 100;

  return new Promise<string>((resolve, reject) => {
    const img = new Image();

    img.onload = () => {
      try {
        const canvas = document.createElement("canvas");
        canvas.width = img.width;
        canvas.height = img.height;

        const ctx = canvas.getContext("2d");
        if (!ctx) {
          reject(new Error("Failed to get canvas 2d context"));
          return;
        }

        // JPEG 不支持透明通道，先填充白色背景
        ctx.fillStyle = "#FFFFFF";
        ctx.fillRect(0, 0, canvas.width, canvas.height);

        // 绘制图片
        ctx.drawImage(img, 0, 0);

        // 导出为 JPEG，提取纯 Base64（去掉 data:image/jpeg;base64, 前缀）
        const dataUrl = canvas.toDataURL("image/jpeg", canvasQuality);
        const base64 = dataUrl.replace(/^data:image\/jpeg;base64,/, "");

        resolve(base64);
      } catch (error) {
        reject(new Error(`Image conversion failed: ${(error as Error).message}`));
      }
    };

    img.onerror = () => {
      reject(new Error("Failed to load PNG image for conversion"));
    };

    // 加载 PNG 数据
    img.src = `data:image/png;base64,${pngBase64}`;
  });
}

/**
 * 根据选项决定是否需要转换图片格式
 *
 * - format="png" 或未指定：直接返回原始 PNG 数据
 * - format="jpeg"：调用 convertPngBase64ToJpeg 进行转换
 *
 * @param pngBase64 PNG 格式的 Base64 编码数据
 * @param options 转换选项
 * @returns 转换后的 Base64 数据和实际格式
 */
export async function convertImageIfNeeded(
  pngBase64: string,
  options?: ImageConversionOptions
): Promise<{ imageBase64: string; format: ImageFormat }> {
  const format = options?.format ?? "png";

  if (format === "png") {
    return { imageBase64: pngBase64, format: "png" };
  }

  const jpegBase64 = await convertPngBase64ToJpeg(pngBase64, options?.quality);
  return { imageBase64: jpegBase64, format: "jpeg" };
}
