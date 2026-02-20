/**
 * 文件名: imageConversion.test.ts
 * 描述: imageConversion 工具的单元测试 | Unit tests for imageConversion tool
 *
 * jsdom 不支持 Canvas，因此使用 mock Canvas/Image API 测试。
 */

import { describe, it, expect, beforeEach, vi } from "vitest";
import { convertPngBase64ToJpeg, convertImageIfNeeded } from "../../../src/ppt-tools/imageConversion";

// Mock Canvas/Image infrastructure
let mockDrawImage: ReturnType<typeof vi.fn>;
let mockFillRect: ReturnType<typeof vi.fn>;
let mockToDataURL: ReturnType<typeof vi.fn>;
let mockGetContext: ReturnType<typeof vi.fn>;
let mockCanvasElement: { width: number; height: number; getContext: ReturnType<typeof vi.fn>; toDataURL: ReturnType<typeof vi.fn> };

function setupCanvasMocks(options?: { contextFails?: boolean; toDataURLResult?: string }) {
  mockDrawImage = vi.fn();
  mockFillRect = vi.fn();
  mockToDataURL = vi.fn().mockReturnValue(
    options?.toDataURLResult ?? "data:image/jpeg;base64,mockJpegBase64Data"
  );

  const ctx = options?.contextFails
    ? null
    : {
        fillStyle: "",
        fillRect: mockFillRect,
        drawImage: mockDrawImage,
      };

  mockGetContext = vi.fn().mockReturnValue(ctx);

  mockCanvasElement = {
    width: 0,
    height: 0,
    getContext: mockGetContext,
    toDataURL: mockToDataURL,
  };

  // Mock document.createElement for "canvas"
  vi.spyOn(document, "createElement").mockImplementation((tag: string) => {
    if (tag === "canvas") {
      return mockCanvasElement as unknown as HTMLCanvasElement;
    }
    return document.createElement(tag);
  });
}

// Mock Image class
class MockImage {
  width = 100;
  height = 80;
  onload: (() => void) | null = null;
  onerror: (() => void) | null = null;
  private _src = "";

  get src() {
    return this._src;
  }

  set src(value: string) {
    this._src = value;
    // Trigger onload asynchronously
    if (this._shouldFail) {
      setTimeout(() => this.onerror?.(), 0);
    } else {
      setTimeout(() => this.onload?.(), 0);
    }
  }

  private _shouldFail = false;

  static _nextShouldFail = false;

  constructor() {
    this._shouldFail = MockImage._nextShouldFail;
    MockImage._nextShouldFail = false;
  }
}

describe("imageConversion 工具测试 | imageConversion Tool Tests", () => {
  beforeEach(() => {
    vi.restoreAllMocks();
    MockImage._nextShouldFail = false;
    // Install MockImage as global Image
    vi.stubGlobal("Image", MockImage);
  });

  describe("convertPngBase64ToJpeg", () => {
    it("应该正确将 PNG Base64 转换为 JPEG | should convert PNG Base64 to JPEG", async () => {
      setupCanvasMocks();

      const result = await convertPngBase64ToJpeg("mockPngBase64Data");

      expect(result).toBe("mockJpegBase64Data");
      expect(mockGetContext).toHaveBeenCalledWith("2d");
      expect(mockDrawImage).toHaveBeenCalled();
      expect(mockToDataURL).toHaveBeenCalledWith("image/jpeg", 0.85); // default quality
    });

    it("应该正确映射 quality 参数 (0-100 → 0-1) | should map quality 0-100 to 0-1", async () => {
      setupCanvasMocks();

      await convertPngBase64ToJpeg("mockPngBase64Data", 50);

      expect(mockToDataURL).toHaveBeenCalledWith("image/jpeg", 0.5);
    });

    it("应该正确处理 quality=0 | should handle quality=0", async () => {
      setupCanvasMocks();

      await convertPngBase64ToJpeg("mockPngBase64Data", 0);

      expect(mockToDataURL).toHaveBeenCalledWith("image/jpeg", 0);
    });

    it("应该正确处理 quality=100 | should handle quality=100", async () => {
      setupCanvasMocks();

      await convertPngBase64ToJpeg("mockPngBase64Data", 100);

      expect(mockToDataURL).toHaveBeenCalledWith("image/jpeg", 1);
    });

    it("应该钳制超范围的 quality 值 | should clamp out-of-range quality values", async () => {
      setupCanvasMocks();

      await convertPngBase64ToJpeg("mockPngBase64Data", 150);
      expect(mockToDataURL).toHaveBeenCalledWith("image/jpeg", 1);

      mockToDataURL.mockClear();

      await convertPngBase64ToJpeg("mockPngBase64Data", -50);
      expect(mockToDataURL).toHaveBeenCalledWith("image/jpeg", 0);
    });

    it("应该绘制白色背景 | should fill white background", async () => {
      setupCanvasMocks();

      await convertPngBase64ToJpeg("mockPngBase64Data");

      // fillRect should be called before drawImage (white background)
      expect(mockFillRect).toHaveBeenCalledWith(0, 0, 100, 80);
      // Verify the fill order: fillRect first, drawImage second
      const fillOrder = mockFillRect.mock.invocationCallOrder[0];
      const drawOrder = mockDrawImage.mock.invocationCallOrder[0];
      expect(fillOrder).toBeLessThan(drawOrder);
    });

    it("应该设置 canvas 尺寸与图片一致 | should set canvas size to match image", async () => {
      setupCanvasMocks();

      await convertPngBase64ToJpeg("mockPngBase64Data");

      expect(mockCanvasElement.width).toBe(100);
      expect(mockCanvasElement.height).toBe(80);
    });

    it("应该在 Image 加载失败时抛出错误 | should throw error when Image load fails", async () => {
      setupCanvasMocks();
      MockImage._nextShouldFail = true;

      await expect(convertPngBase64ToJpeg("badData")).rejects.toThrow(
        "Failed to load PNG image for conversion"
      );
    });

    it("应该在 canvas context 获取失败时抛出错误 | should throw error when canvas context fails", async () => {
      setupCanvasMocks({ contextFails: true });

      await expect(convertPngBase64ToJpeg("mockPngBase64Data")).rejects.toThrow(
        "Failed to get canvas 2d context"
      );
    });

    it("应该正确去除 data URL 前缀 | should strip data URL prefix from result", async () => {
      setupCanvasMocks({
        toDataURLResult: "data:image/jpeg;base64,ABCDEFGhijklmnop==",
      });

      const result = await convertPngBase64ToJpeg("mockPngBase64Data");

      expect(result).toBe("ABCDEFGhijklmnop==");
      expect(result).not.toContain("data:image");
    });
  });

  describe("convertImageIfNeeded", () => {
    it("应该在 format=png 时直接返回原始数据 | should return original data when format=png", async () => {
      const result = await convertImageIfNeeded("originalPngData", { format: "png" });

      expect(result).toEqual({
        imageBase64: "originalPngData",
        format: "png",
      });
    });

    it("应该在无 options 时默认返回 PNG | should default to PNG when no options provided", async () => {
      const result = await convertImageIfNeeded("originalPngData");

      expect(result).toEqual({
        imageBase64: "originalPngData",
        format: "png",
      });
    });

    it("应该在 format 未指定时默认返回 PNG | should default to PNG when format not specified", async () => {
      const result = await convertImageIfNeeded("originalPngData", {});

      expect(result).toEqual({
        imageBase64: "originalPngData",
        format: "png",
      });
    });

    it("应该在 format=jpeg 时调用转换 | should convert when format=jpeg", async () => {
      setupCanvasMocks();

      const result = await convertImageIfNeeded("originalPngData", {
        format: "jpeg",
        quality: 75,
      });

      expect(result.format).toBe("jpeg");
      expect(result.imageBase64).toBe("mockJpegBase64Data");
      expect(mockToDataURL).toHaveBeenCalledWith("image/jpeg", 0.75);
    });

    it("应该在 format=jpeg 且无 quality 时使用默认值 | should use default quality for jpeg without quality", async () => {
      setupCanvasMocks();

      const result = await convertImageIfNeeded("originalPngData", { format: "jpeg" });

      expect(result.format).toBe("jpeg");
      expect(mockToDataURL).toHaveBeenCalledWith("image/jpeg", 0.85);
    });
  });
});
