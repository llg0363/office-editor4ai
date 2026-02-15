/**
 * 文件名: elementUpdate.ts
 * 描述: 元素位置/尺寸/旋转更新工具，对应 ppt:update:element 事件
 * 要求: PowerPointApi 1.10（rotation 可读写）
 */

export interface ElementUpdateOptions {
  elementId: string; // 要更新的元素 ID
  slideNumber?: number; // 幻灯片页码（从1开始），不填则使用当前页
  left?: number; // X 坐标（磅）
  top?: number; // Y 坐标（磅）
  width?: number; // 宽度（磅）
  height?: number; // 高度（磅）
  rotation?: number; // 旋转角度（度，0-360）
}

export interface ElementUpdateResult {
  success: boolean;
  message: string;
  elementId?: string;
  slideIndex?: number; // 0-based
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  rotation?: number;
}

/**
 * 更新元素的位置、尺寸和旋转角度
 * @param options 更新选项
 * @returns Promise<ElementUpdateResult>
 */
export async function updateElement(options: ElementUpdateOptions): Promise<ElementUpdateResult> {
  const { elementId, slideNumber } = options;

  if (!elementId) {
    return {
      success: false,
      message: "元素 ID 不能为空",
    };
  }

  // 检查是否有任何要更新的属性
  const hasUpdates =
    options.left !== undefined ||
    options.top !== undefined ||
    options.width !== undefined ||
    options.height !== undefined ||
    options.rotation !== undefined;

  if (!hasUpdates) {
    return {
      success: false,
      message: "至少需要提供一个要更新的属性（left/top/width/height/rotation）",
    };
  }

  try {
    let result: ElementUpdateResult = {
      success: false,
      message: "",
    };

    await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load("items");
      await context.sync();

      // 确定要操作的幻灯片
      let targetSlide: PowerPoint.Slide;
      let slideIndex: number;

      if (slideNumber !== undefined) {
        slideIndex = slideNumber - 1;
        if (slideIndex < 0 || slideIndex >= slides.items.length) {
          throw new Error(`页码 ${slideNumber} 不存在，总共有 ${slides.items.length} 页`);
        }
        targetSlide = slides.items[slideIndex];
      } else {
        const selectedSlides = context.presentation.getSelectedSlides();
        selectedSlides.load("items");
        await context.sync();

        if (selectedSlides.items.length === 0) {
          throw new Error("没有选中的幻灯片");
        }
        targetSlide = selectedSlides.items[0];

        // 查找当前幻灯片索引
        targetSlide.load("id");
        await context.sync();
        const targetId = targetSlide.id;
        slideIndex = slides.items.findIndex((s) => s.id === targetId);
      }

      // 加载所有形状
      const shapes = targetSlide.shapes;
      shapes.load("items");
      await context.sync();

      // 查找目标元素
      for (const shape of shapes.items) {
        shape.load("id");
      }
      await context.sync();

      let targetShape: PowerPoint.Shape | null = null;
      for (const shape of shapes.items) {
        if (shape.id === elementId) {
          targetShape = shape;
          break;
        }
      }

      if (!targetShape) {
        throw new Error(`未找到 ID 为 ${elementId} 的元素`);
      }

      // 更新属性
      if (options.left !== undefined) {
        targetShape.left = options.left;
      }
      if (options.top !== undefined) {
        targetShape.top = options.top;
      }
      if (options.width !== undefined) {
        targetShape.width = options.width;
      }
      if (options.height !== undefined) {
        targetShape.height = options.height;
      }
      // rotation 属于 PowerPointApi 1.10，当前类型定义未包含，使用类型断言
      if (options.rotation !== undefined) {
        (targetShape as unknown as { rotation: number }).rotation = options.rotation;
      }

      await context.sync();

      // 读取更新后的实际值
      targetShape.load("left,top,width,height");
      await context.sync();

      // 读取 rotation（类型定义未包含，安全读取）
      let actualRotation = 0;
      try {
        targetShape.load("rotation" as never);
        await context.sync();
        actualRotation = (targetShape as unknown as { rotation: number }).rotation ?? 0;
      } catch {
        // rotation API 不可用时返回 0
      }

      result = {
        success: true,
        message: "元素更新成功",
        elementId,
        slideIndex,
        left: targetShape.left,
        top: targetShape.top,
        width: targetShape.width,
        height: targetShape.height,
        rotation: actualRotation,
      };
    });

    return result;
  } catch (error) {
    console.error("更新元素失败:", error);
    return {
      success: false,
      message: error instanceof Error ? error.message : "未知错误",
      elementId,
    };
  }
}
