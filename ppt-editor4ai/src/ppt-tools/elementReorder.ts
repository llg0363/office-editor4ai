/**
 * 文件名: elementReorder.ts
 * 描述: 元素层叠顺序调整工具，对应 ppt:reorder:element 事件
 * 要求: PowerPointApi 1.8（shape.setZOrder + shape.zOrderPosition）
 */

/**
 * Z 轴操作类型
 * OASP 协议使用 camelCase，PowerPoint API 使用 PascalCase
 */
export type ReorderAction = "bringToFront" | "sendToBack" | "bringForward" | "sendBackward";

export interface ElementReorderOptions {
  elementId: string; // 要调整的元素 ID
  slideNumber?: number; // 幻灯片页码（从1开始），不填则使用当前页
  action: ReorderAction; // 调整动作
}

export interface ElementReorderResult {
  success: boolean;
  message: string;
  elementId?: string;
  slideIndex?: number; // 0-based
  zOrder?: number; // 调整后的层叠顺序值
}

/**
 * OASP camelCase → PowerPoint API PascalCase 映射
 */
const ACTION_MAP: Record<ReorderAction, PowerPoint.ShapeZOrder> = {
  bringToFront: "BringToFront" as PowerPoint.ShapeZOrder,
  sendToBack: "SendToBack" as PowerPoint.ShapeZOrder,
  bringForward: "BringForward" as PowerPoint.ShapeZOrder,
  sendBackward: "SendBackward" as PowerPoint.ShapeZOrder,
};

/**
 * 调整元素的层叠顺序
 * @param options 调整选项
 * @returns Promise<ElementReorderResult>
 */
export async function reorderElement(
  options: ElementReorderOptions
): Promise<ElementReorderResult> {
  const { elementId, slideNumber, action } = options;

  if (!elementId) {
    return {
      success: false,
      message: "元素 ID 不能为空",
    };
  }

  if (!action || !ACTION_MAP[action]) {
    return {
      success: false,
      message: `无效的操作类型: ${action}，支持: bringToFront, sendToBack, bringForward, sendBackward`,
    };
  }

  try {
    let result: ElementReorderResult = {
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

      // 执行 Z 轴调整
      const apiAction = ACTION_MAP[action];
      targetShape.setZOrder(apiAction);
      await context.sync();

      // 读取调整后的 zOrderPosition
      targetShape.load("zOrderPosition");
      await context.sync();

      result = {
        success: true,
        message: `元素层叠顺序调整成功 (${action})`,
        elementId,
        slideIndex,
        zOrder: targetShape.zOrderPosition,
      };
    });

    return result;
  } catch (error) {
    console.error("调整元素层叠顺序失败:", error);
    return {
      success: false,
      message: error instanceof Error ? error.message : "未知错误",
      elementId,
    };
  }
}
