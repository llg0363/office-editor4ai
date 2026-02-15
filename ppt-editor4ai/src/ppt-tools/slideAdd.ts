/**
 * slideAdd.ts
 *
 * Add slide tool - adds a new slide to the presentation with optional
 * layout (by name) and insert position (0-based index).
 */

export interface AddSlideOptions {
  /** Insert position (0-based). Default: append to end */
  insertIndex?: number;
  /** Layout name to apply (matched against slideMaster layouts) */
  layout?: string;
}

export interface AddSlideResult {
  success: boolean;
  message: string;
  slideIndex?: number;
  slideId?: string;
}

/**
 * Add a new slide to the presentation.
 *
 * @param options - Optional insert index and layout name
 * @returns The index and ID of the newly created slide
 */
export async function addSlide(options: AddSlideOptions = {}): Promise<AddSlideResult> {
  const { insertIndex, layout } = options;

  try {
    let resultIndex = -1;
    let resultId = "";

    await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load("items");
      await context.sync();

      const totalSlides = slides.items.length;

      // Validate insertIndex if provided
      if (insertIndex !== undefined) {
        if (!Number.isInteger(insertIndex) || insertIndex < 0) {
          throw new Error(`insertIndex 必须是非负整数，收到: ${insertIndex}`);
        }
        if (insertIndex > totalSlides) {
          throw new Error(
            `insertIndex ${insertIndex} 超出范围，当前共有 ${totalSlides} 张幻灯片（有效范围: 0-${totalSlides}）`
          );
        }
      }

      // Find layout by name if specified
      let targetLayout: PowerPoint.SlideLayout | null = null;

      if (layout) {
        const slideMasters = context.presentation.slideMasters;
        slideMasters.load("items");
        await context.sync();

        for (const master of slideMasters.items) {
          master.layouts.load("items");
        }
        await context.sync();

        for (const master of slideMasters.items) {
          for (const l of master.layouts.items) {
            l.load("id,name");
          }
        }
        await context.sync();

        for (const master of slideMasters.items) {
          for (const l of master.layouts.items) {
            if (l.name === layout) {
              targetLayout = l;
              break;
            }
          }
          if (targetLayout) break;
        }

        if (!targetLayout) {
          throw new Error(`未找到名为 "${layout}" 的版式`);
        }
      }

      // Add new slide
      if (targetLayout) {
        slides.add({ layoutId: targetLayout.id });
      } else {
        slides.add();
      }
      await context.sync();

      // Reload to get new slide info
      slides.load("items");
      await context.sync();

      const newSlide = slides.items[slides.items.length - 1];
      newSlide.load("id");
      await context.sync();

      // Move to insertIndex if not appending to end
      if (insertIndex !== undefined && insertIndex < slides.items.length - 1) {
        newSlide.moveTo(insertIndex);
        await context.sync();

        resultIndex = insertIndex;
      } else {
        resultIndex = slides.items.length - 1;
      }

      resultId = newSlide.id;
    });

    return {
      success: true,
      message: `成功添加幻灯片到位置 ${resultIndex}`,
      slideIndex: resultIndex,
      slideId: resultId,
    };
  } catch (error) {
    console.error("添加幻灯片失败:", error);
    return {
      success: false,
      message: error instanceof Error ? error.message : "未知错误",
    };
  }
}
