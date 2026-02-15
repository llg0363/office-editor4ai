/**
 * slideGoto.ts
 *
 * Go-to-slide tool - navigates to a specific slide by 0-based index
 * using PowerPoint's setSelectedSlides API.
 */

export interface GotoSlideResult {
  success: boolean;
  message: string;
  slideIndex?: number;
}

/**
 * Navigate to the specified slide.
 *
 * @param slideIndex - 0-based slide index
 * @returns The index of the slide navigated to
 */
export async function gotoSlide(slideIndex: number): Promise<GotoSlideResult> {
  if (!Number.isInteger(slideIndex) || slideIndex < 0) {
    return {
      success: false,
      message: `slideIndex 必须是非负整数，收到: ${slideIndex}`,
    };
  }

  try {
    await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load("items");
      await context.sync();

      const totalSlides = slides.items.length;

      if (slideIndex >= totalSlides) {
        throw new Error(
          `slideIndex ${slideIndex} 超出范围，当前共有 ${totalSlides} 张幻灯片（有效范围: 0-${totalSlides - 1}）`
        );
      }

      const targetSlide = slides.items[slideIndex];
      targetSlide.load("id");
      await context.sync();

      context.presentation.setSelectedSlides([targetSlide.id]);
      await context.sync();
    });

    return {
      success: true,
      message: `成功跳转到第 ${slideIndex} 张幻灯片`,
      slideIndex,
    };
  } catch (error) {
    console.error("跳转幻灯片失败:", error);
    return {
      success: false,
      message: error instanceof Error ? error.message : "未知错误",
    };
  }
}
