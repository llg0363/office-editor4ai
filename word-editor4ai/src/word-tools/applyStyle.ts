/**
 * Word Apply Style Tool
 *
 * Provides functionality to apply Word styles to document content.
 *
 * @module word-tools/applyStyle
 */

import type {
  BookmarkLocator,
  ContentControlLocator,
  HeadingLocator,
  ParagraphLocator,
  RangeLocator,
  SectionLocator,
} from "./types";

/**
 * Options for applying a style
 */
export interface ApplyStyleOptions {
  /** Name of the style to apply */
  styleName: string;
  /** Target for applying the style: selection or paragraph (default: selection) */
  target?: "selection" | "paragraph";
  /** Optional locator to specify a range (overrides target) */
  locator?: RangeLocator;
}

/**
 * Result of applying a style
 */
export interface ApplyStyleResult {
  /** Whether the style was successfully applied */
  success: boolean;
  /** Number of paragraphs/objects affected */
  appliedCount: number;
  /** Optional message (e.g., error details) */
  message?: string;
}

/**
 * Applies a Word style to the specified target in the document.
 *
 * @param options - Options for applying the style
 * @returns Promise resolving to the result of the operation
 *
 * @throws {Error} If the Word API call fails or style is not found
 *
 * @remarks
 * This function uses the Word JavaScript API to apply styles to document content.
 * It can apply styles to the current selection or to a specific range.
 *
 * @example
 * ```typescript
 * // Apply style to current selection
 * const result = await applyStyle({
 *   styleName: "Heading 1",
 *   target: "selection"
 * });
 *
 * // Apply style to first paragraph
 * const result = await applyStyle({
 *   styleName: "Normal",
 *   target: "paragraph",
 *   locator: { type: "paragraph", startIndex: 0 }
 * });
 * ```
 *
 * @see [Range.style property](https://learn.microsoft.com/en-us/javascript/api/word/word.range#word-word-range-style)
 * @see [Paragraph.style property](https://learn.microsoft.com/en-us/javascript/api/word/word.paragraph#word-word-paragraph-style)
 */
export async function applyStyle(options: ApplyStyleOptions): Promise<ApplyStyleResult> {
  const { styleName, target = "selection", locator } = options;

  // Validate parameters
  if (!styleName || styleName.trim().length === 0) {
    throw new Error("styleName cannot be empty");
  }

  try {
    return await Word.run(async (context) => {
      // Check if style exists
      const style = context.document.getStyles().getByNameOrNullObject(styleName);
      style.load("isNullObject");
      await context.sync();

      if (style.isNullObject) {
        return {
          success: false,
          appliedCount: 0,
          message: `Style '${styleName}' not found in the document`,
        };
      }

      let appliedCount = 0;

      // If locator is provided, use it instead of target
      if (locator) {
        const range = await getRangeByLocator(context, locator);

        if (locator.type === "paragraph") {
          // For paragraph locator, apply to paragraphs
          const paragraphs = context.document.body.paragraphs;
          paragraphs.load("items");
          await context.sync();

          const { startIndex, endIndex = startIndex } = locator as ParagraphLocator;
          const targetParagraphs = paragraphs.items.slice(startIndex, endIndex + 1);

          for (const paragraph of targetParagraphs) {
            paragraph.style = styleName;
            appliedCount++;
          }
        } else {
          // For other locators, apply to the range
          range.style = styleName;
          appliedCount = 1;
        }
      } else if (target === "selection") {
        // Apply to current selection
        const selection = context.document.getSelection();
        selection.style = styleName;
        appliedCount = 1;
      } else if (target === "paragraph") {
        // Apply to the paragraph containing the selection
        const selection = context.document.getSelection();
        const paragraph = selection.paragraphs.getFirst();
        paragraph.style = styleName;
        appliedCount = 1;
      }

      await context.sync();

      return {
        success: true,
        appliedCount,
      };
    });
  } catch (error) {
    const errorMessage = error instanceof Error ? error.message : String(error);
    throw new Error(`Failed to apply style '${styleName}': ${errorMessage}`);
  }
}

/**
 * Helper function to get a range by locator
 * (This is a simplified version - the full implementation would be in a separate utility)
 */
async function getRangeByLocator(
  context: Word.RequestContext,
  locator: RangeLocator
): Promise<Word.Range> {
  switch (locator.type) {
    case "bookmark": {
      // BookmarkCollection has items array, need to find by name
      try {
        const bookmarks = context.document.bookmarks;
        bookmarks.load("items");
        await context.sync();

        const bookmarkName = (locator as BookmarkLocator).name;
        let foundBookmark: Word.Bookmark | undefined;

        for (const bookmark of bookmarks.items) {
          bookmark.load("name");
        }
        await context.sync();

        for (const bookmark of bookmarks.items) {
          if (bookmark.name === bookmarkName) {
            foundBookmark = bookmark;
            break;
          }
        }

        if (!foundBookmark) {
          throw new Error(`Bookmark '${bookmarkName}' not found`);
        }

        foundBookmark.load("range");
        await context.sync();
        return foundBookmark.range;
      } catch {
        throw new Error(`Bookmark '${(locator as BookmarkLocator).name}' not found`);
      }
    }

    case "heading": {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items");
      await context.sync();

      // Find heading by level and/or text
      const level = (locator as HeadingLocator).level;
      const index = (locator as HeadingLocator).index || 0;

      let matchCount = 0;
      for (const paragraph of paragraphs.items) {
        paragraph.load(["style", "text"]);
      }
      await context.sync();

      for (const paragraph of paragraphs.items) {
        if (paragraph.style && paragraph.style.includes(`Heading ${level}`)) {
          if (matchCount === index) {
            return paragraph.getRange();
          }
          matchCount++;
        }
      }

      throw new Error(`Heading level ${level} at index ${index} not found`);
    }

    case "paragraph": {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items");
      await context.sync();

      const { startIndex, endIndex = startIndex } = locator as ParagraphLocator;
      const firstParagraph = paragraphs.items[startIndex];
      const lastParagraph = paragraphs.items[endIndex];

      if (!firstParagraph || !lastParagraph) {
        throw new Error(`Paragraph index out of range`);
      }

      // Get ranges and load them before calling expandTo
      const firstRange = firstParagraph.getRange();
      const lastRange = lastParagraph.getRange();
      firstRange.load("isEmpty");
      lastRange.load("isEmpty");
      await context.sync();

      return firstRange.expandTo(lastRange);
    }

    case "section": {
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();

      const { index } = locator as SectionLocator;
      const section = sections.items[index];

      if (!section) {
        throw new Error(`Section ${index} not found`);
      }

      return section.body.getRange();
    }

    case "contentControl": {
      const contentControls = context.document.contentControls;
      contentControls.load("items");
      await context.sync();

      const { title, tag, index = 0 } = locator as ContentControlLocator;

      const matchedControls: Word.ContentControl[] = [];

      // load() only accepts one parameter (property names as string or object)
      for (const control of contentControls.items) {
        control.load(["title", "tag"]);
      }
      await context.sync();

      for (const control of contentControls.items) {
        if (title && control.title !== title) continue;
        if (tag && control.tag !== tag) continue;
        matchedControls.push(control);
      }

      if (matchedControls.length === 0) {
        throw new Error(`Content control not found`);
      }

      const targetControl = matchedControls[Math.min(index, matchedControls.length - 1)];
      return targetControl.getRange();
    }

    default: {
      // Type assertion for exhaustive check (TypeScript narrows to 'never' after all cases)
      throw new Error(`Unsupported locator type: ${(locator as RangeLocator).type}`);
    }
  }
}
