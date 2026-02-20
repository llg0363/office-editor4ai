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
  TextFormatExtended,
} from "./types";
import { applyStyleToRange, applyStyleToParagraph } from "./styleUtils";

/**
 * Options for applying a style or format
 */
export interface ApplyStyleOptions {
  /** Name of the Word style to apply (e.g., "Heading 1", "Normal") */
  styleName?: string;
  /** Direct formatting to apply (bold, italic, fontSize, fontName, color, etc.) */
  format?: TextFormatExtended;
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
 * Applies a Word style or direct formatting to the specified target in the document.
 *
 * @param options - Options for applying the style or format
 * @returns Promise resolving to the result of the operation
 *
 * @throws {Error} If the Word API call fails or parameters are invalid
 *
 * @remarks
 * This function uses the Word JavaScript API to apply styles or direct formatting to document content.
 * It can apply styles/formatting to the current selection or to a specific range.
 *
 * Priority: format takes precedence over styleName if both are provided.
 *
 * @example
 * ```typescript
 * // Apply Word style to current selection
 * const result = await applyStyle({
 *   styleName: "Heading 1",
 *   target: "selection"
 * });
 *
 * // Apply direct formatting
 * const result = await applyStyle({
 *   format: { bold: true, fontSize: 14, color: "#FF0000" },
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
 * @see [Range.font property](https://learn.microsoft.com/en-us/javascript/api/word/word.range#word-word-range-font)
 */
export async function applyStyle(options: ApplyStyleOptions): Promise<ApplyStyleResult> {
  const { styleName, format, target = "selection", locator } = options;

  // Validate parameters
  if (!styleName && !format) {
    throw new Error("Either styleName or format must be provided");
  }

  try {
    return await Word.run(async (context) => {
      // If styleName is provided, verify it exists
      if (styleName) {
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
            // Apply format or style to paragraph
            if (format) {
              await applyFormatToRange(paragraph.getRange(), format);
            } else if (styleName) {
              applyStyleToParagraph(paragraph, styleName);
            }
            appliedCount++;
          }
        } else {
          // For other locators, apply to the range
          if (format) {
            await applyFormatToRange(range, format);
          } else if (styleName) {
            applyStyleToRange(range, styleName);
          }
          appliedCount = 1;
        }
      } else if (target === "selection") {
        // Apply to current selection
        const selection = context.document.getSelection();

        if (format) {
          await applyFormatToRange(selection, format);
        } else if (styleName) {
          applyStyleToRange(selection, styleName);
        }
        appliedCount = 1;
      } else if (target === "paragraph") {
        // Apply to the paragraph containing the selection
        const selection = context.document.getSelection();
        const paragraph = selection.paragraphs.getFirst();

        if (format) {
          await applyFormatToRange(paragraph.getRange(), format);
        } else if (styleName) {
          applyStyleToParagraph(paragraph, styleName);
        }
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
    const targetDesc = styleName ? `style '${styleName}'` : "format";
    throw new Error(`Failed to apply ${targetDesc}: ${errorMessage}`);
  }
}

/**
 * Apply direct formatting to a range
 * @param range - The Word range to apply formatting to
 * @param format - The formatting to apply
 */
async function applyFormatToRange(range: Word.Range, format: TextFormatExtended): Promise<void> {
  const font = range.font;
  const {
    bold,
    italic,
    fontSize,
    fontName,
    color,
    underline,
    strikeThrough,
    superscript,
    subscript,
  } = format;

  // Apply font properties
  if (bold !== undefined) {
    font.bold = bold;
  }
  if (italic !== undefined) {
    font.italic = italic;
  }
  if (fontSize !== undefined) {
    font.size = fontSize;
  }
  if (fontName !== undefined) {
    font.name = fontName;
  }
  if (color !== undefined) {
    font.color = color;
  }
  if (underline !== undefined) {
    font.underline = underline;
  }
  if (strikeThrough !== undefined) {
    font.strikeThrough = strikeThrough;
  }
  if (superscript !== undefined) {
    font.superscript = superscript;
  }
  if (subscript !== undefined) {
    font.subscript = subscript;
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

      // Get ranges and expand
      const firstRange = firstParagraph.getRange();
      const lastRange = lastParagraph.getRange();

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
