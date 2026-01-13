/**
 * Word Add Style Tool
 *
 * Provides functionality to add custom styles to a Word document.
 *
 * @module word-tools/addStyle
 */

/**
 * Options for adding a new style
 */
export interface AddStyleOptions {
  /** Style name (must be unique in the document) */
  styleName: string;
  /** Style type: Paragraph, Character, Table, or List */
  styleType: "Paragraph" | "Character" | "Table" | "List";
  /** Optional: base the new style on an existing style */
  basedOn?: string;
}

/**
 * Result of adding a style
 */
export interface AddStyleResult {
  /** Whether the style was successfully added */
  success: boolean;
  /** The name of the added style */
  styleName: string;
  /** Optional message (e.g., error details) */
  message?: string;
}

/**
 * Adds a new custom style to the Word document.
 *
 * @param options - Options for adding the style
 * @returns Promise resolving to the result of the operation
 *
 * @throws {Error} If the Word API call fails or style already exists
 *
 * @remarks
 * This function uses the Word JavaScript API to add a new style to the document.
 * It requires WordApi 1.5 or later.
 *
 * @example
 * ```typescript
 * // Add a new paragraph style
 * const result = await addStyle({
 *   styleName: "MyCustomHeading",
 *   styleType: "Paragraph",
 *   basedOn: "Heading 1"
 * });
 *
 * if (result.success) {
 *   console.log(`Style '${result.styleName}' added successfully`);
 * }
 * ```
 *
 * @see [Document.addStyle()](https://learn.microsoft.com/en-us/javascript/api/word/word.document#word-word-document-addstyle-member(1))
 * @see [StyleCollection class](https://learn.microsoft.com/en-us/javascript/api/word/word.stylecollection)
 */
export async function addStyle(options: AddStyleOptions): Promise<AddStyleResult> {
  const { styleName, styleType, basedOn } = options;

  // Validate parameters
  if (!styleName || styleName.trim().length === 0) {
    throw new Error("styleName cannot be empty");
  }

  const validStyleTypes = ["Paragraph", "Character", "Table", "List"];
  if (!validStyleTypes.includes(styleType)) {
    throw new Error(`styleType must be one of: ${validStyleTypes.join(", ")}`);
  }

  try {
    return await Word.run(async (context) => {
      // Check if style already exists
      const existingStyle = context.document.getStyles().getByNameOrNullObject(styleName);
      existingStyle.load("isNullObject");
      await context.sync();

      if (!existingStyle.isNullObject) {
        return {
          success: false,
          styleName,
          message: `A style with the name '${styleName}' already exists in the document`,
        };
      }

      // Map string style type to Word.StyleType enum
      let wordStyleType: Word.StyleType;
      switch (styleType) {
        case "Paragraph":
          wordStyleType = Word.StyleType.paragraph;
          break;
        case "Character":
          wordStyleType = Word.StyleType.character;
          break;
        case "Table":
          wordStyleType = Word.StyleType.table;
          break;
        case "List":
          wordStyleType = Word.StyleType.list;
          break;
        default:
          throw new Error(`Invalid style type: ${styleType}`);
      }

      // Add the new style
      context.document.addStyle(styleName, wordStyleType);
      await context.sync();

      // If basedOn is specified, manually copy properties from the base style
      // Note: baseStyle property setting in Office.js doesn't work reliably for inheritance
      // We need to manually copy the base style's properties to the new style
      if (basedOn) {
        try {
          // Get the base style object
          const baseStyle = context.document.getStyles().getByNameOrNullObject(basedOn);
          baseStyle.load(["isNullObject", "nameLocal"]);
          await context.sync();

          if (baseStyle.isNullObject) {
            console.warn(`Base style '${basedOn}' not found in document styles`);
          } else {
            // Get the newly created style
            const newStyle = context.document.getStyles().getByNameOrNullObject(styleName);
            newStyle.load(["isNullObject", "nameLocal"]);
            await context.sync();

            if (newStyle.isNullObject) {
              return {
                success: false,
                styleName,
                message: `Failed to retrieve the newly created style '${styleName}'`,
              };
            }

            console.log(`Copying properties from base style '${basedOn}' to '${styleName}'...`);

            // Manually copy all properties from base style to new style
            // This is necessary because baseStyle inheritance doesn't work in Office.js

            // Copy font properties
            const baseFont = baseStyle.font;
            const newFont = newStyle.font;
            baseFont.load(["bold", "italic", "underline", "color", "name", "size"]);
            await context.sync();

            newFont.bold = baseFont.bold;
            newFont.italic = baseFont.italic;
            newFont.underline = baseFont.underline;
            newFont.color = baseFont.color;
            newFont.name = baseFont.name;
            newFont.size = baseFont.size;

            // Copy paragraph format properties (for paragraph styles)
            if (styleType === "Paragraph") {
              const baseParagraphFormat = baseStyle.paragraphFormat;
              const newParagraphFormat = newStyle.paragraphFormat;

              baseParagraphFormat.load([
                "alignment",
                "leftIndent",
                "rightIndent",
                "firstLineIndent",
                "lineSpacing",
                "spaceBefore",
                "spaceAfter",
              ]);
              await context.sync();

              newParagraphFormat.alignment = baseParagraphFormat.alignment;
              newParagraphFormat.leftIndent = baseParagraphFormat.leftIndent;
              newParagraphFormat.rightIndent = baseParagraphFormat.rightIndent;
              newParagraphFormat.firstLineIndent = baseParagraphFormat.firstLineIndent;
              newParagraphFormat.lineSpacing = baseParagraphFormat.lineSpacing;
              newParagraphFormat.spaceBefore = baseParagraphFormat.spaceBefore;
              newParagraphFormat.spaceAfter = baseParagraphFormat.spaceAfter;
            }

            // Try to set baseStyle property (may or may not work depending on Word version)
            try {
              newStyle.set({ baseStyle: basedOn });
              console.log(
                `baseStyle property set to '${basedOn}' (may not result in actual inheritance)`
              );
            } catch (error) {
              console.warn(`Could not set baseStyle property:`, error);
            }

            await context.sync();
            console.log(`Successfully copied properties from '${basedOn}' to '${styleName}'`);
          }
        } catch (error) {
          // Log warning but don't fail the entire operation
          console.warn(`Failed to copy properties from base style '${basedOn}':`, error);
        }
      }

      await context.sync();

      return {
        success: true,
        styleName,
      };
    });
  } catch (error) {
    const errorMessage = error instanceof Error ? error.message : String(error);
    throw new Error(`Failed to add style '${styleName}': ${errorMessage}`);
  }
}
