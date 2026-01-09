/**
 * Word Styles Tool
 *
 * Provides functionality to retrieve all available styles in a Word document.
 *
 * @module word-tools/styles
 */

/**
 * Options for retrieving document styles
 */
export interface GetStylesOptions {
  /** Whether to include built-in styles (default: true) */
  includeBuiltIn?: boolean;
  /** Whether to include custom styles (default: true) */
  includeCustom?: boolean;
  /** Whether to include unused styles (default: false) */
  includeUnused?: boolean;
  /** Whether to include detailed information like description (default: false) */
  detailedInfo?: boolean;
}

/**
 * Information about a Word style
 */
export interface StyleInfo {
  /** Localized style name (e.g., "标题一", "正文") */
  name: string;
  /** Style type: Paragraph, Character, Table, or List */
  type: "Paragraph" | "Character" | "Table" | "List";
  /** Whether this is a built-in Word style */
  builtIn: boolean;
  /** Whether this style is currently used in the document */
  inUse: boolean;
  /** Style description (optional, only if detailedInfo is true) */
  description?: string;
}

/**
 * Extended Style interface with optional BETA properties
 */
interface ExtendedStyle extends Word.Style {
  /** Description property (WordApi BETA only) */
  description?: string;
}

/**
 * Retrieves all available styles from the current Word document.
 *
 * @param options - Options for filtering which styles to retrieve
 * @returns Promise resolving to an array of style information
 *
 * @example
 * ```typescript
 * // Get all styles in use
 * const styles = await getDocumentStyles();
 *
 * // Get only custom styles
 * const customStyles = await getDocumentStyles({
 *   includeBuiltIn: false,
 *   includeCustom: true
 * });
 *
 * // Get all styles including unused ones
 * const allStyles = await getDocumentStyles({
 *   includeUnused: true,
 *   detailedInfo: true
 * });
 * ```
 *
 * @throws {OfficeError} If the Word API call fails
 *
 * @remarks
 * This function uses the Word JavaScript API to access the document's style collection.
 * It requires WordApi 1.5 or later for full functionality.
 *
 * @see [Word.StyleCollection class](https://learn.microsoft.com/en-us/javascript/api/word/word.stylecollection)
 * @see [Word.Style class](https://learn.microsoft.com/en-us/javascript/api/word/word.style)
 */
export async function getDocumentStyles(options: GetStylesOptions = {}): Promise<StyleInfo[]> {
  const {
    includeBuiltIn = true,
    includeCustom = true,
    includeUnused = false,
    detailedInfo = false,
  } = options;

  try {
    return await Word.run(async (context) => {
      // Get the style collection
      const styles = context.document.getStyles();
      styles.load("items");
      await context.sync();

      const styleList: StyleInfo[] = [];

      // Process each style
      for (const style of styles.items) {
        // Load basic style properties
        const loadProps = ["nameLocal", "type", "builtIn", "inUse"];
        style.load(loadProps.join(","));

        // Note: description property is only available in WordApi BETA
        // We'll try to load it separately if detailedInfo is true
        if (detailedInfo) {
          try {
            (style as ExtendedStyle).load("description");
          } catch {
            // Ignore if description is not available
          }
        }
      }

      await context.sync();

      // Filter and convert styles
      for (const style of styles.items) {
        // Skip if style doesn't match filters
        if (!includeUnused && !style.inUse) {
          continue;
        }

        if (!includeBuiltIn && style.builtIn) {
          continue;
        }

        if (!includeCustom && !style.builtIn) {
          continue;
        }

        // Convert StyleType enum to string
        let typeStr: "Paragraph" | "Character" | "Table" | "List";
        switch (style.type) {
          case Word.StyleType.paragraph:
            typeStr = "Paragraph";
            break;
          case Word.StyleType.character:
            typeStr = "Character";
            break;
          case Word.StyleType.table:
            typeStr = "Table";
            break;
          case Word.StyleType.list:
            typeStr = "List";
            break;
          default:
            // Fallback for unknown types
            typeStr = "Paragraph";
        }

        const styleInfo: StyleInfo = {
          name: style.nameLocal,
          type: typeStr,
          builtIn: style.builtIn,
          inUse: style.inUse,
        };

        // Add description if requested
        // Note: description property is only available in WordApi BETA
        if (detailedInfo && (style as ExtendedStyle).description !== undefined) {
          styleInfo.description = (style as ExtendedStyle).description;
        }

        styleList.push(styleInfo);
      }

      return styleList;
    });
  } catch (error) {
    const errorMessage = error instanceof Error ? error.message : String(error);
    throw new Error(`Failed to retrieve document styles: ${errorMessage}`);
  }
}
