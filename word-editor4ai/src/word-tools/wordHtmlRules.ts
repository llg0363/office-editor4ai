/**
 * Word-specific HTML → Markdown rules
 *
 * Custom Turndown rules for Word's non-standard HTML output:
 * - `<p class=MsoHeading1-6>` → ATX headings
 * - `<p class=MsoTitle>` → `# `
 * - `mso-style-name:"Heading N"` / `"标题 N"` → ATX headings
 * - `<o:p>` and other Office namespace elements → removed
 *
 * @module word-tools/wordHtmlRules
 */

import type { CustomRule } from "@office4ai/shared/converters";
import { createHtmlToMarkdownConverter } from "@office4ai/shared/converters";

// ─── Helper ──────────────────────────────────────────────────────

/**
 * Extract heading level (1-6) from a Word paragraph element.
 * Returns 0 if the element is not a heading.
 */
function getWordHeadingLevel(node: HTMLElement): number {
  if (node.nodeName !== "P") return 0;

  const className = node.getAttribute("class") || node.className || "";
  const style = node.getAttribute("style") || "";

  // MsoTitle → treat as h1
  if (/\bMsoTitle\b/.test(className)) return 1;

  // MsoHeading1-6
  const msoMatch = className.match(/\bMsoHeading(\d)\b/);
  if (msoMatch) {
    const level = parseInt(msoMatch[1], 10);
    if (level >= 1 && level <= 6) return level;
  }

  // mso-style-name: "Heading N" or "标题 N"
  const styleMatch = style.match(/mso-style-name:\s*["']?(?:Heading|标题)\s*(\d)["']?/i);
  if (styleMatch) {
    const level = parseInt(styleMatch[1], 10);
    if (level >= 1 && level <= 6) return level;
  }

  return 0;
}

// ─── Custom Rules ────────────────────────────────────────────────

/**
 * Convert Word heading paragraphs (MsoHeading / MsoTitle / mso-style-name)
 * to ATX-style Markdown headings.
 */
const wordHeadings: CustomRule = {
  name: "wordHeadings",
  filter(node) {
    return getWordHeadingLevel(node) > 0;
  },
  replacement(content, node) {
    const level = getWordHeadingLevel(node);
    const hashes = "#".repeat(level);
    // Trim the inner content (Turndown may leave whitespace)
    return `\n\n${hashes} ${content.trim()}\n\n`;
  },
};

/**
 * Remove Office namespace elements like `<o:p>`, `</o:p>`, `<w:Sdt>` etc.
 * These are invisible control tags that should not appear in Markdown output.
 */
const removeOfficeNamespace: CustomRule = {
  name: "removeOfficeNamespace",
  filter(node) {
    // Office namespace tags contain a colon in the tag name (e.g. O:P, W:SDT)
    return node.nodeName.includes(":");
  },
  replacement() {
    return "";
  },
};

/**
 * Convert Word tables (without <thead>) to Markdown tables.
 *
 * Word's getHtml() produces tables like:
 *   <table class=MsoTableGrid><tr><td>...</td></tr>...</table>
 * without <thead>/<tbody>, so the GFM plugin can't detect them.
 * This rule treats the first row as header and converts the rest as body rows.
 */
const wordTables: CustomRule = {
  name: "wordTables",
  filter(node) {
    // Match <table> elements that don't have <thead>
    if (node.nodeName !== "TABLE") return false;
    return !node.querySelector("thead");
  },
  replacement(_content, node) {
    const rows = node.querySelectorAll("tr");
    if (rows.length === 0) return "";

    // Extract cell text from a row
    const getCells = (row: (typeof rows)[0]): string[] => {
      const cells = row.querySelectorAll("td, th");
      return Array.from(cells).map((cell) => {
        // Get text content, collapse whitespace
        return (cell.textContent || "").trim().replace(/\s+/g, " ");
      });
    };

    const headerCells = getCells(rows[0]);
    if (headerCells.length === 0) return "";

    // Build header row
    const header = "| " + headerCells.join(" | ") + " |";
    const separator = "| " + headerCells.map(() => "---").join(" | ") + " |";

    // Build body rows
    const bodyRows: string[] = [];
    for (let i = 1; i < rows.length; i++) {
      const cells = getCells(rows[i]);
      // Pad or trim to match header column count
      while (cells.length < headerCells.length) cells.push("");
      bodyRows.push("| " + cells.slice(0, headerCells.length).join(" | ") + " |");
    }

    return "\n\n" + [header, separator, ...bodyRows].join("\n") + "\n\n";
  },
};

// ─── Exported Rule Set ───────────────────────────────────────────

/**
 * All Word-specific Turndown rules.
 * Pass to `createHtmlToMarkdownConverter()` as `customRules`.
 */
export const wordHtmlRules: CustomRule[] = [wordHeadings, removeOfficeNamespace, wordTables];

/**
 * Pre-configured converter with Word-specific rules.
 * Drop-in replacement for the old `htmlToBasicMarkdown()` method.
 */
export const wordHtmlToMarkdown: (html: string) => string = createHtmlToMarkdownConverter(
  {},
  wordHtmlRules
);
