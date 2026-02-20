/**
 * HTML to Markdown Converter
 *
 * Factory function and convenience wrapper built on Turndown + GFM plugin.
 * Shared across Word/PPT/Excel projects; each can inject custom rules
 * for Office-specific HTML patterns.
 *
 * @module converters/htmlToMarkdown
 */

import TurndownService from "turndown";
import { gfm } from "turndown-plugin-gfm";

/**
 * Custom rule that can be injected via the factory function.
 *
 * `filter` receives an HTMLElement and returns true if the rule should apply.
 * `replacement` produces the Markdown string for matching nodes.
 */
export interface CustomRule {
  name: string;
  filter: (node: HTMLElement, options: TurndownService.Options) => boolean;
  replacement: (content: string, node: HTMLElement, options: TurndownService.Options) => string;
}

/**
 * Options for configuring the Turndown converter.
 */
export interface HtmlToMarkdownOptions {
  headingStyle?: "atx" | "setext";
  bulletListMarker?: "-" | "*" | "+";
  codeBlockStyle?: "fenced" | "indented";
  /** Enable GFM extensions (tables, strikethrough, task lists). Defaults to true. */
  enableGfm?: boolean;
}

/**
 * Factory: create a reusable HTML → Markdown conversion function.
 *
 * Each Office project can call this with its own set of custom rules
 * (e.g. Word's MsoHeading classes, PPT's slide-specific markup).
 *
 * @example
 * ```ts
 * const convert = createHtmlToMarkdownConverter({}, wordHtmlRules);
 * const md = convert(htmlFromWord);
 * ```
 */
export function createHtmlToMarkdownConverter(
  options?: HtmlToMarkdownOptions,
  customRules?: CustomRule[],
): (html: string) => string {
  const turndown = new TurndownService({
    headingStyle: options?.headingStyle ?? "atx",
    bulletListMarker: options?.bulletListMarker ?? "-",
    codeBlockStyle: options?.codeBlockStyle ?? "fenced",
  });

  // Strip <style> and <script> elements entirely (content + tags).
  // Turndown does NOT do this by default — their text content leaks into output.
  turndown.remove(["style", "script"]);

  // Enable GFM (tables, strikethrough, task lists) by default
  if (options?.enableGfm !== false) {
    turndown.use(gfm);
  }

  // Register custom rules (order matters — first registered = highest priority)
  if (customRules) {
    for (const rule of customRules) {
      turndown.addRule(rule.name, {
        filter: rule.filter,
        replacement: rule.replacement,
      });
    }
  }

  return (html: string): string => {
    return turndown.turndown(html);
  };
}

/**
 * Convenience function: zero-config HTML → Markdown conversion.
 *
 * Uses ATX headings, `-` bullet markers, fenced code blocks, and GFM.
 * Does NOT include any Office-specific rules — use
 * `createHtmlToMarkdownConverter()` with custom rules for that.
 */
export function htmlToMarkdown(html: string): string {
  return defaultConverter(html);
}

// Lazily initialised default converter
let _defaultConverter: ((html: string) => string) | null = null;

function defaultConverter(html: string): string {
  if (!_defaultConverter) {
    _defaultConverter = createHtmlToMarkdownConverter();
  }
  return _defaultConverter(html);
}
