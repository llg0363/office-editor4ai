/**
 * wordHtmlToMarkdown 单元测试
 *
 * 测试 Turndown + Word 自定义规则的 HTML → Markdown 转换，
 * 重点验证 Word getHtml() 输出的特殊 HTML 格式能正确转为 Markdown。
 */

import { describe, it, expect } from "vitest";
import { wordHtmlToMarkdown } from "@/word-tools/wordHtmlRules";

describe("wordHtmlToMarkdown", () => {
  // ─── Word MsoHeading class 转换 ───────────────────────────────

  describe("Word MsoHeading class-based headings", () => {
    it("should convert MsoHeading1 paragraph to # heading", () => {
      const html =
        '<p class=MsoHeading1><span style="font-size:16pt">测试文档</span></p>';
      expect(wordHtmlToMarkdown(html)).toBe("# 测试文档");
    });

    it("should convert MsoHeading2 paragraph to ## heading", () => {
      const html =
        '<p class=MsoHeading2><span style="font-size:14pt">子标题</span></p>';
      expect(wordHtmlToMarkdown(html)).toBe("## 子标题");
    });

    it("should convert MsoHeading3 paragraph to ### heading", () => {
      const html = '<p class="MsoHeading3">三级标题</p>';
      expect(wordHtmlToMarkdown(html)).toBe("### 三级标题");
    });

    it("should convert all heading levels (1-6)", () => {
      const html = [
        "<p class=MsoHeading1>H1</p>",
        "<p class=MsoHeading2>H2</p>",
        "<p class=MsoHeading3>H3</p>",
        "<p class=MsoHeading4>H4</p>",
        "<p class=MsoHeading5>H5</p>",
        "<p class=MsoHeading6>H6</p>",
      ].join("");
      const result = wordHtmlToMarkdown(html);
      expect(result).toContain("# H1");
      expect(result).toContain("## H2");
      expect(result).toContain("### H3");
      expect(result).toContain("#### H4");
      expect(result).toContain("##### H5");
      expect(result).toContain("###### H6");
    });

    it("should handle quoted class attribute", () => {
      const html = '<p class="MsoHeading1">带引号的标题</p>';
      expect(wordHtmlToMarkdown(html)).toBe("# 带引号的标题");
    });

    it("should handle class with extra attributes", () => {
      const html =
        "<p class=MsoHeading1 style='margin-left:0cm;text-indent:0cm'>标题</p>";
      expect(wordHtmlToMarkdown(html)).toBe("# 标题");
    });
  });

  // ─── MsoTitle 转换 ────────────────────────────────────────────

  describe("Word MsoTitle class", () => {
    it("should convert MsoTitle paragraph to # heading", () => {
      const html =
        '<p class=MsoTitle><span style="font-size:26pt">文档标题</span></p>';
      expect(wordHtmlToMarkdown(html)).toBe("# 文档标题");
    });
  });

  // ─── mso-style-name 属性回退 ─────────────────────────────────

  describe("mso-style-name style attribute fallback", () => {
    it('should convert mso-style-name:"Heading 1" to # heading', () => {
      const html =
        '<p style=\'mso-style-name:"Heading 1"\'>English Heading</p>';
      expect(wordHtmlToMarkdown(html)).toBe("# English Heading");
    });

    it('should convert mso-style-name:"标题 2" to ## heading', () => {
      const html = '<p style=\'mso-style-name:"标题 2"\'>中文二级标题</p>';
      expect(wordHtmlToMarkdown(html)).toBe("## 中文二级标题");
    });
  });

  // ─── 标准 HTML 标签 ─────────────────────────────────────────

  describe("standard HTML heading tags", () => {
    it("should convert <h1> to # heading", () => {
      expect(wordHtmlToMarkdown("<h1>Title</h1>")).toBe("# Title");
    });

    it("should convert <h2> to ## heading", () => {
      expect(wordHtmlToMarkdown("<h2>Subtitle</h2>")).toBe("## Subtitle");
    });

    it("should convert all standard heading levels", () => {
      const html =
        "<h1>H1</h1><h2>H2</h2><h3>H3</h3><h4>H4</h4><h5>H5</h5><h6>H6</h6>";
      const result = wordHtmlToMarkdown(html);
      expect(result).toContain("# H1");
      expect(result).toContain("## H2");
      expect(result).toContain("### H3");
      expect(result).toContain("#### H4");
      expect(result).toContain("##### H5");
      expect(result).toContain("###### H6");
    });
  });

  // ─── 段落和内联格式 ──────────────────────────────────────────

  describe("paragraphs and inline formatting", () => {
    it("should convert <p> to plain paragraph", () => {
      const html = "<p>Normal paragraph</p>";
      expect(wordHtmlToMarkdown(html)).toBe("Normal paragraph");
    });

    it("should convert <strong> and <b> to bold", () => {
      expect(wordHtmlToMarkdown("<p><strong>bold</strong></p>")).toBe(
        "**bold**"
      );
      expect(wordHtmlToMarkdown("<p><b>bold</b></p>")).toBe("**bold**");
    });

    it("should convert <em> and <i> to italic", () => {
      expect(wordHtmlToMarkdown("<p><em>italic</em></p>")).toBe("_italic_");
      expect(wordHtmlToMarkdown("<p><i>italic</i></p>")).toBe("_italic_");
    });
  });

  // ─── 列表转换 ────────────────────────────────────────────────

  describe("list conversion", () => {
    it("should convert unordered list items", () => {
      const html = "<ul><li>Item 1</li><li>Item 2</li></ul>";
      const result = wordHtmlToMarkdown(html);
      expect(result).toContain("-   Item 1");
      expect(result).toContain("-   Item 2");
    });

    it("should convert ordered list items", () => {
      const html = "<ol><li>First</li><li>Second</li></ol>";
      const result = wordHtmlToMarkdown(html);
      expect(result).toContain("1.  First");
      expect(result).toContain("2.  Second");
    });
  });

  // ─── 表格转换（GFM plugin）────────────────────────────────────

  describe("table conversion (GFM)", () => {
    it("should convert simple HTML table to Markdown table", () => {
      const html = [
        "<table>",
        "<thead><tr><th>Name</th><th>Age</th></tr></thead>",
        "<tbody><tr><td>Alice</td><td>30</td></tr></tbody>",
        "</table>",
      ].join("");
      const result = wordHtmlToMarkdown(html);
      expect(result).toContain("| Name | Age |");
      expect(result).toContain("| --- | --- |");
      expect(result).toContain("| Alice | 30 |");
    });
  });

  // ─── HTML 实体解码 ───────────────────────────────────────────

  describe("HTML entity decoding", () => {
    it("should decode common HTML entities", () => {
      const result = wordHtmlToMarkdown(
        "<p>&amp; &lt; &gt; &quot; &#39;</p>"
      );
      expect(result).toBe('& < > " \'');
    });
  });

  // ─── Office namespace 标签 ───────────────────────────────────

  describe("Office namespace tags", () => {
    it("should strip <o:p> tags", () => {
      const html = "<p>text<o:p></o:p></p>";
      expect(wordHtmlToMarkdown(html)).toBe("text");
    });
  });

  // ─── 综合场景（模拟真实 Word HTML 输出）─────────────────────

  describe("realistic Word HTML output", () => {
    it("should convert a complete Word document with headings and paragraphs", () => {
      const wordHtml = [
        '<div class="WordSection1">',
        '<p class=MsoTitle><span style="font-size:26pt">测试文档</span></p>',
        '<p class=MsoNormal><span style="font-family:SimSun">这是第一个段落。</span></p>',
        '<p class=MsoHeading1><span style="font-size:16pt">第一章</span></p>',
        '<p class=MsoNormal><span>这是第一章的内容。</span></p>',
        '<p class=MsoHeading2><span style="font-size:14pt">第一节</span></p>',
        '<p class=MsoNormal><span>这是第一节的内容。包含<b>粗体</b>和<i>斜体</i>。</span></p>',
        "</div>",
      ].join("");

      const result = wordHtmlToMarkdown(wordHtml);

      expect(result).toContain("# 测试文档");
      expect(result).toContain("这是第一个段落。");
      expect(result).toContain("# 第一章");
      expect(result).toContain("这是第一章的内容。");
      expect(result).toContain("## 第一节");
      expect(result).toContain("**粗体**");
      expect(result).toContain("_斜体_");
    });

    it("should not prefix normal paragraphs with #", () => {
      const html = [
        "<p class=MsoHeading1>标题</p>",
        "<p class=MsoNormal>普通段落</p>",
      ].join("");

      const result = wordHtmlToMarkdown(html);
      const lines = result.split("\n").filter((l) => l.trim());
      expect(lines[0]).toBe("# 标题");
      expect(lines[1]).toBe("普通段落");
      expect(lines[1]).not.toMatch(/^#/);
    });
  });

  // ─── 真实 Word getHtml() 输出（含 CSS / style / 注释）──────────

  describe("realistic Word getHtml() with CSS and style blocks", () => {
    it("should strip <style> blocks with @font-face and style definitions", () => {
      const html = [
        "<html><head>",
        "<style>",
        "/* Font Definitions */",
        '@font-face {font-family:Courier; panose-1:2 7 3 9 2 2 5 2 4 4;}',
        '@font-face {font-family:"MS Mincho"; panose-1:2 2 6 9 4 2 5 8 3 4;}',
        "/* Style Definitions */",
        "p.MsoNormal, li.MsoNormal, div.MsoNormal {margin:0cm; font-size:12.0pt;}",
        "</style>",
        "</head><body>",
        '<div class="WordSection1">',
        '<p class=MsoHeading1>标题一</p>',
        '<p class=MsoNormal>正文内容</p>',
        "</div>",
        "</body></html>",
      ].join("\n");

      const result = wordHtmlToMarkdown(html);
      // CSS should be stripped, not appear in output
      expect(result).not.toContain("@font-face");
      expect(result).not.toContain("font-family");
      expect(result).not.toContain("Style Definitions");
      // Content should be converted
      expect(result).toContain("# 标题一");
      expect(result).toContain("正文内容");
    });

    it("should handle HTML comment containing CSS (<!-- ... -->)", () => {
      const html = [
        "<!-- /* Font Definitions */",
        '@font-face {font-family:Courier; panose-1:2 7 3 9 2 2 5 2 4 4;}',
        "-->",
        '<p class=MsoHeading1>标题</p>',
        '<p class=MsoNormal>段落内容</p>',
      ].join("\n");

      const result = wordHtmlToMarkdown(html);
      expect(result).not.toContain("@font-face");
      expect(result).toContain("# 标题");
      expect(result).toContain("段落内容");
    });

    it("should handle full Word getHtml() output with table", () => {
      const html = [
        '<html xmlns:o="urn:schemas-microsoft-com:office:office"',
        ' xmlns:w="urn:schemas-microsoft-com:office:word"',
        ' xmlns:m="http://schemas.microsoft.com/office/2004/12/omml">',
        "<head>",
        "<style>",
        '@font-face {font-family:"Calibri"; panose-1:2 15 5 2 2 2 4 3 2 4;}',
        "p.MsoNormal {margin:0cm; font-size:11.0pt; font-family:Calibri;}",
        "</style>",
        "</head>",
        '<body lang=ZH-CN style="tab-interval:21.0pt;word-wrap:break-word">',
        '<div class="WordSection1">',
        '<p class=MsoTitle><span style="font-size:26.0pt">复杂测试文档</span></p>',
        '<p class=MsoNormal><o:p>&nbsp;</o:p></p>',
        '<p class=MsoHeading1>第一章 概述</p>',
        '<p class=MsoNormal>这是概述内容。</p>',
        "<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0>",
        " <tr><td><p class=MsoNormal>单元格 1-1</p></td>",
        "     <td><p class=MsoNormal>单元格 1-2</p></td></tr>",
        " <tr><td><p class=MsoNormal>单元格 2-1</p></td>",
        "     <td><p class=MsoNormal>单元格 2-2</p></td></tr>",
        "</table>",
        "</div>",
        "</body></html>",
      ].join("\n");

      const result = wordHtmlToMarkdown(html);
      // CSS should be stripped
      expect(result).not.toContain("@font-face");
      expect(result).not.toContain("font-family");
      // Office namespace tags should be stripped
      expect(result).not.toContain("<o:p>");
      // Content should be converted
      expect(result).toContain("# 复杂测试文档");
      expect(result).toContain("# 第一章 概述");
      expect(result).toContain("这是概述内容。");
      // Table should be converted (not raw HTML)
      expect(result).not.toContain("<table");
      expect(result).not.toContain("<td>");
      expect(result).toContain("单元格 1-1");
      expect(result).toContain("单元格 2-2");
    });

    it("should not leak CSS text content into output", () => {
      const html = [
        "<style>",
        "p.MsoNormal { margin: 0; }",
        ".MsoHeading1 { font-size: 16pt; }",
        "</style>",
        "<p class=MsoNormal>唯一的内容</p>",
      ].join("");

      const result = wordHtmlToMarkdown(html);
      expect(result).toBe("唯一的内容");
    });
  });
});
