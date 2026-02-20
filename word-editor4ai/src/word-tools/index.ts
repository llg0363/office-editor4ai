/**
 * 文件名: index.ts
 * 作者: JQQ
 * 创建日期: 2025/11/30
 * 最后修改日期: 2025/12/02
 * 版权: 2023 JQQ. All rights reserved.
 * 描述: Word 工具集导出文件
 */

// 导出公共类型 / Export common types
export * from "./types";

// 导出工具模块 / Export tool modules
export {
  getVisibleContent,
  getVisibleContentForSocket,
  getVisibleText,
  getVisibleContentStats,
  type GetVisibleContentOptions,
} from "./visibleContent";
export * from "./documentStructure";
export * from "./documentSections";
export * from "./documentStats";
export * from "./pageContent";
export * from "./selectedContent";
export * from "./rangeContent";
export * from "./headerFooterContent";
export * from "./textBoxContent";
export * from "./comments";
export * from "./replaceSelection";
export * from "./cursorControl";
export * from "./insertText";
export * from "./appendText";
export * from "./insertImage";
export * from "./insertTextBox";
export * from "./insertShape";
export * from "./insertPageBreak";
export * from "./insertSectionBreak";
export * from "./table";
export * from "./tableOfContents";
export * from "./insertEquation";
export * from "./replaceText";
export * from "./exportContent";
export * from "./styles";
export * from "./addStyle";
export * from "./applyStyle";
export * from "./styleUtils";
export * from "./selectText";
export * from "./wordHtmlRules";
