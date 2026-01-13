/**
 * 文件名: navigation.ts
 * 创建日期: 2025/1/9
 * 描述: Word 编辑器的导航配置
 */

import {
  Home24Regular,
  Add24Regular,
  Delete24Regular,
  Edit24Regular,
  Search24Regular,
  TextGrammarSettings24Regular,
  ArrowDown24Regular,
  Image24Regular,
  Table24Regular,
  Textbox24Regular,
  Shapes24Regular,
  DocumentPageBreak24Regular,
  DocumentSplitHint24Regular,
  DocumentTable24Regular,
  MathFormula24Regular,
  ArrowSwap24Regular,
  TextEffects24Regular,
  Eye24Regular,
  DocumentBulletList24Regular,
  DocumentData24Regular,
  DocumentOnePage24Regular,
  DocumentHeader24Regular,
  Comment24Regular,
  DesignIdeas24Regular,
  DocumentArrowDown24Regular,
} from "@fluentui/react-icons";
import type { NavigationTreeConfig } from "@office4ai/shared";

export const wordNavigationConfig: NavigationTreeConfig = {
  home: {
    id: "home",
    label: "首页",
    icon: Home24Regular,
    type: "item",
  },
  groups: [
    {
      id: "create",
      label: "创建元素类",
      icon: Add24Regular,
      type: "group",
      defaultExpanded: true,
      children: [
        {
          id: "text-insertion",
          label: "文本插入工具",
          icon: TextGrammarSettings24Regular,
          type: "item",
        },
        {
          id: "append-text",
          label: "文档末尾追加文本",
          icon: ArrowDown24Regular,
          type: "item",
        },
        {
          id: "insert-image",
          label: "插入图片",
          icon: Image24Regular,
          type: "item",
        },
        {
          id: "create-table",
          label: "创建表格",
          icon: Table24Regular,
          type: "item",
        },
        {
          id: "insert-textbox",
          label: "插入文本框",
          icon: Textbox24Regular,
          type: "item",
        },
        {
          id: "insert-shape",
          label: "插入形状",
          icon: Shapes24Regular,
          type: "item",
        },
        {
          id: "insert-page-break",
          label: "插入分页符",
          icon: DocumentPageBreak24Regular,
          type: "item",
        },
        {
          id: "insert-section-break",
          label: "插入分节符",
          icon: DocumentSplitHint24Regular,
          type: "item",
        },
        {
          id: "insert-toc",
          label: "插入目录",
          icon: DocumentTable24Regular,
          type: "item",
        },
        {
          id: "insert-equation",
          label: "插入公式",
          icon: MathFormula24Regular,
          type: "item",
        },
      ],
    },
    {
      id: "delete",
      label: "删除元素类",
      icon: Delete24Regular,
      type: "group",
      defaultExpanded: false,
      children: [
        {
          id: "delete-table",
          label: "删除表格",
          icon: Table24Regular,
          type: "item",
        },
        {
          id: "delete-toc",
          label: "删除目录",
          icon: DocumentTable24Regular,
          type: "item",
        },
      ],
    },
    {
      id: "update",
      label: "修改元素类",
      icon: Edit24Regular,
      type: "group",
      defaultExpanded: false,
      children: [
        {
          id: "replace-selection",
          label: "替换选中内容",
          icon: ArrowSwap24Regular,
          type: "item",
        },
        {
          id: "replace-text",
          label: "替换文本",
          icon: TextEffects24Regular,
          type: "item",
        },
        {
          id: "replace-image",
          label: "替换图片",
          icon: Image24Regular,
          type: "item",
        },
        {
          id: "update-table",
          label: "更新表格",
          icon: Table24Regular,
          type: "item",
        },
        {
          id: "update-toc",
          label: "更新目录",
          icon: DocumentTable24Regular,
          type: "item",
        },
      ],
    },
    {
      id: "query",
      label: "查询元素类",
      icon: Search24Regular,
      type: "group",
      defaultExpanded: false,
      children: [
        {
          id: "visible-content",
          label: "可见内容获取",
          icon: Eye24Regular,
          type: "item",
        },
        {
          id: "document-structure",
          label: "文档结构获取",
          icon: DocumentBulletList24Regular,
          type: "item",
        },
        {
          id: "document-sections",
          label: "文档节信息获取",
          icon: DocumentPageBreak24Regular,
          type: "item",
        },
        {
          id: "document-stats",
          label: "文档统计信息",
          icon: DocumentData24Regular,
          type: "item",
        },
        {
          id: "page-content",
          label: "页面内容获取",
          icon: DocumentOnePage24Regular,
          type: "item",
        },
        {
          id: "selected-content",
          label: "选中内容获取",
          icon: TextEffects24Regular,
          type: "item",
        },
        {
          id: "header-footer-content",
          label: "页眉页脚内容",
          icon: DocumentHeader24Regular,
          type: "item",
        },
        {
          id: "textbox-content",
          label: "文本框内容获取",
          icon: Textbox24Regular,
          type: "item",
        },
        {
          id: "comments",
          label: "批注内容获取",
          icon: Comment24Regular,
          type: "item",
        },
        {
          id: "styles",
          label: "样式获取",
          icon: DesignIdeas24Regular,
          type: "item",
        },
        {
          id: "add-style",
          label: "添加自定义样式",
          icon: DesignIdeas24Regular,
          type: "item",
        },
        {
          id: "query-table",
          label: "查询表格",
          icon: Table24Regular,
          type: "item",
        },
        {
          id: "query-toc",
          label: "查询目录",
          icon: DocumentTable24Regular,
          type: "item",
        },
        {
          id: "export-content",
          label: "内容导出",
          icon: DocumentArrowDown24Regular,
          type: "item",
        },
      ],
    },
  ],
};
