/**
 * 文件名: navigation.ts
 * 创建日期: 2025/1/9
 * 描述: PowerPoint 编辑器的导航配置
 */

import {
  Home24Regular,
  Add24Regular,
  Delete24Regular,
  Edit24Regular,
  Search24Regular,
  TextGrammarSettings24Regular,
  Image24Regular,
  Video24Regular,
  Shapes24Regular,
  Table24Regular,
  DocumentOnePage24Regular,
  List24Regular,
  LayoutColumnTwoSplitLeft24Regular,
  LayoutRowTwo24Regular,
  Camera24Regular,
  Wrench24Regular,
  History24Regular,
  SlidePlay24Regular,
  ArrowMove24Regular,
  Layer24Regular,
} from "@fluentui/react-icons";
import type { NavigationTreeConfig } from "@office4ai/shared";

export const pptNavigationConfig: NavigationTreeConfig = {
  home: {
    id: "home",
    label: "首页",
    icon: Home24Regular,
    type: "item",
  },
  groups: [
    {
      id: "tools-debug",
      label: "工具调试",
      icon: Wrench24Regular,
      type: "group",
      defaultExpanded: false,
      children: [
        {
          id: "create",
          label: "创建元素类",
          icon: Add24Regular,
          type: "group",
          defaultExpanded: false,
          children: [
            {
              id: "text-insertion",
              label: "文本插入工具",
              icon: TextGrammarSettings24Regular,
              type: "item",
            },
            {
              id: "image-insertion",
              label: "图片插入工具",
              icon: Image24Regular,
              type: "item",
            },
            {
              id: "video-insertion",
              label: "视频插入工具",
              icon: Video24Regular,
              type: "item",
            },
            {
              id: "shape-insertion",
              label: "形状插入工具",
              icon: Shapes24Regular,
              type: "item",
            },
            {
              id: "table-insertion",
              label: "表格插入工具",
              icon: Table24Regular,
              type: "item",
            },
            {
              id: "slide-add",
              label: "幻灯片添加工具",
              icon: DocumentOnePage24Regular,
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
              id: "element-deletion",
              label: "元素删除工具",
              icon: Delete24Regular,
              type: "item",
            },
            {
              id: "slide-deletion",
              label: "幻灯片删除工具",
              icon: DocumentOnePage24Regular,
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
              id: "text-update",
              label: "文本框更新工具",
              icon: TextGrammarSettings24Regular,
              type: "item",
            },
            {
              id: "slide-move",
              label: "幻灯片移动工具",
              icon: DocumentOnePage24Regular,
              type: "item",
            },
            {
              id: "image-replace",
              label: "图片替换工具",
              icon: Image24Regular,
              type: "item",
            },
            {
              id: "table-cell-update",
              label: "表格单元格更新",
              icon: Table24Regular,
              type: "item",
            },
            {
              id: "table-row-column-update",
              label: "表格行/列更新",
              icon: Table24Regular,
              type: "item",
            },
            {
              id: "table-format-update",
              label: "表格格式更新",
              icon: Table24Regular,
              type: "item",
            },
            {
              id: "slide-goto",
              label: "幻灯片跳转工具",
              icon: SlidePlay24Regular,
              type: "item",
            },
            {
              id: "element-update",
              label: "元素位置/尺寸更新",
              icon: ArrowMove24Regular,
              type: "item",
            },
            {
              id: "element-reorder",
              label: "元素层叠顺序",
              icon: Layer24Regular,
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
              id: "elements-list",
              label: "元素列表",
              icon: List24Regular,
              type: "item",
            },
            {
              id: "slide-layout-info",
              label: "页面布局信息",
              icon: LayoutColumnTwoSplitLeft24Regular,
              type: "item",
            },
            {
              id: "slide-layouts",
              label: "布局模板列表",
              icon: LayoutRowTwo24Regular,
              type: "item",
            },
            {
              id: "slide-screenshot",
              label: "幻灯片截图",
              icon: Camera24Regular,
              type: "item",
            },
          ],
        },
      ],
    },
    {
      id: "call-records",
      label: "调用记录",
      icon: History24Regular,
      type: "item",
    },
  ],
};
