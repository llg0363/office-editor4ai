/**
 * 文件名: navigation.ts
 * 创建日期: 2025/1/9
 * 描述: Excel 编辑器的导航配置
 */

import {
  Home24Regular,
  Add24Regular,
  Delete24Regular,
  Edit24Regular,
  Search24Regular,
} from '@fluentui/react-icons';
import type { NavigationTreeConfig } from '@office4ai/shared';

export const excelNavigationConfig: NavigationTreeConfig = {
  home: {
    id: 'home',
    label: '首页',
    icon: Home24Regular,
    type: 'item',
  },
  groups: [
    {
      id: 'create',
      label: '创建元素类',
      icon: Add24Regular,
      type: 'group',
      defaultExpanded: true,
      children: [
        // 后续添加 Excel 工具
        // 单元格操作、范围操作、工作表操作、图表操作等
      ],
    },
    {
      id: 'delete',
      label: '删除元素类',
      icon: Delete24Regular,
      type: 'group',
      defaultExpanded: false,
      children: [
        // 后续添加删除类工具
      ],
    },
    {
      id: 'update',
      label: '修改元素类',
      icon: Edit24Regular,
      type: 'group',
      defaultExpanded: false,
      children: [
        // 后续添加修改类工具
      ],
    },
    {
      id: 'query',
      label: '查询元素类',
      icon: Search24Regular,
      type: 'group',
      defaultExpanded: false,
      children: [
        // 后续添加查询类工具
      ],
    },
  ],
};
