/**
 * 文件名: types.ts
 * 创建日期: 2025/1/9
 * 描述: NavigationTree 组件的类型定义
 */

import type { ComponentType } from 'react';

/** 导航项类型 */
export type NavigationItemType = 'item' | 'group';

/** 单个导航项 */
export interface NavigationItem {
  /** 唯一标识 */
  id: string;
  /** 显示标签 */
  label: string;
  /** 图标组件 */
  icon: ComponentType<{ className?: string }>;
  /** 项类型：item=叶子节点，group=可展开的分组 */
  type: NavigationItemType;
  /** 子项（仅 group 类型有效） */
  children?: NavigationItem[];
  /** 默认展开（仅 group 类型有效） */
  defaultExpanded?: boolean;
}

/** 导航树配置 */
export interface NavigationTreeConfig {
  /** 首页项 */
  home: NavigationItem;
  /** 分组列表 */
  groups: NavigationItem[];
}

/** NavigationTree 组件 Props */
export interface NavigationTreeProps {
  /** 导航配置 */
  config: NavigationTreeConfig;
  /** 当前选中的项 ID */
  selectedId?: string;
  /** 是否折叠模式 */
  isCollapsed: boolean;
  /** 选中项变化回调 */
  onSelectionChange: (itemId: string, parentId?: string) => void;
  /** 折叠状态变化回调 */
  onCollapsedChange: () => void;
  /** 自定义宽度（可选，默认 180px） */
  width?: string | number;
  /** 是否正在拖拽调整大小（可选，用于禁用 transition 动画） / Whether resizing is in progress (optional, used to disable transition animation) */
  isResizing?: boolean;
}

/** 展开状态映射（记录哪些分组被展开） */
export type ExpandedStateMap = Record<string, boolean>;
