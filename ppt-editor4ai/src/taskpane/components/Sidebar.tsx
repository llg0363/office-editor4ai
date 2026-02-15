/**
 * 文件名: Sidebar.tsx
 * 作者: JQQ
 * 创建日期: 2025/11/28
 * 最后修改日期: 2025/1/9
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: @fluentui/react-components
 * 描述: PowerPoint 侧边栏导航组件，使用共享的 NavigationTree
 */

import * as React from "react";
import { forwardRef } from "react";
import { NavigationTree } from "@office4ai/shared";
import type { NavigationItem } from "@office4ai/shared";
import { pptNavigationConfig } from "../config/navigation";

interface SidebarProps {
  currentPage: string;
  currentTool: string;
  isCollapsed: boolean;
  width?: number;
  isResizing?: boolean;
  onNavigate: (page: string, tool?: string) => void;
  onToggleCollapse: () => void;
}

/**
 * Recursively find a NavigationItem by ID in a list of items
 */
function findItemById(items: NavigationItem[], id: string): NavigationItem | undefined {
  for (const item of items) {
    if (item.id === id) return item;
    if (item.children) {
      const found = findItemById(item.children, id);
      if (found) return found;
    }
  }
  return undefined;
}

/**
 * Find the parent group ID for a tool item (one of: create, delete, update, query)
 * by searching through all navigation items recursively
 */
function findToolParentGroup(items: NavigationItem[], targetId: string): string | undefined {
  for (const item of items) {
    if (item.children) {
      for (const child of item.children) {
        if (child.id === targetId) {
          // Return this item's id if it's one of the tool category groups
          if (["create", "delete", "update", "query"].includes(item.id)) {
            return item.id;
          }
          return undefined;
        }
        if (child.type === "group" && child.children) {
          const found = findToolParentGroup([child], targetId);
          if (found) return found;
        }
      }
    }
  }
  return undefined;
}

/**
 * Sidebar 组件
 *
 * 使用共享的 NavigationTree 组件渲染导航菜单
 * 使用 forwardRef 支持 ref 转发，用于直接操作 DOM
 */
const Sidebar = forwardRef<HTMLDivElement, SidebarProps>(
  (
    { currentPage, currentTool, isCollapsed, width, isResizing, onNavigate, onToggleCollapse },
    ref
  ) => {
    // 计算当前选中的项 ID
    const selectedId = React.useMemo(() => {
      if (currentPage === "home") {
        return "home";
      }
      if (currentPage === "call-records") {
        return "call-records";
      }
      if (currentTool) {
        return currentTool;
      }
      return currentPage;
    }, [currentPage, currentTool]);

    // 处理选择变化
    const handleSelectionChange = React.useCallback(
      (itemId: string, _parentId?: string) => {
        // 首页
        if (itemId === "home") {
          onNavigate("home");
          return;
        }

        // 调用记录
        if (itemId === "call-records") {
          onNavigate("call-records");
          return;
        }

        // Check if this is a group node (not a leaf tool)
        const item = findItemById(pptNavigationConfig.groups, itemId);
        if (item && item.type === "group") {
          // Don't navigate on group click - just toggle expand
          return;
        }

        // It's a tool item - find its parent category group
        const parentGroup = findToolParentGroup(pptNavigationConfig.groups, itemId);
        if (parentGroup) {
          onNavigate(parentGroup, itemId);
        } else {
          onNavigate(itemId);
        }
      },
      [onNavigate]
    );

    return (
      <NavigationTree
        ref={ref}
        config={pptNavigationConfig}
        selectedId={selectedId}
        isCollapsed={isCollapsed}
        width={width}
        isResizing={isResizing}
        onSelectionChange={handleSelectionChange}
        onCollapsedChange={onToggleCollapse}
      />
    );
  }
);

Sidebar.displayName = "Sidebar";

export default Sidebar;
