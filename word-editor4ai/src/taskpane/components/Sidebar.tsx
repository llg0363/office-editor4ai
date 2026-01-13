/**
 * 文件名: Sidebar.tsx
 * 作者: JQQ
 * 创建日期: 2025/11/28
 * 最后修改日期: 2025/1/13
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: @fluentui/react-components
 * 描述: Word 侧边栏导航组件，使用共享的 NavigationTree
 */

import * as React from "react";
import { forwardRef } from "react";
import { NavigationTree } from "@office4ai/shared";
import { wordNavigationConfig } from "../config/navigation";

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
      if (currentTool) {
        return currentTool;
      }
      return currentPage;
    }, [currentPage, currentTool]);

    // 处理选择变化
    const handleSelectionChange = React.useCallback(
      (itemId: string, parentId?: string) => {
        // 判断是否是首页
        if (itemId === "home") {
          onNavigate("home");
          return;
        }

        // 判断是否是分组项（父级）
        const group = wordNavigationConfig.groups.find((g) => g.id === itemId);
        if (group && group.type === "group") {
          // 点击分组，导航到第一个子项
          if (group.children && group.children.length > 0) {
            onNavigate(itemId, group.children[0].id);
          }
          return;
        }

        // 查找所属分组
        if (parentId) {
          onNavigate(parentId, itemId);
        } else {
          // 在所有分组中查找
          for (const group of wordNavigationConfig.groups) {
            if (group.children?.some((child) => child.id === itemId)) {
              onNavigate(group.id, itemId);
              return;
            }
          }
          // 如果找不到，直接导航
          onNavigate(itemId);
        }
      },
      [onNavigate]
    );

    return (
      <NavigationTree
        ref={ref}
        config={wordNavigationConfig}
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
