/**
 * 文件名: Sidebar.tsx
 * 作者: JQQ
 * 创建日期: 2025/11/28
 * 最后修改日期: 2025/1/9
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: @fluentui/react-components
 * 描述: Excel 侧边栏导航组件，使用共享的 NavigationTree
 */

import * as React from 'react';
import { NavigationTree } from '@office4ai/shared';
import { excelNavigationConfig } from '../config/navigation';

interface SidebarProps {
  currentPage: string;
  currentTool: string;
  isCollapsed: boolean;
  onNavigate: (page: string, tool?: string) => void;
  onToggleCollapse: () => void;
}

/**
 * Sidebar 组件
 *
 * 使用共享的 NavigationTree 组件渲染导航菜单
 */
const Sidebar: React.FC<SidebarProps> = ({
  currentPage,
  currentTool,
  isCollapsed,
  onNavigate,
  onToggleCollapse,
}) => {
  // 计算当前选中的项 ID
  const selectedId = React.useMemo(() => {
    if (currentPage === 'home') {
      return 'home';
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
      if (itemId === 'home') {
        onNavigate('home');
        return;
      }

      // 判断是否是分组项（父级）
      const group = excelNavigationConfig.groups.find((g) => g.id === itemId);
      if (group && group.type === 'group') {
        // 点击分组，导航到第一个子项（如果有）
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
        for (const group of excelNavigationConfig.groups) {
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
      config={excelNavigationConfig}
      selectedId={selectedId}
      isCollapsed={isCollapsed}
      onSelectionChange={handleSelectionChange}
      onCollapsedChange={onToggleCollapse}
    />
  );
};

export default Sidebar;
