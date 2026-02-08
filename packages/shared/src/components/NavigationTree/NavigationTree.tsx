/**
 * 文件名: NavigationTree.tsx
 * 创建日期: 2025/1/9
 * 描述: 共享的导航树组件，支持展开/折叠和多级菜单
 */

import * as React from 'react';
import { useState, useCallback, useMemo, forwardRef } from 'react';
import {
  makeStyles,
  tokens,
  Button,
  Tooltip,
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
} from '@fluentui/react-components';
import { ChevronDown24Regular, Navigation24Regular } from '@fluentui/react-icons';
import type {
  NavigationTreeProps,
  NavigationItem,
  ExpandedStateMap,
} from './types';

const useStyles = makeStyles({
  root: {
    height: '100vh',
    backgroundColor: tokens.colorNeutralBackground2,
    borderRight: `1px solid ${tokens.colorNeutralStroke1}`,
    display: 'flex',
    flexDirection: 'column',
    transition: 'width 0.3s ease',
    flexShrink: 0,
    boxSizing: 'border-box',
    overflow: 'hidden',
  },
  rootCollapsed: {
    width: '56px',
  },
  scrollContainer: {
    flex: 1,
    minHeight: 0,
    overflowY: 'auto',
    overflowX: 'hidden',
    padding: '8px 0',
    // 使用原生滚动条，不添加额外样式 / Use native scrollbar without extra styles
    scrollbarGutter: 'stable',
    // 阻止滚动事件冒泡到父容器 / Prevent scroll event from bubbling to parent
    overscrollBehavior: 'contain',
  },
  scrollContainerCollapsed: {
    padding: '8px 2px',
  },
  toggleButtonWrapper: {
    padding: '8px 0',
    flexShrink: 0,
  },
  toggleButtonWrapperCollapsed: {
    padding: '8px 2px',
  },
  toggleButton: {
    width: '100%',
    justifyContent: 'center',
    padding: '8px 4px',
    marginBottom: '8px',
    height: '36px',
    minWidth: 'unset',
  },
  toggleButtonCollapsed: {
    padding: '6px',
    margin: '0 auto',
    width: '40px',
    minWidth: '40px',
  },
  toggleIcon: {
    transition: 'transform 0.3s ease',
  },
  toggleIconCollapsed: {
    transform: 'rotate(180deg)',
  },
  menuItem: {
    width: '100%',
    justifyContent: 'flex-start',
    padding: '10px 12px',
    height: '44px',
    minWidth: 'unset',
  },
  menuItemCollapsed: {
    padding: '10px 8px',
    justifyContent: 'center',
  },
  menuItemActive: {
    backgroundColor: tokens.colorNeutralBackground3Selected,
  },
  menuItemContent: {
    display: 'flex',
    alignItems: 'center',
    width: '100%',
    gap: '10px',
  },
  icon: {
    fontSize: '24px',
    width: '24px',
    height: '24px',
    flexShrink: 0,
  },
  label: {
    fontSize: tokens.fontSizeBase300,
    fontWeight: tokens.fontWeightRegular,
    flex: 1,
    whiteSpace: 'nowrap',
    overflow: 'hidden',
    textOverflow: 'ellipsis',
  },
  chevronWrapper: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    transition: 'transform 0.25s cubic-bezier(0.4, 0, 0.2, 1)',
    transformOrigin: 'center',
  },
  chevronExpanded: {
    transform: 'rotate(0deg)',
  },
  chevronCollapsed: {
    transform: 'rotate(-90deg)',
  },
  chevronIcon: {
    fontSize: '16px',
  },
  accordion: {
    marginBottom: '4px',
  },
  accordionHeader: {
    padding: '10px 12px',
    height: '44px',
    minWidth: 'unset',
  },
  submenuItem: {
    width: '100%',
    justifyContent: 'flex-start',
    padding: '8px 12px 8px 38px',
    height: '40px',
    minWidth: 'unset',
  },
  submenuItemActive: {
    backgroundColor: tokens.colorNeutralBackground3Selected,
  },
  // Level 3: deeper indentation for nested submenu items
  subSubmenuItem: {
    width: '100%',
    justifyContent: 'flex-start',
    padding: '8px 12px 8px 54px',
    height: '38px',
    minWidth: 'unset',
  },
  // Nested accordion header (level 2 group inside level 1 group)
  nestedAccordionHeader: {
    padding: '8px 12px 8px 38px',
    height: '40px',
    minWidth: 'unset',
  },
});

/**
 * Recursively collect initial expanded state from navigation items
 */
function collectExpandedState(items: NavigationItem[], state: ExpandedStateMap): void {
  items.forEach((item) => {
    if (item.type === 'group' && item.defaultExpanded) {
      state[item.id] = true;
    }
    if (item.children) {
      collectExpandedState(item.children, state);
    }
  });
}

/**
 * Recursively check if any descendant matches the selectedId
 */
function hasActiveDescendant(item: NavigationItem, selectedId?: string): boolean {
  if (!selectedId || !item.children) return false;
  return item.children.some(
    (child) => child.id === selectedId || hasActiveDescendant(child, selectedId)
  );
}

/**
 * NavigationTree 组件
 *
 * 提供一个可折叠的侧边栏导航树，支持：
 * - 展开/折叠模式
 * - 多级菜单（支持 2-3 层嵌套分组）
 * - 键盘导航
 * - 无障碍支持
 */
export const NavigationTree = forwardRef<HTMLDivElement, NavigationTreeProps>(({
  config,
  selectedId,
  isCollapsed,
  onSelectionChange,
  onCollapsedChange,
  width = '180px',
  isResizing = false,
}, ref) => {
  const styles = useStyles();

  // 计算实际宽度值（辅助函数）
  // Calculate actual width value (helper function)
  const getWidthValue = (w: string | number): string => {
    return typeof w === 'number' ? `${w}px` : w;
  };

  // 计算实际宽度样式
  // 拖拽时禁用 transition 以避免动画延迟 / Disable transition during resize to avoid animation lag
  const rootStyle: React.CSSProperties = {
    width: isCollapsed ? '56px' : getWidthValue(width),
    transition: isResizing ? 'none' : 'width 0.3s ease',
  };

  // 初始化展开状态（递归收集所有层级的 defaultExpanded）
  const initialExpandedState = useMemo(() => {
    const state: ExpandedStateMap = {};
    collectExpandedState(config.groups, state);
    return state;
  }, [config.groups]);

  const [expandedState, setExpandedState] = useState<ExpandedStateMap>(initialExpandedState);

  // 处理分组展开/折叠
  const handleToggleGroup = useCallback(
    (groupId: string, groupItem?: NavigationItem) => {
      if (isCollapsed) {
        // 折叠模式下点击分组，导航到第一个叶子子项
        const group = groupItem || config.groups.find((g) => g.id === groupId);
        if (group && group.children && group.children.length > 0) {
          // Find first leaf item (may need to traverse nested groups)
          const firstLeaf = findFirstLeaf(group);
          if (firstLeaf) {
            onSelectionChange(firstLeaf.id, groupId);
          }
        }
      } else {
        // 展开模式下切换展开状态
        setExpandedState((prev) => ({
          ...prev,
          [groupId]: !prev[groupId],
        }));
      }
    },
    [isCollapsed, config.groups, onSelectionChange]
  );

  // 渲染图标
  const renderIcon = useCallback(
    (Icon: React.ComponentType<{ className?: string }>) => {
      return <Icon className={styles.icon} />;
    },
    [styles.icon]
  );

  // 渲染首页按钮
  const renderHomeButton = () => {
    const { home } = config;
    const Icon = home.icon;
    const isActive = selectedId === home.id;

    const button = (
      <Button
        appearance="subtle"
        className={`${styles.menuItem} ${isCollapsed ? styles.menuItemCollapsed : ''} ${
          isActive ? styles.menuItemActive : ''
        }`}
        onClick={() => onSelectionChange(home.id)}
      >
        <div className={styles.menuItemContent}>
          {renderIcon(Icon)}
          {!isCollapsed && <span className={styles.label}>{home.label}</span>}
        </div>
      </Button>
    );

    if (isCollapsed) {
      return (
        <Tooltip content={home.label} positioning="after" relationship="label">
          {button}
        </Tooltip>
      );
    }
    return button;
  };

  // 渲染菜单项（叶子节点）
  const renderMenuItem = (
    item: NavigationItem,
    parentId?: string,
    depth = 0
  ) => {
    const Icon = item.icon;
    const isActive = selectedId === item.id;

    // Determine style based on depth
    let itemStyle: string;
    let activeStyle: string;
    if (depth === 0) {
      itemStyle = styles.menuItem;
      activeStyle = styles.menuItemActive;
    } else if (depth === 1) {
      itemStyle = styles.submenuItem;
      activeStyle = styles.submenuItemActive;
    } else {
      itemStyle = styles.subSubmenuItem;
      activeStyle = styles.submenuItemActive;
    }

    const button = (
      <Button
        appearance="subtle"
        className={`${itemStyle} ${isActive ? activeStyle : ''}`}
        onClick={() => onSelectionChange(item.id, parentId)}
      >
        <div className={styles.menuItemContent}>
          {renderIcon(Icon)}
          {!isCollapsed && <span className={styles.label}>{item.label}</span>}
        </div>
      </Button>
    );

    if (isCollapsed) {
      return (
        <Tooltip content={item.label} positioning="after" relationship="label">
          {button}
        </Tooltip>
      );
    }
    return button;
  };

  // 渲染分组（可展开的菜单项）- 支持递归嵌套
  const renderGroup = (group: NavigationItem, depth = 0) => {
    const Icon = group.icon;
    const isExpanded = expandedState[group.id] || false;
    const hasActiveChild = hasActiveDescendant(group, selectedId);

    // 子菜单
    const children = group.children || [];

    // 折叠模式下使用普通 Button，不使用 AccordionHeader
    if (isCollapsed) {
      const collapsedButton = (
        <Button
          appearance="subtle"
          className={`${styles.menuItem} ${styles.menuItemCollapsed} ${
            hasActiveChild ? styles.menuItemActive : ''
          }`}
          onClick={() => handleToggleGroup(group.id, group)}
        >
          <div className={styles.menuItemContent}>
            {renderIcon(Icon)}
          </div>
        </Button>
      );

      return (
        <div key={group.id} className={styles.accordion}>
          <Tooltip content={group.label} positioning="after" relationship="label">
            {collapsedButton}
          </Tooltip>
        </div>
      );
    }

    // 展开模式下使用 AccordionHeader
    // 使用包裹器应用旋转动画 / Use wrapper to apply rotation animation
    const chevronIcon = (
      <span
        className={`${styles.chevronWrapper} ${
          isExpanded ? styles.chevronExpanded : styles.chevronCollapsed
        }`}
      >
        <ChevronDown24Regular className={styles.chevronIcon} />
      </span>
    );

    const headerStyle = depth === 0 ? styles.accordionHeader : styles.nestedAccordionHeader;

    const header = (
      <AccordionHeader
        className={`${headerStyle} ${
          hasActiveChild ? styles.menuItemActive : ''
        }`}
        expandIconPosition="end"
        expandIcon={chevronIcon}
        onClick={() => handleToggleGroup(group.id, group)}
      >
        <div className={styles.menuItemContent}>
          {renderIcon(Icon)}
          <span className={styles.label}>{group.label}</span>
        </div>
      </AccordionHeader>
    );

    const submenu = (
      <AccordionPanel>
        {children.map((child) => (
          <div key={child.id}>
            {child.type === 'group'
              ? renderNestedGroup(child, group.id, depth + 1)
              : renderMenuItem(child, group.id, depth + 1)}
          </div>
        ))}
      </AccordionPanel>
    );

    return (
      <AccordionItem
        key={group.id}
        value={group.id}
        className={styles.accordion}
      >
        {header}
        {submenu}
      </AccordionItem>
    );
  };

  // 渲染嵌套分组（第 2+ 层的 group）
  // Uses its own Accordion context for independent expand/collapse
  const renderNestedGroup = (group: NavigationItem, _parentId: string, depth: number) => {
    const isExpanded = expandedState[group.id] || false;

    return (
      <Accordion
        multiple
        openItems={isExpanded ? [group.id] : []}
      >
        {renderGroup(group, depth)}
      </Accordion>
    );
  };

  // Collect all expanded group IDs for the top-level Accordion
  const topLevelOpenItems = useMemo(() => {
    return Object.entries(expandedState)
      .filter(([id, isOpen]) => isOpen && config.groups.some((g) => g.id === id))
      .map(([key]) => key);
  }, [expandedState, config.groups]);

  return (
    <div
      ref={ref}
      className={`${styles.root} ${isCollapsed ? styles.rootCollapsed : ''}`}
      style={rootStyle}
    >
      {/* 折叠/展开按钮 */}
      <div
        className={`${styles.toggleButtonWrapper} ${
          isCollapsed ? styles.toggleButtonWrapperCollapsed : ''
        }`}
      >
        <Button
          appearance="subtle"
          className={`${styles.toggleButton} ${
            isCollapsed ? styles.toggleButtonCollapsed : ''
          }`}
          onClick={onCollapsedChange}
          title={isCollapsed ? '展开侧边栏' : '折叠侧边栏'}
        >
          <Navigation24Regular
            className={`${styles.toggleIcon} ${
              isCollapsed ? styles.toggleIconCollapsed : ''
            }`}
          />
        </Button>
      </div>

      {/* 可滚动菜单容器 */}
      <div
        className={`${styles.scrollContainer} ${
          isCollapsed ? styles.scrollContainerCollapsed : ''
        }`}
      >
        {/* 首页按钮 */}
        {renderHomeButton()}

        {/* 分组列表 */}
        {!isCollapsed ? (
          <Accordion
            multiple
            openItems={topLevelOpenItems}
          >
            {config.groups.map((group) => {
              // Top-level items can be either groups or leaf items
              if (group.type === 'item') {
                return <div key={group.id}>{renderMenuItem(group)}</div>;
              }
              return renderGroup(group, 0);
            })}
          </Accordion>
        ) : (
          config.groups.map((group) => {
            if (group.type === 'item') {
              return <div key={group.id}>{renderMenuItem(group)}</div>;
            }
            return renderGroup(group, 0);
          })
        )}
      </div>
    </div>
  );
});

/**
 * Find the first leaf item in a navigation tree (recursively)
 */
function findFirstLeaf(item: NavigationItem): NavigationItem | undefined {
  if (item.type === 'item' || !item.children || item.children.length === 0) {
    return item.type === 'item' ? item : undefined;
  }
  for (const child of item.children) {
    const leaf = findFirstLeaf(child);
    if (leaf) return leaf;
  }
  return undefined;
}

NavigationTree.displayName = 'NavigationTree';

export default NavigationTree;
