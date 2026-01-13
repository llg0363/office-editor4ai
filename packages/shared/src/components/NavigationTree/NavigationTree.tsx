/**
 * 文件名: NavigationTree.tsx
 * 创建日期: 2025/1/9
 * 描述: 共享的导航树组件，支持展开/折叠和二级菜单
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
});

/**
 * NavigationTree 组件
 *
 * 提供一个可折叠的侧边栏导航树，支持：
 * - 展开/折叠模式
 * - 二级菜单（分组）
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

  // 初始化展开状态
  const initialExpandedState = useMemo(() => {
    const state: ExpandedStateMap = {};
    config.groups.forEach((group) => {
      if (group.type === 'group' && group.defaultExpanded) {
        state[group.id] = true;
      }
    });
    return state;
  }, [config.groups]);

  const [expandedState, setExpandedState] = useState<ExpandedStateMap>(initialExpandedState);

  // 处理分组展开/折叠
  const handleToggleGroup = useCallback(
    (groupId: string) => {
      if (isCollapsed) {
        // 折叠模式下点击分组，导航到第一个子项
        const group = config.groups.find((g) => g.id === groupId);
        if (group && group.children && group.children.length > 0) {
          onSelectionChange(group.children[0].id, groupId);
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
    isSubmenu = false
  ) => {
    const Icon = item.icon;
    const isActive = selectedId === item.id;
    const itemStyles = isSubmenu ? styles.submenuItem : styles.menuItem;
    const activeStyles = isSubmenu ? styles.submenuItemActive : styles.menuItemActive;

    const button = (
      <Button
        appearance="subtle"
        className={`${itemStyles} ${isActive ? activeStyles : ''}`}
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

  // 渲染分组（可展开的菜单项）
  const renderGroup = (group: NavigationItem) => {
    const Icon = group.icon;
    const isExpanded = expandedState[group.id] || false;
    const hasActiveChild =
      group.children?.some((child) => selectedId === child.id) || false;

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
          onClick={() => handleToggleGroup(group.id)}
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

    const header = (
      <AccordionHeader
        className={`${styles.accordionHeader} ${
          hasActiveChild ? styles.menuItemActive : ''
        }`}
        expandIconPosition="end"
        expandIcon={chevronIcon}
        onClick={() => handleToggleGroup(group.id)}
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
          <div key={child.id}>{renderMenuItem(child, group.id, true)}</div>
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
            openItems={Object.entries(expandedState)
              .filter(([_, isOpen]) => isOpen)
              .map(([key]) => key)}
          >
            {config.groups.map((group) => renderGroup(group))}
          </Accordion>
        ) : (
          config.groups.map((group) => renderGroup(group))
        )}
      </div>
    </div>
  );
});

NavigationTree.displayName = 'NavigationTree';

export default NavigationTree;
