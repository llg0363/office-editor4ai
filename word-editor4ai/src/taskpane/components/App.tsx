/**
 * 文件名: App.tsx
 * 作者: JQQ
 * 创建日期: 2025/11/28
 * 最后修改日期: 2025/1/13
 * 版权: 2023 JQQ. All rights reserved.
 * 依赖: @fluentui/react-components
 * 描述: 主应用组件，包含侧边栏导航和页面路由
 */

import * as React from "react";
import { useState, useCallback, useRef } from "react";
import { makeStyles } from "@fluentui/react-components";
import Sidebar from "./Sidebar";
import HomePage from "./HomePage";
import ToolsDebugPage from "./ToolsDebugPage";
import CallRecordPage from "./CallRecordPage";

const useStyles = makeStyles({
  root: {
    display: "flex",
    height: "100%",
    width: "100%",
    overflow: "hidden",
  },
  resizer: {
    width: "4px",
    cursor: "col-resize",
    backgroundColor: "transparent",
    transition: "background-color 0.2s ease",
    ":hover": {
      backgroundColor: "rgba(0, 0, 0, 0.1)",
    },
    "&.resizing": {
      backgroundColor: "rgba(0, 120, 212, 0.5)",
      transition: "none", // 拖拽时禁用过渡动画以提高性能
    },
    flexShrink: 0,
    userSelect: "none",
  },
  content: {
    flex: 1,
    minWidth: "320px", // 移动端最小宽度 / Mobile minimum width
    maxWidth: "100%",
    height: "100%", // 固定高度 / Fixed height
    minHeight: 0, // 允许 flex 子项收缩 / Allow flex child to shrink
    overflowX: "auto",
    overflowY: "auto",
  },
});

const App: React.FC = () => {
  const styles = useStyles();
  const [currentPage, setCurrentPage] = useState<string>("home");
  const [currentTool, setCurrentTool] = useState<string>("");
  const [isSidebarCollapsed, setIsSidebarCollapsed] = useState<boolean>(true);
  const [sidebarWidth, setSidebarWidth] = useState<number>(180);
  const [isResizing, setIsResizing] = useState<boolean>(false);

  // 使用 ref 来直接操作 DOM，避免状态更新导致重渲染
  const sidebarRef = useRef<HTMLDivElement>(null);
  const startXRef = useRef<number>(0);
  const startWidthRef = useRef<number>(180);
  const rafRef = useRef<number | null>(null);
  const isResizingRef = useRef<boolean>(false);

  // 处理导航 / Handle navigation
  const handleNavigate = (page: string, tool?: string) => {
    setCurrentPage(page);
    if (tool) {
      setCurrentTool(tool);
    }
  };

  // 切换侧边栏折叠状态 / Toggle sidebar collapse state
  const handleToggleSidebar = () => {
    setIsSidebarCollapsed(!isSidebarCollapsed);
  };

  // 拖拽中 / Resizing - 使用 requestAnimationFrame 优化
  const handleMouseMove = useCallback((e: MouseEvent) => {
    if (rafRef.current !== null) {
      return; // 如果已经在等待下一帧，跳过
    }

    rafRef.current = requestAnimationFrame(() => {
      const deltaX = e.clientX - startXRef.current;
      const newWidth = startWidthRef.current + deltaX;

      // 限制宽度范围: 最小 140px, 最大 500px
      const clampedWidth = Math.max(140, Math.min(500, newWidth));

      // 直接操作 DOM，不触发 React 状态更新
      if (sidebarRef.current) {
        sidebarRef.current.style.width = `${clampedWidth}px`;
      }

      rafRef.current = null;
    });
  }, []);

  // 结束拖拽 / Stop resizing - 同步到 React 状态
  // 使用 ref 而非 state 判断，避免闭包过期导致交替失败
  const handleMouseUp = useCallback(() => {
    if (!isResizingRef.current) return;

    // 获取最终的宽度并同步到状态
    if (sidebarRef.current) {
      const finalWidth = parseInt(sidebarRef.current.style.width, 10);
      setSidebarWidth(finalWidth);
    }

    isResizingRef.current = false;
    setIsResizing(false);

    // 清理 mousemove 监听器
    document.removeEventListener("mousemove", handleMouseMove);

    // 清理 RAF
    if (rafRef.current !== null) {
      cancelAnimationFrame(rafRef.current);
      rafRef.current = null;
    }
  }, [handleMouseMove]);

  // 开始拖拽 / Start resizing
  const handleMouseDown = useCallback(
    (e: React.MouseEvent) => {
      e.preventDefault();
      e.stopPropagation();

      isResizingRef.current = true;
      setIsResizing(true);
      startXRef.current = e.clientX;
      startWidthRef.current = sidebarWidth;

      // 添加全局事件监听
      document.addEventListener("mousemove", handleMouseMove);
      document.addEventListener("mouseup", handleMouseUp, { once: true });
    },
    [sidebarWidth, handleMouseMove, handleMouseUp]
  );

  // 清理事件监听
  React.useEffect(() => {
    return () => {
      document.removeEventListener("mousemove", handleMouseMove);
      document.removeEventListener("mouseup", handleMouseUp);
      if (rafRef.current !== null) {
        cancelAnimationFrame(rafRef.current);
      }
    };
  }, [handleMouseMove, handleMouseUp]);

  // 根据当前页面渲染内容 / Render content based on current page
  const renderContent = () => {
    switch (currentPage) {
      case "home":
        return <HomePage />;
      case "create":
      case "delete":
      case "update":
      case "query":
        return <ToolsDebugPage selectedTool={currentTool} />;
      case "call-records":
        return <CallRecordPage />;
      default:
        return <HomePage />;
    }
  };

  return (
    <div className={styles.root}>
      <Sidebar
        ref={sidebarRef}
        currentPage={currentPage}
        currentTool={currentTool}
        isCollapsed={isSidebarCollapsed}
        width={sidebarWidth}
        isResizing={isResizing}
        onNavigate={handleNavigate}
        onToggleCollapse={handleToggleSidebar}
      />
      {!isSidebarCollapsed && (
        <div
          className={`${styles.resizer} ${isResizing ? "resizing" : ""}`}
          onMouseDown={handleMouseDown}
        />
      )}
      <div className={styles.content}>{renderContent()}</div>
    </div>
  );
};

export default App;
