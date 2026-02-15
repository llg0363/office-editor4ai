/**
 * 文件名: ElementReorder.tsx
 * 描述: 元素层叠顺序调整调试组件，对应 ppt:reorder:element
 */

import React, { useState } from "react";
import { getCurrentSlideElements, reorderElement } from "../../../ppt-tools";
import type { SlideElement, ReorderAction } from "../../../ppt-tools";

const ACTIONS: { value: ReorderAction; label: string; description: string }[] = [
  { value: "bringToFront", label: "置于顶层", description: "移到所有元素前面" },
  { value: "bringForward", label: "上移一层", description: "向前移动一个层级" },
  { value: "sendBackward", label: "下移一层", description: "向后移动一个层级" },
  { value: "sendToBack", label: "置于底层", description: "移到所有元素后面" },
];

export const ElementReorder: React.FC = () => {
  const [elements, setElements] = useState<SlideElement[]>([]);
  const [selectedElementId, setSelectedElementId] = useState<string>("");
  const [selectedAction, setSelectedAction] = useState<ReorderAction>("bringToFront");
  const [loading, setLoading] = useState(false);
  const [message, setMessage] = useState<string>("");
  const [messageType, setMessageType] = useState<"success" | "error" | "info">("info");
  const [resultZOrder, setResultZOrder] = useState<number | null>(null);

  const handleGetElements = async () => {
    setLoading(true);
    setMessage("");
    try {
      const elementsList = await getCurrentSlideElements();
      setElements(elementsList);
      setMessage(`成功获取 ${elementsList.length} 个元素`);
      setMessageType("success");
    } catch (error) {
      setMessage(`获取元素列表失败: ${error instanceof Error ? error.message : "未知错误"}`);
      setMessageType("error");
    } finally {
      setLoading(false);
    }
  };

  const handleSelectElement = (element: SlideElement) => {
    setSelectedElementId(element.id);
    setMessage(`已选中: ${element.type}${element.name ? ` (${element.name})` : ""}`);
    setMessageType("info");
    setResultZOrder(null);
  };

  const handleGetSelectedShape = async () => {
    setLoading(true);
    setMessage("");
    try {
      await PowerPoint.run(async (context) => {
        const shapes = context.presentation.getSelectedShapes();
        const shapeCount = shapes.getCount();
        await context.sync();

        if (shapeCount.value === 0) {
          setMessage("请先在幻灯片中选中一个元素");
          setMessageType("error");
          return;
        }

        shapes.load("items");
        await context.sync();

        const shape = shapes.items[0];
        shape.load("id,type,name");
        await context.sync();

        setSelectedElementId(shape.id);
        setMessage(`已获取: ${shape.type}${shape.name ? ` (${shape.name})` : ""}`);
        setMessageType("success");
      });
    } catch (error) {
      setMessage(`获取选中元素失败: ${error instanceof Error ? error.message : "未知错误"}`);
      setMessageType("error");
    } finally {
      setLoading(false);
    }
  };

  const handleReorder = async () => {
    if (!selectedElementId.trim()) {
      setMessage("请先选择一个元素");
      setMessageType("error");
      return;
    }

    setLoading(true);
    setMessage("");
    setResultZOrder(null);
    try {
      const res = await reorderElement({
        elementId: selectedElementId,
        action: selectedAction,
      });

      if (res.success) {
        setMessage(res.message);
        setMessageType("success");
        setResultZOrder(res.zOrder ?? null);
        // 刷新元素列表
        await handleGetElements();
      } else {
        setMessage(res.message);
        setMessageType("error");
      }
    } catch (error) {
      setMessage(`调整失败: ${error instanceof Error ? error.message : "未知错误"}`);
      setMessageType("error");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div style={{ padding: "16px" }}>
      <h3 style={{ marginTop: 0, marginBottom: "16px", fontSize: "16px", fontWeight: 600 }}>
        元素层叠顺序工具
      </h3>

      {/* 获取元素按钮 */}
      <div style={{ marginBottom: "16px" }}>
        <button
          onClick={handleGetElements}
          disabled={loading}
          style={{
            width: "100%",
            padding: "8px 16px",
            backgroundColor: "#0078d4",
            color: "white",
            border: "none",
            borderRadius: "4px",
            cursor: loading ? "not-allowed" : "pointer",
            fontSize: "14px",
            marginBottom: "8px",
          }}
        >
          {loading ? "加载中..." : "获取当前页面元素"}
        </button>
        <button
          onClick={handleGetSelectedShape}
          disabled={loading}
          style={{
            width: "100%",
            padding: "8px 16px",
            backgroundColor: "#106ebe",
            color: "white",
            border: "none",
            borderRadius: "4px",
            cursor: loading ? "not-allowed" : "pointer",
            fontSize: "14px",
          }}
        >
          {loading ? "加载中..." : "获取PPT中选中的元素"}
        </button>
      </div>

      {/* 选中的元素 ID */}
      <div style={{ marginBottom: "12px" }}>
        <label style={{ display: "block", marginBottom: "4px", fontSize: "12px", color: "#333" }}>
          元素 ID:
        </label>
        <input
          type="text"
          value={selectedElementId}
          onChange={(e) => setSelectedElementId(e.target.value)}
          placeholder="从列表选择或手动输入"
          style={{
            width: "100%",
            padding: "6px",
            border: "1px solid #ccc",
            borderRadius: "4px",
            fontSize: "12px",
            fontFamily: "monospace",
            boxSizing: "border-box",
          }}
        />
      </div>

      {/* 操作选择 */}
      <div style={{ marginBottom: "16px" }}>
        <label style={{ display: "block", marginBottom: "8px", fontSize: "12px", color: "#333" }}>
          调整方式:
        </label>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "8px" }}>
          {ACTIONS.map((action) => (
            <button
              key={action.value}
              onClick={() => setSelectedAction(action.value)}
              style={{
                padding: "10px 8px",
                border: selectedAction === action.value ? "2px solid #0078d4" : "1px solid #ccc",
                borderRadius: "4px",
                backgroundColor: selectedAction === action.value ? "#e1f5fe" : "white",
                cursor: "pointer",
                textAlign: "center",
              }}
            >
              <div style={{ fontSize: "13px", fontWeight: 600, color: "#333" }}>{action.label}</div>
              <div style={{ fontSize: "11px", color: "#666", marginTop: "2px" }}>
                {action.description}
              </div>
            </button>
          ))}
        </div>
      </div>

      {/* 执行按钮 */}
      <button
        onClick={handleReorder}
        disabled={loading || !selectedElementId.trim()}
        style={{
          width: "100%",
          padding: "8px 16px",
          backgroundColor: loading || !selectedElementId.trim() ? "#ccc" : "#107c10",
          color: "white",
          border: "none",
          borderRadius: "4px",
          cursor: loading || !selectedElementId.trim() ? "not-allowed" : "pointer",
          fontSize: "14px",
          fontWeight: 600,
        }}
      >
        {loading ? "调整中..." : "调整层叠顺序"}
      </button>

      {/* 消息提示 */}
      {message && (
        <div
          style={{
            marginTop: "12px",
            padding: "12px",
            borderRadius: "4px",
            fontSize: "14px",
            backgroundColor:
              messageType === "success"
                ? "#dff6dd"
                : messageType === "error"
                  ? "#fde7e9"
                  : "#e1f5fe",
            color:
              messageType === "success"
                ? "#107c10"
                : messageType === "error"
                  ? "#a80000"
                  : "#014361",
            border: `1px solid ${
              messageType === "success"
                ? "#107c10"
                : messageType === "error"
                  ? "#a80000"
                  : "#014361"
            }`,
          }}
        >
          {message}
          {resultZOrder !== null && (
            <span style={{ marginLeft: "8px", fontFamily: "monospace" }}>
              (zOrder: {resultZOrder})
            </span>
          )}
        </div>
      )}

      {/* 元素列表 */}
      {elements.length > 0 && (
        <div style={{ marginTop: "16px" }}>
          <h4 style={{ marginTop: 0, marginBottom: "8px", fontSize: "14px", fontWeight: 600 }}>
            元素列表 ({elements.length}) — 按层叠顺序:
          </h4>
          <div
            style={{
              maxHeight: "300px",
              overflowY: "auto",
              border: "1px solid #ccc",
              borderRadius: "4px",
            }}
          >
            {elements.map((element, index) => (
              <div
                key={element.id}
                onClick={() => handleSelectElement(element)}
                style={{
                  padding: "10px 12px",
                  borderBottom: index < elements.length - 1 ? "1px solid #eee" : "none",
                  cursor: "pointer",
                  backgroundColor: selectedElementId === element.id ? "#e1f5fe" : "white",
                  transition: "background-color 0.2s",
                }}
                onMouseEnter={(e) => {
                  if (selectedElementId !== element.id)
                    e.currentTarget.style.backgroundColor = "#f5f5f5";
                }}
                onMouseLeave={(e) => {
                  if (selectedElementId !== element.id)
                    e.currentTarget.style.backgroundColor = "white";
                }}
              >
                <div
                  style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}
                >
                  <div>
                    <div style={{ fontSize: "12px", fontWeight: 600, color: "#333" }}>
                      {element.type}
                      {element.name && ` - ${element.name}`}
                    </div>
                    <div style={{ fontSize: "11px", color: "#666", fontFamily: "monospace" }}>
                      ID: {element.id}
                    </div>
                  </div>
                  <div
                    style={{
                      fontSize: "11px",
                      color: "#0078d4",
                      fontWeight: 600,
                      backgroundColor: "#e1f5fe",
                      padding: "2px 8px",
                      borderRadius: "10px",
                      whiteSpace: "nowrap",
                    }}
                  >
                    z: {index}
                  </div>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* 使用说明 */}
      <div
        style={{
          marginTop: "16px",
          padding: "12px",
          backgroundColor: "#f5f5f5",
          borderRadius: "4px",
          fontSize: "12px",
          color: "#666",
        }}
      >
        <strong>使用说明:</strong>
        <ol style={{ margin: "8px 0 0 0", paddingLeft: "20px" }}>
          <li>获取元素列表或选中PPT中的元素</li>
          <li>选择要调整的元素</li>
          <li>选择调整方式（置顶/置底/上移/下移）</li>
          <li>点击&ldquo;调整层叠顺序&rdquo;执行操作</li>
        </ol>
        <div style={{ marginTop: "8px", fontSize: "11px", color: "#999" }}>
          需要 PowerPointApi 1.8 支持（shape.setZOrder）
        </div>
      </div>
    </div>
  );
};

export default ElementReorder;
