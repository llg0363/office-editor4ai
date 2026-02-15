/**
 * 文件名: ElementUpdate.tsx
 * 描述: 元素位置/尺寸/旋转更新调试组件，对应 ppt:update:element
 */

import React, { useState } from "react";
import { getCurrentSlideElements, updateElement } from "../../../ppt-tools";
import type { SlideElement } from "../../../ppt-tools";

export const ElementUpdate: React.FC = () => {
  const [elements, setElements] = useState<SlideElement[]>([]);
  const [selectedElementId, setSelectedElementId] = useState<string>("");
  const [left, setLeft] = useState<string>("");
  const [top, setTop] = useState<string>("");
  const [width, setWidth] = useState<string>("");
  const [height, setHeight] = useState<string>("");
  const [rotation, setRotation] = useState<string>("");
  const [loading, setLoading] = useState(false);
  const [message, setMessage] = useState<string>("");
  const [messageType, setMessageType] = useState<"success" | "error" | "info">("info");
  const [result, setResult] = useState<string>("");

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
    setLeft(String(Math.round(element.left * 100) / 100));
    setTop(String(Math.round(element.top * 100) / 100));
    setWidth(String(Math.round(element.width * 100) / 100));
    setHeight(String(Math.round(element.height * 100) / 100));
    setRotation("");
    setMessage(`已选中: ${element.type}${element.name ? ` (${element.name})` : ""}`);
    setMessageType("info");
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
        shape.load("id,type,name,left,top,width,height");
        await context.sync();

        setSelectedElementId(shape.id);
        setLeft(String(Math.round(shape.left * 100) / 100));
        setTop(String(Math.round(shape.top * 100) / 100));
        setWidth(String(Math.round(shape.width * 100) / 100));
        setHeight(String(Math.round(shape.height * 100) / 100));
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

  const handleUpdateElement = async () => {
    if (!selectedElementId.trim()) {
      setMessage("请先选择一个元素");
      setMessageType("error");
      return;
    }

    setLoading(true);
    setMessage("");
    setResult("");
    try {
      const options: Parameters<typeof updateElement>[0] = {
        elementId: selectedElementId,
      };

      if (left.trim()) options.left = parseFloat(left);
      if (top.trim()) options.top = parseFloat(top);
      if (width.trim()) options.width = parseFloat(width);
      if (height.trim()) options.height = parseFloat(height);
      if (rotation.trim()) options.rotation = parseFloat(rotation);

      const res = await updateElement(options);

      if (res.success) {
        setMessage(res.message);
        setMessageType("success");
        setResult(
          JSON.stringify(
            {
              elementId: res.elementId,
              slideIndex: res.slideIndex,
              left: res.left,
              top: res.top,
              width: res.width,
              height: res.height,
              rotation: res.rotation,
            },
            null,
            2
          )
        );
      } else {
        setMessage(res.message);
        setMessageType("error");
      }
    } catch (error) {
      setMessage(`更新失败: ${error instanceof Error ? error.message : "未知错误"}`);
      setMessageType("error");
    } finally {
      setLoading(false);
    }
  };

  const inputStyle: React.CSSProperties = {
    width: "100%",
    padding: "6px",
    border: "1px solid #ccc",
    borderRadius: "4px",
    fontSize: "14px",
    boxSizing: "border-box",
  };

  const labelStyle: React.CSSProperties = {
    display: "block",
    marginBottom: "4px",
    fontSize: "12px",
    color: "#333",
  };

  return (
    <div style={{ padding: "16px" }}>
      <h3 style={{ marginTop: 0, marginBottom: "16px", fontSize: "16px", fontWeight: 600 }}>
        元素位置/尺寸更新工具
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
        <label style={labelStyle}>元素 ID:</label>
        <input
          type="text"
          value={selectedElementId}
          onChange={(e) => setSelectedElementId(e.target.value)}
          placeholder="从列表选择或手动输入"
          style={{ ...inputStyle, fontFamily: "monospace", fontSize: "12px" }}
        />
      </div>

      {/* 属性输入 */}
      <div
        style={{
          display: "grid",
          gridTemplateColumns: "1fr 1fr",
          gap: "8px",
          marginBottom: "12px",
        }}
      >
        <div>
          <label style={labelStyle}>Left (磅):</label>
          <input
            type="number"
            value={left}
            onChange={(e) => setLeft(e.target.value)}
            placeholder="X 坐标"
            style={inputStyle}
          />
        </div>
        <div>
          <label style={labelStyle}>Top (磅):</label>
          <input
            type="number"
            value={top}
            onChange={(e) => setTop(e.target.value)}
            placeholder="Y 坐标"
            style={inputStyle}
          />
        </div>
        <div>
          <label style={labelStyle}>Width (磅):</label>
          <input
            type="number"
            value={width}
            onChange={(e) => setWidth(e.target.value)}
            placeholder="宽度"
            style={inputStyle}
          />
        </div>
        <div>
          <label style={labelStyle}>Height (磅):</label>
          <input
            type="number"
            value={height}
            onChange={(e) => setHeight(e.target.value)}
            placeholder="高度"
            style={inputStyle}
          />
        </div>
      </div>
      <div style={{ marginBottom: "16px" }}>
        <label style={labelStyle}>Rotation (度, 0-360):</label>
        <input
          type="number"
          min="0"
          max="360"
          value={rotation}
          onChange={(e) => setRotation(e.target.value)}
          placeholder="旋转角度（可选）"
          style={inputStyle}
        />
      </div>

      {/* 执行按钮 */}
      <button
        onClick={handleUpdateElement}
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
        {loading ? "更新中..." : "更新元素"}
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
        </div>
      )}

      {/* 返回结果 */}
      {result && (
        <div style={{ marginTop: "12px" }}>
          <label style={{ ...labelStyle, fontWeight: 600 }}>更新后的实际值:</label>
          <pre
            style={{
              padding: "12px",
              backgroundColor: "#f5f5f5",
              borderRadius: "4px",
              fontSize: "12px",
              fontFamily: "monospace",
              overflow: "auto",
              maxHeight: "200px",
              margin: 0,
            }}
          >
            {result}
          </pre>
        </div>
      )}

      {/* 元素列表 */}
      {elements.length > 0 && (
        <div style={{ marginTop: "16px" }}>
          <h4 style={{ marginTop: 0, marginBottom: "8px", fontSize: "14px", fontWeight: 600 }}>
            元素列表 ({elements.length}):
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
                <div style={{ fontSize: "12px", fontWeight: 600, color: "#333" }}>
                  {element.type}
                  {element.name && ` - ${element.name}`}
                </div>
                <div style={{ fontSize: "11px", color: "#666", fontFamily: "monospace" }}>
                  ID: {element.id}
                </div>
                <div style={{ fontSize: "11px", color: "#999" }}>
                  ({Math.round(element.left)}, {Math.round(element.top)}) |{" "}
                  {Math.round(element.width)} x {Math.round(element.height)}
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
          <li>点击列表中的元素自动填充当前位置/尺寸</li>
          <li>修改需要更新的数值（留空的字段不会改变）</li>
          <li>点击&ldquo;更新元素&rdquo;执行操作</li>
        </ol>
        <div style={{ marginTop: "8px", fontSize: "11px", color: "#999" }}>
          Rotation 需要 PowerPointApi 1.10 支持
        </div>
      </div>
    </div>
  );
};

export default ElementUpdate;
