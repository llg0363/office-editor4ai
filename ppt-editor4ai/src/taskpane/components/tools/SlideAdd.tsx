/**
 * 文件名: SlideAdd.tsx
 * 描述: 幻灯片添加调试组件，支持指定版式和插入位置
 */

import React, { useState } from "react";
import { addSlide } from "../../../ppt-tools";

export const SlideAdd: React.FC = () => {
  const [layout, setLayout] = useState<string>("");
  const [insertIndex, setInsertIndex] = useState<string>("");
  const [loading, setLoading] = useState(false);
  const [message, setMessage] = useState<string>("");
  const [messageType, setMessageType] = useState<"success" | "error">("success");

  const handleAddSlide = async () => {
    setLoading(true);
    setMessage("");
    try {
      const options: { layout?: string; insertIndex?: number } = {};
      if (layout.trim()) {
        options.layout = layout.trim();
      }
      if (insertIndex.trim()) {
        const idx = parseInt(insertIndex, 10);
        if (isNaN(idx) || idx < 0) {
          setMessage("插入位置必须是非负整数");
          setMessageType("error");
          setLoading(false);
          return;
        }
        options.insertIndex = idx;
      }

      const result = await addSlide(options);

      if (result.success) {
        setMessage(
          `${result.message}\nslideIndex: ${result.slideIndex}\nslideId: ${result.slideId}`
        );
        setMessageType("success");
      } else {
        setMessage(result.message);
        setMessageType("error");
      }
    } catch (error) {
      setMessage(`添加失败: ${error instanceof Error ? error.message : "未知错误"}`);
      setMessageType("error");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div style={{ padding: "16px" }}>
      <h3 style={{ marginTop: 0, marginBottom: "16px", fontSize: "16px", fontWeight: 600 }}>
        幻灯片添加工具
      </h3>

      <div style={{ marginBottom: "12px" }}>
        <label
          htmlFor="layout"
          style={{ display: "block", marginBottom: "4px", fontSize: "12px" }}
        >
          版式名称（可选）:
        </label>
        <input
          id="layout"
          type="text"
          value={layout}
          onChange={(e) => setLayout(e.target.value)}
          placeholder="如: 标题幻灯片"
          style={{
            width: "100%",
            padding: "6px",
            border: "1px solid #ccc",
            borderRadius: "4px",
            fontSize: "14px",
            boxSizing: "border-box",
          }}
        />
      </div>

      <div style={{ marginBottom: "12px" }}>
        <label
          htmlFor="insertIndex"
          style={{ display: "block", marginBottom: "4px", fontSize: "12px" }}
        >
          插入位置（0-based，可选，默认追加到末尾）:
        </label>
        <input
          id="insertIndex"
          type="number"
          min="0"
          value={insertIndex}
          onChange={(e) => setInsertIndex(e.target.value)}
          placeholder="如: 0"
          style={{
            width: "100%",
            padding: "6px",
            border: "1px solid #ccc",
            borderRadius: "4px",
            fontSize: "14px",
            boxSizing: "border-box",
          }}
        />
      </div>

      <button
        onClick={handleAddSlide}
        disabled={loading}
        style={{
          width: "100%",
          padding: "8px 16px",
          backgroundColor: loading ? "#ccc" : "#0078d4",
          color: "white",
          border: "none",
          borderRadius: "4px",
          cursor: loading ? "not-allowed" : "pointer",
          fontSize: "14px",
          fontWeight: 600,
        }}
      >
        {loading ? "添加中..." : "添加幻灯片"}
      </button>

      {message && (
        <div
          style={{
            marginTop: "12px",
            padding: "12px",
            borderRadius: "4px",
            fontSize: "14px",
            whiteSpace: "pre-line",
            backgroundColor: messageType === "success" ? "#dff6dd" : "#fde7e9",
            color: messageType === "success" ? "#107c10" : "#a80000",
            border: `1px solid ${messageType === "success" ? "#107c10" : "#a80000"}`,
          }}
        >
          {message}
        </div>
      )}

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
        <ul style={{ margin: "8px 0 0 0", paddingLeft: "20px" }}>
          <li>版式名称留空则使用默认版式</li>
          <li>插入位置留空则追加到演示文稿末尾</li>
          <li>插入位置为 0-based 索引（0 = 第一张前）</li>
        </ul>
      </div>
    </div>
  );
};

export default SlideAdd;
