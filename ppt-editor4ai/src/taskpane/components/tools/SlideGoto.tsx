/**
 * 文件名: SlideGoto.tsx
 * 描述: 幻灯片跳转调试组件，跳转到指定索引的幻灯片
 */

import React, { useState } from "react";
import { gotoSlide } from "../../../ppt-tools";

export const SlideGoto: React.FC = () => {
  const [slideIndex, setSlideIndex] = useState<string>("");
  const [loading, setLoading] = useState(false);
  const [message, setMessage] = useState<string>("");
  const [messageType, setMessageType] = useState<"success" | "error">("success");

  const handleGotoSlide = async () => {
    const idx = parseInt(slideIndex, 10);
    if (isNaN(idx) || idx < 0) {
      setMessage("幻灯片索引必须是非负整数");
      setMessageType("error");
      return;
    }

    setLoading(true);
    setMessage("");
    try {
      const result = await gotoSlide(idx);

      if (result.success) {
        setMessage(result.message);
        setMessageType("success");
      } else {
        setMessage(result.message);
        setMessageType("error");
      }
    } catch (error) {
      setMessage(`跳转失败: ${error instanceof Error ? error.message : "未知错误"}`);
      setMessageType("error");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div style={{ padding: "16px" }}>
      <h3 style={{ marginTop: 0, marginBottom: "16px", fontSize: "16px", fontWeight: 600 }}>
        幻灯片跳转工具
      </h3>

      <div style={{ marginBottom: "12px" }}>
        <label
          htmlFor="slideIndex"
          style={{ display: "block", marginBottom: "4px", fontSize: "12px" }}
        >
          幻灯片索引（0-based）:
        </label>
        <input
          id="slideIndex"
          type="number"
          min="0"
          value={slideIndex}
          onChange={(e) => setSlideIndex(e.target.value)}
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
        onClick={handleGotoSlide}
        disabled={loading || !slideIndex.trim()}
        style={{
          width: "100%",
          padding: "8px 16px",
          backgroundColor: loading || !slideIndex.trim() ? "#ccc" : "#0078d4",
          color: "white",
          border: "none",
          borderRadius: "4px",
          cursor: loading || !slideIndex.trim() ? "not-allowed" : "pointer",
          fontSize: "14px",
          fontWeight: 600,
        }}
      >
        {loading ? "跳转中..." : "跳转到幻灯片"}
      </button>

      {message && (
        <div
          style={{
            marginTop: "12px",
            padding: "12px",
            borderRadius: "4px",
            fontSize: "14px",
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
          <li>输入 0-based 索引（0 = 第一张幻灯片）</li>
          <li>跳转后 PowerPoint 会选中目标幻灯片</li>
        </ul>
      </div>
    </div>
  );
};

export default SlideGoto;
